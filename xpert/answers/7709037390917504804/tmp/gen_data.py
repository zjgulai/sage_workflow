#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037390917504804 跟踪税务风险事项（跨境事业部常规月度税务风险台账）。"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037390917504804"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 10, 31)
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for _d in (ATT, DEL):
    os.makedirs(_d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s):
    return date.fromisoformat(s)
def f2(x):
    return float(money(x))
def pct6(x):
    return f"{float(x) * 100:.6f}%"

# 输入参数：区域监管权重、日滞纳率；渠道复杂度；事项类型严重度；证据完备性分值。
REGIONS = {
    "美国加州": {"weight": 9, "penalty_rate": Decimal("0.00045"), "rule": "销售税州级+地方区复核"},
    "美国德州": {"weight": 7, "penalty_rate": Decimal("0.00030"), "rule": "销售税州级申报"},
    "美国纽约州": {"weight": 8, "penalty_rate": Decimal("0.00050"), "rule": "销售税州级+地方附加"},
    "英国": {"weight": 8, "penalty_rate": Decimal("0.00035"), "rule": "VAT 申报与进口 VAT 核对"},
    "德国": {"weight": 10, "penalty_rate": Decimal("0.00040"), "rule": "VAT 申报与发票留痕"},
    "澳大利亚": {"weight": 6, "penalty_rate": Decimal("0.00025"), "rule": "GST 申报与低值进口核对"},
}
CHANNELS = {
    "天猫国际": {"complexity": 4, "trait": "平台代收与境内主体结算单并核"},
    "京东国际": {"complexity": 4, "trait": "平台代收与账期结算并核"},
    "抖音跨境": {"complexity": 5, "trait": "内容场订单高频退款与平台补贴并核"},
    "独立站": {"complexity": 3, "trait": "自建站支付网关与物流证据并核"},
}
RISK_TYPES = {
    "申报逾期": {"severity": 14, "definition": "法定申报截止日后仍未完成申报或复核"},
    "缴税逾期": {"severity": 15, "definition": "已确认税款未在缴款期限前支付"},
    "税率适用错误": {"severity": 12, "definition": "商品类目、区域或渠道适用税率与规则不一致"},
    "平台代收差异": {"severity": 10, "definition": "平台代收税额与订单/退款重算结果不一致"},
    "注册阈值风险": {"severity": 11, "definition": "销售证据接近或突破区域注册/申报门槛"},
    "退税留痕缺失": {"severity": 8, "definition": "退税或抵税链路缺少完整凭证"},
    "发票资料缺失": {"severity": 7, "definition": "申报支持发票、订单或物流资料不完整"},
    "跨境退款调整": {"severity": 9, "definition": "跨境退款后税额调整未及时入账或申报"},
}
EVIDENCE_SCORE = {"完整": 10, "部分缺失": 5, "缺失": 0}
REGION_NAMES = list(REGIONS)
CHANNEL_NAMES = list(CHANNELS)
TYPE_NAMES = list(RISK_TYPES)
EVIDENCE_STATES = list(EVIDENCE_SCORE)
STATE_ORDER = ["未逾期", "逾期1-7天", "逾期8-14天", "逾期15-30天", "逾期30天以上", "已关闭"]
GRADE_ORDER = ["高风险", "中风险", "低风险"]
ESC_ORDER = ["L1税务专员跟踪", "L2税务经理升级", "L3财务总监升级", "关闭归档"]
REC_ORDER = ["A级-立即清零", "B级-限期整改", "C级-常规跟踪", "D级-归档复核"]

# 30笔常规月度风险事项。字段顺序：风险编号、区域、渠道、事项类型、发现日、截止日、责任角色、敞口税额、原状态、证据状态。
RISK_INPUT = [
    ("R202610-001", "美国加州", "天猫国际", "申报逾期", "2026-08-30", "2026-09-18", "税务代理对接人", "68500.00", "处理中", "部分缺失"),
    ("R202610-002", "美国加州", "京东国际", "税率适用错误", "2026-09-05", "2026-09-25", "税务经理", "32600.00", "待复核", "缺失"),
    ("R202610-003", "美国加州", "抖音跨境", "平台代收差异", "2026-09-20", "2026-10-05", "合规专员", "18400.00", "处理中", "部分缺失"),
    ("R202610-004", "美国加州", "独立站", "发票资料缺失", "2026-10-02", "2026-10-23", "财务法务专员", "7200.00", "未启动", "完整"),
    ("R202610-005", "美国德州", "天猫国际", "缴税逾期", "2026-08-28", "2026-09-22", "税务代理对接人", "74200.00", "已整改待核销", "部分缺失"),
    ("R202610-006", "美国德州", "京东国际", "跨境退款调整", "2026-09-25", "2026-10-20", "税务专员", "9600.00", "处理中", "完整"),
    ("R202610-007", "美国德州", "抖音跨境", "注册阈值风险", "2026-09-18", "2026-11-02", "合规专员", "12800.00", "待复核", "完整"),
    ("R202610-008", "美国德州", "独立站", "退税留痕缺失", "2026-10-05", "2026-11-12", "税务专员", "5800.00", "处理中", "部分缺失"),
    ("R202610-009", "美国纽约州", "天猫国际", "平台代收差异", "2026-09-02", "2026-10-02", "合规专员", "28400.00", "处理中", "完整"),
    ("R202610-010", "美国纽约州", "京东国际", "缴税逾期", "2026-09-08", "2026-10-11", "税务经理", "45750.00", "已整改待核销", "部分缺失"),
    ("R202610-011", "美国纽约州", "抖音跨境", "申报逾期", "2026-09-14", "2026-10-15", "税务代理对接人", "21400.00", "处理中", "完整"),
    ("R202610-012", "美国纽约州", "独立站", "税率适用错误", "2026-10-01", "2026-10-28", "税务专员", "8900.00", "未启动", "完整"),
    ("R202610-013", "英国", "天猫国际", "退税留痕缺失", "2026-09-15", "2026-10-08", "财务法务专员", "15300.00", "处理中", "缺失"),
    ("R202610-014", "英国", "京东国际", "注册阈值风险", "2026-09-28", "2026-11-05", "合规专员", "11200.00", "待复核", "完整"),
    ("R202610-015", "英国", "抖音跨境", "发票资料缺失", "2026-10-08", "2026-11-20", "财务法务专员", "6400.00", "未启动", "部分缺失"),
    ("R202610-016", "英国", "独立站", "申报逾期", "2026-09-10", "2026-09-28", "税务代理对接人", "39200.00", "处理中", "部分缺失"),
    ("R202610-017", "德国", "天猫国际", "税率适用错误", "2026-08-25", "2026-09-20", "税务经理", "61800.00", "处理中", "缺失"),
    ("R202610-018", "德国", "京东国际", "发票资料缺失", "2026-09-30", "2026-10-22", "财务法务专员", "8300.00", "待复核", "完整"),
    ("R202610-019", "德国", "抖音跨境", "缴税逾期", "2026-09-12", "2026-10-12", "税务经理", "23800.00", "处理中", "部分缺失"),
    ("R202610-020", "德国", "独立站", "平台代收差异", "2026-10-04", "2026-11-08", "合规专员", "13600.00", "处理中", "完整"),
    ("R202610-021", "澳大利亚", "天猫国际", "跨境退款调整", "2026-09-22", "2026-10-18", "税务专员", "10600.00", "处理中", "部分缺失"),
    ("R202610-022", "澳大利亚", "京东国际", "退税留痕缺失", "2026-10-06", "2026-11-15", "财务法务专员", "5900.00", "未启动", "完整"),
    ("R202610-023", "澳大利亚", "抖音跨境", "注册阈值风险", "2026-09-26", "2026-10-27", "合规专员", "14900.00", "待复核", "部分缺失"),
    ("R202610-024", "澳大利亚", "独立站", "税率适用错误", "2026-09-06", "2026-09-30", "税务经理", "27500.00", "已整改待核销", "完整"),
    ("R202610-025", "美国加州", "天猫国际", "缴税逾期", "2026-09-01", "2026-09-26", "税务经理", "52300.00", "已关闭", "完整"),
    ("R202610-026", "美国德州", "抖音跨境", "税率适用错误", "2026-09-16", "2026-10-14", "税务专员", "16700.00", "已关闭", "完整"),
    ("R202610-027", "美国纽约州", "独立站", "跨境退款调整", "2026-10-03", "2026-10-30", "财务法务专员", "7800.00", "已关闭", "完整"),
    ("R202610-028", "英国", "京东国际", "平台代收差异", "2026-09-11", "2026-10-03", "合规专员", "21900.00", "已关闭", "部分缺失"),
    ("R202610-029", "德国", "天猫国际", "申报逾期", "2026-09-19", "2026-10-19", "税务代理对接人", "19800.00", "处理中", "缺失"),
    ("R202610-030", "澳大利亚", "独立站", "发票资料缺失", "2026-10-09", "2026-11-18", "财务法务专员", "5200.00", "未启动", "完整"),
]

# ---------- 计算层：全部数字由输入实算 ----------
RISKS = []
for idx, row in enumerate(RISK_INPUT, 1):
    rid, region, channel, rtype, found, due, role, amount, status, ev_status = row
    found_d, due_d = dt(found), dt(due)
    principal = money(amount)
    overdue_days = (REPORT_DATE - due_d).days
    if status == "已关闭":
        state = "已关闭"
    elif overdue_days <= 0:
        state = "未逾期"
    elif overdue_days <= 7:
        state = "逾期1-7天"
    elif overdue_days <= 14:
        state = "逾期8-14天"
    elif overdue_days <= 30:
        state = "逾期15-30天"
    else:
        state = "逾期30天以上"

    exposure_score = min(Decimal("35"), money(principal / Decimal("3000")))
    overdue_score = Decimal(min(25, max(overdue_days, 0)))
    type_score = Decimal(RISK_TYPES[rtype]["severity"])
    region_score = Decimal(REGIONS[region]["weight"])
    channel_score = Decimal(CHANNELS[channel]["complexity"])
    evidence_score = Decimal(EVIDENCE_SCORE[ev_status])
    score = money(exposure_score + overdue_score + type_score + region_score + channel_score + evidence_score)
    grade = "高风险" if score >= Decimal("70") else "中风险" if score >= Decimal("45") else "低风险"

    penalty = money(principal * REGIONS[region]["penalty_rate"] * Decimal(max(overdue_days, 0)))
    total_exposure = money(principal + penalty)
    exposure_scope = "关闭事项" if status == "已关闭" else "在办事项"

    if status == "已关闭":
        escalation = "关闭归档"
    elif score >= Decimal("75") or overdue_days > 30 or principal >= Decimal("60000"):
        escalation = "L3财务总监升级"
    elif score >= Decimal("55") or overdue_days >= 15 or principal >= Decimal("25000"):
        escalation = "L2税务经理升级"
    else:
        escalation = "L1税务专员跟踪"

    if status == "已关闭":
        recommendation = "D级-归档复核"
    elif escalation == "L3财务总监升级" or overdue_days > 21:
        recommendation = "A级-立即清零"
    elif escalation == "L2税务经理升级" or score >= Decimal("55"):
        recommendation = "B级-限期整改"
    else:
        recommendation = "C级-常规跟踪"
    deadline = {"A级-立即清零": "3个工作日", "B级-限期整改": "7个工作日",
                "C级-常规跟踪": "下一月度台账", "D级-归档复核": "月度抽样复核"}[recommendation]
    if escalation == "关闭归档":
        lead_role = "税务专员"
    elif escalation == "L3财务总监升级":
        lead_role = "财务总监"
    elif escalation == "L2税务经理升级":
        lead_role = "税务经理"
    else:
        lead_role = role

    triggers = []
    if status == "已关闭":
        triggers.append("原状态已关闭")
    if score >= Decimal("75"):
        triggers.append("风险分值≥75")
    elif score >= Decimal("55"):
        triggers.append("风险分值≥55")
    if overdue_days > 30:
        triggers.append("逾期>30天")
    elif overdue_days > 21:
        triggers.append("逾期>21天")
    elif overdue_days >= 15:
        triggers.append("逾期≥15天")
    if principal >= Decimal("60000"):
        triggers.append("本金敞口≥60000元")
    elif principal >= Decimal("25000"):
        triggers.append("本金敞口≥25000元")
    trigger_text = "；".join(triggers) if triggers else "未触发升级阈值"
    if recommendation == "A级-立即清零":
        action = "冻结责任事项新增递延，3个工作日内完成申报/缴款/差异调账清零并回传凭证。"
    elif recommendation == "B级-限期整改":
        action = "7个工作日内补齐证据、复核税额并完成责任角色签批，逾期未闭环即升级。"
    elif recommendation == "C级-常规跟踪":
        action = "纳入下一月度台账滚动复核，按截止日倒排提醒并保持证据链完整。"
    else:
        action = "归档凭证并纳入月度抽样复核；若抽检发现差异，重开风险事项。"
    migration_note = f"原状态={status}；报告基准日较截止日相差{overdue_days}天，状态机判定为{state}。"

    RISKS.append(dict(
        idx=idx, id=rid, region=region, channel=channel, type=rtype, found=found_d, due=due_d,
        role=role, principal=principal, status=status, evidence_status=ev_status,
        evidence_id=f"EV-202610-{idx:03d}", overdue_days=overdue_days, state=state,
        exposure_score=exposure_score, overdue_score=overdue_score, type_score=type_score,
        region_score=region_score, channel_score=channel_score, evidence_score=evidence_score,
        score=score, grade=grade, penalty=penalty, total_exposure=total_exposure,
        exposure_scope=exposure_scope, escalation=escalation, recommendation=recommendation,
        deadline=deadline, lead_role=lead_role, trigger_text=trigger_text,
        action=action, migration_note=migration_note,
    ))

STATE_CNT = Counter(r["state"] for r in RISKS)
GRADE_CNT = Counter(r["grade"] for r in RISKS)
ESC_CNT = Counter(r["escalation"] for r in RISKS)
REC_CNT = Counter(r["recommendation"] for r in RISKS)
EV_CNT = Counter(r["evidence_status"] for r in RISKS)
STATUS_CNT = Counter(r["status"] for r in RISKS)
TYPE_CNT = Counter(r["type"] for r in RISKS)
REGION_CNT = Counter(r["region"] for r in RISKS)
CHANNEL_CNT = Counter(r["channel"] for r in RISKS)

PRINCIPAL_TOTAL = sum((r["principal"] for r in RISKS), Decimal("0.00"))
PENALTY_TOTAL = sum((r["penalty"] for r in RISKS), Decimal("0.00"))
EXPOSURE_TOTAL = sum((r["total_exposure"] for r in RISKS), Decimal("0.00"))
OPEN_PRINCIPAL = sum((r["principal"] for r in RISKS if r["status"] != "已关闭"), Decimal("0.00"))
CLOSED_PRINCIPAL = PRINCIPAL_TOTAL - OPEN_PRINCIPAL
OPEN_EXPOSURE = sum((r["total_exposure"] for r in RISKS if r["status"] != "已关闭"), Decimal("0.00"))
CLOSED_EXPOSURE = EXPOSURE_TOTAL - OPEN_EXPOSURE

def aggregate_by(key):
    out = []
    for name in (REGION_NAMES if key == "region" else CHANNEL_NAMES if key == "channel" else TYPE_NAMES):
        rows = [r for r in RISKS if r[key] == name]
        out.append({
            "name": name, "count": len(rows),
            "principal": sum((r["principal"] for r in rows), Decimal("0.00")),
            "penalty": sum((r["penalty"] for r in rows), Decimal("0.00")),
            "total": sum((r["total_exposure"] for r in rows), Decimal("0.00")),
        })
    return out

REGION_SUM = aggregate_by("region")
CHANNEL_SUM = aggregate_by("channel")
TYPE_SUM = aggregate_by("type")
REGION_DIFF = money(sum((x["total"] for x in REGION_SUM), Decimal("0.00")) - EXPOSURE_TOTAL)
CHANNEL_DIFF = money(sum((x["total"] for x in CHANNEL_SUM), Decimal("0.00")) - EXPOSURE_TOTAL)
TYPE_DIFF = money(sum((x["total"] for x in TYPE_SUM), Decimal("0.00")) - EXPOSURE_TOTAL)
BALANCE_DIFF = money(PRINCIPAL_TOTAL + PENALTY_TOTAL - EXPOSURE_TOTAL)

assert len(RISKS) == 30
assert len(set(r["region"] for r in RISKS)) == 6
assert len(set(r["channel"] for r in RISKS)) == 4
assert len(set(r["type"] for r in RISKS)) == 8
assert sum(STATE_CNT.values()) == sum(GRADE_CNT.values()) == sum(ESC_CNT.values()) == sum(REC_CNT.values()) == 30
assert sum(TYPE_CNT.values()) == sum(REGION_CNT.values()) == sum(CHANNEL_CNT.values()) == sum(EV_CNT.values()) == 30
assert (REGION_DIFF, CHANNEL_DIFF, TYPE_DIFF, BALANCE_DIFF) == (Decimal("0.00"),) * 4
for r in RISKS:
    assert r["found"] <= r["due"], r["id"]
    assert r["evidence_status"] in EVIDENCE_SCORE
    if r["status"] != "已关闭":
        assert r["overdue_days"] not in (0, 7, 14, 21, 30), (r["id"], r["overdue_days"])
print("risks=30 principal=", PRINCIPAL_TOTAL, "penalty=", PENALTY_TOTAL, "exposure=", EXPOSURE_TOTAL)
print("state:", dict(STATE_CNT), "grade:", dict(GRADE_CNT), "esc:", dict(ESC_CNT), "rec:", dict(REC_CNT))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2 = "0.00"
PCT6 = "0.000000%"
INT = "#,##0"
INTG = "0.000000"
DATEFMT = "yyyy-mm-dd"

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name)
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sheet_map = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (sheet, coord), value in CACHE.items():
        byfile.setdefault(sheet_map[sheet], {})[coord] = value
    for filename, values in byfile.items():
        root = ET.fromstring(files[filename])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in values:
                continue
            value = values[c.attrib["r"]]
            if isinstance(value, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(value) if isinstance(value, str) else repr(float(value))
        files[filename] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    CACHE.clear()

def validate_cached_file(path):
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=False)
    errors = []
    max_error = 0.0
    missing = []
    for (sheet, coord), expected in EXPECT.items():
        got = wbv[sheet][coord].value
        if got is None:
            missing.append((sheet, coord, expected))
            continue
        if isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got))
        else:
            if isinstance(got, (date, datetime)):
                got = float(to_excel(got))
            diff = abs(float(got) - float(expected))
            max_error = max(max_error, diff)
            if diff != 0:
                errors.append((sheet, coord, expected, got))
    assert not missing, missing[:10]
    assert not errors, errors[:10]
    return max_error

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]

def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    # Excel ROUND uses decimal half-away-from-zero semantics; compensate binary floating noise.
    adjusted = float(value) + (1e-10 if float(value) >= 0 else -1e-10)
    return float(Decimal(str(adjusted)).quantize(quantum, rounding=ROUND_HALF_UP))

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")

def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)

def split_concat(expr):
    parts = []
    depth = 0
    in_string = False
    start = 0
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "&" and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return "".join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f"__L{len(literals) - 1}__"
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace("_xlfn.STDEV.S", "STDEV_S")
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace("$", "")
        last = match.group(3) or match.group(5)
        if last:
            return f"CELL({sheet!r},{first!r},{last.replace('$', '')!r})"
        return f"CELL({sheet!r},{first!r})"
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace("<>", "!=")
    expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
    expr = re.sub(r"\bFALSE\b", "False", expr)
    expr = re.sub(r"\bTRUE\b", "True", expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f"__L{i}__", literal)

    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith("="):
            if key in stack:
                raise ValueError("circular formula " + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw

    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f"{address}:{end}"]])
        return cell_value(sheet, address)

    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5

    env = {
        "CELL": cell,
        "IF": lambda condition, yes, no: yes if condition else no,
        "IFERROR": lambda value, fallback: value,
        "AND": lambda *args: all(flatten(args)),
        "OR": lambda *args: any(flatten(args)),
        "ROUND": xl_round,
        "SUM": lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        "COUNTIF": xcountif,
        "COUNTIFS": xcountifs,
        "SUMIF": xsumif,
        "SUMIFS": xsumifs,
        "COUNTA": lambda *args: sum(1 for v in flatten(args) if v not in (None, "")),
        "AVERAGE": lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        "MIN": lambda *args: min(flatten(args)),
        "MAX": lambda *args: max(flatten(args)),
        "STDEV_S": stdev_s,
        "ABS": abs,
        "VLOOKUP": xvlookup,
        "LEN": lambda value: len(excel_text(value)),
    }
    return eval(expr, {"__builtins__": {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == "f"]
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff != 0:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments：只含输入、口径与规则，不含计算结果 ----------
ATT_FILES = [
    "附件01_月度税务风险跟踪任务书与口径.xlsx",
    "附件02_跨境税务风险事项台账_2026-10.xlsx",
    "附件03_风险证据登记与完备性台账.xlsx",
    "附件04_区域渠道税务参数与责任矩阵.xlsx",
    "附件05_状态机升级规则与跟踪分级矩阵.xlsx",
]
DEL_FILE = "跨境事业部月度税务风险跟踪报告_2026-10.xlsx"

# 附件01：任务书与统一口径
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "跟踪任务书", f"{ENTITY} · 跨境事业部月度税务风险跟踪任务书", ["项目", "内容"], [
    ["跟踪主体", f"{COMPANY}（品牌：{ENTITY}）跨境事业部"],
    ["跟踪性质", "2026-10月结后的常规月度税务风险台账；非大促清零专项"],
    ["覆盖区域", "美国加州、美国德州、美国纽约州、英国、德国、澳大利亚，共6个区域"],
    ["覆盖渠道", "天猫国际、京东国际、抖音跨境、独立站，共4个渠道"],
    ["台账粒度", "30笔风险事项；逐笔列示风险编号、区域、渠道、事项类型、发现日、截止日、责任角色、敞口税额、状态、证据编号"],
    ["报告基准日", REPORT_DATE.isoformat()],
    ["输出文件", DEL_FILE],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 118])
sheet_table(wb, "统一核算口径", f"{ENTITY} · 税务风险跟踪统一核算口径", ["口径项", "规则", "说明"], [
    ["逾期天数", "报告基准日-截止日；正数为已逾期，0或负数为未逾期", "日期按自然日差值计算，不使用工作日"],
    ["状态机", "原状态=已关闭则进入已关闭；否则按逾期天数迁移", "开放事项不因处理中/待复核而免除逾期判定"],
    ["本金敞口", "台账登记的敞口税额", "单位人民币元，保留2位小数"],
    ["滞纳敞口", "本金敞口×区域日滞纳率×MAX(逾期天数,0)", "未逾期事项滞纳敞口为0"],
    ["总敞口", "本金敞口+滞纳敞口", "分项合计必须等于总额"],
    ["风险分值", "敞口评分+逾期评分+类型严重度+区域权重+渠道复杂度+证据完备性", "满分100分；所有分项规则见附件05"],
    ["金额精度", "Decimal+ROUND_HALF_UP保留2位小数", "百分比展示保留6位小数"],
    ["计数闭合", "状态机、风险等级、升级判定、建议分级各分布合计=30", "任一计数不闭合即判定交付失败"],
    ["金额勾稽", "区域、渠道、事项类型三个维度总敞口合计均=台账总敞口", "勾稽差必须等于0.00"],
], [20, 62, 72])
sheet_table(wb, "输入输出边界", f"{ENTITY} · 输入输出边界", ["边界项", "纳入", "排除"], [
    ["业务范围", "跨境事业部2026-10月结后常规台账", "双11大促专项清零、大促订单峰值专项复盘"],
    ["区域范围", "6个既定区域", "未进入台账的新市场试价区域"],
    ["渠道范围", "4个既定跨境销售渠道", "线下门店与国内一般贸易渠道"],
    ["风险类型", "申报、缴税、税率、平台代收、注册阈值、退税留痕、发票资料、跨境退款调整", "非税务法律争议与商业坏账"],
    ["证据口径", "证据编号与证据登记台账一一对应", "未登记证据编号的口头说明"],
], [20, 72, 72])
wb.save(os.path.join(ATT, ATT_FILES[0]))

# 附件02：30笔风险事项台账
wb = openpyxl.Workbook()
wb.remove(wb.active)
ledger_rows = []
for r in RISKS:
    ledger_rows.append([
        r["id"], r["region"], r["channel"], r["type"], r["found"], r["due"], r["role"],
        f2(r["principal"]), r["status"], r["evidence_id"],
    ])
sheet_table(wb, "风险事项台账", f"{ENTITY} · 跨境事业部2026-10税务风险事项台账",
    ["风险编号", "区域", "渠道", "事项类型", "发现日", "截止日", "责任角色", "敞口税额", "状态", "证据编号"],
    ledger_rows, [16, 14, 12, 16, 13, 13, 18, 14, 14, 16],
    {5: DATEFMT, 6: DATEFMT, 8: NUM2},
    ["敞口税额为本金口径，单位人民币元；截止日为责任事项应完成日期；证据编号关联附件03。"])
sheet_table(wb, "字段字典", f"{ENTITY} · 风险事项台账字段字典", ["字段", "定义", "填制要求"], [
    ["风险编号", "月度风险事项唯一编号", "R202610-三位序号，不重复"],
    ["区域", "税务义务所属国家/州", "仅限6个覆盖区域"],
    ["渠道", "产生风险事项的销售渠道", "仅限4个覆盖渠道"],
    ["事项类型", "风险事项税务分类", "仅限附件05列示的8类"],
    ["发现日", "风险首次识别日期", "不得晚于截止日"],
    ["截止日", "应完成整改、申报或复核的日期", "用于计算逾期天数"],
    ["责任角色", "当前责任岗位", "使用岗位名称，不使用个人姓名"],
    ["敞口税额", "风险涉及的本金税额", "人民币元，保留2位小数"],
    ["状态", "台账登记处理状态", "未启动/处理中/待复核/已整改待核销/已关闭"],
    ["证据编号", "证据链唯一编号", "必须能在附件03检索"],
], [18, 56, 56])
wb.save(os.path.join(ATT, ATT_FILES[1]))

# 附件03：证据登记与完备性
EVIDENCE_TYPE = {
    "申报逾期": "申报回执与申报底稿",
    "缴税逾期": "缴税凭证与付款流水",
    "税率适用错误": "税则映射表与商品类目依据",
    "平台代收差异": "平台结算单与订单税额重算表",
    "注册阈值风险": "销售证据年化测算与仓储记录",
    "退税留痕缺失": "退税申请、批复与退税流水",
    "发票资料缺失": "发票、订单、物流与签收资料",
    "跨境退款调整": "退款流水与税额调整凭证",
}
CUSTODIAN = {
    "税务专员": "税务运营档案库", "税务经理": "税务管理档案库", "财务法务专员": "财务法务档案库",
    "合规专员": "合规证据库", "财务总监": "财务总监审批库", "税务代理对接人": "税务代理回传库",
}
wb = openpyxl.Workbook()
wb.remove(wb.active)
evidence_rows = []
for r in RISKS:
    evidence_rows.append([
        r["evidence_id"], r["id"], EVIDENCE_TYPE[r["type"]], r["region"], r["channel"],
        r["evidence_status"], r["found"], CUSTODIAN[r["role"]],
        "完整证据链" if r["evidence_status"] == "完整" else "需补正证据链" if r["evidence_status"] == "部分缺失" else "缺失关键证据",
    ])
sheet_table(wb, "证据登记台账", f"{ENTITY} · 税务风险证据登记与完备性台账",
    ["证据编号", "风险编号", "证据类型", "区域", "渠道", "收集状态", "登记日期", "保管库", "完备性说明"],
    evidence_rows, [16, 16, 32, 14, 12, 12, 13, 22, 26], {7: DATEFMT},
    ["收集状态为证据输入参数：完整/部分缺失/缺失；不得用口头说明替代登记证据。"])
sheet_table(wb, "证据完备性口径", f"{ENTITY} · 证据完备性口径", ["收集状态", "定义", "分值"], [
    ["完整", "关键凭证、来源系统记录、复核签批链路齐全", 10],
    ["部分缺失", "核心凭证存在但辅助证据或签批链路不完整", 5],
    ["缺失", "关键凭证缺失或无法追溯至来源系统", 0],
], [16, 78, 10], {3: INT})
sheet_table(wb, "证据类型映射", f"{ENTITY} · 风险类型与证据类型映射", ["事项类型", "必备证据类型", "核验重点"], [
    [k, EVIDENCE_TYPE[k], v["definition"]] for k, v in RISK_TYPES.items()
], [18, 42, 78])
wb.save(os.path.join(ATT, ATT_FILES[2]))

# 附件04：区域渠道参数与责任矩阵
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "区域税务参数", f"{ENTITY} · 覆盖区域税务参数", ["区域", "监管权重", "日滞纳率", "区域规则摘要"], [
    [name, REGIONS[name]["weight"], float(REGIONS[name]["penalty_rate"]), REGIONS[name]["rule"]] for name in REGION_NAMES
], [16, 12, 14, 62], {2: INT, 3: PCT6},
    ["监管权重与日滞纳率为本套台账的内置管理参数；日滞纳率以小数存储、以百分比格式展示。"])
sheet_table(wb, "渠道复杂度参数", f"{ENTITY} · 覆盖渠道复杂度参数", ["渠道", "渠道复杂度", "渠道证据特征"], [
    [name, CHANNELS[name]["complexity"], CHANNELS[name]["trait"]] for name in CHANNEL_NAMES
], [16, 14, 78], {2: INT})
sheet_table(wb, "责任角色矩阵", f"{ENTITY} · 风险跟踪责任角色矩阵", ["责任角色", "常规职责", "升级时职责"], [
    ["税务专员", "台账登记、截止日提醒、证据催收、常规差异复核", "提交整改底稿并跟踪关闭"],
    ["税务经理", "复核税额、判定升级、协调区域代理", "牵头L2整改并审批清零证据"],
    ["财务法务专员", "发票、退款、合同与法务证据核验", "补足财务法务证据链"],
    ["合规专员", "平台代收、注册阈值与合规规则映射", "确认监管口径与整改边界"],
    ["财务总监", "重大税额与重大逾期事项监督", "牵头L3处置并批准资源投入"],
    ["税务代理对接人", "海外申报、缴款、代理回执催收", "协调代理加急办理并回传凭证"],
], [18, 64, 64])
wb.save(os.path.join(ATT, ATT_FILES[3]))

# 附件05：状态机、评分、升级与建议规则
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "状态机规则", f"{ENTITY} · 逾期状态机规则", ["状态机判定", "适用条件", "管理含义"], [
    ["已关闭", "原状态=已关闭", "不再占用在办跟踪资源，仅归档抽样"],
    ["未逾期", "开放事项且逾期天数≤0", "截止日未届满，常规提醒"],
    ["逾期1-7天", "开放事项且1≤逾期天数≤7", "短期逾期，责任角色限期处理"],
    ["逾期8-14天", "开放事项且8≤逾期天数≤14", "中度逾期，需经理复核"],
    ["逾期15-30天", "开放事项且15≤逾期天数≤30", "严重逾期，触发升级评估"],
    ["逾期30天以上", "开放事项且逾期天数>30", "失控逾期，触发高优先级处置"],
], [18, 46, 72])
sheet_table(wb, "风险分值规则", f"{ENTITY} · 风险分值计算规则", ["分项", "计算规则", "满分"], [
    ["敞口评分", "MIN(35, ROUND(本金敞口/3000, 2))", 35],
    ["逾期评分", "MIN(25, MAX(逾期天数, 0))", 25],
    ["类型严重度", "按事项类型映射6-15分中的既定分值", 15],
    ["区域权重", "按区域监管复杂度映射6-10分", 10],
    ["渠道复杂度", "按渠道证据复杂度映射3-5分", 5],
    ["证据完备性", "完整=10、部分缺失=5、缺失=0", 10],
    ["风险分值", "六项分项求和后保留2位小数", 100],
    ["风险等级", "≥70高风险；≥45且<70中风险；<45低风险", "互斥分档"],
], [20, 82, 16])
sheet_table(wb, "类型严重度", f"{ENTITY} · 事项类型严重度参数", ["事项类型", "严重度分值", "类型定义"], [
    [name, RISK_TYPES[name]["severity"], RISK_TYPES[name]["definition"]] for name in TYPE_NAMES
], [20, 14, 82], {2: INT})
sheet_table(wb, "升级规则矩阵", f"{ENTITY} · 升级规则判定矩阵", ["升级判定", "触发条件", "牵头角色"], [
    ["关闭归档", "原状态=已关闭", "税务专员"],
    ["L3财务总监升级", "开放事项且风险分值≥75，或逾期>30天，或本金敞口≥60000元", "财务总监"],
    ["L2税务经理升级", "未达L3；且风险分值≥55，或逾期≥15天，或本金敞口≥25000元", "税务经理"],
    ["L1税务专员跟踪", "未触发关闭、L3、L2任一条件", "台账责任角色"],
], [22, 92, 20])
sheet_table(wb, "跟踪建议规则", f"{ENTITY} · 跟踪建议分级规则", ["建议分级", "适用条件", "建议完成时限", "输出动作"], [
    ["A级-立即清零", "L3财务总监升级，或逾期>21天", "3个工作日", "完成申报/缴款/差异调账清零并回传凭证"],
    ["B级-限期整改", "未达A级；L2税务经理升级或风险分值≥55", "7个工作日", "补齐证据、复核税额并完成签批"],
    ["C级-常规跟踪", "未触发A/B/D条件", "下一月度台账", "滚动复核并按截止日倒排提醒"],
    ["D级-归档复核", "原状态=已关闭", "月度抽样复核", "归档凭证并抽样检查"],
], [18, 58, 18, 72])
wb.save(os.path.join(ATT, ATT_FILES[4]))
print("attachments saved", len(ATT_FILES))

# ---------- deliverable：真实公式 + OOXML缓存 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "跟踪结论总览"
ws.cell(1, 1, f"{ENTITY} · 跨境事业部2026-10月度税务风险跟踪报告").font = TF
ws.merge_cells("A1:C1")
params = [
    (3, "报告基准日", REPORT_DATE, DATEFMT),
    (4, "台账事项数", 30, INT),
    (5, "敞口评分满分", 35, INT),
    (6, "逾期评分满分", 25, INT),
    (7, "高风险分值阈值", 70, INT),
    (8, "L3分值阈值", 75, INT),
    (9, "L3逾期天数阈值", 30, INT),
    (10, "L3本金敞口阈值", 60000, NUM2),
    (11, "L2分值阈值", 55, INT),
    (12, "L2逾期天数阈值", 15, INT),
    (13, "L2本金敞口阈值", 25000, NUM2),
    (14, "A级逾期天数阈值", 21, INT),
    (15, "金额小数位", 2, INT),
]
for row, label, value, fmt in params:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, value, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1):
    put(ws, 18, j, h, bold=True, fill=HDR)

REGION_COUNT_FORMULA = "=SUM(" + ",".join(f'COUNTIF(\'台账底稿\'!$B$5:$B$34,"{x}")' for x in REGION_NAMES) + ")"
overview_rows = [
    (19, "台账事项数", "=COUNTA('台账底稿'!A5:A34)", 30, INT, "30笔风险事项"),
    (20, "区域分布闭合数", REGION_COUNT_FORMULA, 30, INT, "6区域计数合计"),
    (21, "未逾期", '=COUNTIF(\'逾期状态机判定\'!H4:H33,"未逾期")', STATE_CNT["未逾期"], INT, "开放且截止日未届满"),
    (22, "逾期1-7天", '=COUNTIF(\'逾期状态机判定\'!H4:H33,"逾期1-7天")', STATE_CNT["逾期1-7天"], INT, "短期逾期"),
    (23, "逾期8-14天", '=COUNTIF(\'逾期状态机判定\'!H4:H33,"逾期8-14天")', STATE_CNT["逾期8-14天"], INT, "中度逾期"),
    (24, "逾期15-30天", '=COUNTIF(\'逾期状态机判定\'!H4:H33,"逾期15-30天")', STATE_CNT["逾期15-30天"], INT, "严重逾期"),
    (25, "逾期30天以上", '=COUNTIF(\'逾期状态机判定\'!H4:H33,"逾期30天以上")', STATE_CNT["逾期30天以上"], INT, "失控逾期"),
    (26, "已关闭", '=COUNTIF(\'逾期状态机判定\'!H4:H33,"已关闭")', STATE_CNT["已关闭"], INT, "归档事项"),
    (27, "状态机分布合计", "=SUM(B21:B26)", 30, INT, "六类互斥"),
    (28, "高风险", '=COUNTIF(\'风险分值计算\'!O4:O33,"高风险")', GRADE_CNT["高风险"], INT, "风险分值≥70"),
    (29, "中风险", '=COUNTIF(\'风险分值计算\'!O4:O33,"中风险")', GRADE_CNT["中风险"], INT, "45≤风险分值<70"),
    (30, "低风险", '=COUNTIF(\'风险分值计算\'!O4:O33,"低风险")', GRADE_CNT["低风险"], INT, "风险分值<45"),
    (31, "风险等级合计", "=SUM(B28:B30)", 30, INT, "三类互斥"),
    (32, "L1税务专员跟踪", '=COUNTIF(\'升级规则判定\'!G4:G33,"L1税务专员跟踪")', ESC_CNT["L1税务专员跟踪"], INT, "常规跟踪"),
    (33, "L2税务经理升级", '=COUNTIF(\'升级规则判定\'!G4:G33,"L2税务经理升级")', ESC_CNT["L2税务经理升级"], INT, "经理牵头"),
    (34, "L3财务总监升级", '=COUNTIF(\'升级规则判定\'!G4:G33,"L3财务总监升级")', ESC_CNT["L3财务总监升级"], INT, "总监牵头"),
    (35, "关闭归档", '=COUNTIF(\'升级规则判定\'!G4:G33,"关闭归档")', ESC_CNT["关闭归档"], INT, "关闭事项"),
    (36, "升级判定合计", "=SUM(B32:B35)", 30, INT, "四类互斥"),
    (37, "A级-立即清零", '=COUNTIF(\'跟踪建议分级\'!G4:G33,"A级-立即清零")', REC_CNT["A级-立即清零"], INT, "3个工作日"),
    (38, "B级-限期整改", '=COUNTIF(\'跟踪建议分级\'!G4:G33,"B级-限期整改")', REC_CNT["B级-限期整改"], INT, "7个工作日"),
    (39, "C级-常规跟踪", '=COUNTIF(\'跟踪建议分级\'!G4:G33,"C级-常规跟踪")', REC_CNT["C级-常规跟踪"], INT, "下一月度台账"),
    (40, "D级-归档复核", '=COUNTIF(\'跟踪建议分级\'!G4:G33,"D级-归档复核")', REC_CNT["D级-归档复核"], INT, "月度抽样复核"),
    (41, "建议分级合计", "=SUM(B37:B40)", 30, INT, "四级互斥"),
    (42, "本金敞口合计", "='敞口量化测算'!F35", f2(PRINCIPAL_TOTAL), NUM2, "台账本金实算"),
    (43, "滞纳敞口合计", "='敞口量化测算'!J35", f2(PENALTY_TOTAL), NUM2, "本金×日滞纳率×逾期天数"),
    (44, "总敞口合计", "='敞口量化测算'!K35", f2(EXPOSURE_TOTAL), NUM2, "本金+滞纳"),
    (45, "在办事项本金", '=SUMIFS(\'敞口量化测算\'!F4:F33,\'敞口量化测算\'!L4:L33,"在办事项")', f2(OPEN_PRINCIPAL), NUM2, "未关闭事项"),
    (46, "关闭事项本金", '=SUMIFS(\'敞口量化测算\'!F4:F33,\'敞口量化测算\'!L4:L33,"关闭事项")', f2(CLOSED_PRINCIPAL), NUM2, "已关闭事项"),
    (47, "金额勾稽差", "=ROUND(B44-B42-B43,2)", 0.0, NUM2, "总敞口-本金-滞纳，必须为0"),
    (48, "金额勾稽结果", '=IF(ABS(B47)<0.005,"通过","失败")', "通过", None, "勾稽差容差0.005"),
]
for row, label, formula, expected, fmt, note in overview_rows:
    put(ws, row, 1, label)
    put(ws, row, 2, (formula, expected), fmt=fmt)
    put(ws, row, 3, note)
autowidth(ws, [28, 20, 62])
wrap_all(ws, 1)

# 逾期状态机判定
ws = wb.create_sheet("逾期状态机判定")
headers = ["风险编号", "区域", "渠道", "原状态", "截止日", "报告基准日", "逾期天数", "状态机判定", "迁移说明"]
ws.cell(1, 1, f"{ENTITY} · 逾期天数驱动状态机判定").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, r in enumerate(RISKS):
    row = 4 + i
    src = 5 + i
    overdue_formula = f"=ROUND(F{row}-E{row},0)"
    state_formula = (f'=IF(D{row}="已关闭","已关闭",IF(G{row}<=0,"未逾期",IF(G{row}<=7,"逾期1-7天",'
                     f'IF(G{row}<=14,"逾期8-14天",IF(G{row}<=30,"逾期15-30天","逾期30天以上")))))')
    vals = [
        (f"='台账底稿'!A{src}", r["id"]),
        (f"='台账底稿'!B{src}", r["region"]),
        (f"='台账底稿'!C{src}", r["channel"]),
        (f"='台账底稿'!I{src}", r["status"]),
        (f"='台账底稿'!F{src}", float(to_excel(r["due"]))),
        ("='跟踪结论总览'!$B$3", float(to_excel(REPORT_DATE))),
        (overdue_formula, r["overdue_days"]),
        (state_formula, r["state"]),
        r["migration_note"],
    ]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=DATEFMT if j in (5, 6) else INT if j == 7 else None)
ws.cell(36, 1, "状态机分布").font = TF
ws.merge_cells("A36:C36")
for j, h in enumerate(["状态机判定", "笔数", "占比"], 1):
    put(ws, 37, j, h, bold=True, fill=HDR)
for i, state in enumerate(STATE_ORDER, 38):
    put(ws, i, 1, state)
    put(ws, i, 2, (f'=COUNTIF(H4:H33,"{state}")', STATE_CNT[state]), fmt=INT)
    put(ws, i, 3, (f"=B{i}/30", STATE_CNT[state] / 30), fmt=PCT6)
put(ws, 44, 1, "合计", bold=True)
put(ws, 44, 2, ("=SUM(B38:B43)", 30), fmt=INT, bold=True)
put(ws, 44, 3, ("=B44/30", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [16, 14, 12, 14, 13, 13, 11, 16, 82])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 敞口量化测算
ws = wb.create_sheet("敞口量化测算")
headers = ["风险编号", "区域", "渠道", "事项类型", "原状态", "本金敞口", "逾期天数", "日滞纳率", "滞纳天数", "滞纳敞口", "总敞口", "事项口径"]
ws.cell(1, 1, f"{ENTITY} · 税额敞口量化测算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, r in enumerate(RISKS):
    row = 4 + i
    src = 5 + i
    vals = [
        (f"='台账底稿'!A{src}", r["id"]),
        (f"='台账底稿'!B{src}", r["region"]),
        (f"='台账底稿'!C{src}", r["channel"]),
        (f"='台账底稿'!D{src}", r["type"]),
        (f"='台账底稿'!I{src}", r["status"]),
        (f"='台账底稿'!H{src}", f2(r["principal"])),
        (f"='逾期状态机判定'!G{row}", r["overdue_days"]),
        (f"=VLOOKUP(B{row},'台账底稿'!$D$39:$G$44,3,FALSE)", float(REGIONS[r["region"]]["penalty_rate"])),
        (f"=MAX(G{row},0)", max(r["overdue_days"], 0)),
        (f"=ROUND(F{row}*H{row}*I{row},2)", f2(r["penalty"])),
        (f"=ROUND(F{row}+J{row},2)", f2(r["total_exposure"])),
        (f'=IF(E{row}="已关闭","关闭事项","在办事项")', r["exposure_scope"]),
    ]
    for j, v in enumerate(vals, 1):
        fmt = NUM2 if j in (6, 10, 11) else PCT6 if j == 8 else INT if j in (7, 9) else None
        put(ws, row, j, v, fmt=fmt)
put(ws, 35, 1, "合计", bold=True)
put(ws, 35, 2, ("=COUNTA(A4:A33)", 30), fmt=INT, bold=True)
put(ws, 35, 6, ("=ROUND(SUM(F4:F33),2)", f2(PRINCIPAL_TOTAL)), fmt=NUM2, bold=True)
put(ws, 35, 10, ("=ROUND(SUM(J4:J33),2)", f2(PENALTY_TOTAL)), fmt=NUM2, bold=True)
put(ws, 35, 11, ("=ROUND(SUM(K4:K33),2)", f2(EXPOSURE_TOTAL)), fmt=NUM2, bold=True)

ws.cell(38, 1, "按区域汇总").font = TF
for j, h in enumerate(["区域", "事项数", "本金敞口", "滞纳敞口", "总敞口"], 1):
    put(ws, 39, j, h, bold=True, fill=HDR)
for row, item in enumerate(REGION_SUM, 40):
    put(ws, row, 1, item["name"])
    put(ws, row, 2, (f'=COUNTIF($B$4:$B$33,"{item["name"]}")', item["count"]), fmt=INT)
    put(ws, row, 3, (f'=ROUND(SUMIFS($F$4:$F$33,$B$4:$B$33,"{item["name"]}"),2)', f2(item["principal"])), fmt=NUM2)
    put(ws, row, 4, (f'=ROUND(SUMIFS($J$4:$J$33,$B$4:$B$33,"{item["name"]}"),2)', f2(item["penalty"])), fmt=NUM2)
    put(ws, row, 5, (f'=ROUND(SUMIFS($K$4:$K$33,$B$4:$B$33,"{item["name"]}"),2)', f2(item["total"])), fmt=NUM2)

ws.cell(48, 1, "按渠道汇总").font = TF
for j, h in enumerate(["渠道", "事项数", "本金敞口", "滞纳敞口", "总敞口"], 1):
    put(ws, 49, j, h, bold=True, fill=HDR)
for row, item in enumerate(CHANNEL_SUM, 50):
    put(ws, row, 1, item["name"])
    put(ws, row, 2, (f'=COUNTIF($C$4:$C$33,"{item["name"]}")', item["count"]), fmt=INT)
    put(ws, row, 3, (f'=ROUND(SUMIFS($F$4:$F$33,$C$4:$C$33,"{item["name"]}"),2)', f2(item["principal"])), fmt=NUM2)
    put(ws, row, 4, (f'=ROUND(SUMIFS($J$4:$J$33,$C$4:$C$33,"{item["name"]}"),2)', f2(item["penalty"])), fmt=NUM2)
    put(ws, row, 5, (f'=ROUND(SUMIFS($K$4:$K$33,$C$4:$C$33,"{item["name"]}"),2)', f2(item["total"])), fmt=NUM2)

ws.cell(56, 1, "按事项类型汇总").font = TF
for j, h in enumerate(["事项类型", "事项数", "本金敞口", "滞纳敞口", "总敞口"], 1):
    put(ws, 57, j, h, bold=True, fill=HDR)
for row, item in enumerate(TYPE_SUM, 58):
    put(ws, row, 1, item["name"])
    put(ws, row, 2, (f'=COUNTIF($D$4:$D$33,"{item["name"]}")', item["count"]), fmt=INT)
    put(ws, row, 3, (f'=ROUND(SUMIFS($F$4:$F$33,$D$4:$D$33,"{item["name"]}"),2)', f2(item["principal"])), fmt=NUM2)
    put(ws, row, 4, (f'=ROUND(SUMIFS($J$4:$J$33,$D$4:$D$33,"{item["name"]}"),2)', f2(item["penalty"])), fmt=NUM2)
    put(ws, row, 5, (f'=ROUND(SUMIFS($K$4:$K$33,$D$4:$D$33,"{item["name"]}"),2)', f2(item["total"])), fmt=NUM2)

ws.cell(68, 1, "金额勾稽").font = TF
for j, h in enumerate(["勾稽项", "差异", "结果", "说明"], 1):
    put(ws, 69, j, h, bold=True, fill=HDR)
for row, (name, formula, note) in enumerate([
    ("区域维度合计-总敞口", "=ROUND(SUM(E40:E45)-K35,2)", "6区域合计必须等于总敞口"),
    ("渠道维度合计-总敞口", "=ROUND(SUM(E50:E53)-K35,2)", "4渠道合计必须等于总敞口"),
    ("类型维度合计-总敞口", "=ROUND(SUM(E58:E65)-K35,2)", "8类型合计必须等于总敞口"),
    ("本金+滞纳-总敞口", "=ROUND(F35+J35-K35,2)", "总敞口构成必须闭合"),
], 70):
    put(ws, row, 1, name)
    put(ws, row, 2, (formula, 0.0), fmt=NUM2)
    put(ws, row, 3, (f'=IF(ABS(B{row})<0.005,"通过","失败")', "通过"))
    put(ws, row, 4, note)
autowidth(ws, [16, 14, 12, 16, 14, 14, 11, 12, 11, 14, 14, 12])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 风险分值计算
ws = wb.create_sheet("风险分值计算")
headers = ["风险编号", "区域", "渠道", "事项类型", "证据状态", "本金敞口", "逾期天数", "敞口评分", "逾期评分", "类型严重度", "区域权重", "渠道复杂度", "证据完备性", "风险分值", "风险等级"]
ws.cell(1, 1, f"{ENTITY} · 风险分值计算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 36
for i, r in enumerate(RISKS):
    row = 4 + i
    src = 5 + i
    vals = [
        (f"='台账底稿'!A{src}", r["id"]),
        (f"='台账底稿'!B{src}", r["region"]),
        (f"='台账底稿'!C{src}", r["channel"]),
        (f"='台账底稿'!D{src}", r["type"]),
        (f"='台账底稿'!K{src}", r["evidence_status"]),
        (f"='台账底稿'!H{src}", f2(r["principal"])),
        (f"='逾期状态机判定'!G{row}", r["overdue_days"]),
        (f"=MIN(35,ROUND(F{row}/3000,2))", float(r["exposure_score"])),
        (f"=MIN(25,MAX(G{row},0))", float(r["overdue_score"])),
        (f"=VLOOKUP(D{row},'台账底稿'!$A$39:$B$46,2,FALSE)", int(r["type_score"])),
        (f"=VLOOKUP(B{row},'台账底稿'!$D$39:$G$44,2,FALSE)", int(r["region_score"])),
        (f"=VLOOKUP(C{row},'台账底稿'!$I$39:$J$42,2,FALSE)", int(r["channel_score"])),
        (f"=VLOOKUP(E{row},'台账底稿'!$L$39:$M$41,2,FALSE)", int(r["evidence_score"])),
        (f"=ROUND(SUM(H{row}:M{row}),2)", float(r["score"])),
        (f'=IF(N{row}>=70,"高风险",IF(N{row}>=45,"中风险","低风险"))', r["grade"]),
    ]
    for j, v in enumerate(vals, 1):
        fmt = NUM2 if j in (6, 8, 9, 14) else INT if j in (7, 10, 11, 12, 13) else None
        put(ws, row, j, v, fmt=fmt)
ws.cell(36, 1, "风险等级分布").font = TF
ws.merge_cells("A36:C36")
for j, h in enumerate(["风险等级", "笔数", "占比"], 1):
    put(ws, 37, j, h, bold=True, fill=HDR)
for row, grade in enumerate(GRADE_ORDER, 38):
    put(ws, row, 1, grade)
    put(ws, row, 2, (f'=COUNTIF(O4:O33,"{grade}")', GRADE_CNT[grade]), fmt=INT)
    put(ws, row, 3, (f"=B{row}/30", GRADE_CNT[grade] / 30), fmt=PCT6)
put(ws, 41, 1, "合计", bold=True)
put(ws, 41, 2, ("=SUM(B38:B40)", 30), fmt=INT, bold=True)
put(ws, 41, 3, ("=B41/30", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [16, 14, 12, 16, 12, 14, 11, 11, 11, 12, 11, 12, 12, 11, 11])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 升级规则判定
ws = wb.create_sheet("升级规则判定")
headers = ["风险编号", "原状态", "逾期天数", "风险分值", "本金敞口", "状态机判定", "升级规则判定", "触发原因"]
ws.cell(1, 1, f"{ENTITY} · 升级规则判定").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, r in enumerate(RISKS):
    row = 4 + i
    src = 5 + i
    esc_formula = (f'=IF(B{row}="已关闭","关闭归档",'
                   f'IF(OR(D{row}>=75,C{row}>30,E{row}>=60000),"L3财务总监升级",'
                   f'IF(OR(D{row}>=55,C{row}>=15,E{row}>=25000),"L2税务经理升级","L1税务专员跟踪")))')
    vals = [
        (f"='台账底稿'!A{src}", r["id"]),
        (f"='台账底稿'!I{src}", r["status"]),
        (f"='逾期状态机判定'!G{row}", r["overdue_days"]),
        (f"='风险分值计算'!N{row}", float(r["score"])),
        (f"='台账底稿'!H{src}", f2(r["principal"])),
        (f"='逾期状态机判定'!H{row}", r["state"]),
        (esc_formula, r["escalation"]),
        r["trigger_text"],
    ]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j == 3 else NUM2 if j in (4, 5) else None)
ws.cell(36, 1, "升级判定分布").font = TF
ws.merge_cells("A36:C36")
for j, h in enumerate(["升级判定", "笔数", "占比"], 1):
    put(ws, 37, j, h, bold=True, fill=HDR)
for row, esc in enumerate(ESC_ORDER, 38):
    put(ws, row, 1, esc)
    put(ws, row, 2, (f'=COUNTIF(G4:G33,"{esc}")', ESC_CNT[esc]), fmt=INT)
    put(ws, row, 3, (f"=B{row}/30", ESC_CNT[esc] / 30), fmt=PCT6)
put(ws, 42, 1, "合计", bold=True)
put(ws, 42, 2, ("=SUM(B38:B41)", 30), fmt=INT, bold=True)
put(ws, 42, 3, ("=B42/30", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [16, 14, 11, 11, 14, 16, 20, 88])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 跟踪建议分级
ws = wb.create_sheet("跟踪建议分级")
headers = ["风险编号", "原状态", "升级判定", "逾期天数", "风险分值", "总敞口", "跟踪建议分级", "建议完成时限", "牵头角色", "跟踪动作"]
ws.cell(1, 1, f"{ENTITY} · 跟踪建议分级").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 36
for i, r in enumerate(RISKS):
    row = 4 + i
    src = 5 + i
    rec_formula = (f'=IF(B{row}="已关闭","D级-归档复核",'
                   f'IF(OR(C{row}="L3财务总监升级",D{row}>21),"A级-立即清零",'
                   f'IF(OR(C{row}="L2税务经理升级",E{row}>=55),"B级-限期整改","C级-常规跟踪")))')
    deadline_formula = (f'=IF(G{row}="A级-立即清零","3个工作日",IF(G{row}="B级-限期整改","7个工作日",'
                        f'IF(G{row}="C级-常规跟踪","下一月度台账","月度抽样复核")))')
    owner_formula = (f'=IF(C{row}="关闭归档","税务专员",IF(C{row}="L3财务总监升级","财务总监",'
                     f'IF(C{row}="L2税务经理升级","税务经理",\'台账底稿\'!G{src})))')
    vals = [
        (f"='台账底稿'!A{src}", r["id"]),
        (f"='台账底稿'!I{src}", r["status"]),
        (f"='升级规则判定'!G{row}", r["escalation"]),
        (f"='逾期状态机判定'!G{row}", r["overdue_days"]),
        (f"='风险分值计算'!N{row}", float(r["score"])),
        (f"='敞口量化测算'!K{row}", f2(r["total_exposure"])),
        (rec_formula, r["recommendation"]),
        (deadline_formula, r["deadline"]),
        (owner_formula, r["lead_role"]),
        r["action"],
    ]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j == 4 else NUM2 if j in (5, 6) else None)
ws.cell(36, 1, "跟踪建议分布").font = TF
ws.merge_cells("A36:C36")
for j, h in enumerate(["建议分级", "笔数", "占比"], 1):
    put(ws, 37, j, h, bold=True, fill=HDR)
for row, rec in enumerate(REC_ORDER, 38):
    put(ws, row, 1, rec)
    put(ws, row, 2, (f'=COUNTIF(G4:G33,"{rec}")', REC_CNT[rec]), fmt=INT)
    put(ws, row, 3, (f"=B{row}/30", REC_CNT[rec] / 30), fmt=PCT6)
put(ws, 42, 1, "合计", bold=True)
put(ws, 42, 2, ("=SUM(B38:B41)", 30), fmt=INT, bold=True)
put(ws, 42, 3, ("=B42/30", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [16, 14, 20, 11, 11, 14, 18, 16, 16, 88])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 台账底稿：公式唯一数据源；同时放入 lookup 参数表
ws = wb.create_sheet("台账底稿")
ws.cell(1, 1, f"{ENTITY} · 税务风险台账底稿与参数快照").font = TF
ws.merge_cells("A1:M1")
ws.cell(3, 1, "行5-34为30笔风险事项输入快照；行39起为风险类型、区域、渠道、证据完备性参数表。快照字段来自附件02-04，规则见附件05。").font = NF
ws.merge_cells("A3:M3")
base_headers = ["风险编号", "区域", "渠道", "事项类型", "发现日", "截止日", "责任角色", "敞口税额", "状态", "证据编号", "证据状态"]
for j, h in enumerate(base_headers, 1):
    put(ws, 4, j, h, bold=True, fill=HDR)
ws.row_dimensions[4].height = 34
for i, r in enumerate(RISKS):
    row = 5 + i
    vals = [r["id"], r["region"], r["channel"], r["type"], r["found"], r["due"], r["role"],
            f2(r["principal"]), r["status"], r["evidence_id"], r["evidence_status"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=DATEFMT if j in (5, 6) else NUM2 if j == 8 else None)

lookup_headers = [
    (1, "事项类型"), (2, "严重度"),
    (4, "区域"), (5, "监管权重"), (6, "日滞纳率"), (7, "区域规则摘要"),
    (9, "渠道"), (10, "渠道复杂度"),
    (12, "证据状态"), (13, "证据分值"),
]
for col, h in lookup_headers:
    put(ws, 38, col, h, bold=True, fill=HDR)
for i, name in enumerate(TYPE_NAMES, 39):
    put(ws, i, 1, name)
    put(ws, i, 2, RISK_TYPES[name]["severity"], fmt=INT)
for i, name in enumerate(REGION_NAMES, 39):
    put(ws, i, 4, name)
    put(ws, i, 5, REGIONS[name]["weight"], fmt=INT)
    put(ws, i, 6, float(REGIONS[name]["penalty_rate"]), fmt=PCT6)
    put(ws, i, 7, REGIONS[name]["rule"])
for i, name in enumerate(CHANNEL_NAMES, 39):
    put(ws, i, 9, name)
    put(ws, i, 10, CHANNELS[name]["complexity"], fmt=INT)
for i, name in enumerate(EVIDENCE_STATES, 39):
    put(ws, i, 12, name)
    put(ws, i, 13, EVIDENCE_SCORE[name], fmt=INT)
ws.cell(48, 1, "口径备注：证据状态在附件03登记；本底稿将其与风险编号连接后作为评分输入。金额单位人民币元，日期为Excel日期。").font = NF
ws.merge_cells("A48:M48")
autowidth(ws, [17, 14, 12, 17, 13, 13, 18, 14, 14, 16, 12, 12, 12])
wrap_all(ws, 1)
ws.freeze_panes = "A5"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与金额勾稽核验").font = TF
ws.merge_cells("A1:E1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "差异", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)

def count_sum_formula(range_expr, values):
    return "=SUM(" + ",".join(f'COUNTIF({range_expr},"{value}")' for value in values) + ")"

ledger_region_range = "'台账底稿'!$B$5:$B$34"
ledger_channel_range = "'台账底稿'!$C$5:$C$34"
ledger_type_range = "'台账底稿'!$D$5:$D$34"
ledger_ev_range = "'台账底稿'!$K$5:$K$34"
state_range = "'逾期状态机判定'!$H$4:$H$33"
grade_range = "'风险分值计算'!$O$4:$O$33"
esc_range = "'升级规则判定'!$G$4:$G$33"
rec_range = "'跟踪建议分级'!$G$4:$G$33"
check_rows = [
    ("台账底稿行数", "=COUNTA('台账底稿'!$A$5:$A$34)", 30, "30笔风险事项"),
    ("区域分布合计", count_sum_formula(ledger_region_range, REGION_NAMES), 30, "6区域计数闭合"),
    ("渠道分布合计", count_sum_formula(ledger_channel_range, CHANNEL_NAMES), 30, "4渠道计数闭合"),
    ("事项类型分布合计", count_sum_formula(ledger_type_range, TYPE_NAMES), 30, "8类事项计数闭合"),
    ("证据状态分布合计", count_sum_formula(ledger_ev_range, EVIDENCE_STATES), 30, "3类证据状态计数闭合"),
    ("状态机分布合计", count_sum_formula(state_range, STATE_ORDER), 30, "6类状态机互斥"),
    ("风险等级分布合计", count_sum_formula(grade_range, GRADE_ORDER), 30, "3档风险等级互斥"),
    ("升级判定分布合计", count_sum_formula(esc_range, ESC_ORDER), 30, "4类升级判定互斥"),
    ("建议分级分布合计", count_sum_formula(rec_range, REC_ORDER), 30, "4级跟踪建议互斥"),
    ("区域总敞口勾稽差", "=ROUND(SUM('敞口量化测算'!E40:E45)-'敞口量化测算'!K35,2)", 0.0, "区域合计-总敞口"),
    ("渠道总敞口勾稽差", "=ROUND(SUM('敞口量化测算'!E50:E53)-'敞口量化测算'!K35,2)", 0.0, "渠道合计-总敞口"),
    ("类型总敞口勾稽差", "=ROUND(SUM('敞口量化测算'!E58:E65)-'敞口量化测算'!K35,2)", 0.0, "类型合计-总敞口"),
    ("本金+滞纳-总敞口差", "=ROUND('敞口量化测算'!F35+'敞口量化测算'!J35-'敞口量化测算'!K35,2)", 0.0, "总敞口构成闭合"),
    ("台账本金-测算本金差", "=ROUND(SUM('台账底稿'!H5:H34)-'敞口量化测算'!F35,2)", 0.0, "底稿本金=测算本金"),
    ("在办+关闭本金-本金总额差", "=ROUND(SUMIFS('敞口量化测算'!F4:F33,'敞口量化测算'!L4:L33,\"在办事项\")+SUMIFS('敞口量化测算'!F4:F33,'敞口量化测算'!L4:L33,\"关闭事项\")-'敞口量化测算'!F35,2)", 0.0, "在办/关闭本金闭合"),
]
for row, (name, formula, expected, note) in enumerate(check_rows, 4):
    put(ws, row, 1, name)
    fmt = NUM2 if expected == 0.0 else INT
    put(ws, row, 2, (formula, float(expected)), fmt=fmt)
    put(ws, row, 3, expected, fmt=fmt)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0.0), fmt=NUM2)
    put(ws, row, 5, note)
zero_rows_end = 3 + len(check_rows)
put(ws, zero_rows_end + 1, 1, "零差异核验项数", bold=True)
put(ws, zero_rows_end + 1, 2, (f"=COUNTIF(D4:D{zero_rows_end},0)", len(check_rows)), fmt=INT, bold=True)
put(ws, zero_rows_end + 1, 3, len(check_rows), fmt=INT, bold=True)
put(ws, zero_rows_end + 1, 4, (f"=ROUND(B{zero_rows_end + 1}-C{zero_rows_end + 1},2)", 0.0), fmt=NUM2, bold=True)
put(ws, zero_rows_end + 1, 5, "前15项核验差异均为0")
notes = [
    "计数闭合：区域、渠道、事项类型、证据状态、状态机、风险等级、升级判定、建议分级均闭合到30笔。",
    "金额勾稽：区域、渠道、事项类型三个维度合计均等于总敞口；本金+滞纳=总敞口。",
    "报告基准日固定为2026-10-31；开放事项逾期天数不得落在状态机边界值上。",
    "本表所有公式结果均由台账底稿和参数快照复算，不硬编码结果。",
]
for row, note in enumerate(notes, zero_rows_end + 4):
    ws.cell(row, 1, note).font = NF
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
autowidth(ws, [30, 18, 14, 14, 66])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

formula_error = validate_formula_semantics(wb)
print("formula_semantics_max_error=", formula_error)
out = os.path.join(DEL, DEL_FILE)
save_cached(wb, out)
cached_error = validate_cached_file(out)
print("cached_readback_max_error=", cached_error)
assert formula_error == 0.0
assert cached_error == 0.0
print("saved", out)

# ---------- stats.json：数字自洽证据 ----------
def dec(x):
    return float(money(x))

stats = {
    "tid": TID,
    "entity": ENTITY,
    "company": COMPANY,
    "report_date": REPORT_DATE.isoformat(),
    "scenario": "跨境事业部常规月度税务风险台账；与大促清零专项区隔",
    "risk_items": len(RISKS),
    "regions": len(REGION_NAMES),
    "channels": len(CHANNEL_NAMES),
    "risk_types": len(TYPE_NAMES),
    "formula_count": len(EXPECT),
    "state_counts": {k: STATE_CNT[k] for k in STATE_ORDER},
    "risk_grade_counts": {k: GRADE_CNT[k] for k in GRADE_ORDER},
    "escalation_counts": {k: ESC_CNT[k] for k in ESC_ORDER},
    "recommendation_counts": {k: REC_CNT[k] for k in REC_ORDER},
    "evidence_counts": {k: EV_CNT[k] for k in EVIDENCE_STATES},
    "original_status_counts": dict(sorted(STATUS_CNT.items())),
    "type_counts": {k: TYPE_CNT[k] for k in TYPE_NAMES},
    "region_counts": {k: REGION_CNT[k] for k in REGION_NAMES},
    "channel_counts": {k: CHANNEL_CNT[k] for k in CHANNEL_NAMES},
    "principal_total": dec(PRINCIPAL_TOTAL),
    "penalty_total": dec(PENALTY_TOTAL),
    "exposure_total": dec(EXPOSURE_TOTAL),
    "open_principal": dec(OPEN_PRINCIPAL),
    "closed_principal": dec(CLOSED_PRINCIPAL),
    "open_exposure": dec(OPEN_EXPOSURE),
    "closed_exposure": dec(CLOSED_EXPOSURE),
    "amount_reconciliation": {
        "region_diff": dec(REGION_DIFF),
        "channel_diff": dec(CHANNEL_DIFF),
        "type_diff": dec(TYPE_DIFF),
        "principal_plus_penalty_diff": dec(BALANCE_DIFF),
    },
    "count_closure": {
        "state_sum": sum(STATE_CNT.values()),
        "risk_grade_sum": sum(GRADE_CNT.values()),
        "escalation_sum": sum(ESC_CNT.values()),
        "recommendation_sum": sum(REC_CNT.values()),
        "evidence_sum": sum(EV_CNT.values()),
        "type_sum": sum(TYPE_CNT.values()),
        "region_sum": sum(REGION_CNT.values()),
        "channel_sum": sum(CHANNEL_CNT.values()),
    },
    "region_summary": [{**x, "principal": dec(x["principal"]), "penalty": dec(x["penalty"]), "total": dec(x["total"])} for x in REGION_SUM],
    "channel_summary": [{**x, "principal": dec(x["principal"]), "penalty": dec(x["penalty"]), "total": dec(x["total"])} for x in CHANNEL_SUM],
    "type_summary": [{**x, "principal": dec(x["principal"]), "penalty": dec(x["penalty"]), "total": dec(x["total"])} for x in TYPE_SUM],
    "per_item": [
        {
            "id": r["id"], "region": r["region"], "channel": r["channel"], "type": r["type"],
            "found": r["found"].isoformat(), "due": r["due"].isoformat(), "role": r["role"],
            "principal": dec(r["principal"]), "status": r["status"], "evidence_id": r["evidence_id"],
            "evidence_status": r["evidence_status"], "overdue_days": r["overdue_days"], "state": r["state"],
            "exposure_score": float(r["exposure_score"]), "overdue_score": float(r["overdue_score"]),
            "type_score": int(r["type_score"]), "region_score": int(r["region_score"]),
            "channel_score": int(r["channel_score"]), "evidence_score": int(r["evidence_score"]),
            "risk_score": float(r["score"]), "risk_grade": r["grade"],
            "penalty": dec(r["penalty"]), "total_exposure": dec(r["total_exposure"]),
            "escalation": r["escalation"], "recommendation": r["recommendation"],
            "deadline": r["deadline"], "lead_role": r["lead_role"],
        }
        for r in RISKS
    ],
    "attachments": ATT_FILES,
    "deliverable": DEL_FILE,
    "formula_semantics_max_error": formula_error,
    "cached_readback_max_error": cached_error,
}
assert stats["count_closure"] == {
    "state_sum": 30, "risk_grade_sum": 30, "escalation_sum": 30, "recommendation_sum": 30,
    "evidence_sum": 30, "type_sum": 30, "region_sum": 30, "channel_sum": 30,
}
assert all(v == 0.0 for v in stats["amount_reconciliation"].values())
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")

# ---------- spec.json：meta逐字使用wave_80 brief组一 ----------
SKILL_DESC = "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。"
ROLES = "税务专员、税务经理、财务法务专员、合规专员、财务总监、税务代理对接人"
ABILITY = "跟踪税务风险事项 ||| 逾期判定与状态机 ||| 敞口量化测算 ||| 风险分值计算 ||| 升级规则判定 ||| 跟踪建议分级 [5/6]"
QUALIFICATION = "8年跨境电商税务合规与申报管理经验，熟悉美国销售税、英国VAT、德国VAT、澳大利亚GST及平台代收核对，主导过多区域税务风险台账、逾期清零与税务代理协同复核。"
ATTACH_LIST = "；".join(ATT_FILES)
fmt_amt = lambda x: f"{float(x):,.2f}"
HIGH_IDS = "、".join(r["id"] for r in RISKS if r["grade"] == "高风险")
L3_IDS = "、".join(r["id"] for r in RISKS if r["escalation"] == "L3财务总监升级")
A_IDS = "、".join(r["id"] for r in RISKS if r["recommendation"] == "A级-立即清零")
MISSING_IDS = "、".join(r["id"] for r in RISKS if r["evidence_status"] == "缺失")

prompt = f"""你是{COMPANY}（品牌：{ENTITY}）跨境事业部税务经理。2026-10月结后，你需要建立并复核跨境事业部常规月度税务风险台账。本任务是常态化、全区域、全风险类型跟踪，不是双11大促清零专项。

台账范围为美国加州、美国德州、美国纽约州、英国、德国、澳大利亚6个区域，以及天猫国际、京东国际、抖音跨境、独立站4个渠道，共30笔风险事项。附件如下：
1. {ATT_FILES[0]}
2. {ATT_FILES[1]}
3. {ATT_FILES[2]}
4. {ATT_FILES[3]}
5. {ATT_FILES[4]}

请输出《{DEL_FILE}》，并满足以下要求：
1. 以附件02的30笔台账为主线，逐笔保留风险编号、区域、渠道、事项类型、发现日、截止日、责任角色、敞口税额、状态、证据编号，不得增删事项。
2. 以2026-10-31为报告基准日，计算逾期天数，并按附件05状态机把开放事项迁移至未逾期、逾期1-7天、逾期8-14天、逾期15-30天、逾期30天以上；已关闭事项单独归档。
3. 量化税额敞口：本金敞口来自台账；滞纳敞口=本金敞口×区域日滞纳率×MAX(逾期天数,0)；总敞口=本金敞口+滞纳敞口。金额使用Decimal+ROUND_HALF_UP保留2位。
4. 按附件05计算六项风险分值分项：敞口评分、逾期评分、类型严重度、区域权重、渠道复杂度、证据完备性；输出风险分值和高/中/低风险等级。
5. 按升级规则判定L1税务专员跟踪、L2税务经理升级、L3财务总监升级或关闭归档；再输出A级-立即清零、B级-限期整改、C级-常规跟踪、D级-归档复核及完成时限。
6. 交付物必须包含真实Excel公式和公式缓存，能以台账底稿逐层复算；区域、渠道、事项类型三个维度的总敞口合计必须相等，所有金额勾稽差=0.00，所有计数分布合计=30。
7. 输出结论必须区分在办事项与关闭事项，列明高风险、L3升级、A级清零和证据缺失的重点风险编号；不得把本任务写成大促专项，不得引入外部税率事实。"""

steps = [
    "校验5份附件的区域、渠道、事项类型、责任角色、证据编号和30笔台账完整性，确认本任务为2026-10常规月度跟踪而非大促清零专项。",
    "建立台账底稿，将风险事项与证据状态、区域参数、渠道参数、类型严重度连接，固定报告基准日2026-10-31。",
    "逐笔计算逾期天数，并按原状态和逾期天数执行状态机迁移，形成六类互斥状态分布。",
    "逐笔计算本金敞口、滞纳天数、滞纳敞口和总敞口，并按区域、渠道、事项类型三个维度汇总复核。",
    "按六项分项计算风险分值，判定高/中/低风险等级，保留分值计算链路。",
    "按风险分值、逾期天数、本金敞口和关闭状态判定升级路径，明确L1/L2/L3或关闭归档。",
    "根据升级判定和逾期程度输出跟踪建议分级、完成时限、牵头角色和跟踪动作。",
    "执行计数闭合、金额勾稽、公式回读和语义复算核验，差异不为0或计数不闭合时返工。",
]

golden = f"""已完成{ENTITY}跨境事业部2026-10常规月度税务风险跟踪报告，交付文件为《{DEL_FILE}》。本报告基于30笔台账逐笔复算，覆盖6个区域、4个渠道、8类风险事项，未混入大促清零专项口径。

一、总体结论
- 本金敞口合计{fmt_amt(PRINCIPAL_TOTAL)}元，滞纳敞口{fmt_amt(PENALTY_TOTAL)}元，总敞口{fmt_amt(EXPOSURE_TOTAL)}元；本金+滞纳-总敞口=0.00元。
- 在办事项26笔，本金{fmt_amt(OPEN_PRINCIPAL)}元；已关闭4笔，本金{fmt_amt(CLOSED_PRINCIPAL)}元。开放与关闭口径互斥闭合。
- 状态机分布：逾期30天以上{STATE_CNT['逾期30天以上']}笔、逾期15-30天{STATE_CNT['逾期15-30天']}笔、逾期8-14天{STATE_CNT['逾期8-14天']}笔、逾期1-7天{STATE_CNT['逾期1-7天']}笔、未逾期{STATE_CNT['未逾期']}笔、已关闭{STATE_CNT['已关闭']}笔，合计30笔。
- 风险等级分布：高风险{GRADE_CNT['高风险']}笔、中风险{GRADE_CNT['中风险']}笔、低风险{GRADE_CNT['低风险']}笔。高风险事项为{HIGH_IDS}；其中R202610-025已关闭，分值作为历史严重度保留，不占用在办升级资源。

二、升级与清零路径
- 升级判定：L3财务总监升级{ESC_CNT['L3财务总监升级']}笔、L2税务经理升级{ESC_CNT['L2税务经理升级']}笔、L1税务专员跟踪{ESC_CNT['L1税务专员跟踪']}笔、关闭归档{ESC_CNT['关闭归档']}笔。
- L3升级事项为{L3_IDS}，触发原因集中在风险分值≥75、逾期>30天或本金敞口≥60000元。
- 跟踪建议：A级-立即清零{REC_CNT['A级-立即清零']}笔、B级-限期整改{REC_CNT['B级-限期整改']}笔、C级-常规跟踪{REC_CNT['C级-常规跟踪']}笔、D级-归档复核{REC_CNT['D级-归档复核']}笔。
- A级事项为{A_IDS}，应在3个工作日内完成申报、缴款或差异调账清零并回传凭证。

三、证据与治理重点
- 证据状态分布：完整{EV_CNT['完整']}笔、部分缺失{EV_CNT['部分缺失']}笔、缺失{EV_CNT['缺失']}笔。证据缺失事项为{MISSING_IDS}，需优先补齐关键凭证。
- 德国、美国加州和美国纽约州因监管权重、日滞纳率或本金敞口较高，应纳入月度例会重点复盘；抖音跨境渠道复杂度最高，应加强平台代收与退款证据链催收。
- 区域、渠道、事项类型三个维度的总敞口合计均为{fmt_amt(EXPOSURE_TOTAL)}元；状态机、风险等级、升级判定、建议分级分布合计均为30笔。所有公式均可从台账底稿逐层复算。"""

long_attach1 = "5份附件分别承载任务口径、30笔原始台账、证据完备性、区域渠道参数、状态机与升级/建议规则。缺少任一附件都无法同时复算逾期状态、税额敞口、风险分值、升级路径和跟踪建议，因此长附件必要。"
long_attach2 = "交付物xlsx包含台账底稿、状态机判定、敞口量化、风险分值、升级规则、跟踪建议、总览和统计核验8张表，并以真实公式与缓存支持复核；仅文本回复无法承载逐笔公式链路和勾稽证据，因此理想回复附件必要。"

rubrics = [
    [
        "输入完整性与场景区隔",
        "完整使用5份附件；30笔事项不增不减；覆盖6区域、4渠道、8类风险；明确本题为2026-10常规月度跟踪，非大促清零专项。",
        "税务风险跟踪的首要控制点是台账边界。把大促专项或外部市场事实混入，会使常规月度状态机和敞口口径失真。",
        "交付物《台账底稿》行5-34；《统计与核验》行4-8；附件01《输入输出边界》。",
        "事项数=30、区域=6、渠道=4、类型=8；计数容差0。",
        "允许调整展示顺序，但风险编号、区域、渠道、类型、日期、责任角色、敞口税额、状态、证据编号不得改变。",
        "漏用附件、删改30笔事项、写成大促清零专项、引入未给定的外部税率事实，均为核心失败。",
    ],
    [
        "逾期天数与状态机判定",
        "以2026-10-31减去截止日逐笔计算逾期天数；开放事项按0/7/14/30天界值迁移；已关闭事项独立归档。",
        "状态机必须由逾期天数驱动，不能用原状态替代；已关闭是终态，不参与开放逾期管理。",
        "交付物《逾期状态机判定》行4-33及行38-44；《跟踪结论总览》行21-27。",
        f"逾期30天以上{STATE_CNT['逾期30天以上']}、15-30天{STATE_CNT['逾期15-30天']}、8-14天{STATE_CNT['逾期8-14天']}、1-7天{STATE_CNT['逾期1-7天']}、未逾期{STATE_CNT['未逾期']}、已关闭{STATE_CNT['已关闭']}；合计30，容差0。",
        "逾期负数和0均归未逾期；开放事项即使已整改待核销，只要未完成关闭仍按逾期天数迁移。",
        "用发现日替代截止日、把处理中视为未逾期、遗漏已关闭终态、状态分布不闭合，均为核心失败。",
    ],
    [
        "税额敞口量化",
        "本金敞口直接取台账金额；滞纳敞口=本金×区域日滞纳率×MAX(逾期天数,0)；总敞口=本金+滞纳；金额保留2位。",
        "本金、滞纳和总敞口是不同口径。未逾期事项滞纳为0，已关闭事项仍保留历史敞口但单独标记。",
        "交付物《敞口量化测算》行4-35、行40-45、行50-53、行58-65；《跟踪结论总览》行42-48。",
        f"本金{fmt_amt(PRINCIPAL_TOTAL)}元、滞纳{fmt_amt(PENALTY_TOTAL)}元、总敞口{fmt_amt(EXPOSURE_TOTAL)}元；金额容差0.00元。",
        "允许在明细之外增加区域/渠道/类型汇总，但不得改变本金口径或用总敞口替代本金。",
        "漏算滞纳、对未逾期事项计滞纳、把已关闭事项从总额中删除、 rounding 使用银行家舍入造成尾差，均为核心失败。",
    ],
    [
        "风险分值计算",
        "按敞口评分、逾期评分、类型严重度、区域权重、渠道复杂度、证据完备性六项计算100分制风险分值，并判定高/中/低风险。",
        "六项分项分别反映金额、时间、事项性质、区域监管、渠道证据复杂度和证据链质量；少任一分项都无法解释分值来源。",
        "交付物《风险分值计算》行4-33及行38-41；《台账底稿》行39-41参数表。",
        f"高风险{GRADE_CNT['高风险']}笔、中风险{GRADE_CNT['中风险']}笔、低风险{GRADE_CNT['低风险']}笔；高风险事项={HIGH_IDS}；计数容差0。",
        "分值保留2位；阈值70/45必须严格适用；并列分值按同一规则处理，不得人工调档。",
        "只给等级不给分项、漏用证据完备性、把渠道复杂度排除、阈值方向写反，均为核心失败。",
    ],
    [
        "升级规则判定",
        "按关闭归档、L3财务总监升级、L2税务经理升级、L1税务专员跟踪四级互斥判定，正确使用分值、逾期天数和本金敞口阈值。",
        "升级判定是资源分配规则，必须先识别关闭终态，再按L3优先、L2其次、L1兜底，避免重复升级。",
        "交付物《升级规则判定》行4-33及行38-42；《跟踪结论总览》行32-36。",
        f"L3={ESC_CNT['L3财务总监升级']}笔、L2={ESC_CNT['L2税务经理升级']}笔、L1={ESC_CNT['L1税务专员跟踪']}笔、关闭={ESC_CNT['关闭归档']}笔；L3事项={L3_IDS}；容差0。",
        "触发任一高优先级条件即升级；低风险分值但逾期或金额触达阈值时仍应升级。",
        "只看分值忽略逾期/金额、把关闭事项继续升级、L2/L3优先级颠倒、漏列触发原因，均为核心失败。",
    ],
    [
        "跟踪建议分级",
        "输出A级-立即清零、B级-限期整改、C级-常规跟踪、D级-归档复核，并给出完成时限、牵头角色和可执行动作。",
        "建议分级必须把升级结果转化为管理动作；只分类不给时限和牵头角色无法形成闭环。",
        "交付物《跟踪建议分级》行4-33及行38-42；《跟踪结论总览》行37-41。",
        f"A级{REC_CNT['A级-立即清零']}、B级{REC_CNT['B级-限期整改']}、C级{REC_CNT['C级-常规跟踪']}、D级{REC_CNT['D级-归档复核']}；A级事项={A_IDS}；容差0。",
        "A级3个工作日、B级7个工作日、C级下一月度台账、D级月度抽样复核；措辞可等价但时限不得改变。",
        "建议与升级判定脱节、所有事项一刀切、关闭事项仍要求清零、没有责任角色或时限，均为核心失败。",
    ],
    [
        "计数闭合与金额勾稽",
        "状态机、风险等级、升级判定、建议分级、证据状态、区域、渠道、类型分布均闭合到30；三维度总敞口勾稽差为0。",
        "税务台账必须可审计。计数闭合证明没有漏项，金额勾稽证明汇总维度没有重复或遗漏。",
        "交付物《统计与核验》行4-18；《敞口量化测算》行70-73。",
        "所有计数合计=30；区域/渠道/类型总敞口差=0.00元；本金+滞纳-总敞口=0.00元。",
        "可以增设更多管理维度，但不得替代区域、渠道、类型三个必备勾稽维度。",
        "只验证总数不验证分布、用四舍五入掩盖0.01元以上差异、某一维度合计不等于总敞口，均为核心失败。",
    ],
    [
        "公式链路与可复算性",
        "交付物使用真实Excel公式连接台账底稿、参数表、状态机、敞口、分值、升级和建议；公式缓存与语义复算一致。",
        "税务复核要求审计追踪。硬编码结果会使后续台账更新无法自动重算，也不符合附件复算约束。",
        "交付物全部公式单元格；《统计与核验》零差异核验；tmp/stats.json的formula_count、formula_semantics_max_error、cached_readback_max_error。",
        "公式语义复算误差=0，OOXML缓存回读误差=0；不得用无公式静态值替代。",
        "允许增加说明列和静态文本，但关键数值、状态、等级、升级、建议和汇总必须由公式计算。",
        "公式缺失、缓存缺失、引用错误、循环引用、用文本拼接假冒计算结果，均为核心失败。",
    ],
    [
        "专业结论与管理动作",
        "结论明确列示高风险、L3升级、A级清零和证据缺失事项，并区分在办与关闭敞口。",
        "专业输出应服务月度税务管理例会，直接指出谁需要先处理、处理什么、何时完成，而不是只复述表格。",
        "golden response总体结论、升级与清零路径、证据与治理重点；交付物《跟踪结论总览》。",
        f"在办本金{fmt_amt(OPEN_PRINCIPAL)}元、关闭本金{fmt_amt(CLOSED_PRINCIPAL)}元；证据缺失{EV_CNT['缺失']}笔，缺失事项={MISSING_IDS}；容差0。",
        "允许按区域、渠道或类型补充管理洞察，但不得与互斥分类和金额口径冲突。",
        "只罗列数据无处置重点、不区分在办/关闭、遗漏证据缺失事项、建议不可执行，均为核心失败。",
    ],
    [
        "加分项：月度治理沉淀",
        "在不改变必备规则的前提下，提出下月台账治理改进，如证据催收前置、代理回执时限、区域阈值监控或渠道差异复盘机制。",
        "加分项考察能否把一次性复算转化为可持续月度治理机制，同时保持与常规跟踪场景一致。",
        "golden response证据与治理重点；交付物《统计与核验》口径备注；《跟踪建议分级》跟踪动作。",
        "至少提出2条可执行治理建议；不得引入大促专项口径；无强制数值容差。",
        "治理建议必须与本次区域、渠道、证据或升级结果相关；泛泛写加强管理不计加分。",
        "把加分项写成新系统建设空泛设想、与本次数据无关、或将大促专项措施混入常规月度台账，均不计加分。",
    ],
]

spec = {
    "tid": TID,
    "s2": "零售税务管理工作流",
    "s3": "跟踪税务风险事项",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": SKILL_DESC,
    "roles": ROLES,
    "ability": ABILITY,
    "qualification": QUALIFICATION,
    "prompt": prompt,
    "attach_list": ATTACH_LIST,
    "long_attach1": long_attach1,
    "steps": steps,
    "golden": golden,
    "deliverable": DEL_FILE,
    "long_attach2": long_attach2,
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
}
assert "ability_options" not in spec and "ability_pick" not in spec
assert spec["ability"].count("[5/6]") == 1
assert len(spec["rubrics"]) == 10 and all(len(x) == 7 for x in spec["rubrics"])
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)
print("spec.json written")
