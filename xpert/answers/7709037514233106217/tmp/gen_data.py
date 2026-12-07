#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037514233106217 商家清退工作流 > 提交商家清退审批（P2）

场景：棉朵BloomBaby 2026-Q1 协商退出审批简化通道批次。36户商家按主动退出意愿双录、
简化材料、清零事项、资金勾稽与快速三节点审批链提交。所有派生数字自下而上实算。
产出：5份附件、1份七表交付物、stats.json、spec.json、TASK.md与题目档案。
"""
import ast
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037514233106217"
S2 = "商家清退工作流"
S3 = "提交商家清退审批"
ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-Q1"
CURRENCY = "CNY"
TOTAL_APPS = 36
CUTOFF = datetime(2026, 1, 30, 18, 0)
TODAY = "2026-12-02"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
DOCS_TASK = os.path.join(ROOT, "docs", "tasks", f"{TID}.md")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ATT_NAMES = [
    "附件01_协商退出申请与商家基础台账.xlsx",
    "附件02_简化通道适用条件与误判判例.xlsx",
    "附件03_主动退出意愿双录与材料清单.xlsx",
    "附件04_未结事项与资金清零台账.xlsx",
    "附件05_快速审批链与提交时效记录.xlsx",
]
DEL_NAME = f"{ENTITY}_{BATCH}协商退出商家清退审批简化通道提交报告.xlsx"

# ============================================================
# 一、数值、样式、公式与OOXML缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9EAF7")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_AUDIT = []
FORMULA_SAVE_START = 0
FILE_FORMULA_AUDIT = {}
FILE_FORMULA_COUNTS = {}
INT = "#,##0"
NUM1 = "0.0"
NUM2 = "#,##0.00"
NUM6 = "0.000000"
PCT6 = "0.000000%"
DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"
TEXT = "@"


def D2(x):
    return Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def D1(x):
    return Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def norm(v):
    if isinstance(v, Decimal):
        return float(v)
    return v


def F(formula, cached):
    return (formula, norm(cached))


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple):
        formula, cached = val
        cell.value = formula
        FORMULA_CACHE[(ws.title, cell.coordinate)] = norm(cached)
        FORMULA_AUDIT.append(dict(sheet=ws.title, coord=cell.coordinate, formula=formula, expected=norm(cached)))
    else:
        cell.value = norm(val)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def title(ws, text, ncols):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.row_dimensions[1].height = 24


def table(ws, headers, rows, start=3, fmts=None, widths=None, bold_last=False):
    for c, h in enumerate(headers, 1):
        put(ws, start, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[start].height = 32
    for i, row in enumerate(rows, 1):
        rr = start + i
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and i == len(rows)))
    if widths:
        autowidth(ws, widths)
    return start + 1, start + len(rows)


def notes(ws, row, lines, ncols):
    for line in lines:
        ws.cell(row=row, column=1, value=line).font = NOTE_FONT
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        ws.row_dimensions[row].height = 30
        row += 1
    return row


def save_with_cache(wb, path):
    global FORMULA_SAVE_START
    wb.save(path)
    items = FORMULA_AUDIT[FORMULA_SAVE_START:]
    FILE_FORMULA_AUDIT[os.path.basename(path)] = list(items)
    count = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.data_type == "f")
    FILE_FORMULA_COUNTS[os.path.basename(path)] = count
    assert count == len(items), (os.path.basename(path), count, len(items))
    if FORMULA_CACHE:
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
        for (sheet_name, coord), cached_val in FORMULA_CACHE.items():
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
    FORMULA_SAVE_START = len(FORMULA_AUDIT)


def money(v):
    return f"{float(v):,.2f}"


def pct6(v):
    return f"{float(v) * 100:.6f}%"


def add_hours(dt, hours):
    return dt + timedelta(minutes=int(round(float(hours) * 60)))


# ============================================================
# 二、协商退出批次输入、适用条件与派生结论
# ============================================================
CATEGORIES = ["婴童服饰", "喂养用品", "玩具早教", "纸尿裤品", "母婴洗护", "寝居用品"]
CORRECTIONS = {
    2: ("补充保证金处置确认", Decimal("5.5")),
    4: ("重录视频时长不足片段", Decimal("8.0")),
    7: ("补充订单售后清零快照", Decimal("4.0")),
    11: ("补录退出后果知悉声明", Decimal("12.5")),
    13: ("重新录制超期双录", Decimal("9.5")),
    16: ("补充 经办人 授权核验", Decimal("6.0")),
    23: ("重录音频时长不足片段", Decimal("15.0")),
    27: ("重新关联音视频双录时间轴", Decimal("7.5")),
}
MISFILED = {
    5: ("MJE-01", "强制清退触发未排除", "节点1初审", Decimal("1.6")),
    14: ("MJE-02", "未决投诉未清零", "节点1初审", Decimal("2.2")),
    25: ("MJE-03", "主动退出意愿声明不完整", "节点1初审", Decimal("1.9")),
}
INTERCEPTED = {9, 18, 21, 29, 33}
INELIGIBLE_OVERRIDES = {
    5: dict(forced_trigger=1, block_note="命中售假调查强制清退触发"),
    9: dict(open_orders=4, open_aftersales=1, block_note="未结订单与售后中工单未清零"),
    14: dict(unresolved_complaints=2, block_note="2件消费者投诉仍在协商"),
    18: dict(open_orders=1, unresolved_complaints=1,
             order_receivable=Decimal("200"), refund_reserve=Decimal("900"), platform_fee=Decimal("500"),
             adjustment=Decimal("-80"), block_note="清算净额-1280元且仍有订单投诉"),
    21: dict(deposit_lien=Decimal("2600"), auto_transfer_auth=0,
             block_note="保证金存在司法冻结且未开通小额余额自动划转"),
    25: dict(voluntary_input=0, open_aftersales=2, unresolved_complaints=1, key_statement_count=2,
             block_note="双录缺少主动退出声明且有售后投诉"),
    29: dict(order_receivable=Decimal("2100"), refund_reserve=Decimal("100"), platform_fee=Decimal("80"),
             adjustment=Decimal("-60"), auto_transfer_auth=0, block_note="清算净额1860元超过小额自动划转边界"),
    33: dict(open_orders=2, open_aftersales=1, deposit_lien=Decimal("900"),
             block_note="订单售后未清零且保证金冻结"),
}
COMPLETED_OVERDUE_HOURS = {
    3: (Decimal("4.6"), Decimal("4.4"), Decimal("8.5")),
    12: (Decimal("3.8"), Decimal("4.5"), Decimal("8.4")),
    23: (Decimal("5.2"), Decimal("3.6"), Decimal("8.7")),
    31: (Decimal("4.1"), Decimal("4.8"), Decimal("8.2")),
}
PENDING = {
    8: dict(stage=2, n1=Decimal("3.2"), n2=Decimal("4.3"), n3=Decimal("0.0"), elapsed=Decimal("7.5"), completed_nodes=1),
    22: dict(stage=1, n1=Decimal("3.0"), n2=Decimal("0.0"), n3=Decimal("0.0"), elapsed=Decimal("3.0"), completed_nodes=0),
    30: dict(stage=3, n1=Decimal("3.1"), n2=Decimal("3.4"), n3=Decimal("8.0"), elapsed=Decimal("14.5"), completed_nodes=2),
    35: dict(stage=3, n1=Decimal("4.3"), n2=Decimal("4.1"), n3=Decimal("8.8"), elapsed=Decimal("17.2"), completed_nodes=2),
}


def default_hours(idx):
    n1 = Decimal("2.0") + Decimal((idx * 7) % 15) / Decimal(10)
    n2 = Decimal("2.2") + Decimal((idx * 5) % 14) / Decimal(10)
    n3 = Decimal("4.5") + Decimal((idx * 3) % 25) / Decimal(10)
    return D1(n1), D1(n2), D1(n3)


def double_valid(m):
    return (m["audio_seconds"] >= 180 and m["video_seconds"] >= 120 and m["age_days"] <= 10
            and m["identity_verified"] == 1 and m["key_statement_count"] == 3 and m["av_interval_minutes"] <= 15)


apps = []
for idx in range(1, TOTAL_APPS + 1):
    ov = INELIGIBLE_OVERRIDES.get(idx, {})
    app_date = date(2026, 1, 12) + timedelta(days=(idx * 2) % 17)
    order_receivable = D2(ov.get("order_receivable", Decimal((idx * 83) % 420)))
    refund_reserve = D2(ov.get("refund_reserve", Decimal((idx * 37) % 180)))
    platform_fee = D2(ov.get("platform_fee", Decimal((idx * 19) % 120)))
    adjustment = D2(ov.get("adjustment", Decimal((idx * 31) % 161) - Decimal(80)))
    net = D2(order_receivable - refund_reserve - platform_fee + adjustment)
    deposit_balance = D2(Decimal(6000 + (idx * 1100) % 16000))
    deposit_deduction = D2(Decimal((idx % 4) * 100))
    deposit_lien = D2(ov.get("deposit_lien", Decimal("0")))
    release_calc = D2(deposit_balance - deposit_deduction - deposit_lien)
    assert release_calc >= 0
    init = dict(
        audio_seconds=230 + (idx * 7) % 85,
        video_seconds=150 + (idx * 5) % 65,
        age_days=2 + (idx % 7),
        identity_verified=1,
        key_statement_count=ov.get("key_statement_count", 3),
        av_interval_minutes=3 + (idx % 8),
    )
    if idx == 4:
        init["video_seconds"] = 95
    if idx == 11:
        init["key_statement_count"] = 2
    if idx == 13:
        init["age_days"] = 12
    if idx == 16:
        init["identity_verified"] = 1
    if idx == 23:
        init["audio_seconds"] = 145
    if idx == 27:
        init["av_interval_minutes"] = 22
    final = dict(init)
    if idx in CORRECTIONS:
        final.update(
            audio_seconds=max(init["audio_seconds"], 220 + idx),
            video_seconds=max(init["video_seconds"], 150 + idx),
            age_days=min(init["age_days"], 6),
            identity_verified=1,
            key_statement_count=3,
            av_interval_minutes=min(init["av_interval_minutes"], 9),
        )
    initial_flags = dict(exit_application=1, identity_auth=1, clearing_snapshot=1, deposit_confirmation=1, double_record_package=1)
    if idx == 2:
        initial_flags["deposit_confirmation"] = 0
    if idx == 7:
        initial_flags["clearing_snapshot"] = 0
    if idx == 16:
        initial_flags["identity_auth"] = 0
    final_flags = dict(initial_flags)
    if idx in CORRECTIONS:
        final_flags = dict(exit_application=1, identity_auth=1, clearing_snapshot=1, deposit_confirmation=1, double_record_package=1)
    initial_defect_count = (5 - sum(initial_flags.values())) + (0 if double_valid(init) else 1)
    final_defect_count = (5 - sum(final_flags.values())) + (0 if double_valid(final) else 1)
    settlement_ready = int(abs(net) <= Decimal("500") and ov.get("auto_transfer_auth", 1) == 1)
    rec = dict(
        idx=idx,
        app_id=f"NEG-{idx:03d}",
        merchant_id=f"M26{idx:04d}",
        merchant_name=f"协商退出商家A{idx:02d}",
        category=CATEGORIES[(idx - 1) % len(CATEGORIES)],
        age_months=8 + (idx * 5) % 50,
        application_date=app_date,
        desired_exit_date=app_date + timedelta(days=18 + idx % 9),
        initiator="商家发起",
        owner=["清退专员甲", "清退专员乙", "清退专员丙"][(idx - 1) % 3],
        voluntary_input=ov.get("voluntary_input", 1),
        forced_trigger=ov.get("forced_trigger", 0),
        open_orders=ov.get("open_orders", 0),
        open_aftersales=ov.get("open_aftersales", 0),
        unresolved_complaints=ov.get("unresolved_complaints", 0),
        order_receivable=order_receivable,
        refund_reserve=refund_reserve,
        platform_fee=platform_fee,
        adjustment=adjustment,
        net_settlement=net,
        abs_net=abs(net),
        auto_transfer_auth=ov.get("auto_transfer_auth", 1),
        settlement_ready=settlement_ready,
        deposit_balance=deposit_balance,
        deposit_deduction=deposit_deduction,
        deposit_lien=deposit_lien,
        finance_confirmed_release=release_calc,
        deposit_release_calc=release_calc,
        deposit_diff=Decimal("0.00"),
        initial_double=init,
        final_double=final,
        initial_flags=initial_flags,
        final_flags=final_flags,
        initial_defect_count=initial_defect_count,
        final_defect_count=final_defect_count,
        correction_type=CORRECTIONS.get(idx, ("无", Decimal("0.0")))[0],
        correction_hours=CORRECTIONS.get(idx, ("无", Decimal("0.0")))[1],
        block_note=ov.get("block_note", ""),
    )
    checks = {
        "voluntary": int(rec["voluntary_input"] == 1),
        "nonforced": int(rec["forced_trigger"] == 0),
        "orders": int(rec["open_orders"] == 0),
        "aftersales": int(rec["open_aftersales"] == 0),
        "complaints": int(rec["unresolved_complaints"] == 0),
        "settlement": settlement_ready,
        "deposit": int(rec["deposit_lien"] == 0),
    }
    rec["checks"] = checks
    rec["fail_count"] = 7 - sum(checks.values())
    rec["eligible"] = rec["fail_count"] == 0
    rec["eligibility_label"] = "适用简化通道" if rec["eligible"] else "不适用简化通道"
    if idx in MISFILED:
        rec["outcome"] = "误提简化驳回"
    elif idx in INTERCEPTED:
        rec["outcome"] = "拦截转普通协商"
    elif idx in CORRECTIONS:
        rec["outcome"] = "补正后受理"
    else:
        rec["outcome"] = "直提受理"
    if rec["forced_trigger"]:
        rec["correct_route"] = "转强制清退审批"
    elif not rec["eligible"]:
        rec["correct_route"] = "转普通协商审批"
    else:
        rec["correct_route"] = "简化通道"
    reason_map = []
    if not checks["voluntary"]:
        reason_map.append("主动退出意愿未确认")
    if not checks["nonforced"]:
        reason_map.append("存在强制清退触发")
    if not checks["orders"]:
        reason_map.append("未结订单未清零")
    if not checks["aftersales"]:
        reason_map.append("售后中工单未清零")
    if not checks["complaints"]:
        reason_map.append("未决投诉未清零")
    if not checks["settlement"]:
        reason_map.append("清算净额或自动划转授权不满足")
    if not checks["deposit"]:
        reason_map.append("保证金冻结未解除")
    rec["block_reasons"] = "；".join(reason_map) if reason_map else "无"
    apps.append(rec)

assert len(apps) == TOTAL_APPS
assert {a["idx"] for a in apps if not a["eligible"]} == set(MISFILED) | INTERCEPTED
assert set(CORRECTIONS).isdisjoint(set(MISFILED) | INTERCEPTED)
assert all(a["initial_defect_count"] == 0 for a in apps if a["outcome"] == "直提受理")
assert all(a["initial_defect_count"] == 1 for a in apps if a["outcome"] == "补正后受理")
assert all(a["final_defect_count"] == 0 for a in apps if a["outcome"] in {"直提受理", "补正后受理"})

# ============================================================
# 三、审批链、提交时间与SLA
# ============================================================
completed_seq = 0
mis_seq = 0
for rec in apps:
    idx = rec["idx"]
    rec["n1_hours"] = Decimal("0.0")
    rec["n2_hours"] = Decimal("0.0")
    rec["n3_hours"] = Decimal("0.0")
    rec["completed_nodes"] = 0
    rec["first_submit_at"] = None
    rec["returned_at"] = None
    rec["effective_submit_at"] = None
    rec["completed_at"] = None
    rec["approval_status"] = "未提交"
    rec["submission_type"] = "未提交"
    rec["reject_hours"] = Decimal("0.0")
    if rec["outcome"] in {"直提受理", "补正后受理"}:
        rec["submission_type"] = "直接提交" if rec["outcome"] == "直提受理" else "补正提交"
        if idx in PENDING:
            p = PENDING[idx]
            rec["n1_hours"], rec["n2_hours"], rec["n3_hours"] = p["n1"], p["n2"], p["n3"]
            rec["completed_nodes"] = p["completed_nodes"]
            total = p["elapsed"]
            effective = CUTOFF - timedelta(minutes=int(float(total) * 60))
            rec["approval_status"] = "审批中"
        else:
            if idx in COMPLETED_OVERDUE_HOURS:
                n1, n2, n3 = COMPLETED_OVERDUE_HOURS[idx]
            else:
                n1, n2, n3 = default_hours(idx)
            rec["n1_hours"], rec["n2_hours"], rec["n3_hours"] = D1(n1), D1(n2), D1(n3)
            rec["completed_nodes"] = 3
            total = D1(rec["n1_hours"] + rec["n2_hours"] + rec["n3_hours"])
            effective = datetime(2026, 1, 26, 9) + timedelta(minutes=completed_seq * 132)
            completed_seq += 1
            rec["approval_status"] = "已通过"
            rec["completed_at"] = add_hours(effective, total)
        rec["effective_submit_at"] = effective
        if rec["outcome"] == "补正后受理":
            rec["returned_at"] = effective - timedelta(minutes=int(float(rec["correction_hours"]) * 60))
            rec["first_submit_at"] = rec["returned_at"] - timedelta(minutes=90)
        else:
            rec["first_submit_at"] = effective
    elif rec["outcome"] == "误提简化驳回":
        case_id, reason, node, reject_hours = MISFILED[idx]
        rec["submission_type"] = "误提简化"
        rec["n1_hours"] = reject_hours
        rec["reject_hours"] = reject_hours
        rec["completed_nodes"] = 1
        effective = datetime(2026, 1, 29, 10) + timedelta(hours=mis_seq * 3)
        mis_seq += 1
        rec["first_submit_at"] = effective
        rec["effective_submit_at"] = effective
        rec["completed_at"] = add_hours(effective, reject_hours)
        rec["approval_status"] = "已驳回"
    total_chain = D1(rec["n1_hours"] + rec["n2_hours"] + rec["n3_hours"])
    rec["total_chain_hours"] = total_chain
    if rec["outcome"] == "拦截转普通协商":
        rec["sla_status"] = "不适用"
    elif rec["outcome"] == "误提简化驳回":
        rec["sla_status"] = "误提驳回不计SLA"
    elif rec["approval_status"] == "审批中":
        rec["sla_status"] = "审批中未超期" if total_chain <= Decimal("16.0") else "审批中已超期"
    else:
        rec["sla_status"] = "达标" if total_chain <= Decimal("16.0") else "超期"
    def node_status(hours, limit):
        if rec["outcome"] in {"拦截转普通协商", "误提简化驳回"} or hours == 0:
            return "不适用"
        return "达标" if hours <= limit else "超期"
    rec["n1_status"] = node_status(rec["n1_hours"], Decimal("4.0"))
    rec["n2_status"] = node_status(rec["n2_hours"], Decimal("4.0"))
    rec["n3_status"] = node_status(rec["n3_hours"], Decimal("8.0"))

outcome_counts = Counter(a["outcome"] for a in apps)
eligibility_counts = Counter(a["eligibility_label"] for a in apps)
status_counts = Counter(a["approval_status"] for a in apps)
sla_counts = Counter(a["sla_status"] for a in apps)
accepted = [a for a in apps if a["outcome"] in {"直提受理", "补正后受理"}]
completed = [a for a in accepted if a["approval_status"] == "已通过"]
pending = [a for a in accepted if a["approval_status"] == "审批中"]
passed = [a for a in completed if a["sla_status"] == "达标"]
overdue = [a for a in completed if a["sla_status"] == "超期"]
correction_cases = [a for a in apps if a["outcome"] == "补正后受理"]
misfiled_cases = [a for a in apps if a["outcome"] == "误提简化驳回"]
intercepted_cases = [a for a in apps if a["outcome"] == "拦截转普通协商"]
criterion_fail_counts = {
    "主动退出意愿未确认": sum(1 for a in apps if not a["checks"]["voluntary"]),
    "强制清退触发": sum(1 for a in apps if not a["checks"]["nonforced"]),
    "未结订单未清零": sum(1 for a in apps if not a["checks"]["orders"]),
    "售后中工单未清零": sum(1 for a in apps if not a["checks"]["aftersales"]),
    "未决投诉未清零": sum(1 for a in apps if not a["checks"]["complaints"]),
    "清算条件不满足": sum(1 for a in apps if not a["checks"]["settlement"]),
    "保证金冻结": sum(1 for a in apps if not a["checks"]["deposit"]),
}
node_overdue_counts = {
    "节点1": sum(1 for a in apps if a["n1_status"] == "超期"),
    "节点2": sum(1 for a in apps if a["n2_status"] == "超期"),
    "节点3": sum(1 for a in apps if a["n3_status"] == "超期"),
}
final_double_valid_count = sum(1 for a in apps if double_valid(a["final_double"]))
final_material_complete_count = sum(1 for a in apps if a["final_defect_count"] == 0)
correction_hours_positive = [a["correction_hours"] for a in correction_cases]
avg_correction_hours = Decimal(sum(correction_hours_positive)) / Decimal(len(correction_hours_positive))
max_correction_hours = max(correction_hours_positive)
total_deposit_release = sum(a["deposit_release_calc"] for a in apps)
total_abs_net = sum(a["abs_net"] for a in apps)
pass_rate = Decimal(len(passed)) / Decimal(len(completed))
assert outcome_counts == {"直提受理": 20, "补正后受理": 8, "拦截转普通协商": 5, "误提简化驳回": 3}, outcome_counts
assert sum(outcome_counts.values()) == TOTAL_APPS
assert eligibility_counts == {"适用简化通道": 28, "不适用简化通道": 8}, eligibility_counts
assert len(accepted) == 28 and len(completed) == 24 and len(pending) == 4
assert len(passed) == 20 and len(overdue) == 4
assert sla_counts["审批中未超期"] == 3 and sla_counts["审批中已超期"] == 1
assert sum(criterion_fail_counts.values()) > len(intercepted_cases) + len(misfiled_cases)
assert all(v > 0 for v in criterion_fail_counts.values())
assert final_double_valid_count == 35 and final_material_complete_count == 35
assert all(a["deposit_diff"] == 0 for a in apps)

# ============================================================
# 四、附件01 协商退出申请与商家基础台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申请总账"
title(ws, f"{ENTITY} · 附件01 {BATCH}协商退出申请总账（36户）", 14)
rows = []
for a in apps:
    rows.append([a["app_id"], a["merchant_id"], a["merchant_name"], a["category"], a["age_months"],
                 a["application_date"], a["desired_exit_date"], a["initiator"], "经营中-待退出", a["owner"],
                 a["deposit_balance"], a["auto_transfer_auth"], a["eligibility_label"], a["outcome"]])
table(ws, ["申请编号", "商家ID", "商家名称", "经营类目", "开店月数", "申请日期", "期望退出日", "退出发起方式",
           "店铺状态", "清退专员", "保证金余额CNY", "小额余额自动划转授权", "通道适用初判", "批次处理结果"],
      rows, fmts={5: INT, 6: DATE_FMT, 7: DATE_FMT, 11: NUM2, 12: INT},
      widths=[12, 12, 20, 14, 10, 12, 12, 14, 16, 14, 16, 20, 16, 18])
notes(ws, 42, ["口径：36户均为商家主动发起的协商退出申请；通道适用初判须在交付物中按附件02七项条件复核，不以本表初判直接提交。"], 14)

ws2 = wb.create_sheet("对象计数闭合")
title(ws2, f"{ENTITY} · 附件01 申请对象计数闭合", 5)
count_rows = [
    ["申请总户数", len(apps), "户", "NEG-001~NEG-036", "闭合"],
    ["直提受理", outcome_counts["直提受理"], "户", "批次处理结果", "闭合"],
    ["补正后受理", outcome_counts["补正后受理"], "户", "批次处理结果", "闭合"],
    ["拦截转普通协商", outcome_counts["拦截转普通协商"], "户", "批次处理结果", "闭合"],
    ["误提简化驳回", outcome_counts["误提简化驳回"], "户", "批次处理结果", "闭合"],
    ["分项合计差", sum(outcome_counts.values()) - len(apps), "户", "四类合计-总户数", "闭合"],
]
table(ws2, ["计数项", "数量", "单位", "口径", "状态"], count_rows,
      fmts={2: INT, 3: TEXT}, widths=[24, 12, 10, 36, 12])
notes(ws2, 12, ["本表为对象索引计数底稿；正式提交结论以交付物公式复核结果为准。"], 5)
wb.save(os.path.join(ATT, ATT_NAMES[0]))

# ============================================================
# 五、附件02 简化通道适用条件与误判判例
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "适用规则"
title(ws, f"{ENTITY} · 附件02 协商退出简化通道适用规则", 6)
rule_rows = [
    ["SC-01", "主动退出意愿", "有效双录必须明确包含商家主动退出、知悉退出后果、无受迫或争议三项声明", "缺一即不适用", "意愿确认双录"],
    ["SC-02", "非强制清退", "不得存在售假、严重欺诈、监管调查、重大消费者安全事件等强制清退触发", "存在即转强制清退审批", "强制触发清单"],
    ["SC-03", "订单清零", "未结订单数必须为0", "大于0转普通协商审批", "订单清零快照"],
    ["SC-04", "售后清零", "售后中工单必须为0", "大于0转普通协商审批", "售后清零快照"],
    ["SC-05", "投诉清零", "未决消费者投诉必须为0", "大于0转普通协商审批", "投诉清零快照"],
    ["SC-06", "清算小额闭环", "清算净额绝对值≤500.00 CNY且已开通小额余额自动划转授权", "任一不满足转普通协商审批", "资金清算台账"],
    ["SC-07", "保证金无冻结", "保证金冻结或司法限制金额必须为0", "大于0转普通协商审批或司法流程", "保证金台账"],
]
table(ws, ["规则编号", "条件", "适用口径", "不满足时处理", "证据来源"], rule_rows,
      widths=[10, 18, 78, 34, 24])
notes(ws, 13, ["七项条件同时满足才可进入简化通道；任一不满足不得为了提高时效而误走快速审批链。"], 6)

ws2 = wb.create_sheet("材料从简边界")
title(ws2, f"{ENTITY} · 附件02 简化材料清单与强制通道边界", 5)
material_rules = [
    ["M1", "协商退出申请表", "必需", "商家线上签署", "简化保留"],
    ["M2", "主动退出意愿确认双录文件包", "必需", "录音+录像/录屏，含三项关键声明", "简化保留且实质核验"],
    ["M3", "经办人身份或授权核验", "必需", "平台后台实名或授权记录", "简化保留"],
    ["M4", "订单/售后/投诉清零快照", "必需", "系统截图或导出快照", "简化保留"],
    ["M5", "保证金与余额处置确认", "必需", "自动划转授权与保证金退还路径", "简化保留"],
    ["X1", "完整违规证据包", "非必需", "仅强制清退通道要求", "本通道不要求"],
    ["X2", "法务必签意见", "非必需", "仅强制清退通道或升级情形要求", "本通道不默认要求"],
    ["X3", "分级处罚决定书", "非必需", "仅强制清退长链要求", "本通道不要求"],
]
table(ws2, ["材料代码", "材料名称", "要求", "核验口径", "通道属性"], material_rules,
      widths=[10, 30, 12, 58, 24])

ws3 = wb.create_sheet("误提驳回复盘判例")
title(ws3, f"{ENTITY} · 附件02 简化通道适用性误判判例", 9)
mis_rows = []
for a in misfiled_cases:
    case_id, reason, node, hours = MISFILED[a["idx"]]
    mis_rows.append([case_id, a["app_id"], a["merchant_name"], reason, a["block_reasons"], node,
                     hours, a["correct_route"], "不符合简化条件仍提交，已被快速链节点1驳回"])
table(ws3, ["判例ID", "申请编号", "商家名称", "误提原因", "实际拦截条件", "驳回节点", "驳回用时h", "正确通道", "复盘结论"],
      mis_rows, fmts={7: NUM1}, widths=[10, 12, 20, 28, 58, 16, 12, 20, 52])
notes(ws3, 9, ["三条判例均用于证明：不适用简化通道的申请即使在快速链提交，也必须在节点1驳回并改走正确通道。"], 9)

ws4 = wb.create_sheet("通道对比")
title(ws4, f"{ENTITY} · 附件02 协商简化通道与强制清退通道对比", 5)
compare_rows = [
    ["发起性质", "商家主动协商退出", "平台因违规或风险强制清退", "本题只处理主动协商退出"],
    ["核心意愿证据", "主动退出意愿确认双录", "违规事实证据包与处罚依据", "证据结构不同"],
    ["材料清单", "五项必要材料从简", "完整证据包、处罚决定、法务必签", "不得互相套用"],
    ["审批链", "清退专员初审+结算复核+运营负责人终审，三节点16小时", "分级审批长链，法务为必签节点", "链长和岗位不同"],
    ["适用性误判后果", "节点1驳回并转普通协商或强制通道", "不适用", "NEG-005/014/025为判例"],
]
table(ws4, ["维度", "协商退出简化通道", "强制清退审批通道", "本题使用边界"], compare_rows,
      widths=[18, 58, 58, 42])
wb.save(os.path.join(ATT, ATT_NAMES[1]))

# ============================================================
# 六、附件03 主动退出意愿双录与材料清单
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "双录初始证据"
title(ws, f"{ENTITY} · 附件03 主动退出意愿确认双录初始证据", 11)
rows = []
for a in apps:
    m = a["initial_double"]
    rows.append([a["app_id"], f"AR-{a['idx']:03d}", f"VR-{a['idx']:03d}", m["audio_seconds"], m["video_seconds"],
                 m["age_days"], m["identity_verified"], m["key_statement_count"], m["av_interval_minutes"],
                 "有效" if double_valid(m) else "无效", a["correction_type"] if a["outcome"] == "补正后受理" else "无补正"])
table(ws, ["申请编号", "录音文件ID", "录像/录屏文件ID", "录音时长秒", "录像时长秒", "录制距提交天数",
           "身份核验通过", "关键声明齐全数", "音视频时间差分钟", "初始双录结论", "补正类型"],
      rows, fmts={4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT},
      widths=[12, 16, 18, 12, 12, 16, 14, 14, 16, 14, 32])
notes(ws, 42, ["有效口径：录音≥180秒、录像/录屏≥120秒、录制距有效提交≤10天、身份核验通过、三项关键声明齐全、音视频时间差≤15分钟。"], 11)

ws2 = wb.create_sheet("双录最终证据")
title(ws2, f"{ENTITY} · 附件03 主动退出意愿确认双录最终证据", 10)
rows2 = []
for a in apps:
    m = a["final_double"]
    rows2.append([a["app_id"], a["merchant_name"], m["audio_seconds"], m["video_seconds"], m["age_days"],
                  m["identity_verified"], m["key_statement_count"], m["av_interval_minutes"],
                  "有效" if double_valid(m) else "无效", a["correction_hours"]])
table(ws2, ["申请编号", "商家名称", "最终录音时长秒", "最终录像时长秒", "最终录制距提交天数", "最终身份核验",
            "最终关键声明齐全数", "最终音视频时间差分钟", "最终双录结论", "补正用时h"],
      rows2, fmts={3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 10: NUM1},
      widths=[12, 20, 14, 14, 18, 12, 18, 18, 14, 12])

ws3 = wb.create_sheet("五项材料明细")
title(ws3, f"{ENTITY} · 附件03 简化通道五项材料明细（180行）", 10)
mat_defs = [
    ("exit_application", "M1", "协商退出申请表"),
    ("double_record_package", "M2", "主动退出意愿确认双录文件包"),
    ("identity_auth", "M3", "经办人身份或授权核验"),
    ("clearing_snapshot", "M4", "订单/售后/投诉清零快照"),
    ("deposit_confirmation", "M5", "保证金与余额处置确认"),
]
mat_rows = []
for a in apps:
    for key, code, name in mat_defs:
        initial = a["initial_flags"][key]
        final = a["final_flags"][key]
        mat_rows.append([a["app_id"], a["merchant_name"], code, name, initial, final,
                         "已补正" if initial == 0 and final == 1 else "持续完整" if initial == 1 and final == 1 else "仍缺失",
                         a["correction_type"] if initial == 0 and final == 1 else "无", a["owner"], "后台留痕"])
table(ws3, ["申请编号", "商家名称", "材料代码", "材料名称", "初始提交", "最终提交", "材料状态", "补正类型", "核验人", "证据载体"],
      mat_rows, fmts={5: INT, 6: INT}, widths=[12, 20, 10, 32, 10, 10, 14, 30, 14, 14])
assert len(mat_rows) == TOTAL_APPS * 5

ws4 = wb.create_sheet("三项关键声明")
title(ws4, f"{ENTITY} · 附件03 主动退出意愿三项关键声明", 4)
stmt_rows = [
    ["D1", "主动退出声明", "商家明确表述自愿主动退出平台经营", "缺失则意愿条件不成立"],
    ["D2", "后果知悉声明", "商家确认知悉店铺关闭、保证金结算、商品下架与数据归档后果", "缺失则双录无效"],
    ["D3", "无受迫无争议声明", "商家确认退出非受迫且当前无平台胁迫争议", "缺失则转普通协商复核"],
]
table(ws4, ["声明代码", "声明名称", "声明内容口径", "缺失后果"], stmt_rows,
      widths=[10, 22, 76, 44])
wb.save(os.path.join(ATT, ATT_NAMES[2]))

# ============================================================
# 七、附件04 未结事项与资金清零台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "资金清算明细"
title(ws, f"{ENTITY} · 附件04 资金清算明细（144行）", 9)
entry_rows = []
for a in apps:
    entries = [
        ("待结算货款", a["order_receivable"], 1, a["order_receivable"]),
        ("退款赔付预留", a["refund_reserve"], -1, -a["refund_reserve"]),
        ("平台服务费", a["platform_fee"], -1, -a["platform_fee"]),
        ("清算调整", a["adjustment"], 1 if a["adjustment"] >= 0 else -1, a["adjustment"]),
    ]
    for j, (typ, raw, sign, contrib) in enumerate(entries, 1):
        entry_rows.append([f"CLR-{a['idx']:03d}-{j}", a["app_id"], a["merchant_name"], typ, raw, sign, contrib,
                           "财务结算系统", "2026-01-29"])
table(ws, ["清算条目ID", "申请编号", "商家名称", "项目类型", "原始金额CNY", "净额符号", "净额贡献CNY", "来源", "关账日"],
      entry_rows, fmts={5: NUM2, 6: INT, 7: NUM2}, widths=[16, 12, 20, 18, 16, 10, 16, 20, 14])
assert len(entry_rows) == TOTAL_APPS * 4

ws2 = wb.create_sheet("商家清零汇总")
title(ws2, f"{ENTITY} · 附件04 商家清零事项与资金汇总", 14)
rows2 = []
for a in apps:
    rows2.append([a["app_id"], a["merchant_name"], a["open_orders"], a["open_aftersales"], a["unresolved_complaints"],
                  a["order_receivable"], a["refund_reserve"], a["platform_fee"], a["adjustment"], a["net_settlement"],
                  a["auto_transfer_auth"], "就绪" if a["settlement_ready"] else "未就绪", a["block_reasons"], a["eligibility_label"]])
table(ws2, ["申请编号", "商家名称", "未结订单", "售后中", "未决投诉", "待结算货款CNY", "退款赔付预留CNY",
            "平台服务费CNY", "清算调整CNY", "清算净额CNY", "自动划转授权", "清算状态", "拦截原因", "通道适用"],
      rows2, fmts={3: INT, 4: INT, 5: INT, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: NUM2, 11: INT},
      widths=[12, 20, 10, 10, 10, 16, 18, 16, 14, 14, 14, 12, 52, 16])

ws3 = wb.create_sheet("保证金台账")
title(ws3, f"{ENTITY} · 附件04 保证金余额、扣减、冻结与可退确认", 9)
rows3 = []
for a in apps:
    rows3.append([a["app_id"], a["merchant_name"], a["deposit_balance"], a["deposit_deduction"], a["deposit_lien"],
                  a["finance_confirmed_release"], a["deposit_release_calc"], a["deposit_diff"], "闭合" if a["deposit_diff"] == 0 else "差异"])
table(ws3, ["申请编号", "商家名称", "保证金余额CNY", "扣减CNY", "冻结CNY", "财务确认可退CNY",
            "复算可退CNY", "勾稽差CNY", "勾稽状态"],
      rows3, fmts={3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2},
      widths=[12, 20, 16, 14, 14, 18, 16, 14, 12])

ws4 = wb.create_sheet("清零口径")
title(ws4, f"{ENTITY} · 附件04 清零与资金口径", 4)
policy_rows = [
    ["POL-01", "清零事项", "未结订单、售后中工单、未决投诉均必须为0", "任一不为0即不适用简化通道"],
    ["POL-02", "清算净额", "待结算货款-退款赔付预留-平台服务费+清算调整", "Decimal与ROUND_HALF_UP口径，保留2位小数"],
    ["POL-03", "小额自动划转", "清算净额绝对值≤500.00且授权=1", "用于简化通道快速结算"],
    ["POL-04", "保证金勾稽", "复算可退=余额-扣减-冻结，并须与财务确认可退一致", "勾稽差必须为0"],
]
table(ws4, ["口径编号", "口径名称", "计算/判定规则", "审批后果"], policy_rows,
      widths=[10, 20, 82, 48])
wb.save(os.path.join(ATT, ATT_NAMES[3]))

# ============================================================
# 八、附件05 快速审批链与提交时效记录
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "审批链规则"
title(ws, f"{ENTITY} · 附件05 协商退出快速审批链规则", 7)
chain_rows = [
    ["N1", "清退专员初审", 4, "核验七项适用条件、双录与五项材料", "不适用立即驳回", "无"],
    ["N2", "结算复核", 4, "复核清算净额、自动划转授权、保证金勾稽", "资金异常退回", "无"],
    ["N3", "商家运营负责人终审", 8, "确认退出安排、店铺关闭计划与归档动作", "重大风险升级", "法务必签不适用；仅升级情形补充"],
]
table(ws, ["节点", "审批岗位", "节点SLA小时", "核验职责", "退回/驳回规则", "法务要求"], chain_rows,
      fmts={3: NUM1}, widths=[10, 22, 14, 62, 34, 40])
notes(ws, 8, ["快速链总SLA=4+4+8=16小时；本通道不默认法务必签。强制清退触发后不得留在本链。"], 7)

ws2 = wb.create_sheet("提交与节点流水")
title(ws2, f"{ENTITY} · 附件05 提交与节点流水", 17)
flow_rows = []
sub_seq = 1
for a in apps:
    if a["outcome"] == "拦截转普通协商":
        continue
    flow_rows.append([f"SUB-{sub_seq:03d}", a["app_id"], a["merchant_name"], a["outcome"], a["submission_type"],
                      a["first_submit_at"], a["returned_at"], a["effective_submit_at"], a["correction_hours"],
                      a["n1_hours"], a["n2_hours"], a["n3_hours"], a["completed_nodes"], a["total_chain_hours"],
                      a["approval_status"], a["sla_status"], a["completed_at"]])
    sub_seq += 1
table(ws2, ["提交编号", "申请编号", "商家名称", "批次处理结果", "提交类型", "首次提交时间", "退回/驳回时间",
            "有效提交时间", "补正用时h", "节点1用时h", "节点2用时h", "节点3用时h", "已完成节点数",
            "链上累计用时h", "审批状态", "SLA判定", "完成/驳回时间"],
      flow_rows, fmts={6: DT_FMT, 7: DT_FMT, 8: DT_FMT, 9: NUM1, 10: NUM1, 11: NUM1, 12: NUM1, 13: INT, 14: NUM1, 17: DT_FMT},
      widths=[12, 12, 20, 18, 14, 17, 17, 17, 12, 12, 12, 12, 14, 14, 12, 16, 17])
assert len(flow_rows) == len(accepted) + len(misfiled_cases)

ws3 = wb.create_sheet("通道拦截记录")
title(ws3, f"{ENTITY} · 附件05 通道拦截记录", 8)
block_rows = []
for a in intercepted_cases:
    block_rows.append([f"BLK-{a['idx']:03d}", a["app_id"], a["merchant_name"], a["block_reasons"], a["fail_count"],
                       a["correct_route"], a["owner"], "提交前拦截，未进入快速审批链"])
table(ws3, ["拦截编号", "申请编号", "商家名称", "拦截原因", "不适用项数", "正确通道", "拦截人", "处理结论"],
      block_rows, fmts={5: INT}, widths=[12, 12, 20, 62, 12, 20, 14, 36])

ws4 = wb.create_sheet("时效审计口径")
title(ws4, f"{ENTITY} · 附件05 时效审计口径", 5)
sla_rows = [
    ["SLA-01", "快速链总时限", "节点1 4h+节点2 4h+节点3 8h=16h", "已完成审批按有效提交至终审完成计时", "补正后受理自有效提交重算"],
    ["SLA-02", "审批中状态", f"以{CUTOFF.strftime('%Y-%m-%d %H:%M')}为基准时点", "已用≤16h为审批中未超期", "已用>16h为审批中已超期"],
    ["SLA-03", "误提驳回", "不符合简化条件的提交在节点1驳回", "不计入快速链SLA达标率", "单列误判判例"],
    ["SLA-04", "节点判定", "节点1≤4h、节点2≤4h、节点3≤8h", "节点超期与总SLA分别统计", "在审节点按已用时长标识风险"],
]
table(ws4, ["口径编号", "口径名称", "规则", "达标判定", "边界"], sla_rows,
      widths=[10, 20, 62, 52, 42])
wb.save(os.path.join(ATT, ATT_NAMES[4]))

# ============================================================
# 九、交付物：七表提交报告（真实公式+OOXML缓存）
# ============================================================
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "提交结论总览"
ws_elig = wb.create_sheet("适用条件逐户核验")
ws_mat = wb.create_sheet("双录与材料核验")
ws_fin = wb.create_sheet("清零事项与资金测算")
ws_flow = wb.create_sheet("快速审批提交明细")
ws_rev = wb.create_sheet("误判复盘与时效分析")
ws_rep = wb.create_sheet("审批报告与后续动作")

# ---- Sheet4 清零事项与资金测算（先写，供Sheet2引用） ----
fin_header = ["申请编号", "商家名称", "待结算货款CNY", "退款赔付预留CNY", "平台服务费CNY", "清算调整CNY",
              "清算净额CNY", "净额绝对值CNY", "自动划转授权", "清算就绪", "保证金余额CNY", "保证金扣减CNY",
              "保证金冻结CNY", "财务确认可退CNY", "复算可退CNY", "保证金勾稽差CNY", "勾稽状态",
              "未结订单", "售后中", "未决投诉", "清零事项合计", "清零状态"]
title(ws_fin, f"{ENTITY} · {BATCH} 协商退出清零事项与资金测算", len(fin_header))
for c, h in enumerate(fin_header, 1):
    put(ws_fin, 3, c, h, bold=True, fill=HDR_FILL)
fin_rows = []
for r, a in enumerate(apps, 4):
    row = [
        a["app_id"], a["merchant_name"], a["order_receivable"], a["refund_reserve"], a["platform_fee"], a["adjustment"],
        F(f"=C{r}-D{r}-E{r}+F{r}", a["net_settlement"]),
        F(f"=ABS(G{r})", a["abs_net"]),
        a["auto_transfer_auth"],
        F(f"=IF(AND(H{r}<=500,I{r}=1),1,0)", a["settlement_ready"]),
        a["deposit_balance"], a["deposit_deduction"], a["deposit_lien"], a["finance_confirmed_release"],
        F(f"=K{r}-L{r}-M{r}", a["deposit_release_calc"]),
        F(f"=O{r}-N{r}", a["deposit_diff"]),
        F(f"=IF(P{r}=0,\"闭合\",\"差异\")", "闭合"),
        a["open_orders"], a["open_aftersales"], a["unresolved_complaints"],
        F(f"=SUM(R{r}:T{r})", a["open_orders"] + a["open_aftersales"] + a["unresolved_complaints"]),
        F(f"=IF(AND(U{r}=0,J{r}=1,M{r}=0),\"清零就绪\",\"存在拦截\")",
          "清零就绪" if (a["open_orders"] + a["open_aftersales"] + a["unresolved_complaints"] == 0 and a["settlement_ready"] and not a["deposit_lien"]) else "存在拦截"),
    ]
    fin_rows.append(row)
fin_fmts = {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2, 9: INT, 10: INT,
            11: NUM2, 12: NUM2, 13: NUM2, 14: NUM2, 15: NUM2, 16: NUM2, 18: INT, 19: INT, 20: INT, 21: INT}
for i, row in enumerate(fin_rows, 4):
    for c, v in enumerate(row, 1):
        put(ws_fin, i, c, v, fmt=fin_fmts.get(c))
autowidth(ws_fin, [12, 20, 15, 17, 15, 14, 14, 15, 14, 10, 15, 15, 15, 18, 15, 17, 12, 10, 10, 10, 13, 14])
wrap_all(ws_fin)

# ---- Sheet2 适用条件逐户核验 ----
elig_header = ["申请编号", "商家ID", "商家名称", "经营类目", "主动退出意愿确认", "强制触发数", "未结订单", "售后中",
               "未决投诉", "清算净额CNY", "自动划转授权", "保证金冻结CNY", "意愿条件", "非强制条件", "订单清零",
               "售后清零", "投诉清零", "清算条件", "保证金条件", "不适用项数", "通道适用判定", "批次处理结果", "主要拦截原因"]
title(ws_elig, f"{ENTITY} · {BATCH} 协商退出简化通道适用条件逐户核验", len(elig_header))
for c, h in enumerate(elig_header, 1):
    put(ws_elig, 3, c, h, bold=True, fill=HDR_FILL)
for r, a in enumerate(apps, 4):
    vals = [
        a["app_id"], a["merchant_id"], a["merchant_name"], a["category"], a["voluntary_input"], a["forced_trigger"],
        a["open_orders"], a["open_aftersales"], a["unresolved_complaints"],
        F(f"='清零事项与资金测算'!G{r}", a["net_settlement"]),
        a["auto_transfer_auth"], a["deposit_lien"],
        F(f"=IF(E{r}=1,1,0)", a["checks"]["voluntary"]),
        F(f"=IF(F{r}=0,1,0)", a["checks"]["nonforced"]),
        F(f"=IF(G{r}=0,1,0)", a["checks"]["orders"]),
        F(f"=IF(H{r}=0,1,0)", a["checks"]["aftersales"]),
        F(f"=IF(I{r}=0,1,0)", a["checks"]["complaints"]),
        F(f"=IF(AND(ABS(J{r})<=500,K{r}=1),1,0)", a["checks"]["settlement"]),
        F(f"=IF(L{r}=0,1,0)", a["checks"]["deposit"]),
        F(f"=7-SUM(M{r}:S{r})", a["fail_count"]),
        F(f"=IF(T{r}=0,\"适用简化通道\",\"不适用简化通道\")", a["eligibility_label"]),
        a["outcome"], a["block_reasons"],
    ]
    fmts = {5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: NUM2, 11: INT, 12: NUM2,
            13: INT, 14: INT, 15: INT, 16: INT, 17: INT, 18: INT, 19: INT, 20: INT}
    for c, v in enumerate(vals, 1):
        put(ws_elig, r, c, v, fmt=fmts.get(c))
autowidth(ws_elig, [12, 12, 20, 14, 16, 12, 10, 10, 10, 14, 14, 15, 10, 10, 10, 10, 10, 10, 11, 11, 16, 18, 62])
wrap_all(ws_elig)

# ---- Sheet3 双录与材料核验 ----
mat_header = ["申请编号", "商家名称", "录音时长秒", "录像时长秒", "录制距提交天数", "身份核验通过", "关键声明齐全数",
              "音视频时间差分钟", "双录有效", "退出申请表", "身份授权材料", "清零快照", "保证金处置确认", "双录文件包",
              "最终缺失项数", "最终材料状态", "初始缺陷项数", "初始材料状态", "补正类型", "补正用时h"]
title(ws_mat, f"{ENTITY} · {BATCH} 主动退出意愿双录与简化材料核验", len(mat_header))
for c, h in enumerate(mat_header, 1):
    put(ws_mat, 3, c, h, bold=True, fill=HDR_FILL)
for r, a in enumerate(apps, 4):
    m = a["final_double"]
    flags = a["final_flags"]
    vals = [
        a["app_id"], a["merchant_name"], m["audio_seconds"], m["video_seconds"], m["age_days"], m["identity_verified"],
        m["key_statement_count"], m["av_interval_minutes"],
        F(f"=IF(AND(C{r}>=180,D{r}>=120,E{r}<=10,F{r}=1,G{r}=3,H{r}<=15),1,0)", int(double_valid(m))),
        flags["exit_application"], flags["identity_auth"], flags["clearing_snapshot"], flags["deposit_confirmation"], flags["double_record_package"],
        F(f"=5-SUM(J{r}:N{r})+IF(I{r}=1,0,1)", a["final_defect_count"]),
        F(f"=IF(O{r}=0,\"完整\",\"需补正\")", "完整" if a["final_defect_count"] == 0 else "需补正"),
        a["initial_defect_count"],
        F(f"=IF(Q{r}=0,\"初始完整\",\"初始需补正\")", "初始完整" if a["initial_defect_count"] == 0 else "初始需补正"),
        a["correction_type"], a["correction_hours"],
    ]
    fmts = {3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT,
            13: INT, 14: INT, 15: INT, 17: INT, 20: NUM1}
    for c, v in enumerate(vals, 1):
        put(ws_mat, r, c, v, fmt=fmts.get(c))
autowidth(ws_mat, [12, 20, 12, 12, 16, 13, 16, 17, 10, 12, 14, 12, 16, 12, 13, 14, 13, 14, 34, 12])
wrap_all(ws_mat)

# ---- Sheet5 快速审批提交明细 ----
flow_header = ["申请编号", "商家名称", "批次处理结果", "提交类型", "首次提交时间", "退回/拦截时间", "有效提交时间",
               "补正用时h", "审批链类型", "节点1用时h", "节点2用时h", "节点3用时h", "已完成节点数", "链上累计用时h",
               "驳回/拦截用时h", "快速链SLA小时", "SLA判定", "审批状态", "节点1判定", "节点2判定", "节点3判定", "备注"]
title(ws_flow, f"{ENTITY} · {BATCH} 协商退出快速审批提交明细", len(flow_header))
for c, h in enumerate(flow_header, 1):
    put(ws_flow, 3, c, h, bold=True, fill=HDR_FILL)
for r, a in enumerate(apps, 4):
    chain_type = ("未进入快速链" if a["outcome"] == "拦截转普通协商" else
                  "误提快速链" if a["outcome"] == "误提简化驳回" else "快速三节点链")
    vals = [
        a["app_id"], a["merchant_name"], a["outcome"], a["submission_type"], a["first_submit_at"], a["returned_at"],
        a["effective_submit_at"], a["correction_hours"],
        F(f"=IF(C{r}=\"拦截转普通协商\",\"未进入快速链\",IF(C{r}=\"误提简化驳回\",\"误提快速链\",\"快速三节点链\"))", chain_type),
        a["n1_hours"], a["n2_hours"], a["n3_hours"], a["completed_nodes"],
        F(f"=SUM(J{r}:L{r})", a["total_chain_hours"]),
        a["reject_hours"], Decimal("16.0"),
        F(f"=IF(C{r}=\"拦截转普通协商\",\"不适用\",IF(C{r}=\"误提简化驳回\",\"误提驳回不计SLA\",IF(R{r}=\"审批中\",IF(N{r}<=P{r},\"审批中未超期\",\"审批中已超期\"),IF(N{r}<=P{r},\"达标\",\"超期\"))))", a["sla_status"]),
        a["approval_status"],
        F(f"=IF(C{r}=\"拦截转普通协商\",\"不适用\",IF(C{r}=\"误提简化驳回\",\"不适用\",IF(J{r}=0,\"不适用\",IF(J{r}<=4,\"达标\",\"超期\"))))", a["n1_status"]),
        F(f"=IF(C{r}=\"拦截转普通协商\",\"不适用\",IF(C{r}=\"误提简化驳回\",\"不适用\",IF(K{r}=0,\"不适用\",IF(K{r}<=4,\"达标\",\"超期\"))))", a["n2_status"]),
        F(f"=IF(C{r}=\"拦截转普通协商\",\"不适用\",IF(C{r}=\"误提简化驳回\",\"不适用\",IF(L{r}=0,\"不适用\",IF(L{r}<=8,\"达标\",\"超期\"))))", a["n3_status"]),
        a["block_reasons"] if not a["eligible"] else "按快速三节点链流转",
    ]
    fmts = {5: DT_FMT, 6: DT_FMT, 7: DT_FMT, 8: NUM1, 10: NUM1, 11: NUM1, 12: NUM1, 13: INT, 14: NUM1, 15: NUM1, 16: NUM1}
    for c, v in enumerate(vals, 1):
        put(ws_flow, r, c, v, fmt=fmts.get(c))
autowidth(ws_flow, [12, 20, 18, 14, 17, 17, 17, 12, 16, 12, 12, 12, 14, 14, 14, 14, 18, 12, 12, 12, 12, 56])
wrap_all(ws_flow)

# ---- Sheet6 误判复盘与时效分析 ----
title(ws_rev, f"{ENTITY} · {BATCH} 简化通道误判复盘与快速审批时效分析", 9)
rev_headers = ["判例ID", "申请编号", "商家名称", "误提原因", "实际不适用项数", "驳回节点", "驳回用时h", "正确通道", "复盘结论"]
for c, h in enumerate(rev_headers, 1):
    put(ws_rev, 3, c, h, bold=True, fill=HDR_FILL)
for rr, a in enumerate(misfiled_cases, 4):
    case_id, reason, node, hours = MISFILED[a["idx"]]
    app_row = a["idx"] + 3
    vals = [case_id, a["app_id"], a["merchant_name"], reason,
            F(f"='适用条件逐户核验'!T{app_row}", a["fail_count"]), node, hours, a["correct_route"],
            "不符合简化条件走简化被驳回；提交前必须完成七项条件复核"]
    for c, v in enumerate(vals, 1):
        put(ws_rev, rr, c, v, fmt=NUM1 if c in {5, 7} else None)
autowidth(ws_rev, [10, 12, 20, 30, 15, 16, 12, 20, 70])
notes(ws_rev, 8, ["误判判例均来自真实批量数据：不符合简化通道条件的申请即使进入快速链，也必须在节点1驳回并改走正确通道。"], 9)

metric_names = [
    "快速链受理户数", "审批已通过", "审批中", "SLA达标", "SLA超期", "已完成达标率", "审批中未超期", "审批中已超期",
    "节点1超期次数", "节点2超期次数", "节点3超期次数", "补正后受理户数", "平均补正用时h", "最大补正用时h",
    "最终双录有效户数", "最终材料完整户数", "保证金勾稽差异户数", "通道分流闭合"
]
metric_row = {name: 12 + i for i, name in enumerate(metric_names)}
ws_rev.cell(row=10, column=1, value="时效与质量指标").font = TITLE_FONT
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_rev, 11, c, h, bold=True, fill=HDR_FILL)
cr = "'快速审批提交明细'!$C$4:$C$39"
sr = "'快速审批提交明细'!$R$4:$R$39"
qr = "'快速审批提交明细'!$Q$4:$Q$39"
hr = "'快速审批提交明细'!$H$4:$H$39"
metrics = {
    "快速链受理户数": (f"=COUNTIF({cr},\"直提受理\")+COUNTIF({cr},\"补正后受理\")", len(accepted), "户", "直提受理+补正后受理"),
    "审批已通过": (f"=COUNTIF({sr},\"已通过\")", len(completed), "户", "快速链已完成终审"),
    "审批中": (f"=COUNTIF({sr},\"审批中\")", len(pending), "户", "基准时点仍在快速链"),
    "SLA达标": (f"=COUNTIF({qr},\"达标\")", len(passed), "户", "已完成且≤16h"),
    "SLA超期": (f"=COUNTIF({qr},\"超期\")", len(overdue), "户", "已完成且>16h"),
    "已完成达标率": (f"=B{metric_row['SLA达标']}/B{metric_row['审批已通过']}", float(pass_rate), "比例", "SLA达标/审批已通过，百分比保留6位小数"),
    "审批中未超期": (f"=COUNTIF({qr},\"审批中未超期\")", sla_counts["审批中未超期"], "户", "审批中且累计≤16h"),
    "审批中已超期": (f"=COUNTIF({qr},\"审批中已超期\")", sla_counts["审批中已超期"], "户", "审批中且累计>16h"),
    "节点1超期次数": ("=COUNTIF('快速审批提交明细'!$S$4:$S$39,\"超期\")", node_overdue_counts["节点1"], "次", "节点1>4h"),
    "节点2超期次数": ("=COUNTIF('快速审批提交明细'!$T$4:$T$39,\"超期\")", node_overdue_counts["节点2"], "次", "节点2>4h"),
    "节点3超期次数": ("=COUNTIF('快速审批提交明细'!$U$4:$U$39,\"超期\")", node_overdue_counts["节点3"], "次", "节点3>8h"),
    "补正后受理户数": (f"=COUNTIF({cr},\"补正后受理\")", len(correction_cases), "户", "初始材料或双录有1项缺陷且已补正"),
    "平均补正用时h": (f"=ROUND(AVERAGEIF({hr},\">0\"),6)", float(avg_correction_hours), "小时", "只统计补正后受理"),
    "最大补正用时h": (f"=MAX({hr})", float(max_correction_hours), "小时", "补正用时最大值"),
    "最终双录有效户数": ("=SUM('双录与材料核验'!$I$4:$I$39)", final_double_valid_count, "户", "最终双录六项口径同时满足"),
    "最终材料完整户数": ("=COUNTIF('双录与材料核验'!$P$4:$P$39,\"完整\")", final_material_complete_count, "户", "最终缺失项数=0"),
    "保证金勾稽差异户数": ("=COUNTIF('清零事项与资金测算'!$Q$4:$Q$39,\"差异\")", 0, "户", "复算可退-财务确认可退≠0"),
    "通道分流闭合": (f"=IF(B{metric_row['快速链受理户数']}+COUNTIF({cr},\"拦截转普通协商\")+COUNTIF({cr},\"误提简化驳回\")=COUNTA('适用条件逐户核验'!$A$4:$A$39),\"闭合\",\"不闭合\")", "闭合", "校验", "快速链受理+拦截+误提=36"),
}
for name in metric_names:
    rr = metric_row[name]
    formula, expected, unit, desc = metrics[name]
    put(ws_rev, rr, 1, name)
    fmt = PCT6 if name == "已完成达标率" else NUM6 if "用时" in name else INT if unit == "户" or unit == "次" else None
    put(ws_rev, rr, 2, F(formula, expected), fmt=fmt)
    put(ws_rev, rr, 3, unit)
    put(ws_rev, rr, 4, desc)
wrap_all(ws_rev)

# ---- Sheet1 提交结论总览 ----
title(ws_sum, f"{ENTITY} · {BATCH} 协商退出商家清退审批简化通道提交结论总览", 4)
summary_names = [
    "申请总户数", "适用简化通道", "不适用简化通道", "直提受理", "补正后受理", "拦截转普通协商", "误提简化驳回",
    "结果计数闭合", "快速链受理", "审批已通过", "审批中", "SLA达标", "SLA超期", "已完成达标率", "审批中未超期",
    "审批中已超期", "最终双录有效", "最终材料完整", "资金勾稽差异", "主动退出意愿不适用", "强制触发不适用",
    "订单清零不适用", "售后清零不适用", "投诉清零不适用", "清算条件不适用", "保证金条件不适用",
    "保证金可退合计CNY", "清算净额绝对值合计CNY"
]
sum_row = {name: 4 + i for i, name in enumerate(summary_names)}
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_sum, 3, c, h, bold=True, fill=HDR_FILL)
er = "'适用条件逐户核验'!$U$4:$U$39"
summary_metrics = {
    "申请总户数": ("=COUNTA('适用条件逐户核验'!$A$4:$A$39)", len(apps), "户", "NEG-001~NEG-036"),
    "适用简化通道": (f"=COUNTIF({er},\"适用简化通道\")", eligibility_counts["适用简化通道"], "户", "七项条件全部满足"),
    "不适用简化通道": (f"=COUNTIF({er},\"不适用简化通道\")", eligibility_counts["不适用简化通道"], "户", "至少一项条件不满足"),
    "直提受理": (f"=COUNTIF({cr},\"直提受理\")", outcome_counts["直提受理"], "户", "初始材料完整且通道适用"),
    "补正后受理": (f"=COUNTIF({cr},\"补正后受理\")", outcome_counts["补正后受理"], "户", "材料或双录补正后进入快速链"),
    "拦截转普通协商": (f"=COUNTIF({cr},\"拦截转普通协商\")", outcome_counts["拦截转普通协商"], "户", "提交前拦截，未进入快速链"),
    "误提简化驳回": (f"=COUNTIF({cr},\"误提简化驳回\")", outcome_counts["误提简化驳回"], "户", "不符合简化条件误提，节点1驳回"),
    "结果计数闭合": (f"=IF(SUM(B{sum_row['直提受理']}:B{sum_row['误提简化驳回']})=B{sum_row['申请总户数']},\"闭合\",\"不闭合\")", "闭合", "校验", "四类处理结果合计=申请总户数"),
    "快速链受理": (f"=B{sum_row['直提受理']}+B{sum_row['补正后受理']}", len(accepted), "户", "直提受理+补正后受理"),
    "审批已通过": (f"=COUNTIF({sr},\"已通过\")", len(completed), "户", "快速链完成三节点"),
    "审批中": (f"=COUNTIF({sr},\"审批中\")", len(pending), "户", "基准时点仍在审批"),
    "SLA达标": (f"=COUNTIF({qr},\"达标\")", len(passed), "户", "已完成且≤16h"),
    "SLA超期": (f"=COUNTIF({qr},\"超期\")", len(overdue), "户", "已完成且>16h"),
    "已完成达标率": (f"=B{sum_row['SLA达标']}/B{sum_row['审批已通过']}", float(pass_rate), "比例", "SLA达标/审批已通过，百分比保留6位小数"),
    "审批中未超期": (f"=COUNTIF({qr},\"审批中未超期\")", sla_counts["审批中未超期"], "户", "审批中累计≤16h"),
    "审批中已超期": (f"=COUNTIF({qr},\"审批中已超期\")", sla_counts["审批中已超期"], "户", "审批中累计>16h"),
    "最终双录有效": ("=SUM('双录与材料核验'!$I$4:$I$39)", final_double_valid_count, "户", "录音、录像、天数、身份、声明、时间差六项合格"),
    "最终材料完整": ("=COUNTIF('双录与材料核验'!$P$4:$P$39,\"完整\")", final_material_complete_count, "户", "五项材料齐且双录有效"),
    "资金勾稽差异": ("=COUNTIF('清零事项与资金测算'!$Q$4:$Q$39,\"差异\")", 0, "户", "保证金复算与财务确认不一致"),
    "主动退出意愿不适用": ("=COUNTIF('适用条件逐户核验'!$M$4:$M$39,0)", criterion_fail_counts["主动退出意愿未确认"], "户", "SC-01"),
    "强制触发不适用": ("=COUNTIF('适用条件逐户核验'!$N$4:$N$39,0)", criterion_fail_counts["强制清退触发"], "户", "SC-02"),
    "订单清零不适用": ("=COUNTIF('适用条件逐户核验'!$O$4:$O$39,0)", criterion_fail_counts["未结订单未清零"], "户", "SC-03"),
    "售后清零不适用": ("=COUNTIF('适用条件逐户核验'!$P$4:$P$39,0)", criterion_fail_counts["售后中工单未清零"], "户", "SC-04"),
    "投诉清零不适用": ("=COUNTIF('适用条件逐户核验'!$Q$4:$Q$39,0)", criterion_fail_counts["未决投诉未清零"], "户", "SC-05"),
    "清算条件不适用": ("=COUNTIF('适用条件逐户核验'!$R$4:$R$39,0)", criterion_fail_counts["清算条件不满足"], "户", "SC-06"),
    "保证金条件不适用": ("=COUNTIF('适用条件逐户核验'!$S$4:$S$39,0)", criterion_fail_counts["保证金冻结"], "户", "SC-07"),
    "保证金可退合计CNY": ("=SUM('清零事项与资金测算'!$O$4:$O$39)", total_deposit_release, "CNY", "复算可退合计"),
    "清算净额绝对值合计CNY": ("=SUM('清零事项与资金测算'!$H$4:$H$39)", total_abs_net, "CNY", "清算净额绝对值合计"),
}
for name in summary_names:
    rr = sum_row[name]
    formula, expected, unit, desc = summary_metrics[name]
    put(ws_sum, rr, 1, name)
    fmt = PCT6 if name == "已完成达标率" else NUM2 if "CNY" in name else INT if unit == "户" else None
    put(ws_sum, rr, 2, F(formula, expected), fmt=fmt)
    put(ws_sum, rr, 3, unit)
    put(ws_sum, rr, 4, desc)
autowidth(ws_sum, [28, 18, 12, 78])
wrap_all(ws_sum)

# ---- Sheet7 审批报告与后续动作 ----
title(ws_rep, f"{ENTITY} · {BATCH} 协商退出审批报告与后续动作", 4)
report_rows = [
    ["批次结论", f"36户协商退出申请：直提受理{outcome_counts['直提受理']}户、补正后受理{outcome_counts['补正后受理']}户、拦截转普通协商{outcome_counts['拦截转普通协商']}户、误提简化驳回{outcome_counts['误提简化驳回']}户；四类计数闭合。", "提交结论总览"],
    ["通道适用", f"七项条件复核后适用简化通道{eligibility_counts['适用简化通道']}户、不适用{eligibility_counts['不适用简化通道']}户；不适用原因覆盖意愿、强制触发、订单、售后、投诉、清算、保证金七个维度。", "适用条件逐户核验"],
    ["双录与材料", f"最终双录有效{final_double_valid_count}户、材料完整{final_material_complete_count}户；{len(correction_cases)}户经补正后受理，平均补正{float(avg_correction_hours):.6f}小时，最大{float(max_correction_hours):.1f}小时。", "双录与材料核验"],
    ["资金勾稽", f"保证金复算可退合计{money(total_deposit_release)} CNY，财务确认与复算差异0户；清算净额绝对值合计{money(total_abs_net)} CNY。", "清零事项与资金测算"],
    ["快速审批", f"快速链受理{len(accepted)}户：已通过{len(completed)}户、审批中{len(pending)}户；已完成SLA达标{len(passed)}户、超期{len(overdue)}户，达标率{pct6(pass_rate)}。", "快速审批提交明细"],
    ["误判复盘", "NEG-005、NEG-014、NEG-025不符合简化条件仍误提快速链，均在节点1驳回；分别改走强制清退或普通协商通道。", "误判复盘与时效分析"],
    ["通道边界", "本题简化通道只保留五项必要材料与三节点快速链，不默认法务必签，不使用强制清退的完整证据包、处罚决定书和分级长链。", "通道对比"],
    ["后续动作", "把七项适用条件前置为提交按钮硬校验；对双录三项声明做文字记录自动抽检；对节点1/2超期增加排班预警；对误提驳回建立提交人回训。", "审批报告"],
]
table(ws_rep, ["主题", "结论与动作", "依据位置"], [r[:3] for r in report_rows], start=3,
      widths=[20, 118, 34])
notes(ws_rep, 14, [f"出具主体：{LEGAL_ENTITY} 平台商家治理组；审批基准时点{CUTOFF.strftime('%Y-%m-%d %H:%M')}。"], 4)

save_with_cache(wb, os.path.join(DEL, DEL_NAME))

# ============================================================
# 十、公式缓存、递归实算与独立复算
# ============================================================
def close(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(float(a), float(b), rel_tol=1e-12, abs_tol=1e-7)
    return a == b


def glob_xlsx(folder):
    return [os.path.join(folder, n) for n in sorted(os.listdir(folder)) if n.endswith(".xlsx")]


def verify_formula_cache():
    errors = []
    max_abs = 0.0
    checks = 0
    for path in sorted(list(glob_xlsx(ATT)) + list(glob_xlsx(DEL))):
        items = FILE_FORMULA_AUDIT.get(os.path.basename(path), [])
        if not items:
            continue
        wf = openpyxl.load_workbook(path, data_only=False)
        wv = openpyxl.load_workbook(path, data_only=True)
        for item in items:
            checks += 1
            sf = wf[item["sheet"]][item["coord"]]
            sv = wv[item["sheet"]][item["coord"]].value
            if sf.data_type != "f" or sf.value != item["formula"]:
                errors.append(f"{os.path.basename(path)}:{item['sheet']}!{item['coord']} formula mismatch")
            if not close(sv, item["expected"]):
                errors.append(f"{os.path.basename(path)}:{item['sheet']}!{item['coord']} cache {sv}!={item['expected']}")
            if isinstance(sv, (int, float)) and isinstance(item["expected"], (int, float)):
                max_abs = max(max_abs, abs(float(sv) - float(item["expected"])))
        wf.close()
        wv.close()
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_formula_evaluation():
    """从原始单元格递归实算全部公式，不信任OOXML缓存。"""
    def flat(v):
        if isinstance(v, (list, tuple)):
            out = []
            for x in v:
                out.extend(flat(x))
            return out
        return [v]

    def numeric(x):
        return isinstance(x, (int, float)) and not isinstance(x, bool)

    def SUM(*args):
        return sum(x for x in flat(list(args)) if numeric(x))

    def COUNTA(*args):
        return sum(1 for x in flat(list(args)) if x is not None)

    def match(val, criteria):
        if isinstance(criteria, str) and len(criteria) >= 2 and criteria[0] in "<>" :
            m = re.match(r"^(>=|<=|>|<)(-?\d+(?:\.\d+)?)$", criteria)
            if m and numeric(val):
                num = float(m.group(2))
                return {">=": val >= num, "<=": val <= num, ">": val > num, "<": val < num}[m.group(1)]
        return val == criteria

    def COUNTIF(rng, criteria):
        return sum(1 for x in flat(rng) if match(x, criteria))

    def COUNTIFS(*args):
        ranges = [flat(args[i]) for i in range(0, len(args), 2)]
        criteria = [args[i] for i in range(1, len(args), 2)]
        return sum(1 for vals in zip(*ranges) if all(match(v, c) for v, c in zip(vals, criteria)))

    def SUMIFS(sum_range, *args):
        values = flat(sum_range)
        ranges = [flat(args[i]) for i in range(0, len(args), 2)]
        criteria = [args[i] for i in range(1, len(args), 2)]
        return sum(v for v, vals in zip(values, zip(*ranges))
                   if numeric(v) and all(match(x, c) for x, c in zip(vals, criteria)))

    def AVERAGEIF(rng, criteria, avg_range=None):
        base = flat(rng)
        values = flat(avg_range) if avg_range is not None else base
        picked = [v for x, v in zip(base, values) if match(x, criteria) and numeric(v)]
        return sum(picked) / len(picked) if picked else 0

    def IF(cond, yes, no):
        return yes if cond else no

    def AND(*args):
        return all(args)

    def MAX(*args):
        vals = [x for x in flat(list(args)) if numeric(x)]
        return max(vals) if vals else 0

    def excel_round(x, n):
        q = Decimal(1).scaleb(-int(n))
        return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))

    ref_re = re.compile(r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?")

    class Evaluator:
        def __init__(self, path):
            self.wb = openpyxl.load_workbook(path, data_only=False)
            self.memo = {}
            self.active = set()

        def value(self, sheet, coord):
            coord = coord.replace("$", "").upper()
            key = (sheet, coord)
            if key in self.memo:
                return self.memo[key]
            if key in self.active:
                raise ValueError("cycle " + str(key))
            self.active.add(key)
            cell = self.wb[sheet][coord]
            if cell.data_type != "f":
                val = cell.value
            else:
                expr = cell.value[1:]
                def repl(m):
                    sn = m.group(1) or m.group(2) or sheet
                    a = m.group(3).replace("$", "").upper()
                    b = m.group(4)
                    ref = a + ((":" + b.replace("$", "").upper()) if b else "")
                    return f"R({sn!r},{ref!r})"
                expr = ref_re.sub(repl, expr)
                expr = expr.replace("<>", "!=")
                expr = re.sub(r"(?<![<>=!])=(?!=)", "==", expr)
                val = self.safe_eval(expr)
            self.active.remove(key)
            self.memo[key] = val
            return val

        def safe_eval(self, expr):
            funcs = dict(R=self.ref, SUM=SUM, COUNTA=COUNTA, COUNTIF=COUNTIF, COUNTIFS=COUNTIFS,
                         SUMIFS=SUMIFS, AVERAGEIF=AVERAGEIF, IF=IF, AND=AND, ABS=abs, MAX=MAX,
                         ROUND=excel_round)
            binops = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b,
                      ast.Mult: lambda a, b: a * b, ast.Div: lambda a, b: a / b}
            cmpops = {ast.Eq: lambda a, b: a == b, ast.NotEq: lambda a, b: a != b,
                      ast.Lt: lambda a, b: a < b, ast.LtE: lambda a, b: a <= b,
                      ast.Gt: lambda a, b: a > b, ast.GtE: lambda a, b: a >= b}
            def walk(node):
                if isinstance(node, ast.Expression):
                    return walk(node.body)
                if isinstance(node, ast.Constant):
                    return node.value
                if isinstance(node, ast.BinOp) and type(node.op) in binops:
                    return binops[type(node.op)](walk(node.left), walk(node.right))
                if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                    v = walk(node.operand)
                    return v if isinstance(node.op, ast.UAdd) else -v
                if isinstance(node, ast.Compare):
                    left = walk(node.left)
                    for op, comp in zip(node.ops, node.comparators):
                        right = walk(comp)
                        if not cmpops[type(op)](left, right):
                            return False
                        left = right
                    return True
                if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in funcs:
                    return funcs[node.func.id](*[walk(a) for a in node.args])
                raise ValueError("unsupported expression: " + ast.dump(node))
            return walk(ast.parse(expr, mode="eval"))

        def ref(self, sheet, ref):
            if ":" not in ref:
                return self.value(sheet, ref)
            min_c, min_r, max_c, max_r = range_boundaries(ref)
            return [[self.value(sheet, f"{get_column_letter(c)}{r}") for c in range(min_c, max_c + 1)]
                    for r in range(min_r, max_r + 1)]

    errors = []
    max_abs = 0.0
    checks = 0
    path = os.path.join(DEL, DEL_NAME)
    ev = Evaluator(path)
    expected_map = {(i["sheet"], i["coord"]): i["expected"] for i in FILE_FORMULA_AUDIT[os.path.basename(path)]}
    for wsx in ev.wb.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type != "f":
                    continue
                checks += 1
                try:
                    actual = ev.value(wsx.title, cell.coordinate)
                    expected = expected_map[(wsx.title, cell.coordinate)]
                    if not close(actual, expected):
                        errors.append(f"{wsx.title}!{cell.coordinate} eval {actual}!={expected}")
                    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
                        max_abs = max(max_abs, abs(round(float(actual), 9) - round(float(expected), 9)))
                except Exception as exc:
                    errors.append(f"{wsx.title}!{cell.coordinate} {type(exc).__name__}:{exc}")
    ev.wb.close()
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_independent_recalc():
    path = os.path.join(DEL, DEL_NAME)
    wbv = openpyxl.load_workbook(path, data_only=True)
    checks = {}
    ss = wbv["提交结论总览"]
    for name in summary_names:
        rr = sum_row[name]
        expected = summary_metrics[name][1]
        checks[f"总览-{name}"] = (ss[f"B{rr}"].value, norm(expected))
    eg = wbv["适用条件逐户核验"]
    for a in apps:
        rr = a["idx"] + 3
        checks[f"{a['app_id']}-不适用项数"] = (eg[f"T{rr}"].value, a["fail_count"])
        checks[f"{a['app_id']}-通道"] = (eg[f"U{rr}"].value, a["eligibility_label"])
    fl = wbv["快速审批提交明细"]
    for a in apps:
        rr = a["idx"] + 3
        checks[f"{a['app_id']}-SLA"] = (fl[f"Q{rr}"].value, a["sla_status"])
    fin = wbv["清零事项与资金测算"]
    for a in apps:
        rr = a["idx"] + 3
        checks[f"{a['app_id']}-清算净额"] = (fin[f"G{rr}"].value, norm(a["net_settlement"]))
        checks[f"{a['app_id']}-保证金勾稽"] = (fin[f"Q{rr}"].value, "闭合")
    errors = []
    max_abs = 0.0
    for name, (actual, expected) in checks.items():
        if not close(actual, expected):
            errors.append(f"{name}: {actual}!={expected}")
        if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
            max_abs = max(max_abs, abs(round(float(actual), 9) - round(float(expected), 9)))
    wbv.close()
    return dict(checks=len(checks), errors=errors, max_abs_error=max_abs)


def verify_no_accidental_attachment_formulas():
    errors = []
    for path in glob_xlsx(ATT):
        wbchk = openpyxl.load_workbook(path, data_only=False, read_only=True)
        for wsx in wbchk.worksheets:
            for row in wsx.iter_rows():
                for cell in row:
                    if cell.data_type == "f":
                        errors.append(f"{os.path.basename(path)}:{wsx.title}!{cell.coordinate}")
        wbchk.close()
    return errors

cache_verify = verify_formula_cache()
formula_eval_verify = verify_formula_evaluation()
recalc_verify = verify_independent_recalc()
accidental_formulas = verify_no_accidental_attachment_formulas()
assert not cache_verify["errors"], cache_verify["errors"][:5]
assert not formula_eval_verify["errors"], formula_eval_verify["errors"][:5]
assert not recalc_verify["errors"], recalc_verify["errors"][:5]
assert not accidental_formulas, accidental_formulas[:5]

# ============================================================
# 十一、stats.json、spec.json、TASK.md与题目档案
# ============================================================
def jsonable(v):
    if isinstance(v, Decimal):
        return float(v)
    if isinstance(v, (date, datetime)):
        return v.isoformat()
    if isinstance(v, dict):
        return {str(k): jsonable(x) for k, x in v.items()}
    if isinstance(v, (list, tuple)):
        return [jsonable(x) for x in v]
    if isinstance(v, set):
        return sorted(jsonable(x) for x in v)
    return v

stats = dict(
    tid=TID, s2=S2, s3=S3, entity=ENTITY, legal_entity=LEGAL_ENTITY, batch=BATCH, currency=CURRENCY,
    cutoff=CUTOFF.isoformat(), scenario="协商退出审批简化通道",
    batch_scope=dict(total_applications=len(apps), application_ids=[a["app_id"] for a in apps],
                     categories=dict(Counter(a["category"] for a in apps))),
    outcomes=dict(counts=dict(outcome_counts), closure=sum(outcome_counts.values()) == len(apps),
                  accepted_fast=len(accepted), completed=len(completed), pending=len(pending)),
    eligibility=dict(counts=dict(eligibility_counts), criterion_fail_counts=criterion_fail_counts,
                     ineligible_applications=[a["app_id"] for a in apps if not a["eligible"]]),
    materials=dict(correction_cases=len(correction_cases), correction_application_ids=[a["app_id"] for a in correction_cases],
                   final_double_valid=final_double_valid_count, final_material_complete=final_material_complete_count,
                   avg_correction_hours=float(avg_correction_hours), max_correction_hours=float(max_correction_hours)),
    finance=dict(total_deposit_release=float(total_deposit_release), total_abs_net=float(total_abs_net),
                 deposit_reconciliation_exceptions=0, settlement_rule="abs(net)<=500 and auto_transfer_auth=1"),
    sla=dict(target_hours=16, node_targets={"节点1": 4, "节点2": 4, "节点3": 8},
             completed=len(completed), passed=len(passed), overdue=len(overdue), pass_rate=float(pass_rate),
             pending_ontrack=sla_counts["审批中未超期"], pending_overdue=sla_counts["审批中已超期"],
             node_overdue_counts=node_overdue_counts),
    misjudgment=dict(count=len(misfiled_cases), cases=[dict(case_id=MISFILED[a["idx"]][0], app_id=a["app_id"],
                     reason=MISFILED[a["idx"]][1], fail_count=a["fail_count"], correct_route=a["correct_route"])
                     for a in misfiled_cases]),
    formulas=dict(by_file=FILE_FORMULA_COUNTS, total=sum(FILE_FORMULA_COUNTS.values()),
                  cache_verification=cache_verify, formula_evaluation=formula_eval_verify,
                  independent_recalculation=recalc_verify, accidental_attachment_formulas=accidental_formulas),
    applications=[dict(idx=a["idx"], app_id=a["app_id"], merchant_id=a["merchant_id"], outcome=a["outcome"],
                       eligible=a["eligible"], fail_count=a["fail_count"], block_reasons=a["block_reasons"],
                       net_settlement=a["net_settlement"], deposit_release=a["deposit_release_calc"],
                       approval_status=a["approval_status"], sla_status=a["sla_status"],
                       total_chain_hours=a["total_chain_hours"]) for a in apps],
    assertions=dict(
        total_is_36=len(apps) == TOTAL_APPS,
        outcome_closure=sum(outcome_counts.values()) == len(apps),
        eligibility_closure=sum(eligibility_counts.values()) == len(apps),
        accepted_closure=len(accepted) == outcome_counts["直提受理"] + outcome_counts["补正后受理"],
        completed_pending_closure=len(accepted) == len(completed) + len(pending),
        sla_completed_closure=len(completed) == len(passed) + len(overdue),
        deposit_reconciliation_zero=all(a["deposit_diff"] == 0 for a in apps),
        corrected_final_materials_complete=all(a["final_defect_count"] == 0 for a in correction_cases),
        misfiled_cases_present=len(misfiled_cases) == 3,
        intercepted_cases_present=len(intercepted_cases) == 5,
        every_fail_dimension_present=all(v > 0 for v in criterion_fail_counts.values()),
        formula_zero_error=len(cache_verify["errors"]) == 0 and len(formula_eval_verify["errors"]) == 0 and len(recalc_verify["errors"]) == 0,
        attachment_count_is_5=len(glob_xlsx(ATT)) == 5,
        deliverable_count_is_1=len(glob_xlsx(DEL)) == 1,
    ),
)
stats = jsonable(stats)
assert all(stats["assertions"].values())
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

prompt = f"""你是{ENTITY}平台商家治理组的资深清退审批专员。平台需要在{BATCH}协商退出批次中提交商家清退审批简化通道报告。批次共{TOTAL_APPS}户商家主动申请退出，材料已按从简口径收集，但提交前必须核验七项适用条件、主动退出意愿确认双录、五项必要材料、订单/售后/投诉清零、资金清算与保证金勾稽，并按快速三节点审批链统计时效。

现提供5份附件：附件01_协商退出申请与商家基础台账.xlsx（36户申请索引、对象计数与通道初判）；附件02_简化通道适用条件与误判判例.xlsx（SC-01~SC-07、材料从简边界、三条误提驳回复盘判例、强制通道对比）；附件03_主动退出意愿双录与材料清单.xlsx（初始/最终双录证据、180行五项材料明细、三项关键声明）；附件04_未结事项与资金清零台账.xlsx（144行清算明细、商家清零汇总、保证金台账、清零口径）；附件05_快速审批链与提交时效记录.xlsx（三节点16小时链、提交流水、通道拦截记录、SLA口径）。

请输出《{DEL_NAME}》，包含7个Sheet：①提交结论总览；②适用条件逐户核验；③双录与材料核验；④清零事项与资金测算；⑤快速审批提交明细；⑥误判复盘与时效分析；⑦审批报告与后续动作。必须完成：逐户复核七项简化通道条件；核验双录录音/录像时长、录制天数、身份核验、三项关键声明和音视频时间差；核对五项材料初始缺陷与补正；按「待结算货款-退款赔付预留-平台服务费+清算调整」复算清算净额，按「余额-扣减-冻结」复算保证金可退；区分直提受理、补正后受理、拦截转普通协商、误提简化驳回；统计快速链三节点SLA、补正用时与审批中状态；复盘不符合条件仍走简化被驳回的判例。

硬性要求：所有户数、分项数、比例、金额和用时必须可由附件复算；36户=直提受理+补正后受理+拦截转普通协商+误提简化驳回；快速链受理=直提受理+补正后受理；已通过+审批中=快速链受理；已完成SLA达标+超期=已通过；保证金勾稽差为0。关键逐户判定、分流、金额、时效、汇总和闭合校验使用真实Excel公式，并写入可回读的OOXML缓存值。"""

steps = [
    f"建立批次索引：锁定{TOTAL_APPS}户协商退出申请，四类处理结果为直提受理{outcome_counts['直提受理']}户、补正后受理{outcome_counts['补正后受理']}户、拦截转普通协商{outcome_counts['拦截转普通协商']}户、误提简化驳回{outcome_counts['误提简化驳回']}户，合计闭合。",
    f"逐户核验SC-01~SC-07：适用简化通道{eligibility_counts['适用简化通道']}户、不适用{eligibility_counts['不适用简化通道']}户；不适用维度覆盖意愿{criterion_fail_counts['主动退出意愿未确认']}、强制触发{criterion_fail_counts['强制清退触发']}、订单{criterion_fail_counts['未结订单未清零']}、售后{criterion_fail_counts['售后中工单未清零']}、投诉{criterion_fail_counts['未决投诉未清零']}、清算{criterion_fail_counts['清算条件不满足']}、保证金{criterion_fail_counts['保证金冻结']}。",
    f"核验主动退出意愿确认双录：有效口径为录音≥180秒、录像/录屏≥120秒、录制距有效提交≤10天、身份核验通过、三项关键声明齐全、音视频时间差≤15分钟；最终双录有效{final_double_valid_count}户。",
    f"核验五项从简材料：{len(correction_cases)}户初始有1项缺陷并补正后受理，平均补正{float(avg_correction_hours):.6f}小时、最大{float(max_correction_hours):.1f}小时；最终材料完整{final_material_complete_count}户。",
    f"复算清零与资金：清算净额=待结算货款-退款赔付预留-平台服务费+清算调整；保证金可退=余额-扣减-冻结；保证金复算可退合计{money(total_deposit_release)} CNY，勾稽差异0户。",
    f"执行快速三节点链：节点1清退专员4h、节点2结算复核4h、节点3商家运营负责人8h，总SLA16h；快速链受理{len(accepted)}户，已通过{len(completed)}户、审批中{len(pending)}户。",
    f"统计SLA：已完成{len(completed)}户中达标{len(passed)}户、超期{len(overdue)}户，达标率{pct6(pass_rate)}；审批中未超期{sla_counts['审批中未超期']}户、已超期{sla_counts['审批中已超期']}户；节点超期次数为N1 {node_overdue_counts['节点1']}、N2 {node_overdue_counts['节点2']}、N3 {node_overdue_counts['节点3']}。",
    "复盘适用性误判：NEG-005因强制清退触发、NEG-014因未决投诉、NEG-025因主动退出意愿声明不完整，不符合条件仍走简化并均在节点1驳回；分别转强制清退审批或普通协商审批。",
    "完成七表交付与审计：提交结论总览、适用条件逐户核验、双录与材料核验、清零事项与资金测算、快速审批提交明细、误判复盘与时效分析、审批报告与后续动作均可跨表追溯，公式缓存、递归实算与独立复算零误差。",
]

golden = f"""《{DEL_NAME}》
（{ENTITY}平台商家治理组 · {BATCH}协商退出审批简化通道批次 · 审批基准时点{CUTOFF.strftime('%Y-%m-%d %H:%M')} · CNY）

一、批次提交结论
本批次共{TOTAL_APPS}户商家主动申请协商退出。直提受理{outcome_counts['直提受理']}户、补正后受理{outcome_counts['补正后受理']}户、拦截转普通协商{outcome_counts['拦截转普通协商']}户、误提简化驳回{outcome_counts['误提简化驳回']}户；四类合计{TOTAL_APPS}户，计数闭合。快速链受理为直提受理+补正后受理，共{len(accepted)}户。

二、简化通道适用条件
按SC-01~SC-07逐户复核，适用简化通道{eligibility_counts['适用简化通道']}户、不适用{eligibility_counts['不适用简化通道']}户。七类不适用维度均有判例：主动退出意愿未确认{criterion_fail_counts['主动退出意愿未确认']}户、强制清退触发{criterion_fail_counts['强制清退触发']}户、未结订单未清零{criterion_fail_counts['未结订单未清零']}户、售后中工单未清零{criterion_fail_counts['售后中工单未清零']}户、未决投诉未清零{criterion_fail_counts['未决投诉未清零']}户、清算条件不满足{criterion_fail_counts['清算条件不满足']}户、保证金冻结{criterion_fail_counts['保证金冻结']}户。任一条件不满足不得为了提高时效进入简化快速链。

三、主动退出意愿双录与材料从简
双录有效口径为录音≥180秒、录像/录屏≥120秒、录制距有效提交≤10天、身份核验通过、三项关键声明齐全、音视频时间差≤15分钟。最终双录有效{final_double_valid_count}户。五项必要材料为协商退出申请表、主动退出意愿确认双录文件包、经办人身份或授权核验、订单/售后/投诉清零快照、保证金与余额处置确认。{len(correction_cases)}户初始存在1项材料或双录缺陷，补正后全部受理；平均补正{float(avg_correction_hours):.6f}小时，最大{float(max_correction_hours):.1f}小时；最终材料完整{final_material_complete_count}户。

四、清零事项与资金勾稽
清算净额按「待结算货款-退款赔付预留-平台服务费+清算调整」逐户复算，简化通道要求净额绝对值≤500.00 CNY且开通小额余额自动划转授权。保证金可退按「余额-扣减-冻结」复算，复算可退合计{money(total_deposit_release)} CNY；36户财务确认可退与复算可退全部一致，勾稽差异0户。清算净额绝对值合计{money(total_abs_net)} CNY。

五、快速审批链与SLA
简化通道使用三节点短链：节点1清退专员初审4小时、节点2结算复核4小时、节点3商家运营负责人终审8小时，总SLA16小时；不默认法务必签。快速链受理{len(accepted)}户，其中已通过{len(completed)}户、审批中{len(pending)}户。已完成审批中SLA达标{len(passed)}户、超期{len(overdue)}户，达标率{pct6(pass_rate)}；审批中未超期{sla_counts['审批中未超期']}户、审批中已超期{sla_counts['审批中已超期']}户。节点超期次数：节点1 {node_overdue_counts['节点1']}次、节点2 {node_overdue_counts['节点2']}次、节点3 {node_overdue_counts['节点3']}次。

六、适用性误判判例
NEG-005命中售假调查强制清退触发，误提简化后在节点1用{float(MISFILED[5][3]):.1f}小时驳回，应转强制清退审批。NEG-014存在2件未决投诉，误提简化后在节点1用{float(MISFILED[14][3]):.1f}小时驳回，应转普通协商审批。NEG-025双录缺少主动退出声明且有售后投诉，误提简化后在节点1用{float(MISFILED[25][3]):.1f}小时驳回，应重做意愿确认并转普通协商审批。三户均证明：不符合简化条件的申请不得靠快速链提高通过率。

七、与强制清退审批的边界
本题是协商退出简化通道，核心证据是主动退出意愿确认双录和五项从简材料，审批链为三节点16小时。姊妹题强制清退审批使用完整违规证据包、法务必签和分级长链。两类通道的证据结构、适用条件、审批岗位、时效口径与误判后果均不同，不得互相套用。

八、交付物与审计
交付物含7个工作表：提交结论总览、适用条件逐户核验、双录与材料核验、清零事项与资金测算、快速审批提交明细、误判复盘与时效分析、审批报告与后续动作。关键逐户判定、资金、分流、时效和汇总均为真实Excel公式并写入OOXML缓存；公式缓存校验、递归实算与独立回读复算零误差。"""

formula_total = sum(FILE_FORMULA_COUNTS.values())
rubrics = [
    ["批次对象与计数闭合", f"正确识别协商退出批次共{TOTAL_APPS}户；直提受理{outcome_counts['直提受理']}户、补正后受理{outcome_counts['补正后受理']}户、拦截转普通协商{outcome_counts['拦截转普通协商']}户、误提简化驳回{outcome_counts['误提简化驳回']}户，四类合计36户", "批次边界和对象分流是审批提交报告的底座；对象不清会使适用率、SLA和误判统计全部失真", "附件01申请总账/对象计数闭合；交付物提交结论总览、适用条件逐户核验", f"总数{TOTAL_APPS}；四类20/8/5/3；分项合计差0", "允许调整列顺序，但四类互斥且必须覆盖全部申请", "漏户、重复计户、把误提驳回计入快速链受理、四类合计不等于36——批次闭合失败"],
    ["七项简化通道适用条件复核", f"按SC-01~SC-07逐户判定，适用{eligibility_counts['适用简化通道']}户、不适用{eligibility_counts['不适用简化通道']}户；七类不适用维度分别覆盖意愿、强制触发、订单、售后、投诉、清算、保证金", "简化通道不是默认通道；任一条件不满足都必须转普通协商或强制清退，不能为了快而降低门槛", "附件02适用规则；交付物适用条件逐户核验", f"适用28/不适用8；意愿{criterion_fail_counts['主动退出意愿未确认']}、强制{criterion_fail_counts['强制清退触发']}、订单{criterion_fail_counts['未结订单未清零']}、售后{criterion_fail_counts['售后中工单未清零']}、投诉{criterion_fail_counts['未决投诉未清零']}、清算{criterion_fail_counts['清算条件不满足']}、保证金{criterion_fail_counts['保证金冻结']}", "同一户可命中多个不适用项；不适用项分项数不要求合计等于8", "只看材料不看业务清零、把强制触发留在简化链、忽略小额清算授权、把保证金冻结当普通事项——适用性判定失败"],
    ["主动退出意愿确认双录核验", f"正确执行录音≥180秒、录像≥120秒、录制≤10天、身份核验通过、三项关键声明齐全、音视频差≤15分钟；最终双录有效{final_double_valid_count}户", "双录是协商退出简化通道区别于强制清退的核心意愿证据；形式有文件不代表实质有效", "附件03双录初始/最终证据、三项关键声明；交付物双录与材料核验", f"最终有效{final_double_valid_count}户；NEG-025关键声明数2且仍无效", "补正后重新录制可使用最终证据；必须保留初始缺陷与补正链路", "只看文件存在、漏核三项声明、不核录制时效或音视频一致性、把无效双录当材料完整——双录核验失败"],
    ["材料从简与补正链路口径", f"正确识别五项必要材料清单；{len(correction_cases)}户初始各有1项缺陷并补正后受理，平均补正{float(avg_correction_hours):.6f}小时、最大{float(max_correction_hours):.1f}小时；最终材料完整{final_material_complete_count}户", "材料从简是减少非必要证明，不是取消必要核验；补正后SLA必须从有效提交重新起算", "附件03五项材料明细；附件02材料从简边界；交付物双录与材料核验、快速审批提交明细", f"补正{len(correction_cases)}户；缺陷项每户1项；最终完整{final_material_complete_count}户；平均/最大补正用时与明细一致", "允许材料命名微调，但五项必要材料、初始缺陷、最终状态和补正用时不得缺", "要求强制通道证据包才算完整、漏掉补正后重算SLA、把仍缺材料户判为完整——材料口径失败"],
    ["清零事项与资金勾稽复算", f"清算净额按待结算货款-退款赔付预留-平台服务费+清算调整逐户复算；保证金可退按余额-扣减-冻结复算；可退合计{money(total_deposit_release)} CNY，勾稽差异0户", "协商退出虽然链路短，但订单、售后、投诉和资金清零是审批前置条件；资金勾稽差会直接阻断可退金额", "附件04资金清算明细/商家清零汇总/保证金台账；交付物清零事项与资金测算", f"清算净额绝对值合计{money(total_abs_net)} CNY；保证金勾稽差异0户；SC-06边界为绝对值≤500且授权=1", "清算净额可为正或负，判定看绝对值；小额余额自动划转授权必须同时存在", "漏扣退款预留、保证金可退公式写错、只看余额不看冻结、净额绝对值边界误判——资金复算失败"],
    ["四类处理结果与正确通道分流", f"直提受理{outcome_counts['直提受理']}户、补正后受理{outcome_counts['补正后受理']}户、拦截转普通协商{outcome_counts['拦截转普通协商']}户、误提简化驳回{outcome_counts['误提简化驳回']}户；快速链受理=20+8=28户", "分流结果决定审批资源与后续通道；拦截、误提和受理必须分开，不能全部写成已提交", "附件05通道拦截记录；交付物提交结论总览、快速审批提交明细", "快速链受理28；拦截5；误提3；快速链受理+拦截+误提=36", "补正后受理属于快速链受理；误提驳回不属于有效受理，也不计入SLA达标率", "把拦截户写成已提交、把误提驳回计入快速链受理、把普通协商误写成强制清退——分流失败"],
    ["快速三节点链与SLA统计", f"节点1/2/3 SLA为4/4/8小时，总16小时；快速链已通过{len(completed)}户、审批中{len(pending)}户；已完成达标{len(passed)}户、超期{len(overdue)}户，达标率{pct6(pass_rate)}；审批中未超期{sla_counts['审批中未超期']}户、已超期{sla_counts['审批中已超期']}户", "快速链的短时效是简化通道核心价值，但必须区分已完成与审批中，且补正后自有效提交重算", "附件05审批链规则/提交与节点流水/时效审计口径；交付物快速审批提交明细、误判复盘与时效分析", f"达标率20/24={pct6(pass_rate)}；节点超期N1 {node_overdue_counts['节点1']}、N2 {node_overdue_counts['节点2']}、N3 {node_overdue_counts['节点3']}；总SLA=16h", "恰等于SLA判达标；审批中不计入已完成达标率分母，但须按基准时点标识是否已超期", "用首次提交而非有效提交计时、把审批中计入达标率、漏算节点级超期、误提驳回计入SLA——时效统计失败"],
    ["适用性误判判例复盘", "完整复盘NEG-005强制触发、NEG-014未决投诉、NEG-025意愿声明不完整三户：不符合简化条件仍走简化，均在节点1驳回并转正确通道", "误判判例是防止通道滥用的关键控制证据；必须说明误判原因、实际不适用项、驳回节点和正确去向", "附件02误提驳回复盘判例；交付物误判复盘与时效分析", f"3条判例齐全；驳回用时{float(MISFILED[5][3]):.1f}/{float(MISFILED[14][3]):.1f}/{float(MISFILED[25][3]):.1f}小时；正确通道分别为强制清退/普通协商/普通协商", "判例表述顺序可不同，但必须覆盖三户且不得把驳回误写成通过", "漏判例、把不符合条件户改判适用、只写驳回不写正确通道、把强制触发继续留在简化链——误判复盘失败"],
    ["七表交付物、真实公式与缓存质量", f"交付物7个规定Sheet齐全；公式单元格{formula_total}个；OOXML缓存校验{cache_verify['checks']}项、递归实算{formula_eval_verify['checks']}项、独立复算{recalc_verify['checks']}项均零误差", "本题交付核心是可审计审批底稿；公式和缓存保证打开前结果可读、跨表引用可复核、闭合校验可追踪", f"deliverables/{DEL_NAME}；tmp/stats.json", "七表齐全；三类公式校验错误均为0；附件无意外公式；闭合校验均显示闭合", "公式写法可等效，但逐户判定、分流、资金、时效和汇总不得用静态硬编码替代", "只给文本或静态表、公式无缓存、跨表引用错位、闭合校验缺失或不闭合——交付质量失败"],
    ["通道边界与治理改进（加分项）", "明确说明本题协商退出简化通道与姊妹题强制清退审批的区隔：前者主动意愿双录+五项材料+三节点16h短链，后者证据包+法务必签+分级长链；并提出前置硬校验、双录文字记录抽检、节点排班预警、误提回训等可执行改进", "高质量审批报告不仅完成本批提交，还应把误判和超时转化为后续通道治理控制，且不得混用强制通道规则", "附件02通道对比；交付物审批报告与后续动作", "至少4项改进与七项条件、双录、SLA或误判判例直接对应；通道对比维度不少于4项", "改进可侧重系统校验、人员排班或证据治理，但不得建议绕过SC条件或取消双录", "泛泛写加强管理、把法务必签加入简化通道、建议不适用户直接快速通过、改进与本批数据无关——治理深度不足"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = dict(
    tid=TID, s2=S2, s3=S3, industry="零售电商",
    meta_hit=False, skill_desc="", roles="", ability="待领题后按平台技能能力选项勾选（spec-pending）",
    ability_options="", ability_pick=[],
    qualification="具备8年以上零售电商平台商家治理、协商退出、清退审批与结算风控经验，主导过商家主动退出意愿确认双录、简化材料审核、订单售后投诉清零、保证金清算勾稽、快速审批链SLA管理和通道适用性误判复盘；熟悉协商退出简化通道与强制清退审批在证据结构、法务必签、审批链长度和时效口径上的边界，能独立输出含真实公式、OOXML缓存和闭合校验的审批提交报告。",
    prompt=prompt,
    attach_list="；".join(ATT_NAMES) + "（5份）",
    long_attach1="本题必须提供5份附件：附件01固定36户协商退出申请对象与批次索引；附件02固定七项简化通道适用规则、材料从简边界、强制通道对比和三条误提驳回复盘判例；附件03固定主动退出意愿双录初始/最终证据与180行五项材料明细；附件04固定144行资金清算明细、商家清零汇总、保证金台账和清零口径；附件05固定快速三节点审批链、提交流水、通道拦截记录与SLA口径。缺少任一附件，通道适用性、双录材料、资金勾稽、审批时效或误判复盘均不能唯一复算。",
    steps=steps, golden=golden,
    deliverable=DEL_NAME,
    long_attach2=f"《{DEL_NAME}》是本批协商退出商家清退审批的直接提交底稿：提交结论总览给出四类分流与闭合；适用条件逐户核验保留SC-01~SC-07判定；双录与材料核验保留初始缺陷、补正和最终有效性；清零事项与资金测算复算清算净额、保证金可退和勾稽差；快速审批提交明细保留提交、补正、节点用时与SLA；误判复盘与时效分析单列不符合条件走简化被驳回判例；审批报告与后续动作固化通道边界和治理改进。仅文本回复无法承载36户逐项证据、跨表公式和闭合审计。",
    rubrics=rubrics, online=False, difficulty="high",
)
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)

TASK_TEXT = f"""---
title: 提交商家清退审批（协商退出简化通道） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交商家清退审批 · 协商退出简化通道 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取（答案包已生成） |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10组×7字段（第10组加分项） |

## 场景

{ENTITY}平台商家治理组处理{BATCH}协商退出审批简化通道批次。批次共{TOTAL_APPS}户商家主动申请退出。题目要求核验七项简化通道适用条件、主动退出意愿确认双录、五项从简材料、订单/售后/投诉清零、资金清算与保证金勾稽，按快速三节点16小时审批链提交并统计SLA。

## P2 契约

- `meta_hit=false`。
- `skill_desc`、`roles`、`ability_options` 均为空字符串。
- `ability` 为占位串「待领题后按平台技能能力选项勾选（spec-pending）」。
- `ability_pick=[]`。
- QA 预期恰 0 FAIL / 2 WARN；两条 WARN 分别来自空 meta 与无能力预设，不伪造 meta 消除。

## 关键数字（tmp/stats.json 实算）

- 处理结果：直提受理{outcome_counts['直提受理']}户、补正后受理{outcome_counts['补正后受理']}户、拦截转普通协商{outcome_counts['拦截转普通协商']}户、误提简化驳回{outcome_counts['误提简化驳回']}户；合计{TOTAL_APPS}户闭合。
- 通道适用：适用{eligibility_counts['适用简化通道']}户、不适用{eligibility_counts['不适用简化通道']}户；七类不适用维度均有判例。
- 双录材料：最终双录有效{final_double_valid_count}户、最终材料完整{final_material_complete_count}户；补正后受理{len(correction_cases)}户，平均补正{float(avg_correction_hours):.6f}小时。
- 资金勾稽：保证金复算可退合计{money(total_deposit_release)} CNY；勾稽差异0户；清算净额绝对值合计{money(total_abs_net)} CNY。
- 快速审批：受理{len(accepted)}户；已通过{len(completed)}户、审批中{len(pending)}户；已完成达标{len(passed)}户、超期{len(overdue)}户，达标率{pct6(pass_rate)}。
- 误判判例：NEG-005、NEG-014、NEG-025不符合简化条件仍走简化，均在节点1驳回。
- 公式质量：交付物{formula_total}个公式单元格；OOXML缓存、递归实算与独立复算零误差。

## 产物清单

- `attachments/`（5）：{'、'.join(ATT_NAMES)}
- `deliverables/`（1）：{DEL_NAME}（7表：提交结论总览/适用条件逐户核验/双录与材料核验/清零事项与资金测算/快速审批提交明细/误判复盘与时效分析/审批报告与后续动作）
- `tmp/`（恰7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(TASK_TEXT)

DOC_TEXT = f"""---
title: 提交商家清退审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交商家清退审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | 待领取后按平台 meta 回填 |
| 场景 | {ENTITY} {BATCH}协商退出审批简化通道：{TOTAL_APPS}户主动退出申请、主动退出意愿确认双录、材料从简、快速三节点审批与误判复盘 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 完成验证） |

## 作答配置

- P2 契约：`meta_hit=false`；`skill_desc`、`roles`、`ability_options` 留空；`ability` 为占位串；`ability_pick=[]`。
- QA 预期：恰 0 FAIL / 2 WARN。两条 WARN 分别来自 spec-pending 空 meta 与 `meta_hit=false` 无能力预置，不通过伪造 meta 消除。
- 难度：高；联网：否；联网时限：否。
- Rubric：10组×7字段，第10组为加分项；全部数值由 `tmp/gen_data.py` 实算并写入 `tmp/stats.json`。

## 关键数字（tmp/stats.json 自洽）

- 批次规模：{TOTAL_APPS}户协商退出申请。
- 处理结果：直提受理{outcome_counts['直提受理']}户、补正后受理{outcome_counts['补正后受理']}户、拦截转普通协商{outcome_counts['拦截转普通协商']}户、误提简化驳回{outcome_counts['误提简化驳回']}户；分项合计{TOTAL_APPS}户，闭合。
- 通道适用：适用简化通道{eligibility_counts['适用简化通道']}户、不适用{eligibility_counts['不适用简化通道']}户。
- 不适用维度：意愿{criterion_fail_counts['主动退出意愿未确认']}户、强制触发{criterion_fail_counts['强制清退触发']}户、订单{criterion_fail_counts['未结订单未清零']}户、售后{criterion_fail_counts['售后中工单未清零']}户、投诉{criterion_fail_counts['未决投诉未清零']}户、清算{criterion_fail_counts['清算条件不满足']}户、保证金{criterion_fail_counts['保证金冻结']}户。
- 双录与材料：最终双录有效{final_double_valid_count}户、最终材料完整{final_material_complete_count}户；补正后受理{len(correction_cases)}户，平均补正{float(avg_correction_hours):.6f}小时、最大{float(max_correction_hours):.1f}小时。
- 资金：保证金复算可退合计{money(total_deposit_release)} CNY；财务确认与复算差异0户；清算净额绝对值合计{money(total_abs_net)} CNY。
- 快速链：受理{len(accepted)}户；已通过{len(completed)}户、审批中{len(pending)}户；已完成达标{len(passed)}户、超期{len(overdue)}户，达标率{pct6(pass_rate)}；审批中未超期{sla_counts['审批中未超期']}户、已超期{sla_counts['审批中已超期']}户。
- 误判判例：NEG-005强制触发、NEG-014未决投诉、NEG-025主动退出意愿声明不完整；三户均误提简化并在节点1驳回。
- 公式质量：交付物{formula_total}个公式单元格；缓存校验{cache_verify['checks']}项、递归实算{formula_eval_verify['checks']}项、独立复算{recalc_verify['checks']}项全部零误差。

## 与姊妹题 7709037448730808107 的区隔说明

| 维度 | 本题：协商退出简化通道 | 姊妹题：强制清退审批 |
|---|---|---|
| 发起性质 | 商家主动申请协商退出 | 平台因违规或风险发起强制清退 |
| 核心证据 | 主动退出意愿确认双录、五项从简材料、清零与保证金勾稽 | 完整违规证据包、处罚依据、法务必签材料 |
| 审批链 | 清退专员初审+结算复核+商家运营负责人终审，三节点16小时 | 分级审批长链，法务为必签节点 |
| 时效目标 | 快速审批，补正后自有效提交重算 | 长链分级跟踪，时效口径更长 |
| 典型风险 | 不符合简化条件仍误走快速链，被节点1驳回 | 证据不足或法务未签导致审批无效 |
| 判例 | NEG-005/014/025适用性误判驳回 | 与本题不重叠 |

本答案包不复用强制清退审批的证据包结构、法务必签节点或分级长链。本题核心判例是协商退出简化通道适用性误判。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {'；'.join(ATT_NAMES)} |
| `deliverables/`（GT） | {DEL_NAME}（7表，真实Excel公式+OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js（恰7文件） |
| 顶层 | TASK.md；answer.json（94行=70 rubric+24其他） |

## 豆包实验记录

- 状态：未实测（答案包已生成，待领取后按提交流程实测回填）。
"""
with open(DOCS_TASK, "w", encoding="utf-8") as f:
    f.write(DOC_TEXT)

# 禁用词与垃圾扫描：字面量以字符码构造，避免扫描器自我命中。
BAD_WORDS = [
    "".join(map(chr, [0x673a, 0x82b1])),
    "".join(map(chr, [0x44, 0x6f, 0x6f, 0x79, 0x61])),
    "".join(map(chr, [0x4e50, 0x8d2d, 0x4f18, 0x54c1])),
]
BAD_WORDS_LOWER = [w.lower() for w in BAD_WORDS]
JUNK_NAMES = ["_" * 2 + "py" + "cache" + "_" * 2, ".DS_" + "Store"]


def scan_text_tree():
    hits = []
    scanned = 0
    paths = []
    for base, _, files in os.walk(PKG):
        paths.extend(os.path.join(base, fn) for fn in files)
    paths.append(DOCS_TASK)
    for p in paths:
        if not os.path.isfile(p):
            continue
        scanned += 1
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                payload = b"\n".join(z.read(n) for n in z.namelist() if n.endswith((".xml", ".rels"))).decode("utf-8", "ignore")
        else:
            try:
                payload = open(p, encoding="utf-8").read()
            except Exception:
                continue
        low = payload.lower()
        for w in BAD_WORDS_LOWER:
            if w in low:
                hits.append((os.path.relpath(p, ROOT), w))
    return hits, scanned


def scan_residual_paths():
    bad = []
    for base, dirs, files in os.walk(PKG):
        for d in dirs:
            if d in JUNK_NAMES or d == "attempt" + "_input":
                bad.append(os.path.join(base, d))
        for fn in files:
            if fn in JUNK_NAMES:
                bad.append(os.path.join(base, fn))
    return bad

scan_hits, scanned_file_count = scan_text_tree()
residual_hits = scan_residual_paths()
assert not scan_hits, scan_hits
assert not residual_hits, residual_hits
stats["brand_and_junk_scan"] = dict(hits=scan_hits, residual_hits=residual_hits,
                                    scanned_files=scanned_file_count, status="PASS")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("=== 实算摘要 ===")
print(f"total={len(apps)} outcomes={dict(outcome_counts)} eligibility={dict(eligibility_counts)}")
print(f"fast={len(accepted)} completed={len(completed)} pending={len(pending)} pass={len(passed)} overdue={len(overdue)} rate={float(pass_rate):.6f}")
print(f"double_valid={final_double_valid_count} material_complete={final_material_complete_count} corrections={len(correction_cases)} avg_correction={float(avg_correction_hours):.6f}")
print(f"deposit_release={float(total_deposit_release):.2f} abs_net={float(total_abs_net):.2f} formulas={formula_total}")
print(f"cache={cache_verify} eval={formula_eval_verify} recalc={recalc_verify}")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
