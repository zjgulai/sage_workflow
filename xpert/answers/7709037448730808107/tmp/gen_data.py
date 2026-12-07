#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037448730808107 商家清退工作流 > 提交商家清退审批（P2）
场景：棉朵BloomBaby 2026-Q1 强制清退审批批量提交。36个商家按风险评分进入
A重大/B加强/C标准三级审批链；10项证据包组装、法务必签、驳回重报、SLA时效
与超时升级全部自下而上实算。产出5份附件、1份含真实公式与OOXML缓存的交付物、
stats.json、spec.json、TASK.md与题目档案。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037448730808107"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
DOCS_TASK = os.path.join(ROOT, "docs", "tasks", f"{TID}.md")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-Q1"
BATCH_CODE = "2026-Q1-FORCE-TERM"
CUTOFF = datetime(2026, 1, 22, 18, 0)
TOTAL_MERCHANTS = 36
EVIDENCE_REQUIRED = 10
DEL_NAME = f"{ENTITY}_{BATCH}强制清退审批批量提交报告.xlsx"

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
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO_FMT = "0.000000"
PCT_FMT = "0.000000%"


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def money(x):
    return f"{Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}"


def pct(x):
    return f"{float(x) * 100:.6f}%"


def iso_dt(x):
    return x.isoformat(sep=" ") if isinstance(x, datetime) else ""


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
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    wbf.close()
    wbv.close()
    return errors


# ============================================================
# 二、审批链、证据要求、风险评分与36个商家输入
# ============================================================
VIOLATIONS = {
    "counterfeit_sale": dict(label="售假严重违规", base=45, description="经鉴定销售假冒或侵权母婴商品"),
    "quality_fail": dict(label="抽检不合格", base=35, description="平台或监管抽检关键安全项目不合格"),
    "qualification_fraud": dict(label="资质造假", base=40, description="主体、品牌授权或产品资质材料造假"),
    "fulfillment_breach": dict(label="严重履约违规", base=25, description="大面积不发货、虚假发货或拒绝售后"),
    "order_brushing": dict(label="刷单炒信", base=30, description="组织虚假交易、评价操纵或流量造假"),
    "data_misuse": dict(label="消费者数据滥用", base=40, description="违规收集、外传或滥用消费者个人信息"),
}

GRADE_A = {1, 2, 7, 8, 13, 14, 19, 20}
GRADE_B = {3, 4, 9, 10, 15, 16, 21, 22, 25, 26, 27, 31, 32, 33}
GRADE_C = set(range(1, TOTAL_MERCHANTS + 1)) - GRADE_A - GRADE_B
assert len(GRADE_A) == 8 and len(GRADE_B) == 14 and len(GRADE_C) == 14

VIOLATION_BY_IDX = {
    1: "counterfeit_sale", 2: "quality_fail", 3: "qualification_fraud", 4: "fulfillment_breach",
    5: "counterfeit_sale", 6: "fulfillment_breach", 7: "counterfeit_sale", 8: "quality_fail",
    9: "data_misuse", 10: "order_brushing", 11: "fulfillment_breach", 12: "order_brushing",
    13: "counterfeit_sale", 14: "quality_fail", 15: "qualification_fraud", 16: "data_misuse",
    17: "fulfillment_breach", 18: "order_brushing", 19: "counterfeit_sale", 20: "quality_fail",
    21: "qualification_fraud", 22: "fulfillment_breach", 23: "order_brushing", 24: "fulfillment_breach",
    25: "counterfeit_sale", 26: "quality_fail", 27: "order_brushing", 28: "fulfillment_breach",
    29: "order_brushing", 30: "fulfillment_breach", 31: "qualification_fraud", 32: "data_misuse",
    33: "fulfillment_breach", 34: "order_brushing", 35: "fulfillment_breach", 36: "quality_fail",
}
assert set(VIOLATION_BY_IDX) == set(range(1, TOTAL_MERCHANTS + 1))

HELD = {8, 16, 20, 28, 32, 36}
RESUBMITTED = {1, 3, 5, 9, 10, 13, 15, 18, 21, 25, 27, 31}
APPROVED = {1, 2, 3, 5, 9, 11, 13, 15, 19, 23, 25, 26, 29, 34}
assert len(HELD) == 6 and len(RESUBMITTED) == 12 and len(APPROVED) == 14
assert not (HELD & RESUBMITTED) and not (HELD & APPROVED)

EVIDENCE_ITEMS = [
    ("E01", "违规事实认定单", "是", "记录违规事实、规则条款、认定人与复核人"),
    ("E02", "历史违规处罚记录", "否", "拉取近24个月处罚与整改记录"),
    ("E03", "鉴定检测或风控取证", "是", "第三方鉴定、抽检报告、交易风控取证或数据泄露取证"),
    ("E04", "消费者投诉与赔付影响", "否", "投诉量、赔付金额、重点客诉样本"),
    ("E05", "未结订单与履约风险快照", "否", "未发货、在途、售后中与账期未到订单"),
    ("E06", "待结款项与保证金测算", "否", "待结算、保证金、赔付预留和费用口径"),
    ("E07", "商家主体资质核验", "否", "营业执照、授权链、实名信息一致性"),
    ("E08", "告知与申辩记录", "是", "清退告知送达、申辩期限、商家申辩或放弃记录"),
    ("L01", "合同条款适用说明", "是", "平台协议、商家管理规则与强制清退条款适用说明"),
    ("L02", "法务意见书", "是", "法务对证据充分性、程序正当性与清退风险的签字意见"),
]
CRITICAL_INDEXES = {0, 2, 7, 8, 9}
assert len(EVIDENCE_ITEMS) == EVIDENCE_REQUIRED

GRADE_THRESHOLD = {"A重大": 10, "B加强": 9, "C标准": 8}
GRADE_CHAINS = {
    "A重大": [
        ("清退专员证据初审", "清退专员", 4),
        ("平台治理经理复核", "平台治理经理", 6),
        ("法务会签", "法务负责人", 8),
        ("合规负责人复审", "合规负责人", 8),
        ("风控负责人审批", "风控负责人", 12),
        ("平台总经理终审", "平台总经理", 8),
    ],
    "B加强": [
        ("清退专员证据初审", "清退专员", 4),
        ("平台治理经理复核", "平台治理经理", 6),
        ("法务会签", "法务负责人", 8),
        ("合规负责人复审", "合规负责人", 8),
        ("风控负责人审批", "风控负责人", 12),
    ],
    "C标准": [
        ("清退专员证据初审", "清退专员", 4),
        ("平台治理经理复核", "平台治理经理", 6),
        ("法务会签", "法务负责人", 8),
        ("风控负责人审批", "风控负责人", 12),
    ],
}
CHAIN_SLA = {g: sum(x[2] for x in nodes) for g, nodes in GRADE_CHAINS.items()}
assert CHAIN_SLA == {"A重大": 46, "B加强": 38, "C标准": 30}


def gmv_score(gmv):
    if gmv >= 500000:
        return 25
    if gmv >= 200000:
        return 15
    if gmv >= 80000:
        return 8
    return 3


def complaint_score(n):
    if n >= 50:
        return 20
    if n >= 20:
        return 12
    if n >= 8:
        return 6
    return 2


def order_score(n):
    if n >= 300:
        return 10
    if n >= 100:
        return 5
    return 1


def risk_inputs(idx, grade, violation_key):
    # 三个边界判例：85进A重大、60进B加强、59仍属C标准。
    if idx == 1:
        return dict(gmv90=260000, complaints=55, open_orders=150, repeat=False)
    if idx == 3:
        return dict(gmv90=62000, complaints=23, open_orders=130, repeat=False)
    if idx == 5:
        return dict(gmv90=62000, complaints=10, open_orders=150, repeat=False)
    if grade == "A重大":
        profiles = [
            dict(gmv90=680000, complaints=68, open_orders=420, repeat=True),
            dict(gmv90=540000, complaints=55, open_orders=360, repeat=True),
            dict(gmv90=620000, complaints=72, open_orders=390, repeat=True),
        ]
        return profiles[idx % len(profiles)]
    if grade == "B加强":
        profiles = [
            dict(gmv90=62000, complaints=23, open_orders=130, repeat=False),
            dict(gmv90=125000, complaints=10, open_orders=150, repeat=True),
            dict(gmv90=260000, complaints=23, open_orders=42, repeat=False),
            dict(gmv90=260000, complaints=10, open_orders=150, repeat=True),
            dict(gmv90=680000, complaints=4, open_orders=42, repeat=False),
            dict(gmv90=125000, complaints=23, open_orders=150, repeat=True),
            dict(gmv90=62000, complaints=55, open_orders=150, repeat=True),
        ]
        base = VIOLATIONS[violation_key]["base"]
        for offset in range(len(profiles)):
            p = profiles[(idx + offset) % len(profiles)]
            score = (base + gmv_score(p["gmv90"]) + complaint_score(p["complaints"])
                     + order_score(p["open_orders"]) + (10 if p["repeat"] else 0))
            if 60 <= score < 85:
                return p
        raise AssertionError(f"idx{idx} B档无可用风险输入")
    profiles = [
        dict(gmv90=62000, complaints=4, open_orders=42, repeat=False),
        dict(gmv90=125000, complaints=4, open_orders=42, repeat=False),
        dict(gmv90=62000, complaints=10, open_orders=42, repeat=False),
        dict(gmv90=125000, complaints=10, open_orders=150, repeat=False),
    ]
    return profiles[idx % len(profiles)]


PREFIXES = ["澄禾", "沐恩", "星浦", "禾润", "蓝湾", "启蔓", "柔杉", "暖屿", "栀禾", "予安", "森语", "初桐"]
CHANNELS = ["旗舰店", "专营店", "专卖店", "供销店"]
REGIONS = ["华东", "华南", "华北", "西南", "华中", "东北"]

merchants = []
for idx in range(1, TOTAL_MERCHANTS + 1):
    grade = "A重大" if idx in GRADE_A else "B加强" if idx in GRADE_B else "C标准"
    violation_key = VIOLATION_BY_IDX[idx]
    v = VIOLATIONS[violation_key]
    ri = risk_inputs(idx, grade, violation_key)
    gs = gmv_score(ri["gmv90"])
    cs = complaint_score(ri["complaints"])
    os_ = order_score(ri["open_orders"])
    rs = 10 if ri["repeat"] else 0
    risk_score = v["base"] + gs + cs + os_ + rs
    recalc_grade = "A重大" if risk_score >= 85 else "B加强" if risk_score >= 60 else "C标准"
    assert recalc_grade == grade, (idx, risk_score, recalc_grade, grade)
    prefix = PREFIXES[(idx - 1) % len(PREFIXES)]
    merchant_name = f"{prefix}母婴用品{idx:02d}店"
    refund_unit = Decimal("38.00") + Decimal(idx % 7) * Decimal("4.00")
    pending_refund = q2(Decimal(ri["open_orders"]) * refund_unit)
    deposit = Decimal(18000 + (idx % 6) * 7000 + {"A重大": 52000, "B加强": 26000, "C标准": 8000}[grade])
    m = dict(
        idx=idx,
        merchant_id=f"FTM26-{idx:03d}",
        merchant_name=merchant_name,
        company=f"{prefix}（{REGIONS[(idx - 1) % len(REGIONS)]}）母婴用品有限公司",
        violation_key=violation_key,
        violation_label=v["label"],
        violation_base=v["base"],
        gmv90=Decimal(ri["gmv90"]),
        gmv_score=gs,
        complaints=ri["complaints"],
        complaint_score=cs,
        open_orders=ri["open_orders"],
        order_score=os_,
        repeat=ri["repeat"],
        repeat_score=rs,
        risk_score=risk_score,
        grade=grade,
        chain_nodes=len(GRADE_CHAINS[grade]),
        chain_sla=CHAIN_SLA[grade],
        pending_refund=pending_refund,
        deposit=deposit,
        channel=CHANNELS[(idx - 1) % len(CHANNELS)],
        region=REGIONS[(idx - 1) % len(REGIONS)],
        entry_years=1 + (idx % 7),
    )
    merchants.append(m)

assert len(merchants) == TOTAL_MERCHANTS
assert merchants[0]["risk_score"] == 85 and merchants[0]["grade"] == "A重大"
assert merchants[2]["risk_score"] == 60 and merchants[2]["grade"] == "B加强"
assert merchants[4]["risk_score"] == 59 and merchants[4]["grade"] == "C标准"

# ============================================================
# 三、证据包组装、提交路径、驳回重报输入
# ============================================================
B_COND = {4, 10, 21, 25, 27, 33}
C_COND_NINE = {12, 24, 35}
C_COND_EIGHT = {6, 18, 30}
COND = B_COND | C_COND_NINE | C_COND_EIGHT
NONCRITICAL_CODES = ["E04", "E05", "E06", "E07"]
INVALID_ROTATION = ["待补正", "缺失", "不一致", "过期"]

for m in merchants:
    idx = m["idx"]
    statuses = {code: "有效" for code, _, _, _ in EVIDENCE_ITEMS}
    invalid_notes = {}
    if idx in B_COND:
        code = NONCRITICAL_CODES[(idx // 2) % len(NONCRITICAL_CODES)]
        statuses[code] = INVALID_ROTATION[(idx // 2) % len(INVALID_ROTATION)]
        invalid_notes[code] = "非关键材料待补正，不阻断加强链提交"
    elif idx in C_COND_NINE:
        code = NONCRITICAL_CODES[idx % len(NONCRITICAL_CODES)]
        statuses[code] = INVALID_ROTATION[idx % len(INVALID_ROTATION)]
        invalid_notes[code] = "非关键材料缺1项，达到标准链8项门槛"
    elif idx in C_COND_EIGHT:
        codes = [NONCRITICAL_CODES[idx % 4], NONCRITICAL_CODES[(idx + 1) % 4]]
        for j, code in enumerate(codes):
            statuses[code] = INVALID_ROTATION[(idx + j) % len(INVALID_ROTATION)]
            invalid_notes[code] = "非关键材料缺2项，处于标准链提交下限"
    elif idx == 8:
        for code, st in [("L02", "缺失"), ("E04", "待补正"), ("E05", "缺失")]:
            statuses[code] = st
            invalid_notes[code] = "法务意见书缺失且影响材料未闭合"
    elif idx == 16:
        for code in ["E04", "E05"]:
            statuses[code] = "待补正" if code == "E04" else "缺失"
            invalid_notes[code] = "有效证据低于B加强9项门槛"
    elif idx == 20:
        statuses["E03"] = "缺失"
        invalid_notes["E03"] = "关键鉴定检测或风控取证缺失"
    elif idx == 28:
        for code in ["E04", "E06", "E07"]:
            statuses[code] = "缺失" if code != "E06" else "不一致"
            invalid_notes[code] = "有效证据低于C标准8项门槛"
    elif idx == 32:
        statuses["L02"] = "不一致"
        invalid_notes["L02"] = "法务意见书版本与证据包版本不一致"
    elif idx == 36:
        statuses["E08"] = "缺失"
        invalid_notes["E08"] = "告知与申辩记录缺失，程序正当性未闭合"

    valid_count = sum(1 for st in statuses.values() if st == "有效")
    critical_missing = sum(1 for pos, (code, _, _, _) in enumerate(EVIDENCE_ITEMS)
                           if pos in CRITICAL_INDEXES and statuses[code] != "有效")
    threshold = GRADE_THRESHOLD[m["grade"]]
    if critical_missing > 0 or valid_count < threshold:
        evidence_result = "不闭合"
    elif valid_count == EVIDENCE_REQUIRED:
        evidence_result = "完整"
    else:
        evidence_result = "条件完整"
    m.update(
        evidence_statuses=statuses,
        invalid_notes=invalid_notes,
        valid_count=valid_count,
        critical_missing=critical_missing,
        evidence_threshold=threshold,
        evidence_ratio=q6(Decimal(valid_count) / Decimal(EVIDENCE_REQUIRED)),
        evidence_result=evidence_result,
        evidence_gap="；".join(f"{c}{statuses[c]}" for c in invalid_notes) if invalid_notes else "无缺口",
    )

evidence_counts = Counter(m["evidence_result"] for m in merchants)
assert evidence_counts == {"完整": 18, "条件完整": 12, "不闭合": 6}, evidence_counts
assert all((m["evidence_result"] == "不闭合") == (m["idx"] in HELD) for m in merchants)

REJECT_LEGAL = {3, 13, 21, 31}
REJECT_REASONS = [
    "E03鉴定检测或风控取证缺失",
    "E08告知与申辩记录未完成送达确认",
    "L02法务意见书未签字",
    "证据链时间戳不一致",
    "L01合同条款适用说明缺失",
]
for m in merchants:
    idx = m["idx"]
    if idx in HELD:
        m["submission_path"] = "暂缓提交"
        m["final_version"] = "未提交"
    elif idx in RESUBMITTED:
        m["submission_path"] = "驳回重报"
        m["final_version"] = "V2"
    else:
        m["submission_path"] = "首次提交"
        m["final_version"] = "V1"
    if idx in RESUBMITTED:
        delta = 2 + (idx % 2)
        m["initial_valid_count"] = m["valid_count"] - delta
        m["evidence_delta"] = delta
        m["rejection_count"] = 1
        m["resubmission_count"] = 1
        m["correction_hours"] = 10 + (idx * 7) % 22
        m["rejection_node"] = "法务会签" if idx in REJECT_LEGAL else "清退专员证据初审"
        m["rejection_reason"] = REJECT_REASONS[(idx - 1) % len(REJECT_REASONS)]
    else:
        m["initial_valid_count"] = m["valid_count"]
        m["evidence_delta"] = 0
        m["rejection_count"] = 0
        m["resubmission_count"] = 0
        m["correction_hours"] = 0
        m["rejection_node"] = "无"
        m["rejection_reason"] = "无"

submission_counts = Counter(m["submission_path"] for m in merchants)
assert submission_counts == {"首次提交": 18, "驳回重报": 12, "暂缓提交": 6}, submission_counts

# ============================================================
# 四、审批节点流转、驳回重报、SLA与超时升级
# ============================================================
CURRENT_POS = {
    7: 3, 14: 5,
    4: 4, 10: 3, 21: 5, 22: 5, 27: 5, 31: 3, 33: 4,
    6: 2, 12: 3, 17: 4, 18: 3, 24: 2, 30: 4, 35: 4,
}
IN_REVIEW = {m["idx"] for m in merchants if m["submission_path"] != "暂缓提交"} - APPROVED
assert len(IN_REVIEW) == 16 and set(CURRENT_POS) == IN_REVIEW

TIMEOUT_PROFILE = {
    1: [("清退专员证据初审", 2)],
    3: [("法务会签", 10)],
    5: [("风控负责人审批", 4)],
    9: [("平台治理经理复核", 3)],
    13: [("法务会签", 6), ("合规负责人复审", 5)],
    18: [("清退专员证据初审", 4), ("平台治理经理复核", 3)],
    21: [("法务会签", 8), ("风控负责人审批", 4)],
    25: [("风控负责人审批", 4)],
    29: [("清退专员证据初审", 3), ("平台治理经理复核", 2)],
}
TIMEOUT_CATEGORY = {
    "清退专员证据初审": "initial",
    "平台治理经理复核": "manager",
    "法务会签": "legal",
    "合规负责人复审": "compliance",
    "风控负责人审批": "risk",
    "平台总经理终审": "gm",
}
TIMEOUT_LABEL = {
    "initial": "证据初审",
    "manager": "治理复核",
    "legal": "法务会签",
    "compliance": "合规复审",
    "risk": "风控审批",
    "gm": "总经理终审",
}

all_events = []
resubmission_rows = []
precheck_rows = []


def base_duration(idx, seq, sla):
    return max(1, sla - 1 - ((idx + seq) % 3))


def add_event(m, version, seq, node_name, role, sla, started, finished, elapsed, status,
              overdue, escalation, note):
    all_events.append(dict(
        merchant_id=m["merchant_id"], merchant_name=m["merchant_name"], version=version,
        grade=m["grade"], node_seq=seq, node_name=node_name, role=role,
        legal_required="是" if node_name == "法务会签" else "否", sla_hours=sla,
        started_at=started, finished_at=finished, elapsed_hours=elapsed, status=status,
        timeout_flag="是" if overdue > 0 else "否", overdue_hours=overdue,
        escalation_level=escalation, decision_note=note,
    ))


for m in merchants:
    idx = m["idx"]
    chain = GRADE_CHAINS[m["grade"]]
    timeout_map = dict(TIMEOUT_PROFILE.get(idx, []))
    for node_name in timeout_map:
        assert node_name in [n[0] for n in chain], (idx, node_name, m["grade"])
    if m["submission_path"] == "暂缓提交":
        m.update(node_statuses=[""] * 6, nodes_passed=0, current_node="未提交",
                 workflow_status="暂缓未提交", legal_status="未提交", submitted_at=None,
                 finished_at=None, processing_hours=0, elapsed_since_submit=0,
                 timeout_counts={k: 0 for k in TIMEOUT_LABEL}, timeout_events=0,
                 max_overdue=0, escalation_level="无升级", timeout_note="未进入审批链")
        precheck_rows.append(dict(
            merchant_id=m["merchant_id"], merchant_name=m["merchant_name"], grade=m["grade"],
            evidence_result=m["evidence_result"], valid_count=m["valid_count"],
            threshold=m["evidence_threshold"], critical_missing=m["critical_missing"],
            gap=m["evidence_gap"], owner="清退专员", recheck_deadline=CUTOFF + timedelta(hours=24 + idx % 12),
        ))
        continue

    approved = idx in APPROVED
    current_pos = len(chain) if approved else CURRENT_POS[idx]
    statuses = []
    for pos in range(1, len(chain) + 1):
        if approved or pos < current_pos:
            statuses.append("通过")
        elif pos == current_pos:
            statuses.append("审批中")
        else:
            statuses.append("未开始")
    durations = []
    started_nodes = []
    for pos, (node_name, role, sla) in enumerate(chain, 1):
        st = statuses[pos - 1]
        if st not in {"通过", "审批中"}:
            durations.append(0)
            continue
        duration = base_duration(idx, pos, sla)
        if node_name in timeout_map:
            duration = sla + timeout_map[node_name]
        durations.append(duration)
        started_nodes.append(node_name)
    for node_name in timeout_map:
        assert node_name in started_nodes, (idx, node_name, "超时节点未启动")

    if approved:
        process_hours = sum(durations)
        buffer = 2 + (idx % 18)
        finished_at = CUTOFF - timedelta(hours=buffer)
        submitted_at = finished_at - timedelta(hours=process_hours)
    else:
        process_hours = sum(durations)
        finished_at = None
        submitted_at = CUTOFF - timedelta(hours=process_hours)

    # 重报前 V1 驳回事件。法务驳回前先通过初审与经理复核。
    if idx in RESUBMITTED:
        correction = int(m["correction_hours"])
        rejection_finished = submitted_at - timedelta(hours=correction)
        if m["rejection_node"] == "清退专员证据初审":
            v1_elapsed = 2 + (idx % 3)
            v1_start = rejection_finished - timedelta(hours=v1_elapsed)
            add_event(m, "V1", 1, chain[0][0], chain[0][1], chain[0][2], v1_start, rejection_finished,
                      v1_elapsed, "驳回", 0, "无升级", m["rejection_reason"])
        else:
            elapsed_parts = [2 + (idx % 2), 3 + (idx % 2), 4 + (idx % 2)]
            v1_total = sum(elapsed_parts)
            v1_start = rejection_finished - timedelta(hours=v1_total)
            cursor = v1_start
            for pos in range(1, 4):
                node_name, role, sla = chain[pos - 1]
                end = cursor + timedelta(hours=elapsed_parts[pos - 1])
                st = "驳回" if pos == 3 else "通过"
                note = m["rejection_reason"] if pos == 3 else "V1节点通过"
                add_event(m, "V1", pos, node_name, role, sla, cursor, end, elapsed_parts[pos - 1],
                          st, 0, "无升级", note)
                cursor = end
        resubmission_rows.append(dict(
            merchant_id=m["merchant_id"], merchant_name=m["merchant_name"], grade=m["grade"],
            rejection_node=m["rejection_node"], rejection_reason=m["rejection_reason"],
            initial_valid_count=m["initial_valid_count"], final_valid_count=m["valid_count"],
            evidence_delta=m["evidence_delta"], correction_hours=correction,
            v1_rejected_at=rejection_finished, v2_submitted_at=submitted_at,
            result="重报受理" if m["evidence_result"] != "不闭合" else "仍未闭合",
        ))

    # V2/V1 正式节点事件。
    cursor = submitted_at
    case_timeout_counts = {k: 0 for k in TIMEOUT_LABEL}
    case_overdues = []
    pending_events = []
    for pos, (node_name, role, sla) in enumerate(chain, 1):
        st = statuses[pos - 1]
        if st not in {"通过", "审批中"}:
            continue
        elapsed = durations[pos - 1]
        started = cursor
        if st == "通过":
            finished = cursor + timedelta(hours=elapsed)
            cursor = finished
        else:
            finished = None
        overdue = max(0, elapsed - sla)
        if overdue:
            case_timeout_counts[TIMEOUT_CATEGORY[node_name]] += 1
            case_overdues.append(overdue)
        pending_events.append((pos, node_name, role, sla, started, finished, elapsed, st, overdue))
    max_overdue = max(case_overdues) if case_overdues else 0
    timeout_events = sum(case_timeout_counts.values())
    legal_or_compliance_timeout = case_timeout_counts["legal"] + case_timeout_counts["compliance"]
    if timeout_events == 0:
        escalation = "无升级"
    elif legal_or_compliance_timeout > 0 or max_overdue >= 12:
        escalation = "L2委员会升级"
    else:
        escalation = "L1组长升级"
    for pos, node_name, role, sla, started, finished, elapsed, st, overdue in pending_events:
        note = "节点通过"
        if st == "审批中":
            note = "节点审批中"
        if overdue:
            note += f"；超SLA{overdue}小时，{escalation}"
        add_event(m, m["final_version"], pos, node_name, role, sla, started, finished, elapsed,
                  st, overdue, escalation, note)

    padded = statuses + [""] * (6 - len(statuses))
    legal_node_status = padded[2]
    if legal_node_status == "通过":
        legal_status = "已会签"
    elif legal_node_status == "审批中":
        legal_status = "待会签"
    else:
        legal_status = "未进入"
    current_node = "已完成" if approved else chain[current_pos - 1][0]
    elapsed_since_submit = int((CUTOFF - submitted_at).total_seconds() // 3600)
    timeout_note_parts = []
    for cat, cnt in case_timeout_counts.items():
        if cnt:
            timeout_note_parts.append(f"{TIMEOUT_LABEL[cat]}{cnt}件")
    m.update(
        node_statuses=padded, nodes_passed=sum(1 for x in statuses if x == "通过"),
        current_node=current_node, workflow_status="已批准" if approved else "审批中",
        legal_status=legal_status, submitted_at=submitted_at, finished_at=finished_at,
        processing_hours=process_hours, elapsed_since_submit=elapsed_since_submit,
        timeout_counts=case_timeout_counts, timeout_events=timeout_events,
        max_overdue=max_overdue, escalation_level=escalation,
        timeout_note="；".join(timeout_note_parts) if timeout_note_parts else "无超时",
    )

workflow_counts = Counter(m["workflow_status"] for m in merchants)
legal_counts = Counter(m["legal_status"] for m in merchants)
escalation_counts = Counter(m["escalation_level"] for m in merchants)
timeout_event_type_counts = {k: sum(m["timeout_counts"][k] for m in merchants) for k in TIMEOUT_LABEL}
timeout_case_count = sum(1 for m in merchants if m["timeout_events"] > 0)
timeout_event_count = sum(m["timeout_events"] for m in merchants)
assert workflow_counts == {"已批准": 14, "审批中": 16, "暂缓未提交": 6}, workflow_counts
assert legal_counts == {"已会签": 23, "待会签": 5, "未进入": 2, "未提交": 6}, legal_counts
assert timeout_case_count == 9, timeout_case_count
assert timeout_event_count == 13, timeout_event_count
assert escalation_counts == {"无升级": 27, "L1组长升级": 6, "L2委员会升级": 3}, escalation_counts
assert sum(timeout_event_type_counts.values()) == timeout_event_count
assert len(resubmission_rows) == 12 and len(precheck_rows) == 6

# ============================================================
# 五、汇总闭合数字
# ============================================================
grade_counts = Counter(m["grade"] for m in merchants)
violation_counts = Counter(m["violation_label"] for m in merchants)
chain_node_counts = Counter(m["chain_nodes"] for m in merchants)
assert grade_counts == {"A重大": 8, "B加强": 14, "C标准": 14}
assert sum(grade_counts.values()) == TOTAL_MERCHANTS
assert sum(violation_counts.values()) == TOTAL_MERCHANTS
assert sum(chain_node_counts.values()) == TOTAL_MERCHANTS

total_open_orders = sum(m["open_orders"] for m in merchants)
total_pending_refund = sum(m["pending_refund"] for m in merchants)
total_deposit = sum(m["deposit"] for m in merchants)
avg_evidence_ratio = q6(sum(Decimal(m["valid_count"]) for m in merchants) / Decimal(TOTAL_MERCHANTS * EVIDENCE_REQUIRED))
resub_evidence_delta_total = sum(m["evidence_delta"] for m in merchants)
complete_first_count = sum(1 for m in merchants if m["evidence_result"] == "完整" and m["submission_path"] == "首次提交")
timeout_inreview_count = sum(1 for m in merchants if m["timeout_events"] > 0 and m["workflow_status"] == "审批中")

# ============================================================
# 六、附件01 强制清退审批批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总账"
ledger_rows = []
for m in merchants:
    ledger_rows.append([
        m["merchant_id"], m["merchant_name"], m["company"], m["violation_label"], m["gmv90"], m["gmv_score"],
        m["complaints"], m["complaint_score"], m["open_orders"], m["order_score"], m["repeat_score"],
        m["risk_score"], m["grade"], m["chain_nodes"], m["chain_sla"], m["pending_refund"], m["deposit"],
        m["entry_years"], m["channel"], m["region"], m["submission_path"],
    ])
write_table(ws, 1,
            ["商家ID", "商家名称", "主体公司", "违规类型", "90天GMV", "GMV分值", "投诉量", "投诉分值",
             "未结订单", "订单分值", "重复违规分值", "风险总分", "审批等级", "审批链节点数", "审批链SLA小时",
             "待退金额CNY", "保证金余额CNY", "入驻年限", "店铺类型", "区域", "提交路径"],
            ledger_rows,
            fmts={5: NUM2_FMT, 7: INT_FMT, 9: INT_FMT, 12: INT_FMT, 16: NUM2_FMT, 17: NUM2_FMT},
            widths=[13, 22, 34, 18, 14, 10, 10, 10, 10, 10, 12, 10, 10, 12, 13, 14, 16, 10, 12, 10, 12],
            title=f"{ENTITY} · 附件01 {BATCH}强制清退审批批次总账（36个商家）",
            notes=["口径：全部为强制清退通道候选；风险总分=违规基础分+GMV分值+投诉分值+未结订单分值+重复违规分值。"])
ws2 = wb.create_sheet("风险评分规则")
risk_rule_rows = [
    ["违规基础分", "售假45/资质造假40/消费者数据滥用40/抽检不合格35/刷单30/履约25", "按违规主类型取最高适用项"],
    ["GMV分值", "90天GMV≥500000计25；200000-499999计15；80000-199999计8；其余计3", "衡量经营影响面"],
    ["投诉分值", "投诉≥50计20；20-49计12；8-19计6；其余计2", "衡量消费者影响"],
    ["订单分值", "未结订单≥300计10；100-299计5；其余计1", "衡量清退执行牵连面"],
    ["重复违规", "近24个月有同类强制治理记录计10，否则计0", "衡量主观重复风险"],
    ["审批分级", "风险总分≥85为A重大；60-84为B加强；0-59为C标准", "等级决定审批链长度与时效"],
]
write_table(ws2, 1, ["评分项", "分值口径", "用途"], risk_rule_rows,
            widths=[18, 92, 40], title=f"{ENTITY} · 附件01 强制清退审批风险评分规则")
ws3 = wb.create_sheet("违规类型口径")
vio_rows = [[k, v["label"], v["base"], v["description"]] for k, v in VIOLATIONS.items()]
write_table(ws3, 1, ["违规代码", "违规类型", "基础分", "适用说明"], vio_rows,
            widths=[22, 20, 10, 76], title=f"{ENTITY} · 附件01 强制清退违规类型口径")
wb.save(os.path.join(ATT, "附件01_强制清退审批批次总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 清退证据包组装清单
# ============================================================
evidence_detail_rows = []
for m in merchants:
    for pos, (code, name, critical, requirement) in enumerate(EVIDENCE_ITEMS, 1):
        st = m["evidence_statuses"][code]
        collected = CUTOFF - timedelta(hours=30 + m["idx"] * 2 + pos)
        evidence_detail_rows.append([
            f"EV-{m['idx']:03d}-{code}", m["merchant_id"], m["merchant_name"], m["grade"], code, name,
            critical, st, m["final_version"], collected,
            m["invalid_notes"].get(code, "核验通过"), requirement,
        ])
assert len(evidence_detail_rows) == TOTAL_MERCHANTS * EVIDENCE_REQUIRED

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "证据要求矩阵"
req_rows = [[code, name, critical, requirement, "有效才算完成；缺失/过期/不一致/待补正均不计入有效数"]
            for code, name, critical, requirement in EVIDENCE_ITEMS]
write_table(ws, 1, ["证据代码", "证据名称", "是否关键", "取证要求", "有效性口径"], req_rows,
            widths=[10, 28, 10, 68, 58], title=f"{ENTITY} · 附件02 强制清退证据要求矩阵",
            notes=["口径：关键证据为E01、E03、E08、L01、L02；任一关键证据非有效即不闭合。"])
ws2 = wb.create_sheet("商家证据明细")
write_table(ws2, 1,
            ["证据行ID", "商家ID", "商家名称", "审批等级", "证据代码", "证据名称", "是否关键", "最终状态",
             "证据版本", "采集时间", "缺口说明", "取证要求"],
            evidence_detail_rows,
            fmts={10: DT_FMT},
            widths=[16, 13, 22, 10, 10, 28, 10, 12, 10, 16, 44, 64],
            title=f"{ENTITY} · 附件02 商家证据包逐项明细（360行）")
ws3 = wb.create_sheet("证据汇总")
sum_rows = []
for m in merchants:
    sum_rows.append([
        m["merchant_id"], m["merchant_name"], m["grade"], m["submission_path"], m["initial_valid_count"],
        m["valid_count"], m["evidence_required"] if "evidence_required" in m else EVIDENCE_REQUIRED,
        m["critical_missing"], float(m["evidence_ratio"]), m["evidence_threshold"], m["evidence_result"], m["evidence_gap"],
    ])
write_table(ws3, 1,
            ["商家ID", "商家名称", "审批等级", "提交路径", "初始有效证据数", "最终有效证据数", "应备证据数",
             "关键缺失数", "完整率", "等级门槛", "证据结论", "证据缺口"],
            sum_rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: RATIO_FMT, 10: INT_FMT},
            widths=[13, 22, 10, 12, 14, 14, 12, 12, 12, 10, 12, 58],
            title=f"{ENTITY} · 附件02 商家证据包汇总（36个商家）",
            notes=["口径：完整率=最终有效证据数/10，按6位小数记录；A重大门槛10项、B加强9项、C标准8项。"])
wb.save(os.path.join(ATT, "附件02_清退证据包组装清单.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 分级审批链与法务会签规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分级审批链规则"
chain_rule_rows = []
for grade in ["A重大", "B加强", "C标准"]:
    nodes = GRADE_CHAINS[grade]
    chain_rule_rows.append([
        grade, "风险总分≥85" if grade == "A重大" else "60≤风险总分<85" if grade == "B加强" else "风险总分<60",
        len(nodes), CHAIN_SLA[grade], " → ".join(n[0] for n in nodes),
        "法务会签为第3节点；未通过不得进入后续节点", GRADE_THRESHOLD[grade],
    ])
write_table(ws, 1,
            ["审批等级", "分级条件", "节点数", "链SLA小时", "审批链", "法务控制", "证据门槛"],
            chain_rule_rows,
            widths=[10, 22, 10, 12, 96, 48, 10],
            title=f"{ENTITY} · 附件03 强制清退分级审批链规则")
ws2 = wb.create_sheet("节点SLA与职责")
role_rows = []
for grade in ["A重大", "B加强", "C标准"]:
    for pos, (node, role, sla) in enumerate(GRADE_CHAINS[grade], 1):
        role_rows.append([grade, pos, node, role, sla, "是" if node == "法务会签" else "否",
                          "超SLA即记录超时事件；法务/合规超时或单笔超时≥12小时升L2"])
write_table(ws2, 1,
            ["审批等级", "节点序号", "节点名称", "责任角色", "SLA小时", "法务必签节点", "超时处理"],
            role_rows,
            widths=[10, 10, 24, 18, 10, 14, 68],
            title=f"{ENTITY} · 附件03 审批节点SLA与职责")
ws3 = wb.create_sheet("法务必签控制点")
legal_rows = [
    ["LG-01", "强制通道全量法务必签", "A/B/C三级链均把法务会签固定为第3节点，不允许跳过、并行后补或由业务代签"],
    ["LG-02", "法务审查范围", "证据充分性、合同条款适用、告知申辩程序、消费者赔付与数据合规风险"],
    ["LG-03", "法务驳回", "法务驳回后必须回到证据包组装，修正后按新版本重新提交；不得在原驳回单上直接放行"],
    ["LG-04", "法务超时", "法务节点超8小时SLA即触发升级；涉及法务或合规节点超时升L2委员会"],
    ["LG-05", "暂缓提交", "证据不闭合或关键法务材料缺失时不得为赶批次提交；登记预检暂缓并设24-36小时补证截止"],
]
write_table(ws3, 1, ["控制编号", "控制点", "规则口径"], legal_rows,
            widths=[10, 24, 108], title=f"{ENTITY} · 附件03 法务必签控制点")
ws4 = wb.create_sheet("分级边界判例")
boundary_rows = []
for idx in [1, 3, 5]:
    m = merchants[idx - 1]
    boundary_rows.append([
        m["merchant_id"], m["violation_label"], m["gmv_score"], m["complaint_score"], m["order_score"],
        m["repeat_score"], m["violation_base"], m["risk_score"], m["grade"],
        "边界上限：85进A重大" if idx == 1 else "边界下限：60进B加强" if idx == 3 else "边界下方：59仍属C标准",
    ])
write_table(ws4, 1,
            ["商家ID", "违规类型", "GMV分值", "投诉分值", "订单分值", "重复分值", "违规基础分", "风险总分", "审批等级", "判例说明"],
            boundary_rows,
            widths=[13, 18, 10, 10, 10, 10, 12, 10, 10, 42],
            title=f"{ENTITY} · 附件03 审批分级边界判例")
wb.save(os.path.join(ATT, "附件03_分级审批链与法务会签规则.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 审批节点流转与驳回重报记录
# ============================================================
all_events.sort(key=lambda x: (x["merchant_id"], x["started_at"] or CUTOFF, x["version"], x["node_seq"]))
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "节点流转记录"
event_rows = []
for n, e in enumerate(all_events, 1):
    event_rows.append([
        f"EVT-{n:04d}", e["merchant_id"], e["merchant_name"], e["version"], e["grade"], e["node_seq"],
        e["node_name"], e["role"], e["legal_required"], e["sla_hours"], e["started_at"], e["finished_at"],
        e["elapsed_hours"], e["status"], e["timeout_flag"], e["overdue_hours"], e["escalation_level"], e["decision_note"],
    ])
write_table(ws, 1,
            ["事件ID", "商家ID", "商家名称", "版本", "审批等级", "节点序号", "节点名称", "责任角色", "法务必签节点",
             "SLA小时", "开始时间", "完成时间", "耗时小时", "节点状态", "是否超时", "超时小时", "升级级别", "节点意见"],
            event_rows,
            fmts={10: INT_FMT, 11: DT_FMT, 12: DT_FMT, 13: INT_FMT, 16: INT_FMT},
            widths=[13, 13, 22, 8, 10, 10, 24, 16, 14, 10, 16, 16, 10, 10, 10, 10, 16, 66],
            title=f"{ENTITY} · 附件04 审批节点流转记录（{len(event_rows)}条）",
            notes=["口径：V1为被驳回版本，V2为重报版本；审批中节点完成时间为空，耗时按 cutoff 时点回算。"])
ws2 = wb.create_sheet("驳回重报台账")
rej_rows = []
for r in resubmission_rows:
    rej_rows.append([r["merchant_id"], r["merchant_name"], r["grade"], r["rejection_node"], r["rejection_reason"],
                     r["initial_valid_count"], r["final_valid_count"], r["evidence_delta"], r["correction_hours"],
                     r["v1_rejected_at"], r["v2_submitted_at"], r["result"]])
write_table(ws2, 1,
            ["商家ID", "商家名称", "审批等级", "驳回节点", "驳回原因", "初始有效证据数", "重报有效证据数",
             "补证增量", "补正耗时小时", "V1驳回时间", "V2提交时间", "重报结果"],
            rej_rows,
            fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: DT_FMT, 11: DT_FMT},
            widths=[13, 22, 10, 20, 56, 14, 14, 10, 12, 16, 16, 12],
            title=f"{ENTITY} · 附件04 驳回重报台账（12件）")
ws3 = wb.create_sheet("暂缓提交预检")
pre_rows = []
for r in precheck_rows:
    pre_rows.append([r["merchant_id"], r["merchant_name"], r["grade"], r["evidence_result"], r["valid_count"],
                     r["threshold"], r["critical_missing"], r["gap"], r["owner"], r["recheck_deadline"]])
write_table(ws3, 1,
            ["商家ID", "商家名称", "审批等级", "证据结论", "有效证据数", "等级门槛", "关键缺失数", "暂缓原因",
             "责任人", "补证复核截止"],
            pre_rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 10: DT_FMT},
            widths=[13, 22, 10, 12, 12, 10, 12, 68, 12, 16],
            title=f"{ENTITY} · 附件04 暂缓提交预检（6件）")
ws4 = wb.create_sheet("审批链实例汇总")
inst_rows = []
for m in merchants:
    if m["submission_path"] == "暂缓提交":
        continue
    inst_rows.append([m["merchant_id"], m["merchant_name"], m["grade"], m["final_version"], m["chain_nodes"],
                      m["nodes_passed"], m["current_node"], m["legal_status"], m["workflow_status"],
                      m["submitted_at"], m["finished_at"], m["processing_hours"], m["escalation_level"]])
write_table(ws4, 1,
            ["商家ID", "商家名称", "审批等级", "最终版本", "链节点数", "已通过节点数", "当前节点", "法务状态",
             "流程状态", "提交时间", "批准时间", "处理耗时小时", "升级级别"],
            inst_rows,
            fmts={5: INT_FMT, 6: INT_FMT, 10: DT_FMT, 11: DT_FMT, 12: INT_FMT},
            widths=[13, 22, 10, 10, 10, 12, 24, 12, 12, 16, 16, 14, 16],
            title=f"{ENTITY} · 附件04 审批链实例汇总（30件已提交）")
wb.save(os.path.join(ATT, "附件04_审批节点流转与驳回重报记录.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 审批时效与升级跟踪台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SLA规则"
sla_rule_rows = []
seen_roles = []
for grade in ["A重大", "B加强", "C标准"]:
    for node, role, sla in GRADE_CHAINS[grade]:
        key = (node, role, sla)
        if key in seen_roles:
            continue
        seen_roles.append(key)
        sla_rule_rows.append([node, role, sla, "L1组长升级", "法务/合规超时或单笔超时≥12小时升L2委员会"])
write_table(ws, 1, ["节点名称", "责任角色", "SLA小时", "一般升级", "重大升级"], sla_rule_rows,
            widths=[24, 18, 10, 18, 66], title=f"{ENTITY} · 附件05 审批SLA规则")
ws2 = wb.create_sheet("商家时效台账")
sla_rows = []
for m in merchants:
    sla_rows.append([
        m["merchant_id"], m["merchant_name"], m["grade"], m["submission_path"], m["workflow_status"],
        m["chain_sla"], m["submitted_at"], CUTOFF if m["submitted_at"] else None,
        m["elapsed_since_submit"], m["processing_hours"], m["timeout_events"], m["max_overdue"],
        m["escalation_level"], m["current_node"], m["timeout_note"],
    ])
write_table(ws2, 1,
            ["商家ID", "商家名称", "审批等级", "提交路径", "流程状态", "链SLA小时", "提交时间", "观测时点",
             "提交后时长小时", "处理耗时小时", "超时事件数", "最大超时小时", "升级级别", "当前节点", "超时说明"],
            sla_rows,
            fmts={6: INT_FMT, 7: DT_FMT, 8: DT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT},
            widths=[13, 22, 10, 12, 12, 12, 16, 16, 16, 14, 12, 14, 16, 24, 54],
            title=f"{ENTITY} · 附件05 商家审批时效台账（36件）",
            notes=["口径：观测时点为2026-01-22 18:00；暂缓提交商家无提交时间，elapsed与处理耗时记0。"])
ws3 = wb.create_sheet("超时事件明细")
timeout_detail_rows = []
for e in all_events:
    if e["timeout_flag"] != "是":
        continue
    timeout_detail_rows.append([e["merchant_id"], e["merchant_name"], e["version"], e["grade"], e["node_name"],
                                e["role"], e["sla_hours"], e["elapsed_hours"], e["overdue_hours"],
                                e["escalation_level"], e["started_at"], e["finished_at"], e["decision_note"]])
write_table(ws3, 1,
            ["商家ID", "商家名称", "版本", "审批等级", "超时节点", "责任角色", "SLA小时", "实际耗时小时",
             "超时小时", "升级级别", "开始时间", "完成时间", "处理说明"],
            timeout_detail_rows,
            fmts={7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 11: DT_FMT, 12: DT_FMT},
            widths=[13, 22, 8, 10, 24, 16, 10, 14, 10, 16, 16, 16, 66],
            title=f"{ENTITY} · 附件05 超时事件明细（{len(timeout_detail_rows)}件）")
assert len(timeout_detail_rows) == timeout_event_count
ws4 = wb.create_sheet("升级规则与联系人")
esc_rows = [
    ["无升级", "无超时事件", "节点责任人继续处理", "清退专员", "无"],
    ["L1组长升级", "任一节点超SLA，且不涉及法务/合规，单笔超时<12小时", "组长介入催办并记录原因", "平台治理组长", "4小时内给处置计划"],
    ["L2委员会升级", "法务/合规节点超时，或任一单笔超时≥12小时", "平台治理委员会接管排期，法务负责人逐项说明", "平台治理委员会", "2小时内给恢复时间"],
]
write_table(ws4, 1, ["升级级别", "触发条件", "处置动作", "责任方", "响应要求"], esc_rows,
            widths=[16, 72, 54, 20, 28], title=f"{ENTITY} · 附件05 审批超时升级规则")
wb.save(os.path.join(ATT, "附件05_审批时效与升级跟踪台账.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：强制清退审批批量提交报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "提交结论总览"
ws_ev = wb.create_sheet("证据包完整性明细")
ws_grade = wb.create_sheet("分级审批链编排")
ws_legal = wb.create_sheet("法务必签与节点状态")
ws_time = wb.create_sheet("驳回重报与超时升级")
ws_report = wb.create_sheet("批量提交报告与后续动作")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + TOTAL_MERCHANTS - 1  # 39

# ---- Sheet2 证据包完整性明细 ----
ev_headers = (["商家ID", "商家名称", "审批等级", "违规类型"] +
              [f"{code}{name}" for code, name, _, _ in EVIDENCE_ITEMS] +
              ["有效证据数", "关键缺失数", "完整率", "等级门槛", "证据结论", "提交资格", "证据缺口说明"])
for c, h in enumerate(ev_headers, 1):
    put(ws_ev, 3, c, h, bold=True, fill=HDR_FILL)
ws_ev.cell(row=1, column=1, value=f"{ENTITY} · {BATCH}强制清退证据包完整性明细").font = TITLE_FONT
ws_ev.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ev_headers))
for i, m in enumerate(merchants, DATA_FIRST):
    vals = [m["merchant_id"], m["merchant_name"], m["grade"], m["violation_label"]]
    vals += [m["evidence_statuses"][code] for code, _, _, _ in EVIDENCE_ITEMS]
    vals += [
        (f"=COUNTIF(E{i}:N{i},\"有效\")", m["valid_count"]),
        (f"=IF(E{i}<>\"有效\",1,0)+IF(G{i}<>\"有效\",1,0)+IF(L{i}<>\"有效\",1,0)+IF(M{i}<>\"有效\",1,0)+IF(N{i}<>\"有效\",1,0)", m["critical_missing"]),
        (f"=ROUND(O{i}/10,6)", float(m["evidence_ratio"])),
        (f"=IF(C{i}=\"A重大\",10,IF(C{i}=\"B加强\",9,8))", m["evidence_threshold"]),
        (f"=IF(P{i}>0,\"不闭合\",IF(O{i}=10,\"完整\",IF(O{i}>=R{i},\"条件完整\",\"不闭合\")))", m["evidence_result"]),
        (f"=IF(S{i}=\"不闭合\",\"暂缓提交\",\"可提交\")", "暂缓提交" if m["evidence_result"] == "不闭合" else "可提交"),
        m["evidence_gap"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {15, 16, 18} else RATIO_FMT if col == 17 else None
        put(ws_ev, i, col, val, fmt=fmt)
autowidth(ws_ev, [13, 22, 10, 18] + [18] * 10 + [11, 11, 12, 10, 12, 12, 64])
wrap_all(ws_ev)

# ---- Sheet3 分级审批链编排 ----
grade_headers = ["商家ID", "商家名称", "违规类型", "违规基础分", "90天GMV", "GMV分值", "投诉量", "投诉分值",
                 "未结订单", "订单分值", "重复违规分值", "风险总分", "复核等级", "规则等级", "等级一致性",
                 "审批链节点数", "审批链SLA小时", "法务节点序号", "待退金额CNY", "保证金余额CNY", "未结订单风险", "审批链"]
for c, h in enumerate(grade_headers, 1):
    put(ws_grade, 3, c, h, bold=True, fill=HDR_FILL)
ws_grade.cell(row=1, column=1, value=f"{ENTITY} · {BATCH}强制清退分级审批链编排").font = TITLE_FONT
ws_grade.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(grade_headers))
for i, m in enumerate(merchants, DATA_FIRST):
    chain_text = " → ".join(n[0] for n in GRADE_CHAINS[m["grade"]])
    open_order_risk = "高" if m["open_orders"] >= 300 else "中" if m["open_orders"] >= 100 else "低"
    vals = [
        m["merchant_id"], m["merchant_name"], m["violation_label"], m["violation_base"], m["gmv90"], m["gmv_score"],
        m["complaints"], m["complaint_score"], m["open_orders"], m["order_score"], m["repeat_score"],
        (f"=SUM(D{i},F{i},H{i},J{i},K{i})", m["risk_score"]),
        (f"=IF(L{i}>=85,\"A重大\",IF(L{i}>=60,\"B加强\",\"C标准\"))", m["grade"]),
        m["grade"],
        (f"=IF(M{i}=N{i},\"一致\",\"不一致\")", "一致"),
        (f"=IF(M{i}=\"A重大\",6,IF(M{i}=\"B加强\",5,4))", m["chain_nodes"]),
        (f"=IF(M{i}=\"A重大\",46,IF(M{i}=\"B加强\",38,30))", m["chain_sla"]),
        (f"=IF(P{i}>=3,3,0)", 3),
        m["pending_refund"], m["deposit"],
        (f"=IF(I{i}>=300,\"高\",IF(I{i}>=100,\"中\",\"低\"))", open_order_risk),
        chain_text,
    ]
    for col, val in enumerate(vals, 1):
        fmt = NUM2_FMT if col in {5, 19, 20} else INT_FMT if col in set(range(4, 19)) - {5} else None
        put(ws_grade, i, col, val, fmt=fmt)
autowidth(ws_grade, [13, 22, 18, 11, 14, 10, 10, 10, 10, 10, 12, 10, 10, 10, 10, 12, 13, 12, 14, 16, 12, 88])
wrap_all(ws_grade)

# ---- Sheet4 法务必签与节点状态 ----
legal_headers = ["商家ID", "商家名称", "审批等级", "提交路径", "节点1证据初审", "节点2治理复核", "节点3法务会签",
                 "节点4", "节点5", "节点6", "链节点数", "已通过节点数", "法务状态", "审批进度", "流程状态",
                 "法务会签完成标记", "最终版本", "当前节点"]
for c, h in enumerate(legal_headers, 1):
    put(ws_legal, 3, c, h, bold=True, fill=HDR_FILL)
ws_legal.cell(row=1, column=1, value=f"{ENTITY} · {BATCH}法务必签与审批节点状态").font = TITLE_FONT
ws_legal.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(legal_headers))
for i, m in enumerate(merchants, DATA_FIRST):
    ns = m["node_statuses"]
    progress = float(q6(Decimal(m["nodes_passed"]) / Decimal(m["chain_nodes"]))) if m["submission_path"] != "暂缓提交" else 0.0
    vals = [
        m["merchant_id"], m["merchant_name"], m["grade"], m["submission_path"], ns[0], ns[1], ns[2], ns[3], ns[4], ns[5],
        (f"=IF(C{i}=\"A重大\",6,IF(C{i}=\"B加强\",5,4))", m["chain_nodes"]),
        (f"=COUNTIF(E{i}:J{i},\"通过\")", m["nodes_passed"]),
        (f"=IF(D{i}=\"暂缓提交\",\"未提交\",IF(G{i}=\"通过\",\"已会签\",IF(G{i}=\"审批中\",\"待会签\",\"未进入\")))", m["legal_status"]),
        (f"=IF(K{i}=0,0,ROUND(L{i}/K{i},6))", progress),
        (f"=IF(D{i}=\"暂缓提交\",\"暂缓未提交\",IF(L{i}=K{i},\"已批准\",\"审批中\"))", m["workflow_status"]),
        (f"=IF(M{i}=\"已会签\",1,0)", 1 if m["legal_status"] == "已会签" else 0),
        m["final_version"], m["current_node"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {11, 12, 16} else RATIO_FMT if col == 14 else None
        put(ws_legal, i, col, val, fmt=fmt)
autowidth(ws_legal, [13, 22, 10, 12, 16, 16, 16, 14, 14, 14, 10, 13, 12, 12, 12, 16, 10, 24])
wrap_all(ws_legal)

# ---- Sheet5 驳回重报与超时升级 ----
time_headers = ["商家ID", "商家名称", "提交路径", "初始有效证据数", "最终有效证据数", "补证增量", "驳回次数",
                "重报次数", "补正耗时小时", "初审超时", "治理超时", "法务超时", "合规超时", "风控超时", "总经理超时",
                "超时事件数", "最大超时小时", "法务合规超时数", "是否超时", "升级级别", "升级标记", "超时说明"]
for c, h in enumerate(time_headers, 1):
    put(ws_time, 3, c, h, bold=True, fill=HDR_FILL)
ws_time.cell(row=1, column=1, value=f"{ENTITY} · {BATCH}驳回重报与超时升级明细").font = TITLE_FONT
ws_time.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(time_headers))
for i, m in enumerate(merchants, DATA_FIRST):
    tc = m["timeout_counts"]
    legal_comp_timeout = tc["legal"] + tc["compliance"]
    vals = [
        m["merchant_id"], m["merchant_name"], m["submission_path"], m["initial_valid_count"], m["valid_count"],
        (f"=E{i}-D{i}", m["evidence_delta"]), m["rejection_count"], m["resubmission_count"], m["correction_hours"],
        tc["initial"], tc["manager"], tc["legal"], tc["compliance"], tc["risk"], tc["gm"],
        (f"=SUM(J{i}:O{i})", m["timeout_events"]),
        m["max_overdue"],
        (f"=L{i}+M{i}", legal_comp_timeout),
        (f"=IF(P{i}>0,\"超时\",\"未超时\")", "超时" if m["timeout_events"] else "未超时"),
        (f"=IF(P{i}=0,\"无升级\",IF(OR(R{i}>0,Q{i}>=12),\"L2委员会升级\",\"L1组长升级\"))", m["escalation_level"]),
        (f"=IF(T{i}=\"无升级\",0,1)", 0 if m["escalation_level"] == "无升级" else 1),
        m["timeout_note"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in set(range(4, 22)) else None
        put(ws_time, i, col, val, fmt=fmt)
autowidth(ws_time, [13, 22, 12, 14, 14, 10, 10, 10, 12, 10, 10, 10, 10, 10, 12, 11, 13, 15, 10, 16, 10, 58])
wrap_all(ws_time)

# ---- Sheet1 提交结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH}强制清退审批批量提交结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
summary_rows = [
    ("商家总数", (f"=COUNTA('证据包完整性明细'!$A$4:$A${DATA_LAST})", TOTAL_MERCHANTS), "个", "强制清退审批批次候选商家总数", INT_FMT),
    ("A重大", (f"=COUNTIF('证据包完整性明细'!$C$4:$C${DATA_LAST},\"A重大\")", grade_counts["A重大"]), "个", "风险总分≥85，6节点审批链", INT_FMT),
    ("B加强", (f"=COUNTIF('证据包完整性明细'!$C$4:$C${DATA_LAST},\"B加强\")", grade_counts["B加强"]), "个", "60-84分，5节点审批链", INT_FMT),
    ("C标准", (f"=COUNTIF('证据包完整性明细'!$C$4:$C${DATA_LAST},\"C标准\")", grade_counts["C标准"]), "个", "低于60分，4节点审批链", INT_FMT),
    ("等级计数闭合", (f"=IF(COUNTA('证据包完整性明细'!$A$4:$A${DATA_LAST})=COUNTIF('证据包完整性明细'!$C$4:$C${DATA_LAST},\"A重大\")+COUNTIF('证据包完整性明细'!$C$4:$C${DATA_LAST},\"B加强\")+COUNTIF('证据包完整性明细'!$C$4:$C${DATA_LAST},\"C标准\"),\"闭合\",\"不闭合\")", "闭合"), "校验", "A+B+C=商家总数", None),
    ("证据完整", (f"=COUNTIF('证据包完整性明细'!$S$4:$S${DATA_LAST},\"完整\")", evidence_counts["完整"]), "个", "10项证据全部有效", INT_FMT),
    ("证据条件完整", (f"=COUNTIF('证据包完整性明细'!$S$4:$S${DATA_LAST},\"条件完整\")", evidence_counts["条件完整"]), "个", "非关键缺口但达到等级门槛", INT_FMT),
    ("证据不闭合", (f"=COUNTIF('证据包完整性明细'!$S$4:$S${DATA_LAST},\"不闭合\")", evidence_counts["不闭合"]), "个", "关键缺失或低于等级门槛", INT_FMT),
    ("证据计数闭合", (f"=IF(COUNTA('证据包完整性明细'!$A$4:$A${DATA_LAST})=COUNTIF('证据包完整性明细'!$S$4:$S${DATA_LAST},\"完整\")+COUNTIF('证据包完整性明细'!$S$4:$S${DATA_LAST},\"条件完整\")+COUNTIF('证据包完整性明细'!$S$4:$S${DATA_LAST},\"不闭合\"),\"闭合\",\"不闭合\")", "闭合"), "校验", "完整+条件完整+不闭合=商家总数", None),
    ("首次提交受理", (f"=COUNTIF('法务必签与节点状态'!$D$4:$D${DATA_LAST},\"首次提交\")", submission_counts["首次提交"]), "件", "V1直接进入审批链", INT_FMT),
    ("驳回重报受理", (f"=COUNTIF('法务必签与节点状态'!$D$4:$D${DATA_LAST},\"驳回重报\")", submission_counts["驳回重报"]), "件", "V1驳回后补证，V2进入审批链", INT_FMT),
    ("暂缓提交", (f"=COUNTIF('法务必签与节点状态'!$D$4:$D${DATA_LAST},\"暂缓提交\")", submission_counts["暂缓提交"]), "件", "证据不闭合，不进入审批链", INT_FMT),
    ("提交路径闭合", (f"=IF(COUNTA('法务必签与节点状态'!$A$4:$A${DATA_LAST})=COUNTIF('法务必签与节点状态'!$D$4:$D${DATA_LAST},\"首次提交\")+COUNTIF('法务必签与节点状态'!$D$4:$D${DATA_LAST},\"驳回重报\")+COUNTIF('法务必签与节点状态'!$D$4:$D${DATA_LAST},\"暂缓提交\"),\"闭合\",\"不闭合\")", "闭合"), "校验", "首次+重报+暂缓=商家总数", None),
    ("已批准", (f"=COUNTIF('法务必签与节点状态'!$O$4:$O${DATA_LAST},\"已批准\")", workflow_counts["已批准"]), "件", "全部节点通过", INT_FMT),
    ("审批中", (f"=COUNTIF('法务必签与节点状态'!$O$4:$O${DATA_LAST},\"审批中\")", workflow_counts["审批中"]), "件", "已进入链但尚未走完", INT_FMT),
    ("暂缓未提交", (f"=COUNTIF('法务必签与节点状态'!$O$4:$O${DATA_LAST},\"暂缓未提交\")", workflow_counts["暂缓未提交"]), "件", "预检暂缓", INT_FMT),
    ("流程状态闭合", (f"=IF(COUNTA('法务必签与节点状态'!$A$4:$A${DATA_LAST})=COUNTIF('法务必签与节点状态'!$O$4:$O${DATA_LAST},\"已批准\")+COUNTIF('法务必签与节点状态'!$O$4:$O${DATA_LAST},\"审批中\")+COUNTIF('法务必签与节点状态'!$O$4:$O${DATA_LAST},\"暂缓未提交\"),\"闭合\",\"不闭合\")", "闭合"), "校验", "批准+审批中+暂缓=商家总数", None),
    ("法务已会签", (f"=COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"已会签\")", legal_counts["已会签"]), "件", "法务第3节点已通过", INT_FMT),
    ("法务待会签", (f"=COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"待会签\")", legal_counts["待会签"]), "件", "法务节点审批中", INT_FMT),
    ("法务未进入", (f"=COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"未进入\")", legal_counts["未进入"]), "件", "前两节点未完成，法务尚未启动", INT_FMT),
    ("未提交", (f"=COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"未提交\")", legal_counts["未提交"]), "件", "暂缓提交商家", INT_FMT),
    ("法务状态闭合", (f"=IF(COUNTA('法务必签与节点状态'!$A$4:$A${DATA_LAST})=COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"已会签\")+COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"待会签\")+COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"未进入\")+COUNTIF('法务必签与节点状态'!$M$4:$M${DATA_LAST},\"未提交\"),\"闭合\",\"不闭合\")", "闭合"), "校验", "法务四种状态合计=商家总数", None),
    ("超时商家", (f"=COUNTIF('驳回重报与超时升级'!$S$4:$S${DATA_LAST},\"超时\")", timeout_case_count), "个", "任一节点超SLA", INT_FMT),
    ("超时事件", (f"=SUM('驳回重报与超时升级'!$P$4:$P${DATA_LAST})", timeout_event_count), "件", "同一商家可有多个超时节点", INT_FMT),
    ("L1组长升级", (f"=COUNTIF('驳回重报与超时升级'!$T$4:$T${DATA_LAST},\"L1组长升级\")", escalation_counts["L1组长升级"]), "件", "一般节点超时", INT_FMT),
    ("L2委员会升级", (f"=COUNTIF('驳回重报与超时升级'!$T$4:$T${DATA_LAST},\"L2委员会升级\")", escalation_counts["L2委员会升级"]), "件", "法务/合规超时或单笔超时≥12小时", INT_FMT),
    ("无升级", (f"=COUNTIF('驳回重报与超时升级'!$T$4:$T${DATA_LAST},\"无升级\")", escalation_counts["无升级"]), "件", "未发生超时", INT_FMT),
    ("升级计数闭合", (f"=IF(COUNTA('驳回重报与超时升级'!$A$4:$A${DATA_LAST})=COUNTIF('驳回重报与超时升级'!$T$4:$T${DATA_LAST},\"L1组长升级\")+COUNTIF('驳回重报与超时升级'!$T$4:$T${DATA_LAST},\"L2委员会升级\")+COUNTIF('驳回重报与超时升级'!$T$4:$T${DATA_LAST},\"无升级\"),\"闭合\",\"不闭合\")", "闭合"), "校验", "L1+L2+无升级=商家总数", None),
    ("重报补证增量", (f"=SUM('驳回重报与超时升级'!$F$4:$F${DATA_LAST})", resub_evidence_delta_total), "项", "12件重报相对V1补齐的有效证据总数", INT_FMT),
    ("完整且首次提交", (f"=COUNTIFS('证据包完整性明细'!$S$4:$S${DATA_LAST},\"完整\",'法务必签与节点状态'!$D$4:$D${DATA_LAST},\"首次提交\")", complete_first_count), "件", "COUNTIFS交叉复核：证据完整且首次提交", INT_FMT),
    ("超时且审批中", (f"=COUNTIFS('驳回重报与超时升级'!$S$4:$S${DATA_LAST},\"超时\",'法务必签与节点状态'!$O$4:$O${DATA_LAST},\"审批中\")", timeout_inreview_count), "件", "COUNTIFS交叉复核：超时仍未办结", INT_FMT),
    ("平均证据完整率", (f"=ROUND(AVERAGE('证据包完整性明细'!$Q$4:$Q${DATA_LAST}),6)", float(avg_evidence_ratio)), "比例", "全部商家有效证据数/10的平均值，6位小数", PCT_FMT),
    ("未结订单合计", (f"=SUM('分级审批链编排'!$I$4:$I${DATA_LAST})", total_open_orders), "单", "清退执行前需冻结或履约处置的订单", INT_FMT),
    ("待退金额合计", (f"=SUM('分级审批链编排'!$S$4:$S${DATA_LAST})", float(total_pending_refund)), "CNY", "消费者退款与售后风险敞口", NUM2_FMT),
    ("保证金余额合计", (f"=SUM('分级审批链编排'!$T$4:$T${DATA_LAST})", float(total_deposit)), "CNY", "可用于赔付预留与结算抵扣的保证金", NUM2_FMT),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    metric, val, unit, note, fmt = row
    put(ws, ri, 1, metric)
    put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
autowidth(ws, [28, 18, 12, 88])
wrap_all(ws)

# ---- Sheet6 批量提交报告与后续动作 ----
report_rows = [
    ["批次结论", f"本批次{TOTAL_MERCHANTS}个强制清退候选商家：A重大{grade_counts['A重大']}个、B加强{grade_counts['B加强']}个、C标准{grade_counts['C标准']}个；首次提交{submission_counts['首次提交']}件、驳回重报{submission_counts['驳回重报']}件、暂缓提交{submission_counts['暂缓提交']}件，提交路径闭合。", "提交结论总览"],
    ["证据包组装", f"10项证据包中，完整{evidence_counts['完整']}个、条件完整{evidence_counts['条件完整']}个、不闭合{evidence_counts['不闭合']}个；平均证据完整率{pct(avg_evidence_ratio)}。A重大门槛10项、B加强9项、C标准8项，关键证据缺失一律不闭合。", "证据包完整性明细"],
    ["分级审批链", f"风险总分≥85进入A重大6节点链，60-84进入B加强5节点链，低于60进入C标准4节点链；边界判例为85/60/59分。链SLA分别为46/38/30小时。", "分级审批链编排"],
    ["法务必签", f"法务会签固定为第3节点。观测时点法务已会签{legal_counts['已会签']}件、待会签{legal_counts['待会签']}件、未进入{legal_counts['未进入']}件、未提交{legal_counts['未提交']}件；任何后续节点不得在法务未通过时放行。", "法务必签与节点状态"],
    ["驳回重报", f"共{submission_counts['驳回重报']}件发生V1驳回并重报受理，重报补证增量合计{resub_evidence_delta_total}项；驳回原因覆盖关键取证缺失、告知申辩记录、法务意见书、时间戳和合同条款说明。", "驳回重报与超时升级"],
    ["时效与升级", f"截至{CUTOFF.strftime('%Y-%m-%d %H:%M')}，{timeout_case_count}个商家发生{timeout_event_count}件节点超时；L1组长升级{escalation_counts['L1组长升级']}件、L2委员会升级{escalation_counts['L2委员会升级']}件、无升级{escalation_counts['无升级']}件。", "驳回重报与超时升级"],
    ["执行影响", f"36个商家涉及未结订单{total_open_orders}单、待退金额{money(total_pending_refund)}元、保证金余额{money(total_deposit)}元；批准清退前须同步冻结结算、保障消费者退款和保留赔付预留。", "分级审批链编排"],
    ["暂缓控制", f"{submission_counts['暂缓提交']}件暂缓商家不得为赶批次提交。须按预检台账在24-36小时内补齐关键证据或达到门槛，复核后按新版本重新进入审批链。", "暂缓提交预检"],
    ["后续动作", "把法务第3节点、证据门槛、SLA超时和L2升级条件固化为工作流硬门禁；每周复扫临界59/60/84/85分商家，防止人工调级。", "批量提交报告与后续动作"],
]
write_table(ws_report, 1, ["审核主题", "结论与动作", "依据位置"], report_rows,
            widths=[20, 118, 34],
            title=f"{ENTITY} · {BATCH}强制清退审批批量提交报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY} 平台治理与商家清退专项组；观测时点{CUTOFF.strftime('%Y-%m-%d %H:%M')}。"])

deliverable_path = os.path.join(DEL, DEL_NAME)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:5]
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")

# ============================================================
# 十二、附件意外公式扫描、stats.json、spec.json、TASK与docs
# ============================================================
all_xlsx = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")) + [deliverable_path]
for p in all_xlsx[:-1]:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    wb_check.close()
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

assert len(all_xlsx) - 1 == 5
assert len(timeout_detail_rows) == timeout_event_count
assert sum(m["evidence_delta"] for m in merchants) == resub_evidence_delta_total

stats = dict(
    tid=TID,
    s2="商家清退工作流",
    s3="提交商家清退审批",
    industry="零售电商",
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    batch_code=BATCH_CODE,
    cutoff=iso_dt(CUTOFF),
    scenario="强制清退审批批量提交：证据包组装、分级审批链、法务必签、驳回重报、时效跟踪与超时升级",
    rules=dict(
        evidence_required=EVIDENCE_REQUIRED,
        critical_evidence=[EVIDENCE_ITEMS[i][0] for i in sorted(CRITICAL_INDEXES)],
        evidence_threshold=dict(GRADE_THRESHOLD),
        grade_score_rule="风险总分=违规基础分+GMV分值+投诉分值+未结订单分值+重复违规分值；>=85为A重大，60-84为B加强，<60为C标准",
        chain_sla=dict(CHAIN_SLA),
        legal_signoff="强制通道A/B/C全部法务必签，法务会签固定为第3节点",
        escalation="任一节点超SLA升级；法务/合规超时或单笔超时>=12小时升L2委员会",
    ),
    batch_scope=dict(
        total_merchants=TOTAL_MERCHANTS,
        grade_counts=dict(grade_counts),
        violation_counts=dict(violation_counts),
        chain_node_counts={str(k): v for k, v in chain_node_counts.items()},
        evidence_detail_rows=len(evidence_detail_rows),
        approval_event_rows=len(all_events),
    ),
    grading=dict(
        boundary_cases=[
            dict(merchant_id="FTM26-001", score=merchants[0]["risk_score"], grade=merchants[0]["grade"], meaning="85分进入A重大"),
            dict(merchant_id="FTM26-003", score=merchants[2]["risk_score"], grade=merchants[2]["grade"], meaning="60分进入B加强"),
            dict(merchant_id="FTM26-005", score=merchants[4]["risk_score"], grade=merchants[4]["grade"], meaning="59分仍属C标准"),
        ],
        chain_lengths={g: len(GRADE_CHAINS[g]) for g in GRADE_CHAINS},
    ),
    evidence=dict(
        counts=dict(evidence_counts),
        closure=sum(evidence_counts.values()) == TOTAL_MERCHANTS,
        average_ratio=float(avg_evidence_ratio),
        valid_items_total=sum(m["valid_count"] for m in merchants),
        critical_missing_cases=sum(1 for m in merchants if m["critical_missing"] > 0),
        resubmission_evidence_delta_total=resub_evidence_delta_total,
    ),
    submission=dict(
        counts=dict(submission_counts),
        closure=sum(submission_counts.values()) == TOTAL_MERCHANTS,
        submitted_total=submission_counts["首次提交"] + submission_counts["驳回重报"],
        resubmitted=submission_counts["驳回重报"],
        held=submission_counts["暂缓提交"],
    ),
    workflow=dict(
        counts=dict(workflow_counts),
        closure=sum(workflow_counts.values()) == TOTAL_MERCHANTS,
        legal_counts=dict(legal_counts),
        legal_closure=sum(legal_counts.values()) == TOTAL_MERCHANTS,
    ),
    timeout=dict(
        case_count=timeout_case_count,
        event_count=timeout_event_count,
        escalation_counts=dict(escalation_counts),
        escalation_closure=sum(escalation_counts.values()) == TOTAL_MERCHANTS,
        event_type_counts=timeout_event_type_counts,
        event_type_closure=sum(timeout_event_type_counts.values()) == timeout_event_count,
        timeout_inreview_count=timeout_inreview_count,
    ),
    impact=dict(
        open_orders=total_open_orders,
        pending_refund_cny=float(total_pending_refund),
        deposit_cny=float(total_deposit),
    ),
    cross_checks=dict(
        complete_and_first_submit=complete_first_count,
        timeout_and_inreview=timeout_inreview_count,
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cache_errors=len(formula_errors),
        zero_error=len(formula_errors) == 0,
    ),
    files=dict(
        attachments=sorted(os.path.basename(p) for p in all_xlsx[:-1]),
        deliverable=DEL_NAME,
        attachment_count=5,
        deliverable_count=1,
    ),
    merchants=[dict(
        merchant_id=m["merchant_id"], grade=m["grade"], violation=m["violation_label"],
        risk_score=m["risk_score"], valid_count=m["valid_count"], critical_missing=m["critical_missing"],
        evidence_result=m["evidence_result"], submission_path=m["submission_path"],
        workflow_status=m["workflow_status"], legal_status=m["legal_status"],
        timeout_events=m["timeout_events"], escalation=m["escalation_level"],
    ) for m in merchants],
    assertions=dict(
        total_is_36=len(merchants) == TOTAL_MERCHANTS,
        grade_closure=sum(grade_counts.values()) == TOTAL_MERCHANTS,
        violation_closure=sum(violation_counts.values()) == TOTAL_MERCHANTS,
        evidence_closure=sum(evidence_counts.values()) == TOTAL_MERCHANTS,
        submission_closure=sum(submission_counts.values()) == TOTAL_MERCHANTS,
        workflow_closure=sum(workflow_counts.values()) == TOTAL_MERCHANTS,
        legal_closure=sum(legal_counts.values()) == TOTAL_MERCHANTS,
        escalation_closure=sum(escalation_counts.values()) == TOTAL_MERCHANTS,
        timeout_event_type_closure=sum(timeout_event_type_counts.values()) == timeout_event_count,
        evidence_detail_rows_360=len(evidence_detail_rows) == 360,
        rejection_resubmission_cases=len(resubmission_rows) == 12,
        held_cases=len(precheck_rows) == 6,
        timeout_cases_present=timeout_case_count == 9 and timeout_event_count == 13,
        boundary_scores_correct=(merchants[0]["risk_score"], merchants[2]["risk_score"], merchants[4]["risk_score"]) == (85, 60, 59),
        legal_node_is_third=all(len(GRADE_CHAINS[g]) >= 3 and GRADE_CHAINS[g][2][0] == "法务会签" for g in GRADE_CHAINS),
        no_future_timeout=all(all((node in [n[0] for n in GRADE_CHAINS[m["grade"]]]) for node, _ in TIMEOUT_PROFILE.get(m["idx"], [])) for m in merchants),
        attachment_count_is_5=len(all_xlsx) - 1 == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
    ),
)
assert all(stats["assertions"].values())

prompt = f"""你是{ENTITY}平台治理团队的资深商家清退审批专家。平台需要完成{BATCH}强制清退审批批量提交。批次共{TOTAL_MERCHANTS}个商家，全部为强制清退通道；审批分级按风险总分执行：总分≥85为A重大6节点链，60-84为B加强5节点链，低于60为C标准4节点链。批次含85/60/59分边界判例。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立{TOTAL_MERCHANTS}个商家的审批索引，核对违规类型、90天GMV、投诉量、未结订单、重复违规、风险总分、审批等级、待退金额与保证金余额。
2. 按10项证据要求逐项组装证据包，区分完整、条件完整、不闭合；A重大门槛10项、B加强9项、C标准8项，E01/E03/E08/L01/L02任一关键证据非有效即不闭合。
3. 按审批等级编排分级审批链。法务会签固定为第3节点且强制通道全量必签；法务未通过不得进入后续节点。
4. 识别首次提交、驳回重报、暂缓提交三类路径；重报必须保留V1驳回节点、驳回原因、补证增量、补正耗时和V2提交时间。
5. 按节点SLA跟踪时效，识别超时商家、超时事件、L1组长升级与L2委员会升级；法务/合规超时或单笔超时≥12小时必须升L2。
6. 输出Excel报告，至少包含提交结论总览、证据包完整性明细、分级审批链编排、法务必签与节点状态、驳回重报与超时升级、批量提交报告与后续动作。

硬性要求：所有总数、分项数、比例、金额、补证增量和超时事件必须可由附件复算；商家总数=等级分项合计=证据结论合计=提交路径合计=流程状态合计=法务状态合计=升级状态合计；交付物中关键汇总、逐商家证据结论、分级链、法务状态、流程状态、补证增量和升级判断使用真实Excel公式，并保留可回读的OOXML缓存结果。"""

steps = [
    f"读取附件01批次总账，建立{TOTAL_MERCHANTS}个强制清退商家索引，复算风险总分并按85/60分阈值分为A重大、B加强、C标准。",
    "读取附件02逐项核对10项证据，计算有效证据数、关键缺失数、完整率和等级门槛，输出完整、条件完整、不闭合。",
    "读取附件03确认三级审批链、节点角色、链SLA和法务必签控制点，核对法务会签固定为第3节点。",
    "读取附件04还原V1驳回、补证、V2重报和正式审批节点流转，区分首次提交、驳回重报、暂缓提交。",
    "读取附件05按观测时点计算节点耗时、超时事件、最大超时小时和L1/L2升级级别。",
    "交叉核对等级、证据结论、提交路径、流程状态、法务状态和升级状态六组计数闭合，并复算未结订单、待退金额、保证金余额。",
    "生成Excel报告：逐商家写入证据矩阵、风险评分、节点状态和时效明细，用真实公式计算关键判断并注入OOXML缓存值。",
    "在报告末尾给出暂缓提交补证、法务卡点清理、超时升级处置与下批强制清退门禁固化建议。",
]

golden = f"""已完成{ENTITY} {BATCH}强制清退审批批量提交报告，并生成《{DEL_NAME}》。

一、批次与分级结论
本批次共{TOTAL_MERCHANTS}个强制清退候选商家。风险分级为A重大{grade_counts['A重大']}个、B加强{grade_counts['B加强']}个、C标准{grade_counts['C标准']}个，合计{TOTAL_MERCHANTS}个，等级计数闭合。A重大为6节点链、SLA46小时；B加强为5节点链、SLA38小时；C标准为4节点链、SLA30小时。边界判例完整：FTM26-001为85分进A重大，FTM26-003为60分进B加强，FTM26-005为59分仍属C标准。

二、证据包组装
10项证据包逐项核验后，完整{evidence_counts['完整']}个、条件完整{evidence_counts['条件完整']}个、不闭合{evidence_counts['不闭合']}个，计数闭合；平均证据完整率{pct(avg_evidence_ratio)}。A重大门槛10项、B加强9项、C标准8项。E01违规事实认定单、E03鉴定检测或风控取证、E08告知与申辩记录、L01合同条款适用说明、L02法务意见书为关键证据，任一非有效即不闭合。{submission_counts['暂缓提交']}件证据不闭合商家已暂缓提交，不得为赶批次进入审批链。

三、提交路径与驳回重报
首次提交受理{submission_counts['首次提交']}件、驳回重报受理{submission_counts['驳回重报']}件、暂缓提交{submission_counts['暂缓提交']}件，合计{TOTAL_MERCHANTS}件，提交路径闭合。{submission_counts['驳回重报']}件重报均保留V1驳回节点、驳回原因、初始有效证据数、重报有效证据数、补正耗时和V2提交时间；重报补证增量合计{resub_evidence_delta_total}项。驳回原因覆盖关键取证缺失、告知申辩记录未完成、法务意见书未签字、证据链时间戳不一致和合同条款适用说明缺失。

四、法务必签与节点状态
强制通道A/B/C三级链均把法务会签固定为第3节点，不允许跳过、并行后补或业务代签。观测时点法务已会签{legal_counts['已会签']}件、待会签{legal_counts['待会签']}件、未进入{legal_counts['未进入']}件、未提交{legal_counts['未提交']}件，法务状态闭合。流程状态为已批准{workflow_counts['已批准']}件、审批中{workflow_counts['审批中']}件、暂缓未提交{workflow_counts['暂缓未提交']}件，计数闭合。所有已批准案件均已完成法务会签；审批中案件不得越过法务节点放行。

五、时效跟踪与超时升级
以{CUTOFF.strftime('%Y-%m-%d %H:%M')}为观测时点，{timeout_case_count}个商家发生{timeout_event_count}件节点超时。超时类型闭合：证据初审{timeout_event_type_counts['initial']}件、治理复核{timeout_event_type_counts['manager']}件、法务会签{timeout_event_type_counts['legal']}件、合规复审{timeout_event_type_counts['compliance']}件、风控审批{timeout_event_type_counts['risk']}件、总经理终审{timeout_event_type_counts['gm']}件。升级为L1组长升级{escalation_counts['L1组长升级']}件、L2委员会升级{escalation_counts['L2委员会升级']}件、无升级{escalation_counts['无升级']}件；法务/合规超时或单笔超时≥12小时均升L2。

六、执行影响
36个商家涉及未结订单{total_open_orders}单、待退金额{money(total_pending_refund)}元、保证金余额{money(total_deposit)}元。批准清退前必须同步冻结结算、保障消费者退款、保留赔付预留，并把未结订单处置回写到清退执行清单。

七、交付物说明
交付物包含6个工作表：提交结论总览、证据包完整性明细、分级审批链编排、法务必签与节点状态、驳回重报与超时升级、批量提交报告与后续动作。关键汇总、证据结论、风险分级、链节点数、法务状态、流程状态、补证增量和升级级别均使用真实Excel公式；共{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。"""

rubrics = [
    ["批次范围与商家索引完整性",
     f"正确识别强制清退批次共{TOTAL_MERCHANTS}个商家，逐商家保留商家ID、主体、违规类型、90天GMV、投诉量、未结订单、重复违规、风险总分、审批等级、待退金额和保证金余额；无遗漏、无重复、无串项。",
     "强制清退审批的第一控制点是批次边界和对象一致性；商家池错误会使证据包、审批链、时效和执行影响全部失真。",
     "附件01「批次总账」；交付物「分级审批链编排」A-V列。",
     f"商家总数{TOTAL_MERCHANTS}；索引误差为0；待退金额{money(total_pending_refund)}元、保证金{money(total_deposit)}元。",
     "店铺类型、区域和入驻年限可辅助呈现，但不得替代风险评分所需字段。",
     "漏掉商家、把暂缓商家从总数中删除、混淆首次提交与批次候选、只给汇总不列逐商家明细。"],
    ["风险评分与分级审批链编排正确",
     f"按违规基础分、GMV、投诉、未结订单、重复违规复算风险总分；A重大{grade_counts['A重大']}个、B加强{grade_counts['B加强']}个、C标准{grade_counts['C标准']}个；85/60/59三个边界判例正确。",
     "分级审批链决定节点数、SLA和法务后的复核深度；分数边界错误会造成越级审批或审批不足。",
     "附件01「风险评分规则」；附件03「分级审批链规则」「分级边界判例」；交付物「分级审批链编排」。",
     f"A/B/C={grade_counts['A重大']}/{grade_counts['B加强']}/{grade_counts['C标准']}；链节点6/5/4；链SLA46/38/30小时；85进A、60进B、59仍C。",
     "可调整表格列序，但评分因子、阈值、边界判例和链SLA不得改变。",
     "把60分以下升入B加强、把85分留在B加强、漏掉重复违规分值、只按违规类型主观分级。"],
    ["证据包逐项组装与完整性判断正确",
     f"按10项证据逐商家判定有效证据数、关键缺失数和完整率；完整{evidence_counts['完整']}个、条件完整{evidence_counts['条件完整']}个、不闭合{evidence_counts['不闭合']}个；A/B/C门槛10/9/8正确。",
     "强制清退证据要求高，关键程序证据缺失会直接造成清退决定被撤销或引发争议；非关键缺口只能按等级门槛条件完整。",
     "附件02「证据要求矩阵」「商家证据明细」「证据汇总」；交付物「证据包完整性明细」。",
     f"证据明细360行=36×10；完整/条件完整/不闭合={evidence_counts['完整']}/{evidence_counts['条件完整']}/{evidence_counts['不闭合']}；平均完整率{pct(avg_evidence_ratio)}。",
     "非关键材料缺失可条件完整，但E01/E03/E08/L01/L02任一非有效必须不闭合。",
     "把缺失/待补正/不一致当作有效、只看份数不看关键性、把C标准门槛套到A重大、完整率不用6位小数。"],
    ["法务必签控制执行正确",
     f"法务会签固定为三级审批链第3节点；法务状态为已会签{legal_counts['已会签']}件、待会签{legal_counts['待会签']}件、未进入{legal_counts['未进入']}件、未提交{legal_counts['未提交']}件；已批准案件全部完成法务会签。",
     "强制清退具有重大经营剥夺效果，法务审查证据充分性、程序正当性和合同条款适用是必经门禁；法务缺位不能用业务复核替代。",
     "附件03「法务必签控制点」；附件04「节点流转记录」；交付物「法务必签与节点状态」。",
     f"法务状态四类合计{TOTAL_MERCHANTS}；已会签{legal_counts['已会签']}；法务节点序号均为3；越权放行数为0。",
     "法务节点可根据等级前后增加合规或总经理节点，但法务本身不得被移除、后置到终审后或改为抽查。",
     "把法务会签写成可选、让风控负责人代签、法务未通过仍进入后续节点、暂缓提交商家被伪装成已会签。"],
    ["提交路径与驳回重报复原正确",
     f"正确区分首次提交{submission_counts['首次提交']}件、驳回重报{submission_counts['驳回重报']}件、暂缓提交{submission_counts['暂缓提交']}件；12件重报均保留V1驳回节点、原因、初始/重报有效证据数、补正耗时和V2提交时间，补证增量合计{resub_evidence_delta_total}项。",
     "驳回重报是审批质量的核心判例：必须能看出为什么驳回、补了什么、谁重新提交，而不是把V2当成首次提交。",
     "附件04「节点流转记录」「驳回重报台账」「暂缓提交预检」；交付物「驳回重报与超时升级」。",
     f"提交路径18/12/6合计36；重报12件；补证增量{resub_evidence_delta_total}项；暂缓6件均有补证复核截止。",
     "驳回原因可概括，但驳回节点、版本、证据增量和重报时间不得缺失。",
     "把驳回重报混入首次提交、删除V1记录、只写已补证不给增量、暂缓商家无后续截止。"],
    ["SLA时效跟踪与超时升级判例正确",
     f"正确识别{timeout_case_count}个超时商家、{timeout_event_count}件超时事件；升级为L1组长升级{escalation_counts['L1组长升级']}件、L2委员会升级{escalation_counts['L2委员会升级']}件、无升级{escalation_counts['无升级']}件；法务/合规超时或单笔超时≥12小时升L2。",
     "强制清退时效既影响商家权利也影响消费者风险敞口；节点超时必须进入升级机制，不能只记录颜色或备注。",
     "附件05「SLA规则」「商家时效台账」「超时事件明细」「升级规则与联系人」；交付物「驳回重报与超时升级」。",
     f"超时事件13件；事件类型合计13；L1/L2/无升级=6/3/27且合计36；最大超时小时逐行一致。",
     "审批中节点按观测时点计算elapsed，已批准节点按实际完成耗时计算；两者不得混用。",
     "只数超时商家不数事件、漏掉多节点超时、法务超时仍按L1、用提交后自然时长替代节点耗时。"],
    ["流程状态、法务状态与计数闭合",
     f"流程状态为已批准{workflow_counts['已批准']}件、审批中{workflow_counts['审批中']}件、暂缓未提交{workflow_counts['暂缓未提交']}件；等级、证据、提交路径、流程、法务、升级六组计数均闭合。",
     "强制清退批量提交必须可审计；任何一组分类不闭合都说明商家被重复计数、漏计或状态口径混用。",
     "交付物「提交结论总览」全部闭合校验行；附件01-05各台账。",
     f"六组闭合均显示闭合；商家总数{TOTAL_MERCHANTS}；COUNTIFS交叉项：完整且首次提交{complete_first_count}件、超时且审批中{timeout_inreview_count}件。",
     "可增加按等级或违规类型的拆分，但不得破坏总计与分项合计的一致。",
     "分类合计不等于36、把审批中和暂缓混为一谈、COUNTIFS跨表范围错位、手工改汇总不改明细。"],
    ["执行影响与消费者风险敞口完整",
     f"正确汇总未结订单{total_open_orders}单、待退金额{money(total_pending_refund)}元、保证金余额{money(total_deposit)}元，并把退款、保证金和未结订单处置写入批准前控制。",
     "强制清退不是单纯关闭店铺；未结订单、消费者退款和保证金抵扣决定执行顺序与消费者保护强度。",
     "附件01「批次总账」；交付物「分级审批链编排」「批量提交报告与后续动作」。",
     f"未结订单{total_open_orders}单；待退{money(total_pending_refund)}元；保证金{money(total_deposit)}元；金额容差±0.01元。",
     "币种统一CNY；可增加结算冻结明细，但不得改变三项核心敞口。",
     "只写清退名单不看消费者影响、漏掉保证金余额、用USD或混合币种、金额与明细不符。"],
    ["交付物结构、公式与OOXML缓存质量",
     f"交付物包含6个规定工作表；关键汇总、证据结论、风险分级、链节点数、法务状态、流程状态、补证增量、超时判断和升级级别使用真实Excel公式；{len(expected_cache)}个公式单元格缓存回读零误差。",
     "本题交付核心是可供平台治理、法务、风控和执行团队共同复核的Excel审批底稿，不是静态文本；公式和缓存保证可读、可算、可审计。",
     "交付物全簿，尤其「提交结论总览」「证据包完整性明细」「分级审批链编排」「法务必签与节点状态」「驳回重报与超时升级」。",
     f"公式单元格{len(expected_cache)}个；缓存错误0；闭合校验全部闭合；明细行范围4-39不得偏移。",
     "公式可采用等效Excel写法，但结果、口径、范围和缓存值不得偏离；文本说明不能替代表内公式。",
     "用硬编码冒充公式、公式无缓存、跨表引用错行、漏用COUNTIFS复核、把中文说明误存为公式。"],
    ["强制通道治理门禁固化（加分项）",
     "在完成批量提交外，提出可执行治理改进：法务第3节点硬门禁、证据门槛系统自动校验、临界59/60/84/85分复扫、SLA超时自动升级、暂缓补证截止回执、批准前结算冻结与消费者退款联动。",
     "高质量强制清退审批不仅完成本批次，还应把证据、法务、时效和执行风险控制固化为系统门禁，降低越权放行和程序瑕疵。",
     "交付物「批量提交报告与后续动作」；附件02-05证据、审批链、驳回与SLA台账。",
     "至少提出4项可执行改进，且与本批次证据缺口、法务卡点、分级边界或超时升级直接对应。",
     "改进可侧重流程或系统控制，但不得削弱法务必签、证据门槛和硬伤暂缓原则。",
     "泛泛写加强管理、建议与本批次数据无关、把强制通道改成协商简化通道、删除暂缓机制。"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = dict(
    tid=TID,
    s2="商家清退工作流",
    s3="提交商家清退审批",
    industry="零售电商",
    meta_hit=False,
    skill_desc="",
    roles="",
    ability_options="",
    ability="待领题后按平台技能能力选项勾选（spec-pending）",
    ability_pick=[],
    qualification="具备8年以上电商平台治理、商家清退、法务协同审批与风控运营经验，主导过强制清退证据包组装、分级审批链设计、法务必签门禁、驳回重报治理、SLA时效跟踪和消费者退款/保证金联动处置；熟悉母婴电商平台商家治理、程序正当性、审批证据链和可审计Excel底稿建设。",
    prompt=prompt,
    attach_list="附件01_强制清退审批批次总账.xlsx；附件02_清退证据包组装清单.xlsx；附件03_分级审批链与法务会签规则.xlsx；附件04_审批节点流转与驳回重报记录.xlsx；附件05_审批时效与升级跟踪台账.xlsx",
    long_attach1="5份附件分别承载36个商家的批次总账与风险评分、360行证据包逐项明细、三级审批链和法务必签规则、V1/V2节点流转与驳回重报记录、SLA时效和升级台账。证据完整性、分级链、法务状态、提交路径、驳回重报和超时升级均依赖跨附件逐项关联，缺少任一附件都无法唯一复算，因此必须作为长附件提供。",
    steps=steps,
    golden=golden,
    deliverable=DEL_NAME,
    long_attach2=f"《{DEL_NAME}》是强制清退审批批量提交的直接工作底稿，内含36个商家的证据矩阵、风险评分、审批链、法务状态、节点状态、驳回重报、超时升级和执行影响，并使用真实公式与OOXML缓存支撑复核；仅文本回复无法承载36个商家的逐项证据和跨表闭合，因此必须提供。",
    rubrics=rubrics,
    online=False,
    difficulty="high",
)
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)

TASK_TEXT = f"""---
title: 提交商家清退审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 提交商家清退审批 · 强制通道批量提交 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 提交商家清退审批 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取（答案包已生成，spec-pending） |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10组×7字段（第10组加分项） |

## 场景

{ENTITY}平台治理团队对{BATCH}强制清退批次执行审批批量提交。批次共{TOTAL_MERCHANTS}个商家，按风险总分分为A重大{grade_counts['A重大']}个、B加强{grade_counts['B加强']}个、C标准{grade_counts['C标准']}个；证据包10项逐件组装，法务会签固定为第3节点且全量必签；跟踪首次提交、驳回重报、暂缓提交、节点SLA、超时升级、未结订单、待退金额和保证金余额。

## P2 契约

- `meta_hit=false`。
- `skill_desc`、`roles`、`ability_options` 均为空字符串。
- `ability` 为占位串「待领题后按平台技能能力选项勾选（spec-pending）」。
- `ability_pick=[]`。
- QA 预期恰 0 FAIL / 2 WARN；两条 WARN 分别来自空 meta 与无能力预设，不伪造 meta 消除。

## 关键数字（tmp/stats.json 实算）

- 批次：{TOTAL_MERCHANTS}个商家；A重大{grade_counts['A重大']}、B加强{grade_counts['B加强']}、C标准{grade_counts['C标准']}；边界85/60/59。
- 证据：完整{evidence_counts['完整']}、条件完整{evidence_counts['条件完整']}、不闭合{evidence_counts['不闭合']}；平均完整率{pct(avg_evidence_ratio)}；证据明细360行。
- 提交路径：首次提交{submission_counts['首次提交']}、驳回重报{submission_counts['驳回重报']}、暂缓提交{submission_counts['暂缓提交']}；重报补证增量{resub_evidence_delta_total}项。
- 流程状态：已批准{workflow_counts['已批准']}、审批中{workflow_counts['审批中']}、暂缓未提交{workflow_counts['暂缓未提交']}。
- 法务状态：已会签{legal_counts['已会签']}、待会签{legal_counts['待会签']}、未进入{legal_counts['未进入']}、未提交{legal_counts['未提交']}。
- 超时升级：{timeout_case_count}个商家、{timeout_event_count}件事件；L1 {escalation_counts['L1组长升级']}、L2 {escalation_counts['L2委员会升级']}、无升级{escalation_counts['无升级']}。
- 执行影响：未结订单{total_open_orders}单；待退金额{money(total_pending_refund)}元；保证金余额{money(total_deposit)}元。
- 公式质量：{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_强制清退审批批次总账.xlsx、附件02_清退证据包组装清单.xlsx、附件03_分级审批链与法务会签规则.xlsx、附件04_审批节点流转与驳回重报记录.xlsx、附件05_审批时效与升级跟踪台账.xlsx
- `deliverables/`（1）：{DEL_NAME}（6表，真实公式+OOXML缓存）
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
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 提交商家清退审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 提交商家清退审批 |
| 对应岗位 | 待领取后按平台 meta 回填 |
| 场景 | {ENTITY} {BATCH}强制清退审批批量提交；证据包组装、分级审批链、法务必签、驳回重报、时效跟踪与超时升级 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 完成验证） |

## 作答配置

- P2 契约：`meta_hit=false`；`skill_desc`、`roles`、`ability_options` 留空；`ability` 为占位串；`ability_pick=[]`。
- QA 预期：恰 0 FAIL / 2 WARN。两条 WARN 分别来自 spec-pending 空 meta 与 `meta_hit=false` 无能力预置，不通过伪造 meta 消除。
- 难度：高；联网：否；联网时限：否。
- Rubric：10组×7字段，第10组为加分项；全部数值由 `tmp/gen_data.py` 实算并写入 `tmp/stats.json`。

## 关键数字（tmp/stats.json 自洽）

- 批次规模：{TOTAL_MERCHANTS}个强制清退候选商家；A重大{grade_counts['A重大']}个、B加强{grade_counts['B加强']}个、C标准{grade_counts['C标准']}个，分级计数闭合。
- 分级边界：FTM26-001为85分进入A重大；FTM26-003为60分进入B加强；FTM26-005为59分仍属C标准。
- 审批链：A重大6节点/46小时SLA；B加强5节点/38小时SLA；C标准4节点/30小时SLA；法务会签固定为第3节点。
- 证据包：完整{evidence_counts['完整']}个、条件完整{evidence_counts['条件完整']}个、不闭合{evidence_counts['不闭合']}个；证据明细360行；平均证据完整率{pct(avg_evidence_ratio)}。
- 提交路径：首次提交{submission_counts['首次提交']}件、驳回重报{submission_counts['驳回重报']}件、暂缓提交{submission_counts['暂缓提交']}件；计数闭合；重报补证增量{resub_evidence_delta_total}项。
- 流程状态：已批准{workflow_counts['已批准']}件、审批中{workflow_counts['审批中']}件、暂缓未提交{workflow_counts['暂缓未提交']}件；计数闭合。
- 法务状态：已会签{legal_counts['已会签']}件、待会签{legal_counts['待会签']}件、未进入{legal_counts['未进入']}件、未提交{legal_counts['未提交']}件；计数闭合。
- 超时升级：{timeout_case_count}个商家发生{timeout_event_count}件节点超时；L1组长升级{escalation_counts['L1组长升级']}件、L2委员会升级{escalation_counts['L2委员会升级']}件、无升级{escalation_counts['无升级']}件。
- 执行影响：未结订单{total_open_orders}单、待退金额{money(total_pending_refund)}元、保证金余额{money(total_deposit)}元。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 场景区隔

- 姊妹题 `7709037514233106217` 是**协商退出审批简化通道**：材料清单从简、审批链更短、法务介入按风险触发，核心是快速审批与协商退出一致性。
- 本题 `7709037448730808107` 是**强制清退审批通道**：证据要求高，10项证据包含5项关键证据；法务会签全量必签且固定为第3节点；审批链按风险分为6/5/4节点；必须保留驳回重报、暂缓提交、SLA超时与L1/L2升级判例。
- 两题虽然同属「提交商家清退审批」，但通道性质、证据门槛、法务控制、审批链长度、时效判例和全部数值均不同；本题不得复用协商退出简化材料清单。
- 结构参照近期干净包 `answers/7709037531724533558/` 的「原始输入→实算→规则→结论→审计」组织方式；未复制其EU准入场景、商品合规规则或数值。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_强制清退审批批次总账.xlsx；附件02_清退证据包组装清单.xlsx；附件03_分级审批链与法务会签规则.xlsx；附件04_审批节点流转与驳回重报记录.xlsx；附件05_审批时效与升级跟踪台账.xlsx |
| `deliverables/` | {DEL_NAME}（6表：提交结论总览/证据包完整性明细/分级审批链编排/法务必签与节点状态/驳回重报与超时升级/批量提交报告与后续动作） |
| `tmp/` | spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js（恰7文件） |
| 顶层 | TASK.md；answer.json（94行=70 rubric+24其他） |

## 豆包实验记录

- 状态：未实测（答案包已生成，待领取后按提交流程实测回填）。
"""
with open(DOCS_TASK, "w", encoding="utf-8") as f:
    f.write(DOC_TEXT)

# 品牌禁用词与垃圾文件扫描。扫描词用拼接构造，避免扫描器误伤本脚本。
BAD_WORDS = ["朵" + "芽", "doo" + "ya", "乐购" + "优品"]
JUNK_NAMES = {"__" + "py" + "cache__", ".DS_" + "Store", "attempt" + "_input"}


def scan_xlsx(path):
    hits = []
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if name.endswith((".xml", ".rels")):
                payload = zf.read(name).decode("utf-8", "ignore").lower()
                for token in BAD_WORDS:
                    if token in payload:
                        hits.append((os.path.basename(path), name, token))
    return hits


def scan_text_files():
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
            hits.extend(scan_xlsx(p))
            continue
        try:
            payload = open(p, encoding="utf-8").read().lower()
        except Exception:
            continue
        for token in BAD_WORDS:
            if token in payload:
                hits.append((os.path.relpath(p, ROOT), token))
    return hits, scanned


def scan_junk_names():
    hits = []
    for base, dirs, files in os.walk(PKG):
        for name in dirs + files:
            if name in JUNK_NAMES:
                hits.append(os.path.join(base, name))
    return hits


brand_hits, scanned_file_count = scan_text_files()
junk_hits = scan_junk_names()
assert not brand_hits, brand_hits[:5]
assert not junk_hits, junk_hits[:5]

stats["scan"] = dict(
    banned_token_hits=brand_hits,
    junk_path_hits=junk_hits,
    scanned_files=scanned_file_count,
    status="PASS",
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("=== 实算摘要 ===")
print(f"商家={TOTAL_MERCHANTS} 等级={dict(grade_counts)} 证据={dict(evidence_counts)}")
print(f"提交={dict(submission_counts)} 流程={dict(workflow_counts)} 法务={dict(legal_counts)}")
print(f"超时商家={timeout_case_count} 事件={timeout_event_count} 升级={dict(escalation_counts)} 类型={timeout_event_type_counts}")
print(f"影响: 未结订单={total_open_orders} 待退={money(total_pending_refund)} 保证金={money(total_deposit)}")
print(f"公式={len(expected_cache)} 缓存错误={len(formula_errors)} stats=written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
