#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037526644772627 关键客户销售工作流 > 核验客户主体信息（P2，meta_hit=false）
场景：棉朵（上海）母婴科技有限公司 2026-10 新客准入批次，对 30 家新申请客户主体做
      营业执照/企业信用/反洗钱三要件资质核验，覆盖执照有效性、材料完整性、信用评级司法、
      税务社保年报、受益所有人穿透、名单筛查六个维度；输出一致/轻微/重大/阻断分级、
      准入决策、阻断判例、整改闭环与复核 SLA、三要件风险准备金与授信额度。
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

TID = "7709037526644772627"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-10新客准入"
REVIEW_DATE = date(2026, 11, 20)   # 核验证据截止
TRACK_DATE = date(2026, 12, 5)     # 闭环跟踪截止
APPLY_START = date(2026, 10, 9)    # 申请受理启动
MATERIAL_DEADLINE = date(2026, 11, 6)
TOTAL_CLIENTS = 30
CREDIT_RATIO = Decimal("0.35")          # 建议授信额度 = 首年预计采购额 × 35%
DECISION_MULT = {0: Decimal("1.00"), 1: Decimal("0.60"), 2: Decimal("0.40"), 3: Decimal("0.00")}
REQ_RATES = {0: Decimal("0.004"), 1: Decimal("0.012"), 2: Decimal("0.03"), 3: Decimal("0.06")}
GRADES = ["一致", "轻微", "重大", "阻断"]
SEVERITY_TO_GRADE = {0: "一致", 1: "轻微", 2: "重大", 3: "阻断"}
GRADE_TO_SEVERITY = {v: k for k, v in SEVERITY_TO_GRADE.items()}
# 六个核验维度：L=执照有效性 M=材料完整性 C=信用评级司法 T=税务社保年报 U=受益所有人 S=名单筛查
DIM_KEYS = ["L", "M", "C", "T", "U", "S"]
DIM_NAMES = {
    "L": "执照有效性与经营范围",
    "M": "材料完整性与签章",
    "C": "信用评级与司法涉诉",
    "T": "税务社保与年报合规",
    "U": "受益所有人穿透",
    "S": "名单与制裁筛查",
}
REQ_OF_DIM = {"L": "A", "M": "A", "C": "B", "T": "B", "U": "C", "S": "C"}
REQ_NAMES = {"A": "营业执照核验", "B": "企业信用核验", "C": "反洗钱核验"}
REQ_DIMS = {"A": ["L", "M"], "B": ["C", "T"], "C": ["U", "S"]}
DECISIONS = {0: "准入通过", 1: "有条件准入", 2: "整改后复核", 3: "拒绝准入"}
ACTIONS = {0: "无需整改", 1: "7日内补充材料", 2: "5日内整改并复核", 3: "1日内出具拒绝准入结论并归档"}
CORRECTION_SLA = {1: 7, 2: 5, 3: 1}
REVIEW_SLA = {1: 2, 2: 2, 3: 1}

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
# 二、30 家新申请客户主体主数据与六维核验规则
# ============================================================
SEGMENTS = ["连锁母婴零售", "商超KA分销", "社区团购", "电商分销", "母婴服务连锁", "海外购经销"]
REGIONS = ["华东", "华南", "华北", "华中", "西南", "东北"]
SEG_SUFFIX = {"连锁母婴零售": "连锁", "商超KA分销": "商贸", "社区团购": "团购",
              "电商分销": "电子商务", "母婴服务连锁": "服务", "海外购经销": "国际"}
NAME_PREFIX = [
    "启瑞", "禾苗", "岭南宝贝", "蜀韵", "齐鲁童乐", "闽南优选", "湘韵童贝", "中原童贝",
    "楚韵", "皖美", "赣南童康", "山城", "渤海童悦", "燕赵童贝", "秦岭童贝", "辽东",
    "长白山童贝", "龙江童贝", "滇池", "黔灵童贝", "桂韵", "椰岛童贝", "草原童贝", "天山",
    "雪域童贝", "塞上童贝", "陇原", "青海湖童贝", "苏州禾苗", "温州童乐",
]
REVIEWERS = ["资质核验A", "资质核验B", "合规复核C", "信用复核D"]

# 计划严重度：L执照 M材料 C信用 T税务 U受益 S筛查。0一致/1轻微/2重大/3阻断。
# 1-20号为偏差批次，21-30号为一致对照组。
SEV_PLAN = {
    1: {"L": 3, "C": 1, "U": 1}, 2: {"C": 3, "T": 3, "S": 2},
    3: {"M": 3, "U": 3}, 4: {"L": 1, "S": 3},
    5: {"L": 2, "T": 1}, 6: {"M": 2, "U": 2},
    7: {"C": 2, "S": 1}, 8: {"L": 1, "T": 2},
    9: {"C": 1, "U": 2}, 10: {"M": 1, "S": 2},
    11: {"M": 2, "T": 2}, 12: {"L": 1, "C": 1},
    13: {"M": 1}, 14: {"C": 1, "S": 1},
    15: {"T": 1, "U": 1}, 16: {"M": 1, "U": 1},
    17: {"S": 1}, 18: {"L": 1, "C": 1},
    19: {"T": 1}, 20: {"C": 1},
}
assert len(SEV_PLAN) == 20


def license_fields_for(idx, severity):
    """返回 (执照剩余天数, 经营范围匹配, 真伪核验状态)。剩余天数以核验截止日2026-11-20为基准。"""
    if severity == 0:
        return 200 + (idx * 13) % 300, "完全匹配", "通过"
    if severity == 1:
        if idx == 12:
            return 90, "完全匹配", "通过"      # 恰压线：剩余90天为轻微上限
        if idx == 18:
            return 210, "完全匹配", "存疑"    # 真伪存疑触发轻微
        if idx == 4:
            return 45, "完全匹配", "通过"
        if idx == 8:
            return 60, "完全匹配", "通过"
        return 75, "部分匹配", "通过"
    if severity == 2:
        if idx == 5:
            return 30, "完全匹配", "通过"      # 恰压线：剩余30天为重大上限
        return 15, "完全匹配", "通过"
    if idx == 1:
        return -5, "完全匹配", "通过"           # 已过期触发阻断
    return 400, "不匹配", "通过"


def material_fields_for(idx, severity):
    """返回 (缺失核心材料数, 缺失辅助材料数, 签章状态, 主体信息一致性)。"""
    if severity == 0:
        return 0, 0, "有效", "一致"
    if severity == 1:
        if idx == 16:
            return 0, 0, "有效", "不一致"      # 主体信息不一致触发轻微
        return 0, 1, "有效", "一致"            # idx10/13：辅助材料缺1恰压线
    if severity == 2:
        if idx == 6:
            return 0, 2, "有效", "一致"        # 恰压线：辅助材料缺2为重大下限
        return 1, 0, "有效", "一致"            # idx11：缺1项核心材料
    if idx == 3:
        return 0, 0, "无效", "一致"            # 签章无效触发阻断
    return 0, 0, "有效", "重大矛盾"


def credit_fields_for(idx, severity):
    """返回 (征信评分, 司法涉诉未结件数, 失信被执行标记)。"""
    if severity == 0:
        return 80 + (idx * 3) % 20, 0, "否"
    if severity == 1:
        if idx == 12:
            return 60, 0, "否"                 # 恰压线：评分60为轻微下限
        if idx == 14:
            return 78, 3, "否"                 # 恰压线：涉诉3件为轻微上限
        if idx == 20:
            return 82, 3, "否"                 # 评分达标但涉诉3件仍为轻微
        if idx == 1:
            return 65, 0, "否"
        if idx == 18:
            return 75, 1, "否"
        if idx == 9:
            return 70, 2, "否"
        return 70, 1, "否"
    if severity == 2:
        if idx == 7:
            return 40, 1, "否"                 # 恰压线：评分40为重大下限
        return 55, 4, "否"
    if idx == 2:
        return 72, 2, "是"                     # 失信被执行触发阻断
    return 35, 7, "否"


def tax_fields_for(idx, severity):
    """返回 (税务状态, 社保状态, 年报状态)。"""
    if severity == 0:
        return "正常", "正常", "按时"
    if severity == 1:
        if idx == 5:
            return "正常", "正常", "已补报"
        if idx == 15:
            return "轻微异常", "正常", "按时"
        if idx == 19:
            return "正常", "正常", "已补报"
        return "正常", "正常", "已补报"
    if severity == 2:
        if idx == 8:
            return "正常", "欠缴", "按时"
        return "正常", "正常", "逾期未补"       # idx11
    if idx == 2:
        return "正常", "停保", "按时"           # 社保停保触发阻断
    return "严重异常", "正常", "按时"


def ubo_fields_for(idx, severity):
    """返回 (受益所有人穿透比例%, 受益信息差异状态)。"""
    if severity == 0:
        return 92 + (idx * 3) % 8, "一致"
    if severity == 1:
        if idx == 15:
            return 75, "一致"                  # 恰压线：穿透75%为轻微下限
        if idx == 16:
            return 80, "待补说明"
        if idx == 1:
            return 85, "一致"
        return 82, "一致"
    if severity == 2:
        if idx == 6:
            return 50, "一致"                  # 恰压线：穿透50%为重大下限
        return 70, "一致"                      # idx9
    if idx == 3:
        return 45, "一致"                      # 穿透45%触发阻断
    return 30, "一致"


def screen_fields_for(idx, severity):
    """返回 (制裁名单命中, PEP客户标记, 关注名单命中)。"""
    if severity == 0:
        return "否", "否", "否"
    if severity == 1:
        return "否", "否", "是"
    if severity == 2:
        return "否", "是", "否"
    return "是", "否", "否"


def grade_license(expiry_days, scope_match, auth_status):
    sub = 0
    if expiry_days < 0:
        sub = 3
    elif expiry_days <= 30:
        sub = 2
    elif expiry_days <= 90:
        sub = 1
    sub = max(sub, {"完全匹配": 0, "部分匹配": 1, "不匹配": 3}[scope_match])
    sub = max(sub, {"通过": 0, "存疑": 1, "异常": 3}[auth_status])
    return sub


def grade_materials(core_missing, aux_missing, seal_valid, name_consistent):
    if seal_valid == "无效" or name_consistent == "重大矛盾":
        return 3
    if core_missing >= 1 or aux_missing >= 2:
        return 2
    if aux_missing == 1 or name_consistent == "不一致":
        return 1
    return 0


def grade_credit(score, cases, dishonest):
    if dishonest == "是" or score < 40 or cases >= 6:
        return 3
    if score <= 59 or 4 <= cases <= 5:
        return 2
    if score <= 79 or 1 <= cases <= 3:
        return 1
    return 0


def grade_tax(tax_status, social_status, annual_report):
    subs = [
        {"正常": 0, "轻微异常": 1, "严重异常": 3}[tax_status],
        {"正常": 0, "欠缴": 2, "停保": 3}[social_status],
        {"按时": 0, "已补报": 1, "逾期未补": 2, "连续两年逾期": 3}[annual_report],
    ]
    return max(subs)


def grade_ubo(pct, diff_status):
    if diff_status == "重大差异未说明" or pct < 50:
        return 3
    sub = 0 if pct >= 90 else (1 if pct >= 75 else 2)
    if diff_status == "待补说明":
        sub = max(sub, 1)
    return sub


def grade_screen(sanctions, pep, watchlist):
    if sanctions == "是":
        return 3
    if pep == "是":
        return 2
    if watchlist == "是":
        return 1
    return 0


GRADE_FUNCS = {
    "L": lambda f: grade_license(f["expiry_days"], f["scope_match"], f["auth_status"]),
    "M": lambda f: grade_materials(f["core_missing"], f["aux_missing"], f["seal_valid"], f["name_consistent"]),
    "C": lambda f: grade_credit(f["credit_score"], f["judicial_cases"], f["dishonest_debtor"]),
    "T": lambda f: grade_tax(f["tax_status"], f["social_status"], f["annual_report"]),
    "U": lambda f: grade_ubo(f["ubo_pct"], f["ubo_diff"]),
    "S": lambda f: grade_screen(f["sanctions"], f["pep"], f["watchlist"]),
}
FIELD_BUILDERS = {
    "L": license_fields_for, "M": material_fields_for, "C": credit_fields_for,
    "T": tax_fields_for, "U": ubo_fields_for, "S": screen_fields_for,
}
FIELD_KEYS = {
    "L": ["expiry_days", "scope_match", "auth_status"],
    "M": ["core_missing", "aux_missing", "seal_valid", "name_consistent"],
    "C": ["credit_score", "judicial_cases", "dishonest_debtor"],
    "T": ["tax_status", "social_status", "annual_report"],
    "U": ["ubo_pct", "ubo_diff"],
    "S": ["sanctions", "pep", "watchlist"],
}

clients = []
for idx in range(1, TOTAL_CLIENTS + 1):
    planned = SEV_PLAN.get(idx, {})
    segment = SEGMENTS[(idx - 1) % len(SEGMENTS)]
    region = REGIONS[(idx * 5) % len(REGIONS)]
    company_name = f"{NAME_PREFIX[idx - 1]}母婴{SEG_SUFFIX[segment]}有限公司"
    apply_date = APPLY_START + timedelta(days=(idx * 2) % 22)
    submit_date = apply_date + timedelta(days=3 + idx % 6)
    purchase_wan = D(120 + (idx * 53) % 880)
    suggested_limit = q2(purchase_wan * CREDIT_RATIO)
    reviewer = REVIEWERS[(idx - 1) % len(REVIEWERS)]

    evidence = {}
    dim_severity = {}
    for dim in DIM_KEYS:
        vals = FIELD_BUILDERS[dim](idx, planned.get(dim, 0))
        f = dict(zip(FIELD_KEYS[dim], vals))
        evidence[dim] = f
        actual = GRADE_FUNCS[dim](f)
        assert actual == planned.get(dim, 0), (idx, dim, actual, planned.get(dim, 0), f)
        dim_severity[dim] = actual

    max_severity = max(dim_severity.values())
    overall_grade = SEVERITY_TO_GRADE[max_severity]
    decision = DECISIONS[max_severity]
    remediation_action = ACTIONS[max_severity]
    deviation_count = sum(1 for v in dim_severity.values() if v > 0)
    req_severity = {r: max(dim_severity[d] for d in dims) for r, dims in REQ_DIMS.items()}
    req_grade = {r: SEVERITY_TO_GRADE[s] for r, s in req_severity.items()}

    if max_severity == 0:
        fix_start = None
        correction_done = None
        review_done = None
    else:
        fix_start = date(2026, 11, 24) + timedelta(days=idx % 6)
        if idx in {2, 8, 13, 18}:
            correction_done = None
            review_done = None
        else:
            sla = CORRECTION_SLA[max_severity]
            if idx % 4 == 0:
                offset = sla + 2
            elif idx % 3 == 0:
                offset = sla
            else:
                offset = max(sla - 1, 0)
            correction_done = fix_start + timedelta(days=offset)
            if idx in {5, 10, 15, 20}:
                review_done = None
            else:
                review_done = correction_done + timedelta(days=REVIEW_SLA[max_severity])

    correction_due = fix_start + timedelta(days=CORRECTION_SLA[max_severity]) if fix_start else None
    review_due_date = correction_done + timedelta(days=REVIEW_SLA[max_severity]) if correction_done else None
    if max_severity == 0:
        correction_status = "无需整改"
        review_due = "不适用"
        closure_status = "无需闭环"
    elif correction_done is None:
        correction_status = "整改逾期" if TRACK_DATE > correction_due else "整改中"
        review_due = "待整改"
        closure_status = correction_status
    else:
        correction_status = "整改逾期完成" if correction_done > correction_due else "整改完成"
        review_due = review_due_date
        if review_done is None:
            closure_status = "复核逾期" if TRACK_DATE > review_due_date else "待复核"
        else:
            closure_status = "闭环"

    approved_limit = q2(suggested_limit * DECISION_MULT[max_severity])
    prov_a = q2(purchase_wan * REQ_RATES[req_severity["A"]])
    prov_b = q2(purchase_wan * REQ_RATES[req_severity["B"]])
    prov_c = q2(purchase_wan * REQ_RATES[req_severity["C"]])
    provision_total = q2(prov_a + prov_b + prov_c)

    issue_parts = []
    ev = evidence
    if dim_severity["L"]:
        issue_parts.append(
            f"执照{SEVERITY_TO_GRADE[dim_severity['L']]}:剩余{ev['L']['expiry_days']}天,范围{ev['L']['scope_match']},真伪{ev['L']['auth_status']}")
    if dim_severity["M"]:
        issue_parts.append(
            f"材料{SEVERITY_TO_GRADE[dim_severity['M']]}:核心缺{ev['M']['core_missing']}项,辅助缺{ev['M']['aux_missing']}项,签章{ev['M']['seal_valid']},一致性{ev['M']['name_consistent']}")
    if dim_severity["C"]:
        issue_parts.append(
            f"信用{SEVERITY_TO_GRADE[dim_severity['C']]}:评分{ev['C']['credit_score']},涉诉{ev['C']['judicial_cases']}件,失信{ev['C']['dishonest_debtor']}")
    if dim_severity["T"]:
        issue_parts.append(
            f"税务{SEVERITY_TO_GRADE[dim_severity['T']]}:税务{ev['T']['tax_status']},社保{ev['T']['social_status']},年报{ev['T']['annual_report']}")
    if dim_severity["U"]:
        issue_parts.append(
            f"受益{SEVERITY_TO_GRADE[dim_severity['U']]}:穿透{ev['U']['ubo_pct']}%,差异{ev['U']['ubo_diff']}")
    if dim_severity["S"]:
        issue_parts.append(
            f"筛查{SEVERITY_TO_GRADE[dim_severity['S']]}:制裁{ev['S']['sanctions']},PEP{ev['S']['pep']},关注{ev['S']['watchlist']}")
    issue_summary = "；".join(issue_parts) if issue_parts else "六维核验要件均合规"

    confidence = q6(Decimal("0.930000") + Decimal((idx % 7) * 100) / Decimal("10000"))
    clients.append(dict(
        idx=idx, client_id=f"KH26-{idx:03d}", company_name=company_name, segment=segment,
        region=region, apply_date=apply_date, submit_date=submit_date,
        purchase_wan=purchase_wan, suggested_limit=suggested_limit, approved_limit=approved_limit,
        reviewer=reviewer, evidence=evidence, dim_severity=dim_severity,
        dim_grade={d: SEVERITY_TO_GRADE[s] for d, s in dim_severity.items()},
        req_severity=req_severity, req_grade=req_grade,
        max_severity=max_severity, overall_grade=overall_grade, decision=decision,
        remediation_action=remediation_action, deviation_count=deviation_count,
        fix_start=fix_start, correction_done=correction_done, review_done=review_done,
        correction_due=correction_due, review_due=review_due, correction_status=correction_status,
        closure_status=closure_status, prov_a=prov_a, prov_b=prov_b, prov_c=prov_c,
        provision_total=provision_total, issue_summary=issue_summary, confidence=confidence,
    ))

# ============================================================
# 三、外部核验佐证回执（每客户3要件回执）
# ============================================================
RECEIPT_SYSTEMS = {"A": "工商登记与证照核验系统", "B": "征信与司法涉诉核验平台", "C": "反洗钱名单筛查平台"}
receipts = []
seq = 1
for c in clients:
    for req in ["A", "B", "C"]:
        sev = c["req_severity"][req]
        conclusion = {0: "合规", 1: "需补充说明", 2: "不合规待整改", 3: "阻断命中"}[sev]
        receipts.append(dict(
            receipt_id=f"EV26-{seq:04d}", client_id=c["client_id"], req=req,
            req_name=REQ_NAMES[req], system=RECEIPT_SYSTEMS[req], receipt_date=c["submit_date"] + timedelta(days=5 + seq % 9),
            conclusion=conclusion, req_severity=sev,
            evidence_ref=f"佐证/{c['client_id']}/{req}",
        ))
        seq += 1
assert len(receipts) == TOTAL_CLIENTS * 3

# 回执结论与明细要件等级闭合校验
receipt_grade = {0: "一致", 1: "轻微", 2: "重大", 3: "阻断"}
for c in clients:
    for req in ["A", "B", "C"]:
        r = next(x for x in receipts if x["client_id"] == c["client_id"] and x["req"] == req)
        assert r["req_severity"] == c["req_severity"][req]
        assert receipt_grade[r["req_severity"]] == c["req_grade"][req]

overall_counts = Counter(c["overall_grade"] for c in clients)
dim_counts = {d: Counter(c["dim_grade"][d] for c in clients) for d in DIM_KEYS}
req_counts = {REQ_NAMES[r]: Counter(c["req_grade"][r] for c in clients) for r in ["A", "B", "C"]}
assert len(clients) == TOTAL_CLIENTS
assert overall_counts == {"一致": 10, "轻微": 9, "重大": 7, "阻断": 4}, overall_counts
for counter in [overall_counts] + list(dim_counts.values()) + list(req_counts.values()):
    assert sum(counter.values()) == TOTAL_CLIENTS

hit_counts = {d: TOTAL_CLIENTS - dim_counts[d]["一致"] for d in DIM_KEYS}
req_hit_counts = {r: TOTAL_CLIENTS - req_counts[REQ_NAMES[r]]["一致"] for r in REQ_NAMES}
dimension_hit_items = sum(hit_counts.values())
multi_dim_items = sum(1 for c in clients if c["deviation_count"] > 1)
blocking_ids = [c["client_id"] for c in clients if c["overall_grade"] == "阻断"]
consistent_ids = [c["client_id"] for c in clients if c["overall_grade"] == "一致"]
minor_ids = [c["client_id"] for c in clients if c["overall_grade"] == "轻微"]
major_ids = [c["client_id"] for c in clients if c["overall_grade"] == "重大"]
blocking_dim_hits = {d: sum(1 for c in clients if c["dim_grade"][d] == "阻断") for d in DIM_KEYS}
blocking_req_hits = {r: sum(1 for c in clients if c["req_grade"][r] == "阻断") for r in REQ_NAMES}
segment_counts = Counter(c["segment"] for c in clients)
region_counts = Counter(c["region"] for c in clients)
financial_totals = dict(
    prov_a=sum(c["prov_a"] for c in clients),
    prov_b=sum(c["prov_b"] for c in clients),
    prov_c=sum(c["prov_c"] for c in clients),
    total=sum(c["provision_total"] for c in clients),
    suggested=sum(c["suggested_limit"] for c in clients),
    approved=sum(c["approved_limit"] for c in clients),
    purchase=sum(c["purchase_wan"] for c in clients),
)
assert q2(financial_totals["prov_a"] + financial_totals["prov_b"] + financial_totals["prov_c"]) == q2(financial_totals["total"])
closure_counts = Counter(c["closure_status"] for c in clients)
correction_status_counts = Counter(c["correction_status"] for c in clients)
rectification_overdue_count = correction_status_counts["整改逾期"] + correction_status_counts["整改逾期完成"]
review_overdue_count = closure_counts["复核逾期"]
assert sum(closure_counts.values()) == TOTAL_CLIENTS

# ============================================================
# 四、附件01 新申请客户主体台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总账"
rows = []
for c in clients:
    rows.append([
        c["client_id"], c["company_name"], c["region"], c["segment"], c["apply_date"],
        c["submit_date"], c["purchase_wan"], f"CRM/{c['region']}/{c['segment']}/{c['idx']:03d}",
    ])
write_table(ws, 1,
            ["客户编号", "客户名称", "销售大区", "客户类型", "申请日期", "材料提交日期",
             "首年预计采购额万元", "证据位置"],
            rows,
            fmts={5: DATE_FMT, 6: DATE_FMT, 7: NUM2_FMT},
            widths=[12, 34, 10, 14, 12, 12, 16, 34],
            title=f"{ENTITY} · 附件01 {BATCH}新申请客户主体批次总账（{TOTAL_CLIENTS}家）",
            notes=["口径：首年预计采购额为经销/分销合同预估采购规模（万元）；本附件只提供批次对象和经营基数，不给出核验结论与分级。"])
ws2 = wb.create_sheet("客群区域矩阵")
mat_rows = []
for seg in SEGMENTS:
    subset = [c for c in clients if c["segment"] == seg]
    mat_rows.append([seg, len(subset), sum(c["purchase_wan"] for c in subset),
                     "、".join(sorted({c["region"] for c in subset}))])
write_table(ws2, 1,
            ["客户类型", "客户数", "首年预计采购额合计万元", "覆盖大区"], mat_rows,
            fmts={2: INT_FMT, 3: NUM2_FMT}, widths=[16, 10, 22, 40],
            title=f"{ENTITY} · 附件01 客群与区域矩阵")
ws3 = wb.create_sheet("批次节点")
node_rows = [
    ["申请受理启动", APPLY_START, "销售运营", "新客准入申请通道开启，{0}家主体进入台账".format(TOTAL_CLIENTS)],
    ["材料提交截止", MATERIAL_DEADLINE, "客户成功", "资质材料（执照/信用/反洗钱要件）提交截止"],
    ["核验证据冻结", REVIEW_DATE, "资质核验组", "工商/征信/名单筛查外部核验证据冻结，执照剩余天数以本日为基准"],
    ["闭环跟踪截止", TRACK_DATE, "合规复核", "整改闭环、复核SLA与拒绝准入归档观察截止"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 16, 80],
            title=f"{ENTITY} · 附件01 批次节点")
wb.save(os.path.join(ATT, "附件01_新申请客户主体台账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 三要件核验规则基准
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "要件核验基准"
req_rows = [
    ["REQ-A", "营业执照核验", "DIM-L", "执照有效性与经营范围", "剩余天数<0阻断；≤30天重大；≤90天轻微；经营范围不匹配阻断、部分匹配轻微；真伪异常阻断、存疑轻微", "以核验截止日2026-11-20为基准日计算剩余天数"],
    ["REQ-A", "营业执照核验", "DIM-M", "材料完整性与签章", "签章无效或主体信息重大矛盾阻断；缺核心材料≥1项或辅助材料≥2项重大；辅助材料缺1项或信息不一致轻微", "核心材料=营业执照/征信授权/UBO声明/开户许可"],
    ["REQ-B", "企业信用核验", "DIM-C", "信用评级与司法涉诉", "失信被执行/评分<40/涉诉≥6件阻断；评分40-59或涉诉4-5件重大；评分60-79或涉诉1-3件轻微", "评分为内部100分制，≥80且无涉诉为一致"],
    ["REQ-B", "企业信用核验", "DIM-T", "税务社保与年报合规", "社保停保/税务严重异常/年报连续两年逾期阻断；社保欠缴或年报逾期未补重大；税务轻微异常或年报已补报轻微", "年报状态按最近两个会计年度口径"],
    ["REQ-C", "反洗钱核验", "DIM-U", "受益所有人穿透", "穿透<50%或受益信息重大差异未说明阻断；穿透50-74%重大；穿透75-89%或差异待补说明轻微", "穿透口径=已识别并穿透至自然人受益所有人的持股覆盖比例"],
    ["REQ-C", "反洗钱核验", "DIM-S", "名单与制裁筛查", "制裁名单命中（OFAC/联合国/欧盟）阻断；PEP客户标记重大；关注名单命中轻微", "筛查名单版本以2026-11批次为准"],
]
write_table(ws, 1,
            ["要件编号", "要件名称", "维度编号", "维度名称", "分级基准摘要", "口径说明"], req_rows,
            widths=[10, 16, 8, 22, 96, 44],
            title=f"{ENTITY} · 附件02 三要件六维核验基准",
            notes=["口径：六个维度分别定级为一致/轻微/重大/阻断；要件等级取其下两维最高严重度；综合等级取六维最高严重度，任一维度阻断即综合阻断。"])
ws2 = wb.create_sheet("名单与外部口径")
list_rows = [
    ["制裁名单", "OFAC SDN、联合国安理会、欧盟制裁名单合并筛查；任一命中即阻断", "名单筛查平台2026-11批次"],
    ["失信被执行人", "中国执行信息公开网失信被执行人名单；标记=是即阻断", "征信与司法涉诉核验平台"],
    ["PEP客户", "政治公众人物及其特定关系人；命中须强化尽调，按重大偏差管理", "反洗钱名单筛查平台"],
    ["关注名单", "监管关注名单与本地风险关注名单；命中按轻微偏差管理并留痕", "反洗钱名单筛查平台"],
    ["征信评分", "内部100分制评分；<40视为高风险阻断，40-59重大，60-79轻微，≥80达标", "征信与司法涉诉核验平台"],
    ["UBO穿透", "受益所有人穿透至自然人且持股覆盖比例≥90%为一致，75-89%轻微，50-74%重大，<50%阻断", "反洗钱名单筛查平台"],
]
write_table(ws2, 1, ["名单/指标", "口径", "数据来源"], list_rows,
            widths=[16, 96, 30], title=f"{ENTITY} · 附件02 名单与外部数据口径")
ws3 = wb.create_sheet("术语与证据口径")
term_rows = [
    ["客户主体", "申请成为{0}经销/分销/零售客户的企业法人主体，本批次共{1}家".format(ENTITY, TOTAL_CLIENTS)],
    ["三要件", "营业执照核验、企业信用核验、反洗钱核验；新客准入必须三要件全部核验"],
    ["执照剩余天数", "营业执照有效期至日期与核验截止日2026-11-20的天数差；<0为已过期"],
    ["核心材料", "营业执照影印件、征信授权书、UBO声明、开户许可四类准入必需材料"],
    ["受益所有人穿透", "沿股权结构穿透至自然人受益所有人，统计其合计持股覆盖比例"],
    ["准入决策", "综合等级一致→准入通过；轻微→有条件准入；重大→整改后复核；阻断→拒绝准入"],
]
write_table(ws3, 1, ["术语", "定义"], term_rows,
            widths=[20, 110], title=f"{ENTITY} · 附件02 术语与证据口径")
wb.save(os.path.join(ATT, "附件02_三要件核验规则基准.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 资质材料提取台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结构化提取明细"
rows = []
for c in clients:
    ev = c["evidence"]
    lic = ev["L"]; mat = ev["M"]; cr = ev["C"]; tx = ev["T"]; ub = ev["U"]; sc = ev["S"]
    expiry_date = REVIEW_DATE + timedelta(days=lic["expiry_days"])
    rows.append([
        c["client_id"], c["company_name"], c["region"], c["segment"],
        expiry_date, lic["expiry_days"], lic["scope_match"], lic["auth_status"],
        mat["core_missing"], mat["aux_missing"], mat["seal_valid"], mat["name_consistent"],
        cr["credit_score"], cr["judicial_cases"], cr["dishonest_debtor"],
        tx["tax_status"], tx["social_status"], tx["annual_report"],
        ub["ubo_pct"], ub["ubo_diff"],
        sc["sanctions"], sc["pep"], sc["watchlist"],
        c["submit_date"], c["confidence"],
    ])
write_table(ws, 1,
            ["客户编号", "客户名称", "销售大区", "客户类型", "执照有效期至", "执照剩余天数", "经营范围匹配", "真伪核验状态",
             "缺失核心材料数", "缺失辅助材料数", "签章状态", "主体信息一致性",
             "征信评分", "司法涉诉未结件数", "失信被执行标记",
             "税务状态", "社保状态", "年报状态",
             "受益所有人穿透比例%", "受益信息差异状态",
             "制裁名单命中", "PEP客户标记", "关注名单命中",
             "材料提交日期", "提取置信度"],
            rows,
            fmts={5: DATE_FMT, 6: INT_FMT, 9: INT_FMT, 10: INT_FMT, 13: INT_FMT, 14: INT_FMT,
                  19: INT_FMT, 24: DATE_FMT, 25: PCT6_FMT},
            widths=[12, 32, 10, 14, 12, 12, 12, 12, 12, 12, 10, 14, 10, 14, 12,
                    10, 10, 12, 14, 14, 10, 10, 10, 12, 12],
            title=f"{ENTITY} · 附件03 资质材料结构化提取台账（{TOTAL_CLIENTS}家）",
            notes=["口径：执照剩余天数以核验截止日2026-11-20为基准；分级规则见附件04，本表只提供证据字段，不给出核验结论。"])
ws2 = wb.create_sheet("材料原文摘录")
extract_rows = []
for c in clients:
    ev = c["evidence"]
    lic = ev["L"]; mat = ev["M"]; cr = ev["C"]; tx = ev["T"]; ub = ev["U"]; sc = ev["S"]
    text = (f"营业执照剩余{lic['expiry_days']}天，经营范围{lic['scope_match']}，真伪核验{lic['auth_status']}；"
            f"材料完整性：核心缺{mat['core_missing']}项、辅助缺{mat['aux_missing']}项、签章{mat['seal_valid']}、主体信息{mat['name_consistent']}；"
            f"信用：征信评分{cr['credit_score']}、涉诉{cr['judicial_cases']}件、失信{cr['dishonest_debtor']}；"
            f"税务：{tx['tax_status']}/{tx['social_status']}/{tx['annual_report']}；"
            f"受益：穿透{ub['ubo_pct']}%、差异{ub['ubo_diff']}；"
            f"筛查：制裁{sc['sanctions']}、PEP{sc['pep']}、关注{sc['watchlist']}。")
    extract_rows.append([f"EX-{c['idx']:03d}", c["client_id"], c["company_name"], text,
                         f"资质材料库/{c['client_id']}", "双人复核", c["confidence"]])
write_table(ws2, 1,
            ["摘录编号", "客户编号", "客户名称", "材料证据摘录", "来源位置", "提取复核", "提取置信度"], extract_rows,
            fmts={7: PCT6_FMT}, widths=[12, 12, 32, 150, 30, 10, 12],
            title=f"{ENTITY} · 附件03 资质材料原文摘录")
ws3 = wb.create_sheet("提取质量控制")
qc_rows = [
    ["提取客户数", len(clients), "家", "30家新申请客户主体全部完成结构化提取"],
    ["原文摘录数", len(extract_rows), "条", "每条提取记录对应一条材料证据摘录"],
    ["平均提取置信度", q6(sum(c["confidence"] for c in clients) / D(len(clients))), "比例", "逐条双人复核后的平均置信度"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            widths=[20, 14, 10, 80], title=f"{ENTITY} · 附件03 提取质量控制")
ws3.cell(row=4, column=2).number_format = INT_FMT
ws3.cell(row=5, column=2).number_format = INT_FMT
ws3.cell(row=6, column=2).number_format = PCT6_FMT
wb.save(os.path.join(ATT, "附件03_资质材料提取台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 分级判例与处置规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "六维分级规则"
rule_rows = [
    ["L-00", "执照有效性与经营范围", "一致", "剩余天数>90天；经营范围完全匹配；真伪核验通过", "无需整改"],
    ["L-01", "执照有效性与经营范围", "轻微", "剩余天数91天内但>30天；或经营范围部分匹配；或真伪存疑；剩余90天为恰压线", "7日内补充材料"],
    ["L-02", "执照有效性与经营范围", "重大", "剩余天数≤30天（30天为恰压线）；或剩余天数≤0边界情形按临期管理", "5日内整改并复核"],
    ["L-03", "执照有效性与经营范围", "阻断", "执照已过期（剩余天数<0）；经营范围不匹配；真伪核验异常", "1日内出具拒绝准入结论并归档"],
    ["M-00", "材料完整性与签章", "一致", "核心/辅助材料零缺失；签章有效；主体信息一致", "无需整改"],
    ["M-01", "材料完整性与签章", "轻微", "辅助材料缺1项（恰压线）；或主体信息不一致待核实", "7日内补充材料"],
    ["M-02", "材料完整性与签章", "重大", "缺失核心材料≥1项；或辅助材料缺≥2项（2项为恰压线）", "5日内整改并复核"],
    ["M-03", "材料完整性与签章", "阻断", "签章无效；或主体信息与登记重大矛盾", "1日内出具拒绝准入结论并归档"],
    ["C-00", "信用评级与司法涉诉", "一致", "征信评分≥80；司法涉诉未结0件；无失信被执行", "无需整改"],
    ["C-01", "信用评级与司法涉诉", "轻微", "评分60-79（60为恰压线）；或涉诉1-3件（3件为恰压线）", "7日内补充材料"],
    ["C-02", "信用评级与司法涉诉", "重大", "评分40-59（40为恰压线）；或涉诉4-5件", "5日内整改并复核"],
    ["C-03", "信用评级与司法涉诉", "阻断", "失信被执行标记=是；或评分<40；或涉诉≥6件（6件为恰压线）", "1日内出具拒绝准入结论并归档"],
    ["T-00", "税务社保与年报合规", "一致", "税务正常；社保正常；年报按时", "无需整改"],
    ["T-01", "税务社保与年报合规", "轻微", "税务轻微异常；或年报已补报", "7日内补充材料"],
    ["T-02", "税务社保与年报合规", "重大", "社保欠缴；或年报逾期未补", "5日内整改并复核"],
    ["T-03", "税务社保与年报合规", "阻断", "社保停保；税务严重异常；或年报连续两年逾期", "1日内出具拒绝准入结论并归档"],
    ["U-00", "受益所有人穿透", "一致", "穿透比例≥90%；受益信息一致", "无需整改"],
    ["U-01", "受益所有人穿透", "轻微", "穿透75-89%（75%为恰压线）；或差异待补说明", "7日内补充材料"],
    ["U-02", "受益所有人穿透", "重大", "穿透50-74%（50%为恰压线）", "5日内整改并复核"],
    ["U-03", "受益所有人穿透", "阻断", "穿透<50%；或受益信息重大差异未说明", "1日内出具拒绝准入结论并归档"],
    ["S-00", "名单与制裁筛查", "一致", "制裁/PEP/关注名单均未命中", "无需整改"],
    ["S-01", "名单与制裁筛查", "轻微", "关注名单命中", "7日内补充材料"],
    ["S-02", "名单与制裁筛查", "重大", "PEP客户标记=是，须强化尽调", "5日内整改并复核"],
    ["S-03", "名单与制裁筛查", "阻断", "制裁名单命中（OFAC/联合国/欧盟任一）", "1日内出具拒绝准入结论并归档"],
]
write_table(ws, 1, ["规则编号", "核验维度", "偏差等级", "分级口径", "处置动作"], rule_rows,
            widths=[10, 22, 10, 96, 30], title=f"{ENTITY} · 附件04 六维偏差分级规则",
            notes=["口径：六维分别定级，要件等级取所属两维最高严重度，综合等级取六维最高严重度；恰压线指取值等于分级边界的判例。"])
ws2 = wb.create_sheet("阻断判例矩阵")
block_rows = [
    ["BL-01", "营业执照已过期", "执照剩余天数<0", "丧失合法经营主体资格，合同签署与开票均无法成立", "拒绝准入并出具书面结论"],
    ["BL-02", "经营范围不匹配", "经营范围不包含母婴/快消分销", "超范围经营合作存在合规与履约双重风险", "拒绝准入或要求主体变更后重新申报"],
    ["BL-03", "签章无效或信息重大矛盾", "签章无效、主体信息与登记重大矛盾", "材料不可信，无法完成身份核验", "拒绝准入并移交合规复核"],
    ["CR-01", "失信被执行人", "失信被执行标记=是", "存在未履行生效法律文书债务记录", "拒绝准入并纳入高风险名单"],
    ["CR-02", "征信评分极低", "征信评分<40", "信用风险显著高于准入容忍度", "拒绝准入"],
    ["TX-01", "社保停保/税务严重异常", "社保停保、税务严重异常或年报连续两年逾期", "经营合规状态异常，涉税与用工风险高", "拒绝准入并移交合规复核"],
    ["UB-01", "受益所有人穿透不足", "穿透比例<50%或重大差异未说明", "无法穿透识别最终受益人，反洗钱核验无法完成", "拒绝准入"],
    ["SC-01", "制裁名单命中", "OFAC/联合国/欧盟制裁名单任一命中", "存在制裁合规风险，一票否决", "立即拒绝准入并冻结合作"],
]
write_table(ws2, 1, ["阻断编号", "阻断类型", "触发条件", "阻断原因", "处置路径"], block_rows,
            widths=[10, 22, 44, 56, 36], title=f"{ENTITY} · 附件04 阻断判例矩阵")
ws3 = wb.create_sheet("准入处置与复核SLA")
sla_rows = [
    ["一致", "准入通过", "无需整改", 0, 0, "直接进入签约与铺货流程"],
    ["轻微", "有条件准入", "7日内补充材料", 7, 2, "补件完成并复核通过后正式准入"],
    ["重大", "整改后复核", "5日内整改并复核", 5, 2, "整改完成并复核通过后方可准入"],
    ["阻断", "拒绝准入", "1日内出具拒绝准入结论并归档", 1, 1, "出具书面拒绝结论，归档并移交合规复核"],
]
write_table(ws3, 1, ["综合等级", "准入决策", "整改动作", "整改SLA天数", "复核SLA天数", "处置要求"], sla_rows,
            fmts={4: INT_FMT, 5: INT_FMT}, widths=[12, 14, 34, 14, 14, 52],
            title=f"{ENTITY} · 附件04 准入处置与复核SLA矩阵")
ws4 = wb.create_sheet("风险准备金与授信口径")
fin_rows = [
    ["首年预计采购额", "附件01批次总账「首年预计采购额万元」", "万元，2位小数", "经销/分销合同预估采购规模"],
    ["建议授信额度", "首年预计采购额 × 35%", "万元，2位小数", "ROUND_HALF_UP保留2位小数"],
    ["批准授信额度", "建议授信额度 × 决策系数：通过1.00/有条件0.60/整改0.40/拒绝0", "万元，2位小数", "拒绝准入不授予信用额度"],
    ["要件风险准备金", "首年预计采购额 × 要件等级费率：一致0.4%/轻微1.2%/重大3.0%/阻断6.0%", "万元，2位小数", "按要件分别计提，分项不得相互抵销"],
    ["准备金合计", "营业执照要件准备金+企业信用要件准备金+反洗钱要件准备金", "万元，2位小数", "三要件分项合计与总额勾稽差应为0"],
]
write_table(ws4, 1, ["测算项目", "计算口径", "单位与精度", "适用说明"], fin_rows,
            widths=[20, 84, 18, 56], title=f"{ENTITY} · 附件04 风险准备金与授信测算口径")
wb.save(os.path.join(ATT, "附件04_分级判例与处置规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 外部核验佐证与整改登记
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "外部核验回执"
rows = []
for r in receipts:
    c = next(x for x in clients if x["client_id"] == r["client_id"])
    rows.append([
        r["receipt_id"], r["client_id"], c["company_name"], r["req_name"], r["system"],
        r["receipt_date"], r["conclusion"], r["evidence_ref"],
    ])
write_table(ws, 1,
            ["回执编号", "客户编号", "客户名称", "要件名称", "核验系统", "回执日期", "核验结论", "佐证位置"],
            rows, fmts={6: DATE_FMT}, widths=[12, 12, 32, 14, 26, 12, 14, 26],
            title=f"{ENTITY} · 附件05 外部核验回执登记（{len(rows)}条）",
            notes=["口径：每家客户3要件各一条外部核验回执；核验结论为外部系统返回口径，要件分级按附件04规则复算。"])
ws2 = wb.create_sheet("整改登记")
rem_rows = []
for c in clients:
    rem_rows.append([
        c["client_id"], c["region"], c["reviewer"], c["fix_start"], c["correction_done"], c["review_done"],
        f"ZR26-{c['idx']:03d}", "准入整改流",
    ])
write_table(ws2, 1,
            ["客户编号", "销售大区", "复核人", "整改启动日", "整改完成日", "复核完成日", "整改任务编号", "系统来源"],
            rem_rows, fmts={4: DATE_FMT, 5: DATE_FMT, 6: DATE_FMT}, widths=[12, 10, 14, 12, 12, 12, 14, 14],
            title=f"{ENTITY} · 附件05 准入整改闭环登记",
            notes=["口径：空白日期表示截至闭环跟踪截止日尚未完成该节点；SLA天数由附件04按综合等级确定。"])
ws3 = wb.create_sheet("资质证据索引")
ev_rows = []
for c in clients:
    ev_rows.append([
        f"ZJ26-{c['idx']:03d}", c["client_id"], c["company_name"], c["segment"],
        f"资质材料库/{c['client_id']}", f"工商登记/{c['client_id']}", f"征信报告/{c['client_id']}",
        f"名单筛查/{c['client_id']}", c["confidence"],
    ])
write_table(ws3, 1,
            ["证据编号", "客户编号", "客户名称", "客户类型", "资质材料库位置", "工商登记索引", "征信报告索引", "名单筛查索引", "提取置信度"],
            ev_rows, fmts={9: PCT6_FMT}, widths=[12, 12, 32, 14, 28, 26, 24, 24, 12],
            title=f"{ENTITY} · 附件05 资质证据索引（{len(ev_rows)}条）")
wb.save(os.path.join(ATT, "附件05_外部核验佐证与整改登记.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：新客户主体资质核验报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "核验结论总览"
ws_detail = wb.create_sheet("客户主体核验明细")
ws_req = wb.create_sheet("三要件分级底稿")
ws_case = wb.create_sheet("边界与分级判例库")
ws_close = wb.create_sheet("准入决策与整改闭环")
ws_board = wb.create_sheet("要件与客群风险看板")
ws_report = wb.create_sheet("核验报告与后续动作")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + len(clients) - 1          # 33
REQ_FIRST = 4
REQ_LAST = REQ_FIRST + len(receipts) - 1           # 93

# ---- Sheet3 三要件分级底稿 ----
req_header = ["底稿编号", "客户编号", "客户名称", "要件名称", "维度一名称", "维度一等级",
              "维度二名称", "维度二等级", "要件等级", "要件准备金万元", "佐证位置"]
for ccol, h in enumerate(req_header, 1):
    put(ws_req, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_req.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 三要件分级底稿（{len(receipts)}行）").font = TITLE_FONT
ws_req.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(req_header))
REQ_LAYOUT = [
    ("A", "营业执照核验", "L", "M"),
    ("B", "企业信用核验", "C", "T"),
    ("C", "反洗钱核验", "U", "S"),
]
# 明细表列号（1-based）：N=14执照 S=19材料 W=23信用 AA=27税务 AD=30受益 AH=34筛查 G=7采购额
DETAIL_COL = {"L": 14, "M": 19, "C": 23, "T": 27, "U": 30, "S": 34}
for i, c in enumerate(clients):
    detail_row = DATA_FIRST + i
    for j, (req, req_name, d1, d2) in enumerate(REQ_LAYOUT):
        rr = REQ_FIRST + i * 3 + j
        # receipts 顺序与 clients×REQ_LAYOUT 一致
        rec = receipts[i * 3 + j]
        col1 = get_column_letter(DETAIL_COL[d1])
        col2 = get_column_letter(DETAIL_COL[d2])
        vals = [
            rec["receipt_id"], c["client_id"], c["company_name"], req_name,
            DIM_NAMES[d1], (f"='客户主体核验明细'!{col1}{detail_row}", c["dim_grade"][d1]),
            DIM_NAMES[d2], (f"='客户主体核验明细'!{col2}{detail_row}", c["dim_grade"][d2]),
            (f"=IF(OR(F{rr}=\"阻断\",H{rr}=\"阻断\"),\"阻断\",IF(OR(F{rr}=\"重大\",H{rr}=\"重大\"),\"重大\",IF(OR(F{rr}=\"轻微\",H{rr}=\"轻微\"),\"轻微\",\"一致\")))", c["req_grade"][req]),
            (f"=ROUND('客户主体核验明细'!$G${detail_row}*IF(I{rr}=\"阻断\",0.06,IF(I{rr}=\"重大\",0.03,IF(I{rr}=\"轻微\",0.012,0.004))),2)",
             {"A": c["prov_a"], "B": c["prov_b"], "C": c["prov_c"]}[req]),
            rec["evidence_ref"],
        ]
        for col, val in enumerate(vals, 1):
            fmt = NUM2_FMT if col == 10 else None
            put(ws_req, rr, col, val, fmt=fmt)
autowidth(ws_req, [12, 12, 32, 14, 22, 10, 22, 10, 10, 14, 26])
wrap_all(ws_req)

# ---- Sheet2 客户主体核验明细 ----
detail_header = [
    "客户编号", "客户名称", "销售大区", "客户类型", "申请日期", "材料提交日期",
    "首年预计采购额万元", "建议授信额度万元", "要件回执总数", "阻断要件命中数",
    "执照剩余天数", "经营范围匹配", "真伪核验状态", "执照核验等级",
    "缺失核心材料数", "缺失辅助材料数", "签章状态", "主体信息一致性", "材料核验等级",
    "征信评分", "司法涉诉未结件数", "失信被执行标记", "信用核验等级",
    "税务状态", "社保状态", "年报状态", "税务合规等级",
    "受益所有人穿透比例%", "受益信息差异状态", "受益所有人等级",
    "制裁名单命中", "PEP客户标记", "关注名单命中", "名单筛查等级",
    "要件A营业执照核验等级", "要件B企业信用核验等级", "要件C反洗钱核验等级",
    "偏差维度数", "最高严重度", "综合等级", "准入结论", "整改动作", "阻断标记",
    "整改启动日", "整改完成日", "复核完成日", "口径差异摘要",
    "要件A风险准备金万元", "要件B风险准备金万元", "要件C风险准备金万元",
    "准备金合计万元", "批准授信额度万元",
]
assert len(detail_header) == 52
for ccol, h in enumerate(detail_header, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 客户主体六维资质核验明细").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_header))
for i, c in enumerate(clients, DATA_FIRST):
    ev = c["evidence"]
    lic, mat, cr, tx, ub, sc = ev["L"], ev["M"], ev["C"], ev["T"], ev["U"], ev["S"]
    vals = [
        c["client_id"], c["company_name"], c["region"], c["segment"], c["apply_date"], c["submit_date"],
        c["purchase_wan"],
        (f"=ROUND(G{i}*0.35,2)", c["suggested_limit"]),
        (f"=COUNTIF('三要件分级底稿'!$B${REQ_FIRST}:$B${REQ_LAST},A{i})", 3),
        (f"=COUNTIFS('三要件分级底稿'!$B${REQ_FIRST}:$B${REQ_LAST},A{i},'三要件分级底稿'!$I${REQ_FIRST}:$I${REQ_LAST},\"阻断\")",
         sum(1 for r in ["A", "B", "C"] if c["req_grade"][r] == "阻断")),
        lic["expiry_days"], lic["scope_match"], lic["auth_status"],
        (f"=IF(OR(K{i}<0,L{i}=\"不匹配\",M{i}=\"异常\"),\"阻断\",IF(AND(K{i}>=0,K{i}<=30),\"重大\",IF(OR(AND(K{i}>30,K{i}<=90),L{i}=\"部分匹配\",M{i}=\"存疑\"),\"轻微\",\"一致\")))", c["dim_grade"]["L"]),
        mat["core_missing"], mat["aux_missing"], mat["seal_valid"], mat["name_consistent"],
        (f"=IF(OR(Q{i}=\"无效\",R{i}=\"重大矛盾\"),\"阻断\",IF(OR(O{i}>=1,P{i}>=2),\"重大\",IF(OR(P{i}=1,R{i}=\"不一致\"),\"轻微\",\"一致\")))", c["dim_grade"]["M"]),
        cr["credit_score"], cr["judicial_cases"], cr["dishonest_debtor"],
        (f"=IF(OR(V{i}=\"是\",T{i}<40,U{i}>=6),\"阻断\",IF(OR(AND(T{i}>=40,T{i}<=59),AND(U{i}>=4,U{i}<=5)),\"重大\",IF(OR(AND(T{i}>=60,T{i}<=79),AND(U{i}>=1,U{i}<=3)),\"轻微\",\"一致\")))", c["dim_grade"]["C"]),
        tx["tax_status"], tx["social_status"], tx["annual_report"],
        (f"=IF(OR(X{i}=\"严重异常\",Y{i}=\"停保\",Z{i}=\"连续两年逾期\"),\"阻断\",IF(OR(Y{i}=\"欠缴\",Z{i}=\"逾期未补\"),\"重大\",IF(OR(X{i}=\"轻微异常\",Z{i}=\"已补报\"),\"轻微\",\"一致\")))", c["dim_grade"]["T"]),
        ub["ubo_pct"], ub["ubo_diff"],
        (f"=IF(OR(AC{i}=\"重大差异未说明\",AB{i}<50),\"阻断\",IF(AB{i}<=74,\"重大\",IF(OR(AND(AB{i}>=75,AB{i}<=89),AC{i}=\"待补说明\"),\"轻微\",\"一致\")))", c["dim_grade"]["U"]),
        sc["sanctions"], sc["pep"], sc["watchlist"],
        (f"=IF(AE{i}=\"是\",\"阻断\",IF(AF{i}=\"是\",\"重大\",IF(AG{i}=\"是\",\"轻微\",\"一致\")))", c["dim_grade"]["S"]),
        (f"=IF(OR(N{i}=\"阻断\",S{i}=\"阻断\"),\"阻断\",IF(OR(N{i}=\"重大\",S{i}=\"重大\"),\"重大\",IF(OR(N{i}=\"轻微\",S{i}=\"轻微\"),\"轻微\",\"一致\")))", c["req_grade"]["A"]),
        (f"=IF(OR(W{i}=\"阻断\",AA{i}=\"阻断\"),\"阻断\",IF(OR(W{i}=\"重大\",AA{i}=\"重大\"),\"重大\",IF(OR(W{i}=\"轻微\",AA{i}=\"轻微\"),\"轻微\",\"一致\")))", c["req_grade"]["B"]),
        (f"=IF(OR(AD{i}=\"阻断\",AH{i}=\"阻断\"),\"阻断\",IF(OR(AD{i}=\"重大\",AH{i}=\"重大\"),\"重大\",IF(OR(AD{i}=\"轻微\",AH{i}=\"轻微\"),\"轻微\",\"一致\")))", c["req_grade"]["C"]),
        (f"=(N{i}<>\"一致\")+(S{i}<>\"一致\")+(W{i}<>\"一致\")+(AA{i}<>\"一致\")+(AD{i}<>\"一致\")+(AH{i}<>\"一致\")", c["deviation_count"]),
        (f"=IF(OR(N{i}=\"阻断\",S{i}=\"阻断\",W{i}=\"阻断\",AA{i}=\"阻断\",AD{i}=\"阻断\",AH{i}=\"阻断\"),3,IF(OR(N{i}=\"重大\",S{i}=\"重大\",W{i}=\"重大\",AA{i}=\"重大\",AD{i}=\"重大\",AH{i}=\"重大\"),2,IF(OR(N{i}=\"轻微\",S{i}=\"轻微\",W{i}=\"轻微\",AA{i}=\"轻微\",AD{i}=\"轻微\",AH{i}=\"轻微\"),1,0)))", c["max_severity"]),
        (f"=IF(AM{i}=3,\"阻断\",IF(AM{i}=2,\"重大\",IF(AM{i}=1,\"轻微\",\"一致\")))", c["overall_grade"]),
        (f"=IF(AN{i}=\"阻断\",\"拒绝准入\",IF(AN{i}=\"重大\",\"整改后复核\",IF(AN{i}=\"轻微\",\"有条件准入\",\"准入通过\")))", c["decision"]),
        (f"=IF(AN{i}=\"阻断\",\"1日内出具拒绝准入结论并归档\",IF(AN{i}=\"重大\",\"5日内整改并复核\",IF(AN{i}=\"轻微\",\"7日内补充材料\",\"无需整改\")))", c["remediation_action"]),
        (f"=IF(AN{i}=\"阻断\",\"是\",\"否\")", "是" if c["overall_grade"] == "阻断" else "否"),
        c["fix_start"], c["correction_done"], c["review_done"],
        c["issue_summary"],
        (f"=ROUND(G{i}*IF(AI{i}=\"阻断\",0.06,IF(AI{i}=\"重大\",0.03,IF(AI{i}=\"轻微\",0.012,0.004))),2)", c["prov_a"]),
        (f"=ROUND(G{i}*IF(AJ{i}=\"阻断\",0.06,IF(AJ{i}=\"重大\",0.03,IF(AJ{i}=\"轻微\",0.012,0.004))),2)", c["prov_b"]),
        (f"=ROUND(G{i}*IF(AK{i}=\"阻断\",0.06,IF(AK{i}=\"重大\",0.03,IF(AK{i}=\"轻微\",0.012,0.004))),2)", c["prov_c"]),
        (f"=ROUND(AV{i}+AW{i}+AX{i},2)", c["provision_total"]),
        (f"=ROUND(H{i}*IF(AN{i}=\"阻断\",0,IF(AN{i}=\"重大\",0.4,IF(AN{i}=\"轻微\",0.6,1))),2)", c["approved_limit"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {5, 6, 44, 45, 46}:
            fmt = DATE_FMT
        elif col in {7, 8, 48, 49, 50, 51, 52}:
            fmt = NUM2_FMT
        elif col in {11, 15, 16, 20, 21, 28, 38}:
            fmt = INT_FMT
        put(ws_detail, i, col, val, fmt=fmt)
autowidth(ws_detail, [12, 32, 10, 14, 12, 12, 14, 14, 10, 12, 12, 12, 12, 12, 12, 12, 10, 14, 12,
                      10, 12, 12, 12, 10, 10, 12, 12, 14, 14, 12, 10, 10, 10, 12, 14, 14, 14,
                      12, 10, 10, 12, 30, 14, 14, 14, 14, 14, 14, 16])
wrap_all(ws_detail)

# ---- Sheet5 准入决策与整改闭环 ----
close_header = ["客户编号", "客户名称", "销售大区", "要件A等级", "要件B等级", "要件C等级", "综合等级",
                "准入结论", "整改动作", "整改SLA天数", "整改启动日", "整改完成日", "复核完成日",
                "整改截止日", "整改状态", "复核SLA天数", "复核截止日", "闭环状态", "阻断标记", "责任复核人"]
for ccol, h in enumerate(close_header, 1):
    put(ws_close, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_close.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 准入决策整改闭环与复核SLA").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(close_header))
for i, c in enumerate(clients, DATA_FIRST):
    due_cache = "不适用" if c["correction_due"] is None else excel_serial(c["correction_due"])
    review_due_cache = c["review_due"]
    if isinstance(review_due_cache, date):
        review_due_cache = excel_serial(review_due_cache)
    vals = [
        c["client_id"], c["company_name"], c["region"],
        (f"='客户主体核验明细'!AI{i}", c["req_grade"]["A"]),
        (f"='客户主体核验明细'!AJ{i}", c["req_grade"]["B"]),
        (f"='客户主体核验明细'!AK{i}", c["req_grade"]["C"]),
        (f"='客户主体核验明细'!AN{i}", c["overall_grade"]),
        (f"='客户主体核验明细'!AO{i}", c["decision"]),
        (f"='客户主体核验明细'!AP{i}", c["remediation_action"]),
        (f"=IF(G{i}=\"一致\",0,IF(G{i}=\"轻微\",7,IF(G{i}=\"重大\",5,1)))", CORRECTION_SLA[c["max_severity"]] if c["max_severity"] else 0),
        c["fix_start"], c["correction_done"], c["review_done"],
        (f"=IF(G{i}=\"一致\",\"不适用\",K{i}+J{i})", due_cache),
        (f"=IF(G{i}=\"一致\",\"无需整改\",IF(L{i}=\"\",IF(DATE(2026,12,5)>N{i},\"整改逾期\",\"整改中\"),IF(L{i}>N{i},\"整改逾期完成\",\"整改完成\")))", c["correction_status"]),
        (f"=IF(G{i}=\"一致\",0,IF(G{i}=\"轻微\",2,IF(G{i}=\"重大\",2,1)))", REVIEW_SLA[c["max_severity"]] if c["max_severity"] else 0),
        (f"=IF(G{i}=\"一致\",\"不适用\",IF(L{i}=\"\",\"待整改\",L{i}+P{i}))", review_due_cache),
        (f"=IF(G{i}=\"一致\",\"无需闭环\",IF(L{i}=\"\",O{i},IF(M{i}=\"\",IF(DATE(2026,12,5)>Q{i},\"复核逾期\",\"待复核\"),\"闭环\")))", c["closure_status"]),
        (f"=IF(G{i}=\"阻断\",\"是\",\"否\")", "是" if c["overall_grade"] == "阻断" else "否"),
        c["reviewer"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {11, 12, 13, 14, 17}:
            fmt = DATE_FMT
        elif col in {10, 16}:
            fmt = INT_FMT
        put(ws_close, i, col, val, fmt=fmt)
autowidth(ws_close, [12, 32, 10, 12, 12, 12, 10, 12, 30, 12, 12, 12, 12, 12, 12, 12, 12, 12, 10, 12])
wrap_all(ws_close)

# ---- Sheet6 要件与客群风险看板 ----
board_header = ["要件名称", "核验客户数", "一致", "轻微", "重大", "阻断", "要件准备金合计万元", "要件阻断率"]
for ccol, h in enumerate(board_header, 1):
    put(ws_board, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_board.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 三要件风险看板").font = TITLE_FONT
ws_board.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(board_header))
# 底稿列：A底稿编号 B客户编号 C客户名称 D要件名称 E维度一 F维度一等级 G维度二 H维度二等级 I要件等级 J准备金 K佐证
for ridx, req in enumerate(["A", "B", "C"], DATA_FIRST):
    req_name = REQ_NAMES[req]
    rc = req_counts[req_name]
    prov_sum = sum(c["prov_" + req.lower()] for c in clients)
    vals = [
        req_name,
        (f"=COUNTIF('三要件分级底稿'!$D${REQ_FIRST}:$D${REQ_LAST},A{ridx})", TOTAL_CLIENTS),
        (f"=COUNTIFS('三要件分级底稿'!$D${REQ_FIRST}:$D${REQ_LAST},A{ridx},'三要件分级底稿'!$I${REQ_FIRST}:$I${REQ_LAST},\"一致\")", rc["一致"]),
        (f"=COUNTIFS('三要件分级底稿'!$D${REQ_FIRST}:$D${REQ_LAST},A{ridx},'三要件分级底稿'!$I${REQ_FIRST}:$I${REQ_LAST},\"轻微\")", rc["轻微"]),
        (f"=COUNTIFS('三要件分级底稿'!$D${REQ_FIRST}:$D${REQ_LAST},A{ridx},'三要件分级底稿'!$I${REQ_FIRST}:$I${REQ_LAST},\"重大\")", rc["重大"]),
        (f"=COUNTIFS('三要件分级底稿'!$D${REQ_FIRST}:$D${REQ_LAST},A{ridx},'三要件分级底稿'!$I${REQ_FIRST}:$I${REQ_LAST},\"阻断\")", rc["阻断"]),
        (f"=SUMIFS('三要件分级底稿'!$J${REQ_FIRST}:$J${REQ_LAST},'三要件分级底稿'!$D${REQ_FIRST}:$D${REQ_LAST},A{ridx})", prov_sum),
        (f"=ROUND(F{ridx}/B{ridx},6)", pct6_ratio(rc["阻断"], TOTAL_CLIENTS)),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {2, 3, 4, 5, 6} else NUM2_FMT if col == 7 else PCT6_FMT if col == 8 else None
        put(ws_board, ridx, col, val, fmt=fmt)
req_total_row = DATA_FIRST + 3
req_total_vals = [
    "合计",
    (f"=SUM(B{DATA_FIRST}:B{req_total_row - 1})", TOTAL_CLIENTS * 3),
    (f"=SUM(C{DATA_FIRST}:C{req_total_row - 1})", sum(req_counts[r]["一致"] for r in REQ_NAMES.values())),
    (f"=SUM(D{DATA_FIRST}:D{req_total_row - 1})", sum(req_counts[r]["轻微"] for r in REQ_NAMES.values())),
    (f"=SUM(E{DATA_FIRST}:E{req_total_row - 1})", sum(req_counts[r]["重大"] for r in REQ_NAMES.values())),
    (f"=SUM(F{DATA_FIRST}:F{req_total_row - 1})", sum(req_counts[r]["阻断"] for r in REQ_NAMES.values())),
    (f"=SUM(G{DATA_FIRST}:G{req_total_row - 1})", financial_totals["total"]),
    (f"=ROUND(F{req_total_row}/B{req_total_row},6)", pct6_ratio(sum(req_counts[r]["阻断"] for r in REQ_NAMES.values()), TOTAL_CLIENTS * 3)),
]
for col, val in enumerate(req_total_vals, 1):
    fmt = INT_FMT if col in {2, 3, 4, 5, 6} else NUM2_FMT if col == 7 else PCT6_FMT if col == 8 else None
    put(ws_board, req_total_row, col, val, fmt=fmt, bold=True)

# 客群看板
seg_header_row = req_total_row + 2
seg_header = ["客户类型", "客户数", "一致", "轻微", "重大", "阻断", "批准授信合计万元", "准备金合计万元", "阻断率"]
for ccol, h in enumerate(seg_header, 1):
    put(ws_board, seg_header_row, ccol, h, bold=True, fill=HDR_FILL)
for ridx, seg in enumerate(SEGMENTS, seg_header_row + 1):
    subset = [c for c in clients if c["segment"] == seg]
    sc = Counter(c["overall_grade"] for c in subset)
    seg_prov = sum(c["provision_total"] for c in subset)
    seg_approved = sum(c["approved_limit"] for c in subset)
    vals = [
        seg,
        (f"=COUNTIF('客户主体核验明细'!$D${DATA_FIRST}:$D${DATA_LAST},A{ridx})", len(subset)),
        (f"=COUNTIFS('客户主体核验明细'!$D${DATA_FIRST}:$D${DATA_LAST},A{ridx},'客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"一致\")", sc["一致"]),
        (f"=COUNTIFS('客户主体核验明细'!$D${DATA_FIRST}:$D${DATA_LAST},A{ridx},'客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"轻微\")", sc["轻微"]),
        (f"=COUNTIFS('客户主体核验明细'!$D${DATA_FIRST}:$D${DATA_LAST},A{ridx},'客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"重大\")", sc["重大"]),
        (f"=COUNTIFS('客户主体核验明细'!$D${DATA_FIRST}:$D${DATA_LAST},A{ridx},'客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"阻断\")", sc["阻断"]),
        (f"=SUMIFS('客户主体核验明细'!$AZ${DATA_FIRST}:$AZ${DATA_LAST},'客户主体核验明细'!$D${DATA_FIRST}:$D${DATA_LAST},A{ridx})", seg_approved),
        (f"=SUMIFS('客户主体核验明细'!$AY${DATA_FIRST}:$AY${DATA_LAST},'客户主体核验明细'!$D${DATA_FIRST}:$D${DATA_LAST},A{ridx})", seg_prov),
        (f"=ROUND(F{ridx}/B{ridx},6)", pct6_ratio(sc["阻断"], len(subset))),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {2, 3, 4, 5, 6} else NUM2_FMT if col in {7, 8} else PCT6_FMT if col == 9 else None
        put(ws_board, ridx, col, val, fmt=fmt)
seg_total_row = seg_header_row + 1 + len(SEGMENTS)
seg_total_vals = [
    "合计",
    (f"=SUM(B{seg_header_row + 1}:B{seg_total_row - 1})", TOTAL_CLIENTS),
    (f"=SUM(C{seg_header_row + 1}:C{seg_total_row - 1})", overall_counts["一致"]),
    (f"=SUM(D{seg_header_row + 1}:D{seg_total_row - 1})", overall_counts["轻微"]),
    (f"=SUM(E{seg_header_row + 1}:E{seg_total_row - 1})", overall_counts["重大"]),
    (f"=SUM(F{seg_header_row + 1}:F{seg_total_row - 1})", overall_counts["阻断"]),
    (f"=SUM(G{seg_header_row + 1}:G{seg_total_row - 1})", financial_totals["approved"]),
    (f"=SUM(H{seg_header_row + 1}:H{seg_total_row - 1})", financial_totals["total"]),
    (f"=ROUND(F{seg_total_row}/B{seg_total_row},6)", pct6_ratio(overall_counts["阻断"], TOTAL_CLIENTS)),
]
for col, val in enumerate(seg_total_vals, 1):
    fmt = INT_FMT if col in {2, 3, 4, 5, 6} else NUM2_FMT if col in {7, 8} else PCT6_FMT if col == 9 else None
    put(ws_board, seg_total_row, col, val, fmt=fmt, bold=True)
autowidth(ws_board, [18, 12, 10, 10, 10, 10, 16, 16, 10])
wrap_all(ws_board)

# ---- Sheet4 边界与分级判例库 ----
case_header = ["判例编号", "客户编号", "判例类型", "综合等级", "触发维度", "核验基准", "客户证据", "偏差量化", "规则编号", "处置要点"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界与分级判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))


def case_refs(c):
    refs = []
    mapping = {"L": "L", "M": "M", "C": "C", "T": "T", "U": "U", "S": "S"}
    sev_map = {0: "00", 1: "01", 2: "02", 3: "03"}
    for d in DIM_KEYS:
        sev = c["dim_severity"][d]
        if sev > 0:
            refs.append(f"{mapping[d]}-{sev_map[sev]}")
    return "、".join(refs) if refs else "L/M/C/T/U/S-00"


def benchmark_text(c):
    return ("执照剩余>90天/范围完全匹配/真伪通过；材料零缺失/签章有效/信息一致；"
            "征信≥80/涉诉0/无失信；税务社保正常/年报按时；穿透≥90%/差异一致；名单全未命中")


def evidence_text(c):
    ev = c["evidence"]
    parts = []
    if c["dim_severity"]["L"]:
        parts.append(f"执照剩余{ev['L']['expiry_days']}天/{ev['L']['scope_match']}/{ev['L']['auth_status']}")
    if c["dim_severity"]["M"]:
        parts.append(f"材料核心缺{ev['M']['core_missing']}/辅助缺{ev['M']['aux_missing']}/{ev['M']['seal_valid']}/{ev['M']['name_consistent']}")
    if c["dim_severity"]["C"]:
        parts.append(f"征信{ev['C']['credit_score']}/涉诉{ev['C']['judicial_cases']}件/失信{ev['C']['dishonest_debtor']}")
    if c["dim_severity"]["T"]:
        parts.append(f"税务{ev['T']['tax_status']}/社保{ev['T']['social_status']}/年报{ev['T']['annual_report']}")
    if c["dim_severity"]["U"]:
        parts.append(f"穿透{ev['U']['ubo_pct']}%/{ev['U']['ubo_diff']}")
    if c["dim_severity"]["S"]:
        parts.append(f"制裁{ev['S']['sanctions']}/PEP{ev['S']['pep']}/关注{ev['S']['watchlist']}")
    return "；".join(parts) if parts else "六维证据均合规"


def quant_text(c):
    parts = []
    ev = c["evidence"]
    if c["dim_severity"]["L"]:
        parts.append(f"执照剩余{ev['L']['expiry_days']}天")
    if c["dim_severity"]["M"]:
        parts.append(f"材料缺核心{ev['M']['core_missing']}项/辅助{ev['M']['aux_missing']}项")
    if c["dim_severity"]["C"]:
        parts.append(f"征信{ev['C']['credit_score']}分/涉诉{ev['C']['judicial_cases']}件")
    if c["dim_severity"]["T"]:
        parts.append(f"税务{ev['T']['tax_status']}/社保{ev['T']['social_status']}")
    if c["dim_severity"]["U"]:
        parts.append(f"穿透{ev['U']['ubo_pct']}%")
    if c["dim_severity"]["S"]:
        parts.append("名单命中" if c["dim_severity"]["S"] == 3 else ("PEP命中" if c["dim_severity"]["S"] == 2 else "关注命中"))
    return "；".join(parts) if parts else "偏差0"


def trigger_dims(c):
    names = []
    for d in DIM_KEYS:
        if c["dim_severity"][d] != 0:
            names.append(DIM_NAMES[d])
    return "、".join(names) if names else "无"


case_indices = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 21]
case_type_by_idx = {
    1: "阻断判例：营业执照已过期", 2: "阻断判例：失信被执行+社保停保+PEP", 3: "阻断判例：签章无效+受益穿透45%",
    4: "阻断判例：制裁名单命中", 5: "恰压线判例：执照剩余30天重大", 6: "恰压线判例：辅助材料缺2+穿透50%重大",
    7: "恰压线判例：征信评分40重大", 8: "重大判例：社保欠缴", 9: "重大判例：受益穿透70%",
    10: "重大判例：PEP客户强化尽调", 11: "重大判例：核心材料缺失+年报逾期未补",
    12: "恰压线判例：执照剩余90天+征信60轻微", 13: "恰压线判例：辅助材料缺1轻微",
    14: "恰压线判例：征信78+涉诉3轻微+关注名单", 15: "恰压线判例：穿透75%+税务轻微异常",
    16: "轻微判例：主体信息不一致+穿透80%待补说明", 17: "轻微判例：关注名单命中",
    18: "轻微判例：真伪存疑+征信75", 21: "一致对照判例",
}
case_rows = []
for seqno, idx in enumerate(case_indices, 1):
    c = clients[idx - 1]
    if c["overall_grade"] == "阻断":
        point = "1日内出具拒绝准入结论并归档，移交合规复核"
    elif c["overall_grade"] == "重大":
        point = "5日内整改并复核，复核通过后方可准入"
    elif c["overall_grade"] == "轻微":
        point = "7日内补充材料，复核通过后正式准入"
    else:
        point = "六维要件一致，可作为正确基准判例"
    case_rows.append([f"CASE-{seqno:02d}", c["client_id"], case_type_by_idx[idx], c["overall_grade"],
                      trigger_dims(c), benchmark_text(c), evidence_text(c), quant_text(c),
                      case_refs(c), point])
for ri, row in enumerate(case_rows, DATA_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [12, 12, 40, 10, 30, 80, 80, 40, 20, 44])
wrap_all(ws_case)

# ---- Sheet1 核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 客户主体资质核验结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
countifs_closure = sum(overall_counts.values())
blocking_req_total = sum(blocking_req_hits.values())
summary_rows = [
    ("核验客户总数", (f"=COUNTA('客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST})", len(clients)), "家", "本批次新申请客户主体"),
    ("准入通过", (f"=COUNTIF('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"一致\")", overall_counts["一致"]), "家", "综合等级一致"),
    ("有条件准入", (f"=COUNTIF('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"轻微\")", overall_counts["轻微"]), "家", "综合等级轻微"),
    ("整改后复核", (f"=COUNTIF('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"重大\")", overall_counts["重大"]), "家", "综合等级重大"),
    ("拒绝准入", (f"=COUNTIF('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"阻断\")", overall_counts["阻断"]), "家", "综合等级阻断"),
    ("分级计数闭合", ("=IF(B4=B5+B6+B7+B8,\"闭合\",\"不闭合\")", "闭合"), "校验", "客户总数=一致+轻微+重大+阻断"),
    ("执照有效性偏差", (f"=COUNTIF('客户主体核验明细'!$N${DATA_FIRST}:$N${DATA_LAST},\"<>一致\")", hit_counts["L"]), "家", "执照维度非一致"),
    ("材料完整性偏差", (f"=COUNTIF('客户主体核验明细'!$S${DATA_FIRST}:$S${DATA_LAST},\"<>一致\")", hit_counts["M"]), "家", "材料维度非一致"),
    ("信用评级司法偏差", (f"=COUNTIF('客户主体核验明细'!$W${DATA_FIRST}:$W${DATA_LAST},\"<>一致\")", hit_counts["C"]), "家", "信用维度非一致"),
    ("税务社保年报偏差", (f"=COUNTIF('客户主体核验明细'!$AA${DATA_FIRST}:$AA${DATA_LAST},\"<>一致\")", hit_counts["T"]), "家", "税务维度非一致"),
    ("受益所有人偏差", (f"=COUNTIF('客户主体核验明细'!$AD${DATA_FIRST}:$AD${DATA_LAST},\"<>一致\")", hit_counts["U"]), "家", "受益维度非一致"),
    ("名单筛查偏差", (f"=COUNTIF('客户主体核验明细'!$AH${DATA_FIRST}:$AH${DATA_LAST},\"<>一致\")", hit_counts["S"]), "家", "筛查维度非一致"),
    ("六维偏差项次合计", (f"=SUM('客户主体核验明细'!$AL${DATA_FIRST}:$AL${DATA_LAST})", dimension_hit_items), "项", "同一客户可多维命中"),
    ("多维偏差客户", (f"=COUNTIF('客户主体核验明细'!$AL${DATA_FIRST}:$AL${DATA_LAST},\">1\")", multi_dim_items), "家", "偏差维度数大于1的客户"),
    ("阻断判例", (f"=COUNTIF('客户主体核验明细'!$AQ${DATA_FIRST}:$AQ${DATA_LAST},\"是\")", overall_counts["阻断"]), "家", "综合阻断客户数"),
    ("阻断维度命中", (f"=COUNTIF('客户主体核验明细'!$N${DATA_FIRST}:$N${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$S${DATA_FIRST}:$S${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$W${DATA_FIRST}:$W${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$AA${DATA_FIRST}:$AA${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$AD${DATA_FIRST}:$AD${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$AH${DATA_FIRST}:$AH${DATA_LAST},\"阻断\")", sum(blocking_dim_hits.values())), "件", "六维阻断命中合计；同一客户可多维命中"),
    ("要件回执总数", (f"=COUNTIF('三要件分级底稿'!$B${REQ_FIRST}:$B${REQ_LAST},\"<>\")", len(receipts)), "条", "客户×要件回执行数，应为90"),
    ("要件阻断命中", (f"=COUNTIF('三要件分级底稿'!$I${REQ_FIRST}:$I${REQ_LAST},\"阻断\")", blocking_req_total), "件", "要件级阻断命中合计"),
    ("闭环客户", (f"=COUNTIF('准入决策与整改闭环'!$R${DATA_FIRST}:$R${DATA_LAST},\"闭环\")", closure_counts["闭环"]), "家", "整改完成且复核完成"),
    ("整改逾期客户", (f"=COUNTIF('准入决策与整改闭环'!$O${DATA_FIRST}:$O${DATA_LAST},\"整改逾期\")+COUNTIF('准入决策与整改闭环'!$O${DATA_FIRST}:$O${DATA_LAST},\"整改逾期完成\")", rectification_overdue_count), "家", "含未完成已逾期和逾期完成"),
    ("复核逾期客户", (f"=COUNTIF('准入决策与整改闭环'!$R${DATA_FIRST}:$R${DATA_LAST},\"复核逾期\")", review_overdue_count), "家", "整改完成后复核SLA逾期"),
    ("首年采购规模合计", (f"=SUM('客户主体核验明细'!$G${DATA_FIRST}:$G${DATA_LAST})", financial_totals["purchase"]), "万元", "30家客户首年预计采购额合计"),
    ("建议授信额度合计", (f"=SUM('客户主体核验明细'!$H${DATA_FIRST}:$H${DATA_LAST})", financial_totals["suggested"]), "万元", "采购额×35%"),
    ("批准授信额度合计", (f"=SUM('客户主体核验明细'!$AZ${DATA_FIRST}:$AZ${DATA_LAST})", financial_totals["approved"]), "万元", "按准入决策系数折算"),
    ("营业执照要件准备金", (f"=SUM('客户主体核验明细'!$AV${DATA_FIRST}:$AV${DATA_LAST})", financial_totals["prov_a"]), "万元", "要件A风险准备金"),
    ("企业信用要件准备金", (f"=SUM('客户主体核验明细'!$AW${DATA_FIRST}:$AW${DATA_LAST})", financial_totals["prov_b"]), "万元", "要件B风险准备金"),
    ("反洗钱要件准备金", (f"=SUM('客户主体核验明细'!$AX${DATA_FIRST}:$AX${DATA_LAST})", financial_totals["prov_c"]), "万元", "要件C风险准备金"),
    ("准备金合计", (f"=SUM('客户主体核验明细'!$AY${DATA_FIRST}:$AY${DATA_LAST})", financial_totals["total"]), "万元", "三要件准备金合计"),
    ("金额分项闭合", ("=IF(B31=B28+B29+B30,\"闭合\",\"不闭合\")", "闭合"), "校验", "准备金合计=要件A+B+C"),
    ("金额勾稽差", ("=B31-SUM(B28:B30)", Decimal("0.00")), "万元", "应为0.00"),
    ("平均每家准备金", ("=ROUND(B31/B4,2)", q2(financial_totals["total"] / D(len(clients)))), "万元", "准备金合计/核验客户总数"),
    ("通过率", ("=ROUND(B5/B4,6)", pct6_ratio(overall_counts["一致"], len(clients))), "比例", "准入通过客户/核验客户总数"),
    ("有条件准入率", ("=ROUND(B6/B4,6)", pct6_ratio(overall_counts["轻微"], len(clients))), "比例", "轻微客户/核验客户总数"),
    ("整改复核率", ("=ROUND(B7/B4,6)", pct6_ratio(overall_counts["重大"], len(clients))), "比例", "重大客户/核验客户总数"),
    ("拒绝准入率", ("=ROUND(B8/B4,6)", pct6_ratio(overall_counts["阻断"], len(clients))), "比例", "阻断客户/核验客户总数"),
    ("COUNTIFS计数复核差", (f"=B4-COUNTIFS('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"一致\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"轻微\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"重大\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"阻断\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")", len(clients) - countifs_closure), "家", "COUNTIFS逐项复算，应为0"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {25, 26, 27, 28, 29, 30, 31, 33, 34}:
                fmt = NUM2_FMT
            elif ri in {35, 36, 37, 38}:
                fmt = PCT6_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 18, 10, 92])
wrap_all(ws)

# ---- Sheet7 核验报告与后续动作 ----
fmt_money = lambda x: f"{q2(x):.2f}"
report_rows = [
    ["批次结论", f"{BATCH}批次共{len(clients)}家新申请客户主体：准入通过{overall_counts['一致']}家、有条件准入{overall_counts['轻微']}家、整改后复核{overall_counts['重大']}家、拒绝准入{overall_counts['阻断']}家；分级计数闭合。", "核验结论总览"],
    ["营业执照要件", f"要件A偏差{req_hit_counts['A']}家：轻微{req_counts['营业执照核验']['轻微']}家、重大{req_counts['营业执照核验']['重大']}家、阻断{req_counts['营业执照核验']['阻断']}家；执照剩余30/90天恰压线判例已入库。", "三要件分级底稿"],
    ["企业信用要件", f"要件B偏差{req_hit_counts['B']}家：轻微{req_counts['企业信用核验']['轻微']}家、重大{req_counts['企业信用核验']['重大']}家、阻断{req_counts['企业信用核验']['阻断']}家；失信被执行与社保停保一票阻断。", "边界与分级判例库"],
    ["反洗钱要件", f"要件C偏差{req_hit_counts['C']}家：轻微{req_counts['反洗钱核验']['轻微']}家、重大{req_counts['反洗钱核验']['重大']}家、阻断{req_counts['反洗钱核验']['阻断']}家；制裁名单命中立即拒绝准入。", "三要件分级底稿"],
    ["六维偏差", f"六维偏差项次合计{dimension_hit_items}项，多维偏差客户{multi_dim_items}家；阻断维度命中：执照{blocking_dim_hits['L']}件、材料{blocking_dim_hits['M']}件、信用{blocking_dim_hits['C']}件、税务{blocking_dim_hits['T']}件、受益{blocking_dim_hits['U']}件、筛查{blocking_dim_hits['S']}件。", "客户主体核验明细"],
    ["准入决策", f"批准授信额度合计{fmt_money(financial_totals['approved'])}万元，拒绝准入{overall_counts['阻断']}家不授予额度；有条件准入须7日内补件，整改后复核须5日内整改。", "客户主体核验明细AZ列"],
    ["整改闭环", f"截至{TRACK_DATE.isoformat()}，闭环{closure_counts['闭环']}家，整改逾期{rectification_overdue_count}家，复核逾期{review_overdue_count}家；阻断客户须1日内出具拒绝结论并归档。", "准入决策与整改闭环"],
    ["风险准备金", f"三要件风险准备金合计{fmt_money(financial_totals['total'])}万元，其中营业执照{fmt_money(financial_totals['prov_a'])}万元、企业信用{fmt_money(financial_totals['prov_b'])}万元、反洗钱{fmt_money(financial_totals['prov_c'])}万元；金额勾稽差0.00。", "核验结论总览"],
    ["后续动作", "拒绝准入客户出具书面结论并归档；有条件准入客户进入每日补件催办；整改后复核客户复核通过前不得签约；制裁命中客户移交合规专项复核。", "准入决策与整改闭环"],
    ["前置治理", "把执照剩余≤30天、核心材料缺失、征信<60、社保欠缴/停保、穿透<75%、制裁/PEP命中写入准入系统前置拦截；新客材料提交时自动触发六维预检。", "边界与分级判例库"],
]
write_table(ws_report, 1,
            ["核验主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 124, 38],
            title=f"{ENTITY} · {BATCH} 客户主体资质核验报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}资质核验与合规风控联合组；证据截止{REVIEW_DATE.isoformat()}，闭环跟踪截止{TRACK_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH}客户主体资质核验报告.xlsx"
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
    wsd = wbv["客户主体核验明细"]
    wsr = wbv["三要件分级底稿"]
    wsc = wbv["准入决策与整改闭环"]
    wss = wbv["核验结论总览"]
    by_id = {c["client_id"]: c for c in clients}
    rec_by_id = {}
    for r in receipts:
        rec_by_id[(r["client_id"], r["req"])] = r

    for r in range(REQ_FIRST, REQ_LAST + 1):
        rid = wsr.cell(r, 1).value
        rec = next(x for x in receipts if x["receipt_id"] == rid)
        cid = wsr.cell(r, 2).value
        req_pos = (r - REQ_FIRST) % 3
        req = ["A", "B", "C"][req_pos]
        c = by_id[cid]
        if wsr.cell(r, 6).value != c["dim_grade"][REQ_DIMS[req][0]]:
            errors.append(f"{rid} 维度一等级缓存错误")
        if wsr.cell(r, 8).value != c["dim_grade"][REQ_DIMS[req][1]]:
            errors.append(f"{rid} 维度二等级缓存错误")
        if wsr.cell(r, 9).value != c["req_grade"][req]:
            errors.append(f"{rid} 要件等级缓存错误")
        prov_col = {"A": 48, "B": 49, "C": 50}[req]  # 明细 AV/AW/AX 列号 48/49/50
        detail_row = DATA_FIRST + c["idx"] - 1
        prov = {"A": c["prov_a"], "B": c["prov_b"], "C": c["prov_c"]}[req]
        if q2(D(wsr.cell(r, 10).value)) != prov:
            errors.append(f"{rid} 要件准备金复算错误")
        # 要件准备金应等于明细对应要件准备金列
        if q2(D(wsr.cell(r, 10).value)) != q2(D(wsd.cell(detail_row, prov_col).value)):
            errors.append(f"{rid} 要件准备金与明细列不一致")

    for r in range(DATA_FIRST, DATA_LAST + 1):
        cid = wsd.cell(r, 1).value
        c = by_id[cid]
        ev = c["evidence"]
        # 六维等级复算
        if wsd.cell(r, 14).value != c["dim_grade"]["L"]:
            errors.append(f"{cid} 执照等级缓存错误")
        if wsd.cell(r, 19).value != c["dim_grade"]["M"]:
            errors.append(f"{cid} 材料等级缓存错误")
        if wsd.cell(r, 23).value != c["dim_grade"]["C"]:
            errors.append(f"{cid} 信用等级缓存错误")
        if wsd.cell(r, 27).value != c["dim_grade"]["T"]:
            errors.append(f"{cid} 税务等级缓存错误")
        if wsd.cell(r, 30).value != c["dim_grade"]["U"]:
            errors.append(f"{cid} 受益等级缓存错误")
        if wsd.cell(r, 34).value != c["dim_grade"]["S"]:
            errors.append(f"{cid} 筛查等级缓存错误")
        grade_values = [wsd.cell(r, col).value for col in (14, 19, 23, 27, 30, 34)]
        severity_values = [GRADE_TO_SEVERITY[g] for g in grade_values]
        if int(wsd.cell(r, 38).value) != sum(1 for g in grade_values if g != "一致"):
            errors.append(f"{cid} 偏差维度数缓存错误")
        if int(wsd.cell(r, 39).value) != max(severity_values):
            errors.append(f"{cid} 最高严重度缓存错误")
        if wsd.cell(r, 40).value != SEVERITY_TO_GRADE[max(severity_values)]:
            errors.append(f"{cid} 综合等级缓存错误")
        if wsd.cell(r, 41).value != DECISIONS[max(severity_values)]:
            errors.append(f"{cid} 准入结论缓存错误")
        if int(wsd.cell(r, 9).value) != 3:
            errors.append(f"{cid} 要件回执总数错误")
        # 金额复算
        purchase = D(wsd.cell(r, 7).value)
        suggested = q2(D(wsd.cell(r, 8).value))
        if suggested != q2(purchase * CREDIT_RATIO):
            errors.append(f"{cid} 建议授信复算错误")
        req_grades = [wsd.cell(r, col).value for col in (35, 36, 37)]
        expected_provs = [
            q2(purchase * REQ_RATES[GRADE_TO_SEVERITY[req_grades[0]]]),
            q2(purchase * REQ_RATES[GRADE_TO_SEVERITY[req_grades[1]]]),
            q2(purchase * REQ_RATES[GRADE_TO_SEVERITY[req_grades[2]]]),
        ]
        for col, exp in zip((48, 49, 50), expected_provs):
            if q2(D(wsd.cell(r, col).value)) != exp:
                errors.append(f"{cid} 要件准备金列{col}复算错误")
        if q2(D(wsd.cell(r, 51).value)) != q2(expected_provs[0] + expected_provs[1] + expected_provs[2]):
            errors.append(f"{cid} 准备金合计复算错误")
        expected_approved = q2(suggested * DECISION_MULT[max(severity_values)])
        if q2(D(wsd.cell(r, 52).value)) != expected_approved:
            errors.append(f"{cid} 批准授信复算错误")

        # 闭环表
        if wsc.cell(r, 7).value != c["overall_grade"]:
            errors.append(f"{cid} 闭环表综合等级错误")
        if wsc.cell(r, 10).value != (0 if c["max_severity"] == 0 else CORRECTION_SLA[c["max_severity"]]):
            errors.append(f"{cid} 整改SLA天数错误")
        due_val = wsc.cell(r, 14).value
        if c["correction_due"] is None:
            if due_val != "不适用":
                errors.append(f"{cid} 一致客户整改截止日错误")
        else:
            due_date = due_val.date() if isinstance(due_val, datetime) else due_val
            if due_date != c["correction_due"]:
                errors.append(f"{cid} 整改截止日serial/日期错误")
        if wsc.cell(r, 15).value != c["correction_status"]:
            errors.append(f"{cid} 整改状态错误")
        if wsc.cell(r, 18).value != c["closure_status"]:
            errors.append(f"{cid} 闭环状态错误")

    grade_series = [wsd.cell(r, 40).value for r in range(DATA_FIRST, DATA_LAST + 1)]
    gc = Counter(grade_series)
    expected_summary_counts = {"B4": len(clients), "B5": gc["一致"], "B6": gc["轻微"], "B7": gc["重大"], "B8": gc["阻断"]}
    for coord, exp in expected_summary_counts.items():
        if int(wss[coord].value) != exp:
            errors.append(f"总览{coord}计数复算错误")
    if wss["B9"].value != "闭合" or int(wss["B39"].value) != 0:
        errors.append("总览计数闭合/COUNTIFS复核错误")
    fin_sums = [sum(q2(D(wsd.cell(r, col).value)) for r in range(DATA_FIRST, DATA_LAST + 1)) for col in (48, 49, 50, 51)]
    for coord, exp in zip(("B28", "B29", "B30", "B31"), fin_sums):
        if q2(D(wss[coord].value)) != exp:
            errors.append(f"总览{coord}金额复算错误")
    if wss["B32"].value != "闭合" or q2(D(wss["B33"].value)) != Decimal("0.00"):
        errors.append("总览金额闭合/勾稽差错误")
    expected_key_formulas = {
        ("核验结论总览", "B32"): "=IF(B31=B28+B29+B30,\"闭合\",\"不闭合\")",
        ("核验结论总览", "B33"): "=B31-SUM(B28:B30)",
        ("核验结论总览", "B34"): "=ROUND(B31/B4,2)",
        ("准入决策与整改闭环", "J4"): "=IF(G4=\"一致\",0,IF(G4=\"轻微\",7,IF(G4=\"重大\",5,1)))",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、核心统计、spec/TASK/docs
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

assert sum(segment_counts.values()) == TOTAL_CLIENTS
assert sum(region_counts.values()) == TOTAL_CLIENTS


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


TODAY = date.today().isoformat()

prompt = f"""你是{LEGAL_ENTITY}资质核验与合规风控联合组的资深客户主体核验专家。公司{BATCH}批次共有{TOTAL_CLIENTS}家新申请客户主体，需要完成营业执照、企业信用、反洗钱三要件资质核验，并出具完整Excel核验报告。请仅依据附件01-05独立完成核验，不要使用外部资料。

必须完成的工作：
1. 建立{TOTAL_CLIENTS}家客户主体索引，核对客户编号、名称、销售大区、客户类型、申请日期、材料提交日期、首年预计采购额和证据位置。
2. 按附件02基准逐客户核验六个维度：执照有效性与经营范围、材料完整性与签章、信用评级与司法涉诉、税务社保与年报合规、受益所有人穿透、名单与制裁筛查。
3. 严格按附件04规则把每维分为一致、轻微、重大、阻断；要件等级取所属两维最高严重度，综合等级取六维最高严重度，任一维度阻断即综合阻断。
4. 输出准入决策：一致→准入通过，轻微→有条件准入，重大→整改后复核，阻断→拒绝准入；并输出恰压线判例（执照剩余30/90天、征信评分40/60、涉诉3件、穿透50%/75%、辅助材料缺1/2项）。
5. 输出阻断判例，尤其识别执照已过期、签章无效或信息重大矛盾、失信被执行、征信评分<40、社保停保、受益穿透<50%、制裁名单命中；说明规则编号、整改SLA、复核路由与闭环状态。
6. 按附件04口径实算三要件风险准备金和准备金合计，按决策系数实算批准授信额度，输出整改闭环跟踪、复核SLA逾期与要件/客群看板。
7. 输出一份Excel核验报告，至少包含核验结论总览、客户主体核验明细、三要件分级底稿、边界与分级判例库、准入决策与整改闭环、要件与客群风险看板、核验报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{TOTAL_CLIENTS}家总量=一致+轻微+重大+阻断；六个维度各自等级计数闭合；三要件分别计数闭合；准备金合计=营业执照要件准备金+企业信用要件准备金+反洗钱要件准备金，金额勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐客户分级、要件判定、整改状态、复核截止日和财务影响使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01批次总账、客群区域矩阵和批次节点，建立30家新申请客户主体索引，核对大区、类型、申请/提交日期、采购额和证据位置。",
    "读取附件02三要件核验基准，锁定六维分级阈值、名单口径、UBO穿透口径和准入决策映射。",
    "读取附件03结构化提取台账与材料原文摘录，并按附件05外部核验回执逐客户比对执照、材料、信用、税务、受益、筛查六维事实。",
    "按附件04六维规则计算执照剩余天数分级、材料缺失分级、征信评分/涉诉分级、税务社保年报分级、穿透比例分级和名单命中分级。",
    "按最高严重度确定要件等级、综合等级、准入决策和阻断标记；输出恰压线、生效临界、多维命中和制裁命中等判例。",
    "按附件04口径实算三要件风险准备金与批准授信额度，结合整改登记计算整改截止、整改状态、复核截止、闭环状态和要件/客群看板。",
    "完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel核验报告。",
]

golden = f"""《{ENTITY}_{BATCH}客户主体资质核验报告》目标结论

一、总体结论
本批次共{len(clients)}家新申请客户主体。综合分级为：一致{overall_counts['一致']}家、轻微{overall_counts['轻微']}家、重大{overall_counts['重大']}家、阻断{overall_counts['阻断']}家，合计{len(clients)}家，分级计数闭合。占比为{pct6_percent(overall_counts['一致'], 30)}/{pct6_percent(overall_counts['轻微'], 30)}/{pct6_percent(overall_counts['重大'], 30)}/{pct6_percent(overall_counts['阻断'], 30)}。

二、三要件核验结果
营业执照核验要件偏差{req_hit_counts['A']}家：轻微{req_counts['营业执照核验']['轻微']}家、重大{req_counts['营业执照核验']['重大']}家、阻断{req_counts['营业执照核验']['阻断']}家。企业信用核验要件偏差{req_hit_counts['B']}家：轻微{req_counts['企业信用核验']['轻微']}家、重大{req_counts['企业信用核验']['重大']}家、阻断{req_counts['企业信用核验']['阻断']}家。反洗钱核验要件偏差{req_hit_counts['C']}家：轻微{req_counts['反洗钱核验']['轻微']}家、重大{req_counts['反洗钱核验']['重大']}家、阻断{req_counts['反洗钱核验']['阻断']}家。要件回执共{len(receipts)}条，要件级阻断命中{blocking_req_total}件。

三、六维偏差分布
执照有效性偏差{hit_counts['L']}家、材料完整性偏差{hit_counts['M']}家、信用评级司法偏差{hit_counts['C']}家、税务社保年报偏差{hit_counts['T']}家、受益所有人偏差{hit_counts['U']}家、名单筛查偏差{hit_counts['S']}家。六维非一致项次合计{dimension_hit_items}项，多维偏差客户{multi_dim_items}家。

四、边界判例
恰压线判例完整覆盖：执照剩余30天为重大、90天为轻微；征信评分40为重大、60为轻微；涉诉3件为轻微上限；穿透50%为重大、75%为轻微；辅助材料缺1项为轻微、2项为重大。执照剩余天数<0为已过期阻断。

五、阻断判例
{overall_counts['阻断']}家综合阻断，客户编号为{'、'.join(blocking_ids)}。阻断维度覆盖执照{blocking_dim_hits['L']}件、材料{blocking_dim_hits['M']}件、信用{blocking_dim_hits['C']}件、税务{blocking_dim_hits['T']}件、受益{blocking_dim_hits['U']}件、筛查{blocking_dim_hits['S']}件。典型判例包括营业执照已过期、签章无效、失信被执行、征信评分<40、社保停保、受益穿透<50%和制裁名单命中。阻断客户均须1日内出具拒绝准入结论并归档。

六、准入决策与整改闭环
准入通过{overall_counts['一致']}家；有条件准入{overall_counts['轻微']}家7日内补充材料；整改后复核{overall_counts['重大']}家5日内整改；拒绝准入{overall_counts['阻断']}家1日内出具结论。截至{TRACK_DATE.isoformat()}，闭环{closure_counts['闭环']}家，整改逾期{rectification_overdue_count}家，复核逾期{review_overdue_count}家。

七、风险准备金与授信
首年预计采购规模合计{fmt_money(financial_totals['purchase'])}万元，建议授信额度合计{fmt_money(financial_totals['suggested'])}万元，批准授信额度合计{fmt_money(financial_totals['approved'])}万元。三要件风险准备金：营业执照{fmt_money(financial_totals['prov_a'])}万元、企业信用{fmt_money(financial_totals['prov_b'])}万元、反洗钱{fmt_money(financial_totals['prov_c'])}万元，准备金合计{fmt_money(financial_totals['total'])}万元。三项分项合计与总额闭合，金额勾稽差0.00万元；平均每家准备金{fmt_money(q2(financial_totals['total'] / D(30)))}万元。

八、交付物说明
交付物为《{deliverable_name}》，包含核验结论总览、客户主体核验明细、三要件分级底稿、边界与分级判例库、准入决策与整改闭环、要件与客群风险看板、核验报告与后续动作7张工作表。关键汇总、逐客户分级、要件判定、整改状态、复核截止日和财务影响使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["批次范围与客户主体索引完整性",
     f"正确识别{BATCH}批次共{TOTAL_CLIENTS}家新申请客户主体，逐家使用客户编号、名称、销售大区、客户类型、申请日期、材料提交日期、首年预计采购额和证据位置建立索引，无遗漏、无重复、无串项。",
     "新客准入核验的首要控制点是批次边界和对象一致性；主体池错误会导致六维核验、准入决策、整改闭环和风险准备金全部失真。",
     "附件01「批次总账」「客群区域矩阵」「批次节点」；交付物「客户主体核验明细」A-H列。",
     f"客户总数{TOTAL_CLIENTS}；六类客户类型与六个销售大区分项合计均为{TOTAL_CLIENTS}；索引误差为0。",
     "客户类型和销售大区可多样化，但每家客户主体只能出现一次；申请受理窗口内提交材料的主体均属于本批次。",
     "漏掉客户、把回执编号当客户编号、只汇总数不列逐家明细、把申请日期当材料提交日期。"],
    ["营业执照要件核验与临期分级",
     f"正确识别执照有效性维度偏差{hit_counts['L']}家：轻微{dim_counts['L']['轻微']}家、重大{dim_counts['L']['重大']}家、阻断{dim_counts['L']['阻断']}家；剩余天数>90天为一致、≤90天轻微、≤30天重大、<0天阻断；经营范围不匹配与真伪异常阻断，部分匹配与存疑轻微。",
     "营业执照是客户主体法律资格的根基；临期执照直接影响合同履行，过期或不匹配必须一票否决，不能按平均风险折算。",
     "附件02「要件核验基准」「名单与外部口径」、附件03「结构化提取明细」、附件04「六维分级规则」；交付物「客户主体核验明细」K-N列。",
     f"执照等级计数{dim_counts['L']['一致']}/{dim_counts['L']['轻微']}/{dim_counts['L']['重大']}/{dim_counts['L']['阻断']}，合计{TOTAL_CLIENTS}；剩余30天为重大恰压线、90天为轻微恰压线。",
     "剩余天数以核验截止日2026-11-20为基准；方向不对称：过期阻断、临期分级、长期有效一致。",
     "把剩余90天当重大、把剩余30天当轻微、只看有效期不看经营范围和真伪、用申请日代替核验截止日计算剩余天数。"],
    ["材料完整性与签章核验",
     f"正确识别材料完整性维度偏差{hit_counts['M']}家：轻微{dim_counts['M']['轻微']}家、重大{dim_counts['M']['重大']}家、阻断{dim_counts['M']['阻断']}家；签章无效或主体信息重大矛盾阻断，缺核心材料或辅助材料≥2项重大，辅助材料缺1项或信息不一致轻微。",
     "材料完整性决定核验证据是否可信；签章无效等于材料不被采信，核心材料缺失意味着对应要件无法完成核验。",
     "附件03「结构化提取明细」「材料原文摘录」、附件04「六维分级规则」「阻断判例矩阵」；交付物「客户主体核验明细」O-S列。",
     f"材料等级计数{dim_counts['M']['一致']}/{dim_counts['M']['轻微']}/{dim_counts['M']['重大']}/{dim_counts['M']['阻断']}，合计{TOTAL_CLIENTS}；辅助材料缺2项为重大恰压线、缺1项为轻微恰压线。",
     "核心材料缺失按重大管理而非阻断，除非伴随签章无效或信息重大矛盾；缺件数量按附件02核心材料口径清点。",
     "把辅助材料缺2项当轻微、漏掉签章无效阻断、把主体信息不一致当重大、未区分核心与辅助材料。"],
    ["企业信用要件核验与失信识别",
     f"正确识别信用维度偏差{hit_counts['C']}家：轻微{dim_counts['C']['轻微']}家、重大{dim_counts['C']['重大']}家、阻断{dim_counts['C']['阻断']}家；征信评分≥80为一致、60-79轻微、40-59重大、<40阻断；涉诉0件一致、1-3件轻微、4-5件重大、≥6件阻断；失信被执行一票阻断。",
     "信用风险直接决定授信额度与回款安全；失信被执行人属于法定高风险主体，必须拒绝准入而不是降级管理。",
     "附件02「名单与外部口径」、附件03「结构化提取明细」、附件04「六维分级规则」；交付物「客户主体核验明细」T-W列。",
     f"信用等级计数{dim_counts['C']['一致']}/{dim_counts['C']['轻微']}/{dim_counts['C']['重大']}/{dim_counts['C']['阻断']}，合计{TOTAL_CLIENTS}；评分40/60与涉诉3件恰压线判例完整。",
     "评分与涉诉件数分别判定后取高者；失信标记优先于评分分档；涉诉以未结件数口径统计。",
     "把失信被执行当轻微、只看评分不看涉诉、把评分60当重大、涉诉件数把已结案计入。"],
    ["税务社保与年报合规核验",
     f"正确识别税务维度偏差{hit_counts['T']}家：轻微{dim_counts['T']['轻微']}家、重大{dim_counts['T']['重大']}家、阻断{dim_counts['T']['阻断']}家；社保停保/税务严重异常/年报连续两年逾期阻断，社保欠缴或年报逾期未补重大，税务轻微异常或年报已补报轻微。",
     "税务社保年报是企业持续经营能力的合规证据；停保与连续逾期说明主体经营状态异常，必须阻断准入。",
     "附件02「要件核验基准」、附件03「结构化提取明细」、附件04「六维分级规则」；交付物「客户主体核验明细」X-AA列。",
     f"税务等级计数{dim_counts['T']['一致']}/{dim_counts['T']['轻微']}/{dim_counts['T']['重大']}/{dim_counts['T']['阻断']}，合计{TOTAL_CLIENTS}；社保欠缴与年报逾期未补为重大判例。",
     "三个子项取最高严重度；已补报视为轻微而非一致；欠缴与停保严格区分。",
     "把社保停保当重大、把年报已补报当一致、漏掉连续两年逾期阻断、未核查社保状态。"],
    ["反洗钱要件核验与名单筛查",
     f"正确识别受益维度偏差{hit_counts['U']}家（轻微{dim_counts['U']['轻微']}、重大{dim_counts['U']['重大']}、阻断{dim_counts['U']['阻断']}）与筛查维度偏差{hit_counts['S']}家（轻微{dim_counts['S']['轻微']}、重大{dim_counts['S']['重大']}、阻断{dim_counts['S']['阻断']}）；穿透<50%或重大差异未说明阻断，50-74%重大，75-89%或待补说明轻微；制裁命中阻断、PEP重大、关注名单轻微。",
     "反洗钱核验是合规红线；穿透不足意味着无法识别最终受益人，制裁命中必须一票否决，PEP客户须强化尽调按重大管理。",
     "附件02「名单与外部口径」、附件03「结构化提取明细」、附件04「阻断判例矩阵」；交付物「客户主体核验明细」AB-AH列、「三要件分级底稿」。",
     f"受益等级计数{dim_counts['U']['一致']}/{dim_counts['U']['轻微']}/{dim_counts['U']['重大']}/{dim_counts['U']['阻断']}，筛查等级计数{dim_counts['S']['一致']}/{dim_counts['S']['轻微']}/{dim_counts['S']['重大']}/{dim_counts['S']['阻断']}，各合计{TOTAL_CLIENTS}；穿透50%/75%恰压线判例完整。",
     "穿透比例按已识别自然人受益所有人合计持股覆盖计算；制裁/PEP/关注三级名单严格区分；差异待补说明按轻微管理。",
     "把穿透50%当轻微、制裁命中当重大、PEP当轻微、把关注名单当一致、漏掉重大差异未说明阻断。"],
    ["六维分级聚合与准入决策",
     f"严格按最高严重度确定综合等级：一致{overall_counts['一致']}家、轻微{overall_counts['轻微']}家、重大{overall_counts['重大']}家、阻断{overall_counts['阻断']}家；准入决策分别为准入通过、有条件准入、整改后复核、拒绝准入；要件等级取所属两维最高严重度。",
     "综合分级是准入决策的核心判决层；任一维度阻断必须优先于其他轻微或重大偏差，不能按平均风险折算；要件聚合决定三要件准备金计提。",
     "附件04「六维分级规则」「准入处置与复核SLA」；交付物「客户主体核验明细」AI-AN列、「三要件分级底稿」I列。",
     f"综合等级{overall_counts['一致']}/{overall_counts['轻微']}/{overall_counts['重大']}/{overall_counts['阻断']}，合计{TOTAL_CLIENTS}；六维偏差项次{dimension_hit_items}项；多维偏差{multi_dim_items}家；要件回执{len(receipts)}条。",
     "同一客户可多维命中；多维命中不重复增加客户总数，但应增加偏差项次和整改复杂度；要件阻断数可与综合阻断数不同。",
     "把六维等级平均、漏掉多维命中、阻断客户仍写有条件准入、要件等级与所属维度不一致、四类决策合计不等于{TOTAL_CLIENTS}。"],
    ["整改闭环跟踪与复核SLA",
     f"按综合等级正确计算整改SLA（轻微7天、重大5天、阻断1天）和复核SLA（轻微2天、重大2天、阻断1天）；截至{TRACK_DATE.isoformat()}输出闭环{closure_counts['闭环']}家、整改逾期{rectification_overdue_count}家、复核逾期{review_overdue_count}家，并逐家给出整改截止日、整改状态、复核截止日和闭环状态。",
     "核验只有形成整改闭环才算完成；SLA必须根据等级和实际完成日期计算，不能只列责任人或写已跟进。",
     "附件04「准入处置与复核SLA」、附件05「整改登记」；交付物「准入决策与整改闭环」「要件与客群风险看板」。",
     f"闭环{closure_counts['闭环']}家；整改逾期{rectification_overdue_count}家；复核逾期{review_overdue_count}家；阻断客户SLA均为1天。",
     "整改逾期完成仍应保留逾期事实；一致客户标记无需整改/无需闭环，不进入逾期统计；复核截止=整改完成日+复核SLA。",
     "把整改启动日当完成日、所有状态笼统写进行中、复核SLA不区分等级、逾期完成不算逾期、一致客户误计入整改逾期。"],
    ["风险准备金与授信额度实算、公式与计数闭合",
     f"按万元口径实算营业执照要件准备金{fmt_money(financial_totals['prov_a'])}万元、企业信用要件准备金{fmt_money(financial_totals['prov_b'])}万元、反洗钱要件准备金{fmt_money(financial_totals['prov_c'])}万元、准备金合计{fmt_money(financial_totals['total'])}万元；批准授信额度合计{fmt_money(financial_totals['approved'])}万元；交付物使用真实Excel公式，OOXML缓存回读零误差，COUNTIFS复核差0、金额勾稽差0.00。",
     "资质偏差只有量化成风险准备金规模和授信敞口，才能支持准入优先级和信用政策管理；公式与缓存保证工作底稿可读、可算、可审计。",
     "附件04「风险准备金与授信口径」、附件01「批次总账」；交付物「核验结论总览」「客户主体核验明细」AV-AZ列。",
     f"准备金合计{fmt_money(financial_totals['total'])}万元；分项合计=总额；平均每家{fmt_money(q2(financial_totals['total'] / D(30)))}万元；批准授信{fmt_money(financial_totals['approved'])}万元；金额容差0.01万元；比例保留6位小数。",
     "准备金是风险规模估计，不代表实际损失；要件准备金按要件等级费率分别计提，偏差不相互抵销。公式可采用等效Excel写法，但结果、口径和缓存值不得偏离。",
     "只写定性风险、要件间相互抵销、使用元而非万元、分项合计不等于总额、授信不按决策系数折算、用硬编码结果冒充公式、缺缓存值导致打开前不可读。"],
    ["准入前置治理与自动化（加分项）",
     "在完成基础核验外，提出可执行的前置治理改进：准入系统提交时自动预检执照剩余≤30天、核心材料缺失、征信<60、社保欠缴/停保、穿透<75%、制裁/PEP命中并实时拦截；新客材料包按六维清单自动校验完整性；阻断客户名单与要件偏差客户进入季度复核池。",
     "高质量主体资质核验不仅处理本批次，还应把边界规则沉淀为准入系统前置门禁，降低下一次准入批次的漏检与误判风险。",
     "交付物「核验报告与后续动作」「边界与分级判例库」；附件04「阻断判例矩阵」「六维分级规则」。",
     "至少提出3项可执行改进，且与本批次执照、材料、信用、税务、受益或筛查数据直接对应。",
     "改进建议可侧重流程、系统或证据治理，但不得改变本批次已适用的分级规则和最高严重度原则。",
     "泛泛写加强培训、未引用具体规则或数字、建议绕过阻断继续准入、把自动化替代人工复核责任。"],
]

spec = {
    "tid": TID,
    "s2": "关键客户销售工作流",
    "s3": "核验客户主体信息",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴快消行业大客户准入、企业资信核验与反洗钱KYC经验，主导过新客户主体资质核验、营业执照有效性核查、征信与司法涉诉筛查、税务社保年报合规核验、受益所有人穿透、制裁与PEP名单筛查、准入决策分级、整改闭环SLA和风险准备金测算，熟悉一致/轻微/重大/阻断分级与恰压线判例管理，能够把客户主体偏差转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_新申请客户主体台账.xlsx；附件02_三要件核验规则基准.xlsx；附件03_资质材料提取台账.xlsx；附件04_分级判例与处置规则矩阵.xlsx；附件05_外部核验佐证与整改登记.xlsx",
    "long_attach1": "5份附件分别承载30家新申请客户主体批次索引、三要件六维核验基准与名单口径、资质材料结构化提取与原文摘录、六维分级/阻断判例/准入SLA/准备金与授信规则、外部核验回执与整改登记。主体资质核验必须跨附件关联核验基准、结构化证据、外部回执和整改节点，缺少任一附件都无法唯一复算六维偏差、要件聚合、准入决策、复核SLA或万元口径风险准备金，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel客户主体资质核验报告，内含30家客户的六维偏差、要件聚合、综合分级、准入决策、阻断判例、整改闭环、复核SLA、要件与客群看板和万元口径风险准备金与授信额度，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐家证据链、COUNTIFS复核、日期SLA计算和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "客户主体资质核验专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 核验客户主体信息 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验客户主体信息 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 核验客户主体信息 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准 |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{LEGAL_ENTITY} 资质核验与合规风控联合组：{BATCH}批次对 30 家新申请客户主体做营业执照、企业信用、反洗钱三要件资质核验。任务链路为批次索引→三要件基准锁定→资质材料提取→执照/材料/信用/税务/受益/筛查六维分级→要件聚合→准入决策→阻断判例→整改闭环与复核SLA→三要件风险准备金与授信额度。

meta 说明：本题为 wave_65 T4 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 场景区隔

- 本题是**新客户准入主体资质核验**（营业执照/信用/反洗钱三要件），同 s3 的 wave_65 T5 为**存量客户年度主体复核**（变更检测+风险重估+续约前置），核验对象与判例类型不同，不得混用分级口径。
- 核心证据是三要件核验基准、资质材料提取台账、外部核验回执（工商/征信/名单筛查）和整改登记。
- 六个维度分属三要件：营业执照核验=执照有效性+材料完整性；企业信用核验=信用评级司法+税务社保年报；反洗钱核验=受益所有人穿透+名单筛查。
- 综合等级取六维最高严重度，任一维度阻断即综合阻断；要件等级取所属两维最高严重度。
- 准入决策映射：一致→准入通过，轻微→有条件准入，重大→整改后复核，阻断→拒绝准入。
- 风险准备金按要件分别计提（采购额×要件等级费率），批准授信按决策系数折算；金额勾稽差必须为0。

## 关键数字（tmp/stats.json 实算）

- 批次规模：{TOTAL_CLIENTS} 家新申请客户主体；要件核验回执 {len(receipts)} 条（每家3要件）。
- 综合分级：一致 {overall_counts['一致']} 家、轻微 {overall_counts['轻微']} 家、重大 {overall_counts['重大']} 家、阻断 {overall_counts['阻断']} 家；合计 {TOTAL_CLIENTS} 闭合。
- 要件偏差：营业执照核验 {req_hit_counts['A']} 家、企业信用核验 {req_hit_counts['B']} 家、反洗钱核验 {req_hit_counts['C']} 家。
- 六维偏差：执照 {hit_counts['L']}、材料 {hit_counts['M']}、信用 {hit_counts['C']}、税务 {hit_counts['T']}、受益 {hit_counts['U']}、筛查 {hit_counts['S']}；偏差项次 {dimension_hit_items} 项；多维偏差客户 {multi_dim_items} 家。
- 阻断客户：{'、'.join(blocking_ids)}；阻断维度命中 执照{blocking_dim_hits['L']}/材料{blocking_dim_hits['M']}/信用{blocking_dim_hits['C']}/税务{blocking_dim_hits['T']}/受益{blocking_dim_hits['U']}/筛查{blocking_dim_hits['S']}。
- 整改闭环：闭环 {closure_counts['闭环']} 家、整改逾期 {rectification_overdue_count} 家、复核逾期 {review_overdue_count} 家。
- 财务：首年采购规模合计 {fmt_money(financial_totals['purchase'])} 万元；建议授信 {fmt_money(financial_totals['suggested'])} 万元；批准授信 {fmt_money(financial_totals['approved'])} 万元；准备金合计 {fmt_money(financial_totals['total'])} 万元（执照 {fmt_money(financial_totals['prov_a'])}/信用 {fmt_money(financial_totals['prov_b'])}/反洗钱 {fmt_money(financial_totals['prov_c'])}）；金额勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_新申请客户主体台账.xlsx、附件02_三要件核验规则基准.xlsx、附件03_资质材料提取台账.xlsx、附件04_分级判例与处置规则矩阵.xlsx、附件05_外部核验佐证与整改登记.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 核验客户主体信息 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验客户主体信息

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 核验客户主体信息 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {LEGAL_ENTITY} {BATCH}新客户准入核验：对30家新申请客户主体逐家核验营业执照、企业信用、反洗钱三要件（执照有效性/材料完整性/信用评级司法/税务社保年报/受益所有人穿透/名单筛查六维），输出一致/轻微/重大/阻断分级、准入决策、阻断判例、整改闭环、复核SLA、三要件风险准备金与批准授信额度 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填；平台能力选项数量/顺序以领取时为准。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**新客户准入主体资质核验**（营业执照/信用/反洗钱三要件），wave_65 同 s3 的 T5（7709037538661224235）为**存量客户年度主体复核**（变更检测+风险重估+续约前置），场景、判例类型与口径不同，不得混用。
- 核心证据是三要件核验基准、资质材料提取台账、外部核验回执（工商登记/征信/名单筛查）和整改登记。
- 三要件六维映射：营业执照核验=执照有效性与经营范围+材料完整性与签章；企业信用核验=信用评级与司法涉诉+税务社保与年报合规；反洗钱核验=受益所有人穿透+名单与制裁筛查。
- 六维分别定级，要件等级取所属两维最高严重度，综合等级取六维最高严重度，任一维度阻断即综合阻断。
- 准入决策：一致→准入通过，轻微→有条件准入（7日补件），重大→整改后复核（5日整改），阻断→拒绝准入（1日出具结论）。
- 风险准备金按要件分别计提：采购额×要件等级费率（一致0.4%/轻微1.2%/重大3.0%/阻断6.0%）；批准授信=建议授信（采购额×35%）×决策系数（通过1.0/有条件0.6/整改0.4/拒绝0）。

## 关键数字（tmp/stats.json 实算）

- 批次：{TOTAL_CLIENTS}家新申请客户主体；要件核验回执{len(receipts)}条（每家3要件）。
- 综合分级：一致{overall_counts['一致']}、轻微{overall_counts['轻微']}、重大{overall_counts['重大']}、阻断{overall_counts['阻断']}；合计{TOTAL_CLIENTS}，闭合。
- 要件：营业执照核验偏差{req_hit_counts['A']}、企业信用核验偏差{req_hit_counts['B']}、反洗钱核验偏差{req_hit_counts['C']}。
- 六维：执照{hit_counts['L']}、材料{hit_counts['M']}、信用{hit_counts['C']}、税务{hit_counts['T']}、受益{hit_counts['U']}、筛查{hit_counts['S']}；偏差项次{dimension_hit_items}项；多维偏差客户{multi_dim_items}家。
- 阻断客户：{'、'.join(blocking_ids)}；阻断维度命中 执照{blocking_dim_hits['L']}/材料{blocking_dim_hits['M']}/信用{blocking_dim_hits['C']}/税务{blocking_dim_hits['T']}/受益{blocking_dim_hits['U']}/筛查{blocking_dim_hits['S']}。
- 阻断判例：{'、'.join(blocking_ids)}；一致判例示例：{'、'.join(consistent_ids[:4])}；轻微判例示例：{'、'.join(minor_ids[:4])}；重大判例示例：{'、'.join(major_ids[:4])}。
- 整改闭环：闭环{closure_counts['闭环']}家、整改逾期{rectification_overdue_count}家、复核逾期{review_overdue_count}家。
- 财务：首年采购规模{fmt_money(financial_totals['purchase'])}万元；建议授信{fmt_money(financial_totals['suggested'])}万元；批准授信{fmt_money(financial_totals['approved'])}万元；准备金合计{fmt_money(financial_totals['total'])}万元（执照{fmt_money(financial_totals['prov_a'])}/信用{fmt_money(financial_totals['prov_b'])}/反洗钱{fmt_money(financial_totals['prov_c'])}）；平均每家{fmt_money(q2(financial_totals['total'] / D(30)))}万元；金额勾稽差0.00。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_新申请客户主体台账.xlsx, 附件02_三要件核验规则基准.xlsx, 附件03_资质材料提取台账.xlsx, 附件04_分级判例与处置规则矩阵.xlsx, 附件05_外部核验佐证与整改登记.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：核验结论总览/客户主体核验明细/三要件分级底稿/边界与分级判例库/准入决策与整改闭环/要件与客群风险看板/核验报告与后续动作，含真实Excel公式与OOXML缓存值） |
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
# 十一、禁用词扫描与 stats.json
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

action_counts = Counter(c["remediation_action"] for c in clients)
assert action_counts == {"无需整改": overall_counts["一致"],
                         "7日内补充材料": overall_counts["轻微"],
                         "5日内整改并复核": overall_counts["重大"],
                         "1日内出具拒绝准入结论并归档": overall_counts["阻断"]}, action_counts
assert all(c["apply_date"] >= APPLY_START for c in clients)
assert all(c["submit_date"] > c["apply_date"] for c in clients)

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    review_date=REVIEW_DATE.isoformat(),
    track_date=TRACK_DATE.isoformat(),
    apply_start=APPLY_START.isoformat(),
    material_deadline=MATERIAL_DEADLINE.isoformat(),
    scenario="新客户准入主体资质核验批次：营业执照/企业信用/反洗钱三要件六维分级",
    verification_baseline=dict(
        license_expiry_blocking_days=0,
        license_major_max_days=30,
        license_minor_max_days=90,
        material_core_missing_blocking=True,
        material_aux_major_min=2,
        credit_score_blocking_below=40,
        credit_score_major_max=59,
        credit_score_minor_max=79,
        judicial_cases_blocking_min=6,
        judicial_cases_major_range=[4, 5],
        judicial_cases_minor_range=[1, 3],
        ubo_penetration_blocking_below=50,
        ubo_penetration_major_max=74,
        ubo_penetration_minor_max=89,
        sanction_hit_blocking=True,
        pep_flag_major=True,
        watchlist_hit_minor=True,
        credit_ratio=float(CREDIT_RATIO),
        decision_multipliers={k: float(v) for k, v in DECISION_MULT.items()},
        req_rates={k: float(v) for k, v in REQ_RATES.items()},
        ratio_precision=6,
        money_precision=2,
    ),
    batch_scope=dict(
        total_clients=len(clients),
        receipt_rows=len(receipts),
        segments=dict(segment_counts),
        regions=dict(region_counts),
    ),
    grade_distribution=dict(
        counts=dict(overall_counts),
        closure=sum(overall_counts.values()) == len(clients),
        rates={g: pct6_ratio(overall_counts[g], len(clients)) for g in GRADES},
        ids={"一致": consistent_ids, "轻微": minor_ids, "重大": major_ids, "阻断": blocking_ids},
    ),
    requirements=dict(
        hit_counts=req_hit_counts,
        grade_counts={r: dict(req_counts[REQ_NAMES[r]]) for r in REQ_NAMES},
        blocking_hits=blocking_req_hits,
        closures={r: sum(req_counts[REQ_NAMES[r]].values()) == len(clients) for r in REQ_NAMES},
    ),
    dimensions=dict(
        hit_counts=hit_counts,
        deviation_item_total=dimension_hit_items,
        multi_dimension_items=multi_dim_items,
        grade_counts={d: dict(dim_counts[d]) for d in DIM_KEYS},
        blocking_hits=blocking_dim_hits,
        closures={d: sum(dim_counts[d].values()) == len(clients) for d in DIM_KEYS},
    ),
    blocking=dict(
        blocking_clients=blocking_ids,
        blocking_dimension_hits=blocking_dim_hits,
        blocking_requirement_hits=blocking_req_hits,
        blocking_dimension_hit_total=sum(blocking_dim_hits.values()),
        action_counts=dict(action_counts),
    ),
    remediation=dict(
        correction_status_counts=dict(correction_status_counts),
        closure_counts=dict(closure_counts),
        rectification_overdue_count=rectification_overdue_count,
        review_overdue_count=review_overdue_count,
        correction_sla_days={"轻微": 7, "重大": 5, "阻断": 1},
        review_sla_days={"轻微": 2, "重大": 2, "阻断": 1},
    ),
    financial_wan=dict(
        purchase_total=float(q2(financial_totals["purchase"])),
        suggested_credit_total=float(q2(financial_totals["suggested"])),
        approved_credit_total=float(q2(financial_totals["approved"])),
        prov_a=float(q2(financial_totals["prov_a"])),
        prov_b=float(q2(financial_totals["prov_b"])),
        prov_c=float(q2(financial_totals["prov_c"])),
        total_reserve=float(q2(financial_totals["total"])),
        average_per_client=float(q2(financial_totals["total"] / D(len(clients)))),
        closure_difference=0.0,
    ),
    boundary_cases=dict(
        license_major_exact="KH26-005 执照剩余30天重大",
        license_minor_exact="KH26-012 执照剩余90天轻微",
        material_aux_major_exact="KH26-006 辅助材料缺2项重大",
        material_aux_minor_exact="KH26-013 辅助材料缺1项轻微",
        credit_score_major_exact="KH26-007 征信评分40重大",
        credit_score_minor_exact="KH26-012 征信评分60轻微",
        judicial_cases_minor_exact="KH26-020 涉诉3件轻微",
        ubo_major_exact="KH26-006 穿透50%重大",
        ubo_minor_exact="KH26-015 穿透75%轻微",
        blocking_cases=["KH26-001 执照已过期", "KH26-002 失信被执行+社保停保+PEP",
                        "KH26-003 签章无效+穿透45%", "KH26-004 制裁名单命中"],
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
        client_id=c["client_id"], company_name=c["company_name"], segment=c["segment"], region=c["region"],
        dim_grades=c["dim_grade"], req_grades=c["req_grade"], overall_grade=c["overall_grade"],
        decision=c["decision"], deviation_count=c["deviation_count"], max_severity=c["max_severity"],
        purchase_wan=float(c["purchase_wan"]), suggested_limit=float(c["suggested_limit"]),
        approved_limit=float(c["approved_limit"]),
        prov_a=float(c["prov_a"]), prov_b=float(c["prov_b"]), prov_c=float(c["prov_c"]),
        provision_total=float(c["provision_total"]),
        correction_status=c["correction_status"], closure_status=c["closure_status"],
        correction_sla=CORRECTION_SLA.get(c["max_severity"], 0), review_sla=REVIEW_SLA.get(c["max_severity"], 0),
    ) for c in clients],
    assertions=dict(
        total_is_30=len(clients) == TOTAL_CLIENTS,
        overall_grade_closure=sum(overall_counts.values()) == len(clients),
        overall_counts_match_plan=overall_counts == {"一致": 10, "轻微": 9, "重大": 7, "阻断": 4},
        dim_closures=all(sum(dim_counts[d].values()) == len(clients) for d in DIM_KEYS),
        req_closures=all(sum(req_counts[REQ_NAMES[r]].values()) == len(clients) for r in REQ_NAMES),
        every_overall_grade_has_case=all(overall_counts[g] > 0 for g in GRADES),
        blocking_cases_present=overall_counts["阻断"] == 4,
        all_dimensions_have_blocking=sum(1 for d in DIM_KEYS if blocking_dim_hits[d] > 0) == len(DIM_KEYS),
        deviation_item_closure=dimension_hit_items == sum(c["deviation_count"] for c in clients),
        action_counts_match_grades=action_counts == {"无需整改": 10, "7日内补充材料": 9, "5日内整改并复核": 7, "1日内出具拒绝准入结论并归档": 4},
        receipt_closure=len(receipts) == TOTAL_CLIENTS * 3,
        financial_closure=q2(financial_totals["prov_a"] + financial_totals["prov_b"] + financial_totals["prov_c"]) == q2(financial_totals["total"]),
        countifs_review_difference_zero=len(clients) == countifs_closure,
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
    "total": len(clients), "grades": dict(overall_counts),
    "dimension_hits": hit_counts, "req_hits": req_hit_counts,
    "deviation_items": dimension_hit_items, "multi_dim": multi_dim_items,
    "blocking_ids": blocking_ids,
    "closure": dict(closure_counts),
    "purchase_wan": float(q2(financial_totals["purchase"])),
    "approved_wan": float(q2(financial_totals["approved"])),
    "reserve_wan": float(q2(financial_totals["total"])),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
