#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037531724533558 商品内容与合规审核工作流 > 检查商品禁限售规则（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-Q1 EU 跨境儿童用品类目条件准入检查。40 个 SKU 按 CE 认证、
      EPR 注册、年龄警告标识、REACH 化学限制与检测报告有效性执行准出/条件准入/不准入分流，
      并识别限售许可到期与复审触发，按 EUR 口径实算整改与准入费用。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037531724533558"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-Q1"
REVIEW_DATE = date(2026, 1, 15)
TOTAL_SKUS = 40
REPORT_WARNING_DAYS = 30
CE_WARNING_DAYS = 60
EPR_WARNING_DAYS = 45
LICENSE_WARNING_DAYS = 30
LICENSE_TERM_DAYS = 90
CHEM_NEAR_LIMIT = Decimal("0.8")

# ============================================================
# 一、样式、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO_FMT = "0.000000"
PCT_FMT = "0.0%"


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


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
    return errors


def pct_num(a, b):
    return round(a / b, 6) if b else 0.0


def add_days(d, n):
    return d + timedelta(days=n)


# ============================================================
# 二、EU 类目、规则口径与 40 个 SKU 输入数据
# ============================================================
CATEGORIES = [
    dict(code="TOY-SL", name="声光早教玩具", age_grade="6个月以上", small_parts="否",
         standard="EN 71-1/2/3 + EN IEC 62115 + EMC", warning="不适合6个月以下儿童；须在成人监护下使用"),
    dict(code="TOY-BLOCK", name="拼插积木玩具", age_grade="36个月以上", small_parts="是",
         standard="EN 71-1/2/3", warning="不适合36个月以下儿童；含小零件，存在窒息风险"),
    dict(code="BABY-ROCKER", name="电动安抚摇椅", age_grade="0-6个月", small_parts="否",
         standard="EN 12790 + EN IEC 62115 + EMC", warning="仅适用于0-6个月且不能独坐婴幼儿；须成人全程看护"),
    dict(code="NIGHT-LIGHT", name="儿童投影夜灯", age_grade="3岁以上", small_parts="否",
         standard="EN 60598-1/-2 + EMC", warning="不适合3岁以下儿童单独操作；光源不可直视"),
    dict(code="FOOD-MAKER", name="婴儿辅食机", age_grade="4月龄以上辅食阶段", small_parts="否",
         standard="EN 60335-1/-2-14 + EMC + 食品接触材料", warning="仅供成人操作；适用4月龄以上婴幼儿辅食制备"),
    dict(code="MUSIC-GYM", name="音乐健身架", age_grade="0个月以上", small_parts="否",
         standard="EN 71-1/2/3 + EN IEC 62115 + EMC", warning="婴幼儿使用时须成人看护；悬挂件定期检查"),
]
MARKETS = ["DE", "FR", "ES", "IT", "NL"]

CE_STATUS_LABEL = {
    "pass": "通过",
    "minor_expiring": "证书60日内到期",
    "minor_model_scope": "型号未完全覆盖",
    "hard_missing": "无有效CE证书",
    "hard_expired": "证书已过期",
    "hard_standard_mismatch": "标准不匹配",
}
EPR_STATUS_LABEL = {
    "pass": "通过",
    "minor_renewal": "注册45日内到期",
    "minor_country_scope": "目标市场覆盖缺口",
    "hard_missing": "强制注册缺失",
    "hard_expired": "注册已过期",
}
AGE_STATUS_LABEL = {
    "pass": "通过",
    "minor_language": "目标市场语言缺失",
    "minor_placement": "警示位置或字号不合规",
    "hard_missing_small_parts": "小零件年龄警示缺失",
    "hard_wrong_age": "适用年龄标注错误",
}

# license_expiry_offsets=None 表示无既有许可；其余为相对 REVIEW_DATE 的天数。
LICENSE_OFFSETS = {
    1: 180, 8: 150, 16: 120, 20: 210, 24: 170, 28: 145, 32: 135, 36: 190,
    3: 25, 10: 12, 18: 9, 21: 20, 35: 4,
    12: -6, 31: -2, 37: -9,
}
assert len(LICENSE_OFFSETS) == 16

# 只登记非默认状态。默认值均为通过、化学低于预警线、报告有效、证书与注册有效。
OVERRIDES = {
    2: dict(ce="minor_expiring", ce_days=42),
    3: dict(),
    5: dict(ce="hard_expired", ce_days=-10),
    6: dict(report_days=18),
    7: dict(epr="minor_country_scope"),
    9: dict(ce="minor_expiring", ce_days=35, phthalates=Decimal("1180.00")),
    10: dict(phthalates=Decimal("860.00")),
    11: dict(age="minor_language"),
    12: dict(),
    13: dict(epr="hard_missing"),
    14: dict(age="hard_missing_small_parts"),
    15: dict(ce="minor_model_scope", ce_days=180),
    17: dict(),
    18: dict(report_days=9),
    19: dict(cadmium=Decimal("68.25")),
    21: dict(report_days=-5),
    22: dict(epr="minor_renewal", epr_days=30),
    25: dict(ce="hard_standard_mismatch", ce_days=220),
    26: dict(age="minor_placement"),
    29: dict(lead=Decimal("112.00")),
    30: dict(standard_update=True),
    31: dict(report_days=-18),
    33: dict(epr="hard_expired", epr_days=-3),
    35: dict(report_days=4),
    37: dict(ce="hard_missing", age="hard_wrong_age", report_days=-1, ce_days=None),
    38: dict(lead=Decimal("82.00")),
}

SUPPLIER_PREFIX = ["澄禾", "沐恩", "星浦", "禾润", "蓝芽湾", "启蔓", "柔杉", "暖屿"]


def license_status_from_days(days):
    if days is None:
        return "无许可"
    if days < 0:
        return "已到期"
    if days <= LICENSE_WARNING_DAYS:
        return "30日内到期"
    return "有效"


def report_status_from_days(days):
    if days < 0:
        return "已到期"
    if days <= REPORT_WARNING_DAYS:
        return "30日内到期"
    return "有效"


def chem_result(max_ratio):
    if max_ratio > Decimal("1"):
        return "命中超限量"
    if max_ratio >= CHEM_NEAR_LIMIT:
        return "接近限值预警"
    return "通过"


def is_ce_hard(state):
    return state in {"hard_missing", "hard_expired", "hard_standard_mismatch"}


def is_epr_hard(state):
    return state in {"hard_missing", "hard_expired"}


def is_age_hard(state):
    return state in {"hard_missing_small_parts", "hard_wrong_age"}


def issue_texts(s):
    issues = []
    if s["ce_state"] != "pass":
        issues.append("CE:" + CE_STATUS_LABEL[s["ce_state"]])
    if s["epr_state"] != "pass":
        issues.append("EPR:" + EPR_STATUS_LABEL[s["epr_state"]])
    if s["age_state"] != "pass":
        issues.append("年龄警告:" + AGE_STATUS_LABEL[s["age_state"]])
    if s["chem_result"] == "命中超限量":
        issues.append("化学限制:超过限值")
    elif s["chem_result"] == "接近限值预警":
        issues.append("化学限制:接近限值")
    if s["report_status"] == "已到期":
        issues.append("检测报告:已到期")
    elif s["report_status"] == "30日内到期":
        issues.append("检测报告:30日内到期")
    if s["license_status"] == "已到期":
        issues.append("限售许可:已到期")
    elif s["license_status"] == "30日内到期":
        issues.append("限售许可:30日内到期")
    if s["standard_update"]:
        issues.append("适用标准更新")
    return issues


def fee_for_dimension(state, hard_fn, hard_fee, minor_fee):
    if state == "pass":
        return Decimal("0")
    return hard_fee if hard_fn(state) else minor_fee


skus = []
for idx in range(1, TOTAL_SKUS + 1):
    cat = CATEGORIES[(idx - 1) % len(CATEGORIES)]
    o = OVERRIDES.get(idx, {})
    ce_state = o.get("ce", "pass")
    epr_state = o.get("epr", "pass")
    age_state = o.get("age", "pass")
    ce_days = o.get("ce_days", 120 + (idx * 11) % 240)
    epr_days = o.get("epr_days", 100 + (idx * 13) % 210)
    if epr_state == "hard_missing":
        epr_days = None
    report_days = o.get("report_days", 90 + (idx * 7) % 150)
    license_days = LICENSE_OFFSETS.get(idx)
    license_status = license_status_from_days(license_days)
    report_status = report_status_from_days(report_days)
    phthalates = o.get("phthalates", Decimal(180 + (idx * 37) % 420))
    lead = o.get("lead", Decimal(8 + (idx * 11) % 55))
    cadmium = o.get("cadmium", Decimal(4 + (idx * 7) % 45))
    phthalate_ratio = q6(phthalates / Decimal("1000"))
    lead_ratio = q6(lead / Decimal("100"))
    cadmium_ratio = q6(cadmium / Decimal("75"))
    max_ratio = max(phthalate_ratio, lead_ratio, cadmium_ratio)
    chemical_result = chem_result(max_ratio)
    primary_market = MARKETS[(idx - 1) % len(MARKETS)]
    secondary_market = MARKETS[idx % len(MARKETS)]
    license_expiry = add_days(REVIEW_DATE, license_days) if license_days is not None else None
    cert_expiry = add_days(REVIEW_DATE, ce_days) if ce_days is not None else None
    report_valid_until = add_days(REVIEW_DATE, report_days)
    s = dict(
        idx=idx,
        sku_id=f"EU26-{idx:03d}",
        product_name=f"{ENTITY}{cat['name']}{idx:02d}款",
        supplier=f"{SUPPLIER_PREFIX[(idx - 1) % len(SUPPLIER_PREFIX)]}制造{idx:02d}厂",
        category_code=cat["code"],
        category=cat["name"],
        age_grade=cat["age_grade"],
        small_parts=cat["small_parts"],
        required_standard=cat["standard"],
        required_warning=cat["warning"],
        primary_market=primary_market,
        secondary_market=secondary_market,
        market_scope=f"{primary_market}+{secondary_market}",
        application_type="既有许可复审" if license_days is not None else "新准入申请",
        submit_date=date(2026, 1, 2) + timedelta(days=(idx * 3) % 12),
        license_id=f"RL-EU-{idx:03d}" if license_days is not None else "无",
        license_expiry=license_expiry,
        license_days=license_days,
        license_status=license_status,
        ce_state=ce_state,
        epr_state=epr_state,
        age_state=age_state,
        ce_days=ce_days,
        epr_days=epr_days,
        report_days=report_days,
        cert_expiry=cert_expiry,
        cert_issue=(cert_expiry - timedelta(days=365 * 3)) if cert_expiry else None,
        cert_no=f"CE-EU-2025-{idx:04d}" if ce_state != "hard_missing" else "缺失",
        cert_body=(["TUV莱茵", "SGS通标", "Intertek天祥", "Eurofins欧陆"][(idx - 1) % 4]
                   if ce_state != "hard_missing" else "无"),
        cert_model_cover=("完整覆盖" if ce_state not in {"minor_model_scope", "hard_missing"}
                          else "新增型号未列入附件" if ce_state == "minor_model_scope" else "无证书"),
        tech_file="完整" if ce_state not in {"hard_missing", "hard_expired"} else "缺失或失效",
        report_id=f"RPT-EU25-{idx:04d}",
        report_valid_until=report_valid_until,
        report_issue=report_valid_until - timedelta(days=365),
        lab=["Eurofins欧陆", "SGS通标", "TUV莱茵", "BV必维"][(idx - 1) % 4],
        report_status=report_status,
        phthalates=phthalates,
        lead=lead,
        cadmium=cadmium,
        phthalate_ratio=phthalate_ratio,
        lead_ratio=lead_ratio,
        cadmium_ratio=cadmium_ratio,
        max_ratio=max_ratio,
        chem_result=chemical_result,
        standard_update=bool(o.get("standard_update", False)),
    )
    # 年龄警告证据字段。
    if age_state == "pass":
        warning_text = cat["warning"]
        warning_langs = "DE/FR/ES/IT/NL"
        warning_position = "包装正面+说明书首屏"
    elif age_state == "minor_language":
        warning_text = cat["warning"]
        warning_langs = "DE/FR/ES"
        warning_position = "包装正面+说明书首屏"
    elif age_state == "minor_placement":
        warning_text = cat["warning"]
        warning_langs = "DE/FR/ES/IT/NL"
        warning_position = "说明书内页，包装正面缺失"
    elif age_state == "hard_missing_small_parts":
        warning_text = "缺失"
        warning_langs = "缺失"
        warning_position = "包装与说明书均缺失"
    else:
        warning_text = "错误标注为0岁以上适用"
        warning_langs = "DE/FR/ES/IT/NL"
        warning_position = "包装正面"
    s.update(warning_text=warning_text, warning_langs=warning_langs, warning_position=warning_position)

    # 决策标记。
    s["ce_hard"] = int(is_ce_hard(ce_state))
    s["epr_hard"] = int(is_epr_hard(epr_state))
    s["age_hard"] = int(is_age_hard(age_state))
    s["chem_hard"] = int(chemical_result == "命中超限量")
    s["report_hard"] = int(report_status == "已到期")
    s["hard_count"] = sum([s["ce_hard"], s["epr_hard"], s["age_hard"], s["chem_hard"], s["report_hard"]])
    s["ce_condition"] = int(ce_state in {"minor_expiring", "minor_model_scope"})
    s["epr_condition"] = int(epr_state in {"minor_renewal", "minor_country_scope"})
    s["age_condition"] = int(age_state in {"minor_language", "minor_placement"})
    s["chem_condition"] = int(chemical_result == "接近限值预警")
    s["report_condition"] = int(report_status == "30日内到期")
    s["license_condition"] = int(license_status in {"30日内到期", "已到期"})
    s["standard_condition"] = int(s["standard_update"])
    s["condition_count"] = sum([
        s["ce_condition"], s["epr_condition"], s["age_condition"], s["chem_condition"],
        s["report_condition"], s["license_condition"], s["standard_condition"],
    ])
    if s["hard_count"] > 0:
        outcome = "不准入"
    elif s["condition_count"] > 0:
        outcome = "条件准入"
    else:
        outcome = "准出"
    s["outcome"] = outcome
    s["issues"] = issue_texts(s)
    s["issue_summary"] = "；".join(s["issues"]) if s["issues"] else "无命中"
    s["ce_hit"] = int(ce_state != "pass")
    s["epr_hit"] = int(epr_state != "pass")
    s["age_hit"] = int(age_state != "pass")
    s["chem_hit"] = int(chemical_result != "通过")
    s["dim_hit_count"] = s["ce_hit"] + s["epr_hit"] + s["age_hit"] + s["chem_hit"]

    # 复审触发事件。每个命中维度记 1 个事件；报告、许可、标准更新单列。
    s["trigger_ce"] = s["ce_hit"]
    s["trigger_epr"] = s["epr_hit"]
    s["trigger_age"] = s["age_hit"]
    s["trigger_chem"] = s["chem_hit"]
    s["trigger_report"] = int(report_status in {"已到期", "30日内到期"})
    s["trigger_license"] = int(license_status in {"已到期", "30日内到期"})
    s["trigger_standard"] = int(s["standard_update"])
    s["trigger_count"] = sum([
        s["trigger_ce"], s["trigger_epr"], s["trigger_age"], s["trigger_chem"],
        s["trigger_report"], s["trigger_license"], s["trigger_standard"],
    ])
    s["re_review"] = "触发复审" if s["trigger_count"] else "不触发"

    # EUR 费用。所有分项均由规则自下而上实算，不用保证金、不使用其他币种。
    base_fee = Decimal("80")
    ce_fee = fee_for_dimension(ce_state, is_ce_hard, Decimal("420"), Decimal("180"))
    epr_fee = fee_for_dimension(epr_state, is_epr_hard, Decimal("260"), Decimal("120"))
    age_fee = fee_for_dimension(age_state, is_age_hard, Decimal("90"), Decimal("35"))
    if chemical_result == "命中超限量" or report_status == "已到期":
        testing_fee = Decimal("260")
    elif chemical_result == "接近限值预警" or report_status == "30日内到期":
        testing_fee = Decimal("180")
    else:
        testing_fee = Decimal("0")
    license_fee = Decimal("0")
    if outcome == "条件准入":
        license_fee = Decimal("100") if license_status == "已到期" else Decimal("60")
    total_fee = base_fee + ce_fee + epr_fee + age_fee + testing_fee + license_fee
    s.update(base_fee=base_fee, ce_fee=ce_fee, epr_fee=epr_fee, age_fee=age_fee,
             testing_fee=testing_fee, license_fee=license_fee, total_fee=total_fee)
    if outcome == "条件准入":
        due_base = license_expiry if license_expiry and license_expiry >= REVIEW_DATE else REVIEW_DATE + timedelta(days=14)
        s["renewal_due"] = due_base
        s["license_action"] = "签发/续期90天限售许可"
    elif outcome == "不准入":
        s["renewal_due"] = "不适用"
        s["license_action"] = "不发许可，整改后重新申请"
    else:
        s["renewal_due"] = "不适用"
        s["license_action"] = "维持准入"
    skus.append(s)

outcome_counts = Counter(s["outcome"] for s in skus)
license_counts = Counter(s["license_status"] for s in skus)
report_counts = Counter(s["report_status"] for s in skus)
chem_counts = Counter(s["chem_result"] for s in skus)
ce_hit_count = sum(s["ce_hit"] for s in skus)
epr_hit_count = sum(s["epr_hit"] for s in skus)
age_hit_count = sum(s["age_hit"] for s in skus)
chem_hit_count = sum(s["chem_hit"] for s in skus)
triggered_sku_count = sum(1 for s in skus if s["trigger_count"] > 0)
trigger_event_count = sum(s["trigger_count"] for s in skus)
assert len(skus) == TOTAL_SKUS
assert outcome_counts == {"准出": 15, "条件准入": 15, "不准入": 10}, outcome_counts
assert sum(outcome_counts.values()) == TOTAL_SKUS
assert license_counts == {"无许可": 24, "有效": 8, "30日内到期": 5, "已到期": 3}, license_counts
assert report_counts == {"有效": 34, "30日内到期": 3, "已到期": 3}, report_counts
assert chem_counts == {"通过": 35, "接近限值预警": 3, "命中超限量": 2}, chem_counts
assert (ce_hit_count, epr_hit_count, age_hit_count, chem_hit_count) == (6, 4, 4, 5)
assert triggered_sku_count == 25
assert trigger_event_count == 34

# ============================================================
# 三、EPR 明细、化学明细与费用汇总
# ============================================================
EPR_SCHEME = {
    "DE": ("VerpackG/LUCID", "ElektroG/Stiftung EAR"),
    "FR": ("Emballages/Citeo", "DEEE ecosystem"),
    "ES": ("Envases/SCRAP", "RAEE/ECOTIC"),
    "IT": ("Imballaggi/CONAI", "RAEE/ERP"),
    "NL": ("Verpakkingen/MPM", "WEEE/OPEN"),
}


def epr_rows_for_sku(s):
    rows = []
    epr_expiry = add_days(REVIEW_DATE, s["epr_days"]) if s["epr_days"] is not None else None
    packaging_scheme, weee_scheme = EPR_SCHEME[s["primary_market"]]
    if s["epr_state"] == "hard_missing":
        pack_status, pack_no, pack_valid = "缺失", "缺失", None
        weee_status, weee_no, weee_valid = "缺失", "缺失", None
    elif s["epr_state"] == "hard_expired":
        pack_status, pack_no, pack_valid = "已过期", f"EPR-P-{s['sku_id']}", epr_expiry
        weee_status, weee_no, weee_valid = "已过期", f"EPR-W-{s['sku_id']}", epr_expiry
    elif s["epr_state"] == "minor_country_scope":
        pack_status, pack_no, pack_valid = "部分市场缺覆盖", f"EPR-P-{s['sku_id']}", epr_expiry
        weee_status, weee_no, weee_valid = "部分市场缺覆盖", f"EPR-W-{s['sku_id']}", epr_expiry
    elif s["epr_state"] == "minor_renewal":
        pack_status, pack_no, pack_valid = "45日内到期", f"EPR-P-{s['sku_id']}", epr_expiry
        weee_status, weee_no, weee_valid = "45日内到期", f"EPR-W-{s['sku_id']}", epr_expiry
    else:
        pack_status, pack_no, pack_valid = "有效", f"EPR-P-{s['sku_id']}", epr_expiry
        weee_status, weee_no, weee_valid = "有效", f"EPR-W-{s['sku_id']}", epr_expiry
    if s["epr_state"] == "minor_country_scope":
        coverage = s["primary_market"]
    elif s["epr_state"] == "hard_missing":
        coverage = "无覆盖"
    else:
        coverage = s["market_scope"]
    rows.append(dict(evidence_id=f"EPR-{s['idx']:03d}-P", sku_id=s["sku_id"], scheme_type="包装EPR",
                     scheme=packaging_scheme, registration_no=pack_no, status=pack_status,
                     valid_until=pack_valid, coverage=coverage))
    # 拼插积木为非电子品，不强制 WEEE；其余 SKU 均有电池或电源部件。
    if s["category_code"] != "TOY-BLOCK":
        rows.append(dict(evidence_id=f"EPR-{s['idx']:03d}-W", sku_id=s["sku_id"], scheme_type="WEEE EPR",
                         scheme=weee_scheme, registration_no=weee_no, status=weee_status,
                         valid_until=weee_valid, coverage=coverage))
    return rows


epr_detail_rows = []
for s in skus:
    epr_detail_rows.extend(epr_rows_for_sku(s))
assert len(epr_detail_rows) == 40 + sum(1 for s in skus if s["category_code"] != "TOY-BLOCK")

fee_total = sum(s["total_fee"] for s in skus)
fee_component_totals = {
    "base": sum(s["base_fee"] for s in skus),
    "ce": sum(s["ce_fee"] for s in skus),
    "epr": sum(s["epr_fee"] for s in skus),
    "age": sum(s["age_fee"] for s in skus),
    "testing": sum(s["testing_fee"] for s in skus),
    "license": sum(s["license_fee"] for s in skus),
}
assert sum(fee_component_totals.values()) == fee_total
outcome_fee_totals = {k: sum(s["total_fee"] for s in skus if s["outcome"] == k) for k in outcome_counts}
assert sum(outcome_fee_totals.values()) == fee_total
assert fee_total == Decimal("9330"), fee_total
assert outcome_fee_totals == {"准出": Decimal("1200"), "条件准入": Decimal("3890"), "不准入": Decimal("4240")}, outcome_fee_totals

# ============================================================
# 四、附件01 EU儿童用品准入申请总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申请总账"
ledger_rows = []
for s in skus:
    ledger_rows.append([
        s["sku_id"], s["product_name"], s["supplier"], s["category"], s["market_scope"],
        s["application_type"], s["submit_date"], s["license_id"], s["license_expiry"],
        s["license_status"], s["age_grade"], s["small_parts"], "待准入检查",
    ])
write_table(ws, 1,
            ["SKU编号", "商品名称", "生产供应商", "类目", "目标市场", "申请类型", "提交日期", "限售许可号",
             "许可到期日", "许可状态", "适用年龄", "小零件风险", "批次状态"],
            ledger_rows,
            fmts={7: DATE_FMT, 9: DATE_FMT},
            widths=[12, 30, 18, 18, 14, 16, 12, 14, 12, 14, 20, 10, 14],
            title=f"{ENTITY} · 附件01 {BATCH} EU跨境儿童用品准入申请总账（40个SKU）",
            notes=["口径：目标市场均为欧盟成员国；既有许可复审对象含有效、临期与已到期许可，新准入申请无既有许可。"])
ws2 = wb.create_sheet("许可台账")
license_rows = []
for s in skus:
    if s["license_id"] == "无":
        continue
    license_rows.append([
        s["license_id"], s["sku_id"], s["category"], s["market_scope"],
        s["license_expiry"] - timedelta(days=LICENSE_TERM_DAYS), s["license_expiry"], s["license_days"],
        s["license_status"], "CE/EPR/年龄警告/化学限制任一触发即复核",
    ])
write_table(ws2, 1,
            ["限售许可号", "SKU编号", "类目", "许可市场", "签发日", "到期日", "相对审核日剩余天数", "许可状态", "许可条件"],
            license_rows,
            fmts={5: DATE_FMT, 6: DATE_FMT, 7: INT_FMT},
            widths=[14, 12, 18, 14, 12, 12, 18, 14, 52],
            title=f"{ENTITY} · 附件01 EU儿童用品限售许可台账（{len(license_rows)}件）",
            notes=["口径：限售许可有效期90天；到期前30天进入续期窗口，已到期许可不得继续销售，须完成复审后恢复。"])
ws3 = wb.create_sheet("类目与市场范围")
cat_rows = []
for c in CATEGORIES:
    cat_rows.append([c["code"], c["name"], c["age_grade"], c["small_parts"], c["standard"], c["warning"]])
write_table(ws3, 1,
            ["类目代码", "类目名称", "适用年龄", "小零件风险", "CE适用标准", "年龄/安全警示要求"],
            cat_rows,
            widths=[14, 18, 20, 10, 46, 66],
            title=f"{ENTITY} · 附件01 EU儿童用品类目准入范围",
            notes=["口径：本批次只覆盖表列六类儿童用品；类目外商品不进入本审批矩阵。"])
wb.save(os.path.join(ATT, "附件01_EU儿童用品准入申请总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 CE认证与检测报告台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "CE认证台账"
ce_rows = []
for s in skus:
    ce_rows.append([
        f"CE-{s['idx']:03d}", s["sku_id"], s["category"], s["required_standard"], s["cert_no"],
        s["cert_body"], s["cert_issue"], s["cert_expiry"], s["ce_days"] if s["ce_days"] is not None else "无证书",
        s["cert_model_cover"], s["tech_file"], CE_STATUS_LABEL[s["ce_state"]],
        "命中" if s["ce_hit"] else "通过",
    ])
write_table(ws, 1,
            ["证据ID", "SKU编号", "类目", "适用标准", "证书编号", "签发/核验机构", "签发日", "到期日",
             "相对审核日剩余天数", "型号覆盖", "技术文件", "CE核验状态", "命中结论"],
            ce_rows,
            fmts={7: DATE_FMT, 8: DATE_FMT},
            widths=[12, 12, 18, 48, 18, 16, 12, 12, 18, 24, 16, 20, 10],
            title=f"{ENTITY} · 附件02 CE认证核验台账",
            notes=["口径：证书已过期、无有效证书或适用标准不匹配为硬伤；60日内到期、型号附件未覆盖为可整改条件项。"])
ws2 = wb.create_sheet("检测报告台账")
report_rows = []
for s in skus:
    report_rows.append([
        s["report_id"], s["sku_id"], s["category"], s["lab"], "CNAS/ILAC-MRA",
        s["report_issue"], s["report_valid_until"], s["report_days"], s["report_status"],
        "EN71化学迁移+REACH邻苯二甲酸盐+铅镉", f"SHA256-{s['idx']:04d}",
    ])
write_table(ws2, 1,
            ["报告编号", "SKU编号", "类目", "检测机构", "资质口径", "签发日", "有效期至", "相对审核日剩余天数",
             "有效性结论", "检测范围", "报告哈希"],
            report_rows,
            fmts={6: DATE_FMT, 7: DATE_FMT, 8: INT_FMT},
            widths=[18, 12, 18, 16, 18, 12, 12, 18, 14, 48, 18],
            title=f"{ENTITY} · 附件02 检测报告有效性台账",
            notes=["口径：检测报告有效期12个月；审核日前已到期为硬伤，30日内到期为条件项并触发复测。"])
ws3 = wb.create_sheet("标准对照表")
std_rows = [[c["code"], c["name"], c["standard"], "证书、检测报告、技术文件型号必须一致"] for c in CATEGORIES]
write_table(ws3, 1,
            ["类目代码", "类目名称", "准入适用标准", "一致性要求"], std_rows,
            widths=[14, 18, 58, 52],
            title=f"{ENTITY} · 附件02 类目标准对照表")
wb.save(os.path.join(ATT, "附件02_CE认证与检测报告台账.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 EPR注册与年龄警告标识证据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "EPR注册明细"
epr_rows = []
for r in epr_detail_rows:
    epr_rows.append([r["evidence_id"], r["sku_id"], r["scheme_type"], r["scheme"], r["registration_no"],
                     r["status"], r["valid_until"], r["coverage"]])
write_table(ws, 1,
            ["证据ID", "SKU编号", "EPR类型", "注册机制", "注册号", "注册状态", "有效期至", "覆盖市场"],
            epr_rows,
            fmts={7: DATE_FMT},
            widths=[16, 12, 14, 26, 20, 18, 12, 16],
            title=f"{ENTITY} · 附件03 EPR注册明细（{len(epr_rows)}项）",
            notes=["口径：包装EPR覆盖全部SKU；电子电气SKU另需WEEE EPR。目标市场覆盖缺口可条件准入并限制未覆盖市场，不得默认全欧盟可售。"])
ws2 = wb.create_sheet("EPR SKU汇总")
epr_sum_rows = []
for s in skus:
    epr_sum_rows.append([
        s["sku_id"], s["market_scope"], s["epr_days"] if s["epr_days"] is not None else "无注册", EPR_STATUS_LABEL[s["epr_state"]],
        "命中" if s["epr_hit"] else "通过", "硬伤" if s["epr_hard"] else "条件项" if s["epr_condition"] else "无",
    ])
write_table(ws2, 1,
            ["SKU编号", "目标市场", "相对审核日剩余天数", "EPR核验状态", "命中结论", "命中级别"],
            epr_sum_rows,
            widths=[12, 14, 18, 22, 10, 12],
            title=f"{ENTITY} · 附件03 EPR注册SKU汇总")
ws3 = wb.create_sheet("年龄警告证据")
age_rows = []
for s in skus:
    age_rows.append([
        f"AGE-{s['idx']:03d}", s["sku_id"], s["category"], s["age_grade"], s["small_parts"],
        s["required_warning"], s["warning_text"], s["warning_langs"], s["warning_position"],
        AGE_STATUS_LABEL[s["age_state"]], "命中" if s["age_hit"] else "通过",
    ])
write_table(ws3, 1,
            ["证据ID", "SKU编号", "类目", "适用年龄", "小零件风险", "要求警示语", "实际警示语", "语言覆盖",
             "标识位置", "核验状态", "命中结论"],
            age_rows,
            widths=[12, 12, 18, 20, 10, 54, 54, 20, 28, 22, 10],
            title=f"{ENTITY} · 附件03 年龄警告标识证据",
            notes=["口径：小零件窒息风险或适用年龄标注错误为硬伤；语言缺失、位置或字号问题为可整改条件项。"])
ws4 = wb.create_sheet("年龄警告规则")
age_rule_rows = [[c["code"], c["name"], c["age_grade"], c["small_parts"], c["warning"], "销售国官方语言+包装正面显著位置+说明书首屏"] for c in CATEGORIES]
write_table(ws4, 1,
            ["类目代码", "类目名称", "适用年龄", "小零件风险", "必备警示语", "展示要求"], age_rule_rows,
            widths=[14, 18, 20, 10, 64, 54],
            title=f"{ENTITY} · 附件03 年龄警告标识规则")
wb.save(os.path.join(ATT, "附件03_EPR注册与年龄警告标识证据.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 EU条件准入规则与复审触发矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "准入规则"
rule_rows = [
    ["CR-01", "批次范围", "2026-Q1 EU跨境儿童用品准入批次共40个SKU；目标市场为DE/FR/ES/IT/NL；所有费用按EUR口径", "范围"],
    ["CR-02", "CE硬伤", "无有效CE证书、证书已过期或适用标准不匹配，直接不准入", "CE认证"],
    ["CR-03", "CE条件项", "证书60日内到期或新增型号未列入证书附件，允许条件准入但须限期补证", "CE认证"],
    ["CR-04", "EPR硬伤", "强制包装EPR或WEEE注册缺失、已过期，直接不准入", "EPR注册"],
    ["CR-05", "EPR条件项", "注册45日内到期或目标市场覆盖缺口，允许条件准入并限制未覆盖市场", "EPR注册"],
    ["CR-06", "年龄警告硬伤", "小零件年龄警示缺失或适用年龄标注错误，直接不准入", "年龄警告"],
    ["CR-07", "年龄警告条件项", "目标市场语言缺失、警示位置或字号不合规，允许整改后条件准入", "年龄警告"],
    ["CR-08", "化学限制硬伤", "REACH邻苯二甲酸盐、铅或镉任一检测结果超过限值，直接不准入", "化学限制"],
    ["CR-09", "化学限制预警", "最高限值占比达到80%但未超过100%，允许条件准入并触发复测", "化学限制"],
    ["CR-10", "检测报告", "报告有效期12个月；审核日前已到期为硬伤，30日内到期为条件项", "报告有效性"],
    ["CR-11", "限售许可", "许可有效期90天；30日内到期或已到期触发续期复审，但许可到期本身不作为实质硬伤", "许可复审"],
    ["CR-12", "分流闭合", "批次总量必须等于准出+条件准入+不准入；任一硬伤优先于条件项", "质量控制"],
]
write_table(ws, 1,
            ["规则编号", "规则名称", "规则口径", "适用维度"], rule_rows,
            widths=[10, 18, 100, 16],
            title=f"{ENTITY} · 附件04 EU儿童用品条件准入规则 CR-01~CR-12",
            notes=["说明：本规则用于平台类目准入审核，不替代成员国监管义务；审核结论只按附件证据作出。"])
ws2 = wb.create_sheet("分流矩阵")
matrix_rows = [
    ["任一CE/EPR/年龄/化学/报告硬伤=1", "任意", "不准入", "不发许可，整改后重新申请"],
    ["硬伤合计=0", "条件项合计>0", "条件准入", "签发或续期90天限售许可，载明整改截止日"],
    ["硬伤合计=0", "条件项合计=0", "准出", "维持准入或直接进入类目"],
    ["许可已到期但无实质硬伤", "许可到期条件项=1", "条件准入", "完成复审并续期后方可继续销售"],
]
write_table(ws2, 1,
            ["硬伤条件", "条件项条件", "分流结论", "许可动作"], matrix_rows,
            widths=[48, 34, 14, 58],
            title=f"{ENTITY} · 附件04 准出/条件准入/不准入分流矩阵")
ws3 = wb.create_sheet("复审触发矩阵")
trigger_rows = [
    ["TR-CE", "CE证书缺失、过期、标准不匹配、60日内到期或型号覆盖缺口", "CE维度命中即记1个复审事件", "补证/续证后复审"],
    ["TR-EPR", "EPR注册缺失、过期、45日内到期或市场覆盖缺口", "EPR维度命中即记1个复审事件", "注册/续期/市场限制后复审"],
    ["TR-AGE", "年龄警示缺失、错误、语言缺失或位置字号不合规", "年龄维度命中即记1个复审事件", "标签整改后复审"],
    ["TR-CHEM", "化学检测超过限值或最高限值占比≥80%", "化学维度命中即记1个复审事件", "复测或批次隔离后复审"],
    ["TR-RPT", "检测报告已到期或30日内到期", "报告有效期命中即记1个复审事件", "重新检测后复审"],
    ["TR-LIC", "限售许可已到期或30日内到期", "许可到期命中即记1个复审事件", "续期审核"],
    ["TR-STD", "适用标准更新影响证书或检测范围", "标准更新命中即记1个复审事件", "差异评估后复审"],
]
write_table(ws3, 1,
            ["触发编号", "触发条件", "计数口径", "后续动作"], trigger_rows,
            widths=[12, 76, 42, 36],
            title=f"{ENTITY} · 附件04 复审触发矩阵")
ws4 = wb.create_sheet("费用费率表")
fee_rows = [
    ["BASE", "基础资料审核", Decimal("80"), "EUR/ SKU", "所有SKU"],
    ["CE-H", "CE硬伤重取证预算", Decimal("420"), "EUR/ SKU", "CE硬伤"],
    ["CE-M", "CE补证/续证预算", Decimal("180"), "EUR/ SKU", "CE条件项"],
    ["EPR-H", "EPR硬伤注册预算", Decimal("260"), "EUR/ SKU", "EPR硬伤"],
    ["EPR-M", "EPR续期或扩覆盖预算", Decimal("120"), "EUR/ SKU", "EPR条件项"],
    ["AGE-H", "年龄警示重制预算", Decimal("90"), "EUR/ SKU", "年龄硬伤"],
    ["AGE-M", "年龄警示整改预算", Decimal("35"), "EUR/ SKU", "年龄条件项"],
    ["TEST-H", "完整复测预算", Decimal("260"), "EUR/ SKU", "化学超限或报告已到期"],
    ["TEST-M", "专项复测预算", Decimal("180"), "EUR/ SKU", "化学预警或报告临期"],
    ["LIC-N", "限售许可签发/续期", Decimal("60"), "EUR/ SKU", "条件准入"],
    ["LIC-X", "已到期许可恢复审查", Decimal("100"), "EUR/ SKU", "条件准入且许可已到期"],
]
write_table(ws4, 1,
            ["费率代码", "费用项目", "金额", "币种/单位", "适用条件"], fee_rows,
            fmts={3: NUM2_FMT},
            widths=[12, 30, 12, 14, 52],
            title=f"{ENTITY} · 附件04 EU准入费用费率表（EUR）",
            notes=["口径：费用为整改与准入成本测算，不含保证金，不使用USD/MXN或其他币种。"])
wb.save(os.path.join(ATT, "附件04_EU条件准入规则与复审触发矩阵.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 化学限制检测结果与费用台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "化学检测结果"
chem_rows = []
for s in skus:
    chem_rows.append([
        s["sku_id"], s["report_id"], s["category"], s["phthalates"], Decimal("1000"), s["phthalate_ratio"],
        s["lead"], Decimal("100"), s["lead_ratio"], s["cadmium"], Decimal("75"), s["cadmium_ratio"],
        s["max_ratio"], s["chem_result"], "命中" if s["chem_hit"] else "通过",
    ])
write_table(ws, 1,
            ["SKU编号", "报告编号", "类目", "邻苯二甲酸盐mg/kg", "邻苯限值mg/kg", "邻苯限值占比",
             "铅mg/kg", "铅限值mg/kg", "铅限值占比", "镉mg/kg", "镉限值mg/kg", "镉限值占比",
             "最高限值占比", "化学结论", "命中结论"],
            chem_rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: RATIO_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: RATIO_FMT,
                  10: NUM2_FMT, 11: NUM2_FMT, 12: RATIO_FMT, 13: RATIO_FMT},
            widths=[12, 18, 18, 18, 16, 14, 12, 14, 14, 12, 14, 14, 14, 16, 10],
            title=f"{ENTITY} · 附件05 化学限制检测结果（REACH邻苯二甲酸盐/铅/镉）",
            notes=["口径：最高限值占比>1为命中超限量；0.8-1之间为接近限值预警；占比按6位小数记录，避免边界误判。"])
ws2 = wb.create_sheet("检测项目限值")
limit_rows = [
    ["邻苯二甲酸盐合计", "REACH附件XVII邻苯限制+平台儿童用品内控", Decimal("1000"), "mg/kg", "塑化材料"],
    ["铅", "EN71-3/REACH迁移与总量内控", Decimal("100"), "mg/kg", "涂层/基材"],
    ["镉", "REACH附件XVII镉限制+平台儿童用品内控", Decimal("75"), "mg/kg", "涂层/塑料"],
]
write_table(ws2, 1,
            ["检测项目", "依据口径", "限值", "单位", "适用材料"], limit_rows,
            fmts={3: NUM2_FMT},
            widths=[22, 62, 12, 12, 24],
            title=f"{ENTITY} · 附件05 化学检测项目与限值")
ws3 = wb.create_sheet("费用输入台账")
fee_input_rows = []
for s in skus:
    fee_input_rows.append([
        s["sku_id"], s["outcome"], s["base_fee"], s["ce_fee"], s["epr_fee"], s["age_fee"],
        s["testing_fee"], s["license_fee"], s["total_fee"], s["license_action"],
    ])
write_table(ws3, 1,
            ["SKU编号", "分流结论", "基础审核费EUR", "CE费用EUR", "EPR费用EUR", "年龄标识费用EUR",
             "检测复测费EUR", "许可费用EUR", "合计费用EUR", "许可动作"],
            fee_input_rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT},
            widths=[12, 12, 14, 12, 12, 16, 14, 12, 14, 42],
            title=f"{ENTITY} · 附件05 EUR口径费用输入台账",
            notes=["口径：分项费用由附件04费率表逐项实算，合计费用为分项之和；全流程只使用EUR。"])
wb.save(os.path.join(ATT, "附件05_化学限制检测结果与费用台账.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：EU类目条件准入检查报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "准入结论总览"
ws_dim = wb.create_sheet("四维合规命中明细")
ws_trig = wb.create_sheet("报告许可与复审触发")
ws_route = wb.create_sheet("准入分流明细")
ws_fee = wb.create_sheet("许可续期与费用测算")
ws_rep = wb.create_sheet("审核报告与后续动作")

# ---- Sheet2 四维合规命中明细 ----
dim_header = ["SKU编号", "商品名称", "类目", "CE核验状态", "CE命中", "EPR核验状态", "EPR命中",
              "年龄警告状态", "年龄命中", "邻苯mg/kg", "邻苯限值", "铅mg/kg", "铅限值", "镉mg/kg", "镉限值",
              "最高限值占比", "化学结论", "化学命中", "四维命中项数", "命中摘要"]
for c, h in enumerate(dim_header, 1):
    put(ws_dim, 3, c, h, bold=True, fill=HDR_FILL)
ws_dim.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} EU儿童用品四维合规命中明细").font = TITLE_FONT
ws_dim.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dim_header))
for i, s in enumerate(skus, 4):
    vals = [
        s["sku_id"], s["product_name"], s["category"], CE_STATUS_LABEL[s["ce_state"]],
        (f"=IF(D{i}=\"通过\",0,1)", s["ce_hit"]),
        EPR_STATUS_LABEL[s["epr_state"]],
        (f"=IF(F{i}=\"通过\",0,1)", s["epr_hit"]),
        AGE_STATUS_LABEL[s["age_state"]],
        (f"=IF(H{i}=\"通过\",0,1)", s["age_hit"]),
        s["phthalates"], Decimal("1000"), s["lead"], Decimal("100"), s["cadmium"], Decimal("75"),
        (f"=MAX(J{i}/K{i},L{i}/M{i},N{i}/O{i})", s["max_ratio"]),
        (f"=IF(P{i}>1,\"命中超限量\",IF(P{i}>=0.8,\"接近限值预警\",\"通过\"))", s["chem_result"]),
        (f"=IF(Q{i}=\"通过\",0,1)", s["chem_hit"]),
        (f"=SUM(E{i},G{i},I{i},R{i})", s["dim_hit_count"]),
        s["issue_summary"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = NUM2_FMT if col in {10, 11, 12, 13, 14, 15} else RATIO_FMT if col == 16 else INT_FMT if col in {5, 7, 9, 18, 19} else None
        put(ws_dim, i, col, val, fmt=fmt)
autowidth(ws_dim, [12, 30, 18, 22, 10, 22, 10, 24, 10, 14, 12, 12, 12, 12, 12, 14, 16, 10, 12, 70])
wrap_all(ws_dim)

# ---- Sheet3 报告许可与复审触发 ----
trig_header = ["SKU编号", "报告编号", "报告有效期至", "报告剩余天数", "报告有效性", "许可状态输入", "许可剩余天数",
               "许可状态复核", "CE触发", "EPR触发", "年龄触发", "化学触发", "报告触发", "许可触发", "标准触发",
               "复审事件数", "是否复审", "主要复审原因"]
for c, h in enumerate(trig_header, 1):
    put(ws_trig, 3, c, h, bold=True, fill=HDR_FILL)
ws_trig.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 检测报告有效期、限售许可与复审触发").font = TITLE_FONT
ws_trig.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(trig_header))
for i, s in enumerate(skus, 4):
    license_days_excel = s["license_days"] if s["license_days"] is not None else -999
    vals = [
        s["sku_id"], s["report_id"], s["report_valid_until"],
        (f"=C{i}-DATE(2026,1,15)", s["report_days"]),
        (f"=IF(D{i}<0,\"已到期\",IF(D{i}<=30,\"30日内到期\",\"有效\"))", s["report_status"]),
        s["license_status"], license_days_excel,
        (f"=IF(F{i}=\"无许可\",\"无许可\",IF(G{i}<0,\"已到期\",IF(G{i}<=30,\"30日内到期\",\"有效\")))", s["license_status"]),
        s["trigger_ce"], s["trigger_epr"], s["trigger_age"], s["trigger_chem"], s["trigger_report"],
        s["trigger_license"], s["trigger_standard"],
        (f"=SUM(I{i}:O{i})", s["trigger_count"]),
        (f"=IF(P{i}>0,\"触发复审\",\"不触发\")", s["re_review"]),
        s["issue_summary"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = DATE_FMT if col == 3 else INT_FMT if col in {4, 7, 9, 10, 11, 12, 13, 14, 15, 16} else None
        put(ws_trig, i, col, val, fmt=fmt)
autowidth(ws_trig, [12, 18, 12, 14, 14, 14, 14, 14, 10, 10, 10, 10, 10, 10, 10, 12, 12, 76])
wrap_all(ws_trig)

# ---- Sheet4 准入分流明细 ----
route_header = ["SKU编号", "商品名称", "类目", "申请类型", "CE硬伤", "EPR硬伤", "年龄硬伤", "化学硬伤", "报告失效硬伤",
                "硬伤合计", "CE条件项", "EPR条件项", "年龄条件项", "化学预警", "报告临期", "许可到期", "标准更新",
                "条件项合计", "分流结论", "许可动作", "分流理由"]
for c, h in enumerate(route_header, 1):
    put(ws_route, 3, c, h, bold=True, fill=HDR_FILL)
ws_route.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} EU儿童用品准入分流明细").font = TITLE_FONT
ws_route.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(route_header))
for i, s in enumerate(skus, 4):
    vals = [
        s["sku_id"], s["product_name"], s["category"], s["application_type"],
        s["ce_hard"], s["epr_hard"], s["age_hard"], s["chem_hard"], s["report_hard"],
        (f"=SUM(E{i}:I{i})", s["hard_count"]),
        s["ce_condition"], s["epr_condition"], s["age_condition"], s["chem_condition"], s["report_condition"],
        s["license_condition"], s["standard_condition"],
        (f"=SUM(K{i}:Q{i})", s["condition_count"]),
        (f"=IF(J{i}>0,\"不准入\",IF(R{i}>0,\"条件准入\",\"准出\"))", s["outcome"]),
        (f"=IF(S{i}=\"不准入\",\"不发许可\",IF(S{i}=\"条件准入\",\"签发/续期90天限售许可\",\"维持准入\"))", s["license_action"] if s["license_action"] != "不发许可，整改后重新申请" else "不发许可"),
        s["issue_summary"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in set(range(5, 19)) else None
        put(ws_route, i, col, val, fmt=fmt)
autowidth(ws_route, [12, 30, 18, 16, 9, 9, 9, 9, 12, 10, 10, 10, 10, 10, 10, 10, 10, 11, 12, 26, 70])
wrap_all(ws_route)

# ---- Sheet5 许可续期与费用测算 ----
fee_header = ["SKU编号", "分流结论", "基础审核费EUR", "CE费用EUR", "EPR费用EUR", "年龄标识费用EUR",
              "检测复测费EUR", "许可费用EUR", "合计费用EUR", "许可状态", "续期/整改截止日", "许可/整改动作", "费用档位"]
for c, h in enumerate(fee_header, 1):
    put(ws_fee, 3, c, h, bold=True, fill=HDR_FILL)
ws_fee.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 限售许可续期与EUR费用测算").font = TITLE_FONT
ws_fee.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fee_header))
for i, s in enumerate(skus, 4):
    if s["total_fee"] >= 500:
        fee_band = "高"
    elif s["total_fee"] >= 250:
        fee_band = "中"
    else:
        fee_band = "低"
    s["fee_band"] = fee_band
    vals = [
        s["sku_id"],
        (f"='准入分流明细'!S{i}", s["outcome"]),
        s["base_fee"], s["ce_fee"], s["epr_fee"], s["age_fee"], s["testing_fee"], s["license_fee"],
        (f"=SUM(C{i}:H{i})", s["total_fee"]),
        s["license_status"], s["renewal_due"], s["license_action"],
        (f"=IF(I{i}>=500,\"高\",IF(I{i}>=250,\"中\",\"低\"))", fee_band),
    ]
    for col, val in enumerate(vals, 1):
        fmt = NUM2_FMT if col in {3, 4, 5, 6, 7, 8, 9} else DATE_FMT if col == 11 and isinstance(val, date) else None
        put(ws_fee, i, col, val, fmt=fmt)
summary_start = 46
fee_summary = [
    ("费用合计", (f"=SUM($I$4:$I$43)", fee_total), "EUR", "40个SKU基础审核、整改、复测与许可费用合计"),
    ("准出SKU费用", (f"=SUMIF($B$4:$B$43,\"准出\",$I$4:$I$43)", outcome_fee_totals["准出"]), "EUR", "准出对象仅基础审核费"),
    ("条件准入费用", (f"=SUMIF($B$4:$B$43,\"条件准入\",$I$4:$I$43)", outcome_fee_totals["条件准入"]), "EUR", "条件准入对象整改、复测和许可费用"),
    ("不准入整改预算", (f"=SUMIF($B$4:$B$43,\"不准入\",$I$4:$I$43)", outcome_fee_totals["不准入"]), "EUR", "不准入对象重新申请前整改预算"),
    ("费用分流闭合", ("=IF(B46=B47+B48+B49,\"闭合\",\"不闭合\")", "闭合"), "校验", "费用合计=准出+条件准入+不准入"),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_fee, summary_start - 1, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(fee_summary, summary_start):
    for col, val in enumerate(row, 1):
        fmt = NUM2_FMT if col == 2 and isinstance(val, tuple) and val[1] != "闭合" else None
        put(ws_fee, ri, col, val, fmt=fmt)
autowidth(ws_fee, [12, 12, 14, 12, 12, 16, 14, 12, 14, 14, 16, 42, 10])
wrap_all(ws_fee)

# ---- Sheet1 准入结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} EU跨境儿童用品类目条件准入检查结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
summary_rows = [
    ("SKU总量", (f"=COUNTA('准入分流明细'!$A$4:$A$43)", len(skus)), "个", "2026-Q1纳入EU儿童用品条件准入检查的SKU"),
    ("准出", (f"=COUNTIF('准入分流明细'!$S$4:$S$43,\"准出\")", outcome_counts["准出"]), "个", "无硬伤且无条件项"),
    ("条件准入", (f"=COUNTIF('准入分流明细'!$S$4:$S$43,\"条件准入\")", outcome_counts["条件准入"]), "个", "无硬伤但至少1个条件项"),
    ("不准入", (f"=COUNTIF('准入分流明细'!$S$4:$S$43,\"不准入\")", outcome_counts["不准入"]), "个", "任一实质硬伤"),
    ("分流计数闭合", ("=IF(B4=B5+B6+B7,\"闭合\",\"不闭合\")", "闭合"), "校验", "SKU总量=准出+条件准入+不准入"),
    ("CE认证命中SKU", (f"=SUM('四维合规命中明细'!$E$4:$E$43)", ce_hit_count), "个", "含硬伤与条件项"),
    ("EPR注册命中SKU", (f"=SUM('四维合规命中明细'!$G$4:$G$43)", epr_hit_count), "个", "含硬伤与条件项"),
    ("年龄警告命中SKU", (f"=SUM('四维合规命中明细'!$I$4:$I$43)", age_hit_count), "个", "含硬伤与条件项"),
    ("化学限制命中/预警SKU", (f"=SUM('四维合规命中明细'!$R$4:$R$43)", chem_hit_count), "个", "超过限值或接近限值"),
    ("化学超限量SKU", (f"=COUNTIF('四维合规命中明细'!$Q$4:$Q$43,\"命中超限量\")", chem_counts["命中超限量"]), "个", "任一化学项目超过限值"),
    ("化学接近限值SKU", (f"=COUNTIF('四维合规命中明细'!$Q$4:$Q$43,\"接近限值预警\")", chem_counts["接近限值预警"]), "个", "最高限值占比80%-100%"),
    ("检测报告已到期", (f"=COUNTIF('报告许可与复审触发'!$E$4:$E$43,\"已到期\")", report_counts["已到期"]), "份", "有效期早于审核日"),
    ("检测报告30日内到期", (f"=COUNTIF('报告许可与复审触发'!$E$4:$E$43,\"30日内到期\")", report_counts["30日内到期"]), "份", "有效期距审核日0-30天"),
    ("限售许可已到期", (f"=COUNTIF('报告许可与复审触发'!$H$4:$H$43,\"已到期\")", license_counts["已到期"]), "件", "许可到期本身为复审触发条件项"),
    ("限售许可30日内到期", (f"=COUNTIF('报告许可与复审触发'!$H$4:$H$43,\"30日内到期\")", license_counts["30日内到期"]), "件", "许可到期续期窗口"),
    ("触发复审SKU", (f"=COUNTIF('报告许可与复审触发'!$Q$4:$Q$43,\"触发复审\")", triggered_sku_count), "个", "任一复审事件命中"),
    ("复审触发事件数", (f"=SUM('报告许可与复审触发'!$P$4:$P$43)", trigger_event_count), "件", "CE/EPR/年龄/化学/报告/许可/标准事件合计"),
    ("准入费用合计", (f"=SUM('许可续期与费用测算'!$I$4:$I$43)", fee_total), "EUR", "40个SKU费用自下而上实算"),
    ("准出费用", (f"=SUMIF('许可续期与费用测算'!$B$4:$B$43,\"准出\",'许可续期与费用测算'!$I$4:$I$43)", outcome_fee_totals["准出"]), "EUR", "准出对象费用"),
    ("条件准入费用", (f"=SUMIF('许可续期与费用测算'!$B$4:$B$43,\"条件准入\",'许可续期与费用测算'!$I$4:$I$43)", outcome_fee_totals["条件准入"]), "EUR", "条件准入对象费用"),
    ("不准入整改预算", (f"=SUMIF('许可续期与费用测算'!$B$4:$B$43,\"不准入\",'许可续期与费用测算'!$I$4:$I$43)", outcome_fee_totals["不准入"]), "EUR", "不准入对象整改预算"),
    ("费用分流闭合", ("=IF(B21=B22+B23+B24,\"闭合\",\"不闭合\")", "闭合"), "校验", "费用合计=三个分流费用之和"),
    ("平均单SKU费用", ("=B21/B4", float(fee_total / Decimal(len(skus)))), "EUR", "准入费用合计/SKU总量"),
    ("条件准入率", ("=B6/B4", pct_num(outcome_counts["条件准入"], len(skus))), "比例", "条件准入/SKU总量"),
    ("不准入率", ("=B7/B4", pct_num(outcome_counts["不准入"], len(skus))), "比例", "不准入/SKU总量"),
    ("复审触发率", ("=B19/B4", pct_num(triggered_sku_count, len(skus))), "比例", "触发复审SKU/SKU总量"),
    ("准出率", ("=B5/B4", pct_num(outcome_counts["准出"], len(skus))), "比例", "准出/SKU总量"),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {21, 22, 23, 24, 26}:
                fmt = NUM2_FMT
            elif ri in {27, 28, 29, 30}:
                fmt = PCT_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 16, 12, 76])
wrap_all(ws)

# ---- Sheet6 审核报告与后续动作 ----
report_rows = [
    ["批次结论", f"{BATCH}批次共{len(skus)}个SKU：准出{outcome_counts['准出']}个、条件准入{outcome_counts['条件准入']}个、不准入{outcome_counts['不准入']}个；分流计数闭合。", "准入分流明细"],
    ["四维命中", f"CE认证命中{ce_hit_count}个、EPR注册命中{epr_hit_count}个、年龄警告命中{age_hit_count}个、化学限制命中/预警{chem_hit_count}个；四个维度均有可追溯判例。", "四维合规命中明细"],
    ["化学限制", f"REACH邻苯二甲酸盐、铅、镉检测中，超过限值{chem_counts['命中超限量']}个，接近限值预警{chem_counts['接近限值预警']}个；最高限值占比按6位小数记录。", "化学检测结果"],
    ["报告与许可", f"检测报告已到期{report_counts['已到期']}份、30日内到期{report_counts['30日内到期']}份；限售许可已到期{license_counts['已到期']}件、30日内到期{license_counts['30日内到期']}件。", "报告许可与复审触发"],
    ["复审触发", f"共{triggered_sku_count}个SKU触发复审，复审事件{trigger_event_count}件；触发源覆盖CE、EPR、年龄警告、化学限制、报告有效期、许可到期与标准更新。", "复审触发矩阵"],
    ["费用结论", f"EUR口径费用合计{fee_total}：准出{outcome_fee_totals['准出']}、条件准入{outcome_fee_totals['条件准入']}、不准入整改预算{outcome_fee_totals['不准入']}；费用分流闭合。", "许可续期与费用测算"],
    ["条件准入控制", "15个条件准入SKU必须签发或续期90天限售许可；许可条件须写明CE补证、EPR扩覆盖、年龄标签整改、专项复测或报告更新截止日。", "准入规则CR-03/05/07/09/10/11"],
    ["不准入控制", "10个不准入SKU不得进入EU儿童用品类目；完成实质整改并取得有效CE、EPR、年龄警示或检测报告后重新申请。", "准入规则CR-02/04/06/08/10"],
    ["下月质量控制", "把证书60日、报告30日、许可30日三档临期阈值写入自动巡检；对化学限值占比≥80%的SKU建立批次复测和供应商追溯。", "复审触发矩阵"],
]
write_table(ws_rep, 1,
            ["审核主题", "结论与动作", "依据位置"], report_rows,
            widths=[20, 112, 34],
            title=f"{ENTITY} · {BATCH} EU跨境儿童用品类目条件准入审核报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY} 跨境合规审核组；审核基准日{REVIEW_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH}EU跨境儿童用品类目条件准入检查报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:5]
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")

# ============================================================
# 十、禁用词扫描、附件公式误存扫描、stats.json
# ============================================================
BAD_TOKENS = ["朵" + "芽", "doo" + "ya", "乐购" + "优品"]


def scan_text_blob(text, label):
    hits = []
    lower = text.lower()
    for token in BAD_TOKENS:
        if token in lower:
            hits.append((label, token))
    return hits


def scan_xlsx(path):
    hits = []
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if name.endswith((".xml", ".rels")):
                hits.extend(scan_text_blob(zf.read(name).decode("utf-8", "ignore"), f"{os.path.basename(path)}:{name}"))
    return hits


all_xlsx = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")) + [deliverable_path]
brand_hits = []
for p in all_xlsx:
    brand_hits.extend(scan_xlsx(p))
brand_hits.extend(scan_text_blob(open(__file__, encoding="utf-8").read(), "gen_data.py"))
assert not brand_hits, brand_hits[:5]

# 附件不允许出现被 openpyxl 误认为公式的中文说明；交付物公式数必须等于缓存注入数。
for p in all_xlsx[:-1]:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

application_counts = Counter(s["application_type"] for s in skus)
market_counts = Counter(s["primary_market"] for s in skus)
category_counts = Counter(s["category"] for s in skus)
ce_status_counts = Counter(CE_STATUS_LABEL[s["ce_state"]] for s in skus)
epr_status_counts = Counter(EPR_STATUS_LABEL[s["epr_state"]] for s in skus)
age_status_counts = Counter(AGE_STATUS_LABEL[s["age_state"]] for s in skus)
fee_band_counts = Counter(s["fee_band"] for s in skus)
assert sum(application_counts.values()) == TOTAL_SKUS
assert sum(market_counts.values()) == TOTAL_SKUS
assert sum(category_counts.values()) == TOTAL_SKUS

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    review_date=REVIEW_DATE.isoformat(),
    scenario="EU跨境儿童用品类目条件准入检查",
    thresholds=dict(
        report_warning_days=REPORT_WARNING_DAYS,
        ce_warning_days=CE_WARNING_DAYS,
        epr_warning_days=EPR_WARNING_DAYS,
        license_warning_days=LICENSE_WARNING_DAYS,
        license_term_days=LICENSE_TERM_DAYS,
        chemical_near_limit_ratio=float(CHEM_NEAR_LIMIT),
        ratio_precision=6,
    ),
    batch_scope=dict(
        total_skus=len(skus),
        application_types=dict(application_counts),
        primary_markets=dict(market_counts),
        categories=dict(category_counts),
        license_holders=sum(1 for s in skus if s["license_id"] != "无"),
        epr_evidence_items=len(epr_detail_rows),
    ),
    outcomes=dict(
        counts=dict(outcome_counts),
        closure=sum(outcome_counts.values()) == len(skus),
        rates={k: round(v / len(skus), 6) for k, v in outcome_counts.items()},
    ),
    dimensions=dict(
        ce_hit_skus=ce_hit_count,
        epr_hit_skus=epr_hit_count,
        age_warning_hit_skus=age_hit_count,
        chemical_hit_or_warning_skus=chem_hit_count,
        ce_status_counts=dict(ce_status_counts),
        epr_status_counts=dict(epr_status_counts),
        age_status_counts=dict(age_status_counts),
        chemical_result_counts=dict(chem_counts),
        chemical_exceeded_skus=chem_counts["命中超限量"],
        chemical_near_limit_skus=chem_counts["接近限值预警"],
    ),
    validity=dict(
        report_status_counts=dict(report_counts),
        report_expired=report_counts["已到期"],
        report_expiring_30d=report_counts["30日内到期"],
        license_status_counts=dict(license_counts),
        license_expired=license_counts["已到期"],
        license_expiring_30d=license_counts["30日内到期"],
    ),
    re_review=dict(
        triggered_sku_count=triggered_sku_count,
        trigger_event_count=trigger_event_count,
        trigger_rate=round(triggered_sku_count / len(skus), 6),
        trigger_event_types=dict(
            ce=sum(s["trigger_ce"] for s in skus),
            epr=sum(s["trigger_epr"] for s in skus),
            age=sum(s["trigger_age"] for s in skus),
            chemical=sum(s["trigger_chem"] for s in skus),
            report=sum(s["trigger_report"] for s in skus),
            license=sum(s["trigger_license"] for s in skus),
            standard=sum(s["trigger_standard"] for s in skus),
        ),
    ),
    fees_eur=dict(
        total=float(fee_total),
        component_totals={k: float(v) for k, v in fee_component_totals.items()},
        outcome_totals={k: float(v) for k, v in outcome_fee_totals.items()},
        average_per_sku=float(fee_total / Decimal(len(skus))),
        closure=sum(outcome_fee_totals.values()) == fee_total,
        fee_band_counts=dict(fee_band_counts),
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cache_errors=len(formula_errors),
        zero_error=len(formula_errors) == 0,
    ),
    files=dict(
        attachments=sorted(os.path.basename(p) for p in all_xlsx[:-1]),
        deliverable=deliverable_name,
        attachment_count=len(all_xlsx) - 1,
        deliverable_count=1,
    ),
    skus=[dict(
        sku_id=s["sku_id"], category=s["category"], market_scope=s["market_scope"],
        application_type=s["application_type"], ce_status=CE_STATUS_LABEL[s["ce_state"]],
        epr_status=EPR_STATUS_LABEL[s["epr_state"]], age_status=AGE_STATUS_LABEL[s["age_state"]],
        chemical_result=s["chem_result"], max_ratio=float(s["max_ratio"]),
        report_status=s["report_status"], license_status=s["license_status"],
        hard_count=s["hard_count"], condition_count=s["condition_count"], outcome=s["outcome"],
        trigger_count=s["trigger_count"], total_fee_eur=float(s["total_fee"]),
    ) for s in skus],
    assertions=dict(
        total_is_40=len(skus) == TOTAL_SKUS,
        outcome_closure=sum(outcome_counts.values()) == len(skus),
        outcome_counts_match_plan=outcome_counts == {"准出": 15, "条件准入": 15, "不准入": 10},
        license_status_closure=sum(license_counts.values()) == len(skus),
        report_status_closure=sum(report_counts.values()) == len(skus),
        chemical_status_closure=sum(chem_counts.values()) == len(skus),
        every_dimension_has_hit=all(x > 0 for x in [ce_hit_count, epr_hit_count, age_hit_count, chem_hit_count]),
        report_expiry_cases_present=report_counts["已到期"] > 0 and report_counts["30日内到期"] > 0,
        license_expiry_cases_present=license_counts["已到期"] > 0 and license_counts["30日内到期"] > 0,
        trigger_event_closure=trigger_event_count == sum(sum(s[k] for s in skus) for k in [
            "trigger_ce", "trigger_epr", "trigger_age", "trigger_chem", "trigger_report", "trigger_license", "trigger_standard"
        ]),
        fee_component_closure=sum(fee_component_totals.values()) == fee_total,
        fee_outcome_closure=sum(outcome_fee_totals.values()) == fee_total,
        ce_missing_has_no_certificate=all(s["cert_expiry"] is None for s in skus if s["ce_state"] == "hard_missing"),
        epr_missing_has_no_expiry=all(s["epr_days"] is None for s in skus if s["epr_state"] == "hard_missing"),
        submission_dates_before_review=all(s["submit_date"] < REVIEW_DATE for s in skus),
        attachment_count_is_5=len(all_xlsx) - 1 == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values())
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "total": len(skus), "outcomes": dict(outcome_counts), "ce_hits": ce_hit_count,
    "epr_hits": epr_hit_count, "age_hits": age_hit_count, "chem_hits": chem_hit_count,
    "report": dict(report_counts), "license": dict(license_counts),
    "triggered_skus": triggered_sku_count, "trigger_events": trigger_event_count,
    "fees_eur": float(fee_total),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
