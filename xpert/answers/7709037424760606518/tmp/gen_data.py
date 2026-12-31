#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037424760606518 承运商管理工作流 > 核验承运商经营资质（P1，meta_hit=true）
场景：棉朵BloomBaby 东南亚市场扩张，3家新承运商准入 + 2家在服承运商扩项，
      覆盖马来西亚/泰国/越南线路与锂电池类目运输资质专项。
产出：attachments/ 5份输入xlsx + deliverables/ 1份GT xlsx + tmp/stats.json。
"""
import json
import os
import shutil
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
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import autowidth  # noqa: E402

TID = "7709037424760606518"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
BASE_DATE = date(2025, 11, 15)
DATA_CUTOFF = "2025-11-14 18:00"
DELIVERABLE_NAME = "东南亚承运商经营资质核验结论.xlsx"

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
WRAP = Alignment(wrap_text=True, vertical="top")
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
PCT_FMT = "0.000000%"
NUM_FMT = "0.000000"


def D(x):
    return Decimal(str(x))


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def pct_points(numer, denom):
    return q6(D(numer) * D(100) / D(denom))


def ratio_float(numer, denom):
    return float(D(numer) / D(denom))


def cacheable(v):
    if isinstance(v, Decimal):
        return float(v)
    if isinstance(v, date):
        return v.isoformat()
    return v


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = cacheable(val[1])
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    return cell


def write_fixed_table(ws, title, headers, rows, widths, notes=None, fmts=None):
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    if notes:
        ws.cell(row=2, column=1, value=notes).font = NOTE_FONT
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    header_row = 4
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    first_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_row + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt)
    last_row = first_row + len(rows) - 1 if rows else header_row
    autowidth(ws, widths)
    ws.freeze_panes = f"A{first_row}"
    return header_row, first_row, last_row


def save_with_cache(wb, path):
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
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    try:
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
    finally:
        wbf.close()
        wbv.close()
    return errors


def days_to(expiry):
    return (expiry - BASE_DATE).days if expiry else None


# ============================================================
# 一、案件、证照日期与规则计算基线
# ============================================================
CASES = {
    "NMY-01": dict(carrier="吉隆坡安途跨境物流有限公司", review_type="新准入", country="马来西亚",
                   lane="中国→马来西亚西马（吉隆坡/槟城）", lithium="是",
                   products="EBP-220、CFM-510", launch="2025-12-01"),
    "NTH-02": dict(carrier="曼谷恒程国际货运有限公司", review_type="新准入", country="泰国",
                   lane="中国→泰国曼谷/东部经济走廊", lithium="是",
                   products="EBP-220", launch="2025-12-01"),
    "NVN-03": dict(carrier="胡志明新桥供应链有限公司", review_type="新准入", country="越南",
                   lane="中国→越南胡志明/河内", lithium="否",
                   products="普通母婴用品", launch="2025-12-01"),
    "XMT-04": dict(carrier="迅鹭国际物流（深圳）有限公司", review_type="扩项", country="马来西亚+泰国",
                   lane="中国→马来西亚西马；中国→泰国曼谷", lithium="是",
                   products="EBP-220、CFM-510", launch="2025-12-01"),
    "XVN-05": dict(carrier="南桥联合物流（深圳）有限公司", review_type="扩项", country="越南",
                   lane="中国→越南胡志明/河内", lithium="否",
                   products="普通母婴用品", launch="2025-12-01"),
}
CASE_ORDER = list(CASES.keys())

EXP = {
    "nmy_ssat": date(2025, 12, 8),
    "nmy_partner": date(2026, 9, 30),
    "nmy_ins": date(2026, 5, 31),
    "nth_dlt": date(2025, 12, 15),
    "nth_partner": date(2026, 7, 31),
    "nth_ins": date(2026, 1, 20),
    "nvn_permit": date(2025, 11, 10),
    "nvn_ins": date(2026, 6, 30),
    "xmt_my": date(2026, 3, 31),
    "xmt_th": date(2026, 5, 20),
    "xmt_partner_my": date(2026, 8, 31),
    "xmt_partner_th": date(2027, 4, 30),
    "xmt_ins": date(2026, 2, 28),
    "xvn_permit": date(2026, 4, 30),
    "xvn_partner": date(2026, 10, 31),
    "xvn_ins": date(2026, 3, 31),
}

RENEWAL = {
    "NMY-01": dict(doc="SSAT-MY-004182", expiry=EXP["nmy_ssat"], receipt=date(2025, 11, 6),
                   authority_status="受理中", temp_until=EXP["nmy_ssat"] + timedelta(days=45)),
    "NVN-03": dict(doc="VN-GTVT-58-10293", expiry=EXP["nvn_permit"], receipt=date(2025, 11, 11),
                   authority_status="审查中", temp_until=None),
}

PERF = {
    "XMT-04": dict(total=1264, ontime=1224, claims=3, incidents=0),
    "XVN-05": dict(total=986, ontime=928, claims=6, incidents=1),
}
for cid, p in PERF.items():
    p["ontime_ratio"] = ratio_float(p["ontime"], p["total"])
    p["claim_ratio"] = ratio_float(p["claims"], p["total"])
    p["ontime_pct"] = pct_points(p["ontime"], p["total"])
    p["claim_pct"] = pct_points(p["claims"], p["total"])
    p["eligible"] = p["ontime_ratio"] >= 0.96 and p["claim_ratio"] <= 0.0035 and p["incidents"] == 0


def matrix_item(case_id, code_name, item_type, evidence_id, doc_name, raw_expiry, norm_expiry,
                renewal_evidence, status, rule_basis, audit_note):
    c = CASES[case_id]
    return dict(case_id=case_id, carrier=c["carrier"], review_type=c["review_type"], lane=c["lane"],
                code_name=code_name, item_type=item_type, evidence_id=evidence_id, doc_name=doc_name,
                raw_expiry=raw_expiry, norm_expiry=norm_expiry, days=days_to(norm_expiry),
                renewal_evidence=renewal_evidence, status=status, rule_basis=rule_basis,
                audit_note=audit_note)


ITEMS_BY_CASE = {cid: [] for cid in CASE_ORDER}


def add(case_id, rows):
    ITEMS_BY_CASE[case_id].extend(rows)


add("NMY-01", [
    matrix_item("NMY-01", "A1 主体登记证明", "核心", "E-NMY-A1", "SSM公司注册摘录", "长期（未载明到期日）", None,
                "—", "有效", "SEA-03/04", "登记主体与申请主体一致，登记摘录未载明到期日"),
    matrix_item("NMY-01", "A2 道路运输经营许可/登记", "核心", "E-NMY-A2", "SSAT商用运输服务登记", "08-12-2025", EXP["nmy_ssat"],
                "R-NMY-SSAT：受理日2025-11-06早于到期日，官方状态受理中", "条件-临期续期在途", "SEA-05/06",
                "距基准日23天；续期在途满足临时采信，临时认可最晚至2026-01-22"),
    matrix_item("NMY-01", "A3 跨境运输服务范围证明", "核心", "E-NMY-A3", "关务合作方服务确认函", "30-09-2026", EXP["nmy_partner"],
                "—", "有效", "SEA-03/04", "覆盖中马跨境电商干线与末端接驳"),
    matrix_item("NMY-01", "A4 承运人责任保险", "核心", "E-NMY-A4", "承运人责任保险单", "31-05-2026", EXP["nmy_ins"],
                "—", "有效", "SEA-03/04", "保额MYR 1,500,000，达到马来西亚线路矩阵下限"),
    matrix_item("NMY-01", "L1 锂电池三件套", "核心", "L-NMY-UN38+L-NMY-MSDS+L-NMY-LOI", "UN38.3+MSDS+承诺函", "按报告/承诺函口径", None,
                "承诺函L-NMY-LOI：2025-11-10出具，2025-11-28截止", "条件-单项缺失承诺有效", "SEA-07",
                "运输条件鉴定书未提交；其余两件覆盖BP-321且承诺函满足单次例外"),
    matrix_item("NMY-01", "B1 运输人员培训记录", "非核心", "E-NMY-B1", "锂电池运输培训签到与考核记录", "27-10-2026", date(2026, 10, 27),
                "—", "有效", "SEA-03", "24名拟派驾驶员均在培训名册内"),
    matrix_item("NMY-01", "B2 仓储安全检查报告", "非核心", "E-NMY-B2", "吉隆坡仓安全检查报告", "19-08-2026", date(2026, 8, 19),
                "—", "有效", "SEA-03", "报告在12个月检查周期内"),
    matrix_item("NMY-01", "B3 应急SOP与演练记录", "非核心", "E-NMY-B3", "锂电池泄漏应急演练记录", "14-09-2026", date(2026, 9, 14),
                "—", "有效", "SEA-03", "演练记录与SOP版本号一致"),
])
add("NTH-02", [
    matrix_item("NTH-02", "A1 主体登记证明", "核心", "E-NTH-A1", "DBD公司注册摘录", "长期（未载明到期日）", None,
                "—", "有效", "SEA-03/04", "登记主体与申请主体一致"),
    matrix_item("NTH-02", "A2 道路运输经营许可/登记", "核心", "E-NTH-A2", "DLT道路运输许可证", "15/12/2568", EXP["nth_dlt"],
                "—", "有效", "SEA-04/05", "佛历2568换算为公元2025年；2025-12-15距基准日30天，含当日达标"),
    matrix_item("NTH-02", "A3 跨境运输服务范围证明", "核心", "E-NTH-A3", "泰中跨境运输服务确认函", "31/07/2026", EXP["nth_partner"],
                "—", "有效", "SEA-03/04", "覆盖曼谷与东部经济走廊"),
    matrix_item("NTH-02", "A4 承运人责任保险", "核心", "E-NTH-A4", "承运人责任保险单", "20/01/2026", EXP["nth_ins"],
                "—", "有效", "SEA-03/04", "保额THB 10,000,000，达到泰国线路矩阵下限"),
    matrix_item("NTH-02", "L1 锂电池三件套", "核心", "L-NTH-UN38+L-NTH-MSDS+L-NTH-CTA", "UN38.3+MSDS+运输条件鉴定书", "11/05/2026", date(2026, 5, 11),
                "—", "有效", "SEA-07", "三件套均覆盖BP-321/EBP-220，运输鉴定报告在12个月内"),
    matrix_item("NTH-02", "B1 运输人员培训记录", "非核心", "E-NTH-B1", "锂电池运输培训记录", "16/10/2026", date(2026, 10, 16),
                "—", "有效", "SEA-03", "22名拟派驾驶员均完成培训"),
    matrix_item("NTH-02", "B2 仓储安全检查报告", "非核心", "E-NTH-B2", "曼谷仓安全检查报告", "09/07/2026", date(2026, 7, 9),
                "—", "有效", "SEA-03", "报告在12个月检查周期内"),
    matrix_item("NTH-02", "B3 应急SOP与演练记录", "非核心", "E-NTH-B3", "危险品应急演练记录", "21/09/2026", date(2026, 9, 21),
                "—", "有效", "SEA-03", "演练记录与SOP版本号一致"),
])
add("NVN-03", [
    matrix_item("NVN-03", "A1 主体登记证明", "核心", "E-NVN-A1", "越南企业注册证书", "长期（未载明到期日）", None,
                "—", "有效", "SEA-03/04", "登记主体与申请主体一致"),
    matrix_item("NVN-03", "A2 道路运输经营许可/登记", "核心", "E-NVN-A2", "越南道路运输许可证", "10/11/2025", EXP["nvn_permit"],
                "R-NVN-GTVT：受理日2025-11-11晚于到期日", "无效-已过期续期不采信", "SEA-05/06",
                "基准日已过期5天；续期申请晚于到期日1天，不满足采信条件"),
    matrix_item("NVN-03", "A3 跨境运输服务范围证明", "核心", "E-NVN-A3", "运输服务范围说明", "30/06/2026", date(2026, 6, 30),
                "—", "无效-范围不符", "SEA-03/04", "许可范围原文限定越南国内运输，未覆盖中越跨境线路"),
    matrix_item("NVN-03", "A4 承运人责任保险", "核心", "E-NVN-A4", "承运人责任保险单", "30/06/2026", EXP["nvn_ins"],
                "—", "有效", "SEA-03/04", "保额VND 15,000,000,000，达到越南线路矩阵下限"),
    matrix_item("NVN-03", "B1 运输人员培训记录", "非核心", "E-NVN-B1", "运输安全培训记录", "12/10/2026", date(2026, 10, 12),
                "—", "有效", "SEA-03", "20名拟派驾驶员均完成培训"),
    matrix_item("NVN-03", "B2 仓储安全检查报告", "非核心", "E-NVN-B2", "胡志明仓安全检查报告", "29/08/2026", date(2026, 8, 29),
                "—", "有效", "SEA-03", "报告在12个月检查周期内"),
    matrix_item("NVN-03", "B3 应急SOP与演练记录", "非核心", "E-NVN-B3", "运输应急演练记录", "17/09/2026", date(2026, 9, 17),
                "—", "有效", "SEA-03", "演练记录与SOP版本号一致"),
])
add("XMT-04", [
    matrix_item("XMT-04", "A1 主体登记证明", "核心", "E-XMT-A1", "深圳主体营业执照摘录", "长期（未载明到期日）", None,
                "—", "有效", "SEA-03/04", "在服合同主体与扩项申请主体一致"),
    matrix_item("XMT-04", "A2 道路运输经营许可/登记", "核心", "E-XMT-A2-MY+E-XMT-A2-TH", "马来SSAT+泰国DLT合作方证照", "31-03-2026；20/05/2569", EXP["xmt_my"],
                "—", "有效", "SEA-04/05", "马来西亚合作方证照至2026-03-31；泰国合作方佛历日期换算至2026-05-20；规范化日期取较早到期日"),
    matrix_item("XMT-04", "A3 跨境运输服务范围证明", "核心", "E-XMT-A3-MY+E-XMT-A3-TH", "马来/泰国合作方跨境服务协议", "31-08-2026；30-04-2027", EXP["xmt_partner_my"],
                "—", "有效", "SEA-03/04", "两份协议均覆盖申请线路"),
    matrix_item("XMT-04", "A4 承运人责任保险", "核心", "E-XMT-A4", "集团承运人责任保险单", "28-02-2026", EXP["xmt_ins"],
                "—", "有效", "SEA-03/04", "集团保单列明马来西亚与泰国扩项线路"),
    matrix_item("XMT-04", "L1 锂电池三件套", "核心", "L-XMT-UN38+L-XMT-MSDS+L-XMT-CTA", "UN38.3+MSDS+运输条件鉴定书", "20/06/2026", date(2026, 6, 20),
                "—", "有效", "SEA-07", "三件套覆盖BP-321及两个申请产品型号"),
    matrix_item("XMT-04", "B1 运输人员培训记录", "非核心", "E-XMT-B1", "培训名册（18/20人）", "29/10/2026", date(2026, 10, 29),
                "附件05绩效：1224/1264、3/1264、0起", "绩效抵扣", "SEA-08",
                "2名替补司机培训记录未随卷；扩项绩效达到门槛，B类运营文件本轮可抵扣"),
    matrix_item("XMT-04", "B2 仓储安全检查报告", "非核心", "未提交", "仓储安全检查报告", "—", None,
                "附件05绩效：1224/1264、3/1264、0起", "绩效抵扣", "SEA-08",
                "无提交记录；扩项绩效达到门槛，B类运营文件本轮可抵扣"),
    matrix_item("XMT-04", "B3 应急SOP与演练记录", "非核心", "E-XMT-B3", "危险品应急演练记录", "24/09/2026", date(2026, 9, 24),
                "—", "有效", "SEA-03", "演练记录与SOP版本号一致"),
])
add("XVN-05", [
    matrix_item("XVN-05", "A1 主体登记证明", "核心", "E-XVN-A1", "深圳主体营业执照摘录", "长期（未载明到期日）", None,
                "—", "有效", "SEA-03/04", "在服合同主体与扩项申请主体一致"),
    matrix_item("XVN-05", "A2 道路运输经营许可/登记", "核心", "E-XVN-A2", "越南合作方道路运输许可证", "30/04/2026", EXP["xvn_permit"],
                "—", "有效", "SEA-04/05", "合作方道路运输许可覆盖越南境内运输/接驳区域"),
    matrix_item("XVN-05", "A3 跨境运输服务范围证明", "核心", "E-XVN-A3-REG+E-XVN-A3-AGR", "合作方注册摘录+跨境服务协议", "31/10/2026", EXP["xvn_partner"],
                "—", "补正-证据冲突", "SEA-02/03", "注册摘录地址为District 1，协议载明注册地址为District 5，需官方或双方盖章澄清"),
    matrix_item("XVN-05", "A4 承运人责任保险", "核心", "E-XVN-A4", "集团承运人责任保险单", "31/03/2026", EXP["xvn_ins"],
                "—", "有效", "SEA-03/04", "集团保单列明越南扩项线路"),
    matrix_item("XVN-05", "B1 运输人员培训记录", "非核心", "E-XVN-B1", "培训名册（17/24人）", "28/10/2026", date(2026, 10, 28),
                "附件05绩效：928/986、6/986、1起", "补正-无绩效抵扣", "SEA-08",
                "7名驾驶员培训记录未随卷；绩效未达到门槛，不得抵扣"),
    matrix_item("XVN-05", "B2 仓储安全检查报告", "非核心", "未提交", "仓储安全检查报告", "—", None,
                "附件05绩效：928/986、6/986、1起", "补正-无绩效抵扣", "SEA-08",
                "无提交记录；绩效未达到门槛，不得抵扣"),
    matrix_item("XVN-05", "B3 应急SOP与演练记录", "非核心", "E-XVN-B3", "应急演练记录", "31/08/2025", date(2025, 8, 31),
                "附件05绩效：928/986、6/986、1起", "补正-无绩效抵扣", "SEA-05/08",
                "演练记录已超过12个月周期；绩效未达到门槛，不得抵扣"),
])

ALL_ITEMS = [item for cid in CASE_ORDER for item in ITEMS_BY_CASE[cid]]


def final_status(items):
    if any(i["status"].startswith("无效-") and i["item_type"] == "核心" for i in items):
        return "不通过"
    if any(i["status"].startswith("补正-") for i in items):
        return "限期补正"
    if any(i["status"].startswith("条件-") for i in items):
        return "条件通过"
    return "通过"


FINAL = {cid: final_status(ITEMS_BY_CASE[cid]) for cid in CASE_ORDER}
FINAL_COUNTS = Counter(FINAL.values())
STATUS_COUNTS = Counter()
for item in ALL_ITEMS:
    if item["status"] == "有效":
        STATUS_COUNTS["有效"] += 1
    elif item["status"].startswith("条件-"):
        STATUS_COUNTS["条件"] += 1
    elif item["status"].startswith("补正-"):
        STATUS_COUNTS["补正"] += 1
    elif item["status"].startswith("无效-"):
        STATUS_COUNTS["无效"] += 1
    elif item["status"] == "绩效抵扣":
        STATUS_COUNTS["绩效抵扣"] += 1

assert len(ALL_ITEMS) == 38
assert STATUS_COUNTS == Counter({"有效": 28, "补正": 4, "条件": 2, "无效": 2, "绩效抵扣": 2})
assert FINAL == {"NMY-01": "条件通过", "NTH-02": "通过", "NVN-03": "不通过", "XMT-04": "通过", "XVN-05": "限期补正"}

# ============================================================
# 二、附件01 准入扩项申请与线路范围
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "案件总览"
app_rows = [
    ["NMY-01", "新准入", "吉隆坡安途跨境物流有限公司", "马来西亚", "中国→马来西亚西马（吉隆坡/槟城）", "普通母婴+锂电池品类", "是", "EBP-220、CFM-510", "2025-12-01", "2025-11-03", "申请人自有马来主体", "18辆干线/末端车；吉隆坡仓1座", "—"],
    ["NTH-02", "新准入", "曼谷恒程国际货运有限公司", "泰国", "中国→泰国曼谷/东部经济走廊", "普通母婴+锂电池品类", "是", "EBP-220", "2025-12-01", "2025-11-04", "申请人自有泰国主体", "22辆干线/末端车；曼谷仓1座", "—"],
    ["NVN-03", "新准入", "胡志明新桥供应链有限公司", "越南", "中国→越南胡志明/河内", "普通母婴用品", "否", "不涉及", "2025-12-01", "2025-11-04", "申请人自有越南主体", "20辆干线/末端车；胡志明仓1座", "—"],
    ["XMT-04", "扩项", "迅鹭国际物流（深圳）有限公司", "中国深圳+马来/泰国合作方", "中国→马来西亚西马；中国→泰国曼谷", "普通母婴+锂电池品类", "是", "EBP-220、CFM-510", "2025-12-01", "2025-11-05", "槟城安联配送有限公司；清迈顺达运输有限公司", "深圳集货仓+两国合作仓", "在服：中国→新加坡/菲律宾，2024-06起"],
    ["XVN-05", "扩项", "南桥联合物流（深圳）有限公司", "中国深圳+越南合作方", "中国→越南胡志明/河内", "普通母婴用品", "否", "不涉及", "2025-12-01", "2025-11-06", "河内北桥运输有限公司", "深圳集货仓+越南合作仓", "在服：中国→马来西亚，2024-09起"],
]
write_fixed_table(ws, f"{ENTITY} · 东南亚承运商准入扩项申请总览（资料截止{DATA_CUTOFF}）",
                  ["案件ID", "审查类型", "承运商/申请主体", "注册地/合作结构", "申请线路", "申请品类", "是否申请锂电", "锂电产品型号", "计划上线日", "申请接收日", "当地主体/合作方", "运力与仓储事实", "既有服务范围"],
                  app_rows, [11, 10, 28, 24, 34, 24, 12, 20, 13, 13, 34, 30, 34],
                  notes="说明：本表只记录申请事实与线路范围，不预设任何核验结论。")

ws = wb.create_sheet("产品与电池映射")
write_fixed_table(ws, f"{ENTITY} · 拟承运锂电产品电池映射",
                  ["产品型号", "产品名称", "电池型号", "电池类型", "标称能量Wh", "运输方式申请", "类目备注"],
                  [["EBP-220", "电动吸奶器", "BP-321", "锂离子可充电电池组", 18.5, "陆运/海运/空运", "UN3481，设备内置电池"],
                   ["CFM-510", "恒温辅食机", "BP-321", "锂离子可充电电池组", 18.5, "陆运/海运/空运", "UN3481，设备内置电池"],
                   ["普通母婴用品", "纸尿裤/喂养用品/洗护用品", "不涉及", "—", "—", "陆运/海运/空运", "非锂电品类"]],
                  [14, 24, 14, 24, 14, 22, 30],
                  notes="说明：BP-321为两个锂电型号共用的模块化电池组；Wh为申请资料载明的标称值。")

ws = wb.create_sheet("上线批次约束")
write_fixed_table(ws, f"{ENTITY} · 东南亚线路上线批次约束",
                  ["批次", "线路", "计划首票日", "首月预测票量", "锂电品类占比上限", "运营约束"],
                  [["SEA-2025-12-A", "中国→马来西亚西马", "2025-12-01", 4200, 0.30, "锂电池SKU完成鉴定前不得安排空运"],
                   ["SEA-2025-12-B", "中国→泰国曼谷", "2025-12-01", 3600, 0.30, "锂电池SKU完成鉴定前不得安排空运"],
                   ["SEA-2025-12-C", "中国→越南胡志明/河内", "2025-12-01", 3100, 0.00, "本批次普通品类"]],
                  [18, 28, 14, 14, 18, 48],
                  notes="说明：首月预测票量为商业计划值，不是准入判定结论。",
                  fmts={5: PCT_FMT})
wb.save(os.path.join(ATT, "附件01_准入扩项申请与线路范围.xlsx"))

# ============================================================
# 三、附件02 资质核验规则与必备矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验规则SEA-01~10"
rules = [
    ["SEA-01", "适用范围", "本规则适用于2025年12月东南亚线路新承运商准入与在服承运商线路扩项核验；审查单元为案件，同一扩项案件可覆盖多条线路。"],
    ["SEA-02", "证据层级", "官方登记/查验摘录优先于证照扫描件，证照扫描件优先于申请人自述；多源证据不一致时列入补正，不得以自述替代官方证据。外文材料可附中文翻译，原文优先。"],
    ["SEA-03", "必备矩阵", "核心项：A1主体登记证明、A2道路运输经营许可/登记、A3跨境运输服务范围证明、A4承运人责任保险；申请锂电品类时增加L1锂电池三件套。非核心项：B1运输人员培训记录、B2仓储安全检查报告、B3应急SOP与演练记录。A4使用集团保单时，保额不低于CNY 3,000,000且保单列明申请线路即视为满足。"],
    ["SEA-04", "异构证照映射", "证照按功能映射而非按名称字面匹配：马来西亚SSAT商用运输服务登记或同级运输主管机关许可可映射A2；泰国DLT道路运输许可证可映射A2；越南须同时核验企业注册证书与道路运输许可证，跨境范围须由许可范围或合作协议证据支持。许可地域、运输范围和主体一致性优先于证照名称。"],
    ["SEA-05", "有效期口径", "时间基准日为2025-11-15。证照到期日距基准日满30个自然日（含第30日）为达标；1~29天为临期；早于基准日为已过期。马来西亚日期按DD-MM-YYYY，越南按DD/MM/YYYY，泰国DLT按DD/MM/BE且公元年=佛历年-543。无固定到期日的登记证明以官方登记持续存续为准。同一矩阵项由多线路或多合作方证据共同满足时，以最早到期日作为该项规范化到期日。"],
    ["SEA-06", "续期在途", "续期在途仅在同时满足以下条件时可临时采信：①官方受理日不晚于原证照到期日；②基准日原证照过期未超过15个自然日或尚未过期；③官方状态为受理中/审查中且无驳回记录；④申请人承诺按续期结果闭环。临时认可期限为新证签发日或原到期日后45个自然日二者较早者。依赖续期在途的案件最终至多判条件通过。"],
    ["SEA-07", "锂电池三件套例外", "申请锂电品类须核验UN38.3测试摘要、MSDS、运输条件鉴定书三项，且电池型号、产品型号、电池类型和能量一致。UN38.3在电池型号未变更时适用；MSDS版本日期不得超过36个月；运输条件鉴定书须在载明有效期内且出具不超过12个月。若恰好缺少或过期其中1项，其余2项有效且一致，并同时满足：承诺函出具日距基准日不超过10个工作日、承诺补齐截止日不晚于2025-12-05、由法定代表人或合规负责人签章并载明赔偿责任，则该L1项可按单次例外判条件通过；完成前禁止空运，锂电货量占比不得超过30.000000%。缺2项以上、型号不一致或无有效承诺函则L1核心项不通过。"],
    ["SEA-08", "扩项绩效抵扣", "新准入案件不得使用历史绩效抵扣任何文件。扩项案件近4周同时满足准时率>=96.000000%、索赔率<=0.350000%、重大合规事故=0时，可抵扣B1/B2/B3类运营文件；绩效抵扣不得适用于A1/A2/A3/A4/L1核心项、主体一致性、跨境范围或锂电证据。任一项绩效不达标即全部B类文件不得抵扣。"],
    ["SEA-09", "案件状态", "通过=所有适用核心项有效，非核心项有效或被合规抵扣，且无续期在途或锂电承诺例外；条件通过=无核心无效项、无待补正项，但至少一个项目依赖续期在途、锂电单次例外或范围限制；限期补正=证据冲突或缺失使案件暂不能批准，但尚未确认核心无效；不通过=核心证照/保险/跨境范围/锂电资质无效、过期不被采信或范围不符。优先级：不通过>限期补正>条件通过>通过。"],
    ["SEA-10", "聚合与容差", "统计分母为5个审查案件，不按证照行数计数；多线路扩项按同一案件计。百分比以百分比点保留6位小数；日期差以自然日计，容差0天；状态计数必须与矩阵明细行数勾稽闭合。补正类事项和证据澄清本轮统一截止2025-11-28；续期在途每5个工作日跟踪；锂电承诺按承诺函载明截止日闭环；使用绩效抵扣的扩项案件下一季度复查日为2026-01-15。"],
]
write_fixed_table(ws, f"{ENTITY} · 东南亚承运商资质核验规则（SEA-01~10，2025-11-01版）",
                  ["规则编号", "规则名称", "规则内容"], rules, [11, 18, 120],
                  notes="说明：本表为规则与口径来源，不引用任何待审案件作为示例。")

ws = wb.create_sheet("必备矩阵")
matrix_rows = [
    ["ALL", "A1", "主体登记证明", "核心", "公司注册/企业注册/营业执照官方摘录", "主体名称与申请或合同主体一致；无固定到期日时需官方持续存续记录"],
    ["马来西亚", "A2", "道路运输经营许可/登记", "核心", "SSAT商用运输服务登记或同级运输主管机关许可", "许可范围覆盖商业道路货运与申请服务区域"],
    ["泰国", "A2", "道路运输经营许可/登记", "核心", "DLT道路运输许可证", "许可范围覆盖申请服务区域；日期按DD/MM/BE解读"],
    ["越南", "A2", "道路运输经营许可/登记", "核心", "企业注册证书+道路运输许可证", "运输许可证须在有效期内且范围覆盖目的国境内运输/接驳区域"],
    ["ALL", "A3", "跨境运输服务范围证明", "核心", "许可范围、关务合作确认、跨境服务协议或官方登记摘录", "须明确覆盖中国至目的国或目的国内跨境接驳环节"],
    ["马来西亚", "A4", "承运人责任保险", "核心", "承运人责任保险单", "保额不低于MYR 1,000,000或集团保单等值保障"],
    ["泰国", "A4", "承运人责任保险", "核心", "承运人责任保险单", "保额不低于THB 8,000,000或集团保单等值保障"],
    ["越南", "A4", "承运人责任保险", "核心", "承运人责任保险单", "保额不低于VND 12,000,000,000或集团保单等值保障"],
    ["ALL", "L1", "锂电池三件套", "核心（仅申请锂电时）", "UN38.3测试摘要+MSDS+运输条件鉴定书", "型号/电池类型/能量一致；例外仅按SEA-07执行"],
    ["ALL", "B1", "运输人员培训记录", "非核心", "培训签到、考核与拟派司机名册", "拟派驾驶员覆盖完整，培训在12个月周期内"],
    ["ALL", "B2", "仓储安全检查报告", "非核心", "仓储安全检查报告", "报告在12个月检查周期内，覆盖申请线路使用仓库"],
    ["ALL", "B3", "应急SOP与演练记录", "非核心", "应急SOP、演练签到与评估记录", "演练在12个月周期内且与SOP版本一致"],
]
write_fixed_table(ws, f"{ENTITY} · 平台资质必备矩阵",
                  ["适用国家/范围", "矩阵项", "项目名称", "项目类型", "可接受证据族", "最低要求"],
                  matrix_rows, [16, 10, 26, 18, 42, 70],
                  notes="说明：证据族是功能映射边界，不等同于任何案件的核验结论。")

ws = wb.create_sheet("状态与聚合口径")
status_rows = [
    ["项目状态", "有效", "证据可识别、范围匹配且在有效期口径内"],
    ["项目状态", "条件-临期续期在途", "证照临期或过期未超边界，续期申请满足SEA-06"],
    ["项目状态", "条件-单项缺失承诺有效", "锂电三件套恰好缺1项且承诺函满足SEA-07"],
    ["项目状态", "补正-证据冲突", "多源证据不一致，暂不能确认核心事实"],
    ["项目状态", "补正-无绩效抵扣", "B类运营文件缺漏且扩项绩效未达到抵扣门槛"],
    ["项目状态", "无效-已过期续期不采信", "证照已过期且续期受理不满足SEA-06"],
    ["项目状态", "无效-范围不符", "证据范围未覆盖申请线路或跨境环节"],
    ["项目状态", "绩效抵扣", "扩项绩效满足SEA-08，B类运营文件本轮视为满足"],
    ["案件状态", "通过", "无核心无效、无补正、无条件触发"],
    ["案件状态", "条件通过", "无核心无效和补正，但存在续期在途、锂电例外或范围限制"],
    ["案件状态", "限期补正", "存在补正项且无核心无效"],
    ["案件状态", "不通过", "存在任一核心无效项"],
]
write_fixed_table(ws, f"{ENTITY} · 状态vocabulary与聚合口径",
                  ["层级", "状态", "使用条件"], status_rows, [12, 30, 90],
                  notes="说明：状态互斥；案件状态按SEA-09优先级聚合。")
wb.save(os.path.join(ATT, "附件02_资质核验规则与必备矩阵.xlsx"))

# ============================================================
# 四、附件03 承运商证照与运营文件摘录
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "证照摘录"
cert_headers = ["证据ID", "案件ID", "主体", "国家/线路", "材料类别", "原证照/文件名称", "签发机构", "证照/文件编号", "主体名称原文", "许可/覆盖范围原文", "签发日原文", "到期日原文", "日期体系", "影像可读性", "摘录来源"]
cert_rows = [
    ["E-NMY-A1", "NMY-01", "吉隆坡安途跨境物流有限公司", "马来西亚", "A1", "SSM公司注册摘录", "Companies Commission of Malaysia", "SSM-2024-118826", "Antu Cross-Border Logistics (KL) Sdn. Bhd.", "registered business entity", "18-03-2024", "长期（未载明到期日）", "马来西亚DD-MM-YYYY", "清晰", "原件扫描件第1页"],
    ["E-NMY-A2", "NMY-01", "吉隆坡安途跨境物流有限公司", "马来西亚", "A2", "SSAT商用运输服务登记", "SSAT Malaysia", "SSAT-MY-004182", "Antu Cross-Border Logistics (KL) Sdn. Bhd.", "commercial road freight and cross-border e-commerce feeder, Peninsular Malaysia", "09-12-2022", "08-12-2025", "马来西亚DD-MM-YYYY", "清晰", "原件扫描件第1页"],
    ["E-NMY-A3", "NMY-01", "吉隆坡安途跨境物流有限公司", "马来西亚", "A3", "关务合作方服务确认函", "KL Cross-border Customs Services", "MYCPA-1029", "Antu Cross-Border Logistics (KL) Sdn. Bhd.", "China-Malaysia cross-border e-commerce trunk and bonded handover", "01-10-2024", "30-09-2026", "马来西亚DD-MM-YYYY", "清晰", "合作确认函第1页"],
    ["E-NMY-A4", "NMY-01", "吉隆坡安途跨境物流有限公司", "马来西亚", "A4", "承运人责任保险单", "Kuala Lumpur Mutual Insurance", "MY-INS-55310", "Antu Cross-Border Logistics (KL) Sdn. Bhd.", "carrier liability, MYR 1,500,000", "01-06-2025", "31-05-2026", "马来西亚DD-MM-YYYY", "清晰", "保险单第1页"],
    ["E-NTH-A1", "NTH-02", "曼谷恒程国际货运有限公司", "泰国", "A1", "DBD公司注册摘录", "Department of Business Development", "0105568123456", "Bangkok Hengcheng International Freight Co., Ltd.", "registered business entity", "14-02-2024", "长期（未载明到期日）", "泰国登记摘录DD-MM-YYYY", "清晰", "原件扫描件第1页"],
    ["E-NTH-A2", "NTH-02", "曼谷恒程国际货运有限公司", "泰国", "A2", "DLT道路运输许可证", "Department of Land Transport", "DLT-TH-77-01928", "Bangkok Hengcheng International Freight Co., Ltd.", "road freight transport, Bangkok and Eastern Seaboard cross-border feeder", "16/12/2565", "15/12/2568", "泰国DLT佛历DD/MM/BE", "清晰", "原件扫描件第1页"],
    ["E-NTH-A3", "NTH-02", "曼谷恒程国际货运有限公司", "泰国", "A3", "泰中跨境运输服务确认函", "Bangkok Cross-border Logistics Hub", "THCB-3308", "Bangkok Hengcheng International Freight Co., Ltd.", "China-Thailand cross-border e-commerce trunk and delivery handover", "01/08/2024", "31/07/2026", "泰国商业文件DD/MM/YYYY", "清晰", "合作确认函第1页"],
    ["E-NTH-A4", "NTH-02", "曼谷恒程国际货运有限公司", "泰国", "A4", "承运人责任保险单", "Bangkok Transport Insurance", "TH-INS-88420", "Bangkok Hengcheng International Freight Co., Ltd.", "carrier liability, THB 10,000,000", "21/01/2025", "20/01/2026", "泰国商业文件DD/MM/YYYY", "清晰", "保险单第1页"],
    ["E-NVN-A1", "NVN-03", "胡志明新桥供应链有限公司", "越南", "A1", "越南企业注册证书", "Ho Chi Minh Business Registration Office", "0317894562", "Ho Chi Minh New Bridge Supply Chain Co., Ltd.", "registered enterprise", "20/04/2023", "长期（未载明到期日）", "越南DD/MM/YYYY", "清晰", "原件扫描件第1页"],
    ["E-NVN-A2", "NVN-03", "胡志明新桥供应链有限公司", "越南", "A2", "越南道路运输许可证", "Vietnam Road Administration", "VN-GTVT-58-10293", "Ho Chi Minh New Bridge Supply Chain Co., Ltd.", "road freight transport", "11/11/2022", "10/11/2025", "越南DD/MM/YYYY", "清晰", "原件扫描件第1页"],
    ["E-NVN-A3", "NVN-03", "胡志明新桥供应链有限公司", "越南", "A3", "运输服务范围说明", "Vietnam Road Administration", "VN-SCOPE-5581", "Ho Chi Minh New Bridge Supply Chain Co., Ltd.", "domestic road transport within Vietnam; cross-border section excluded", "01/07/2024", "30/06/2026", "越南DD/MM/YYYY", "清晰", "许可附件第2页"],
    ["E-NVN-A4", "NVN-03", "胡志明新桥供应链有限公司", "越南", "A4", "承运人责任保险单", "Saigon Cargo Insurance", "VN-INS-66209", "Ho Chi Minh New Bridge Supply Chain Co., Ltd.", "carrier liability, VND 15,000,000,000", "01/07/2025", "30/06/2026", "越南DD/MM/YYYY", "清晰", "保险单第1页"],
    ["E-XMT-A1", "XMT-04", "迅鹭国际物流（深圳）有限公司", "中国深圳", "A1", "营业执照摘录", "深圳市市场监督管理局", "91440300MA5XLU8821", "迅鹭国际物流（深圳）有限公司", "international freight forwarding and supply chain services", "18-06-2024", "长期（未载明到期日）", "中国YYYY-MM-DD", "清晰", "登记摘录第1页"],
    ["E-XMT-A2-MY", "XMT-04", "槟城安联配送有限公司", "马来西亚", "A2", "SSAT商用运输服务登记", "SSAT Malaysia", "SSAT-MY-006771", "Penang Anlian Delivery Sdn. Bhd.", "commercial road freight, Peninsular Malaysia cross-border feeder", "01-04-2023", "31-03-2026", "马来西亚DD-MM-YYYY", "清晰", "合作方证照第1页"],
    ["E-XMT-A2-TH", "XMT-04", "清迈顺达运输有限公司", "泰国", "A2", "DLT道路运输许可证", "Department of Land Transport", "DLT-TH-50-88210", "Chiang Mai Shunda Transport Co., Ltd.", "road freight transport, Bangkok and Chiang Mai cross-border feeder", "21/05/2566", "20/05/2569", "泰国DLT佛历DD/MM/BE", "清晰", "合作方证照第1页"],
    ["E-XMT-A3-MY", "XMT-04", "槟城安联配送有限公司", "马来西亚", "A3", "马来跨境服务协议", "双方签章协议", "XMT-MY-AGR-2025", "迅鹭国际物流（深圳）有限公司 / Penang Anlian Delivery Sdn. Bhd.", "China-Malaysia cross-border e-commerce trunk and local delivery handover", "01-09-2025", "31-08-2026", "马来西亚DD-MM-YYYY", "清晰", "协议第1页"],
    ["E-XMT-A3-TH", "XMT-04", "清迈顺达运输有限公司", "泰国", "A3", "泰国跨境服务协议", "双方签章协议", "XMT-TH-AGR-2025", "迅鹭国际物流（深圳）有限公司 / Chiang Mai Shunda Transport Co., Ltd.", "China-Thailand cross-border e-commerce trunk and local delivery handover", "01-05-2025", "30-04-2027", "泰国商业文件DD/MM/YYYY", "清晰", "协议第1页"],
    ["E-XMT-A4", "XMT-04", "迅鹭国际物流（深圳）有限公司", "马来西亚+泰国", "A4", "集团承运人责任保险单", "South China Cargo Insurance", "XMT-INS-2025-118", "迅鹭国际物流（深圳）有限公司", "carrier liability, Malaysia and Thailand expansion lanes, CNY 5,000,000", "01-03-2025", "28-02-2026", "中国YYYY-MM-DD", "清晰", "保险单第1页"],
    ["E-XVN-A1", "XVN-05", "南桥联合物流（深圳）有限公司", "中国深圳", "A1", "营业执照摘录", "深圳市市场监督管理局", "91440300MA5NQ6630X", "南桥联合物流（深圳）有限公司", "international freight forwarding and supply chain services", "12-09-2024", "长期（未载明到期日）", "中国YYYY-MM-DD", "清晰", "登记摘录第1页"],
    ["E-XVN-A2", "XVN-05", "河内北桥运输有限公司", "越南", "A2", "越南道路运输许可证", "Vietnam Road Administration", "VN-GTVT-01-44782", "Hanoi North Bridge Transport Co., Ltd.", "road freight transport, Hanoi and Ho Chi Minh domestic trunk", "01/05/2023", "30/04/2026", "越南DD/MM/YYYY", "清晰", "合作方证照第1页"],
    ["E-XVN-A3-REG", "XVN-05", "河内北桥运输有限公司", "越南", "A3", "合作方注册摘录", "Hanoi Business Registration Office", "0108991122", "Hanoi North Bridge Transport Co., Ltd.", "registered address: 21 Vo Van Kiet, District 1", "15/10/2024", "长期（未载明到期日）", "越南DD/MM/YYYY", "清晰", "注册摘录第1页"],
    ["E-XVN-A3-AGR", "XVN-05", "河内北桥运输有限公司", "越南", "A3", "越南跨境服务协议", "双方签章协议", "XVN-AGR-2025-09", "南桥联合物流（深圳）有限公司 / Hanoi North Bridge Transport Co., Ltd.", "registered address: 21 Vo Van Kiet, District 5; China-Vietnam cross-border service", "01/11/2025", "31/10/2026", "越南DD/MM/YYYY", "清晰", "协议第1页"],
    ["E-XVN-A4", "XVN-05", "南桥联合物流（深圳）有限公司", "越南", "A4", "集团承运人责任保险单", "South China Cargo Insurance", "XVN-INS-2025-076", "南桥联合物流（深圳）有限公司", "carrier liability, Vietnam expansion lane, CNY 4,000,000", "01-04-2025", "31-03-2026", "中国YYYY-MM-DD", "清晰", "保险单第1页"],
]
write_fixed_table(ws, f"{ENTITY} · 承运商证照原文摘录（核心证据）", cert_headers, cert_rows,
                  [15, 10, 28, 16, 9, 28, 32, 20, 42, 62, 15, 18, 24, 12, 20],
                  notes="说明：本表保留原文/原格式摘录；不作矩阵映射或有效期结论。")

ws = wb.create_sheet("运营文件摘录")
op_rows = [
    ["E-NMY-B1", "NMY-01", "B1", "锂电池运输培训签到与考核记录", "28-10-2025", "27-10-2026", "名册24人，考核记录24份", "培训档案第1~6页"],
    ["E-NMY-B2", "NMY-01", "B2", "吉隆坡仓安全检查报告", "20-08-2025", "19-08-2026", "检查表覆盖消防、锂电暂存区、泄漏物资", "报告第1~8页"],
    ["E-NMY-B3", "NMY-01", "B3", "锂电池泄漏应急演练记录", "15-09-2025", "14-09-2026", "SOP版本ER-SOP-MY-03，演练签到31人", "演练档案第1~5页"],
    ["E-NTH-B1", "NTH-02", "B1", "锂电池运输培训记录", "17-10-2025", "16-10-2026", "名册22人，考核记录22份", "培训档案第1~5页"],
    ["E-NTH-B2", "NTH-02", "B2", "曼谷仓安全检查报告", "10-07-2025", "09-07-2026", "检查表覆盖消防、锂电暂存区、泄漏物资", "报告第1~7页"],
    ["E-NTH-B3", "NTH-02", "B3", "危险品应急演练记录", "22-09-2025", "21-09-2026", "SOP版本ER-SOP-TH-02，演练签到28人", "演练档案第1~4页"],
    ["E-NVN-B1", "NVN-03", "B1", "运输安全培训记录", "13-10-2025", "12-10-2026", "名册20人，考核记录20份", "培训档案第1~5页"],
    ["E-NVN-B2", "NVN-03", "B2", "胡志明仓安全检查报告", "30-08-2025", "29-08-2026", "检查表覆盖消防与装卸区", "报告第1~6页"],
    ["E-NVN-B3", "NVN-03", "B3", "运输应急演练记录", "18-09-2025", "17-09-2026", "SOP版本ER-SOP-VN-01，演练签到24人", "演练档案第1~4页"],
    ["E-XMT-B1", "XMT-04", "B1", "培训名册（18/20人）", "30-10-2025", "29-10-2026", "拟派司机20人，随卷考核记录18份", "培训档案第1~4页"],
    ["E-XMT-B3", "XMT-04", "B3", "危险品应急演练记录", "25-09-2025", "24-09-2026", "SOP版本ER-SOP-CN-05，演练签到36人", "演练档案第1~4页"],
    ["E-XVN-B1", "XVN-05", "B1", "培训名册（17/24人）", "29-10-2025", "28-10-2026", "拟派司机24人，随卷考核记录17份", "培训档案第1~4页"],
    ["E-XVN-B3", "XVN-05", "B3", "应急演练记录", "01-09-2024", "31-08-2025", "SOP版本ER-SOP-CN-03，演练签到30人", "演练档案第1~4页"],
]
write_fixed_table(ws, f"{ENTITY} · 运营文件摘录（B类证据）",
                  ["证据ID", "案件ID", "材料类别", "文件名称", "签发/演练日期", "载明下次到期日", "内容事实摘录", "摘录来源"],
                  op_rows, [14, 10, 9, 34, 15, 17, 58, 20],
                  notes="说明：B类文件是否可抵扣须按附件02 SEA-08与附件05绩效独立判定。")

ws = wb.create_sheet("提交索引")
index_rows = []
file_id_map = {i["case_id"] + "|" + i["code_name"].split()[0]: i["evidence_id"] for i in ALL_ITEMS}
for item in ALL_ITEMS:
    submitted = "无接收记录" if item["evidence_id"] == "未提交" else "已接收"
    file_name = item["doc_name"] if item["evidence_id"] != "未提交" else "—"
    index_rows.append([item["case_id"], item["carrier"], item["code_name"].split()[0], item["code_name"], submitted,
                       item["evidence_id"], file_name, "2025-11-06" if submitted == "已接收" else "—"])
write_fixed_table(ws, f"{ENTITY} · 资质材料提交索引",
                  ["案件ID", "承运商", "矩阵项", "项目名称", "提交记录", "证据ID/索引", "文件名称", "接收日期"],
                  index_rows, [11, 28, 10, 30, 12, 30, 38, 13],
                  notes="说明：索引只记录收件事实；矩阵适用性、有效期和最终判定不预置。")
wb.save(os.path.join(ATT, "附件03_承运商证照与运营文件摘录.xlsx"))

# ============================================================
# 五、附件04 锂电池运输资质证据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "三件套证据"
lithium_rows = [
    ["L-NMY-UN38", "NMY-01", "UN38.3测试摘要", "UN38.3-BP321-20240518", "Shenzhen Battery Safety Laboratory", "BP-321", "EBP-220、CFM-510", "锂离子/18.5Wh", "2024-05-18", "型号未变更长期适用", "T.1~T.8测试项目均载明通过", "—", "—", 2],
    ["L-NMY-MSDS", "NMY-01", "MSDS", "MSDS-BP321-202503", "Guangzhou Chemical Safety Center", "BP-321", "EBP-220、CFM-510", "锂离子/18.5Wh", "2025-03-02", "版本日期2028-03-01", "Section 14载明UN3481 PI967", "—", "—", 6],
    ["L-NMY-LOI", "NMY-01", "承诺函", "LOI-NMY01-20251110", "申请人法定代表人签署", "BP-321", "EBP-220、CFM-510", "锂离子/18.5Wh", "2025-11-10", "承诺补齐截止2025-11-28", "载明待补文件为运输条件鉴定书、逾期承担停运与赔偿责任", "法定代表人签章", "2025-11-28", 1],
    ["L-NTH-UN38", "NTH-02", "UN38.3测试摘要", "UN38.3-BP321-20240610", "Shenzhen Battery Safety Laboratory", "BP-321", "EBP-220", "锂离子/18.5Wh", "2024-06-10", "型号未变更长期适用", "T.1~T.8测试项目均载明通过", "—", "—", 2],
    ["L-NTH-MSDS", "NTH-02", "MSDS", "MSDS-BP321-202501", "Guangzhou Chemical Safety Center", "BP-321", "EBP-220", "锂离子/18.5Wh", "2025-01-18", "版本日期2028-01-17", "Section 14载明UN3481 PI967", "—", "—", 6],
    ["L-NTH-CTA", "NTH-02", "运输条件鉴定书", "CTA-TH-20250512", "South China Transport Appraisal Institute", "BP-321", "EBP-220", "锂离子/18.5Wh", "2025-05-12", "2026-05-11", "空运/海运/陆运条件均载明可按非限制性货物操作", "—", "—", 3],
    ["L-XMT-UN38", "XMT-04", "UN38.3测试摘要", "UN38.3-BP321-20240702", "Shenzhen Battery Safety Laboratory", "BP-321", "EBP-220、CFM-510", "锂离子/18.5Wh", "2024-07-02", "型号未变更长期适用", "T.1~T.8测试项目均载明通过", "—", "—", 2],
    ["L-XMT-MSDS", "XMT-04", "MSDS", "MSDS-BP321-202502", "Guangzhou Chemical Safety Center", "BP-321", "EBP-220、CFM-510", "锂离子/18.5Wh", "2025-02-16", "版本日期2028-02-15", "Section 14载明UN3481 PI967", "—", "—", 6],
    ["L-XMT-CTA", "XMT-04", "运输条件鉴定书", "CTA-CN-20250621", "South China Transport Appraisal Institute", "BP-321", "EBP-220、CFM-510", "锂离子/18.5Wh", "2025-06-21", "2026-06-20", "空运/海运/陆运条件均载明可按非限制性货物操作", "—", "—", 3],
]
write_fixed_table(ws, f"{ENTITY} · 锂电池运输资质证据摘录",
                  ["证据ID", "案件ID", "证据类型", "文件编号", "出具/签署机构", "电池型号", "适用产品型号", "电池类型/能量", "签发日期", "载明有效/版本日期", "关键内容事实摘录", "签章事实", "承诺截止日", "页数"],
                  lithium_rows, [15, 10, 18, 24, 34, 12, 24, 18, 13, 20, 66, 18, 14, 8],
                  notes="说明：本表只摘录证据内容；三件套是否满足须按附件02 SEA-07判定。")

ws = wb.create_sheet("锂电材料索引")
li_index_rows = [
    ["NMY-01", "UN38.3测试摘要", "已接收", "L-NMY-UN38"],
    ["NMY-01", "MSDS", "已接收", "L-NMY-MSDS"],
    ["NMY-01", "运输条件鉴定书", "无接收记录", "—"],
    ["NTH-02", "UN38.3测试摘要", "已接收", "L-NTH-UN38"],
    ["NTH-02", "MSDS", "已接收", "L-NTH-MSDS"],
    ["NTH-02", "运输条件鉴定书", "已接收", "L-NTH-CTA"],
    ["XMT-04", "UN38.3测试摘要", "已接收", "L-XMT-UN38"],
    ["XMT-04", "MSDS", "已接收", "L-XMT-MSDS"],
    ["XMT-04", "运输条件鉴定书", "已接收", "L-XMT-CTA"],
]
write_fixed_table(ws, f"{ENTITY} · 锂电池材料接收索引",
                  ["案件ID", "材料项", "接收记录", "证据ID"], li_index_rows, [12, 24, 14, 20],
                  notes="说明：索引只记录收件事实；NVN-03与XVN-05未申请锂电品类。")

wb.save(os.path.join(ATT, "附件04_锂电池运输资质证据.xlsx"))

# ============================================================
# 六、附件05 官方查验续期与在服绩效
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "官方查验记录"
verify_rows = [
    ["V-NMY-SSAT", "NMY-01", "SSAT-MY-004182", "SSAT online registry", "2025-11-14 16:20", "Antu Cross-Border Logistics (KL) Sdn. Bhd.", "registered", "commercial road freight and cross-border e-commerce feeder", "08-12-2025", "系统登记主体/编号与扫描件一致"],
    ["V-NTH-DLT", "NTH-02", "DLT-TH-77-01928", "DLT license inquiry", "2025-11-14 16:31", "Bangkok Hengcheng International Freight Co., Ltd.", "active", "road freight transport, Bangkok and Eastern Seaboard cross-border feeder", "15/12/2568", "系统日期按DLT佛历格式展示"],
    ["V-NVN-GTVT", "NVN-03", "VN-GTVT-58-10293", "Vietnam road permit inquiry", "2025-11-14 16:42", "Ho Chi Minh New Bridge Supply Chain Co., Ltd.", "expired", "road freight transport", "10/11/2025", "系统显示原许可状态为expired"],
    ["V-XMT-MY", "XMT-04", "SSAT-MY-006771", "SSAT online registry", "2025-11-14 16:52", "Penang Anlian Delivery Sdn. Bhd.", "registered", "commercial road freight, Peninsular Malaysia cross-border feeder", "31-03-2026", "系统登记主体/编号与扫描件一致"],
    ["V-XMT-TH", "XMT-04", "DLT-TH-50-88210", "DLT license inquiry", "2025-11-14 17:03", "Chiang Mai Shunda Transport Co., Ltd.", "active", "road freight transport, Bangkok and Chiang Mai cross-border feeder", "20/05/2569", "系统日期按DLT佛历格式展示"],
    ["V-XVN-GTVT", "XVN-05", "VN-GTVT-01-44782", "Vietnam road permit inquiry", "2025-11-14 17:10", "Hanoi North Bridge Transport Co., Ltd.", "active", "road freight transport, Hanoi and Ho Chi Minh domestic trunk", "30/04/2026", "系统登记主体/编号与扫描件一致"],
]
write_fixed_table(ws, f"{ENTITY} · 官方查验记录（查询截止{DATA_CUTOFF}）",
                  ["查验ID", "案件ID", "证照编号", "查验机构/渠道", "查验时间", "系统登记主体", "系统登记状态", "系统许可范围原文", "系统到期日原文", "差异事实记录"],
                  verify_rows, [15, 10, 20, 26, 18, 42, 16, 64, 16, 46],
                  notes="说明：系统登记状态为查验事实记录；是否满足平台规则须按SEA-05/06独立判定。")

ws = wb.create_sheet("续期受理记录")
renew_rows = [
    ["R-NMY-SSAT", "NMY-01", "SSAT-MY-004182", "08-12-2025", "06-11-2025", "SSAT online renewal", "受理中", "2025-11-14 16:20", "未见驳回/退回记录", "电子回执RN-88021"],
    ["R-NVN-GTVT", "NVN-03", "VN-GTVT-58-10293", "10/11/2025", "11/11/2025", "Vietnam road permit renewal portal", "审查中", "2025-11-14 16:42", "未见驳回/退回记录", "电子回执RN-7741"],
]
write_fixed_table(ws, f"{ENTITY} · 续期在途受理记录",
                  ["回执ID", "案件ID", "证照编号", "原到期日原文", "官方受理日", "受理渠道", "官方处理状态", "查询时间", "驳回/退回记录", "回执编号"],
                  renew_rows, [15, 10, 20, 16, 14, 34, 14, 18, 24, 18],
                  notes="说明：受理日、到期日和官方状态均为原始事实；采信边界由附件02 SEA-06定义。")

ws = wb.create_sheet("在服绩效快照")
perf_rows = [
    ["XMT-04", "迅鹭国际物流（深圳）有限公司", "2025-10-18~2025-11-14", 1264, 1224, 3, 0, "中国→新加坡/菲律宾", "运营系统周报表W42~W45"],
    ["XVN-05", "南桥联合物流（深圳）有限公司", "2025-10-18~2025-11-14", 986, 928, 6, 1, "中国→马来西亚", "运营系统周报表W42~W45"],
]
write_fixed_table(ws, f"{ENTITY} · 在服承运商近4周绩效快照",
                  ["案件ID", "承运商", "统计窗口", "投件量", "准时签收件数", "索赔件数", "重大合规事故数", "在服线路", "数据来源"],
                  perf_rows, [11, 30, 28, 12, 15, 12, 17, 30, 28],
                  notes="说明：本表只给原始计数；比率、阈值和抵扣资格须按附件02 SEA-08计算。",
                  fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT})

ws = wb.create_sheet("合规事件摘录")
incident_rows = [
    ["INC-XVN-20251103", "XVN-05", "2025-11-03", "中国→马来西亚", "出口申报商品编码与随附发票不一致", "海关退单后于当日改单放行", "事故系统等级L1-major", "运营事件系统"],
    ["INC-XMT-20251022", "XMT-04", "2025-10-22", "中国→菲律宾", "末端派送延迟12小时", "客服补偿完成，无监管退单", "事故系统等级L3-minor", "运营事件系统"],
]
write_fixed_table(ws, f"{ENTITY} · 在服合规事件摘录",
                  ["事件ID", "案件ID", "发生日期", "线路", "事件事实", "处置事实", "事故系统等级", "来源"],
                  incident_rows, [20, 10, 13, 20, 52, 34, 20, 18],
                  notes="说明：事故系统等级为来源系统原始字段；SEA-08重大事故计数按附件05绩效快照计数。")
wb.save(os.path.join(ATT, "附件05_官方查验续期与在服绩效.xlsx"))

# ============================================================
# 七、GT 交付物：东南亚承运商经营资质核验结论
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径与状态字典"
ws.cell(1, 1, f"{ENTITY} · 东南亚承运商经营资质核验结论：口径与状态字典").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
meta_rows = [
    ["时间基准日", BASE_DATE, "所有有效期、续期受理、基准日差值均以该日计算"],
    ["资料截止", DATA_CUTOFF, "官方查验与收件索引截止时点"],
    ["统计分母", "5个审查案件", "新准入3个、扩项2个；38行矩阵明细不作为案件分母"],
    ["状态优先级", "不通过>限期补正>条件通过>通过", "同一案件存在多类触发时按优先级聚合"],
    ["数值口径", "百分比6位小数；日期差0天容差；Decimal ROUND_HALF_UP", "金额本任务不涉及"],
]
r = 3
for row in meta_rows:
    put(ws, r, 1, row[0], bold=True)
    put(ws, r, 2, row[1], fmt=DATE_FMT if isinstance(row[1], date) else None)
    put(ws, r, 3, row[2])
    r += 1
vocab_rows = [
    ["通过", "所有适用核心项有效；非核心项有效或被合规抵扣；无续期在途/锂电承诺例外"],
    ["条件通过", "无核心无效和补正，但至少一个项目依赖续期在途、锂电单次例外或范围限制"],
    ["限期补正", "证据冲突或缺失使案件暂不能批准，但尚未确认核心无效"],
    ["不通过", "核心证照、保险、跨境范围或锂电资质无效、过期不被采信或范围不符"],
]
r += 1
put(ws, r, 1, "案件状态vocabulary", bold=True)
r += 1
for status, desc in vocab_rows:
    put(ws, r, 1, status)
    put(ws, r, 2, desc)
    r += 1
autowidth(ws, [22, 44, 80, 18, 18])

ws = wb.create_sheet("证照映射明细")
detail_rows = []
for idx, item in enumerate(ALL_ITEMS, start=5):
    expiry_formula = None
    if item["norm_expiry"]:
        expiry_formula = (f"=J{idx}-DATE(2025,11,15)", item["days"])
    detail_rows.append([
        item["case_id"], item["carrier"], item["review_type"], item["lane"], item["code_name"], item["item_type"],
        item["evidence_id"], item["doc_name"], item["raw_expiry"], item["norm_expiry"] if item["norm_expiry"] else "—",
        expiry_formula if expiry_formula else "—", item["renewal_evidence"], item["status"], item["rule_basis"], item["audit_note"]
    ])
write_fixed_table(ws, f"{ENTITY} · 证照与材料矩阵映射明细（38行）",
                  ["案件ID", "承运商", "审查类型", "线路范围", "矩阵项", "项目类型", "证据ID", "原证照/文件名称", "到期日原文", "规范化到期日", "距基准日天数", "续期/抵扣证据", "项目状态", "规则依据", "审计说明"],
                  detail_rows,
                  [11, 28, 10, 34, 28, 10, 30, 34, 20, 15, 14, 42, 25, 14, 68],
                  notes="说明：规范化到期日按SEA-05换算；距基准日天数以2025-11-15为基准，正数为剩余天数。",
                  fmts={10: DATE_FMT, 11: INT_FMT})

ws = wb.create_sheet("锂电池专项核验")
li_rows = []
li_input = [
    ["NMY-01", CASES["NMY-01"]["carrier"], "已提交且一致", "已提交且一致", "未提交", 2, 1, "是", "条件通过", "运输条件鉴定书2025-11-28前补齐；完成前禁止空运，锂电货量占比不超过30.000000%"],
    ["NTH-02", CASES["NTH-02"]["carrier"], "已提交且一致", "已提交且一致", "已提交且一致", 3, 0, "不适用", "通过", "无附加限制"],
    ["XMT-04", CASES["XMT-04"]["carrier"], "已提交且一致", "已提交且一致", "已提交且一致", 3, 0, "不适用", "通过", "无附加限制"],
]
for pos, row in enumerate(li_input, start=5):
    cid, carrier, un38, msds, cta, valid_n, miss_n, commit_valid, outcome, restriction = row
    valid_formula = (f"=COUNTIF(C{pos}:E{pos},\"已提交且一致\")", valid_n)
    miss_formula = (f"=3-F{pos}", miss_n)
    outcome_formula = (f"=IF(G{pos}=0,\"通过\",IF(AND(G{pos}=1,H{pos}=\"是\"),\"条件通过\",\"不通过\"))", outcome)
    li_rows.append([cid, carrier, un38, msds, cta, valid_formula, miss_formula, commit_valid, outcome_formula, restriction])
write_fixed_table(ws, f"{ENTITY} · 锂电池三件套专项核验",
                  ["案件ID", "承运商", "UN38.3状态", "MSDS状态", "运输鉴定状态", "有效件数", "缺失件数", "承诺函满足SEA-07", "专项判定", "限制条件"],
                  li_rows, [11, 30, 18, 18, 18, 11, 11, 20, 13, 70],
                  notes="说明：有效件数和缺失件数为真实Excel公式；专项判定按SEA-07例外逻辑嵌套计算。",
                  fmts={6: INT_FMT, 7: INT_FMT})

ws = wb.create_sheet("扩项绩效抵扣核验")
perf_gt_rows = []
for pos, cid in enumerate(["XMT-04", "XVN-05"], start=5):
    p = PERF[cid]
    ot_formula = (f"=D{pos}/C{pos}", p["ontime_ratio"])
    cl_formula = (f"=E{pos}/C{pos}", p["claim_ratio"])
    eligible = "是" if p["eligible"] else "否"
    el_formula = (f"=IF(AND(G{pos}>=0.96,H{pos}<=0.0035,F{pos}=0),\"是\",\"否\")", eligible)
    perf_gt_rows.append([
        cid, CASES[cid]["carrier"], p["total"], p["ontime"], p["claims"], p["incidents"],
        ot_formula, cl_formula, el_formula,
        "B1/B2/B3可抵扣；不得抵扣核心项" if p["eligible"] else "不得抵扣任何B类文件"
    ])
write_fixed_table(ws, f"{ENTITY} · 扩项承运商绩效抵扣核验（2025-10-18~2025-11-14）",
                  ["案件ID", "承运商", "投件量", "准时签收件数", "索赔件数", "重大事故数", "准时率", "索赔率", "达到抵扣门槛", "抵扣适用范围"],
                  perf_gt_rows, [11, 30, 12, 15, 12, 13, 15, 15, 15, 52],
                  notes="说明：SEA-08门槛为准时率>=96.000000%、索赔率<=0.350000%、重大合规事故=0；新准入案件不得使用本表抵扣。",
                  fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: PCT_FMT, 8: PCT_FMT})

ws = wb.create_sheet("承运商结论总览")
conclusion_rows = []
restrictions = {
    "NMY-01": ("运输条件鉴定书2025-11-28前补齐；补齐前禁止空运且锂电货量占比不超过30.000000%；SSAT续期每5个工作日跟踪", "2025-11-28；2025-12-08", "条件准入，每5个工作日风险监控"),
    "NTH-02": ("无附加限制；纳入常规证照到期监控", "—", "准予准入"),
    "NVN-03": ("本轮不予准入；取得有效道路运输许可并补齐跨境范围证明后方可重新申请", "—", "拒绝本轮准入"),
    "XMT-04": ("B类绩效抵扣仅限本轮；下一季度复查培训与仓储检查闭环", "2026-01-15", "准予扩项"),
    "XVN-05": ("补交B1/B2/B3并澄清A3地址冲突；补正完成前不得上线越南线路", "2025-11-28", "暂缓扩项，限期补正"),
}
for pos, cid in enumerate(CASE_ORDER, start=5):
    c = CASES[cid]
    invalid_n = sum(1 for i in ITEMS_BY_CASE[cid] if i["item_type"] == "核心" and i["status"].startswith("无效-"))
    correction_n = sum(1 for i in ITEMS_BY_CASE[cid] if i["status"].startswith("补正-"))
    conditional_n = sum(1 for i in ITEMS_BY_CASE[cid] if i["status"].startswith("条件-"))
    offset_n = sum(1 for i in ITEMS_BY_CASE[cid] if i["status"] == "绩效抵扣")
    f1 = (f"=COUNTIFS('证照映射明细'!$A$5:$A$42,A{pos},'证照映射明细'!$F$5:$F$42,\"核心\",'证照映射明细'!$M$5:$M$42,\"无效-*\")", invalid_n)
    f2 = (f"=COUNTIFS('证照映射明细'!$A$5:$A$42,A{pos},'证照映射明细'!$M$5:$M$42,\"补正-*\")", correction_n)
    f3 = (f"=COUNTIFS('证照映射明细'!$A$5:$A$42,A{pos},'证照映射明细'!$M$5:$M$42,\"条件-*\")", conditional_n)
    f4 = (f"=COUNTIFS('证照映射明细'!$A$5:$A$42,A{pos},'证照映射明细'!$M$5:$M$42,\"绩效抵扣\")", offset_n)
    f5 = (f"=IF(F{pos}>0,\"不通过\",IF(G{pos}>0,\"限期补正\",IF(H{pos}>0,\"条件通过\",\"通过\")))", FINAL[cid])
    restriction, deadline, risk = restrictions[cid]
    conclusion_rows.append([cid, c["carrier"], c["review_type"], c["lane"], c["lithium"], f1, f2, f3, f4, f5, restriction, deadline, risk])
write_fixed_table(ws, f"{ENTITY} · 承运商准入扩项结论总览（基准日2025-11-15）",
                  ["案件ID", "承运商", "审查类型", "线路范围", "锂电申请", "核心无效数", "补正项数", "条件触发数", "绩效抵扣数", "最终判定", "限制/条件", "整改截止", "风险处置建议"],
                  conclusion_rows, [11, 30, 10, 36, 10, 12, 11, 12, 12, 12, 72, 24, 26],
                  notes="说明：计数列与最终判定均为真实Excel公式；最终判定按SEA-09优先级嵌套计算。",
                  fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT})

ws = wb.create_sheet("整改与风险处置")
rectify_rows = [
    ["NMY-01", "SSAT续期闭环", "2025-12-08前每5个工作日跟踪RN-88021；若2026-01-22前未取得新证，暂停新增货量", "物流履约专员", "2025-12-08", "条件闭环"],
    ["NMY-01", "运输条件鉴定书补齐", "2025-11-28前提交CTA；补齐前禁止空运，锂电货量占比不超过30.000000%", "法务合规专员", "2025-11-28", "条件闭环"],
    ["NTH-02", "常规证照监控", "DLT证照2025-12-15到期，按30天预警规则复核续期安排", "物流履约专员", "2025-12-01", "常规监控"],
    ["NVN-03", "本轮拒绝与重申前置", "驳回本轮准入；重新申请须先取得有效道路运输许可并提交覆盖中越跨境范围的官方证据", "法务合规专员", "—", "风险拦截"],
    ["XMT-04", "B类抵扣复查", "绩效抵扣仅限本轮；下一季度复查培训名册与仓储安全检查报告", "供应链计划专员", "2026-01-15", "常规监控"],
    ["XVN-05", "限期补正", "补交完整培训名册、仓储安全检查报告、最新应急演练记录，并澄清A3地址冲突；补正前不得上线", "国际物流运营专员", "2025-11-28", "暂缓扩项"],
]
write_fixed_table(ws, f"{ENTITY} · 整改跟踪与合作风险处置",
                  ["案件ID", "事项", "处置要求", "责任角色", "截止/复查日", "处置类型"],
                  rectify_rows, [11, 26, 90, 20, 18, 16],
                  notes="说明：整改要求与证据一一对应；不得把绩效抵扣解释为永久免除B类文件。")

ws = wb.create_sheet("汇总复核")
summary_rows = [
    ["审查案件总数", ("=COUNTA('承运商结论总览'!A5:A9)", 5), "个", "应等于5"],
    ["新准入案件数", ("=COUNTIF('承运商结论总览'!C5:C9,\"新准入\")", 3), "个", "NMY-01/NTH-02/NVN-03"],
    ["扩项案件数", ("=COUNTIF('承运商结论总览'!C5:C9,\"扩项\")", 2), "个", "XMT-04/XVN-05"],
    ["通过", ("=COUNTIF('承运商结论总览'!J5:J9,\"通过\")", FINAL_COUNTS["通过"]), "个", "NTH-02、XMT-04"],
    ["条件通过", ("=COUNTIF('承运商结论总览'!J5:J9,\"条件通过\")", FINAL_COUNTS["条件通过"]), "个", "NMY-01"],
    ["限期补正", ("=COUNTIF('承运商结论总览'!J5:J9,\"限期补正\")", FINAL_COUNTS["限期补正"]), "个", "XVN-05"],
    ["不通过", ("=COUNTIF('承运商结论总览'!J5:J9,\"不通过\")", FINAL_COUNTS["不通过"]), "个", "NVN-03"],
    ["矩阵明细行数", ("=COUNTA('证照映射明细'!A5:A42)", 38), "行", "5个案件合计"],
    ["有效项目", ("=COUNTIF('证照映射明细'!M5:M42,\"有效\")", STATUS_COUNTS["有效"]), "行", "状态精确匹配"],
    ["条件触发项目", ("=COUNTIF('证照映射明细'!M5:M42,\"条件-*\")", STATUS_COUNTS["条件"]), "行", "续期在途/锂电例外"],
    ["补正项目", ("=COUNTIF('证照映射明细'!M5:M42,\"补正-*\")", STATUS_COUNTS["补正"]), "行", "证据冲突/无抵扣"],
    ["无效项目", ("=COUNTIF('证照映射明细'!M5:M42,\"无效-*\")", STATUS_COUNTS["无效"]), "行", "过期不采信/范围不符"],
    ["绩效抵扣项目", ("=COUNTIF('证照映射明细'!M5:M42,\"绩效抵扣\")", STATUS_COUNTS["绩效抵扣"]), "行", "XMT-04 B1/B2"],
    ["明细状态勾稽差", ("=B12-B13-B14-B15-B16-B17", 0), "行", "应为0"],
    ["锂电申请案件", ("=COUNTIF('承运商结论总览'!E5:E9,\"是\")", 3), "个", "NMY-01/NTH-02/XMT-04"],
    ["扩项达到抵扣门槛", ("=COUNTIF('扩项绩效抵扣核验'!I5:I6,\"是\")", 1), "个", "XMT-04"],
]
write_fixed_table(ws, f"{ENTITY} · 汇总复核与勾稽",
                  ["指标", "数值", "单位", "复核说明"], summary_rows, [28, 16, 10, 56],
                  notes="说明：全部计数均为真实Excel公式；明细状态勾稽差为0。",
                  fmts={2: INT_FMT})
autowidth(ws, [28, 16, 10, 56])

deliverable_path = os.path.join(DEL, DELIVERABLE_NAME)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:10]

# 回读语义验收：最终状态、明细行数、公式缓存一致
wbv = openpyxl.load_workbook(deliverable_path, data_only=True, read_only=True)
try:
    ws_final = wbv["承运商结论总览"]
    readback_final = {ws_final[f"A{r}"].value: ws_final[f"J{r}"].value for r in range(5, 10)}
    assert readback_final == FINAL, readback_final
    ws_sum = wbv["汇总复核"]
    assert ws_sum["B5"].value == 5
    assert ws_sum["B12"].value == 38
    assert ws_sum["B18"].value == 0
finally:
    wbv.close()

# ============================================================
# 八、stats.json 与清理
# ============================================================
stats = {
    "tid": TID,
    "base_date": BASE_DATE.isoformat(),
    "data_cutoff": DATA_CUTOFF,
    "cases": {
        "total": 5,
        "new": 3,
        "expansion": 2,
        "lithium_applicants": 3,
        "order": CASE_ORDER,
    },
    "final_status": FINAL,
    "final_counts": dict(FINAL_COUNTS),
    "matrix_detail": {
        "rows": len(ALL_ITEMS),
        "status_counts": {
            "有效": STATUS_COUNTS["有效"],
            "条件": STATUS_COUNTS["条件"],
            "补正": STATUS_COUNTS["补正"],
            "无效": STATUS_COUNTS["无效"],
            "绩效抵扣": STATUS_COUNTS["绩效抵扣"],
        },
    },
    "date_boundaries": {
        "NMY-01_ssat_expiry": EXP["nmy_ssat"].isoformat(),
        "NMY-01_days_to_expiry": days_to(EXP["nmy_ssat"]),
        "NMY-01_receipt": "2025-11-06",
        "NMY-01_temp_until": "2026-01-22",
        "NTH-02_dlt_be_raw": "15/12/2568",
        "NTH-02_dlt_ce": EXP["nth_dlt"].isoformat(),
        "NTH-02_days_to_expiry": days_to(EXP["nth_dlt"]),
        "XMT-04_thai_partner_be_raw": "20/05/2569",
        "XMT-04_thai_partner_ce": EXP["xmt_th"].isoformat(),
        "NVN-03_permit_expiry": EXP["nvn_permit"].isoformat(),
        "NVN-03_days_to_expiry": days_to(EXP["nvn_permit"]),
        "NVN-03_receipt": "2025-11-11",
    },
    "lithium": {
        "NMY-01": {"valid_items": 2, "missing_items": 1, "missing": "运输条件鉴定书", "commitment_issue": "2025-11-10", "commitment_deadline": "2025-11-28", "exception": True},
        "NTH-02": {"valid_items": 3, "missing_items": 0, "exception": False},
        "XMT-04": {"valid_items": 3, "missing_items": 0, "exception": False},
    },
    "performance": {
        cid: {
            "window": "2025-10-18~2025-11-14",
            "shipments": p["total"],
            "ontime": p["ontime"],
            "claims": p["claims"],
            "incidents": p["incidents"],
            "ontime_pct_6dp": str(p["ontime_pct"]),
            "claim_pct_6dp": str(p["claim_pct"]),
            "offset_eligible": p["eligible"],
        } for cid, p in PERF.items()
    },
    "deliverable": {
        "file": DELIVERABLE_NAME,
        "sheets": ["口径与状态字典", "证照映射明细", "锂电池专项核验", "扩项绩效抵扣核验", "承运商结论总览", "整改与风险处置", "汇总复核"],
        "formula_cells": len(expected_cache),
        "cache_errors": len(formula_errors),
        "readback_final": readback_final,
    },
    "inputs": [
        "附件01_准入扩项申请与线路范围.xlsx",
        "附件02_资质核验规则与必备矩阵.xlsx",
        "附件03_承运商证照与运营文件摘录.xlsx",
        "附件04_锂电池运输资质证据.xlsx",
        "附件05_官方查验续期与在服绩效.xlsx",
    ],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

for root, dirs, files in os.walk(PKG):
    for d in list(dirs):
        if d == "__pycache__":
            shutil.rmtree(os.path.join(root, d), ignore_errors=True)
    dirs[:] = [d for d in dirs if d != "__pycache__"]
    for fn in files:
        if fn == ".DS_Store":
            try:
                os.remove(os.path.join(root, fn))
            except FileNotFoundError:
                pass

print("FILES WRITTEN")
for f in sorted(os.listdir(ATT)):
    print(" att:", f)
for f in sorted(os.listdir(DEL)):
    print(" del:", f)
print(" stats:", os.path.join(TMP, "stats.json"))
print(" KEY:", FINAL, "detail", dict(STATUS_COUNTS), "formulas", len(expected_cache), "cache_errors", len(formula_errors))
