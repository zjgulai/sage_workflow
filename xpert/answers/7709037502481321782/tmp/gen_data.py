#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037502481321782 商家风险治理工作流 > 复核商家申诉材料（P2，meta_hit=false）
场景：棉朵BloomBaby 2025-12 申诉复核月度批次。36 件申诉完成证据充分性审查、
      原判维持/改判/补充侦查三分流、7 个自然日申诉时效核对、改判后的限制回调联动。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037502481321782"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH_MONTH = "2025-12"
REVIEW_DATE = date(2026, 1, 5)
APPEAL_WINDOW_DAYS = 7
NO_MATERIAL = "无实质矛盾"
OVERDUE_MATERIAL = "逾期不审查"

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
PCT_FMT = "0.0%"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        cell.value = val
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


def split_score(total):
    """100 分证据分按 40/30/30 拆成完整性/真实性/关联性，整数闭合。"""
    completeness = min(40, int(round(total * 0.4)))
    authenticity = min(30, int(round(total * 0.3)))
    relevance = total - completeness - authenticity
    while relevance > 30:
        if authenticity < 30:
            authenticity += 1
        else:
            completeness += 1
        relevance -= 1
    while relevance < 0:
        relevance += 1
        if authenticity > 0:
            authenticity -= 1
        else:
            completeness -= 1
    assert completeness + authenticity + relevance == total
    assert 0 <= completeness <= 40 and 0 <= authenticity <= 30 and 0 <= relevance <= 30
    return completeness, authenticity, relevance


def add_workdays(d0, n):
    cur = d0
    left = n
    while left:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            left -= 1
    return cur


def pct_num(a, b):
    return round(a / b, 6) if b else 0.0

# ============================================================
# 二、申诉批次原始数据（36 件，全部程序内生成并闭合）
# ============================================================
VIOLATION_SEQ = [
    "售假嫌疑", "资质造假", "刷单炒信", "虚假发货",
    "价格违规", "侵权投诉成立", "描述不符", "禁售品上架",
]
MEASURE_BY_VIOLATION = {
    "售假嫌疑": "全店禁售14天+结算冻结15天+搜索降权30天",
    "资质造假": "店铺清退+保证金补缴120000元",
    "刷单炒信": "搜索降权30天+活动准入冻结60天",
    "虚假发货": "类目限制30天+结算冻结15天",
    "价格违规": "活动准入冻结30天+保证金补缴80000元",
    "侵权投诉成立": "类目限制30天+搜索降权30天",
    "描述不符": "搜索降权30天+保证金补缴50000元",
    "禁售品上架": "全店禁售7天+类目限制30天",
}
# 对改判案件指定更贴合回调动作的违规类型与原判措施。
VIOLATION_OVERRIDE = {
    2: "售假嫌疑", 7: "虚假发货", 11: "刷单炒信", 15: "资质造假",
    20: "侵权投诉成立", 25: "禁售品上架", 29: "描述不符", 33: "价格违规",
}
MEASURE_OVERRIDE = {
    2: "全店禁售14天+结算冻结15天+搜索降权30天",
    7: "全店禁售14天+结算冻结15天",
    11: "类目限制30天+搜索降权30天",
    15: "店铺清退+保证金补缴120000元",
    20: "类目限制30天+搜索降权30天",
    25: "12个SKU禁售+类目限制30天",
    29: "搜索降权30天+活动准入冻结60天+保证金补缴50000元",
    33: "活动准入冻结60天+保证金补缴80000元",
}

# idx: (原判分, 申诉分, 原判致命缺陷, 申诉致命缺陷, 实质矛盾类型)
CASE_PLAN = {}
for idx, vals in {
    1: (91, 48, False, True, NO_MATERIAL),
    3: (88, 55, False, False, NO_MATERIAL),
    6: (86, 62, False, False, NO_MATERIAL),
    8: (90, 41, False, True, NO_MATERIAL),
    12: (84, 69, False, False, NO_MATERIAL),
    14: (89, 57, False, False, NO_MATERIAL),
    19: (92, 52, False, False, NO_MATERIAL),
    21: (85, 66, False, False, NO_MATERIAL),
    24: (87, 44, False, True, NO_MATERIAL),
    28: (83, 71, False, False, NO_MATERIAL),
    30: (88, 58, False, False, NO_MATERIAL),
    32: (86, 63, False, True, NO_MATERIAL),
    36: (90, 49, False, False, NO_MATERIAL),
}.items():
    CASE_PLAN[idx] = vals
for idx, vals in {
    4: (89, 76, False, False, OVERDUE_MATERIAL),
    9: (92, 64, False, False, OVERDUE_MATERIAL),
    17: (86, 70, False, False, OVERDUE_MATERIAL),
    26: (90, 81, False, False, OVERDUE_MATERIAL),
    34: (88, 59, False, False, OVERDUE_MATERIAL),
}.items():
    CASE_PLAN[idx] = vals
for idx, vals in {
    2: (88, 92, False, False, "关键事实不成立"),
    7: (86, 84, False, False, "情节程度降低"),
    11: (84, 78, False, False, "违规范围收窄"),
    15: (90, 95, False, False, "关键事实不成立"),
    20: (82, 86, False, False, "情节程度降低"),
    25: (89, 77, False, False, "违规范围收窄"),
    29: (85, 88, False, False, "关键事实不成立"),
    33: (87, 81, False, False, "情节程度降低"),
}.items():
    CASE_PLAN[idx] = vals
for idx, vals in {
    5: (64, 68, False, False, NO_MATERIAL),
    10: (58, 74, False, False, NO_MATERIAL),
    13: (76, 62, True, False, NO_MATERIAL),
    16: (69, 81, False, False, "违规范围收窄"),
    18: (72, 84, False, False, "情节程度降低"),
    22: (66, 57, False, False, NO_MATERIAL),
    23: (78, 77, True, False, "违规范围收窄"),
    27: (74, 82, False, False, "情节程度降低"),
    31: (61, 66, False, False, NO_MATERIAL),
    35: (75, 88, False, False, "关键事实不成立"),
}.items():
    CASE_PLAN[idx] = vals
assert sorted(CASE_PLAN) == list(range(1, 37))

# 申诉间隔天数：<=7 为期限内，8 起为逾期。含 8 件 D7 边界与 2 件 D8 逾期边界。
GAP = {
    1: 4, 2: 5, 3: 2, 4: 9, 5: 6, 6: 7, 7: 3, 8: 7,
    9: 10, 10: 4, 11: 5, 12: 6, 13: 7, 14: 2, 15: 4, 16: 5,
    17: 8, 18: 3, 19: 7, 20: 6, 21: 5, 22: 4, 23: 7, 24: 3,
    25: 6, 26: 11, 27: 5, 28: 7, 29: 4, 30: 2, 31: 6, 32: 7,
    33: 5, 34: 8, 35: 3, 36: 7,
}

PREFIXES = ["晨星", "禾苗", "蓝湾", "青柠", "云杉", "悦贝", "启辰", "暖阳", "木棉", "星桥", "澄心", "鹿鸣"]
SUFFIXES = ["母婴专营店", "亲子用品店", "婴童优选店"]


def route_decision(timely, orig_score, orig_fatal, appeal_score, material):
    if not timely:
        return "原判维持", "逾期不予受理，原判继续执行"
    if orig_fatal or orig_score < 70:
        return "补充侦查", "原判证据链不充分，需补充侦查后再裁量"
    if 70 <= orig_score < 80 and appeal_score >= 80 and material != NO_MATERIAL:
        return "补充侦查", "原判基本充分但申诉强证据形成实质冲突，需补充侦查"
    if orig_score >= 80 and appeal_score >= 75 and material != NO_MATERIAL:
        return "改判", "原判充分但申诉证据足以推翻或限缩原认定"
    return "原判维持", "申诉材料不足以推翻原判"


def modification_type(material):
    return {
        "关键事实不成立": "撤销原判",
        "情节程度降低": "降档改判",
        "违规范围收窄": "范围收窄改判",
    }.get(material, "不适用")


def claim_text(material, timely):
    if not timely:
        return "商家逾期提交申诉，材料未进入实质审查"
    return {
        "关键事实不成立": "商家主张违规关键事实不成立",
        "情节程度降低": "商家主张违规情节或金额认定过重",
        "违规范围收窄": "商家主张违规范围仅覆盖部分商品或订单",
    }.get(material, "商家对原判事实或量罚提出异议")


def evidence_level(score, fatal):
    if fatal:
        return "无效"
    if score >= 80:
        return "强"
    if score >= 75:
        return "较强"
    if score >= 60:
        return "中"
    return "弱"


def original_sufficiency(score, fatal):
    if fatal or score < 70:
        return "不充分"
    if score >= 80:
        return "充分"
    return "基本充分"


cases = []
for idx in range(1, 37):
    orig_score, appeal_score, orig_fatal, appeal_fatal, material = CASE_PLAN[idx]
    oc, oa, orl = split_score(orig_score)
    ac, aa, arl = split_score(appeal_score)
    notice_day = 1 + ((idx - 1) * 7) % 18
    notice = date(2025, 12, notice_day)
    appeal_date = notice + timedelta(days=GAP[idx])
    assert appeal_date.month == 12
    violation = VIOLATION_OVERRIDE.get(idx, VIOLATION_SEQ[(idx - 1) % len(VIOLATION_SEQ)])
    measure = MEASURE_OVERRIDE.get(idx, MEASURE_BY_VIOLATION[violation])
    timely = GAP[idx] <= APPEAL_WINDOW_DAYS
    route, reason = route_decision(timely, orig_score, orig_fatal, appeal_score, material)
    shop = f"{PREFIXES[(idx - 1) % len(PREFIXES)]}{SUFFIXES[(idx - 1) % len(SUFFIXES)]}"
    case = dict(
        idx=idx,
        appeal_id=f"AP202512{idx:03d}",
        merchant_id=f"M26{1000 + idx}",
        shop_name=shop,
        violation_type=violation,
        original_measure=measure,
        decision_date=notice,
        notice_date=notice,
        appeal_date=appeal_date,
        gap_days=GAP[idx],
        deadline=notice + timedelta(days=APPEAL_WINDOW_DAYS),
        timely=timely,
        timeliness="期限内" if timely else "逾期",
        orig_completeness=oc,
        orig_authenticity=oa,
        orig_relevance=orl,
        orig_score=orig_score,
        orig_fatal=orig_fatal,
        orig_sufficiency=original_sufficiency(orig_score, orig_fatal),
        appeal_completeness=ac,
        appeal_authenticity=aa,
        appeal_relevance=arl,
        appeal_score=appeal_score,
        appeal_fatal=appeal_fatal,
        appeal_level=evidence_level(appeal_score, appeal_fatal),
        material=material,
        route=route,
        route_reason=reason,
        mod_type=modification_type(material) if route == "改判" else "不适用",
        claim=claim_text(material, timely),
        review_due=add_workdays(appeal_date, 10),
    )
    cases.append(case)

route_counts = Counter(c["route"] for c in cases)
time_counts = Counter(c["timeliness"] for c in cases)
mod_counts = Counter(c["mod_type"] for c in cases if c["route"] == "改判")
assert len(cases) == 36
assert sum(route_counts.values()) == len(cases)
assert sum(time_counts.values()) == len(cases)
assert sum(mod_counts.values()) == route_counts["改判"]
assert route_counts == {"原判维持": 18, "改判": 8, "补充侦查": 10}
assert time_counts == {"期限内": 31, "逾期": 5}
assert mod_counts == {"撤销原判": 3, "降档改判": 3, "范围收窄改判": 2}

# ============================================================
# 三、证据明细与限制回调数据
# ============================================================
ORIG_EVIDENCE_TYPES = {
    "售假嫌疑": ["商品抽检报告", "订单链路快照", "授权链核验记录", "鉴定意见书"],
    "资质造假": ["资质文件识别记录", "发证机关核验回函", "主体关联快照", "历史年检记录"],
    "刷单炒信": ["异常订单聚类报告", "支付账户关联记录", "物流重量异常清单", "评价文本相似度报告"],
    "虚假发货": ["物流轨迹比对表", "快递重量回传记录", "仓库出库流水", "签收异常抽样"],
    "价格违规": ["商品价格快照", "促销备案差异表", "订单成交明细", "价格巡检日志"],
    "侵权投诉成立": ["权利通知材料", "商品图文比对表", "授权链缺口说明", "投诉材料签收记录"],
    "描述不符": ["商品页面快照", "质量检测报告", "买家投诉抽样", "客服会话摘录"],
    "禁售品上架": ["商品成分识别记录", "禁售规则命中日志", "仓储实物核验记录", "类目发布快照"],
}
APPEAL_EVIDENCE_TYPES = {
    "关键事实不成立": ["发证机关复核回函", "供应链进货发票", "批次检测报告"],
    "情节程度降低": ["交易流水复核表", "物流重量校准记录", "客服补救记录"],
    "违规范围收窄": ["SKU清单拆分表", "订单抽样明细", "仓储批次隔离记录"],
    NO_MATERIAL: ["情况说明书", "内部整改报告", "运营操作日志"],
    OVERDUE_MATERIAL: ["逾期提交说明", "补充材料清单"],
}


def quality_tuple(score, seq, fatal=False):
    if fatal and seq == 1:
        return False, False, True, False
    if score >= 85:
        base = [True, True, False, True]
    elif score >= 75:
        base = [True, seq != 2, False, True]
    elif score >= 60:
        base = [seq != 2, seq == 0, seq == 2 and score < 65, seq != 2]
    else:
        base = [seq == 0, False, seq >= 1, seq == 0]
    return tuple(base)


def build_original_evidence(case):
    types = ORIG_EVIDENCE_TYPES[case["violation_type"]]
    rows = []
    for seq in range(3):
        ts, hv, cb, om = quality_tuple(case["orig_score"], seq, case["orig_fatal"])
        rows.append(dict(
            evidence_id=f"OE-{case['appeal_id']}-{seq + 1:02d}",
            appeal_id=case["appeal_id"], merchant_id=case["merchant_id"], seq=seq + 1,
            evidence_type=types[seq % len(types)], source_system="风控取证平台",
            collect_time=case["notice_date"] - timedelta(days=2 + seq),
            required_element=["违规事实", "交易链路", "主体关联"][seq % 3],
            timestamp_complete="是" if ts else "否",
            hash_verifiable="是" if hv else "否",
            chain_break="是" if cb else "否",
            object_match="是" if om else "否",
            custodian="平台证据保全库",
            note="关键证据链断裂" if cb else ("元数据缺失" if not hv or not ts else "证据元数据完整"),
        ))
    return rows


def build_appeal_evidence(case):
    material_key = case["material"] if case["material"] in APPEAL_EVIDENCE_TYPES else NO_MATERIAL
    types = APPEAL_EVIDENCE_TYPES[material_key]
    rows = []
    n = 3 if case["appeal_score"] >= 60 else 2
    for seq in range(n):
        ts, hv, cb, om = quality_tuple(case["appeal_score"], seq, case["appeal_fatal"])
        rows.append(dict(
            evidence_id=f"AE-{case['appeal_id']}-{seq + 1:02d}",
            appeal_id=case["appeal_id"], merchant_id=case["merchant_id"], seq=seq + 1,
            evidence_type=types[seq % len(types)], source_system="商家申诉材料包",
            collect_time=case["appeal_date"],
            rebuttal_element=["关键事实", "量罚程度", "适用范围"][seq % 3],
            timestamp_complete="是" if ts else "否",
            hash_verifiable="是" if hv else "否",
            chain_break="是" if cb else "否",
            object_match="是" if om else "否",
            custodian="申诉受理系统",
            note="申诉材料无法核验" if cb else ("材料要素存在缺口" if not hv or not ts or not om else "材料可核验"),
        ))
    return rows


orig_evidence_rows = []
appeal_evidence_rows = []
for c in cases:
    orig_evidence_rows.extend(build_original_evidence(c))
    appeal_evidence_rows.extend(build_appeal_evidence(c))
assert len(orig_evidence_rows) == len(cases) * 3
assert len(appeal_evidence_rows) >= len(cases) * 2

# 限制台账：非改判案件按模板生成 2 项，改判案件使用可回调的具体措施。
def default_restrictions(case):
    templates = {
        "售假嫌疑": [("全店禁售", "全店", 14), ("结算冻结", "待结算款", 15)],
        "资质造假": [("店铺清退", "店铺", None), ("保证金补缴", "保证金账户", None)],
        "刷单炒信": [("搜索降权", "全店商品", 30), ("活动准入冻结", "平台活动", 60)],
        "虚假发货": [("类目限制", "相关类目", 30), ("结算冻结", "待结算款", 15)],
        "价格违规": [("活动准入冻结", "平台活动", 30), ("保证金补缴", "保证金账户", None)],
        "侵权投诉成立": [("类目限制", "涉诉类目", 30), ("搜索降权", "涉诉商品", 30)],
        "描述不符": [("搜索降权", "全店商品", 30), ("保证金补缴", "保证金账户", None)],
        "禁售品上架": [("全店禁售", "全店", 7), ("类目限制", "相关类目", 30)],
    }
    out = []
    for z, (typ, scope, days) in enumerate(templates[case["violation_type"]], 1):
        out.append(dict(
            restriction_id=f"RS-{case['appeal_id']}-{z:02d}", appeal_id=case["appeal_id"],
            merchant_id=case["merchant_id"], measure_type=typ, scope=scope,
            start_date=case["notice_date"], end_date=case["notice_date"] + timedelta(days=days) if days else "持续",
            status="执行中", execution_batch=f"OP{case['notice_date'].strftime('%Y%m%d')}",
        ))
    return out


MOD_RESTRICTIONS = {
    2: [("全店禁售", "全店", 14), ("结算冻结", "待结算款", 15), ("搜索降权", "全店商品", 30)],
    7: [("全店禁售", "全店", 14), ("结算冻结", "待结算款", 15)],
    11: [("类目限制", "母婴食品类目", 30), ("搜索降权", "全店商品", 30)],
    15: [("店铺清退", "店铺", None), ("保证金补缴", "保证金账户", None)],
    20: [("类目限制", "涉诉类目", 30), ("搜索降权", "涉诉商品", 30)],
    25: [("SKU禁售", "12个SKU", None), ("类目限制", "相关类目", 30)],
    29: [("搜索降权", "全店商品", 30), ("活动准入冻结", "平台活动", 60), ("保证金补缴", "保证金账户", None)],
    33: [("活动准入冻结", "平台活动", 60), ("保证金补缴", "保证金账户", None)],
}

restriction_rows = []
for c in cases:
    if c["idx"] in MOD_RESTRICTIONS:
        rows = []
        for z, (typ, scope, days) in enumerate(MOD_RESTRICTIONS[c["idx"]], 1):
            rows.append(dict(
                restriction_id=f"RS-{c['appeal_id']}-{z:02d}", appeal_id=c["appeal_id"],
                merchant_id=c["merchant_id"], measure_type=typ, scope=scope,
                start_date=c["notice_date"], end_date=c["notice_date"] + timedelta(days=days) if days else "持续",
                status="执行中", execution_batch=f"OP{c['notice_date'].strftime('%Y%m%d')}",
            ))
    else:
        rows = default_restrictions(c)
    restriction_rows.extend(rows)

# 改判回调动作：8 个改判案件、17 项动作；解除8、降档6、范围收窄3。
def cb(case_idx, mod_type, action_type, original, target, system_object):
    case = cases[case_idx - 1]
    return dict(appeal_id=case["appeal_id"], merchant_id=case["merchant_id"], mod_type=mod_type,
                action_type=action_type, original=original, target=target, system_object=system_object,
                due_date=add_workdays(REVIEW_DATE, 1), owner="平台治理执行组", status="待执行")


callback_seed = [
    cb(2, "撤销原判", "解除", "全店禁售14天", "立即解除并恢复上架", "店铺状态"),
    cb(2, "撤销原判", "解除", "结算冻结15天", "立即解冻待结算款", "结算系统"),
    cb(2, "撤销原判", "解除", "搜索降权30天", "恢复搜索权重", "搜索系统"),
    cb(15, "撤销原判", "解除", "店铺清退", "撤销清退并恢复经营", "店铺状态"),
    cb(15, "撤销原判", "解除", "保证金补缴120000元", "撤销补缴指令", "保证金系统"),
    cb(29, "撤销原判", "解除", "搜索降权30天", "恢复搜索权重", "搜索系统"),
    cb(29, "撤销原判", "解除", "活动准入冻结60天", "解除活动准入冻结", "活动系统"),
    cb(29, "撤销原判", "解除", "保证金补缴50000元", "撤销补缴指令", "保证金系统"),
    cb(7, "降档改判", "降档", "全店禁售14天", "调整为类目限制7天", "店铺状态"),
    cb(7, "降档改判", "降档", "结算冻结15天", "调整为结算冻结7天", "结算系统"),
    cb(20, "降档改判", "降档", "类目限制30天", "调整为类目限制7天", "类目系统"),
    cb(20, "降档改判", "降档", "搜索降权30天", "调整为搜索降权15天", "搜索系统"),
    cb(33, "降档改判", "降档", "活动准入冻结60天", "调整为冻结30天", "活动系统"),
    cb(33, "降档改判", "降档", "保证金补缴80000元", "调整为补缴40000元", "保证金系统"),
    cb(11, "范围收窄改判", "范围收窄", "母婴食品类目限制30天", "收窄至4个问题SKU", "类目系统"),
    cb(11, "范围收窄改判", "范围收窄", "全店搜索降权30天", "解除非问题SKU降权", "搜索系统"),
    cb(25, "范围收窄改判", "范围收窄", "12个SKU禁售", "收窄至3个确认违规SKU", "商品系统"),
]
callback_rows = []
for i, row in enumerate(callback_seed, 1):
    r = dict(row)
    r["action_id"] = f"CB{i:03d}"
    r["action_count"] = 1
    callback_rows.append(r)
callback_case_count = len({r["appeal_id"] for r in callback_rows})
callback_action_count = len(callback_rows)
callback_action_types = Counter(r["action_type"] for r in callback_rows)
assert callback_case_count == 8
assert callback_action_count == 17
assert callback_action_types == {"解除": 8, "降档": 6, "范围收窄": 3}
assert sum(1 for c in cases if c["route"] == "改判") == callback_case_count

# ============================================================
# 四、附件01 申诉批次总账与材料清单
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总账"
ledger_rows = []
for c in cases:
    ledger_rows.append([
        c["appeal_id"], c["merchant_id"], c["shop_name"], c["violation_type"],
        c["decision_date"], c["notice_date"], c["appeal_date"], "商家后台申诉入口",
        c["original_measure"], c["claim"], f"PKG-{c['appeal_id']}", BATCH_MONTH,
        c["review_due"], "待复核" if c["timely"] else "待程序审查",
    ])
write_table(ws, 1,
            ["申诉编号", "商户ID", "店铺名称", "违规类型", "原判决定日", "原判通知日", "申诉提交日", "申诉渠道",
             "原判措施", "申诉主张", "材料包编号", "接收批次", "复核截止日", "案件状态"],
            ledger_rows,
            fmts={5: DATE_FMT, 6: DATE_FMT, 7: DATE_FMT, 13: DATE_FMT},
            widths=[14, 12, 18, 14, 12, 12, 12, 18, 42, 42, 18, 10, 12, 14],
            title=f"{ENTITY} · 附件01 {BATCH_MONTH}商家申诉复核批次总账（36件）",
            notes=["口径：批次按申诉提交月归集；原判通知日为时效起算日；复核截止日为申诉提交日后10个工作日。"])
ws2 = wb.create_sheet("材料清单")
material_rows = []
for c in cases:
    oe = [r for r in orig_evidence_rows if r["appeal_id"] == c["appeal_id"]]
    ae = [r for r in appeal_evidence_rows if r["appeal_id"] == c["appeal_id"]]
    material_rows.append([
        c["appeal_id"], c["merchant_id"], len(oe), len(ae),
        sum(1 for r in oe if r["hash_verifiable"] == "是"), sum(1 for r in ae if r["hash_verifiable"] == "是"),
        "是" if c["orig_fatal"] else "否", "是" if c["appeal_fatal"] else "否",
        "完整" if len(ae) >= 3 and not c["appeal_fatal"] else "存在缺口",
    ])
write_table(ws2, 1,
            ["申诉编号", "商户ID", "原判证据件数", "申诉证据件数", "原判可核验件数", "申诉可核验件数",
             "原判致命缺陷", "申诉致命缺陷", "材料完整性结论"],
            material_rows,
            widths=[14, 12, 14, 14, 16, 16, 14, 14, 18],
            title=f"{ENTITY} · 附件01 {BATCH_MONTH}申诉材料清单",
            notes=["口径：可核验件数指哈希可验证且保管链完整的材料；致命缺陷登记详见附件02/03。"])
wb.save(os.path.join(ATT, "附件01_申诉批次总账与材料清单.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 原判证据链与违规事实
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "原判证据明细"
rows = [[r["evidence_id"], r["appeal_id"], r["merchant_id"], r["seq"], r["evidence_type"], r["source_system"],
         r["collect_time"], r["required_element"], r["timestamp_complete"], r["hash_verifiable"], r["chain_break"],
         r["object_match"], r["custodian"], r["note"]] for r in orig_evidence_rows]
write_table(ws, 1,
            ["证据ID", "申诉编号", "商户ID", "序号", "证据类型", "来源系统", "采集时间", "证明要素",
             "时间戳完整", "哈希可验证", "保管链断裂", "对象匹配", "保管方", "核验备注"],
            rows,
            fmts={7: DATE_FMT},
            widths=[20, 14, 12, 8, 22, 16, 12, 12, 12, 12, 12, 10, 18, 28],
            title=f"{ENTITY} · 附件02 原判证据链明细（108项）",
            notes=["口径：每项证据标注证明要素、时间戳、哈希、保管链与对象匹配；致命缺陷以关键证据保管链断裂为准。"])
ws2 = wb.create_sheet("证据评分汇总")
rows2 = []
for c in cases:
    rows2.append([c["appeal_id"], c["merchant_id"], c["violation_type"], c["orig_completeness"], c["orig_authenticity"],
                  c["orig_relevance"], c["orig_score"], "是" if c["orig_fatal"] else "否", c["orig_sufficiency"]])
write_table(ws2, 1,
            ["申诉编号", "商户ID", "违规类型", "完整性0-40", "真实性0-30", "关联性0-30", "总分0-100", "致命缺陷", "充分性结论"],
            rows2,
            widths=[14, 12, 14, 13, 13, 13, 12, 10, 14],
            title=f"{ENTITY} · 附件02 原判证据充分性评分汇总",
            notes=["评分口径：完整性0-40、真实性0-30、关联性0-30；充分=总分≥80且无致命缺陷，基本充分=70-79，不充分=低于70或存在致命缺陷。"])
ws3 = wb.create_sheet("违规要素口径")
viol_rows = []
for v in VIOLATION_SEQ:
    elems = "违规事实+交易链路+主体关联"
    if v in {"侵权投诉成立", "售假嫌疑", "资质造假"}:
        elems += "+授权链/资质链"
    elif v in {"刷单炒信", "虚假发货"}:
        elems += "+履约/支付异常链"
    elif v in {"价格违规", "描述不符", "禁售品上架"}:
        elems += "+商品/页面/规则命中链"
    viol_rows.append([v, elems, "缺少任一必备要素时完整性按比例扣分；关键要素保管链断裂记致命缺陷"])
write_table(ws3, 1,
            ["违规类型", "必备证明要素", "扣分口径"], viol_rows,
            widths=[16, 52, 64],
            title=f"{ENTITY} · 附件02 违规类型证明要素口径")
wb.save(os.path.join(ATT, "附件02_原判证据链与违规事实.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 商家申诉补充证据明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申诉证据明细"
rows = [[r["evidence_id"], r["appeal_id"], r["merchant_id"], r["seq"], r["evidence_type"], r["source_system"],
         r["collect_time"], r["rebuttal_element"], r["timestamp_complete"], r["hash_verifiable"], r["chain_break"],
         r["object_match"], r["custodian"], r["note"]] for r in appeal_evidence_rows]
write_table(ws, 1,
            ["证据ID", "申诉编号", "商户ID", "序号", "证据类型", "来源系统", "提交时间", "反驳要素",
             "时间戳完整", "哈希可验证", "保管链断裂", "对象匹配", "保管方", "核验备注"],
            rows,
            fmts={7: DATE_FMT},
            widths=[20, 14, 12, 8, 22, 18, 12, 12, 12, 12, 12, 10, 18, 28],
            title=f"{ENTITY} · 附件03 商家申诉补充证据明细（{len(appeal_evidence_rows)}项）",
            notes=["口径：申诉证据按反驳要素归类；逾期案件材料只做形式质量标记，评分不进入实质复核或分流。"])
ws2 = wb.create_sheet("申诉评分汇总")
rows2 = []
for c in cases:
    rows2.append([c["appeal_id"], c["merchant_id"], c["appeal_completeness"], c["appeal_authenticity"],
                  c["appeal_relevance"], c["appeal_score"], "是" if c["appeal_fatal"] else "否",
                  c["appeal_level"], c["material"]])
write_table(ws2, 1,
            ["申诉编号", "商户ID", "完整性0-40", "真实性0-30", "关联性0-30", "总分0-100", "致命缺陷", "证明力等级", "实质矛盾类型"],
            rows2,
            widths=[14, 12, 13, 13, 13, 12, 10, 12, 18],
            title=f"{ENTITY} · 附件03 申诉补充证据证明力评分汇总",
            notes=["评分口径同原判证据；证明力等级：强≥80、较强75-79、中60-74、弱<60；致命缺陷材料记无效；逾期案件评分仅作登记性形式质量标记，不参与分流。"])
ws3 = wb.create_sheet("材料缺陷登记")
defect_rows = []
for c in cases:
    if c["appeal_fatal"] or c["appeal_score"] < 60 or c["timeliness"] == "逾期":
        defect_rows.append([c["appeal_id"], c["merchant_id"], c["timeliness"],
                            "申诉材料致命缺陷" if c["appeal_fatal"] else "证明力不足" if c["appeal_score"] < 60 else "逾期仅登记",
                            c["appeal_score"], "不形成推翻原判的有效证据"])
write_table(ws3, 1,
            ["申诉编号", "商户ID", "时效", "缺陷类型", "申诉总分", "复核影响"], defect_rows,
            widths=[14, 12, 10, 20, 12, 42],
            title=f"{ENTITY} · 附件03 申诉材料缺陷登记")
wb.save(os.path.join(ATT, "附件03_商家申诉补充证据明细.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 申诉复核规则与分流矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "复核规则"
rule_rows = [
    ["AR-01", "申诉时效", "自原判通知日起7个自然日内提交为期限内；第7天为期限内，第8天起为逾期；逾期申诉登记但不受理实质审查，原判维持", "时效核对"],
    ["AR-02", "证据评分", "原判证据与申诉证据均按完整性0-40、真实性0-30、关联性0-30评分，总分0-100", "证据充分性审查"],
    ["AR-03", "原判充分性", "总分≥80且无致命缺陷为充分；70-79且无致命缺陷为基本充分；<70或存在致命缺陷为不充分", "证据充分性审查"],
    ["AR-04", "申诉证明力", "申诉总分≥80为强、75-79为较强、60-74为中、<60为弱；致命缺陷材料记无效", "证据充分性审查"],
    ["AR-05", "补充侦查路径A", "期限内且原判证据<70或存在致命缺陷，无论申诉强弱，均转补充侦查", "三分流"],
    ["AR-06", "补充侦查路径B", "期限内且原判70-79、申诉总分≥80并形成实质矛盾时，转补充侦查而非直接改判", "三分流"],
    ["AR-07", "改判路径", "期限内且原判≥80、申诉总分≥75并形成实质矛盾时，进入改判", "三分流"],
    ["AR-08", "维持路径", "不满足改判或补充侦查条件时原判维持；逾期案件在分流前先行维持", "三分流"],
    ["AR-09", "改判类型", "关键事实不成立对应撤销原判；情节程度降低对应降档改判；违规范围收窄对应范围收窄改判", "改判定性"],
    ["AR-10", "限制回调", "改判结论作出后T+1个工作日内完成限制解除、降档或范围收窄；补充侦查与原判维持不触发放松性回调", "回调联动"],
    ["AR-11", "计数闭合", "批次总量必须等于原判维持+改判+补充侦查，也必须等于期限内+逾期；改判类型合计必须等于改判数", "质量控制"],
]
write_table(ws, 1,
            ["规则编号", "规则名称", "规则口径", "适用环节"], rule_rows,
            widths=[10, 16, 100, 18],
            title=f"{ENTITY} · 附件04 商家申诉复核规则 AR-01~AR-11（2025-12批次）",
            notes=["说明：本规则为月度批次复核口径；所有日期按自然日计算，复核处理时限按工作日计算。"])
ws2 = wb.create_sheet("分流矩阵")
matrix_rows = [
    ["逾期", "任意", "任意", "任意", "原判维持", "逾期不予受理"],
    ["期限内", "<70或致命缺陷", "任意", "任意", "补充侦查", "原判证据链不足"],
    ["期限内", "70-79", "≥80", "有实质矛盾", "补充侦查", "原判基本充分但冲突证据强"],
    ["期限内", "≥80", "≥75", "有实质矛盾", "改判", "申诉证据足以推翻或限缩原认定"],
    ["期限内", "≥80", "<75", "任意", "原判维持", "申诉证明力不足"],
    ["期限内", "充分/基本充分", "任意", "无实质矛盾", "原判维持", "未形成有效反驳"],
]
write_table(ws2, 1,
            ["时效", "原判证据", "申诉总分", "实质矛盾", "分流结论", "理由"], matrix_rows,
            widths=[12, 20, 14, 16, 14, 52],
            title=f"{ENTITY} · 附件04 三分流判定矩阵")
ws3 = wb.create_sheet("时效口径")
time_rows = [
    ["D0", "原判通知日", "起算日，不计入间隔"],
    ["D7", "通知日后第7个自然日", "期限内边界，提交有效"],
    ["D8", "通知日后第8个自然日", "逾期边界，提交无效但登记"],
    ["批次归集", "申诉提交日落在2025-12-01至2025-12-31", "纳入2025-12月度批次"],
]
write_table(ws3, 1,
            ["口径点", "定义", "处理"], time_rows,
            widths=[14, 58, 52],
            title=f"{ENTITY} · 附件04 申诉时效口径")
wb.save(os.path.join(ATT, "附件04_申诉复核规则与分流矩阵.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 限制执行台账与回调规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "限制执行台账"
rows = [[r["restriction_id"], r["appeal_id"], r["merchant_id"], r["measure_type"], r["scope"], r["start_date"],
         r["end_date"], r["status"], r["execution_batch"]] for r in restriction_rows]
write_table(ws, 1,
            ["限制ID", "申诉编号", "商户ID", "限制类型", "作用范围", "开始日", "结束日", "状态", "执行批次"],
            rows,
            fmts={6: DATE_FMT, 7: DATE_FMT},
            widths=[20, 14, 12, 14, 18, 12, 12, 10, 16],
            title=f"{ENTITY} · 附件05 限制执行台账（{len(restriction_rows)}项）",
            notes=["口径：本台账为复核基准日仍在执行或待执行的限制；改判后需要解除、降档或收窄的对象以该台账为准。"])
ws2 = wb.create_sheet("回调联动规则")
link_rows = [
    ["撤销原判", "解除", "全部与原判直接相关的限制", "T+1个工作日", "恢复店铺、结算、搜索、活动与保证金状态"],
    ["降档改判", "降档", "按改判后的违规等级调整限制强度或期限", "T+1个工作日", "不得继续执行原高强度限制"],
    ["范围收窄改判", "范围收窄", "把限制范围收窄至确认违规SKU/订单/类目", "T+1个工作日", "非问题范围同步解除"],
    ["补充侦查", "不回调", "维持既有限制但不得新增同类限制", "侦查终结后复核", "保全证据并登记影响"],
    ["原判维持", "不回调", "原限制继续执行", "不适用", "向商家同步维持理由"],
]
write_table(ws2, 1,
            ["复核结论", "联动动作", "对象口径", "时限", "控制要求"], link_rows,
            widths=[16, 12, 46, 18, 52],
            title=f"{ENTITY} · 附件05 改判后的限制回调联动规则")
ws3 = wb.create_sheet("改判回调预案")
cb_rows = [[r["action_id"], r["appeal_id"], r["merchant_id"], r["mod_type"], r["action_type"], r["original"],
            r["target"], r["system_object"], r["due_date"], r["owner"], r["status"]] for r in callback_rows]
write_table(ws3, 1,
            ["动作ID", "申诉编号", "商户ID", "改判类型", "动作类型", "原限制措施", "目标状态", "系统对象", "执行截止日", "责任组", "状态"],
            cb_rows,
            fmts={9: DATE_FMT},
            widths=[10, 14, 12, 14, 12, 28, 34, 14, 12, 18, 10],
            title=f"{ENTITY} · 附件05 改判回调预案（8案17项）",
            notes=["口径：本预案仅覆盖改判案件；动作计数闭合为解除8项、降档6项、范围收窄3项，共17项。"])
wb.save(os.path.join(ATT, "附件05_限制执行台账与回调规则.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：申诉复核月度批次报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "复核结论总览"
ws_time = wb.create_sheet("申诉时效判定")
ws_ev = wb.create_sheet("证据充分性评分")
ws_route = wb.create_sheet("三分流复核明细")
ws_cb = wb.create_sheet("改判与限制回调")
ws_rep = wb.create_sheet("复核报告与后续动作")

# ---- Sheet2 申诉时效判定 ----
time_header = ["申诉编号", "商户ID", "违规类型", "原判通知日", "申诉提交日", "间隔天数", "申诉截止日", "时效结论", "时效判例", "处理口径"]
for c, h in enumerate(time_header, 1):
    put(ws_time, 3, c, h, bold=True, fill=HDR_FILL)
ws_time.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_MONTH}申诉时效判定明细").font = TITLE_FONT
ws_time.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(time_header))
for i, case in enumerate(cases, 4):
    boundary = "D7期限内边界" if case["gap_days"] == 7 else "D8逾期边界" if case["gap_days"] == 8 else "常规"
    process = "进入实质复核" if case["timely"] else "登记后驳回，不进入实质复核"
    vals = [case["appeal_id"], case["merchant_id"], case["violation_type"], case["notice_date"], case["appeal_date"],
            (f"=E{i}-D{i}", case["gap_days"]), case["deadline"],
            (f"=IF(F{i}<=7,\"期限内\",\"逾期\")", case["timeliness"]), boundary, process]
    fmts = {4: DATE_FMT, 5: DATE_FMT, 6: INT_FMT, 7: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_time, i, col, val, fmt=fmts.get(col))
autowidth(ws_time, [14, 12, 14, 12, 12, 10, 12, 10, 16, 28])
wrap_all(ws_time)

# ---- Sheet3 证据充分性评分 ----
ev_header = ["申诉编号", "商户ID", "违规类型", "原判完整性0-40", "原判真实性0-30", "原判关联性0-30", "原判总分",
             "原判致命缺陷", "原判充分性", "申诉完整性0-40", "申诉真实性0-30", "申诉关联性0-30", "申诉总分",
             "申诉致命缺陷", "申诉证明力", "实质矛盾类型", "复核摘要"]
for c, h in enumerate(ev_header, 1):
    put(ws_ev, 3, c, h, bold=True, fill=HDR_FILL)
ws_ev.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_MONTH}证据充分性评分明细").font = TITLE_FONT
ws_ev.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ev_header))
for i, case in enumerate(cases, 4):
    summary = f"{case['route']}；{case['route_reason']}"
    vals = [case["appeal_id"], case["merchant_id"], case["violation_type"],
            case["orig_completeness"], case["orig_authenticity"], case["orig_relevance"],
            (f"=SUM(D{i}:F{i})", case["orig_score"]), "是" if case["orig_fatal"] else "否",
            (f"=IF(H{i}=\"是\",\"不充分\",IF(G{i}>=80,\"充分\",IF(G{i}>=70,\"基本充分\",\"不充分\")))", case["orig_sufficiency"]),
            case["appeal_completeness"], case["appeal_authenticity"], case["appeal_relevance"],
            (f"=SUM(J{i}:L{i})", case["appeal_score"]), "是" if case["appeal_fatal"] else "否",
            (f"=IF(N{i}=\"是\",\"无效\",IF(M{i}>=80,\"强\",IF(M{i}>=75,\"较强\",IF(M{i}>=60,\"中\",\"弱\"))))", case["appeal_level"]),
            case["material"], summary]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {4, 5, 6, 7, 10, 11, 12, 13} else None
        put(ws_ev, i, col, val, fmt=fmt)
autowidth(ws_ev, [14, 12, 14, 14, 14, 14, 10, 12, 12, 14, 14, 14, 10, 12, 10, 16, 48])
wrap_all(ws_ev)

# ---- Sheet4 三分流复核明细 ----
rt_header = ["申诉编号", "商户ID", "违规类型", "原判措施", "原判通知日", "申诉提交日", "间隔天数", "时效结论",
             "原判完整性", "原判真实性", "原判关联性", "原判总分", "原判致命缺陷", "申诉完整性", "申诉真实性",
             "申诉关联性", "申诉总分", "申诉致命缺陷", "实质矛盾类型", "分流结论", "改判类型", "复核动作说明"]
for c, h in enumerate(rt_header, 1):
    put(ws_route, 3, c, h, bold=True, fill=HDR_FILL)
ws_route.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_MONTH}申诉复核三分流明细").font = TITLE_FONT
ws_route.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rt_header))
for i, case in enumerate(cases, 4):
    route_formula = (f"=IF(H{i}=\"逾期\",\"原判维持\",IF(OR(M{i}=\"是\",L{i}<70),\"补充侦查\","
                     f"IF(AND(L{i}>=70,L{i}<80,Q{i}>=80,S{i}<>\"{NO_MATERIAL}\"),\"补充侦查\","
                     f"IF(AND(L{i}>=80,Q{i}>=75,S{i}<>\"{NO_MATERIAL}\"),\"改判\",\"原判维持\"))))")
    mod_formula = (f"=IF(T{i}<>\"改判\",\"不适用\",IF(S{i}=\"关键事实不成立\",\"撤销原判\","
                   f"IF(S{i}=\"情节程度降低\",\"降档改判\",\"范围收窄改判\")))")
    vals = [case["appeal_id"], case["merchant_id"], case["violation_type"], case["original_measure"],
            case["notice_date"], case["appeal_date"],
            (f"=F{i}-E{i}", case["gap_days"]),
            (f"=IF(G{i}<=7,\"期限内\",\"逾期\")", case["timeliness"]),
            case["orig_completeness"], case["orig_authenticity"], case["orig_relevance"],
            (f"=SUM(I{i}:K{i})", case["orig_score"]), "是" if case["orig_fatal"] else "否",
            case["appeal_completeness"], case["appeal_authenticity"], case["appeal_relevance"],
            (f"=SUM(N{i}:P{i})", case["appeal_score"]), "是" if case["appeal_fatal"] else "否",
            case["material"], (route_formula, case["route"]), (mod_formula, case["mod_type"]), case["route_reason"]]
    for col, val in enumerate(vals, 1):
        fmt = DATE_FMT if col in {5, 6} else INT_FMT if col in {7, 9, 10, 11, 12, 14, 15, 16, 17} else None
        put(ws_route, i, col, val, fmt=fmt)
autowidth(ws_route, [14, 12, 14, 34, 12, 12, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 16, 12, 14, 46])
wrap_all(ws_route)

# ---- Sheet5 改判与限制回调 ----
ws_cb.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_MONTH}改判案件与限制回调联动").font = TITLE_FONT
ws_cb.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
ws_cb.cell(row=3, column=1, value="改判案件汇总").font = SECT_FONT
cb_sum_headers = ["申诉编号", "商户ID", "改判类型", "原判措施摘要", "回调动作数", "执行截止日", "责任组", "联动状态"]
for c, h in enumerate(cb_sum_headers, 1):
    put(ws_cb, 4, c, h, bold=True, fill=HDR_FILL)
modified_cases = [c for c in cases if c["route"] == "改判"]
cb_count_by_case = Counter(r["appeal_id"] for r in callback_rows)
for ri, case in enumerate(modified_cases, 5):
    vals = [case["appeal_id"], case["merchant_id"], case["mod_type"], case["original_measure"],
            (f"=COUNTIF($B$16:$B$32,A{ri})", cb_count_by_case[case["appeal_id"]]),
            add_workdays(REVIEW_DATE, 1), "平台治理执行组", "待执行"]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col == 5 else DATE_FMT if col == 6 else None
        put(ws_cb, ri, col, val, fmt=fmt)
ws_cb.cell(row=14, column=1, value="回调动作明细").font = SECT_FONT
cb_headers = ["动作ID", "申诉编号", "商户ID", "改判类型", "动作类型", "原限制措施", "目标状态", "系统对象", "执行截止日", "动作计数", "状态"]
for c, h in enumerate(cb_headers, 1):
    put(ws_cb, 15, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(callback_rows, 16):
    vals = [row["action_id"], row["appeal_id"], row["merchant_id"], row["mod_type"], row["action_type"], row["original"],
            row["target"], row["system_object"], row["due_date"], row["action_count"], row["status"]]
    for col, val in enumerate(vals, 1):
        fmt = DATE_FMT if col == 9 else INT_FMT if col == 10 else None
        put(ws_cb, ri, col, val, fmt=fmt)
total_row = 33
put(ws_cb, total_row, 1, "回调动作合计", bold=True)
put(ws_cb, total_row, 10, ("=SUM(J16:J32)", callback_action_count), fmt=INT_FMT, bold=True)
put(ws_cb, total_row, 11, "闭合", bold=True)
ws_cb.cell(row=35, column=1,
           value="口径：执行截止日为复核结论日2026-01-05后1个工作日，即2026-01-06；补充侦查与原判维持不触发放松性回调。").font = NOTE_FONT
ws_cb.merge_cells(start_row=35, start_column=1, end_row=35, end_column=11)
autowidth(ws_cb, [12, 14, 12, 14, 12, 30, 34, 14, 12, 10, 10])
wrap_all(ws_cb)

# ---- Sheet1 复核结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_MONTH}商家申诉复核月度批次结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
summary_rows = [
    ("申诉批次总量", (f"=COUNTA('三分流复核明细'!$A$4:$A$39)", len(cases)), "件", "2025-12提交并纳入月度批次的申诉"),
    ("期限内申诉", (f"=COUNTIF('三分流复核明细'!$H$4:$H$39,\"期限内\")", time_counts["期限内"]), "件", "间隔天数≤7个自然日"),
    ("逾期申诉", (f"=COUNTIF('三分流复核明细'!$H$4:$H$39,\"逾期\")", time_counts["逾期"]), "件", "间隔天数≥8个自然日"),
    ("原判维持", (f"=COUNTIF('三分流复核明细'!$T$4:$T$39,\"原判维持\")", route_counts["原判维持"]), "件", "含逾期不予受理与实质审查后维持"),
    ("改判", (f"=COUNTIF('三分流复核明细'!$T$4:$T$39,\"改判\")", route_counts["改判"]), "件", "申诉证据足以推翻或限缩原认定"),
    ("补充侦查", (f"=COUNTIF('三分流复核明细'!$T$4:$T$39,\"补充侦查\")", route_counts["补充侦查"]), "件", "原判证据不足或强冲突待查证"),
    ("分流计数闭合", (f"=IF(B4=B7+B8+B9,\"闭合\",\"不闭合\")", "闭合"), "校验", "批次总量=维持+改判+补侦"),
    ("时效计数闭合", (f"=IF(B4=B5+B6,\"闭合\",\"不闭合\")", "闭合"), "校验", "批次总量=期限内+逾期"),
    ("D7期限内边界判例", (f"=COUNTIF('三分流复核明细'!$G$4:$G$39,7)", sum(1 for c in cases if c["gap_days"] == 7)), "件", "第7个自然日提交仍有效"),
    ("D8逾期边界判例", (f"=COUNTIF('三分流复核明细'!$G$4:$G$39,8)", sum(1 for c in cases if c["gap_days"] == 8)), "件", "第8个自然日提交即逾期"),
    ("撤销原判", (f"=COUNTIF('三分流复核明细'!$U$4:$U$39,\"撤销原判\")", mod_counts["撤销原判"]), "件", "关键事实不成立"),
    ("降档改判", (f"=COUNTIF('三分流复核明细'!$U$4:$U$39,\"降档改判\")", mod_counts["降档改判"]), "件", "情节程度降低"),
    ("范围收窄改判", (f"=COUNTIF('三分流复核明细'!$U$4:$U$39,\"范围收窄改判\")", mod_counts["范围收窄改判"]), "件", "违规范围收窄"),
    ("改判回调案件数", (f"=COUNTA('改判与限制回调'!$A$5:$A$12)", callback_case_count), "案", "全部改判案件均触发联动"),
    ("回调动作数", (f"=SUM('改判与限制回调'!$J$16:$J$32)", callback_action_count), "项", "解除8+降档6+范围收窄3"),
    ("回调动作闭合", (f"=IF(B18=SUM('改判与限制回调'!$E$5:$E$12),\"闭合\",\"不闭合\")", "闭合"), "校验", "动作明细合计=案件汇总动作数"),
    ("改判率", (f"=B8/B4", pct_num(route_counts["改判"], len(cases))), "比例", "改判/批次总量"),
    ("补充侦查率", (f"=B9/B4", pct_num(route_counts["补充侦查"], len(cases))), "比例", "补充侦查/批次总量"),
    ("原判维持率", (f"=B7/B4", pct_num(route_counts["原判维持"], len(cases))), "比例", "维持/批次总量"),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = PCT_FMT if ri in {20, 21, 22} else INT_FMT if col == 2 and isinstance(val, tuple) and isinstance(val[1], int) else None
        put(ws, ri, col, val, fmt=fmt)
# 动作类型分布小表
r0 = 25
ws.cell(row=r0, column=1, value="回调动作类型分布").font = SECT_FONT
for c, h in enumerate(["动作类型", "动作数", "占回调动作比例"], 1):
    put(ws, r0 + 1, c, h, bold=True, fill=HDR_FILL)
action_order = ["解除", "降档", "范围收窄"]
for j, typ in enumerate(action_order, r0 + 2):
    cnt = callback_action_types[typ]
    put(ws, j, 1, typ)
    put(ws, j, 2, (f"=COUNTIF('改判与限制回调'!$E$16:$E$32,A{j})", cnt), fmt=INT_FMT)
    put(ws, j, 3, (f"=B{j}/$B$18", pct_num(cnt, callback_action_count)), fmt=PCT_FMT)
put(ws, r0 + 5, 1, "合计", bold=True)
put(ws, r0 + 5, 2, (f"=SUM(B{r0 + 2}:B{r0 + 4})", callback_action_count), fmt=INT_FMT, bold=True)
put(ws, r0 + 5, 3, (f"=SUM(C{r0 + 2}:C{r0 + 4})", 1.0), fmt=PCT_FMT, bold=True)
autowidth(ws, [24, 14, 14, 58])
wrap_all(ws)

# ---- Sheet6 复核报告与后续动作 ----
report_rows = [
    ["批次结论", f"2025-12月度批次共{len(cases)}件申诉：原判维持{route_counts['原判维持']}件、改判{route_counts['改判']}件、补充侦查{route_counts['补充侦查']}件；分流计数闭合。", "三分流复核明细"],
    ["时效结论", f"期限内{time_counts['期限内']}件、逾期{time_counts['逾期']}件；D7边界{sum(1 for c in cases if c['gap_days'] == 7)}件均认定有效，D8边界{sum(1 for c in cases if c['gap_days'] == 8)}件均认定逾期。", "申诉时效判定"],
    ["证据结论", f"原判证据不充分{sum(1 for c in cases if c['orig_sufficiency'] == '不充分')}件，其中致命缺陷{sum(1 for c in cases if c['orig_fatal'])}件；申诉强或较强证据{sum(1 for c in cases if c['appeal_level'] in {'强', '较强'})}件（逾期案件评分仅作形式质量标记，不参与分流）。", "证据充分性评分"],
    ["改判结构", f"改判{route_counts['改判']}件：撤销原判{mod_counts['撤销原判']}件、降档改判{mod_counts['降档改判']}件、范围收窄改判{mod_counts['范围收窄改判']}件；类型计数闭合。", "三分流复核明细"],
    ["回调联动", f"{callback_case_count}个改判案件全部进入限制回调，共{callback_action_count}项动作：解除{callback_action_types['解除']}项、降档{callback_action_types['降档']}项、范围收窄{callback_action_types['范围收窄']}项；执行截止日2026-01-06。", "改判与限制回调"],
    ["补充侦查要求", "10件补充侦查案件须补齐关键证据链、发证机关核验或物流/支付链路复核；侦查期间维持既有限制但不得新增同类限制。", "复核规则AR-05/AR-06/AR-10"],
    ["商家沟通", "维持案件须披露维持理由与证据缺口；改判案件须同步回调完成时点；逾期案件只告知程序性驳回，不作实体评价。", "复核规则AR-01/AR-08"],
    ["下月质量控制", "对原判证据不充分案件回溯取样规则，重点检查保管链断裂、哈希缺失与对象不匹配；把D7/D8时效边界纳入自动校验。", "附件02/03缺陷登记"],
]
write_table(ws_rep, 1,
            ["复核主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 110, 32],
            title=f"{ENTITY} · {BATCH_MONTH}商家申诉复核报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY} 平台治理复核组；复核结论日{REVIEW_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH_MONTH}商家申诉复核月度批次报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:5]
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")

# ============================================================
# 十、禁用词扫描、附件公式误存扫描、stats.json
# ============================================================
BAD_TOKENS = ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]


def scan_text_blob(text, label):
    hits = []
    for token in BAD_TOKENS:
        if token in text:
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

orig_suff_counts = Counter(c["orig_sufficiency"] for c in cases)
appeal_level_counts = Counter(c["appeal_level"] for c in cases)
violation_counts = Counter(c["violation_type"] for c in cases)
exact_d7 = sum(1 for c in cases if c["gap_days"] == 7)
boundary_d8 = sum(1 for c in cases if c["gap_days"] == 8)
strong_appeal = sum(1 for c in cases if c["appeal_level"] in {"强", "较强"})

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch_month=BATCH_MONTH,
    review_date=REVIEW_DATE.isoformat(),
    appeal_window_days=APPEAL_WINDOW_DAYS,
    batch=dict(
        total_cases=len(cases),
        original_evidence_items=len(orig_evidence_rows),
        appeal_evidence_items=len(appeal_evidence_rows),
        restriction_items=len(restriction_rows),
    ),
    routes=dict(
        counts=dict(route_counts),
        closure=sum(route_counts.values()) == len(cases),
        rates={k: round(v / len(cases), 6) for k, v in route_counts.items()},
    ),
    timeliness=dict(
        counts=dict(time_counts),
        exact_d7_cases=exact_d7,
        boundary_d8_cases=boundary_d8,
        overdue_cases=time_counts["逾期"],
        closure=sum(time_counts.values()) == len(cases),
        gap_distribution=dict(sorted(Counter(c["gap_days"] for c in cases).items())),
    ),
    evidence=dict(
        original_sufficiency=dict(orig_suff_counts),
        original_fatal_cases=sum(1 for c in cases if c["orig_fatal"]),
        appeal_level=dict(appeal_level_counts),
        appeal_fatal_cases=sum(1 for c in cases if c["appeal_fatal"]),
        strong_or_stronger_appeals=strong_appeal,
        appeal_score_scope="逾期案件评分仅作登记性形式质量标记，不参与分流",
    ),
    modification=dict(
        modified_cases=route_counts["改判"],
        subtype_counts=dict(mod_counts),
        subtype_closure=sum(mod_counts.values()) == route_counts["改判"],
        callback_cases=callback_case_count,
        callback_actions=callback_action_count,
        callback_action_types=dict(callback_action_types),
        callback_action_closure=sum(callback_action_types.values()) == callback_action_count,
        callback_due_date=add_workdays(REVIEW_DATE, 1).isoformat(),
    ),
    violations=dict(violation_counts),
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
    cases=[dict(
        appeal_id=c["appeal_id"], merchant_id=c["merchant_id"], violation_type=c["violation_type"],
        notice_date=c["notice_date"].isoformat(), appeal_date=c["appeal_date"].isoformat(),
        gap_days=c["gap_days"], timeliness=c["timeliness"], orig_score=c["orig_score"],
        orig_fatal=c["orig_fatal"], orig_sufficiency=c["orig_sufficiency"], appeal_score=c["appeal_score"],
        appeal_fatal=c["appeal_fatal"], appeal_level=c["appeal_level"], material=c["material"],
        route=c["route"], mod_type=c["mod_type"],
    ) for c in cases],
    assertions=dict(
        total_is_36=len(cases) == 36,
        route_closure=sum(route_counts.values()) == len(cases),
        time_closure=sum(time_counts.values()) == len(cases),
        modification_subtype_closure=sum(mod_counts.values()) == route_counts["改判"],
        callback_case_matches_modification=callback_case_count == route_counts["改判"],
        callback_action_closure=sum(callback_action_types.values()) == callback_action_count,
        evidence_rows_closed=len(orig_evidence_rows) == len(cases) * 3,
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
    "total": len(cases), "routes": dict(route_counts), "timeliness": dict(time_counts),
    "modified": route_counts["改判"], "callback_cases": callback_case_count,
    "callback_actions": callback_action_count,
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
