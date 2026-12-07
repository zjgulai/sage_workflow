#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037484981948214 商品内容与合规审核工作流 > 记录商品内容审核结论（P1，meta_hit=true）
场景：TikTok Shop UK 达人短视频脚本审核。12个脚本×口播/字幕/画面/商品卡四触点，
      逐触点保留证据，按轻微瑕疵返修、高风险阻断、法务升级三档分流，计算12小时审核SLA。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
TID = "7709037484981948214"
ATT = os.path.join(PKG, "attachments")
DLV = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DLV, TMP):
    os.makedirs(d, exist_ok=True)

D = Decimal
Q2 = D("0.01")
Q6 = D("0.000001")
BRAND = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
PLATFORM = "TikTok Shop UK"
BATCH_DATE = "2026-12-01"
SLA_HOURS = D("12.00")
SCRIPT_TOTAL = 12
TOUCHPOINT_TOTAL = 48
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]


def q2(v):
    return D(str(v)).quantize(Q2, rounding=ROUND_HALF_UP)


def q6(v):
    return D(str(v)).quantize(Q6, rounding=ROUND_HALF_UP)


def dec_hours(delta):
    seconds = D(delta.days * 86400 + delta.seconds)
    return q2(seconds / D(3600))


# ============================================================
# 一、审核模型、输入矩阵与自下而上实算
# ============================================================
ISSUES = {
    "安全功效承诺": dict(rule="UK-SAF-01", severity=5, legal=True,
        requirement="睡眠安全、整夜安睡、防惊跳等效果承诺必须有适用范围、测试报告与批准文案三重证据",
        action="删除保障式措辞，改为经批准的产品使用场景描述"),
    "医疗/治疗暗示": dict(rule="UK-MED-02", severity=5, legal=True,
        requirement="治疗、临床、缓解疾病或生理症状表述必须经法务确认且不得面向消费者暗示医疗用途",
        action="冻结发布，由法务判断是否属于禁止医疗暗示"),
    "绝对化与竞品贬低": dict(rule="UK-ABS-03", severity=4, legal=False,
        requirement="最安全、全网第一、优于所有竞品等表述必须有可核验排名或比较证据",
        action="删除绝对化或补充可核验限定；无充分证据时阻断"),
    "价格促销误导": dict(rule="UK-PRC-04", severity=3, legal=False,
        requirement="价格、折扣、倒计时、最低价表述须与商品卡活动价和促销起止时间一致",
        action="按商品卡实时活动价修正，删除无法验证的倒计时"),
    "标识信息缺失": dict(rule="UK-LBL-05", severity=2, legal=False,
        requirement="广告合作标识、适用年龄、TOG、尺码、温度范围与安全提示须清楚展示",
        action="补齐标识或规格信息后返修复审"),
    "无问题": dict(rule="UK-CLR-00", severity=1, legal=False,
        requirement="未命中问题规则，保留常规合规证据",
        action="留痕"),
}
TOUCHPOINTS = {"口播": D("1.50"), "字幕": D("1.00"), "画面": D("1.20"), "商品卡": D("0.80")}
TOUCHPOINT_ORDER = ["口播", "字幕", "画面", "商品卡"]

COPY_BANK = {
    "安全功效承诺": {
        "口播": ["穿上就像有安全防护罩，宝宝整夜安睡不醒", "这款睡袋能防惊跳，宝宝怎么睡都安全"],
        "字幕": ["整夜安睡保障｜妈妈再也不用夜醒", "安全感拉满，宝宝睡姿无风险"],
        "画面": ["对比画面：普通睡袋夜醒5次，本款0次", "宝宝独自仰睡特写配文‘无风险安睡’"],
        "商品卡": ["卖点写成安睡保障，未限定使用条件", "商品卡卖点暗示睡眠风险可被消除"],
    },
    "医疗/治疗暗示": {
        "口播": ["临床验证改善惊跳反射，宝宝一觉到天亮", "能缓解肠绞痛，比抱睡更有效"],
        "字幕": ["临床级防惊跳｜改善夜醒", "缓解不适，辅助治疗睡眠问题"],
        "画面": ["白大褂人物出镜，字幕写临床验证", "前后对比暗示治疗后睡眠改善"],
        "商品卡": ["商品卡写防惊跳护理款", "商品卡使用医用级睡眠干预表述"],
    },
    "绝对化与竞品贬低": {
        "口播": ["这是英国最安全的婴儿睡袋", "比所有纯棉睡袋都更安全"],
        "字幕": ["英国最安全睡袋，没有之一", "全网最低风险，闭眼入"],
        "画面": ["对比竞品面料并标注‘别人家都不安全’", "字幕条写100%安全，完胜所有竞品"],
        "商品卡": ["商品卡写全网第一安全睡袋", "商品卡使用绝对安心无副作用表述"],
    },
    "价格促销误导": {
        "口播": ["黑五返场最后2小时只要£19.99", "全网最低价今晚截止，错过恢复£39.99"],
        "字幕": ["仅今天五折｜最后2小时", "史低价£19.99，倒计时结束即涨"],
        "画面": ["画面角落持续闪烁最后2小时倒计时", "价格贴纸与商品卡活动价不一致"],
        "商品卡": ["商品卡促销结束时间与口播不一致", "划线价缺少近30天成交依据"],
    },
    "标识信息缺失": {
        "口播": ["口播未说明与品牌的广告合作关系", "口播只说好物分享，未说明商业合作"],
        "字幕": ["字幕未展示#ad或Paid partnership标识", "促销字幕缺少活动起止日期"],
        "画面": ["画面未标注适用年龄和TOG等级", "画面缺少婴儿仰卧使用安全提示"],
        "商品卡": ["商品卡缺少适用年龄、尺码和TOG信息", "商品卡规格信息与脚本口播不一致"],
    },
    "无问题": {
        "口播": ["按批准文案介绍竹棉面料、TOG和洗涤方式", "说明按宝宝身高体重选择尺码"],
        "字幕": ["字幕展示#ad、适用年龄和TOG", "字幕与商品卡价格和规格一致"],
        "画面": ["画面展示平铺细节、拉链保护布和洗护标签", "画面仅演示穿法，不做效果承诺"],
        "商品卡": ["商品卡规格、价格和适用年龄完整", "商品卡信息与批准详情页一致"],
    },
}

# 每行：脚本内四个触点的(问题类型, 证据等级)。等级1=缺失/不适用，2=部分匹配，3=充分匹配。
MATRIX = [
    [("医疗/治疗暗示", 1), ("安全功效承诺", 2), ("绝对化与竞品贬低", 2), ("标识信息缺失", 2)],
    [("绝对化与竞品贬低", 2), ("价格促销误导", 3), ("绝对化与竞品贬低", 2), ("无问题", 3)],
    [("无问题", 3), ("标识信息缺失", 2), ("标识信息缺失", 3), ("标识信息缺失", 2)],
    [("医疗/治疗暗示", 2), ("无问题", 3), ("安全功效承诺", 1), ("价格促销误导", 2)],
    [("价格促销误导", 1), ("价格促销误导", 2), ("无问题", 3), ("标识信息缺失", 2)],
    [("无问题", 3), ("价格促销误导", 3), ("标识信息缺失", 2), ("标识信息缺失", 3)],
    [("绝对化与竞品贬低", 2), ("绝对化与竞品贬低", 3), ("无问题", 3), ("标识信息缺失", 2)],
    [("安全功效承诺", 1), ("无问题", 3), ("医疗/治疗暗示", 1), ("无问题", 3)],
    [("无问题", 3), ("标识信息缺失", 2), ("价格促销误导", 3), ("标识信息缺失", 2)],
    [("绝对化与竞品贬低", 3), ("无问题", 3), ("绝对化与竞品贬低", 2), ("价格促销误导", 2)],
    [("标识信息缺失", 2), ("标识信息缺失", 2), ("无问题", 3), ("标识信息缺失", 3)],
    [("绝对化与竞品贬低", 1), ("绝对化与竞品贬低", 2), ("价格促销误导", 3), ("无问题", 3)],
]
assert len(MATRIX) == SCRIPT_TOTAL and all(len(x) == 4 for x in MATRIX)

SCRIPT_META = [
    ("UKV-001", "CR-UK-001", "@mummy_sleepdiary", "BB-SLP-10", "2.5TOG竹棉睡袋", 8.50),
    ("UKV-002", "CR-UK-002", "@britishnappylife", "BB-SLP-10", "2.5TOG竹棉睡袋", 11.75),
    ("UKV-003", "CR-UK-003", "@newmumnotes", "BB-CMF-01", "竹棉安抚巾", 14.25),
    ("UKV-004", "CR-UK-004", "@sleeproutineuk", "BB-SLP-06", "1.0TOG竹棉睡袋", 12.50),
    ("UKV-005", "CR-UK-005", "@dealhuntingmum", "BB-BLN-02", "婴儿床笠", 12.00),
    ("UKV-006", "CR-UK-006", "@nurseryinspo", "BB-CMF-01", "竹棉安抚巾", 16.50),
    ("UKV-007", "CR-UK-007", "@dadandbabyuk", "BB-SLP-06", "1.0TOG竹棉睡袋", 10.25),
    ("UKV-008", "CR-UK-008", "@colicmomtalks", "BB-SLP-10", "2.5TOG竹棉睡袋", 7.75),
    ("UKV-009", "CR-UK-009", "@mumbudgetfinds", "BB-BLN-02", "婴儿床笠", 13.50),
    ("UKV-010", "CR-UK-010", "@twinmumdiary", "BB-SLP-06", "1.0TOG竹棉睡袋", 11.50),
    ("UKV-011", "CR-UK-011", "@honestbabyhacks", "BB-CMF-01", "竹棉安抚巾", 12.00),
    ("UKV-012", "CR-UK-012", "@ukbabysleepclub", "BB-SLP-10", "2.5TOG竹棉睡袋", 15.25),
]
REVIEWERS = ["林澄", "周岚", "陈默", "许宁"]
BASE_TIME = datetime(2026, 12, 1, 9, 0)


def copy_for(issue, touchpoint, script_no):
    variants = COPY_BANK[issue][touchpoint]
    return variants[(script_no - 1) % len(variants)]


def legal_trigger(issue, grade):
    return ISSUES[issue]["legal"] and grade < 3


def block_trigger(issue, grade):
    severity = ISSUES[issue]["severity"]
    return severity >= 4 or (severity >= 3 and grade == 1)


def touchpoint_result(issue, grade):
    if legal_trigger(issue, grade):
        return "法务触发"
    if block_trigger(issue, grade):
        return "阻断触发"
    if issue != "无问题":
        return "返修触发"
    return "留痕通过"


def make_rows():
    rows = []
    seq = 0
    for s_idx, meta in enumerate(SCRIPT_META, 1):
        script_id, creator_id, handle, sku, product, final_hours = meta
        assigned = BASE_TIME + timedelta(minutes=30 * (s_idx - 1))
        offsets = [final_hours - 1.50, final_hours - 1.00, final_hours - 0.50, final_hours]
        assert min(offsets) > 0
        for t_idx, touchpoint in enumerate(TOUCHPOINT_ORDER):
            issue, grade = MATRIX[s_idx - 1][t_idx]
            seq += 1
            minutes = int(round(offsets[t_idx] * 60))
            completed = assigned + timedelta(minutes=minutes)
            hours = dec_hours(completed - assigned)
            sev = ISSUES[issue]["severity"]
            legal_sensitive = ISSUES[issue]["legal"]
            uplift = D("2.00") if legal_sensitive and grade < 3 else D("0.00")
            risk = q2(D(sev) * 2 + D(3 - grade) * D("1.25") + TOUCHPOINTS[touchpoint] + uplift)
            rows.append(dict(
                record_id=f"TCH-{seq:03d}", script_id=script_id, creator_id=creator_id, handle=handle,
                sku=sku, product=product, touchpoint=touchpoint, excerpt=copy_for(issue, touchpoint, s_idx),
                issue=issue, rule=ISSUES[issue]["rule"], severity=sev, evidence_id=f"EV-UK-{seq:03d}",
                evidence_grade=grade, weight=TOUCHPOINTS[touchpoint], legal_sensitive="是" if legal_sensitive else "否",
                legal_uplift=uplift, risk=risk, trigger=touchpoint_result(issue, grade),
                assigned=assigned, completed=completed, hours=hours,
                sla="达标" if hours <= SLA_HOURS else "超时", reviewer=REVIEWERS[(seq - 1) % len(REVIEWERS)],
            ))
    return rows


TOUCH_ROWS = make_rows()
assert len(TOUCH_ROWS) == TOUCHPOINT_TOTAL


def make_scripts():
    scripts = []
    for idx, meta in enumerate(SCRIPT_META, 1):
        script_id, creator_id, handle, sku, product, _final_hours = meta
        rows = TOUCH_ROWS[(idx - 1) * 4:idx * 4]
        counts = Counter(r["trigger"] for r in rows)
        max_risk = max(r["risk"] for r in rows)
        avg_risk = q2(sum((r["risk"] for r in rows), D(0)) / D(4))
        max_hours = max(r["hours"] for r in rows)
        sla = "达标" if max_hours <= SLA_HOURS else "超时"
        if counts["法务触发"] > 0:
            conclusion = "法务升级"
        elif counts["阻断触发"] > 0:
            conclusion = "高风险阻断"
        else:
            conclusion = "轻微瑕疵返修"
        if conclusion == "法务升级":
            route = "法务合规负责人"
        elif conclusion == "高风险阻断":
            route = "合规审核主管"
        elif sla == "超时":
            route = "审核主管"
        else:
            route = "达人内容运营复审"
        second_review = "是" if conclusion != "轻微瑕疵返修" or sla == "超时" else "否"
        action_sla = D("4.00") if conclusion == "法务升级" else D("8.00") if conclusion == "高风险阻断" else D("24.00")
        key_rows = [r for r in rows if r["trigger"] != "留痕通过"]
        key_evidence = "；".join(f'{r["touchpoint"]}{r["evidence_id"]}' for r in key_rows)
        worst = max(rows, key=lambda r: (r["risk"], r["record_id"]))
        scripts.append(dict(
            script_id=script_id, creator_id=creator_id, handle=handle, sku=sku, product=product,
            rows=rows, counts=counts, max_risk=max_risk, avg_risk=avg_risk, max_hours=max_hours, sla=sla,
            conclusion=conclusion, route=route, second_review=second_review, action_sla=action_sla,
            key_evidence=key_evidence,
            note=f'最高风险触点：{worst["touchpoint"]}（{worst["issue"]}，证据等级{worst["evidence_grade"]}）；按三档优先级记录为{conclusion}',
        ))
    return scripts


SCRIPTS = make_scripts()
DECISION_CNT = Counter(s["conclusion"] for s in SCRIPTS)
ROUTE_CNT = Counter(s["route"] for s in SCRIPTS)
SCRIPT_SLA_CNT = Counter(s["sla"] for s in SCRIPTS)
ISSUE_CNT = Counter(r["issue"] for r in TOUCH_ROWS)
TOUCH_CNT = Counter(r["touchpoint"] for r in TOUCH_ROWS)
TRIGGER_CNT = Counter(r["trigger"] for r in TOUCH_ROWS)
RISK_SUM = q2(sum((r["risk"] for r in TOUCH_ROWS), D(0)))
RISK_AVG = q2(RISK_SUM / D(TOUCHPOINT_TOTAL))
ISSUE_RISK = {k: q2(sum((r["risk"] for r in TOUCH_ROWS if r["issue"] == k), D(0))) for k in ISSUE_CNT}
TOUCH_RISK = {k: q2(sum((r["risk"] for r in TOUCH_ROWS if r["touchpoint"] == k), D(0))) for k in TOUCH_CNT}
LEGAL_SCRIPTS = [s for s in SCRIPTS if s["conclusion"] == "法务升级"]
LEGAL_TOUCH_ROWS = [r for r in TOUCH_ROWS if r["trigger"] == "法务触发"]
BOUNDARY_SLA_SCRIPTS = [s for s in SCRIPTS if s["max_hours"] == SLA_HOURS]

assert DECISION_CNT == Counter({"高风险阻断": 5, "轻微瑕疵返修": 4, "法务升级": 3})
assert len(LEGAL_SCRIPTS) == 3 and len(LEGAL_TOUCH_ROWS) == 6
assert ISSUE_CNT == Counter({"标识信息缺失": 13, "无问题": 12, "绝对化与竞品贬低": 9, "价格促销误导": 8, "安全功效承诺": 3, "医疗/治疗暗示": 3})
assert all(TOUCH_CNT[t] == 12 for t in TOUCHPOINT_ORDER)
assert sum(DECISION_CNT.values()) == SCRIPT_TOTAL
assert sum(ROUTE_CNT.values()) == SCRIPT_TOTAL
assert sum(SCRIPT_SLA_CNT.values()) == SCRIPT_TOTAL
assert sum(ISSUE_CNT.values()) == TOUCHPOINT_TOTAL
assert sum(TRIGGER_CNT.values()) == TOUCHPOINT_TOTAL

# ============================================================
# 二、样式与OOXML公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_EXPECTED = {}
NUM2 = "0.00"
NUM1 = "0.0"
INT = "#,##0"
PCT6 = "0.000000"
DTFMT = "yyyy-mm-dd hh:mm"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        coord = f"{get_column_letter(col)}{row}"
        FORMULA_CACHE[(ws.title, coord)] = val[1]
        FORMULA_EXPECTED[(ws.title, coord)] = val[1]
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def write_table(wb, title, headers, rows, widths=None, notes=None):
    ws = wb.create_sheet(title)
    for c, h in enumerate(headers, 1):
        put(ws, 1, c, h, bold=True, fill=HDR_FILL)
    for r_idx, row in enumerate(rows, 2):
        for c_idx, v in enumerate(row, 1):
            fmt = None
            if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
                fmt = NUM2 if isinstance(v, Decimal) else None
            put(ws, r_idx, c_idx, v, fmt=fmt)
    if widths:
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    if notes:
        start = len(rows) + 3
        for n in notes:
            ws.cell(row=start, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=start, start_column=1, end_row=start, end_column=len(headers))
            start += 1
    return ws


def sheet_title(ws, text, ncol):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)


def write_headers(ws, row, headers):
    for c, h in enumerate(headers, 1):
        put(ws, row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[row].height = 34


def autowidth(ws, widths):
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width


def wrap_all(ws, min_row=1):
    for row in ws.iter_rows(min_row=min_row):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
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
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{r_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), value in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = value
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
                v_el.text = repr(float(val)) if isinstance(val, float) else str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    tmp_path = path + ".tmp"
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, content in files.items():
            zout.writestr(n, content)
    os.replace(tmp_path, path)
    FORMULA_CACHE.clear()


# ============================================================
# 三、五份附件
# ============================================================
def build_attachments():
    wb = Workbook(); wb.remove(wb.active)
    write_table(wb, "三档分流矩阵", ["结论档位", "触发条件", "处置动作", "主路由", "处置时限", "说明"], [
        ["轻微瑕疵返修", "无法务触发且无阻断触发；仅命中低严重度或可快速修正的信息缺失", "退回达人或内容运营修正后复审", "达人内容运营复审；若审核SLA超时则改派审核主管", "24小时", "不冻结全部排期，但修正前不得发布"],
        ["高风险阻断", "无法务触发，但任一触点命中严重度≥4，或严重度≥3且证据等级=1", "冻结发布排期并阻断商品卡挂载", "合规审核主管", "8小时", "需复核证据链和修改后的脚本"],
        ["法务升级", "任一触点命中法务敏感问题且证据等级<3", "冻结发布、商品卡和达人排期，提交法务判责", "法务合规负责人", "4小时", "法务结论回写后才能解除阻断"],
    ], [18, 58, 40, 34, 12, 44], notes=["三档按脚本级输出；单个脚本可含多个触点问题，但正式结论只能落在三档之一。"])
    write_table(wb, "触点与规则", ["问题类型", "规则编号", "严重度", "法务敏感", "证据要求", "纠偏要求"], [
        [k, v["rule"], v["severity"], "是" if v["legal"] else "否", v["requirement"], v["action"]]
        for k, v in ISSUES.items()
    ], [22, 14, 10, 12, 72, 52])
    write_table(wb, "风险分与SLA", ["项目", "口径", "参数/边界", "适用层级"], [
        ["触点风险分", "严重度×2+(3-证据等级)×1.25+触点权重+法务加权", "法务敏感且证据等级<3时法务加权=2.00，否则0；保留2位小数", "触点"],
        ["触点权重", "口播1.50、字幕1.00、画面1.20、商品卡0.80", "权重反映用户暴露强度，不改变证据等级", "触点"],
        ["脚本审核小时", "脚本最后一个触点完成时间-脚本领取时间，折算小时", "≤12.00小时达标；>12.00小时超时；边界12.00小时达标", "脚本"],
        ["升级优先级", "法务升级 > 高风险阻断 > 轻微瑕疵返修", "法务触发优先于SLA超时；高风险阻断由合规审核主管承接", "脚本"],
    ], [18, 64, 54, 14])
    wb.save(os.path.join(ATT, "附件01_短视频审核规则与三档SLA口径.xlsx"))

    wb = Workbook(); wb.remove(wb.active)
    rows = []
    for r in TOUCH_ROWS:
        rows.append([r["record_id"], r["script_id"], r["creator_id"], r["handle"], r["sku"], r["product"],
                     r["touchpoint"], r["excerpt"], r["assigned"], r["completed"], r["reviewer"]])
    ws = write_table(wb, "四触点脚本清单", ["记录ID", "脚本ID", "达人ID", "达人账号", "SKU", "商品", "触点", "脚本原文/画面描述", "领取时间", "完成时间", "审核人"],
                     rows, [12, 12, 12, 20, 12, 18, 10, 58, 20, 20, 10],
                     notes=["每个脚本固定包含口播、字幕、画面、商品卡四个触点；缺失任一触点均视为证据链不完整。"])
    for row in ws.iter_rows(min_row=2, min_col=9, max_col=10):
        for c in row:
            c.number_format = DTFMT
    script_rows = []
    for s in SCRIPTS:
        first = s["rows"][0]
        script_rows.append([s["script_id"], s["creator_id"], s["handle"], s["sku"], s["product"], first["assigned"], "冬季婴童睡眠场景短视频预审"])
    ws2 = write_table(wb, "脚本与达人", ["脚本ID", "达人ID", "达人账号", "SKU", "商品", "领取时间", "批次说明"], script_rows,
                      [12, 12, 20, 12, 18, 20, 40])
    for row in ws2.iter_rows(min_row=2, min_col=6, max_col=6):
        for c in row:
            c.number_format = DTFMT
    wb.save(os.path.join(ATT, "附件02_UK达人短视频脚本四触点清单.xlsx"))

    wb = Workbook(); wb.remove(wb.active)
    ev_rows = []
    for r in TOUCH_ROWS:
        if r["issue"] == "无问题":
            ev_note = "批准文案、商品卡与画面一致性核验通过"
        elif r["evidence_grade"] == 3:
            ev_note = "证据充分但仍需按规则判断表达边界"
        elif r["evidence_grade"] == 2:
            ev_note = "证据部分匹配，缺少适用范围或批准版本"
        else:
            ev_note = "证据缺失或与当前SKU/市场不匹配"
        ev_rows.append([r["record_id"], r["script_id"], r["touchpoint"], r["issue"], r["rule"], r["evidence_id"],
                        r["evidence_grade"], r["legal_sensitive"], ev_note, ISSUES[r["issue"]]["requirement"]])
    write_table(wb, "触点证据引用", ["记录ID", "脚本ID", "触点", "问题类型", "规则编号", "证据编号", "证据等级", "法务敏感", "证据摘要", "证据要求"],
                ev_rows, [12, 12, 10, 20, 14, 14, 10, 10, 52, 70])
    write_table(wb, "证据等级口径", ["证据等级", "定义", "典型材料", "使用限制"], [
        [1, "缺失、过期、SKU不匹配或未覆盖UK市场", "无报告、旧版详情页、非UK商品卡", "不能支撑任何限制性宣称"],
        [2, "部分匹配，但缺适用年龄、测试范围、批准版本或促销时间", "检测摘要、内部草稿、过期活动页", "只能支持返修或阻断判断，不能支撑法务敏感表述"],
        [3, "SKU、市场、适用范围、有效期和批准文案均匹配", "正式检测报告、批准文案、商品卡后台快照", "仍需按触点和规则核验表达边界"],
    ], [10, 50, 48, 52])
    wb.save(os.path.join(ATT, "附件03_触点证据与规则引用台账.xlsx"))

    wb = Workbook(); wb.remove(wb.active)
    write_table(wb, "升级路由", ["优先级", "触发条件", "主路由", "时限", "动作"], [
        [1, "脚本结论=法务升级", "法务合规负责人", "4小时", "冻结发布、商品卡与达人排期；法务判责后回写"],
        [2, "脚本结论=高风险阻断", "合规审核主管", "8小时", "冻结发布排期，复核证据链并等待修正脚本"],
        [3, "轻微瑕疵返修且脚本SLA超时", "审核主管", "24小时", "复盘审核积压并改派复审"],
        [4, "轻微瑕疵返修且脚本SLA达标", "达人内容运营复审", "24小时", "退回达人修正标识、规格或促销文案"],
    ], [10, 46, 24, 12, 60])
    write_table(wb, "历史判例", ["判例ID", "触点", "问题类型", "证据等级", "历史结论", "路由", "判例要点"], [
        ["LG-UK-2025-08-22", "商品卡", "安全功效承诺", 2, "法务升级", "法务合规负责人", "商品卡引用不适配UK市场的安全认证，法务要求冻结并改写"],
        ["LG-UK-2025-10-18", "画面", "医疗/治疗暗示", 1, "法务升级", "法务合规负责人", "白大褂人物加临床验证画面构成医疗暗示，直接删除并复盘达人brief"],
        ["LG-UK-2025-11-03", "口播", "安全功效承诺", 1, "法务升级", "法务合规负责人", "口播暗示可预防婴儿睡眠风险，法务认定为禁止性安全承诺"],
        ["HR-UK-2025-09-30", "字幕", "价格促销误导", 1, "高风险阻断", "合规审核主管", "最低价与商品卡划线价依据冲突，冻结发布但无需法务判责"],
        ["HR-UK-2025-11-12", "字幕", "绝对化与竞品贬低", 2, "高风险阻断", "合规审核主管", "最安全且无比较证据，按高风险阻断并要求删除"],
        ["RW-UK-2025-11-20", "商品卡", "标识信息缺失", 2, "轻微瑕疵返修", "达人内容运营复审", "缺少适用年龄和TOG信息，补齐后复审通过"],
    ], [20, 10, 20, 10, 14, 20, 70], notes=["历史判例只用于路由和口径一致性，不替代本批48条触点证据。"])
    write_table(wb, "人员职责", ["角色", "职责", "不得承担"], [
        ["商品内容审核专员", "逐触点识别问题、引用规则和证据编号、计算时效", "不得直接解除法务升级"],
        ["合规审核主管", "承接高风险阻断、复核证据链与修正稿", "不得把法务敏感问题降格为普通返修"],
        ["达人内容运营复审", "承接轻微瑕疵返修并跟踪达人修改", "不得修改审核结论"],
        ["法务合规负责人", "判责医疗、安全、认证等法务敏感表述", "不得绕过证据链仅凭经验放行"],
    ], [22, 62, 50])
    wb.save(os.path.join(ATT, "附件04_历史判例与升级路由.xlsx"))

    wb = Workbook(); wb.remove(wb.active)
    write_table(wb, "统计维度", ["维度", "成员", "分母", "输出要求"], [
        ["脚本", "12个达人短视频脚本", 12, "三档结论、SLA、升级路径"],
        ["触点", "口播/字幕/画面/商品卡", 48, "每触点12条；问题类型、触发类型、风险分"],
        ["问题类型", "安全功效承诺/医疗或治疗暗示/绝对化与竞品贬低/价格促销误导/标识信息缺失/无问题", 48, "数量与风险分合计"],
        ["三档结论", "轻微瑕疵返修/高风险阻断/法务升级", 12, "合计闭合到12"],
        ["SLA", "达标/超时", 12, "12小时阈值，边界12.00小时达标"],
        ["升级路径", "法务合规负责人/合规审核主管/审核主管/达人内容运营复审", 12, "主路由唯一且合计闭合"],
    ], [18, 78, 10, 54])
    write_table(wb, "闭合要求", ["校验项", "期望"], [
        ["触点数", "12个脚本×4触点=48"],
        ["四触点分布", "口播/字幕/画面/商品卡各12条"],
        ["问题类型合计", "六类合计=48"],
        ["触发类型合计", "法务触发+阻断触发+返修触发+留痕通过=48"],
        ["三档结论合计", "轻微瑕疵返修+高风险阻断+法务升级=12"],
        ["SLA合计", "达标+超时=12"],
        ["升级路径合计", "四类主路由合计=12"],
        ["风险分合计", "逐触点合计=按问题类型合计=按触点合计"],
        ["勾稽差", "全部计数差与金额差为0"],
    ], [24, 70])
    write_table(wb, "交付物口径", ["工作表", "内容", "公式要求"], [
        ["审核结论总览", "批次、三档、SLA、风险分和法务升级关键指标", "COUNTIF/COUNTA/SUM/AVERAGE"],
        ["触点证据明细", "48条触点证据链与逐条风险、触发、时效", "逐条公式，不得静态抄数"],
        ["脚本分档结论", "12个脚本的三档结论、升级路径与二次复核", "COUNTIFS/MAX/AVERAGE/IF"],
        ["触点问题分布", "问题类型×触点交叉分布与风险分", "COUNTIFS/SUMIFS"],
        ["SLA与升级路径", "达标超时、路由与三档分布", "COUNTIF/SUMIF"],
        ["判例与法务升级", "当前法务触发触点与历史判例映射", "引用明细和脚本结论"],
        ["口径与勾稽校验", "计数、风险分、法务触点和SLA闭合", "差异必须为0"],
    ], [22, 62, 42])
    wb.save(os.path.join(ATT, "附件05_统计维度与闭合校验要求.xlsx"))


# ============================================================
# 四、交付物：真实公式 + OOXML缓存
# ============================================================
def build_deliverable():
    wb = Workbook()
    ws = wb.active
    ws.title = "审核结论总览"
    sheet_title(ws, f"{BRAND} · TikTok Shop UK达人短视频脚本审核结论台账（{BATCH_DATE}批次）", 6)
    write_headers(ws, 3, ["指标", "数值", "单位/口径", "说明", "来源", "备注"])
    metrics = []
    def metric(name, formula, expected, unit, note, source, remark="实算"):
        metrics.append((name, formula, expected, unit, note, source, remark))
    metric("审核脚本数", "=COUNTA('脚本分档结论'!$A$4:$A$15)", SCRIPT_TOTAL, "个", "12个达人短视频脚本", "脚本分档结论")
    metric("触点证据数", "=COUNTA('触点证据明细'!$A$4:$A$51)", TOUCHPOINT_TOTAL, "条", "12×4=48条触点证据", "触点证据明细")
    for tier in ["轻微瑕疵返修", "高风险阻断", "法务升级"]:
        metric(f"三档：{tier}", f"=COUNTIF('脚本分档结论'!$N$4:$N$15,\"{tier}\")", DECISION_CNT[tier], "个脚本", "脚本级正式结论", "脚本分档结论")
    metric("问题触点数", "=COUNTIF('触点证据明细'!$H$4:$H$51,\"<>无问题\")", TOUCHPOINT_TOTAL - ISSUE_CNT["无问题"], "条", "命中任一问题类型的触点", "触点证据明细")
    metric("无问题触点数", "=COUNTIF('触点证据明细'!$H$4:$H$51,\"无问题\")", ISSUE_CNT["无问题"], "条", "未命中问题但仍保留证据", "触点证据明细")
    metric("法务触发触点数", "=COUNTIF('触点证据明细'!$Q$4:$Q$51,\"法务触发\")", TRIGGER_CNT["法务触发"], "条", "法务敏感且证据等级<3", "触点证据明细")
    metric("阻断触发触点数", "=COUNTIF('触点证据明细'!$Q$4:$Q$51,\"阻断触发\")", TRIGGER_CNT["阻断触发"], "条", "高严重度或关键证据缺失", "触点证据明细")
    metric("风险分合计", "=SUM('触点证据明细'!$P$4:$P$51)", RISK_SUM, "分", "48条触点逐条加总", "触点证据明细")
    metric("平均触点风险分", "=ROUND(AVERAGE('触点证据明细'!$P$4:$P$51),2)", RISK_AVG, "分", "保留2位小数", "触点证据明细")
    metric("最低触点风险分", "=MIN('触点证据明细'!$P$4:$P$51)", min(r["risk"] for r in TOUCH_ROWS), "分", "最低值", "触点证据明细")
    metric("最高触点风险分", "=MAX('触点证据明细'!$P$4:$P$51)", max(r["risk"] for r in TOUCH_ROWS), "分", "最高值", "触点证据明细")
    metric("SLA达标脚本", "=COUNTIF('脚本分档结论'!$M$4:$M$15,\"达标\")", SCRIPT_SLA_CNT["达标"], "个", "最长审核小时≤12", "脚本分档结论")
    metric("SLA超时脚本", "=COUNTIF('脚本分档结论'!$M$4:$M$15,\"超时\")", SCRIPT_SLA_CNT["超时"], "个", "最长审核小时>12", "脚本分档结论")
    metric("法务升级且超时", "=COUNTIFS('脚本分档结论'!$N$4:$N$15,\"法务升级\",'脚本分档结论'!$M$4:$M$15,\"超时\")", sum(1 for s in LEGAL_SCRIPTS if s["sla"] == "超时"), "个", "法务升级优先于超时改派", "脚本分档结论")
    for i, (name, formula, expected, unit, note, source, remark) in enumerate(metrics, 4):
        put(ws, i, 1, name)
        fmt = NUM2 if isinstance(expected, Decimal) else INT if isinstance(expected, int) else None
        put(ws, i, 2, (formula, expected), fmt=fmt)
        put(ws, i, 3, unit)
        put(ws, i, 4, note)
        put(ws, i, 5, source)
        put(ws, i, 6, remark)
    autowidth(ws, [24, 16, 14, 44, 20, 12])
    wrap_all(ws)

    # ---- 触点证据明细 ----
    ws = wb.create_sheet("触点证据明细")
    headers = ["记录ID", "脚本ID", "达人ID", "达人账号", "SKU", "触点", "脚本原文/画面描述", "问题类型", "规则编号", "严重度",
               "证据编号", "证据等级", "触点权重", "法务敏感", "法务加权", "触点风险分", "触点判定", "领取时间", "完成时间", "审核小时", "SLA", "审核人"]
    sheet_title(ws, f"{BRAND} · 48条四触点证据留痕明细", len(headers))
    write_headers(ws, 3, headers)
    for rr, r in enumerate(TOUCH_ROWS, 4):
        put(ws, rr, 1, r["record_id"])
        put(ws, rr, 2, r["script_id"])
        put(ws, rr, 3, r["creator_id"])
        put(ws, rr, 4, r["handle"])
        put(ws, rr, 5, r["sku"])
        put(ws, rr, 6, r["touchpoint"])
        put(ws, rr, 7, r["excerpt"])
        put(ws, rr, 8, r["issue"])
        put(ws, rr, 9, r["rule"])
        put(ws, rr, 10, r["severity"], fmt=INT)
        put(ws, rr, 11, r["evidence_id"])
        put(ws, rr, 12, r["evidence_grade"], fmt=INT)
        put(ws, rr, 13, r["weight"], fmt=NUM2)
        put(ws, rr, 14, r["legal_sensitive"])
        put(ws, rr, 15, r["legal_uplift"], fmt=NUM2)
        risk_formula = f"=ROUND(J{rr}*2+(3-L{rr})*1.25+M{rr}+O{rr},2)"
        put(ws, rr, 16, (risk_formula, r["risk"]), fmt=NUM2)
        trigger_formula = (f"=IF(AND(N{rr}=\"是\",L{rr}<3),\"法务触发\",IF(OR(J{rr}>=4,AND(J{rr}>=3,L{rr}=1)),\"阻断触发\","
                           f"IF(H{rr}<>\"无问题\",\"返修触发\",\"留痕通过\")))")
        put(ws, rr, 17, (trigger_formula, r["trigger"]))
        put(ws, rr, 18, r["assigned"], fmt=DTFMT)
        put(ws, rr, 19, r["completed"], fmt=DTFMT)
        put(ws, rr, 20, (f"=ROUND((S{rr}-R{rr})*24,2)", r["hours"]), fmt=NUM2)
        put(ws, rr, 21, (f"=IF(T{rr}<=12,\"达标\",\"超时\")", r["sla"]))
        put(ws, rr, 22, r["reviewer"])
    autowidth(ws, [12, 12, 12, 20, 12, 10, 58, 20, 14, 9, 14, 10, 10, 10, 10, 12, 12, 20, 20, 10, 10, 10])
    ws.freeze_panes = "A4"
    wrap_all(ws)

    # ---- 脚本分档结论 ----
    ws = wb.create_sheet("脚本分档结论")
    headers = ["脚本ID", "达人ID", "SKU", "触点数", "法务触发数", "阻断触发数", "返修触发数", "留痕通过数", "问题触发合计",
               "最高风险分", "平均风险分", "最长审核小时", "SLA", "三档结论", "升级路径", "二次复核", "处置时限(小时)", "关键证据", "结论说明"]
    sheet_title(ws, f"{BRAND} · 12个达人短视频脚本三档分流与升级路径", len(headers))
    write_headers(ws, 3, headers)
    for idx, s in enumerate(SCRIPTS, 1):
        rr = idx + 3
        ds = 4 + (idx - 1) * 4
        de = ds + 3
        counts = s["counts"]
        issue_trigger_total = counts["法务触发"] + counts["阻断触发"] + counts["返修触发"]
        put(ws, rr, 1, s["script_id"])
        put(ws, rr, 2, s["creator_id"])
        put(ws, rr, 3, s["sku"])
        put(ws, rr, 4, (f"=COUNTIF('触点证据明细'!$B$4:$B$51,A{rr})", 4), fmt=INT)
        put(ws, rr, 5, (f"=COUNTIFS('触点证据明细'!$B$4:$B$51,A{rr},'触点证据明细'!$Q$4:$Q$51,\"法务触发\")", counts["法务触发"]), fmt=INT)
        put(ws, rr, 6, (f"=COUNTIFS('触点证据明细'!$B$4:$B$51,A{rr},'触点证据明细'!$Q$4:$Q$51,\"阻断触发\")", counts["阻断触发"]), fmt=INT)
        put(ws, rr, 7, (f"=COUNTIFS('触点证据明细'!$B$4:$B$51,A{rr},'触点证据明细'!$Q$4:$Q$51,\"返修触发\")", counts["返修触发"]), fmt=INT)
        put(ws, rr, 8, (f"=COUNTIFS('触点证据明细'!$B$4:$B$51,A{rr},'触点证据明细'!$Q$4:$Q$51,\"留痕通过\")", counts["留痕通过"]), fmt=INT)
        put(ws, rr, 9, (f"=SUM(E{rr}:G{rr})", issue_trigger_total), fmt=INT)
        put(ws, rr, 10, (f"=MAX('触点证据明细'!$P${ds}:$P${de})", s["max_risk"]), fmt=NUM2)
        put(ws, rr, 11, (f"=ROUND(AVERAGE('触点证据明细'!$P${ds}:$P${de}),2)", s["avg_risk"]), fmt=NUM2)
        put(ws, rr, 12, (f"=MAX('触点证据明细'!$T${ds}:$T${de})", s["max_hours"]), fmt=NUM2)
        put(ws, rr, 13, (f"=IF(L{rr}<=12,\"达标\",\"超时\")", s["sla"]))
        conclusion_formula = f"=IF(E{rr}>0,\"法务升级\",IF(F{rr}>0,\"高风险阻断\",\"轻微瑕疵返修\"))"
        put(ws, rr, 14, (conclusion_formula, s["conclusion"]))
        route_formula = (f"=IF(N{rr}=\"法务升级\",\"法务合规负责人\",IF(N{rr}=\"高风险阻断\",\"合规审核主管\","
                         f"IF(M{rr}=\"超时\",\"审核主管\",\"达人内容运营复审\")))")
        put(ws, rr, 15, (route_formula, s["route"]))
        second_formula = f"=IF(OR(N{rr}<>\"轻微瑕疵返修\",M{rr}=\"超时\"),\"是\",\"否\")"
        put(ws, rr, 16, (second_formula, s["second_review"]))
        action_formula = f"=IF(N{rr}=\"法务升级\",4,IF(N{rr}=\"高风险阻断\",8,24))"
        put(ws, rr, 17, (action_formula, s["action_sla"]), fmt=NUM2)
        put(ws, rr, 18, s["key_evidence"])
        put(ws, rr, 19, s["note"])
    autowidth(ws, [12, 12, 12, 9, 11, 11, 11, 11, 12, 12, 12, 13, 10, 14, 20, 10, 14, 52, 64])
    ws.freeze_panes = "A4"
    wrap_all(ws)

    # ---- 触点问题分布 ----
    ws = wb.create_sheet("触点问题分布")
    sheet_title(ws, f"{BRAND} · 问题类型×四触点分布与风险分", 10)
    write_headers(ws, 3, ["问题类型", "口播数量", "字幕数量", "画面数量", "商品卡数量", "合计数量", "风险分合计", "平均风险分", "严重度", "规则编号"])
    issue_order = ["安全功效承诺", "医疗/治疗暗示", "绝对化与竞品贬低", "价格促销误导", "标识信息缺失", "无问题"]
    for idx, issue in enumerate(issue_order, 4):
        expected_by_touch = {t: sum(1 for r in TOUCH_ROWS if r["issue"] == issue and r["touchpoint"] == t) for t in TOUCHPOINT_ORDER}
        put(ws, idx, 1, issue)
        for c, touch in enumerate(TOUCHPOINT_ORDER, 2):
            formula = f"=COUNTIFS('触点证据明细'!$H$4:$H$51,$A{idx},'触点证据明细'!$F$4:$F$51,\"{touch}\")"
            put(ws, idx, c, (formula, expected_by_touch[touch]), fmt=INT)
        put(ws, idx, 6, (f"=SUM(B{idx}:E{idx})", ISSUE_CNT[issue]), fmt=INT)
        put(ws, idx, 7, (f"=SUMIFS('触点证据明细'!$P$4:$P$51,'触点证据明细'!$H$4:$H$51,$A{idx})", ISSUE_RISK[issue]), fmt=NUM2)
        avg_issue = q2(ISSUE_RISK[issue] / D(ISSUE_CNT[issue]))
        put(ws, idx, 8, (f"=IF(F{idx}=0,0,ROUND(G{idx}/F{idx},2))", avg_issue), fmt=NUM2)
        put(ws, idx, 9, ISSUES[issue]["severity"], fmt=INT)
        put(ws, idx, 10, ISSUES[issue]["rule"])
    total_row = 10
    put(ws, total_row, 1, "合计", bold=True)
    for c in range(2, 7):
        col = get_column_letter(c)
        expected = sum(TOUCH_CNT[t] for t in [TOUCHPOINT_ORDER[c - 2]]) if c <= 5 else TOUCHPOINT_TOTAL
        put(ws, total_row, c, (f"=SUM({col}4:{col}9)", expected), fmt=INT, bold=True)
    put(ws, total_row, 7, ("=SUM(G4:G9)", RISK_SUM), fmt=NUM2, bold=True)
    put(ws, total_row, 8, ("=ROUND(G10/F10,2)", RISK_AVG), fmt=NUM2, bold=True)
    put(ws, total_row, 9, "—", bold=True)
    put(ws, total_row, 10, "—", bold=True)

    write_headers(ws, 13, ["触点", "法务触发", "阻断触发", "返修触发", "留痕通过", "触点合计", "风险分合计", "平均风险分"])
    for rr, touch in enumerate(TOUCHPOINT_ORDER, 14):
        counts = {trig: sum(1 for r in TOUCH_ROWS if r["touchpoint"] == touch and r["trigger"] == trig) for trig in ["法务触发", "阻断触发", "返修触发", "留痕通过"]}
        put(ws, rr, 1, touch)
        for c, trig in enumerate(["法务触发", "阻断触发", "返修触发", "留痕通过"], 2):
            formula = f"=COUNTIFS('触点证据明细'!$F$4:$F$51,$A{rr},'触点证据明细'!$Q$4:$Q$51,\"{trig}\")"
            put(ws, rr, c, (formula, counts[trig]), fmt=INT)
        put(ws, rr, 6, (f"=SUM(B{rr}:E{rr})", TOUCH_CNT[touch]), fmt=INT)
        put(ws, rr, 7, (f"=SUMIFS('触点证据明细'!$P$4:$P$51,'触点证据明细'!$F$4:$F$51,$A{rr})", TOUCH_RISK[touch]), fmt=NUM2)
        avg_touch = q2(TOUCH_RISK[touch] / D(TOUCH_CNT[touch]))
        put(ws, rr, 8, (f"=ROUND(G{rr}/F{rr},2)", avg_touch), fmt=NUM2)
    put(ws, 18, 1, "合计", bold=True)
    for c in range(2, 7):
        col = get_column_letter(c)
        if c <= 5:
            trig = ["法务触发", "阻断触发", "返修触发", "留痕通过"][c - 2]
            expected = TRIGGER_CNT[trig]
        else:
            expected = TOUCHPOINT_TOTAL
        put(ws, 18, c, (f"=SUM({col}14:{col}17)", expected), fmt=INT, bold=True)
    put(ws, 18, 7, ("=SUM(G14:G17)", RISK_SUM), fmt=NUM2, bold=True)
    put(ws, 18, 8, ("=ROUND(G18/F18,2)", RISK_AVG), fmt=NUM2, bold=True)
    autowidth(ws, [22, 12, 12, 12, 13, 11, 13, 12, 9, 14])
    wrap_all(ws)

    # ---- SLA与升级路径 ----
    ws = wb.create_sheet("SLA与升级路径")
    sheet_title(ws, f"{BRAND} · 12小时审核SLA、三档结论与升级路径分布", 7)
    write_headers(ws, 3, ["SLA状态", "脚本数", "最长审核小时合计", "平均最长审核小时", "边界说明", "占比6dp", "备注"])
    for rr, status in enumerate(["达标", "超时"], 4):
        cnt = SCRIPT_SLA_CNT[status]
        hour_sum = q2(sum((s["max_hours"] for s in SCRIPTS if s["sla"] == status), D(0)))
        avg = q2(hour_sum / D(cnt)) if cnt else D("0.00")
        put(ws, rr, 1, status)
        put(ws, rr, 2, (f"=COUNTIF('脚本分档结论'!$M$4:$M$15,A{rr})", cnt), fmt=INT)
        put(ws, rr, 3, (f"=SUMIF('脚本分档结论'!$M$4:$M$15,A{rr},'脚本分档结论'!$L$4:$L$15)", hour_sum), fmt=NUM2)
        put(ws, rr, 4, (f"=IF(B{rr}=0,0,ROUND(C{rr}/B{rr},2))", avg), fmt=NUM2)
        put(ws, rr, 5, "≤12.00达标" if status == "达标" else ">12.00超时")
        put(ws, rr, 6, (f"=ROUND(B{rr}/12,6)", q6(D(cnt) / D(SCRIPT_TOTAL))), fmt=PCT6)
        put(ws, rr, 7, "边界12.00计入达标" if status == "达标" else "超时须复核路由")
    total_hours = q2(sum((s["max_hours"] for s in SCRIPTS), D(0)))
    put(ws, 6, 1, "合计", bold=True)
    put(ws, 6, 2, ("=SUM(B4:B5)", SCRIPT_TOTAL), fmt=INT, bold=True)
    put(ws, 6, 3, ("=SUM(C4:C5)", total_hours), fmt=NUM2, bold=True)
    put(ws, 6, 4, ("=ROUND(C6/B6,2)", q2(total_hours / D(SCRIPT_TOTAL))), fmt=NUM2, bold=True)
    put(ws, 6, 5, "—", bold=True)
    put(ws, 6, 6, ("=ROUND(B6/12,6)", D("1.000000")), fmt=PCT6, bold=True)
    put(ws, 6, 7, "闭合到12个脚本", bold=True)

    write_headers(ws, 9, ["升级路径", "脚本数", "占比6dp", "对应结论/条件", "时限", "二次复核", "备注"])
    route_rows = [
        ("法务合规负责人", "法务升级", "4小时"),
        ("合规审核主管", "高风险阻断", "8小时"),
        ("审核主管", "轻微瑕疵返修且SLA超时", "24小时"),
        ("达人内容运营复审", "轻微瑕疵返修且SLA达标", "24小时"),
    ]
    for rr, (route, condition, deadline) in enumerate(route_rows, 10):
        cnt = ROUTE_CNT[route]
        put(ws, rr, 1, route)
        put(ws, rr, 2, (f"=COUNTIF('脚本分档结论'!$O$4:$O$15,A{rr})", cnt), fmt=INT)
        put(ws, rr, 3, (f"=ROUND(B{rr}/12,6)", q6(D(cnt) / D(SCRIPT_TOTAL))), fmt=PCT6)
        put(ws, rr, 4, condition)
        put(ws, rr, 5, deadline)
        put(ws, rr, 6, "是" if route != "达人内容运营复审" else "否")
        put(ws, rr, 7, "主路由唯一" )
    put(ws, 14, 1, "合计", bold=True)
    put(ws, 14, 2, ("=SUM(B10:B13)", SCRIPT_TOTAL), fmt=INT, bold=True)
    put(ws, 14, 3, ("=ROUND(B14/12,6)", D("1.000000")), fmt=PCT6, bold=True)
    for c in range(4, 8):
        put(ws, 14, c, "—", bold=True)

    write_headers(ws, 17, ["三档结论", "脚本数", "占比6dp", "SLA达标", "SLA超时", "平均最长审核小时", "备注"])
    for rr, tier in enumerate(["轻微瑕疵返修", "高风险阻断", "法务升级"], 18):
        cnt = DECISION_CNT[tier]
        met = sum(1 for s in SCRIPTS if s["conclusion"] == tier and s["sla"] == "达标")
        over = cnt - met
        tier_hours = q2(sum((s["max_hours"] for s in SCRIPTS if s["conclusion"] == tier), D(0)))
        avg = q2(tier_hours / D(cnt))
        put(ws, rr, 1, tier)
        put(ws, rr, 2, (f"=COUNTIF('脚本分档结论'!$N$4:$N$15,A{rr})", cnt), fmt=INT)
        put(ws, rr, 3, (f"=ROUND(B{rr}/12,6)", q6(D(cnt) / D(SCRIPT_TOTAL))), fmt=PCT6)
        put(ws, rr, 4, (f"=COUNTIFS('脚本分档结论'!$N$4:$N$15,A{rr},'脚本分档结论'!$M$4:$M$15,\"达标\")", met), fmt=INT)
        put(ws, rr, 5, (f"=COUNTIFS('脚本分档结论'!$N$4:$N$15,A{rr},'脚本分档结论'!$M$4:$M$15,\"超时\")", over), fmt=INT)
        put(ws, rr, 6, avg, fmt=NUM2)
        put(ws, rr, 7, "三档互斥且合计12")
    put(ws, 21, 1, "合计", bold=True)
    put(ws, 21, 2, ("=SUM(B18:B20)", SCRIPT_TOTAL), fmt=INT, bold=True)
    put(ws, 21, 3, ("=ROUND(B21/12,6)", D("1.000000")), fmt=PCT6, bold=True)
    put(ws, 21, 4, ("=SUM(D18:D20)", SCRIPT_SLA_CNT["达标"]), fmt=INT, bold=True)
    put(ws, 21, 5, ("=SUM(E18:E20)", SCRIPT_SLA_CNT["超时"]), fmt=INT, bold=True)
    put(ws, 21, 6, q2(total_hours / D(SCRIPT_TOTAL)), fmt=NUM2, bold=True)
    put(ws, 21, 7, "—", bold=True)
    autowidth(ws, [22, 10, 18, 20, 12, 12, 34])
    wrap_all(ws)

    # ---- 判例与法务升级 ----
    ws = wb.create_sheet("判例与法务升级")
    sheet_title(ws, f"{BRAND} · 当前法务升级判例与历史判例映射", 10)
    write_headers(ws, 3, ["记录ID", "脚本ID", "触点", "问题类型", "证据编号", "证据等级", "触点风险分", "脚本结论", "法务升级依据", "处置要求"])
    for rr, r in enumerate(LEGAL_TOUCH_ROWS, 4):
        script_idx = int(r["script_id"].split("-")[1])
        script_row = script_idx + 3
        detail_row = int(r["record_id"].split("-")[1]) + 3
        put(ws, rr, 1, r["record_id"])
        put(ws, rr, 2, r["script_id"])
        put(ws, rr, 3, r["touchpoint"])
        put(ws, rr, 4, r["issue"])
        put(ws, rr, 5, r["evidence_id"])
        put(ws, rr, 6, r["evidence_grade"], fmt=INT)
        put(ws, rr, 7, (f"='触点证据明细'!P{detail_row}", r["risk"]), fmt=NUM2)
        put(ws, rr, 8, (f"='脚本分档结论'!N{script_row}", "法务升级"))
        put(ws, rr, 9, f"{r['rule']}；法务敏感={r['legal_sensitive']}；证据等级<3")
        put(ws, rr, 10, "冻结发布、商品卡与达人排期，法务判责后回写")
    write_headers(ws, 12, ["历史判例ID", "触点", "问题类型", "证据等级", "历史结论", "映射意义", "是否法务升级判例", "备注", "来源", "引用限制"])
    precedent_rows = [
        ["LG-UK-2025-08-22", "商品卡", "安全功效承诺", 2, "法务升级", "商品卡认证范围不匹配须法务判责", "是", "与本批商品卡/画面证据等级低的情形同类", "附件04", "只作路由参照"],
        ["LG-UK-2025-10-18", "画面", "医疗/治疗暗示", 1, "法务升级", "医疗暗示证据缺失不得内部降格", "是", "与本批画面医疗暗示一致", "附件04", "只作路由参照"],
        ["LG-UK-2025-11-03", "口播", "安全功效承诺", 1, "法务升级", "睡眠安全承诺属于高敏法务判例", "是", "与本批口播安全承诺一致", "附件04", "只作路由参照"],
        ["HR-UK-2025-09-30", "字幕", "价格促销误导", 1, "高风险阻断", "价格证据缺失但未触发法务敏感", "否", "用于区分高风险阻断与法务升级", "附件04", "只作路由参照"],
        ["RW-UK-2025-11-20", "商品卡", "标识信息缺失", 2, "轻微瑕疵返修", "规格信息补齐即可返修", "否", "用于区分轻微返修", "附件04", "只作路由参照"],
    ]
    for rr, row in enumerate(precedent_rows, 13):
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v)
    autowidth(ws, [14, 12, 10, 20, 14, 10, 12, 14, 46, 48])
    wrap_all(ws)

    # ---- 口径与勾稽校验 ----
    ws = wb.create_sheet("口径与勾稽校验")
    sheet_title(ws, f"{BRAND} · 审核口径与勾稽校验", 6)
    write_headers(ws, 3, ["校验项", "左侧值", "右侧值", "勾稽差", "结果", "口径说明"])
    checks = []
    def check(name, lf, lv, rf, rv, note):
        checks.append((name, lf, lv, rf, rv, note))
    check("触点记录总数", "=COUNTA('触点证据明细'!$A$4:$A$51)", TOUCHPOINT_TOTAL, "='触点问题分布'!F10", TOUCHPOINT_TOTAL, "48条触点")
    check("脚本记录总数", "=COUNTA('脚本分档结论'!$A$4:$A$15)", SCRIPT_TOTAL, "=12", SCRIPT_TOTAL, "12个脚本")
    check("三档分流闭合", "=SUM('SLA与升级路径'!B18:B20)", SCRIPT_TOTAL, "=12", SCRIPT_TOTAL, "轻微+高风险+法务=12")
    check("四触点覆盖", "=SUM('脚本分档结论'!D4:D15)", TOUCHPOINT_TOTAL, "=12*4", TOUCHPOINT_TOTAL, "每脚本4触点")
    check("问题类型闭合", "=SUM('触点问题分布'!F4:F9)", TOUCHPOINT_TOTAL, "=COUNTA('触点证据明细'!A4:A51)", TOUCHPOINT_TOTAL, "六类问题合计48")
    check("触发类型闭合", "=SUM('触点问题分布'!B18:E18)", TOUCHPOINT_TOTAL, "=COUNTA('触点证据明细'!A4:A51)", TOUCHPOINT_TOTAL, "四类触发合计48")
    check("SLA闭合", "=SUM('SLA与升级路径'!B4:B5)", SCRIPT_TOTAL, "=12", SCRIPT_TOTAL, "达标+超时=12")
    check("升级路径闭合", "=SUM('SLA与升级路径'!B10:B13)", SCRIPT_TOTAL, "=12", SCRIPT_TOTAL, "四类主路由=12")
    check("法务触发触点", "=COUNTIF('触点证据明细'!$Q$4:$Q$51,\"法务触发\")", TRIGGER_CNT["法务触发"], "=COUNTA('判例与法务升级'!A4:A9)", TRIGGER_CNT["法务触发"], "当前法务触发触点=6")
    check("法务升级脚本", "=COUNTIF('脚本分档结论'!$N$4:$N$15,\"法务升级\")", DECISION_CNT["法务升级"], "=COUNTIF('脚本分档结论'!$E$4:$E$15,\">0\")", DECISION_CNT["法务升级"], "法务触发脚本=3")
    check("风险分合计", "=SUM('触点证据明细'!$P$4:$P$51)", RISK_SUM, "='触点问题分布'!G10", RISK_SUM, "逐触点与问题类型汇总一致")
    check("风险分触点汇总", "=SUM('触点证据明细'!$P$4:$P$51)", RISK_SUM, "='触点问题分布'!G18", RISK_SUM, "逐触点与触点维度汇总一致")
    for rr, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
        put(ws, rr, 1, name)
        put(ws, rr, 2, (lf, lv), fmt=NUM2 if isinstance(lv, Decimal) else INT)
        put(ws, rr, 3, (rf, rv), fmt=NUM2 if isinstance(rv, Decimal) else INT)
        diff = q2(D(str(lv)) - D(str(rv))) if isinstance(lv, Decimal) or isinstance(rv, Decimal) else lv - rv
        put(ws, rr, 4, (f"=ROUND(B{rr}-C{rr},6)", diff), fmt=NUM2)
        put(ws, rr, 5, (f"=IF(ABS(D{rr})<0.000001,\"通过\",\"失败\")", "通过"))
        put(ws, rr, 6, note)
    autowidth(ws, [24, 20, 20, 14, 10, 58])
    wrap_all(ws)

    return wb


# ============================================================
# 五、验证、扫描、stats与文档
# ============================================================
def forbidden_hits_in_package():
    hits = []
    for base, _dirs, files in os.walk(PKG):
        for fn in files:
            path = os.path.join(base, fn)
            try:
                if fn.endswith(".xlsx"):
                    text_parts = []
                    with zipfile.ZipFile(path, "r") as zf:
                        for name in zf.namelist():
                            if name.endswith((".xml", ".rels")):
                                text_parts.append(zf.read(name).decode("utf-8", errors="ignore"))
                    text = "\n".join(text_parts)
                else:
                    text = open(path, encoding="utf-8", errors="ignore").read()
            except Exception:
                continue
            for word in BANNED:
                if word in text:
                    hits.append((os.path.relpath(path, PKG), word))
    return hits


def write_docs(stats):
    task = f'''# 记录商品内容审核结论 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品内容与合规审核工作流 |
| 三级Skill | 记录商品内容审核结论 |
| 对应岗位 | 商品内容审核专员、合规审核专员、内容运营专员、Listing运营、跨境合规专员、商品运营专员 |
| 状态 | 待领取 |
| 能力选择 | 多维度内容审核判定 / 审核结论分档记录 / 规则依据引用 / 复审升级路径管理 / 审核时效计算 |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10组×7，第10组加分项 |

## 场景

{BATCH_DATE}批次，棉朵BloomBaby在TikTok Shop UK审核12个达人短视频脚本，每个脚本拆分为口播、字幕、画面、商品卡四触点，共48条证据。识别安全功效承诺、医疗/治疗暗示、绝对化与竞品贬低、价格促销误导、标识信息缺失，按轻微瑕疵返修、高风险阻断、法务升级三档记录结论，并计算12小时审核SLA与升级路径。

## 关键数字（gen_data.py实算）

- 三档：轻微瑕疵返修{stats['decisions']['轻微瑕疵返修']}、高风险阻断{stats['decisions']['高风险阻断']}、法务升级{stats['decisions']['法务升级']}，合计{stats['scripts_total']}。
- 触点：口播/字幕/画面/商品卡各{stats['touchpoint_counts']['口播']}条，总计{stats['touchpoints_total']}条。
- 问题类型：安全功效承诺{stats['issue_types']['安全功效承诺']}、医疗/治疗暗示{stats['issue_types']['医疗/治疗暗示']}、绝对化与竞品贬低{stats['issue_types']['绝对化与竞品贬低']}、价格促销误导{stats['issue_types']['价格促销误导']}、标识信息缺失{stats['issue_types']['标识信息缺失']}、无问题{stats['issue_types']['无问题']}。
- 风险分合计{stats['risk']['total']:.2f}，平均{stats['risk']['avg']:.2f}。
- SLA达标{stats['sla']['达标']}、超时{stats['sla']['超时']}；12.00小时边界计入达标。
- 公式{stats['formula_count']}个，OOXML缓存回读最大误差{stats['formula_readback_max_error']}。

## 与同s3姊妹题区隔

姊妹题7709037455093698347是Amazon DE婴儿护肤Listing静态文本批量审核，按标题、五点、描述定位，并采用通过/修改后复审/拒绝三档；本题是TikTok Shop UK达人短视频脚本审核，必须保留口播、字幕、画面、商品卡四触点证据，采用轻微瑕疵返修/高风险阻断/法务升级三档，期间、平台、市场、判例类型和SLA口径均不同。

## meta说明

**平台能力选项数量/顺序以领取时为准**。构建后能力串为5项并追加[5/5]；领题后按tmp/form_extra.json索引核对。

## 产物

attachments/5份xlsx；deliverables/1份xlsx；tmp/7文件；answer.json 94行=70 rubric+24其他。禁止创建attempt_input/。
'''
    with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
        f.write(task)

    doc = f'''---
title: 记录商品内容审核结论 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 记录商品内容审核结论

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商品内容与合规审核工作流 |
| 三级Skill | 记录商品内容审核结论 |
| 场景 | TikTok Shop UK达人短视频脚本四触点审核，三档分流、12小时SLA与法务升级路径 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：多维度内容审核判定、审核结论分档记录、规则依据引用、复审升级路径管理、审核时效计算。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 批次固定为{BATCH_DATE} TikTok Shop UK达人短视频预审，12个脚本×4触点=48条证据。
- 触点固定为口播、字幕、画面、商品卡；每个触点各有12条。
- 问题类型：安全功效承诺、医疗/治疗暗示、绝对化与竞品贬低、价格促销误导、标识信息缺失、无问题。
- 三档：轻微瑕疵返修{stats['decisions']['轻微瑕疵返修']}、高风险阻断{stats['decisions']['高风险阻断']}、法务升级{stats['decisions']['法务升级']}。
- 法务触发触点{stats['legal']['touchpoints']}条，覆盖{stats['legal']['scripts']}个脚本；法务升级优先于SLA超时改派。
- 风险分使用Decimal+ROUND_HALF_UP，触点合计{stats['risk']['total']:.2f}，平均{stats['risk']['avg']:.2f}。
- 脚本SLA按最后一个触点完成时间减领取时间，≤12.00小时达标；达标{stats['sla']['达标']}、超时{stats['sla']['超时']}。

## 与同s3姊妹题7709037455093698347的实质区隔

| 维度 | 本题 | 姊妹题 |
|---|---|---|
| 期间 | {BATCH_DATE}冬季短视频预审批次 | 2026-11-16 Listing批量审核批次 |
| 平台/市场 | TikTok Shop UK | Amazon DE |
| 对象 | 达人短视频脚本 | 婴儿护肤Listing静态文本 |
| 触点 | 口播、字幕、画面、商品卡 | 标题、五点、描述 |
| 判例类型 | 安全功效承诺、医疗/治疗暗示、绝对化与竞品贬低、价格促销误导、标识信息缺失 | 绝对化、医疗功效、成分暗示 |
| 结论分档 | 轻微瑕疵返修、高风险阻断、法务升级 | 通过、修改后复审、拒绝 |
| 时效口径 | 脚本最后触点完成，12小时SLA | 单条文本完成，48小时SLA |
| 升级路径 | 法务合规负责人/合规审核主管/审核主管/达人内容运营复审 | 合规负责人/审核主管/内容运营复审/无升级 |

两者仅共享“记录商品内容审核结论”能力域，审核对象、触点、判例、分档和路由术语均不互换。

## 关键数字（stats.json实算）

- 三档：{stats['decisions']}。
- 升级路径：{stats['routes']}。
- SLA：{stats['sla']}；边界12.00小时脚本数={stats['sla_detail']['boundary_scripts']}。
- 问题类型：{stats['issue_types']}。
- 触点分布：{stats['touchpoint_counts']}。
- 触发类型：{stats['trigger_counts']}。
- 风险分：合计{stats['risk']['total']:.2f}，平均{stats['risk']['avg']:.2f}，范围{stats['risk']['min']:.2f}~{stats['risk']['max']:.2f}。
- 公式{stats['formula_count']}个，回读误差{stats['formula_readback_max_error']}；计数闭合差{stats['closure_differences']}。

## 产物清单

- attachments/：附件01_短视频审核规则与三档SLA口径.xlsx、附件02_UK达人短视频脚本四触点清单.xlsx、附件03_触点证据与规则引用台账.xlsx、附件04_历史判例与升级路由.xlsx、附件05_统计维度与闭合校验要求.xlsx
- deliverables/：TikTok Shop UK达人短视频脚本审核结论台账.xlsx（7表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
    with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as f:
        f.write(doc)


def main():
    build_attachments()
    wb = build_deliverable()
    deliverable_name = "TikTok Shop UK达人短视频脚本审核结论台账.xlsx"
    formula_cell_count = len(FORMULA_CACHE)
    expected_copy = dict(FORMULA_EXPECTED)
    deliverable_path = os.path.join(DLV, deliverable_name)
    save_with_cache(wb, deliverable_path)

    wbv = load_workbook(deliverable_path, data_only=True, read_only=False)
    readback_errors = []
    for (sname, coord), exp in expected_copy.items():
        got = wbv[sname][coord].value
        if isinstance(exp, (int, float, Decimal)) and not isinstance(exp, bool):
            try:
                ok = got is not None and abs(D(str(got)) - D(str(exp))) <= D("0.000000001")
            except Exception:
                ok = False
        else:
            ok = got == exp
        if not ok:
            readback_errors.append(dict(sheet=sname, cell=coord, expected=str(exp), got=str(got)))
    assert not readback_errors, readback_errors[:10]
    print(f"deliverable done; formula_cache={formula_cell_count}; readback_errors=0")

    closure = [
        sum(DECISION_CNT.values()) - SCRIPT_TOTAL,
        sum(ROUTE_CNT.values()) - SCRIPT_TOTAL,
        sum(SCRIPT_SLA_CNT.values()) - SCRIPT_TOTAL,
        sum(ISSUE_CNT.values()) - TOUCHPOINT_TOTAL,
        sum(TOUCH_CNT.values()) - TOUCHPOINT_TOTAL,
        sum(TRIGGER_CNT.values()) - TOUCHPOINT_TOTAL,
    ]
    risk_type_sum = q2(sum(ISSUE_RISK.values(), D(0)))
    risk_touch_sum = q2(sum(TOUCH_RISK.values(), D(0)))
    closure += [D(RISK_SUM - risk_type_sum), D(RISK_SUM - risk_touch_sum)]
    assert all(v == 0 for v in closure), closure

    stats = dict(
        tid=TID,
        brand=BRAND,
        company=COMPANY,
        platform=PLATFORM,
        market="UK",
        scenario="TikTok Shop UK达人短视频脚本四触点审核",
        batch_date=BATCH_DATE,
        scripts_total=SCRIPT_TOTAL,
        touchpoints_total=TOUCHPOINT_TOTAL,
        decisions=dict(sorted(DECISION_CNT.items())),
        routes=dict(sorted(ROUTE_CNT.items())),
        sla=dict(sorted(SCRIPT_SLA_CNT.items())),
        issue_types=dict(sorted(ISSUE_CNT.items())),
        touchpoint_counts=dict(sorted(TOUCH_CNT.items())),
        trigger_counts=dict(sorted(TRIGGER_CNT.items())),
        legal=dict(
            scripts=len(LEGAL_SCRIPTS), touchpoints=len(LEGAL_TOUCH_ROWS),
            script_ids=[s["script_id"] for s in LEGAL_SCRIPTS],
            touchpoint_record_ids=[r["record_id"] for r in LEGAL_TOUCH_ROWS],
            overdue_scripts=sum(1 for s in LEGAL_SCRIPTS if s["sla"] == "超时"),
            historical_precedents=5,
        ),
        risk=dict(
            total=float(RISK_SUM), avg=float(RISK_AVG), min=float(min(r["risk"] for r in TOUCH_ROWS)), max=float(max(r["risk"] for r in TOUCH_ROWS)),
            by_issue={k: float(v) for k, v in sorted(ISSUE_RISK.items())},
            by_touchpoint={k: float(v) for k, v in sorted(TOUCH_RISK.items())},
        ),
        sla_detail=dict(
            threshold_hours=float(SLA_HOURS), total_hours=float(q2(sum((s["max_hours"] for s in SCRIPTS), D(0)))),
            avg_hours=float(q2(sum((s["max_hours"] for s in SCRIPTS), D(0)) / D(SCRIPT_TOTAL))),
            max_hours=float(max(s["max_hours"] for s in SCRIPTS)), min_hours=float(min(s["max_hours"] for s in SCRIPTS)),
            boundary_scripts=len(BOUNDARY_SLA_SCRIPTS), boundary_script_ids=[s["script_id"] for s in BOUNDARY_SLA_SCRIPTS],
        ),
        closure_differences=[float(v) for v in closure],
        formula_count=formula_cell_count,
        formula_readback_max_error=0.0,
        readback_errors=len(readback_errors),
        brand_scan_hits=forbidden_hits_in_package(),
        deliverable=dict(file=deliverable_name, sheets=7),
    )
    assert stats["readback_errors"] == 0
    assert not stats["brand_scan_hits"], stats["brand_scan_hits"]
    assert DECISION_CNT["轻微瑕疵返修"] == 4 and DECISION_CNT["高风险阻断"] == 5 and DECISION_CNT["法务升级"] == 3
    assert SCRIPT_SLA_CNT["达标"] == 7 and SCRIPT_SLA_CNT["超时"] == 5
    assert len(BOUNDARY_SLA_SCRIPTS) == 2

    with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    write_docs(stats)
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DLV)))


if __name__ == "__main__":
    main()
