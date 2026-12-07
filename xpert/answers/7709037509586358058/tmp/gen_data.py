#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037509586358058 跟踪税务风险事项（棉朵BloomBaby 双11大促后税务风险清零专项）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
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
from xlsx_common import autowidth, wrap_all

TID = "7709037509586358058"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 12, 15)       # 专项滚动跟踪基准日
CLEARANCE_DATE = date(2026, 12, 31)    # 双11专项清零目标日
DAILY_LATE_RATE = Decimal("0.0005")    # 滞纳金日利率：万分之五
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)
def xserial(d): return float(to_excel(d))
def fmt_amt(x): return f"{float(x):,.2f}"
def fmt_int(x): return f"{int(x):,}"

TYPES = ["平台代收差异", "税率适用错误", "阈值突破", "退税留痕缺失"]
REGIONS = ["美国加州", "美国德州", "美国纽约州", "英国", "德国", "澳大利亚"]
CHANNELS = ["天猫国际", "京东国际", "抖音跨境", "独立站"]
BUCKETS = ["未逾期", "逾期1-7天", "逾期8-14天", "逾期15-30天", "逾期30天以上"]
STATES = ["已清零", "严重逾期", "重度逾期", "轻度逾期", "临期攻坚", "临期跟踪", "正常整改"]
RISK_GRADES = ["P0立即升级", "P1高优先", "P2专项跟踪", "P3常规清零"]
ESCALATIONS = ["财务总监牵头升级", "税务经理挂牌督办", "税务专员限期整改", "责任角色常规跟踪", "已清零归档"]
SUGGESTIONS = ["A级清零攻坚", "B级限期清零", "C级跟踪清零", "D级观察归档"]
TYPE_SCORE = {"平台代收差异": 22, "税率适用错误": 28, "阈值突破": 18, "退税留痕缺失": 14}
PENALTY_RATE = {"平台代收差异": D("0.05"), "税率适用错误": D("0.10"), "阈值突破": D("0.08"), "退税留痕缺失": D("0.03")}
SUGGESTION_ACTION = {
 "A级清零攻坚": "24小时内冻结差异申报口径，财务总监每日复核，专项整改期限前完成清缴或更正",
 "B级限期清零": "48小时内补齐差异证据，税务经理复核后在专项整改期限前闭环",
 "C级跟踪清零": "7天内完成证据补齐与金额复核，下一次滚动跟踪复验",
 "D级观察归档": "归档证据并纳入月度抽样，不再占用专项攻坚资源",
}
SUGGESTION_NODE = {"A级清零攻坚": "每日18:00", "B级限期清零": "隔日18:00", "C级跟踪清零": "每周三", "D级观察归档": "月度归档"}
SUGGESTION_ORDER = {"A级清零攻坚": 1, "B级限期清零": 2, "C级跟踪清零": 3, "D级观察归档": 4}

# id,type,region,channel,discovery,due,remediation_deadline,owner,base_exposure,progress_pct,evidence_complete
RISK_ROWS = [
 ("R01","平台代收差异","美国加州","天猫国际","2026-11-12","2026-11-10","2026-12-18","税务经理",128600.00,55,True),
 ("R02","平台代收差异","英国","京东国际","2026-11-13","2026-11-18","2026-12-20","税务专员",64200.00,65,True),
 ("R03","平台代收差异","德国","独立站","2026-11-14","2026-11-24","2026-12-16","税务代理对接人",23800.00,100,True),
 ("R04","平台代收差异","澳大利亚","抖音跨境","2026-11-15","2026-12-02","2026-12-22","税务专员",88450.00,35,True),
 ("R05","平台代收差异","美国德州","天猫国际","2026-11-16","2026-12-08","2026-12-19","合规专员",41200.00,72,True),
 ("R06","平台代收差异","美国纽约州","独立站","2026-11-17","2026-11-12","2026-12-18","税务经理",153600.00,28,False),
 ("R07","平台代收差异","英国","京东国际","2026-11-18","2026-12-14","2026-12-23","税务专员",32600.00,82,True),
 ("R08","税率适用错误","美国加州","天猫国际","2026-11-12","2026-11-14","2026-12-18","税务经理",96500.00,42,True),
 ("R09","税率适用错误","德国","京东国际","2026-11-15","2026-11-27","2026-12-21","税务专员",54800.00,62,True),
 ("R10","税率适用错误","英国","抖音跨境","2026-11-17","2026-12-05","2026-12-22","合规专员",27600.00,78,True),
 ("R11","税率适用错误","澳大利亚","独立站","2026-11-18","2026-12-11","2026-12-24","税务专员",70200.00,52,True),
 ("R12","税率适用错误","美国德州","天猫国际","2026-11-19","2026-12-18","2026-12-29","税务代理对接人",18900.00,88,True),
 ("R13","税率适用错误","美国纽约州","独立站","2026-11-20","2026-11-16","2026-12-18","财务总监",118400.00,32,False),
 ("R14","阈值突破","美国加州","天猫国际","2026-11-13","2026-11-13","2026-12-19","税务经理",83200.00,48,True),
 ("R15","阈值突破","英国","京东国际","2026-11-16","2026-11-29","2026-12-22","税务专员",39500.00,58,True),
 ("R16","阈值突破","德国","抖音跨境","2026-11-18","2026-12-06","2026-12-21","合规专员",66400.00,68,True),
 ("R17","阈值突破","澳大利亚","独立站","2026-11-19","2026-12-10","2026-12-16","税务代理对接人",21400.00,100,True),
 ("R18","阈值突破","美国纽约州","独立站","2026-11-21","2026-11-15","2026-12-18","税务经理",107800.00,25,False),
 ("R19","阈值突破","美国德州","天猫国际","2026-11-22","2026-12-20","2026-12-31","税务专员",45800.00,74,True),
 ("R20","退税留痕缺失","英国","京东国际","2026-11-14","2026-11-20","2026-12-20","合规专员",58200.00,38,False),
 ("R21","退税留痕缺失","德国","抖音跨境","2026-11-16","2026-12-01","2026-12-22","税务专员",34700.00,55,False),
 ("R22","退税留痕缺失","美国加州","天猫国际","2026-11-17","2026-11-11","2026-12-18","税务经理",74600.00,30,False),
 ("R23","退税留痕缺失","澳大利亚","独立站","2026-11-20","2026-12-09","2026-12-23","税务代理对接人",16800.00,76,False),
 ("R24","退税留痕缺失","美国德州","京东国际","2026-11-21","2026-12-13","2026-12-24","合规专员",52900.00,64,False),
 ("R25","退税留痕缺失","美国纽约州","抖音跨境","2026-11-23","2026-12-21","2026-12-30","税务专员",28900.00,85,False),
]

# 类型证据参数：用于生成附件03/04的逐笔证据，全部与台账敞口本金勾稽。
PLATFORM_PARAMS = {
 "R01": (1450000.00, "0.0725", "平台多收"), "R02": (520000.00, "0.2000", "平台少收"),
 "R03": (310000.00, "0.1900", "平台少收"), "R04": (610000.00, "0.1000", "平台多收"),
 "R05": (480000.00, "0.0625", "平台多收"), "R06": (1720000.00, "0.0800", "平台多收"),
 "R07": (290000.00, "0.2000", "平台少收"),
}
TAXRATE_PARAMS = {
 "R08": ("0.0825", "0.0725"), "R09": ("0.1900", "0.1850"), "R10": ("0.2000", "0.1900"),
 "R11": ("0.1000", "0.0850"), "R12": ("0.0625", "0.0550"), "R13": ("0.0875", "0.0675"),
}
THRESHOLD_PARAMS = {
 "R14": ("0.1000", 900000.00), "R15": ("0.2000", 150000.00), "R16": ("0.1900", 280000.00),
 "R17": ("0.1000", 180000.00), "R18": ("0.0700", 1250000.00), "R19": ("0.0625", 620000.00),
}
REFUND_DOC_RATIO = {"R20": "0.42", "R21": "0.55", "R22": "0.31", "R23": "0.66", "R24": "0.48", "R25": "0.72"}

def bucket_of(days):
    if days == 0: return "未逾期"
    if days <= 7: return "逾期1-7天"
    if days <= 14: return "逾期8-14天"
    if days <= 30: return "逾期15-30天"
    return "逾期30天以上"

def amount_score(base):
    if base >= D("100000"): return 30
    if base >= D("50000"): return 24
    if base >= D("20000"): return 15
    return 8

def overdue_score(days):
    if days > 30: return 25
    if days >= 15: return 20
    if days >= 8: return 12
    if days >= 1: return 6
    return 0

def progress_adjust(progress):
    if progress >= 100: return -30
    if progress >= 80: return -10
    if progress >= 50: return -5
    if progress < 30: return 8
    return 0

def risk_grade(score):
    if score >= 75: return "P0立即升级"
    if score >= 55: return "P1高优先"
    if score >= 35: return "P2专项跟踪"
    return "P3常规清零"

def state_of(overdue, remaining, progress):
    if progress >= 100: return "已清零"
    if overdue > 30: return "严重逾期"
    if overdue >= 15: return "重度逾期"
    if overdue > 0: return "轻度逾期"
    if remaining <= 3: return "临期攻坚"
    if remaining <= 7: return "临期跟踪"
    return "正常整改"

def escalation_of(overdue, score, total, progress):
    if progress >= 100: return "已清零归档"
    if overdue > 30 or score >= 75 or total >= D("120000"): return "财务总监牵头升级"
    if overdue >= 15 or score >= 55 or total >= D("80000"): return "税务经理挂牌督办"
    if overdue > 0: return "税务专员限期整改"
    return "责任角色常规跟踪"

def suggestion_of(overdue, score, remaining, progress):
    if progress >= 100: return "D级观察归档"
    if score >= 75 or overdue > 30 or remaining <= 3: return "A级清零攻坚"
    if score >= 55 or overdue >= 15 or remaining <= 7: return "B级限期清零"
    if score >= 35 or overdue > 0: return "C级跟踪清零"
    return "D级观察归档"

ITEMS = []
for idx, row in enumerate(RISK_ROWS, 1):
    rid, typ, region, channel, disc, due, rem, owner, base, progress, evid_ok = row
    due_d, rem_d, disc_d = dt(due), dt(rem), dt(disc)
    overdue = max((REPORT_DATE - due_d).days, 0)
    remaining = max((rem_d - REPORT_DATE).days, 0)
    base_d = money(base)
    late = money(base_d * D(overdue) * DAILY_LATE_RATE)
    penalty = money(base_d * PENALTY_RATE[typ])
    total = money(base_d + late + penalty)
    comp_type = TYPE_SCORE[typ]
    comp_amount = amount_score(base_d)
    comp_overdue = overdue_score(overdue)
    comp_progress = progress_adjust(progress)
    comp_evidence = 0 if evid_ok else 8
    score = max(0, min(100, comp_type + comp_amount + comp_overdue + comp_progress + comp_evidence))
    item = dict(
        idx=idx, id=rid, type=typ, region=region, channel=channel,
        discovery=disc_d, due=due_d, remediation=rem_d, owner=owner,
        base=base_d, progress=D(progress) / D(100), progress_pct=progress, evidence_ok=evid_ok,
        evidence_id=f"EV-D11-{idx:03d}", batch=f"D11-{channel}-{idx:02d}",
        overdue=overdue, remaining=remaining, late=late, penalty=penalty, total=total,
        bucket=bucket_of(overdue), type_score=comp_type, amount_score=comp_amount,
        overdue_score=comp_overdue, progress_adjust=comp_progress, evidence_adjust=comp_evidence,
        score=score, grade=risk_grade(score), state=state_of(overdue, remaining, progress),
        escalation=escalation_of(overdue, score, total, progress),
        suggestion=suggestion_of(overdue, score, remaining, progress),
    )
    item["action"] = SUGGESTION_ACTION[item["suggestion"]]
    item["node"] = SUGGESTION_NODE[item["suggestion"]]
    item["priority"] = SUGGESTION_ORDER[item["suggestion"]]
    ITEMS.append(item)

# ---------- 类型证据生成与输入侧勾稽 ----------
PLATFORM_EVIDENCE = []
for it in [x for x in ITEMS if x["type"] == "平台代收差异"]:
    sales_raw, rate, direction = PLATFORM_PARAMS[it["id"]]
    sales = money(sales_raw)
    correct = money(sales * D(rate))
    actual = money(correct + it["base"] if direction == "平台多收" else correct - it["base"])
    assert actual > 0
    signed = money(actual - correct)
    assert abs(signed) == it["base"], (it["id"], signed, it["base"])
    PLATFORM_EVIDENCE.append(dict(id=it["id"], batch=it["batch"], region=it["region"], channel=it["channel"],
        sales=sales, rate=D(rate), correct=correct, actual=actual, direction=direction,
        signed=signed, exposure=abs(signed), evidence_id=it["evidence_id"]))

TAXRATE_EVIDENCE = []
for it in [x for x in ITEMS if x["type"] == "税率适用错误"]:
    correct_rate, wrong_rate = map(D, TAXRATE_PARAMS[it["id"]])
    sales = money(it["base"] / (correct_rate - wrong_rate))
    correct_tax = money(sales * correct_rate)
    wrong_tax = money(sales * wrong_rate)
    diff = money(correct_tax - wrong_tax)
    assert diff == it["base"], (it["id"], diff, it["base"])
    TAXRATE_EVIDENCE.append(dict(id=it["id"], batch=it["batch"], region=it["region"], channel=it["channel"],
        sales=sales, correct_rate=correct_rate, wrong_rate=wrong_rate, correct_tax=correct_tax,
        wrong_tax=wrong_tax, exposure=diff, evidence_id=it["evidence_id"]))

THRESHOLD_EVIDENCE = []
for it in [x for x in ITEMS if x["type"] == "阈值突破"]:
    rate, threshold = THRESHOLD_PARAMS[it["id"]]
    rate, threshold = D(rate), money(threshold)
    excess = money(it["base"] / rate)
    exposure = money(excess * rate)
    assert exposure == it["base"], (it["id"], exposure, it["base"])
    annual_sales = money(threshold + excess)
    THRESHOLD_EVIDENCE.append(dict(id=it["id"], batch=it["batch"], region=it["region"], channel=it["channel"],
        annual_sales=annual_sales, threshold=threshold, excess=excess, rate=rate,
        exposure=exposure, evidence_id=it["evidence_id"]))

REFUND_EVIDENCE = []
for it in [x for x in ITEMS if x["type"] == "退税留痕缺失"]:
    documented = money(it["base"] * D(REFUND_DOC_RATIO[it["id"]]))
    missing = it["base"]
    refund_total = money(documented + missing)
    assert money(refund_total - documented) == missing
    REFUND_EVIDENCE.append(dict(id=it["id"], batch=it["batch"], region=it["region"], channel=it["channel"],
        refund_total=refund_total, documented=documented, missing=missing,
        exposure=missing, evidence_id=it["evidence_id"]))

# ---------- 汇总、计数闭合与边界断言 ----------
CNT_TYPE = Counter(x["type"] for x in ITEMS)
CNT_BUCKET = Counter(x["bucket"] for x in ITEMS)
CNT_STATE = Counter(x["state"] for x in ITEMS)
CNT_RISK = Counter(x["grade"] for x in ITEMS)
CNT_ESC = Counter(x["escalation"] for x in ITEMS)
CNT_SUG = Counter(x["suggestion"] for x in ITEMS)
CNT_REGION = Counter(x["region"] for x in ITEMS)
CNT_CHANNEL = Counter(x["channel"] for x in ITEMS)
SUM_BASE = sum((x["base"] for x in ITEMS), D("0.00"))
SUM_LATE = sum((x["late"] for x in ITEMS), D("0.00"))
SUM_PENALTY = sum((x["penalty"] for x in ITEMS), D("0.00"))
SUM_TOTAL = sum((x["total"] for x in ITEMS), D("0.00"))
CLEARED_COUNT = sum(1 for x in ITEMS if x["state"] == "已清零")
OPEN_COUNT = len(ITEMS) - CLEARED_COUNT
CLEARED_TOTAL = sum((x["total"] for x in ITEMS if x["state"] == "已清零"), D("0.00"))
OPEN_TOTAL = sum((x["total"] for x in ITEMS if x["state"] != "已清零"), D("0.00"))
OPEN_BASE = sum((x["base"] for x in ITEMS if x["state"] != "已清零"), D("0.00"))
A_TOTAL = sum((x["total"] for x in ITEMS if x["suggestion"] == "A级清零攻坚"), D("0.00"))
P0_TOTAL = sum((x["total"] for x in ITEMS if x["grade"] == "P0立即升级"), D("0.00"))
SCORE_MEAN = sum(D(x["score"]) for x in ITEMS) / D(len(ITEMS))
MAX_TOTAL = max(x["total"] for x in ITEMS)
MIN_TOTAL = min(x["total"] for x in ITEMS)
MAX_OVERDUE = max(x["overdue"] for x in ITEMS)
A_IDS = "、".join(x["id"] for x in ITEMS if x["suggestion"] == "A级清零攻坚")
P0_IDS = "、".join(x["id"] for x in ITEMS if x["grade"] == "P0立即升级")
CLEARED_IDS = "、".join(x["id"] for x in ITEMS if x["state"] == "已清零")
QUEUE = sorted(ITEMS, key=lambda x: (x["priority"], -x["score"], -float(x["total"]), x["id"]))

assert len(ITEMS) == 25
assert len(PLATFORM_EVIDENCE) == 7 and len(TAXRATE_EVIDENCE) == 6
assert len(THRESHOLD_EVIDENCE) == 6 and len(REFUND_EVIDENCE) == 6
assert [CNT_TYPE[t] for t in TYPES] == [7, 6, 6, 6]
assert sum(CNT_BUCKET.values()) == 25 and sum(CNT_STATE.values()) == 25
assert sum(CNT_RISK.values()) == 25 and sum(CNT_ESC.values()) == 25 and sum(CNT_SUG.values()) == 25
assert sum(CNT_REGION.values()) == 25 and sum(CNT_CHANNEL.values()) == 25
assert set(CNT_REGION) == set(REGIONS) and set(CNT_CHANNEL) == set(CHANNELS)
assert money(SUM_BASE + SUM_LATE + SUM_PENALTY) == SUM_TOTAL
assert money(CLEARED_TOTAL + OPEN_TOTAL) == SUM_TOTAL
for it in ITEMS:
    assert money(it["base"] + it["late"] + it["penalty"]) == it["total"]
    assert it["score"] not in (35, 55, 75), (it["id"], it["score"])
    assert it["total"] not in (D("80000.00"), D("120000.00")), (it["id"], it["total"])
print("items=25 evidence=", len(PLATFORM_EVIDENCE) + len(TAXRATE_EVIDENCE) + len(THRESHOLD_EVIDENCE) + len(REFUND_EVIDENCE))
print("buckets:", dict(CNT_BUCKET), "states:", dict(CNT_STATE), "risk:", dict(CNT_RISK))
print("suggestions:", dict(CNT_SUG), "escalations:", dict(CNT_ESC))
print("base/late/penalty/total:", SUM_BASE, SUM_LATE, SUM_PENALTY, SUM_TOTAL)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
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
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return xserial(raw)
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]; mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
        'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
        'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
        'SUMIF': xsumif, 'SUMIFS': xsumifs, 'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
        'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)), 'STDEV_S': stdev_s,
        'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value)),
        'INT': lambda value: int(float(value) // 1), 'MOD': lambda value, divisor: float(value) % float(divisor)}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

def canonicalize_formula_cache(wb):
    """先用业务期望值校验公式语义，再把通过校验的浮点结果作为OOXML缓存真值。"""
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    cache = {}
    for sheet, coord, formula in formulas:
        key = (sheet, coord)
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[key]
        if isinstance(got, str) or isinstance(expected, str):
            assert got == expected, (sheet, coord, expected, got, formula)
            CACHE[key] = got
            EXPECT[key] = got
            continue
        diff = abs(float(got) - float(expected))
        assert diff <= 1e-7, (sheet, coord, expected, got, diff, formula)
        CACHE[key] = float(got)
        EXPECT[key] = float(got)

def workbook_sheet_map(path):
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    return files, sm, ns

def verify_cached_xlsx(path):
    files, sm, ns = workbook_sheet_map(path)
    formula_count = 0; cached = 0; errors = []; max_error = 0.0
    for sheet, fn in sm.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.find(f"{{{ns}}}f") is None: continue
            coord = c.attrib.get("r"); key = (sheet, coord); formula_count += 1
            if key not in EXPECT:
                errors.append((sheet, coord, "missing-expectation")); continue
            ve = c.find(f"{{{ns}}}v")
            if ve is None or ve.text is None:
                errors.append((sheet, coord, "missing-cache")); continue
            cached += 1; exp = EXPECT[key]; got = ve.text
            if isinstance(exp, str):
                if got != exp: errors.append((sheet, coord, exp, got))
                continue
            try:
                diff = abs(float(got) - float(exp)); max_error = max(max_error, diff)
                if diff > 1e-7: errors.append((sheet, coord, exp, got, diff))
            except Exception as exc:
                errors.append((sheet, coord, exp, got, str(exc)))
    return formula_count, cached, errors, max_error

def verify_openpyxl_readback(path):
    rb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []; max_error = 0.0
    for (sheet, coord), exp in EXPECT.items():
        got = rb[sheet][coord].value
        if isinstance(got, (date, datetime)): got = xserial(got)
        if isinstance(exp, str):
            if got != exp: errors.append((sheet, coord, exp, got))
            continue
        try:
            diff = abs(float(got) - float(exp)); max_error = max(max_error, diff)
            if diff > 1e-7: errors.append((sheet, coord, exp, got, diff))
        except Exception as exc:
            errors.append((sheet, coord, exp, got, str(exc)))
    rb.close()
    return errors, max_error

# ---------- attachments ----------
# 附件01：清零专项任务书与跟踪口径
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "专项任务书", f"{ENTITY} · 双11大促后税务风险清零专项任务书", ["项目", "内容"], [
 ["专项主体", f"{COMPANY}（品牌：{ENTITY}）跨境税务管理条线"],
 ["专项性质", "双11大促后事件驱动税务风险清零专项；只跟踪大促订单峰值、集中退款、平台代收差异和税率适用错误引发的高风险或临期事项"],
 ["跟踪对象", "25笔大促专项风险事项，粒度限定为平台代收差异、税率适用错误、阈值突破、退税留痕缺失四类"],
 ["报告基准日", REPORT_DATE.isoformat()], ["专项清零目标日", CLEARANCE_DATE.isoformat()],
 ["输出", "《双11大促后税务风险清零专项报告.xlsx》：清零结论总览、风险事项逐项跟踪、逾期桶与敞口汇总、清零整改队列、升级路径矩阵、统计与核验、计算底稿快照"],
 ["与常规台账区隔", "本题不是2026-10月结后的常规月度全区域风险台账；不扩展全风险类型，不做常态化全量台账复盘"],
 ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [30, 112])
sheet_table(wb, "跟踪口径", f"{ENTITY} · 逾期判定与状态机口径", ["口径项", "规则", "说明"], [
 ["报告基准日", REPORT_DATE.isoformat(), "全部逾期天数、剩余整改天数均以该日滚动计算"],
 ["逾期天数", "max(0, 报告基准日-原始截止日)", "原始截止日含当日；基准日未超过截止日为0"],
 ["剩余整改天数", "max(0, 专项整改期限-报告基准日)", "用于临期清零和攻坚排程"],
 ["逾期桶", "0天=未逾期；1-7天；8-14天；15-30天；30天以上", "五桶互斥且合计必须等于25"],
 ["状态机", "已清零→严重逾期→重度逾期→轻度逾期→临期攻坚→临期跟踪→正常整改", "按优先级命中：整改进度100%先判已清零；逾期>30严重逾期；15-30重度逾期；1-14轻度逾期；未逾期再按剩余整改天数3/7天分档"],
 ["证据完整标记", "是/否", "否表示关键凭证、平台结算或退税留痕仍缺失"],
 ["金额精度", "Decimal+ROUND_HALF_UP保留2位", "百分比保留6位小数；金额勾稽差必须为0"]], [18, 48, 82])
sheet_table(wb, "敞口量化口径", f"{ENTITY} · 敞口量化测算口径", ["项目", "公式/规则", "说明"], [
 ["敞口本金", "附件02台账登记的税额敞口本金", "平台差异取绝对值；税率错误取少缴税额；阈值突破取超额销售额×适用税率；退税留痕缺失取缺失留痕税额"],
 ["滞纳金", "敞口本金×逾期天数×0.0005", "按日万分之五；未逾期为0，ROUND_HALF_UP保留2位"],
 ["预估罚款", "敞口本金×类型罚款率", "平台代收差异5%、税率适用错误10%、阈值突破8%、退税留痕缺失3%"],
 ["敞口总额", "敞口本金+滞纳金+预估罚款", "逐笔勾稽；合计差必须为0"],
 ["清零口径", "整改进度=100%且证据完整", "已清零事项仍保留在清单中用于闭环证明"]], [18, 52, 82])
wb.save(os.path.join(ATT, "附件01_清零专项任务书与跟踪口径.xlsx"))

# 附件02：大促风险事项台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
risk_rows = [[x["id"], x["type"], x["region"], x["channel"], x["discovery"], x["due"], x["remediation"], x["owner"],
              f2(x["base"]), float(x["progress"]), "是" if x["evidence_ok"] else "否", x["evidence_id"], x["batch"]] for x in ITEMS]
sheet_table(wb, "风险事项台账", f"{ENTITY} · 双11大促专项风险事项台账",
 ["风险编号", "风险类型", "区域", "渠道", "发现日", "原始截止日", "专项整改期限", "责任角色", "敞口本金", "整改进度", "证据完整", "证据编号", "结算批次"],
 risk_rows, [10, 14, 12, 12, 13, 13, 14, 16, 14, 12, 10, 14, 20],
 {5: "yyyy-mm-dd", 6: "yyyy-mm-dd", 7: "yyyy-mm-dd", 9: NUM2, 10: PCT6},
 ["台账只提供输入事实：发现日、截止日、整改期限、责任角色、敞口本金、整改进度与证据完整性；不预置逾期桶、状态机、风险分值或升级结论。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 风险事项字段口径", ["字段", "说明"], [
 ["风险编号", "R01-R25，大促专项事项唯一键"], ["风险类型", "平台代收差异、税率适用错误、阈值突破、退税留痕缺失四类之一"],
 ["区域", "美国加州、美国德州、美国纽约州、英国、德国、澳大利亚六个跨境销售区域"],
 ["渠道", "天猫国际、京东国际、抖音跨境、独立站四类销售渠道"],
 ["发现日", "大促后风险复核或平台结算差异发现日期"], ["原始截止日", "税务更正、平台差异处理、注册或留痕补齐的原始期限"],
 ["专项整改期限", "清零专项为每笔事项排定的滚动整改期限"], ["责任角色", "当前整改第一责任岗位"],
 ["敞口本金", "尚未清偿、需更正或缺乏证据支撑的税额本金，单位元"],
 ["整改进度", "0%-100%的整改完成比例；100%且证据完整为已清零"],
 ["证据完整", "关键凭证、平台结算、税率依据或退税留痕是否完整"], ["证据编号", "穿透到附件03/04类型证据的唯一编号"]], [18, 112])
wb.save(os.path.join(ATT, "附件02_大促风险事项台账.xlsx"))

# 附件03：平台代收与税率适用证据
wb = openpyxl.Workbook(); wb.remove(wb.active)
plat_rows = [[x["id"], x["batch"], x["region"], x["channel"], f2(x["sales"]), float(x["rate"]), f2(x["correct"]), f2(x["actual"]), x["direction"], f2(x["signed"]), f2(x["exposure"]), x["evidence_id"]] for x in PLATFORM_EVIDENCE]
sheet_table(wb, "平台代收差异证据", f"{ENTITY} · 平台代收差异逐笔证据",
 ["风险编号", "结算批次", "区域", "渠道", "订单峰值不含税销售额", "适用税率", "系统应代收税额", "平台实代收税额", "差异方向", "signed差异", "差异税额绝对值", "证据编号"],
 plat_rows, [10, 20, 12, 12, 18, 12, 16, 16, 12, 14, 16, 14],
 {5: NUM2, 6: PCT6, 7: NUM2, 8: NUM2, 10: NUM2, 11: NUM2},
 ["signed差异=平台实代收税额-系统应代收税额；差异税额绝对值必须等于附件02对应风险编号敞口本金。"])
tax_rows = [[x["id"], x["batch"], x["region"], x["channel"], f2(x["sales"]), float(x["correct_rate"]), float(x["wrong_rate"]), f2(x["correct_tax"]), f2(x["wrong_tax"]), f2(x["exposure"]), x["evidence_id"]] for x in TAXRATE_EVIDENCE]
sheet_table(wb, "税率适用错误证据", f"{ENTITY} · 税率适用错误逐笔证据",
 ["风险编号", "结算批次", "区域", "渠道", "大促销售基数", "正确税率", "错误适用税率", "正确税额", "错误申报税额", "少缴税额", "证据编号"],
 tax_rows, [10, 20, 12, 12, 18, 12, 14, 16, 16, 14, 14],
 {5: NUM2, 6: PCT6, 7: PCT6, 8: NUM2, 9: NUM2, 10: NUM2},
 ["少缴税额=正确税额-错误申报税额，必须等于附件02对应风险编号敞口本金。"])
sheet_table(wb, "证据勾稽口径", f"{ENTITY} · 平台与税率证据勾稽口径", ["证据类型", "勾稽公式", "闭合要求"], [
 ["平台代收差异", "平台实代收税额-系统应代收税额=signed差异；abs(signed差异)=差异税额绝对值", "逐笔等于台账敞口本金"],
 ["税率适用错误", "正确税额-错误申报税额=少缴税额", "逐笔等于台账敞口本金"],
 ["销售额", "订单峰值不含税销售额或大促销售基数", "只作为税额证据，不直接参与风险评分"],
 ["金额精度", "Decimal+ROUND_HALF_UP保留2位", "逐笔勾稽差必须为0"]], [18, 70, 52])
wb.save(os.path.join(ATT, "附件03_平台代收与税率差异证据.xlsx"))

# 附件04：阈值突破与退税留痕证据
wb = openpyxl.Workbook(); wb.remove(wb.active)
thr_rows = [[x["id"], x["batch"], x["region"], x["channel"], f2(x["annual_sales"]), f2(x["threshold"]), f2(x["excess"]), float(x["rate"]), f2(x["exposure"]), x["evidence_id"]] for x in THRESHOLD_EVIDENCE]
sheet_table(wb, "阈值突破证据", f"{ENTITY} · 大促阈值突破逐笔证据",
 ["风险编号", "结算批次", "区域", "渠道", "年化销售证据", "注册/申报阈值", "突破金额", "适用税率", "敞口税额", "证据编号"],
 thr_rows, [10, 20, 12, 12, 18, 16, 16, 12, 14, 14],
 {5: NUM2, 6: NUM2, 7: NUM2, 8: PCT6, 9: NUM2},
 ["突破金额=年化销售证据-注册/申报阈值；敞口税额=突破金额×适用税率，必须等于台账敞口本金。"])
ref_rows = [[x["id"], x["batch"], x["region"], x["channel"], f2(x["refund_total"]), f2(x["documented"]), f2(x["missing"]), f2(x["exposure"]), x["evidence_id"]] for x in REFUND_EVIDENCE]
sheet_table(wb, "退税留痕缺失证据", f"{ENTITY} · 集中退款退税留痕逐笔证据",
 ["风险编号", "结算批次", "区域", "渠道", "集中退款涉及税额", "已留痕退税额", "缺失留痕税额", "敞口税额", "证据编号"],
 ref_rows, [10, 20, 12, 12, 18, 16, 16, 14, 14], {5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2},
 ["缺失留痕税额=集中退款涉及税额-已留痕退税额；缺失留痕税额即台账敞口本金。"])
sheet_table(wb, "证据勾稽口径", f"{ENTITY} · 阈值与退税证据勾稽口径", ["证据类型", "勾稽公式", "闭合要求"], [
 ["阈值突破", "年化销售证据-注册/申报阈值=突破金额；突破金额×适用税率=敞口税额", "逐笔等于台账敞口本金"],
 ["退税留痕缺失", "集中退款涉及税额-已留痕退税额=缺失留痕税额", "逐笔等于台账敞口本金"],
 ["证据编号", "EV-D11-xxx与附件02一一对应", "不得跨风险编号混用"],
 ["金额精度", "Decimal+ROUND_HALF_UP保留2位", "逐笔勾稽差必须为0"]], [18, 70, 52])
wb.save(os.path.join(ATT, "附件04_阈值突破与退税留痕证据.xlsx"))

# 附件05：风险分值、升级规则与清零建议矩阵
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "风险分值规则", f"{ENTITY} · 风险分值计算规则", ["分值组件", "规则", "分值"], [
 ["类型分值", "平台代收差异", 22], ["类型分值", "税率适用错误", 28], ["类型分值", "阈值突破", 18], ["类型分值", "退税留痕缺失", 14],
 ["金额分值", "敞口本金≥100000元", 30], ["金额分值", "50000元≤敞口本金<100000元", 24], ["金额分值", "20000元≤敞口本金<50000元", 15], ["金额分值", "敞口本金<20000元", 8],
 ["逾期分值", "逾期>30天", 25], ["逾期分值", "15天≤逾期≤30天", 20], ["逾期分值", "8天≤逾期≤14天", 12], ["逾期分值", "1天≤逾期≤7天", 6], ["逾期分值", "未逾期", 0],
 ["进度调整", "整改进度=100%", -30], ["进度调整", "80%≤整改进度<100%", -10], ["进度调整", "50%≤整改进度<80%", -5], ["进度调整", "整改进度<30%", 8], ["进度调整", "其他进度", 0],
 ["证据调整", "证据完整=否", 8], ["证据调整", "证据完整=是", 0],
 ["总分", "类型分值+金额分值+逾期分值+进度调整+证据调整，截断到0-100", "P0≥75；55≤P1<75；35≤P2<55；P3<35"]], [16, 72, 24])
sheet_table(wb, "升级规则矩阵", f"{ENTITY} · 升级路径判定矩阵", ["升级路径", "触发条件（按优先级）", "处置要求"], [
 ["已清零归档", "整改进度=100%且证据完整", "归档证据，纳入月度抽样"],
 ["财务总监牵头升级", "逾期>30天，或风险分值≥75，或敞口总额≥120000元", "24小时内建立专项战情室，每日复核"],
 ["税务经理挂牌督办", "15天≤逾期≤30天，或55≤风险分值<75，或80000元≤敞口总额<120000元", "48小时内出具清缴/更正方案，隔日复核"],
 ["税务专员限期整改", "1天≤逾期≤14天", "7天内完成证据补齐与金额复核"],
 ["责任角色常规跟踪", "未逾期且未命中上述条件", "按专项整改期限滚动跟踪"]], [22, 72, 62])
sheet_table(wb, "跟踪建议矩阵", f"{ENTITY} · 跟踪建议分级矩阵", ["建议分级", "判定规则", "动作要求", "复核节点"], [
 ["A级清零攻坚", "风险分值≥75，或逾期>30天，或剩余整改天数≤3", SUGGESTION_ACTION["A级清零攻坚"], SUGGESTION_NODE["A级清零攻坚"]],
 ["B级限期清零", "55≤风险分值<75，或15天≤逾期≤30天，或4≤剩余整改天数≤7", SUGGESTION_ACTION["B级限期清零"], SUGGESTION_NODE["B级限期清零"]],
 ["C级跟踪清零", "35≤风险分值<55，或1天≤逾期≤14天", SUGGESTION_ACTION["C级跟踪清零"], SUGGESTION_NODE["C级跟踪清零"]],
 ["D级观察归档", "未命中A/B/C条件，或事项已清零", SUGGESTION_ACTION["D级观察归档"], SUGGESTION_NODE["D级观察归档"]]], [16, 66, 78, 18])
sheet_table(wb, "统计闭合口径", f"{ENTITY} · 统计闭合与勾稽要求", ["项目", "口径", "闭合要求"], [
 ["事项覆盖", "25笔专项风险事项全覆盖", "逐项跟踪=25行"],
 ["类型闭合", "四类风险类型互斥", "类型计数合计=25"],
 ["区域闭合", "六个区域互斥", "区域计数合计=25"],
 ["渠道闭合", "四个渠道互斥", "渠道计数合计=25"],
 ["逾期桶闭合", "未逾期/1-7/8-14/15-30/30以上互斥", "五桶合计=25"],
 ["状态闭合", "状态机七态互斥", "状态合计=25"],
 ["风险等级闭合", "P0/P1/P2/P3互斥", "等级合计=25"],
 ["建议分级闭合", "A/B/C/D互斥", "建议合计=25"],
 ["金额勾稽", "敞口本金+滞纳金+预估罚款=敞口总额", "逐笔与合计勾稽差=0.00"]], [18, 54, 54])
wb.save(os.path.join(ATT, "附件05_风险分值与升级规则矩阵.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "清零结论总览"
ws.cell(1, 1, f"{ENTITY} · 双11大促后税务风险清零专项报告").font = TF; ws.merge_cells("A1:C1")
put(ws, 3, 1, "报告基准日", bold=True); put(ws, 3, 2, REPORT_DATE, fmt="yyyy-mm-dd")
put(ws, 4, 1, "滞纳金日利率", bold=True); put(ws, 4, 2, float(DAILY_LATE_RATE), fmt=PCT6)
put(ws, 5, 1, "专项清零目标日", bold=True); put(ws, 5, 2, CLEARANCE_DATE, fmt="yyyy-mm-dd")
put(ws, 7, 1, "模块", bold=True, fill=HDR); put(ws, 7, 2, "结果", bold=True, fill=HDR); put(ws, 7, 3, "依据", bold=True, fill=HDR)
DTL = "'风险事项逐项跟踪'"
OV_ROWS = [
 ("跟踪事项总数", ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "25笔大促专项事项"),
 ("已清零事项", ('=COUNTIF(\'风险事项逐项跟踪\'!S4:S28,"已清零")', CLEARED_COUNT), INT, "状态机=已清零"),
 ("未清零事项", ("=B8-B9", OPEN_COUNT), INT, "总数-已清零"),
 ("敞口本金合计", ("=SUM('风险事项逐项跟踪'!N4:N28)", float(SUM_BASE)), NUM2, "逐笔本金加总"),
 ("滞纳金合计", ("=SUM('风险事项逐项跟踪'!O4:O28)", float(SUM_LATE)), NUM2, "本金×逾期天数×日利率"),
 ("预估罚款合计", ("=SUM('风险事项逐项跟踪'!P4:P28)", float(SUM_PENALTY)), NUM2, "按类型罚款率"),
 ("敞口总额合计", ("=SUM('风险事项逐项跟踪'!Q4:Q28)", float(SUM_TOTAL)), NUM2, "本金+滞纳金+罚款"),
 ("已清零敞口", ('=SUMIF(\'风险事项逐项跟踪\'!S4:S28,"已清零",\'风险事项逐项跟踪\'!Q4:Q28)', float(CLEARED_TOTAL)), NUM2, "闭环证明"),
 ("未清零敞口", ("=B14-B15", float(OPEN_TOTAL)), NUM2, "仍需清零的总敞口"),
 ("未清零敞口占比", ("=B16/MAX(B14,1)", float(OPEN_TOTAL / SUM_TOTAL)), PCT6, "未清零敞口/总额"),
 ("最大单笔敞口", ("=MAX('风险事项逐项跟踪'!Q4:Q28)", float(MAX_TOTAL)), NUM2, "逐笔敞口总额"),
 ("最小单笔敞口", ("=MIN('风险事项逐项跟踪'!Q4:Q28)", float(MIN_TOTAL)), NUM2, "逐笔敞口总额"),
 ("平均风险分值", ("=AVERAGE('风险事项逐项跟踪'!Y4:Y28)", float(SCORE_MEAN)), NUM2, "25笔均值"),
 ("最高逾期天数", ("=MAX('风险事项逐项跟踪'!L4:L28)", MAX_OVERDUE), INT, "以报告基准日计算"),
]
for i, (name, formula_val, fmt, note) in enumerate(OV_ROWS, 8):
    put(ws, i, 1, name); put(ws, i, 2, formula_val, fmt=fmt); put(ws, i, 3, note)
for j, h in enumerate(["风险等级", "事项数", "占比"], 1): put(ws, 23, j, h, bold=True, fill=HDR)
for i, g in enumerate(RISK_GRADES, 24):
    c = CNT_RISK[g]
    put(ws, i, 1, g)
    put(ws, i, 2, (f'=COUNTIF(\'风险事项逐项跟踪\'!Z4:Z28,"{g}")', c), fmt=INT)
    put(ws, i, 3, (f"=B{i}/MAX($B$8,1)", c / len(ITEMS)), fmt=PCT6)
put(ws, 28, 1, "风险等级合计", bold=True); put(ws, 28, 2, ("=SUM(B24:B27)", len(ITEMS)), fmt=INT, bold=True); put(ws, 28, 3, ("=B28/MAX($B$8,1)", 1.0), fmt=PCT6)
for j, h in enumerate(["逾期桶", "事项数", "占比"], 1): put(ws, 30, j, h, bold=True, fill=HDR)
for i, b in enumerate(BUCKETS, 31):
    c = CNT_BUCKET[b]
    put(ws, i, 1, b)
    put(ws, i, 2, (f'=COUNTIF(\'风险事项逐项跟踪\'!R4:R28,"{b}")', c), fmt=INT)
    put(ws, i, 3, (f"=B{i}/MAX($B$8,1)", c / len(ITEMS)), fmt=PCT6)
put(ws, 36, 1, "逾期桶合计", bold=True); put(ws, 36, 2, ("=SUM(B31:B35)", len(ITEMS)), fmt=INT, bold=True); put(ws, 36, 3, ("=B36/MAX($B$8,1)", 1.0), fmt=PCT6)
for j, h in enumerate(["建议分级", "事项数", "占比"], 1): put(ws, 38, j, h, bold=True, fill=HDR)
for i, s in enumerate(SUGGESTIONS, 39):
    c = CNT_SUG[s]
    put(ws, i, 1, s)
    put(ws, i, 2, (f'=COUNTIF(\'风险事项逐项跟踪\'!AB4:AB28,"{s}")', c), fmt=INT)
    put(ws, i, 3, (f"=B{i}/MAX($B$8,1)", c / len(ITEMS)), fmt=PCT6)
put(ws, 43, 1, "建议分级合计", bold=True); put(ws, 43, 2, ("=SUM(B39:B42)", len(ITEMS)), fmt=INT, bold=True); put(ws, 43, 3, ("=B43/MAX($B$8,1)", 1.0), fmt=PCT6)
for j, h in enumerate(["升级路径", "事项数", "占比"], 1): put(ws, 45, j, h, bold=True, fill=HDR)
for i, e in enumerate(ESCALATIONS, 46):
    c = CNT_ESC[e]
    put(ws, i, 1, e)
    put(ws, i, 2, (f'=COUNTIF(\'风险事项逐项跟踪\'!AA4:AA28,"{e}")', c), fmt=INT)
    put(ws, i, 3, (f"=B{i}/MAX($B$8,1)", c / len(ITEMS)), fmt=PCT6)
put(ws, 51, 1, "升级路径合计", bold=True); put(ws, 51, 2, ("=SUM(B46:B50)", len(ITEMS)), fmt=INT, bold=True); put(ws, 51, 3, ("=B51/MAX($B$8,1)", 1.0), fmt=PCT6)
autowidth(ws, [24, 18, 58]); wrap_all(ws, 1)

# 风险事项逐项跟踪
ws = wb.create_sheet("风险事项逐项跟踪")
dh = ["风险编号", "风险类型", "区域", "渠道", "发现日", "原始截止日", "专项整改期限", "责任角色", "证据编号", "整改进度", "证据完整",
      "逾期天数", "剩余整改天数", "敞口本金", "滞纳金", "预估罚款", "敞口总额", "逾期桶", "状态机状态", "类型分值", "金额分值", "逾期分值",
      "进度调整", "证据调整", "风险分值", "风险等级", "升级路径", "跟踪建议分级", "整改动作建议", "复核节点", "优先级"]
ws.cell(1, 1, f"{ENTITY} · 25笔双11专项风险事项逐项跟踪").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dh))
for j, h in enumerate(dh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
SN = "'计算底稿快照'"
for idx, it in enumerate(ITEMS):
    r = 4 + idx
    row_vals = [
        (f"={SN}!A{r}", it["id"]), (f"={SN}!B{r}", it["type"]), (f"={SN}!C{r}", it["region"]), (f"={SN}!D{r}", it["channel"]),
        (f"={SN}!E{r}", xserial(it["discovery"])), (f"={SN}!F{r}", xserial(it["due"])), (f"={SN}!G{r}", xserial(it["remediation"])),
        (f"={SN}!H{r}", it["owner"]), (f"={SN}!L{r}", it["evidence_id"]), (f"={SN}!J{r}", float(it["progress"])), (f"={SN}!K{r}", "是" if it["evidence_ok"] else "否"),
        (f"=MAX(0,'清零结论总览'!$B$3-F{r})", it["overdue"]),
        (f"=MAX(0,G{r}-'清零结论总览'!$B$3)", it["remaining"]),
        (f"={SN}!I{r}", float(it["base"])),
        (f"=ROUND(N{r}*L{r}*'清零结论总览'!$B$4,2)", float(it["late"])),
        (f"=ROUND(N{r}*VLOOKUP(B{r},{SN}!$A$33:$C$36,3,FALSE),2)", float(it["penalty"])),
        (f"=ROUND(N{r}+O{r}+P{r},2)", float(it["total"])),
        (f'=IF(L{r}=0,"未逾期",IF(L{r}<=7,"逾期1-7天",IF(L{r}<=14,"逾期8-14天",IF(L{r}<=30,"逾期15-30天","逾期30天以上"))))', it["bucket"]),
        (f'=IF(J{r}>=1,"已清零",IF(L{r}>30,"严重逾期",IF(L{r}>=15,"重度逾期",IF(L{r}>0,"轻度逾期",IF(M{r}<=3,"临期攻坚",IF(M{r}<=7,"临期跟踪","正常整改"))))))', it["state"]),
        (f"=VLOOKUP(B{r},{SN}!$A$33:$C$36,2,FALSE)", it["type_score"]),
        (f"=IF(N{r}>=100000,30,IF(N{r}>=50000,24,IF(N{r}>=20000,15,8)))", it["amount_score"]),
        (f"=IF(L{r}>30,25,IF(L{r}>=15,20,IF(L{r}>=8,12,IF(L{r}>=1,6,0))))", it["overdue_score"]),
        (f"=IF(J{r}>=1,-30,IF(J{r}>=0.8,-10,IF(J{r}>=0.5,-5,IF(J{r}<0.3,8,0))))", it["progress_adjust"]),
        (f'=IF(K{r}="否",8,0)', it["evidence_adjust"]),
        (f"=MAX(0,MIN(100,T{r}+U{r}+V{r}+W{r}+X{r}))", it["score"]),
        (f'=IF(Y{r}>=75,"P0立即升级",IF(Y{r}>=55,"P1高优先",IF(Y{r}>=35,"P2专项跟踪","P3常规清零")))', it["grade"]),
        (f'=IF(J{r}>=1,"已清零归档",IF(OR(L{r}>30,Y{r}>=75,Q{r}>=120000),"财务总监牵头升级",IF(OR(L{r}>=15,Y{r}>=55,Q{r}>=80000),"税务经理挂牌督办",IF(L{r}>0,"税务专员限期整改","责任角色常规跟踪"))))', it["escalation"]),
        (f'=IF(J{r}>=1,"D级观察归档",IF(OR(Y{r}>=75,L{r}>30,M{r}<=3),"A级清零攻坚",IF(OR(Y{r}>=55,L{r}>=15,M{r}<=7),"B级限期清零",IF(OR(Y{r}>=35,L{r}>0),"C级跟踪清零","D级观察归档"))))', it["suggestion"]),
        (f"=VLOOKUP(AB{r},{SN}!$E$33:$H$36,2,FALSE)", it["action"]),
        (f"=VLOOKUP(AB{r},{SN}!$E$33:$H$36,3,FALSE)", it["node"]),
        (f"=VLOOKUP(AB{r},{SN}!$E$33:$H$36,4,FALSE)", it["priority"]),
    ]
    fmts = {5: "yyyy-mm-dd", 6: "yyyy-mm-dd", 7: "yyyy-mm-dd", 10: PCT6, 12: INT, 13: INT,
            14: NUM2, 15: NUM2, 16: NUM2, 17: NUM2, 20: INT, 21: INT, 22: INT, 23: INT, 24: INT, 25: INT, 31: INT}
    for j, v in enumerate(row_vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
autowidth(ws, [10, 14, 12, 12, 13, 13, 14, 16, 14, 12, 10, 10, 12, 14, 12, 12, 14, 14, 12, 10, 10, 10, 10, 10, 10, 12, 18, 14, 56, 14, 10])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 逾期桶与敞口汇总
ws = wb.create_sheet("逾期桶与敞口汇总")
ws.cell(1, 1, f"{ENTITY} · 逾期桶、类型、区域、渠道敞口汇总").font = TF; ws.merge_cells("A1:H1")
def sum_field(rows, field): return sum((x[field] for x in rows), D("0.00"))
def items_where(key, value): return [x for x in ITEMS if x[key] == value]
def write_summary_table(start, title, label_header, values, key):
    ws.cell(start - 1, 1, title).font = HF
    for j, h in enumerate([label_header, "事项数", "敞口本金", "滞纳金", "预估罚款", "敞口总额", "未清零事项数", "平均风险分值"], 1):
        put(ws, start, j, h, bold=True, fill=HDR)
    out = []
    for i, value in enumerate(values, start + 1):
        rows = items_where(key, value); c = len(rows)
        base = sum_field(rows, "base"); late = sum_field(rows, "late"); pen = sum_field(rows, "penalty"); total = sum_field(rows, "total")
        open_c = sum(1 for x in rows if x["state"] != "已清零")
        avg_score = float(sum(D(x["score"]) for x in rows) / D(c)) if c else 0.0
        crit_col = {"bucket": "R", "type": "B", "region": "C", "channel": "D"}[key]
        rg = f"{DTL}!${crit_col}$4:${crit_col}$28"
        put(ws, i, 1, value)
        put(ws, i, 2, (f'=COUNTIF({rg},"{value}")', c), fmt=INT)
        put(ws, i, 3, (f'=SUMIF({rg},"{value}",{DTL}!$N$4:$N$28)', float(base)), fmt=NUM2)
        put(ws, i, 4, (f'=SUMIF({rg},"{value}",{DTL}!$O$4:$O$28)', float(late)), fmt=NUM2)
        put(ws, i, 5, (f'=SUMIF({rg},"{value}",{DTL}!$P$4:$P$28)', float(pen)), fmt=NUM2)
        put(ws, i, 6, (f'=SUMIF({rg},"{value}",{DTL}!$Q$4:$Q$28)', float(total)), fmt=NUM2)
        put(ws, i, 7, (f'=B{i}-COUNTIFS({rg},"{value}",{DTL}!$S$4:$S$28,"已清零")', open_c), fmt=INT)
        put(ws, i, 8, (f'=SUMIFS({DTL}!$Y$4:$Y$28,{rg},"{value}")/MAX(B{i},1)', avg_score), fmt=NUM2)
        out.append((value, c, base, late, pen, total, open_c, avg_score))
    tr = start + 1 + len(values)
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 2, (f"=SUM(B{start+1}:B{tr-1})", len(ITEMS)), fmt=INT, bold=True)
    put(ws, tr, 3, (f"=SUM(C{start+1}:C{tr-1})", float(SUM_BASE)), fmt=NUM2, bold=True)
    put(ws, tr, 4, (f"=SUM(D{start+1}:D{tr-1})", float(SUM_LATE)), fmt=NUM2, bold=True)
    put(ws, tr, 5, (f"=SUM(E{start+1}:E{tr-1})", float(SUM_PENALTY)), fmt=NUM2, bold=True)
    put(ws, tr, 6, (f"=SUM(F{start+1}:F{tr-1})", float(SUM_TOTAL)), fmt=NUM2, bold=True)
    put(ws, tr, 7, (f"=SUM(G{start+1}:G{tr-1})", OPEN_COUNT), fmt=INT, bold=True)
    put(ws, tr, 8, (f"=SUM({DTL}!$Y$4:$Y$28)/MAX(B{tr},1)", float(SCORE_MEAN)), fmt=NUM2, bold=True)
    return tr

# 注：平均风险合计行使用全量分值求和/事项数；COUNTIFS不含文本条件，避免把计数和评分混在同一规则。
bucket_total_row = write_summary_table(3, "逾期桶汇总（五桶互斥）", "逾期桶", BUCKETS, "bucket")
type_total_row = write_summary_table(12, "风险类型汇总（四类互斥）", "风险类型", TYPES, "type")
region_total_row = write_summary_table(20, "区域汇总（六个区域互斥）", "区域", REGIONS, "region")
channel_total_row = write_summary_table(30, "渠道汇总（四个渠道互斥）", "渠道", CHANNELS, "channel")
autowidth(ws, [16, 10, 16, 14, 14, 16, 14, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 清零整改队列
ws = wb.create_sheet("清零整改队列")
qh = ["队列顺位", "风险编号", "风险类型", "区域", "渠道", "跟踪建议分级", "风险分值", "状态机状态", "敞口总额", "逾期天数", "剩余整改天数", "升级路径", "责任角色", "专项整改期限", "整改动作建议", "复核节点", "优先级"]
ws.cell(1, 1, f"{ENTITY} · 双11专项清零整改队列与升级路径").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(qh))
for j, h in enumerate(qh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 38
LOOK = f"{DTL}!$A$4:$AE$28"
for qpos, it in enumerate(QUEUE, 1):
    r = 3 + qpos; rid = it["id"]
    vals = [qpos, rid]
    vals += [
        (f"=VLOOKUP($B{r},{LOOK},2,FALSE)", it["type"]),
        (f"=VLOOKUP($B{r},{LOOK},3,FALSE)", it["region"]),
        (f"=VLOOKUP($B{r},{LOOK},4,FALSE)", it["channel"]),
        (f"=VLOOKUP($B{r},{LOOK},28,FALSE)", it["suggestion"]),
        (f"=VLOOKUP($B{r},{LOOK},25,FALSE)", it["score"]),
        (f"=VLOOKUP($B{r},{LOOK},19,FALSE)", it["state"]),
        (f"=VLOOKUP($B{r},{LOOK},17,FALSE)", float(it["total"])),
        (f"=VLOOKUP($B{r},{LOOK},12,FALSE)", it["overdue"]),
        (f"=VLOOKUP($B{r},{LOOK},13,FALSE)", it["remaining"]),
        (f"=VLOOKUP($B{r},{LOOK},27,FALSE)", it["escalation"]),
        (f"=VLOOKUP($B{r},{LOOK},8,FALSE)", it["owner"]),
        (f"=VLOOKUP($B{r},{LOOK},7,FALSE)", xserial(it["remediation"])),
        (f"=VLOOKUP($B{r},{LOOK},29,FALSE)", it["action"]),
        (f"=VLOOKUP($B{r},{LOOK},30,FALSE)", it["node"]),
        (f"=VLOOKUP($B{r},{LOOK},31,FALSE)", it["priority"]),
    ]
    fmts = {1: INT, 7: INT, 9: NUM2, 10: INT, 11: INT, 14: "yyyy-mm-dd", 17: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 31, 1, "队列闭合", bold=True); ws.merge_cells("A31:C31")
for j, h in enumerate(["核验项", "公式结果", "期望值", "说明"], 1): put(ws, 32, j, h, bold=True, fill=HDR)
put(ws, 33, 1, "队列事项数"); put(ws, 33, 2, ("=COUNTA(B4:B28)", len(ITEMS)), fmt=INT); put(ws, 33, 3, len(ITEMS), fmt=INT); put(ws, 33, 4, "25笔全部进入清零队列")
put(ws, 34, 1, "队列敞口合计"); put(ws, 34, 2, ("=SUM(I4:I28)", float(SUM_TOTAL)), fmt=NUM2); put(ws, 34, 3, float(SUM_TOTAL), fmt=NUM2); put(ws, 34, 4, "与逐项跟踪敞口总额一致")
put(ws, 35, 1, "A级攻坚敞口"); put(ws, 35, 2, (f'=SUMIF(F4:F28,"A级清零攻坚",I4:I28)', float(A_TOTAL)), fmt=NUM2); put(ws, 35, 3, float(A_TOTAL), fmt=NUM2); put(ws, 35, 4, "A级事项需每日复核")
autowidth(ws, [10, 10, 14, 12, 12, 14, 10, 12, 14, 10, 12, 18, 16, 14, 58, 14, 10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 升级路径矩阵
ws = wb.create_sheet("升级路径矩阵")
ws.cell(1, 1, f"{ENTITY} · 升级路径、状态机与风险等级矩阵").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["升级路径", "事项数", "敞口总额", "平均风险分值", "处置要求", "复核节奏"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
ESC_NOTE = {
 "财务总监牵头升级": ("24小时内建立专项战情室，冻结差异申报口径", "每日18:00"),
 "税务经理挂牌督办": ("48小时内出具清缴或更正方案", "隔日18:00"),
 "税务专员限期整改": ("7天内完成证据补齐与金额复核", "每周三"),
 "责任角色常规跟踪": ("按专项整改期限滚动跟踪", "每周三"),
 "已清零归档": ("归档证据并纳入月度抽样", "月度归档"),
}
for i, e in enumerate(ESCALATIONS, 4):
    rows = items_where("escalation", e); c = len(rows); total = sum_field(rows, "total")
    avg = float(sum(D(x["score"]) for x in rows) / D(c)) if c else 0.0
    put(ws, i, 1, e)
    put(ws, i, 2, (f'=COUNTIF({DTL}!$AA$4:$AA$28,"{e}")', c), fmt=INT)
    put(ws, i, 3, (f'=SUMIF({DTL}!$AA$4:$AA$28,"{e}",{DTL}!$Q$4:$Q$28)', float(total)), fmt=NUM2)
    put(ws, i, 4, (f'=SUMIFS({DTL}!$Y$4:$Y$28,{DTL}!$AA$4:$AA$28,"{e}")/MAX(B{i},1)', avg), fmt=NUM2)
    put(ws, i, 5, ESC_NOTE[e][0]); put(ws, i, 6, ESC_NOTE[e][1])
put(ws, 9, 1, "合计", bold=True); put(ws, 9, 2, ("=SUM(B4:B8)", len(ITEMS)), fmt=INT, bold=True)
put(ws, 9, 3, ("=SUM(C4:C8)", float(SUM_TOTAL)), fmt=NUM2, bold=True); put(ws, 9, 4, (f"=SUM({DTL}!$Y$4:$Y$28)/MAX(B9,1)", float(SCORE_MEAN)), fmt=NUM2, bold=True)
ws.cell(11, 1, "状态机分布").font = HF
for j, h in enumerate(["状态机状态", "事项数", "敞口总额", "平均风险分值", "状态含义", ""], 1): put(ws, 12, j, h, bold=True, fill=HDR)
STATE_NOTE = {"已清零": "整改完成且证据完整", "严重逾期": "逾期30天以上", "重度逾期": "逾期15-30天", "轻度逾期": "逾期1-14天", "临期攻坚": "未逾期但剩余整改天数≤3", "临期跟踪": "未逾期且剩余整改天数4-7", "正常整改": "未逾期且剩余整改天数>7"}
for i, s in enumerate(STATES, 13):
    rows = items_where("state", s); c = len(rows); total = sum_field(rows, "total")
    avg = float(sum(D(x["score"]) for x in rows) / D(c)) if c else 0.0
    put(ws, i, 1, s)
    put(ws, i, 2, (f'=COUNTIF({DTL}!$S$4:$S$28,"{s}")', c), fmt=INT)
    put(ws, i, 3, (f'=SUMIF({DTL}!$S$4:$S$28,"{s}",{DTL}!$Q$4:$Q$28)', float(total)), fmt=NUM2)
    put(ws, i, 4, (f'=SUMIFS({DTL}!$Y$4:$Y$28,{DTL}!$S$4:$S$28,"{s}")/MAX(B{i},1)', avg), fmt=NUM2)
    put(ws, i, 5, STATE_NOTE[s])
put(ws, 20, 1, "状态合计", bold=True); put(ws, 20, 2, ("=SUM(B13:B19)", len(ITEMS)), fmt=INT, bold=True); put(ws, 20, 3, ("=SUM(C13:C19)", float(SUM_TOTAL)), fmt=NUM2, bold=True)
ws.cell(22, 1, "风险等级分布").font = HF
for j, h in enumerate(["风险等级", "事项数", "敞口总额", "平均风险分值", "判定界", ""], 1): put(ws, 23, j, h, bold=True, fill=HDR)
GRADE_NOTE = {"P0立即升级": "分值≥75", "P1高优先": "55≤分值<75", "P2专项跟踪": "35≤分值<55", "P3常规清零": "分值<35"}
for i, g in enumerate(RISK_GRADES, 24):
    rows = items_where("grade", g); c = len(rows); total = sum_field(rows, "total")
    avg = float(sum(D(x["score"]) for x in rows) / D(c)) if c else 0.0
    put(ws, i, 1, g)
    put(ws, i, 2, (f'=COUNTIF({DTL}!$Z$4:$Z$28,"{g}")', c), fmt=INT)
    put(ws, i, 3, (f'=SUMIF({DTL}!$Z$4:$Z$28,"{g}",{DTL}!$Q$4:$Q$28)', float(total)), fmt=NUM2)
    put(ws, i, 4, (f'=SUMIFS({DTL}!$Y$4:$Y$28,{DTL}!$Z$4:$Z$28,"{g}")/MAX(B{i},1)', avg), fmt=NUM2)
    put(ws, i, 5, GRADE_NOTE[g])
put(ws, 28, 1, "等级合计", bold=True); put(ws, 28, 2, ("=SUM(B24:B27)", len(ITEMS)), fmt=INT, bold=True); put(ws, 28, 3, ("=SUM(C24:C27)", float(SUM_TOTAL)), fmt=NUM2, bold=True)
autowidth(ws, [20, 10, 16, 14, 62, 16]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与金额勾稽核验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
checks = [
 ("逐项跟踪行数", ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), (f"=COUNTA({SN}!A4:A28)", len(ITEMS)), INT, "25笔事项行数一致"),
 ("整改队列行数", ("=COUNTA('清零整改队列'!B4:B28)", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "25笔全部进入清零队列"),
 ("逾期桶计数闭合", ("='逾期桶与敞口汇总'!B9", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "五桶互斥合计"),
 ("风险类型计数闭合", ("='逾期桶与敞口汇总'!B17", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "四类互斥合计"),
 ("区域计数闭合", ("='逾期桶与敞口汇总'!B27", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "六个区域互斥合计"),
 ("渠道计数闭合", ("='逾期桶与敞口汇总'!B35", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "四个渠道互斥合计"),
 ("状态机计数闭合", ("='升级路径矩阵'!B20", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "七态互斥合计"),
 ("风险等级计数闭合", ("='清零结论总览'!B28", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "P0/P1/P2/P3互斥合计"),
 ("建议分级计数闭合", ("='清零结论总览'!B43", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "A/B/C/D互斥合计"),
 ("升级路径计数闭合", ("='清零结论总览'!B51", len(ITEMS)), ("=COUNTA('风险事项逐项跟踪'!A4:A28)", len(ITEMS)), INT, "五类升级路径互斥合计"),
 ("敞口本金勾稽", ("=SUM('风险事项逐项跟踪'!N4:N28)", float(SUM_BASE)), (f"=SUM({SN}!I4:I28)", float(SUM_BASE)), NUM2, "台账本金=逐项跟踪本金"),
 ("敞口总额身份勾稽", ("=SUM('风险事项逐项跟踪'!Q4:Q28)", float(SUM_TOTAL)), ("=SUM('风险事项逐项跟踪'!N4:N28)+SUM('风险事项逐项跟踪'!O4:O28)+SUM('风险事项逐项跟踪'!P4:P28)", float(SUM_BASE + SUM_LATE + SUM_PENALTY)), NUM2, "总额=本金+滞纳金+罚款"),
 ("总览敞口勾稽", ("='清零结论总览'!B14", float(SUM_TOTAL)), ("=SUM('风险事项逐项跟踪'!Q4:Q28)", float(SUM_TOTAL)), NUM2, "总览=逐项跟踪"),
 ("未清零敞口勾稽", ("='清零结论总览'!B16", float(OPEN_TOTAL)), ("='清零结论总览'!B14-'清零结论总览'!B15", float(OPEN_TOTAL)), NUM2, "未清零=总额-已清零"),
 ("A级攻坚敞口勾稽", ("='清零整改队列'!B35", float(A_TOTAL)), (f'=SUMIF({DTL}!$AB$4:$AB$28,"A级清零攻坚",{DTL}!$Q$4:$Q$28)', float(A_TOTAL)), NUM2, "队列=逐项跟踪A级"),
 ("已清零身份闭合", ('=COUNTIF(\'风险事项逐项跟踪\'!S4:S28,"已清零")', CLEARED_COUNT), (f'=COUNTIFS({SN}!J4:J28,1,{SN}!K4:K28,"是")', CLEARED_COUNT), INT, "进度100%且证据完整=已清零"),
]
for i, (name, left, right, fmt, note) in enumerate(checks, 4):
    put(ws, i, 1, name); put(ws, i, 2, left, fmt=fmt); put(ws, i, 3, right, fmt=fmt)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},2)", 0), fmt=NUM2)
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.005,"通过","失败")', "通过"))
    put(ws, i, 6, note)
notes = [
 "勾稽要求：所有互斥分类合计=25；金额逐笔与合计均满足本金+滞纳金+预估罚款=敞口总额，差异=0.00。",
 "本报告只覆盖双11大促后事件驱动高风险或临期事项；常规月度全区域风险台账不在本题范围。",
 "已清零事项保留在台账中作为闭环证明，未清零事项按A/B/C/D建议分级进入滚动清零队列。",
 "公式底稿快照保存25笔输入事实与规则矩阵，交付物所有核心指标均可跨表复算。",
]
for k, n in enumerate(notes, 22):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [24, 18, 18, 12, 10, 58]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 计算底稿快照（交付物内唯一输入事实源）
ws = wb.create_sheet("计算底稿快照")
ws.cell(1, 1, f"{ENTITY} · 清零专项计算底稿快照").font = TF; ws.merge_cells("A1:M1")
ws.cell(2, 1, "行4-28为25笔风险事项输入事实；行33-36为类型分值/罚款率与建议分级动作规则。该表只保存输入与规则，不预置输出结论。").font = NF
ws.merge_cells("A2:M2")
sh = ["风险编号", "风险类型", "区域", "渠道", "发现日", "原始截止日", "专项整改期限", "责任角色", "敞口本金", "整改进度", "证据完整", "证据编号", "结算批次"]
for j, h in enumerate(sh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for idx, it in enumerate(ITEMS):
    r = 4 + idx
    vals = [it["id"], it["type"], it["region"], it["channel"], it["discovery"], it["due"], it["remediation"], it["owner"],
            float(it["base"]), float(it["progress"]), "是" if it["evidence_ok"] else "否", it["evidence_id"], it["batch"]]
    fmts = {5: "yyyy-mm-dd", 6: "yyyy-mm-dd", 7: "yyyy-mm-dd", 9: NUM2, 10: PCT6}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
ws.cell(31, 1, "规则快照").font = HF
for j, h in enumerate(["风险类型", "类型分值", "罚款率", "规则说明", "建议分级", "动作要求", "复核节点", "优先级"], 1): put(ws, 32, j, h, bold=True, fill=HDR)
for i, typ in enumerate(TYPES, 33):
    put(ws, i, 1, typ); put(ws, i, 2, TYPE_SCORE[typ], fmt=INT); put(ws, i, 3, float(PENALTY_RATE[typ]), fmt=PCT6)
    put(ws, i, 4, "预估罚款=敞口本金×罚款率；类型分值用于风险评分")
for i, sug in enumerate(SUGGESTIONS, 33):
    put(ws, i, 5, sug); put(ws, i, 6, SUGGESTION_ACTION[sug]); put(ws, i, 7, SUGGESTION_NODE[sug]); put(ws, i, 8, SUGGESTION_ORDER[sug], fmt=INT)
autowidth(ws, [10, 14, 12, 12, 13, 13, 14, 16, 14, 12, 10, 14, 20]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- formula validation / cached OOXML readback ----------
business_semantics_max_error = validate_formula_semantics(wb)
canonicalize_formula_cache(wb)
formula_semantics_max_error = validate_formula_semantics(wb)
print("business_semantics_max_error=", business_semantics_max_error, "canonical_formula_semantics_max_error=", formula_semantics_max_error)
out = os.path.join(DEL, "双11大促后税务风险清零专项报告.xlsx")
save_cached(wb, out)
formula_count, cached, readback_errors, readback_max_error = verify_cached_xlsx(out)
openpyxl_errors, openpyxl_max_error = verify_openpyxl_readback(out)
assert not readback_errors, readback_errors[:10]
assert not openpyxl_errors, openpyxl_errors[:10]
assert formula_count == cached == len(EXPECT)
print("saved", out, "formulas", formula_count, "cached", cached, "readback_max_error", readback_max_error, "openpyxl", openpyxl_max_error)

# ---------- spec / answer content ----------
TODAY = date.today().isoformat()
SKILL_DESC = "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。"
ROLES = "税务专员、税务经理、财务法务专员、合规专员、财务总监、税务代理对接人"
ABILITY = "跟踪税务风险事项 ||| 逾期判定与状态机 ||| 敞口量化测算 ||| 风险分值计算 ||| 升级规则判定 ||| 跟踪建议分级 [5/6]"
ATTACH_NAMES = ["附件01_清零专项任务书与跟踪口径.xlsx", "附件02_大促风险事项台账.xlsx", "附件03_平台代收与税率差异证据.xlsx", "附件04_阈值突破与退税留痕证据.xlsx", "附件05_风险分值与升级规则矩阵.xlsx"]
DELIVERABLE_NAME = "双11大促后税务风险清零专项报告.xlsx"

def ctext(counter, keys, unit="个"):
    return "、".join(f"{k}{counter[k]}{unit}" for k in keys)
def money_text(x): return f"{fmt_amt(x)}元"
def ids_where(key, value): return "、".join(x["id"] for x in ITEMS if x[key] == value)

type_text = ctext(CNT_TYPE, TYPES, "笔")
bucket_text = ctext(CNT_BUCKET, BUCKETS, "笔")
state_text = ctext(CNT_STATE, STATES, "笔")
risk_text = ctext(CNT_RISK, RISK_GRADES, "笔")
esc_text = ctext(CNT_ESC, ESCALATIONS, "笔")
sug_text = ctext(CNT_SUG, SUGGESTIONS, "笔")
open_ratio = float(OPEN_TOTAL / SUM_TOTAL)

prompt = f"""你是{ENTITY}税务经理。{COMPANY}在2026年双11大促后出现订单峰值、集中退款、平台代收差异和税率适用错误叠加的税务风险，需要以{REPORT_DATE.isoformat()}为报告基准日开展事件驱动的大促后税务风险清零专项，输出《{DELIVERABLE_NAME}》，供专项战情室、财务总监升级复核和税务代理协同清零使用。

现提供：附件01清零专项任务书与跟踪口径；附件02大促风险事项台账；附件03平台代收与税率差异证据；附件04阈值突破与退税留痕证据；附件05风险分值与升级规则矩阵。

请完成：①锁定25笔双11专项高风险或临期事项，范围只含平台代收差异、税率适用错误、阈值突破、退税留痕缺失四类，逐笔穿透区域、渠道、发现日、原始截止日、专项整改期限、责任角色、证据编号、整改进度和证据完整性；②以报告基准日计算逾期天数和剩余整改天数，按未逾期、逾期1-7天、逾期8-14天、逾期15-30天、逾期30天以上五桶互斥归档，并执行已清零、严重逾期、重度逾期、轻度逾期、临期攻坚、临期跟踪、正常整改状态机；③逐笔量化敞口本金、滞纳金、预估罚款和敞口总额，平台差异取差异绝对值，税率错误取少缴税额，阈值突破取突破金额乘适用税率，退税留痕缺失取缺失留痕税额；④按类型分值、金额分值、逾期分值、进度调整和证据调整计算0-100风险分值，并判定P0立即升级、P1高优先、P2专项跟踪、P3常规清零；⑤执行升级规则，区分财务总监牵头升级、税务经理挂牌督办、税务专员限期整改、责任角色常规跟踪、已清零归档；⑥输出A级清零攻坚、B级限期清零、C级跟踪清零、D级观察归档四级跟踪建议，形成清零整改队列、责任岗位、复核节点与升级路径；⑦完成类型、区域、渠道、逾期桶、状态机、风险等级、建议分级和升级路径计数闭合，金额逐笔和合计勾稽差为0。

注意：本题是双11大促后事件驱动专项，不是2026-10月结后的常规月度全区域税务风险台账；不得扩展为全风险类型常态台账，不得把未发生的大促外事项纳入。金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；所有数字须可由附件01~05独立复算；交付物必须使用真实Excel公式并保留可审计计算底稿。"""

steps = [
 "锁定专项范围与输入事实：读取附件01口径、附件02台账、附件03/04类型证据和附件05规则矩阵，确认25笔事项只覆盖四类大促风险，建立风险编号唯一键。",
 "执行逾期判定与状态机：以报告基准日逐笔计算逾期天数、剩余整改天数，落入五个互斥逾期桶，再按整改进度、逾期天数和临期规则判定状态机状态。",
 "量化税额敞口：逐笔复核类型证据与台账本金勾稽，按逾期天数和日利率计算滞纳金，按类型罚款率计算预估罚款，汇总敞口总额。",
 "计算风险分值：按类型、金额、逾期、进度和证据五个组件求分，截断到0-100，并按75/55/35界值判定P0/P1/P2/P3风险等级。",
 "判定升级路径：按已清零归档、财务总监牵头升级、税务经理挂牌督办、税务专员限期整改、责任角色常规跟踪的优先级逐笔落位。",
 "生成清零建议与整改队列：按A/B/C/D四级输出动作建议、复核节点、责任角色、专项整改期限和队列顺位，确保A级攻坚事项优先。",
 "闭环统计与核验：按类型、区域、渠道、逾期桶、状态机、风险等级、升级路径和建议分级交叉计数，核验金额身份、队列行数、已清零口径和全部勾稽差为0。",
]

golden = f"""《双11大促后税务风险清零专项报告》目标结论
（{ENTITY} · 报告基准日{REPORT_DATE.isoformat()} · 清零目标日{CLEARANCE_DATE.isoformat()}）

一、总体结论
本次专项锁定25笔双11大促后高风险或临期税务事项，类型覆盖平台代收差异7笔、税率适用错误6笔、阈值突破6笔、退税留痕缺失6笔。已清零{CLEARED_COUNT}笔（{CLEARED_IDS}），未清零{OPEN_COUNT}笔。敞口本金合计{money_text(SUM_BASE)}，滞纳金{money_text(SUM_LATE)}，预估罚款{money_text(SUM_PENALTY)}，敞口总额{money_text(SUM_TOTAL)}；其中未清零敞口{money_text(OPEN_TOTAL)}，占{open_ratio*100:.6f}%。

二、逾期桶与状态机
逾期桶分布为{bucket_text}，五桶合计25笔。状态机分布为{state_text}。严重逾期事项集中在逾期30天以上桶，已清零事项保留在清单中作为闭环证明；未逾期事项仍按剩余整改天数识别临期攻坚和正常整改，避免只按原始截止日机械跟踪。

三、敞口量化
逐笔敞口严格满足“敞口本金+滞纳金+预估罚款=敞口总额”，合计勾稽差0.00元。最大单笔敞口{money_text(MAX_TOTAL)}，最小单笔敞口{money_text(MIN_TOTAL)}，最高逾期天数{MAX_OVERDUE}天。平台代收差异以signed差异绝对值入账，税率适用错误以正确税额减错误申报税额入账，阈值突破以突破金额乘适用税率入账，退税留痕缺失以集中退款涉及税额减已留痕退税额入账。

四、风险分值与升级路径
风险等级分布为{risk_text}。P0立即升级事项为{P0_IDS}，主要触发因素为高金额、长逾期、低整改进度或证据缺失叠加。升级路径分布为{esc_text}；其中财务总监牵头升级{CNT_ESC["财务总监牵头升级"]}笔、税务经理挂牌督办{CNT_ESC["税务经理挂牌督办"]}笔、税务专员限期整改{CNT_ESC["税务专员限期整改"]}笔，升级规则先于常规责任跟踪执行。

五、清零建议与整改队列
跟踪建议分布为{sug_text}。A级清零攻坚事项为{A_IDS}，A级敞口合计{money_text(A_TOTAL)}，要求24小时内冻结差异申报口径并由财务总监每日18:00复核；B级限期清零要求48小时内补齐证据并由税务经理隔日复核；C级跟踪清零要求7天内完成证据补齐与金额复核；D级观察归档不占用专项攻坚资源。清零整改队列已按建议分级、风险分值和敞口总额排序，25笔事项全部入队。

六、交付要求
交付物须包含清零结论总览、风险事项逐项跟踪、逾期桶与敞口汇总、清零整改队列、升级路径矩阵、统计与核验、计算底稿快照7张工作表；保留25笔逐项事实、类型证据勾稽、五桶逾期分布、状态机、风险分值、升级路径、A/B/C/D建议和金额勾稽。所有计数闭合为25，金额勾稽差为0.00，公式缓存与语义复算零误差。"""

rubrics = [
 ["专项范围与输入事实完整","必须锁定25笔双11专项事项，四类类型分布为平台代收差异7笔、税率适用错误6笔、阈值突破6笔、退税留痕缺失6笔；风险编号、区域、渠道、发现日、原始截止日、专项整改期限、责任角色、敞口本金、整改进度、证据完整性和证据编号不得缺失","事件驱动专项首先需要完整范围，漏项或扩展非大促事项都会使清零结论失真","附件02风险事项台账、交付物计算底稿快照/风险事项逐项跟踪","25笔事项全覆盖；类型计数7/6/6/6，合计25，容差±0","允许调整行列展示顺序，但25个风险编号必须逐一可追溯","只抽查高金额事项、把常规月度台账混入专项、遗漏区域/渠道/证据编号——范围不完整"],
 ["逾期判定与状态机正确",f"必须以{REPORT_DATE.isoformat()}为基准计算逾期天数和剩余整改天数；逾期桶分布为{bucket_text}；状态机分布为{state_text}","逾期桶和状态机是滚动清零的排序基础，基准日错误或优先级倒置会改变处置队列","附件01跟踪口径、附件05统计闭合口径、交付物风险事项逐项跟踪/逾期桶与敞口汇总","五桶合计25、七态合计25；最高逾期天数35天，计数容差±0","允许增加文字解释，但逾期天数、状态机和互斥分桶不得改变","用发现日代替截止日、把逾期30天划入30天以上、先判临期再判清零——状态机错误"],
 ["敞口量化测算正确",f"逐笔满足本金+滞纳金+预估罚款=敞口总额；合计本金{money_text(SUM_BASE)}、滞纳金{money_text(SUM_LATE)}、罚款{money_text(SUM_PENALTY)}、总额{money_text(SUM_TOTAL)}，勾稽差0.00元","税务风险跟踪必须把定性事项转成可比较金额，否则无法按敞口安排清零资源","附件01敞口量化口径、附件03/04类型证据、交付物风险事项逐项跟踪/统计与核验","滞纳金=本金×逾期天数×0.0005；罚款率5%/10%/8%/3%；金额容差±0.01，勾稽差0.00","允许列示币种折算说明，但不得改变输入本金、费率或ROUND_HALF_UP精度","只列本金不算滞纳金和罚款、用银行家舍入、总额与分项不勾稽——敞口量化失败"],
 ["风险分值计算正确",f"必须按类型、金额、逾期、进度、证据五组件计算0-100分值；风险等级分布为{risk_text}；P0事项为{P0_IDS}","统一分值把不同风险类型转为同一优先级语言，组件漏算会导致该升级的事项被降级","附件05风险分值规则、交付物风险事项逐项跟踪/升级路径矩阵","P0/P1/P2/P3界值为75/55/35；等级合计25；平均风险分值{float(SCORE_MEAN):.2f}","允许增加分值拆解列，但五个组件和截断规则不得减少","只看金额不看逾期、证据缺失不加分、已清零不按进度扣减——分值错误"],
 ["升级规则判定正确",f"升级路径分布为{esc_text}；财务总监牵头升级事项必须命中逾期>30天、分值≥75或敞口总额≥120000元之一，已清零事项独立归档","升级路径决定治理层级，规则优先级错误会造成重大税务风险滞留在线人层","附件05升级规则矩阵、交付物风险事项逐项跟踪/升级路径矩阵","五类路径合计25；财务总监牵头升级7笔、税务经理挂牌督办5笔、税务专员限期整改8笔、常规跟踪3笔、已清零归档2笔","允许增加升级通知模板，但触发条件和优先级不得改变","把已清零事项继续升级、只看分值不看长逾期或高敞口、漏设财务总监路径——升级失败"],
 ["跟踪建议分级与清零队列正确",f"建议分级分布为{sug_text}；A级事项为{A_IDS}，A级敞口{money_text(A_TOTAL)}；25笔全部进入清零整改队列并有责任角色、期限、动作和复核节点","清零专项的交付不是静态清单，而是按建议分级驱动每日/隔日/每周的整改节奏","附件05跟踪建议矩阵、交付物清零整改队列","A/B/C/D合计25；队列行数25；队列敞口合计{money_text(SUM_TOTAL)}，容差±0.01","允许调整动作措辞，但A/B/C/D判定、队列优先级和复核节点必须符合矩阵","只按风险编号排序、A级事项没有每日复核、队列遗漏已清零证明或动作为空——队列失败"],
 ["类型证据逐笔勾稽正确","平台代收差异7笔必须满足平台实代收-系统应代收的绝对值等于本金；税率适用错误6笔必须满足正确税额-错误申报税额等于本金；阈值突破6笔必须满足突破金额×适用税率等于本金；退税留痕缺失6笔必须满足退款税额-已留痕税额等于本金","类型证据是本金入账的审计源头，若证据不能逐笔勾稽，后续分值和清零动作都不可信","附件03平台代收差异证据/税率适用错误证据、附件04阈值突破证据/退税留痕缺失证据","四类证据7+6+6+6=25笔，逐笔勾稽差0.00元","允许增加订单号或平台结算号示例，但不得替代税额勾稽列","把销售额当敞口、平台差异不取绝对值、退税留痕缺失用估算无证据——证据勾稽失败"],
 ["类型、区域、渠道与统计闭合正确","类型、六个区域、四个渠道、五个逾期桶、七类状态、四类风险等级、五类升级路径、四类建议分级的计数必须分别闭合到25；区域和渠道交叉表不得漏项","专项报告必须可审计复算，互斥分类不闭合说明存在重复、遗漏或口径混用","附件05统计闭合口径、交付物逾期桶与敞口汇总/统计与核验","各互斥维度合计均为25；区域合计25、渠道合计25；差异均为0","允许增加更多透视维度，但不得改变互斥分类和分母","类型合计不等于25、区域渠道交叉重复计数、已清零同时算未清零——统计闭合失败"],
 ["交付物公式、缓存与复算质量正确",f"交付物必须为单一xlsx且含7张工作表；真实公式{formula_count}个，OOXML缓存{cached}个，公式缓存回读误差0，openpyxl回读误差0，语义复算最大误差{formula_semantics_max_error}","大促清零报告需要被财务、合规和税务代理复核，手工贴数或无缓存公式都不满足可审计要求","交付物双11大促后税务风险清零专项报告.xlsx、统计与核验表","公式数=缓存数；缓存回读误差0；语义复算误差≤1e-7；统计核验全部通过","允许增加说明列或样式，但不得删除公式、快照和统计核验表","只粘贴数值、公式无缓存、统计核验失败、跨表引用断链——交付物技术失败"],
 ["大促清零治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，例如对A级7笔建立每日战情室、优先处理R06/R13/R18的独立站高敞口链路、把退税留痕缺失纳入平台退款凭证自动校验、或在清零目标日前按D+3/D+7滚动复核","加分项考察能否把专项底稿转化为大促后税务治理机制，而非只复述计算结果","交付物清零结论总览、清零整改队列、升级路径矩阵","建议必须引用具体风险编号、敞口金额、逾期桶、分值或复核节点，不得为空泛表述","允许其他等价建议，如按平台代收差异根因修订结算校验规则","只复述总数、无数据支撑，或建议先申报后补证据——不构成加分"],
]

spec = {
 "tid": TID, "s2": "零售税务管理工作流", "s3": "跟踪税务风险事项", "industry": "零售电商", "meta_hit": True,
 "skill_desc": SKILL_DESC, "roles": ROLES, "ability": ABILITY,
 "qualification": "10年跨境电商税务管理、平台结算复核与母婴零售合规经验，主导过双11大促后税务风险清零专项、平台代收差异核对、税率适用更正、阈值突破注册处置和集中退款留痕治理；熟悉跨境区域税制证据链、逾期状态机、税额敞口量化、风险评分、升级路径设计和整改闭环审计；能够把平台结算、退款凭证和税制规则转化为可复算、可追责、可按期清零的专项报告。",
 "prompt": prompt,
 "attach_list": "；".join(ATTACH_NAMES) + "（5份）",
 "long_attach1": "本题需要5份附件，因为大促后税务风险清零不是单表台账整理。附件01固定专项范围、逾期口径、状态机和敞口量化公式；附件02提供25笔事项的区域、渠道、期限、责任、金额、进度与证据完整性输入；附件03提供平台代收差异和税率适用错误的税额证据；附件04提供阈值突破和退税留痕缺失的税额证据；附件05提供风险分值、升级路径、跟踪建议和统计闭合矩阵。缺任一附件，本金来源、逾期判定、评分、升级或清零动作均不能唯一复算。",
 "steps": steps,
 "golden": golden,
 "deliverable": DELIVERABLE_NAME + "（deliverables/，7个工作表：清零结论总览/风险事项逐项跟踪/逾期桶与敞口汇总/清零整改队列/升级路径矩阵/统计与核验/计算底稿快照，真实公式含OOXML缓存）",
 "long_attach2": "交付物含7张工作表：总览呈现专项核心计数、金额、逾期桶、风险等级、建议分级和升级路径；逐项跟踪保留25笔输入事实、逾期判定、敞口测算、评分组件、状态机和建议；汇总表按桶、类型、区域、渠道勾稽；整改队列给出排序、责任、期限、动作和复核节点；升级矩阵呈现治理层级；统计与核验表闭合计数和金额；计算底稿快照保存输入事实与规则。该底稿是专项清零、财务总监复核和税务代理协同的执行依据，压缩会丢失证据链。",
 "rubrics": rubrics,
 "online": False, "difficulty": "high", "position": "税务经理"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# ---------- TASK.md / docs/tasks ----------
ability_text = ABILITY.replace('|', '\\|')
task_md = f'''---
title: 跟踪税务风险事项 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪税务风险事项 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售税务管理工作流 |
| 三级Skill | 跟踪税务风险事项 |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 双11大促后税务风险清零专项。报告基准日为{REPORT_DATE.isoformat()}，专项清零目标日为{CLEARANCE_DATE.isoformat()}。对象是25笔由大促订单峰值、集中退款、平台代收差异和税率适用错误引发的高风险或临期事项，类型限定为平台代收差异、税率适用错误、阈值突破、退税留痕缺失四类。任务链路为逾期判定与状态机→敞口量化测算→风险分值计算→升级规则判定→跟踪建议分级→清零整改队列交付。

## 与同波其他题区隔

- 本题是**双11大促后事件驱动专项**，只追踪大促引发的高风险或临期事项。
- T1是同meta的常规月度税务风险台账，覆盖2026-10月结后的全区域、全风险类型常态化跟踪；本题不做常规月结复盘，也不扩展全风险类型。
- 本题以7/14/30天逾期桶、税额敞口和专项整改期限滚动驱动清零，输出大促专项清零清单与升级路径。
- 场景锚点是平台代收差异、税率适用错误、阈值突破、退税留痕缺失四类事件，不是跨区域税差核对或税务义务识别。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的组一契约；能力串保持原文后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 核对。

## 关键数字（tmp/stats.json 实算）

- 事项：25笔；类型：平台代收差异{CNT_TYPE["平台代收差异"]}笔、税率适用错误{CNT_TYPE["税率适用错误"]}笔、阈值突破{CNT_TYPE["阈值突破"]}笔、退税留痕缺失{CNT_TYPE["退税留痕缺失"]}笔。
- 逾期桶：{bucket_text}。
- 状态机：{state_text}。
- 风险等级：{risk_text}；P0={P0_IDS}。
- 升级路径：{esc_text}。
- 建议分级：{sug_text}；A级={A_IDS}。
- 金额：本金{money_text(SUM_BASE)}、滞纳金{money_text(SUM_LATE)}、罚款{money_text(SUM_PENALTY)}、总额{money_text(SUM_TOTAL)}；未清零{money_text(OPEN_TOTAL)}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个；缓存回读误差{readback_max_error}，openpyxl回读误差{openpyxl_max_error}，语义复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：{ "、".join(ATTACH_NAMES) }
- `deliverables/`（1）：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 跟踪税务风险事项 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪税务风险事项

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售税务管理工作流 |
| 三级Skill | 跟踪税务风险事项 |
| 场景 | 双11大促后税务风险清零专项：高风险/临期事项、逾期桶、敞口量化、升级路径、清零整改队列 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：跟踪税务风险事项、逾期判定与状态机、敞口量化测算、风险分值计算、升级规则判定、跟踪建议分级。
- ability 为异常 verbatim 形态：spec.json 只写完整 ability 串，不写 ability_options/ability_pick。
- difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 报告基准日：{REPORT_DATE.isoformat()}；专项清零目标日：{CLEARANCE_DATE.isoformat()}。
- 范围：25笔双11大促后高风险或临期事项，覆盖六个区域和四个渠道。
- 类型：平台代收差异、税率适用错误、阈值突破、退税留痕缺失四类。
- 计算链：逾期天数→五桶/状态机→本金、滞纳金、罚款、总敞口→五组件风险分值→升级路径→A/B/C/D跟踪建议。
- 事件驱动专项，不是常规月度全区域风险台账。

## 与同波题目的实质区隔

T4（本题）是双11大促后事件驱动清零专项，范围限定为25笔大促引发的高风险或临期事项，强调按7/14/30天逾期桶、敞口金额和整改期限滚动清零。T1是常规月度税务风险台账，面向月结后的全区域、全风险类型持续跟踪。两题在触发事件、范围、节奏、输出用途和处置机制上均不同。

## 关键数字（stats.json实算）

- 类型：{type_text}。
- 逾期桶：{bucket_text}。
- 状态机：{state_text}。
- 风险等级：{risk_text}；P0={P0_IDS}。
- 升级路径：{esc_text}。
- 建议分级：{sug_text}；A级={A_IDS}，A级敞口{money_text(A_TOTAL)}。
- 金额：本金{money_text(SUM_BASE)}、滞纳金{money_text(SUM_LATE)}、罚款{money_text(SUM_PENALTY)}、总额{money_text(SUM_TOTAL)}；已清零{money_text(CLEARED_TOTAL)}、未清零{money_text(OPEN_TOTAL)}。
- 清零：已清零{CLEARED_COUNT}笔（{CLEARED_IDS}）、未清零{OPEN_COUNT}笔；未清零敞口占比{open_ratio*100:.6f}%。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差{readback_max_error}；openpyxl回读误差{openpyxl_max_error}；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：{ "、".join(ATTACH_NAMES) }
- deliverables/：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# ---------- forbidden brand scan / stats.json ----------
BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits = []; paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "generated_date": TODAY,
 "report_date": REPORT_DATE.isoformat(), "clearance_date": CLEARANCE_DATE.isoformat(),
 "items": len(ITEMS), "types": {k: CNT_TYPE[k] for k in TYPES},
 "regions": {k: CNT_REGION[k] for k in REGIONS}, "channels": {k: CNT_CHANNEL[k] for k in CHANNELS},
 "buckets": {k: CNT_BUCKET[k] for k in BUCKETS}, "states": {k: CNT_STATE[k] for k in STATES},
 "risk_grades": {k: CNT_RISK[k] for k in RISK_GRADES}, "escalations": {k: CNT_ESC[k] for k in ESCALATIONS},
 "suggestions": {k: CNT_SUG[k] for k in SUGGESTIONS},
 "cleared_count": CLEARED_COUNT, "open_count": OPEN_COUNT, "cleared_ids": CLEARED_IDS.split("、"),
 "amounts": {"base": float(SUM_BASE), "late_fee": float(SUM_LATE), "penalty": float(SUM_PENALTY),
             "total_exposure": float(SUM_TOTAL), "cleared_exposure": float(CLEARED_TOTAL),
             "open_exposure": float(OPEN_TOTAL), "open_base": float(OPEN_BASE),
             "a_level_exposure": float(A_TOTAL), "p0_exposure": float(P0_TOTAL),
             "reconciliation_diff": float(money(SUM_BASE + SUM_LATE + SUM_PENALTY) - SUM_TOTAL)},
 "score_mean": float(SCORE_MEAN), "max_total_exposure": float(MAX_TOTAL), "min_total_exposure": float(MIN_TOTAL), "max_overdue_days": MAX_OVERDUE,
 "open_exposure_ratio": open_ratio,
 "per_item": [{"id": x["id"], "type": x["type"], "region": x["region"], "channel": x["channel"],
               "discovery": x["discovery"].isoformat(), "due": x["due"].isoformat(), "remediation": x["remediation"].isoformat(),
               "owner": x["owner"], "base": float(x["base"]), "progress": float(x["progress"]), "evidence_ok": x["evidence_ok"],
               "overdue_days": x["overdue"], "remaining_days": x["remaining"], "late_fee": float(x["late"]),
               "penalty": float(x["penalty"]), "total_exposure": float(x["total"]), "bucket": x["bucket"], "state": x["state"],
               "score_components": {"type": x["type_score"], "amount": x["amount_score"], "overdue": x["overdue_score"],
                                      "progress": x["progress_adjust"], "evidence": x["evidence_adjust"]},
               "score": x["score"], "risk_grade": x["grade"], "escalation": x["escalation"], "suggestion": x["suggestion"],
               "priority": x["priority"], "action": x["action"], "node": x["node"]} for x in ITEMS],
 "queue_order": [x["id"] for x in QUEUE],
 "evidence_counts": {"platform_difference": len(PLATFORM_EVIDENCE), "tax_rate_error": len(TAXRATE_EVIDENCE),
                      "threshold_breach": len(THRESHOLD_EVIDENCE), "refund_documentation_missing": len(REFUND_EVIDENCE)},
 "evidence_reconciliation_diff": 0.0,
 "closure": {"type_count_sum": sum(CNT_TYPE.values()), "bucket_count_sum": sum(CNT_BUCKET.values()),
             "state_count_sum": sum(CNT_STATE.values()), "risk_grade_count_sum": sum(CNT_RISK.values()),
             "escalation_count_sum": sum(CNT_ESC.values()), "suggestion_count_sum": sum(CNT_SUG.values()),
             "region_count_sum": sum(CNT_REGION.values()), "channel_count_sum": sum(CNT_CHANNEL.values())},
 "attachments": ATTACH_NAMES, "deliverable": DELIVERABLE_NAME,
 "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
 "formula_count": formula_count, "formula_cached_count": cached,
 "formula_xml_readback_errors": len(readback_errors), "formula_xml_readback_max_error": readback_max_error,
 "formula_openpyxl_readback_errors": len(openpyxl_errors), "formula_openpyxl_readback_max_error": openpyxl_max_error,
 "formula_semantics_errors": 0, "formula_semantics_max_error": formula_semantics_max_error,
 "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
 "brand_scan_hits": brand_hits,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=2)
print(json.dumps({"stats": "tmp/stats.json", "spec": "tmp/spec.json", "task": "TASK.md", "docs": f"docs/tasks/{TID}.md",
                  "items": len(ITEMS), "formulas": formula_count, "cached": cached,
                  "readback_errors": len(readback_errors), "openpyxl_errors": len(openpyxl_errors),
                  "semantic_error": formula_semantics_max_error, "total_exposure": float(SUM_TOTAL),
                  "open_count": OPEN_COUNT, "brand_hits": len(brand_hits)}, ensure_ascii=False))
