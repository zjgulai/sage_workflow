#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037502481518390 库存调拨审批答案包生成器。"""
import json, math, os, re, zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TID = "7709037502481518390"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
TODAY = date(2026, 12, 4)
SUBMIT_DATE = TODAY
FORM_NO = "BB-TR-20261204-01"
A1 = "附件01_调拨审批任务书与口径规则.xlsx"
A2 = "附件02_调拨需求缺口台账.xlsx"
A3 = "附件03_调出仓库存批次台账.xlsx"
A4 = "附件04_状态效期箱规与线路约束.xlsx"
A5 = "附件05_审批分级时效与单证规则.xlsx"
DNAME = "库存调拨审批单.xlsx"
for p in (ATT, DEL, HERE):
    os.makedirs(p, exist_ok=True)

def D(y, m, dd):
    return date(y, m, dd)

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def q2(value):
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

def money(value):
    return float(q2(value))

def ser(value):
    return float(to_excel(value))

def pct6(value):
    return float(value)

# ---------- 输入主数据 ----------
WAREHOUSES = [
    dict(warehouse_id="WH-SH", warehouse_name="上海青浦中心仓", region="华东", warehouse_type="中心仓", active=1, address="上海市青浦区母婴产业园8号库"),
    dict(warehouse_id="WH-HZ", warehouse_name="杭州钱塘仓", region="华东", warehouse_type="区域仓", active=1, address="杭州市钱塘区临江工业园12号库"),
    dict(warehouse_id="WH-SU", warehouse_name="苏州昆山仓", region="华东", warehouse_type="区域仓", active=1, address="苏州市昆山市仓储二路6号库"),
    dict(warehouse_id="WH-NJ", warehouse_name="南京江宁仓", region="华东", warehouse_type="区域仓", active=1, address="南京市江宁区物流大道3号库"),
    dict(warehouse_id="WH-BJ", warehouse_name="北京通州仓", region="华北", warehouse_type="区域仓", active=1, address="北京市通州区物流基地2号库"),
    dict(warehouse_id="WH-GZ", warehouse_name="广州黄埔仓", region="华南", warehouse_type="区域仓", active=1, address="广州市黄埔区保税物流园5号库"),
]
WHMAP = {x["warehouse_id"]: x for x in WAREHOUSES}

SKU_ROWS = [
    dict(sku="BB-NBT-001", item_name="新生儿纸尿裤S码", case_qty=24, unit_cost=Decimal("42.50"), min_shelf_days=180, cold_chain=0, category="纸品尿裤", storage="常温"),
    dict(sku="BB-WIP-002", item_name="婴儿柔湿巾80抽", case_qty=36, unit_cost=Decimal("11.80"), min_shelf_days=150, cold_chain=0, category="纸品尿裤", storage="常温"),
    dict(sku="BB-BTL-003", item_name="宽口奶瓶240ml", case_qty=12, unit_cost=Decimal("31.50"), min_shelf_days=240, cold_chain=0, category="喂养用品", storage="常温"),
    dict(sku="BB-FRM-004", item_name="婴幼儿米粉1段", case_qty=24, unit_cost=Decimal("48.00"), min_shelf_days=180, cold_chain=0, category="辅食营养", storage="常温"),
    dict(sku="BB-CLO-005", item_name="纯棉连体衣66码", case_qty=10, unit_cost=Decimal("38.00"), min_shelf_days=360, cold_chain=0, category="婴童服饰", storage="常温"),
    dict(sku="BB-PRO-006", item_name="婴幼儿益生菌滴剂", case_qty=20, unit_cost=Decimal("78.00"), min_shelf_days=150, cold_chain=1, category="辅食营养", storage="冷链"),
    dict(sku="BB-BAT-007", item_name="婴儿洗发沐浴露", case_qty=18, unit_cost=Decimal("25.00"), min_shelf_days=180, cold_chain=0, category="洗护用品", storage="常温"),
    dict(sku="BB-STR-008", item_name="密封储奶袋50只装", case_qty=30, unit_cost=Decimal("7.80"), min_shelf_days=240, cold_chain=0, category="喂养用品", storage="常温"),
    dict(sku="BB-TOW-009", item_name="六层纱布浴巾", case_qty=12, unit_cost=Decimal("61.00"), min_shelf_days=360, cold_chain=0, category="婴童服饰", storage="常温"),
    dict(sku="BB-TOF-010", item_name="果蔬磨牙饼干", case_qty=24, unit_cost=Decimal("13.80"), min_shelf_days=120, cold_chain=0, category="辅食营养", storage="常温"),
]
SKUMAP = {x["sku"]: x for x in SKU_ROWS}

def lane(lane_id, source, dest, transit_days, cold_supported):
    return dict(lane_id=lane_id, source=source, dest=dest,
                source_region=WHMAP[source]["region"], dest_region=WHMAP[dest]["region"],
                transit_days=transit_days, cold_supported=cold_supported,
                cross_region=int(WHMAP[source]["region"] != WHMAP[dest]["region"]), active=1)

LANES = [
    lane("LN-SH-HZ", "WH-SH", "WH-HZ", 2, 1),
    lane("LN-SH-SU", "WH-SH", "WH-SU", 1, 1),
    lane("LN-SH-NJ", "WH-SH", "WH-NJ", 2, 0),
    lane("LN-SH-BJ", "WH-SH", "WH-BJ", 4, 0),
    lane("LN-SH-GZ", "WH-SH", "WH-GZ", 4, 1),
]
LANEMAP = {x["lane_id"]: x for x in LANES}

def demand(demand_id, dest, source, sku, target_qty, onhand_qty, inbound_qty, required_date, lane_id, requester, reason):
    return dict(demand_id=demand_id, dest=dest, source=source, sku=sku,
                target_qty=target_qty, onhand_qty=onhand_qty, inbound_qty=inbound_qty,
                required_date=required_date, lane_id=lane_id, requester=requester,
                department="供应链计划部", reason=reason, note="按2026年12月补货窗口提交")

DEMANDS = [
    demand("D001", "WH-HZ", "WH-SH", "BB-NBT-001", 1200, 260, 120, D(2026,12,12), "LN-SH-HZ", "陈澈", "杭州仓大促前安全库存补足"),
    demand("D002", "WH-HZ", "WH-SH", "BB-WIP-002", 1500, 400, 200, D(2026,12,10), "LN-SH-HZ", "陈澈", "湿巾高周转缺口补足"),
    demand("D003", "WH-SU", "WH-SH", "BB-BTL-003", 600, 180, 0, D(2026,12,8), "LN-SH-SU", "赵岚", "苏州仓喂养用品紧急补位"),
    demand("D004", "WH-NJ", "WH-SH", "BB-FRM-004", 900, 220, 80, D(2026,12,18), "LN-SH-NJ", "孙澄", "南京仓辅食安全库存补足"),
    demand("D005", "WH-BJ", "WH-SH", "BB-CLO-005", 480, 100, 20, D(2026,12,15), "LN-SH-BJ", "吴笛", "北京仓服饰季前备货"),
    demand("D006", "WH-GZ", "WH-SH", "BB-PRO-006", 300, 40, 0, D(2026,12,9), "LN-SH-GZ", "郑乔", "广州仓益生菌冷链补位"),
    demand("D007", "WH-HZ", "WH-SH", "BB-BAT-007", 700, 280, 100, D(2026,12,11), "LN-SH-HZ", "陈澈", "杭州仓洗护用品补足"),
    demand("D008", "WH-SU", "WH-SH", "BB-STR-008", 900, 500, 100, D(2026,12,14), "LN-SH-SU", "赵岚", "苏州仓储奶袋补足"),
    demand("D009", "WH-NJ", "WH-SH", "BB-TOW-009", 350, 90, 20, D(2026,12,20), "LN-SH-NJ", "孙澄", "南京仓浴巾补足"),
    demand("D010", "WH-BJ", "WH-SH", "BB-TOF-010", 720, 200, 40, D(2026,12,13), "LN-SH-BJ", "吴笛", "北京仓磨牙饼干补足"),
    demand("D011", "WH-GZ", "WH-SH", "BB-NBT-001", 800, 620, 200, D(2026,12,16), "LN-SH-GZ", "郑乔", "广州仓纸尿裤库存复核"),
    demand("D012", "WH-HZ", "WH-SH", "BB-WIP-002", 500, 460, 10, D(2026,12,7), "LN-SH-HZ", "陈澈", "杭州仓湿巾尾数缺口复核"),
]
DEMMAP = {x["demand_id"]: x for x in DEMANDS}

def batch(batch_id, sku, warehouse_id, status, qty, production_date, expiry_date, supplier_batch, inbound_date, note=""):
    return dict(batch_id=batch_id, sku=sku, warehouse_id=warehouse_id, status=status, qty=qty,
                production_date=production_date, expiry_date=expiry_date,
                supplier_batch=supplier_batch, inbound_date=inbound_date, note=note)

BATCHES = [
    batch("B001", "BB-NBT-001", "WH-SH", "合格品", 520, D(2026,3,2), D(2027,8,31), "N2603", D(2026,4,3)),
    batch("B002", "BB-NBT-001", "WH-SH", "合格品", 360, D(2026,4,8), D(2027,9,30), "N2604", D(2026,5,4)),
    batch("B003", "BB-WIP-002", "WH-SH", "合格品", 500, D(2026,2,11), D(2027,6,30), "W2602", D(2026,3,6)),
    batch("B004", "BB-WIP-002", "WH-SH", "合格品", 420, D(2026,3,14), D(2027,7,31), "W2603", D(2026,4,2)),
    batch("B005", "BB-BTL-003", "WH-SH", "合格品", 230, D(2026,1,20), D(2028,3,31), "T2601", D(2026,2,8)),
    batch("B006", "BB-BTL-003", "WH-SH", "合格品", 100, D(2026,2,12), D(2028,2,29), "T2602", D(2026,3,1)),
    batch("B007", "BB-BTL-003", "WH-SH", "残损隔离", 150, D(2026,1,8), D(2028,1,31), "T2509", D(2026,2,1), "外箱破损"),
    batch("B008", "BB-FRM-004", "WH-SH", "合格品", 300, D(2025,9,18), D(2027,2,10), "F2509", D(2025,10,8), "剩余效期偏短"),
    batch("B009", "BB-FRM-004", "WH-SH", "合格品", 360, D(2026,5,6), D(2027,10,31), "F2605", D(2026,5,28)),
    batch("B010", "BB-CLO-005", "WH-SH", "合格品", 400, D(2026,4,1), D(2028,12,31), "C2604", D(2026,4,20)),
    batch("B011", "BB-PRO-006", "WH-SH", "合格品", 280, D(2026,6,18), D(2027,6,30), "P2606", D(2026,7,3), "冷链批次"),
    batch("B012", "BB-BAT-007", "WH-SH", "合格品", 260, D(2026,4,9), D(2027,9,30), "H2604", D(2026,4,25)),
    batch("B013", "BB-BAT-007", "WH-SH", "待检", 90, D(2026,8,1), D(2028,1,31), "H2608", D(2026,11,28), "待质检放行"),
    batch("B014", "BB-STR-008", "WH-SH", "合格品", 70, D(2026,2,3), D(2028,1,31), "S2602", D(2026,2,19)),
    batch("B015", "BB-STR-008", "WH-SH", "质量冻结", 80, D(2026,3,7), D(2028,2,29), "S2603", D(2026,3,22), "质量复核中"),
    batch("B016", "BB-STR-008", "WH-SH", "合格品", 220, D(2026,4,15), D(2028,3,31), "S2604", D(2026,5,1)),
    batch("B017", "BB-TOW-009", "WH-SH", "合格品", 180, D(2026,5,4), D(2028,10,31), "G2605", D(2026,5,18)),
    batch("B018", "BB-TOW-009", "WH-SH", "合格品", 80, D(2025,5,20), D(2027,1,15), "G2505", D(2025,6,2), "剩余效期偏短"),
    batch("B019", "BB-TOF-010", "WH-SH", "合格品", 500, D(2026,6,5), D(2027,5,31), "M2606", D(2026,6,19)),
    batch("B020", "BB-NBT-001", "WH-SH", "合格品", 120, D(2026,6,10), D(2027,10,31), "N2606", D(2026,6,25)),
    batch("B021", "BB-NBT-001", "WH-SH", "待检", 80, D(2026,9,1), D(2028,1,31), "N2609", D(2026,11,29), "待质检放行"),
    batch("B022", "BB-WIP-002", "WH-SH", "合格品", 18, D(2026,5,3), D(2027,8,31), "W2605", D(2026,5,21), "散件不足一箱"),
    batch("B023", "BB-BTL-003", "WH-SH", "质量冻结", 60, D(2026,5,5), D(2028,4,30), "T2605", D(2026,5,23)),
    batch("B024", "BB-FRM-004", "WH-SH", "合格品", 100, D(2025,11,2), D(2027,3,31), "F2511", D(2025,11,18)),
]
BATCHMAP = {x["batch_id"]: x for x in BATCHES}

CANDIDATE_ROWS = [
    ("D001", "B001"), ("D001", "B002"),
    ("D002", "B003"), ("D002", "B004"),
    ("D003", "B005"), ("D003", "B006"), ("D003", "B007"),
    ("D004", "B008"), ("D004", "B009"),
    ("D005", "B010"),
    ("D006", "B011"),
    ("D007", "B012"), ("D007", "B013"),
    ("D008", "B014"), ("D008", "B015"), ("D008", "B016"),
    ("D009", "B017"), ("D009", "B018"),
    ("D010", "B019"),
    ("D012", "B022"),
]
CANDIDATES = []
for idx, (did, bid) in enumerate(CANDIDATE_ROWS, 1):
    seq = sum(1 for x in CANDIDATE_ROWS[:idx] if x[0] == did)
    CANDIDATES.append(dict(alloc_key=f"{did}-{seq:02d}", demand_id=did, batch_id=bid, priority=seq,
                           note="候选批次按效期与可得性排序"))

# ---------- Python 镜像计算 ----------
for d in DEMANDS:
    sku = SKUMAP[d["sku"]]
    ln = LANEMAP[d["lane_id"]]
    gap = max(d["target_qty"] - d["onhand_qty"] - d["inbound_qty"], 0)
    request_qty = (gap // sku["case_qty"]) * sku["case_qty"]
    d.update(gap_qty=gap, request_qty=request_qty, tail_qty=gap - request_qty,
             case_qty=sku["case_qty"], unit_cost=sku["unit_cost"],
             min_shelf_days=sku["min_shelf_days"], cold_chain=sku["cold_chain"],
             transit_days=ln["transit_days"], cross_region=ln["cross_region"],
             latest_ship_date=d["required_date"] - timedelta(days=ln["transit_days"]),
             days_to_required=(d["required_date"] - SUBMIT_DATE).days)
    d["urgency"] = "特急" if d["days_to_required"] <= 5 else ("加急" if d["days_to_required"] <= 8 else "常规")
    d["demand_status"] = "无缺口" if gap == 0 else ("暂缓-不足整箱" if request_qty == 0 else "待分配")

for c in CANDIDATES:
    d = DEMMAP[c["demand_id"]]
    b = BATCHMAP[c["batch_id"]]
    sku = SKUMAP[b["sku"]]
    shelf_days = (b["expiry_date"] - d["required_date"]).days
    status_ok = int(b["status"] == "合格品")
    expiry_ok = int(shelf_days >= sku["min_shelf_days"])
    eligible_qty = b["qty"] if status_ok and expiry_ok else 0
    case_avail_qty = (eligible_qty // sku["case_qty"]) * sku["case_qty"]
    c.update(sku=b["sku"], source=d["source"], dest=d["dest"], required_date=d["required_date"],
             batch_status=b["status"], batch_qty=b["qty"], expiry_date=b["expiry_date"],
             min_shelf_days=sku["min_shelf_days"], shelf_days=shelf_days,
             status_ok=status_ok, expiry_ok=expiry_ok, eligible_qty=eligible_qty,
             case_qty=sku["case_qty"], case_avail_qty=case_avail_qty,
             line_request_qty=d["request_qty"], unit_cost=sku["unit_cost"])
    if not status_ok:
        c["constraint_result"] = "状态不满足"
    elif not expiry_ok:
        c["constraint_result"] = "效期不满足"
    elif case_avail_qty == 0:
        c["constraint_result"] = "不足整箱"
    else:
        c["constraint_result"] = "可调拨"

remaining = {d["demand_id"]: d["request_qty"] for d in DEMANDS}
for c in CANDIDATES:
    before = remaining[c["demand_id"]]
    alloc = min(c["case_avail_qty"], before)
    after = max(before - alloc, 0)
    c["remaining_before"] = before
    c["alloc_qty"] = alloc
    c["remaining_after"] = after
    c["alloc_amount"] = q2(Decimal(alloc) * c["unit_cost"])
    remaining[c["demand_id"]] = after

for d in DEMANDS:
    cs = [c for c in CANDIDATES if c["demand_id"] == d["demand_id"]]
    qty = sum(c["alloc_qty"] for c in cs)
    amount = sum((c["alloc_amount"] for c in cs), Decimal("0.00"))
    d["alloc_qty"] = qty
    d["alloc_amount"] = q2(amount)
    d["fill_rate"] = 0.0 if d["gap_qty"] == 0 else qty / d["gap_qty"]
    d["unmet_qty"] = max(d["gap_qty"] - qty, 0)
    if d["gap_qty"] == 0:
        result = "无缺口"
    elif d["request_qty"] == 0:
        result = "暂缓-不足整箱"
    elif qty == 0:
        result = "暂缓-无合规可调量"
    elif qty >= d["request_qty"]:
        result = "全额批准"
    else:
        result = "部分批准"
    d["result"] = result
    d["round_ok"] = int(qty == 0 or (qty // d["case_qty"]) * d["case_qty"] == qty)
    d["qty_recon_diff"] = qty + d["unmet_qty"] - d["gap_qty"]
    base = "C级" if d["alloc_amount"] >= Decimal("25000.00") else ("B级" if d["alloc_amount"] >= Decimal("10000.00") else "A级")
    bump = int(bool(d["cross_region"] or d["cold_chain"]))
    if base == "A级" and bump:
        final_grade = "B级"
    elif base == "B级" and bump:
        final_grade = "C级"
    else:
        final_grade = base
    sla_days = {"A级": 1, "B级": 2, "C级": 3}[final_grade]
    deadline = SUBMIT_DATE + timedelta(days=sla_days)
    margin = (d["latest_ship_date"] - deadline).days
    d.update(base_grade=base, risk_bump=bump, final_grade=final_grade,
             sla_days=sla_days, approval_deadline=deadline, time_margin_days=margin,
             time_mark="不提交" if qty == 0 else ("时效可满足" if margin >= 0 else "需加急会签"),
             approver_role={"A级": "仓储经理", "B级": "供应链经理", "C级": "供应链总监"}[final_grade],
             include_in_form=int(qty > 0))

OUTCOME_CNT = Counter(d["result"] for d in DEMANDS)
URGENCY_CNT = Counter(d["urgency"] for d in DEMANDS)
GRADE_CNT = Counter(d["final_grade"] for d in DEMANDS if d["include_in_form"])
TIME_CNT = Counter(d["time_mark"] for d in DEMANDS if d["include_in_form"])
CONSTRAINT_CNT = Counter(c["constraint_result"] for c in CANDIDATES)
ACTION_DEMANDS = [d for d in DEMANDS if d["include_in_form"]]
TOTAL_ALLOC_QTY = sum(d["alloc_qty"] for d in DEMANDS)
TOTAL_ALLOC_AMOUNT = sum((d["alloc_amount"] for d in DEMANDS), Decimal("0.00"))
APPROVAL_AMOUNT = sum((d["alloc_amount"] for d in ACTION_DEMANDS), Decimal("0.00"))
AMOUNT_DIFF = q2(TOTAL_ALLOC_AMOUNT - APPROVAL_AMOUNT)
QTY_APPROVAL = sum(d["alloc_qty"] for d in ACTION_DEMANDS)
assert len(DEMANDS) == 12 and len(SKU_ROWS) == 10 and len(BATCHES) == 24 and len(LANES) == 5 and len(WAREHOUSES) == 6
assert len(CANDIDATES) == 20
assert sum(OUTCOME_CNT.values()) == len(DEMANDS)
assert sum(GRADE_CNT.values()) == len(ACTION_DEMANDS)
assert sum(CONSTRAINT_CNT.values()) == len(CANDIDATES)
assert AMOUNT_DIFF == Decimal("0.00")
assert all(d["qty_recon_diff"] == 0 for d in DEMANDS)
print("mirror outcomes", dict(OUTCOME_CNT), "grades", dict(GRADE_CNT), "qty", TOTAL_ALLOC_QTY, "amount", TOTAL_ALLOC_AMOUNT)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, DATEFMT = "0.00", "0.000000%", "#,##0", "yyyy-mm-dd"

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

def autowidth(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def wrap_all(ws, min_row=1):
    for row in ws.iter_rows(min_row=min_row):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows) + 1):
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

# ---------- independent Excel formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xnum(v):
    if v in (None, ""): return 0.0
    return float(v)
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values, sums = flatten(rng), flatten(sumrng)
    return sum((xnum(s) for value, s in zip(values, sums) if value == criteria), 0.0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((xnum(sumrng[i]) for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0.0)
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
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        if raw is None: return ""
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((xnum(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(xnum(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),
         'INT':lambda value: math.floor(xnum(value)),'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws.iter_rows() for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-9: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error, len(formulas)
def validate_cached_readback(path):
    wb=openpyxl.load_workbook(path,data_only=True,read_only=True)
    max_error=0.0; missing=[]; count=0
    for (sheet,coord),expected in EXPECT.items():
        got=wb[sheet][coord].value
        if got is None: missing.append((sheet,coord)); continue
        count += 1
        if isinstance(expected,str):
            if got != expected: missing.append((sheet,coord,'str',expected,got))
        else:
            if isinstance(got,(date,datetime)): got=float(to_excel(got))
            max_error=max(max_error,abs(float(got)-float(expected)))
    assert not missing,missing[:8]
    return max_error, count

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批任务书",f"{ENTITY} · 库存调拨审批任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（品牌：{ENTITY}）"],
 ["审批事项","2026年12月跨仓库存调拨申请：先完成缺口测算，再执行调出可调量、箱规取整、状态/效期约束与审批分级"],
 ["提交基准日",SUBMIT_DATE.isoformat()],["审批单号",FORM_NO],
 ["覆盖范围","12条调入需求、10个SKU、24个库存批次、5条仓间线路、20条候选批次分配记录"],
 ["交付物",DNAME],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[28,110])
sheet_table(wb,"缺口与箱规口径",f"{ENTITY} · 调拨缺口与箱规取整口径",["口径项","规则","说明"],[
 ["调拨缺口","缺口件数=MAX(目标库存-当前可用-在途量,0)","目标库存、当前可用、在途量均以件为单位"],
 ["整箱申报量","整箱申报量=INT(缺口件数/箱规)×箱规","箱规为件/箱；不足一箱的尾数不进入本轮调拨"],
 ["尾数缺口","尾数缺口=缺口件数-整箱申报量","尾数纳入下一补货周期，不得拆箱凑量"],
 ["批次整箱可调","批次整箱可调=INT(合规可调量/箱规)×箱规","每个批次独立取整后再按需求优先级分配"],
 ["分配顺序","同一需求内按候选优先级顺序分配","本次分配量=MIN(批次整箱可调,分配前剩余量)"],
 ["满足率","满足率=分配合计/MAX(缺口件数,1)","防止零分母；仅用于分析，不改变审批数量"],
 ["勾稽","分配合计+未满足缺口-缺口件数=0","逐需求闭合，差异必须为0"]],[18,58,74])
sheet_table(wb,"约束与审批口径",f"{ENTITY} · 状态效期约束与审批口径",["口径项","规则","说明"],[
 ["状态约束","仅合格品可调入候选；待检、质量冻结、残损隔离均不可调","状态不合格批次分配量为0"],
 ["效期约束","批次到期日-需求日期≥SKU最低剩余效期天数","按需求日期保守判定，不按发货日放宽"],
 ["审批金额","审批金额=分配合计×SKU单位成本","金额用Decimal+ROUND_HALF_UP保留2位"],
 ["基础审批级","金额<10,000元为A级；10,000≤金额<25,000元为B级；金额≥25,000元为C级","以单行审批金额判定"],
 ["风险上调","跨区调拨或温控/冷链品触发任一风险即上调一级","多项风险不重复上调"],
 ["审批时效","A级1个自然日、B级2个自然日、C级3个自然日","审批截止日=提交日+时效天数"],
 ["时效标注","审批截止日晚于最晚发货日时标注需加急会签","否则标注时效可满足"],
 ["输出闭合","结果分布、审批级别、约束结果、时效标注分别计数闭合","金额勾稽差必须为0"]],[18,64,74])
wb.save(os.path.join(ATT,A1))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"需求缺口台账",f"{ENTITY} · 调入仓需求缺口台账",
 ["需求ID","调入仓","建议调出仓","SKU","目标库存","当前可用","在途量","需求日期","线路键","申请人","申请部门","调拨原因","备注"],
 [[d["demand_id"],d["dest"],d["source"],d["sku"],d["target_qty"],d["onhand_qty"],d["inbound_qty"],d["required_date"],d["lane_id"],d["requester"],d["department"],d["reason"],d["note"]] for d in DEMANDS],
 [12,12,12,14,12,12,12,14,12,12,16,36,28],{5:INT,6:INT,7:INT,8:DATEFMT},
 ["本表只提供输入事实，不给出缺口、分配、审批结果；数量单位均为件。"])
sheet_table(wb,"仓库主数据",f"{ENTITY} · 仓库主数据",
 ["仓库ID","仓库名称","区域","仓型","启用标记","地址"],
 [[w["warehouse_id"],w["warehouse_name"],w["region"],w["warehouse_type"],w["active"],w["address"]] for w in WAREHOUSES],
 [12,22,10,12,10,52],{5:INT})
sheet_table(wb,"台账口径",f"{ENTITY} · 需求台账口径",["字段","说明"],[
 ["目标库存","调入仓该SKU在补货窗口内应达到的安全库存件数"],
 ["当前可用","调入仓当前可销售合格品件数，不含冻结/待检/隔离"],
 ["在途量","已发货未入库且可在需求日期前到达的件数"],
 ["需求日期","调入仓要求补足到位的日期；效期约束按该日期判定"],
 ["建议调出仓","库存计划侧预选调出仓；最终仍受批次状态、效期与箱规约束"],
 ["线路键","仓间线路主数据键，用于运输天数、跨区与冷链支持核验"]],[18,112])
wb.save(os.path.join(ATT,A2))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"库存批次台账",f"{ENTITY} · 调出仓库存批次台账",
 ["批次号","SKU","仓库","库存状态","数量","生产日期","到期日","供应商批次","入库日期","备注"],
 [[b["batch_id"],b["sku"],b["warehouse_id"],b["status"],b["qty"],b["production_date"],b["expiry_date"],b["supplier_batch"],b["inbound_date"],b["note"]] for b in BATCHES],
 [12,14,12,14,12,14,14,14,14,28],{5:INT,6:DATEFMT,7:DATEFMT,9:DATEFMT},
 ["数量为批次账面件数；是否可调仍需结合状态、效期与箱规规则判定。"])
sheet_table(wb,"状态说明",f"{ENTITY} · 库存状态说明",["库存状态","是否可调","说明"],[
 ["合格品","可调","已完成质检放行且无质量冻结/隔离"],
 ["待检","不可调","质检未放行，不得进入调拨审批"],
 ["质量冻结","不可调","质量复核或异常调查未完成，不得调拨"],
 ["残损隔离","不可调","外包装或内件残损，已进入隔离区"]],[16,12,72])
wb.save(os.path.join(ATT,A3))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU箱规主数据",f"{ENTITY} · SKU箱规与效期主数据",
 ["SKU","品名","箱规(件/箱)","单位成本","最低剩余效期天数","温控标记","品类","存储要求"],
 [[s["sku"],s["item_name"],s["case_qty"],money(s["unit_cost"]),s["min_shelf_days"],s["cold_chain"],s["category"],s["storage"]] for s in SKU_ROWS],
 [14,24,14,12,18,10,14,12],{3:INT,4:NUM2,5:INT,6:INT},
 ["单位成本为库存内部核算成本，用于审批金额分级，不作为销售定价。"])
sheet_table(wb,"状态效期规则",f"{ENTITY} · 状态与效期约束规则",["规则项","判定公式/标准","处理"],[
 ["状态合规","库存状态=合格品","不满足则该批次合规可调量=0"],
 ["剩余效期天数","批次到期日-需求日期","按自然日计算"],
 ["效期合规","剩余效期天数≥SKU最低剩余效期天数","不满足则该批次合规可调量=0"],
 ["合规可调量","状态合规且效期合规时=批次数量，否则=0","不先扣减其他需求，因为本题候选批次不跨需求复用"],
 ["箱规取整","INT(合规可调量/箱规)×箱规","散件不得跨批次拼箱"]],[18,58,72])
sheet_table(wb,"仓间线路约束",f"{ENTITY} · 仓间线路约束",
 ["线路键","调出仓","调入仓","调出区域","调入区域","运输天数","冷链支持","跨区标记","启用标记"],
 [[l["lane_id"],l["source"],l["dest"],l["source_region"],l["dest_region"],l["transit_days"],l["cold_supported"],l["cross_region"],l["active"]] for l in LANES],
 [12,12,12,12,12,12,12,10,10],{6:INT,7:INT,8:INT,9:INT},
 ["运输天数用于最晚发货日；跨区标记用于审批风险上调；冷链品不得使用不支持冷链的线路。"])
wb.save(os.path.join(ATT,A4))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批分级矩阵",f"{ENTITY} · 审批分级矩阵",["基础级别","金额条件","风险上调规则","审批角色"],[
 ["A级","审批金额<10,000元","跨区或温控风险触发时上调为B级","仓储经理"],
 ["B级","10,000元≤审批金额<25,000元","跨区或温控风险触发时上调为C级","供应链经理"],
 ["C级","审批金额≥25,000元","已为最高级，不再上调","供应链总监"]],[12,30,52,18])
sheet_table(wb,"审批时效矩阵",f"{ENTITY} · 审批时效与时效标注规则",["审批级别","审批时效(自然日)","审批截止日","时效标注规则"],[
 ["A级",1,"提交日+1天","审批截止日≤最晚发货日：时效可满足"],
 ["B级",2,"提交日+2天","审批截止日>最晚发货日：需加急会签"],
 ["C级",3,"提交日+3天","不纳入审批单的需求标注不提交"]],[12,18,18,64])
sheet_table(wb,"审批单字段模板",f"{ENTITY} · 调拨审批单字段模板",["字段","必填","口径"],[
 ["单据编号","是","BB-TR-YYYYMMDD-序号"],["提交日期","是","审批提交基准日"],
 ["需求ID/SKU/品名","是","与需求台账和SKU主数据一致"],["调出仓/调入仓","是","与候选批次和线路一致"],
 ["调拨数量","是","按合规批次分配后的整箱件数"],["单位成本/审批金额","是","单位成本×调拨数量，保留2位"],
 ["审批级别/审批角色","是","按金额基础级与风险上调后结果"],["审批截止日/时效标注","是","审批SLA与最晚发货日联动"],
 ["批次分配明细","是","在交付物调出批次分配表逐批列示"]],[24,10,78])
sheet_table(wb,"输出与闭合规则",f"{ENTITY} · 输出与统计闭合规则",["闭合项","规则","验收标准"],[
 ["需求结果","无缺口/暂缓-不足整箱/全额批准/部分批准互斥","合计=需求行数"],
 ["审批级别","A级/B级/C级互斥，仅统计纳入审批单行","合计=纳入审批单行数"],
 ["约束结果","状态不满足/效期不满足/不足整箱/可调拨互斥","合计=候选批次行数"],
 ["时效标注","时效可满足/需加急会签互斥，仅统计纳入审批单行","合计=纳入审批单行数"],
 ["数量勾稽","分配合计+未满足缺口-缺口件数=0","逐需求差异=0"],
 ["金额勾稽","批次分配金额合计-审批金额合计=0","总差异=0.00"],
 ["公式证据","交付物计算单元格必须为真实Excel公式并带缓存","回读与语义复算零误差"]],[18,64,54])
wb.save(os.path.join(ATT,A5))
print("attachments written")

# ---------- deliverable ----------
DEMAND_SNAP = "'底稿快照'!$A$6:$M$17"
SKU_SNAP = "'底稿快照'!$A$21:$H$30"
BATCH_SNAP = "'底稿快照'!$A$34:$J$57"
LANE_SNAP = "'底稿快照'!$A$61:$I$65"
WH_SNAP = "'底稿快照'!$A$68:$F$73"
CAND_SNAP = "'底稿快照'!$A$76:$E$95"
DEM_ROW = {d["demand_id"]: 4 + i for i, d in enumerate(DEMANDS)}
CAND_ROW = {c["alloc_key"]: 4 + i for i, c in enumerate(CANDIDATES)}

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "审批总览"
ws.cell(1,1,f"{ENTITY} · 库存调拨审批单").font = TF
ws.merge_cells("A1:C1")
for row,label,val,fmt in [
    (3,"提交日期",SUBMIT_DATE,DATEFMT),(4,"审批单号",FORM_NO,None),
    (5,"申请部门","供应链计划部",None),(6,"申请人","库存调拨专员",None),
    (7,"金额分级阈值","A级<10,000；B级10,000-24,999.99；C级≥25,000",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,9,j,h,bold=True,fill=HDR)
overview_rows = [
 ("需求台账行数","=COUNTA('需求缺口测算'!$A$4:$A$15)",len(DEMANDS),"12条调入需求"),
 ("SKU主数据行数",f"=COUNTA('底稿快照'!$A$21:$A$30)",len(SKU_ROWS),"SKU箱规主数据"),
 ("库存批次行数",f"=COUNTA('底稿快照'!$A$34:$A$57)",len(BATCHES),"调出仓批次台账"),
 ("仓间线路行数",f"=COUNTA('底稿快照'!$A$61:$A$65)",len(LANES),"仓间线路约束"),
 ("仓库主数据行数",f"=COUNTA('底稿快照'!$A$68:$A$73)",len(WAREHOUSES),"仓库主数据"),
 ("候选分配行数","=COUNTA('调出批次分配'!$A$4:$A$23)",len(CANDIDATES),"20条候选批次"),
 ("全额批准",'=COUNTIF(\'箱规取整核验\'!$J$4:$J$15,"全额批准")',OUTCOME_CNT["全额批准"],"需求结果"),
 ("部分批准",'=COUNTIF(\'箱规取整核验\'!$J$4:$J$15,"部分批准")',OUTCOME_CNT["部分批准"],"需求结果"),
 ("无缺口",'=COUNTIF(\'箱规取整核验\'!$J$4:$J$15,"无缺口")',OUTCOME_CNT["无缺口"],"需求结果"),
 ("暂缓-不足整箱",'=COUNTIF(\'箱规取整核验\'!$J$4:$J$15,"暂缓-不足整箱")',OUTCOME_CNT["暂缓-不足整箱"],"需求结果"),
 ("需求结果合计","=SUM(B16:B19)",len(DEMANDS),"四类互斥闭合"),
 ("纳入审批单行数","=SUM('审批分级时效'!$T$4:$T$15)",len(ACTION_DEMANDS),"全额批准+部分批准"),
 ("A级审批",'=COUNTIFS(\'审批分级时效\'!$T$4:$T$15,1,\'审批分级时效\'!$L$4:$L$15,"A级")',GRADE_CNT["A级"],"审批分级"),
 ("B级审批",'=COUNTIFS(\'审批分级时效\'!$T$4:$T$15,1,\'审批分级时效\'!$L$4:$L$15,"B级")',GRADE_CNT["B级"],"审批分级"),
 ("C级审批",'=COUNTIFS(\'审批分级时效\'!$T$4:$T$15,1,\'审批分级时效\'!$L$4:$L$15,"C级")',GRADE_CNT["C级"],"审批分级"),
 ("审批级合计","=SUM(B22:B24)",len(ACTION_DEMANDS),"A/B/C互斥闭合"),
 ("特急需求",'=COUNTIF(\'需求缺口测算\'!$S$4:$S$15,"特急")',URGENCY_CNT["特急"],"距需求日≤5天"),
 ("加急需求",'=COUNTIF(\'需求缺口测算\'!$S$4:$S$15,"加急")',URGENCY_CNT["加急"],"距需求日6-8天"),
 ("常规需求",'=COUNTIF(\'需求缺口测算\'!$S$4:$S$15,"常规")',URGENCY_CNT["常规"],"距需求日>8天"),
 ("紧急度合计","=SUM(B26:B28)",len(DEMANDS),"三级互斥闭合"),
 ("状态不满足候选",'=COUNTIF(\'调出批次分配\'!$Y$4:$Y$23,"状态不满足")',CONSTRAINT_CNT["状态不满足"],"状态约束"),
 ("效期不满足候选",'=COUNTIF(\'调出批次分配\'!$Y$4:$Y$23,"效期不满足")',CONSTRAINT_CNT["效期不满足"],"效期约束"),
 ("不足整箱候选",'=COUNTIF(\'调出批次分配\'!$Y$4:$Y$23,"不足整箱")',CONSTRAINT_CNT["不足整箱"],"箱规约束"),
 ("可调拨候选",'=COUNTIF(\'调出批次分配\'!$Y$4:$Y$23,"可调拨")',CONSTRAINT_CNT["可调拨"],"约束通过"),
 ("约束结果合计","=SUM(B30:B33)",len(CANDIDATES),"四类互斥闭合"),
 ("调拨数量合计","=SUM('调出批次分配'!$U$4:$U$23)",TOTAL_ALLOC_QTY,"单位：件"),
 ("审批金额合计","=SUM('调出批次分配'!$X$4:$X$23)",money(TOTAL_ALLOC_AMOUNT),"单位：元"),
 ("金额勾稽差","=ROUND(SUM('调出批次分配'!$X$4:$X$23)-SUM('审批分级时效'!$E$4:$E$15),2)",money(AMOUNT_DIFF),"批次金额-审批金额"),
 ("时效可满足",'=COUNTIF(\'审批分级时效\'!$R$4:$R$15,"时效可满足")',TIME_CNT["时效可满足"],"审批时效"),
 ("需加急会签",'=COUNTIF(\'审批分级时效\'!$R$4:$R$15,"需加急会签")',TIME_CNT["需加急会签"],"审批时效"),
 ("时效标注合计","=SUM(B38:B39)",len(ACTION_DEMANDS),"纳入审批单行闭合"),
]
for i,(name,formula,expected,note) in enumerate(overview_rows,10):
    fmt = NUM2 if "金额" in name else INT
    put(ws,i,1,name); put(ws,i,2,(formula,expected),fmt=fmt); put(ws,i,3,note)
autowidth(ws,[24,20,56]); wrap_all(ws,1)

# 需求缺口测算
ws = wb.create_sheet("需求缺口测算")
headers = ["需求ID","调入仓ID","调入仓名称","调出仓ID","调出仓名称","SKU","品名","目标库存","当前可用","在途量","缺口件数","箱规","整箱申报量","尾数缺口","需求日期","运输天数","最晚发货日","距需求天数","紧急度","需求状态"]
ws.cell(1,1,f"{ENTITY} · 调拨需求缺口测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,d in enumerate(DEMANDS):
    row = 4+i
    vals = [
        d["demand_id"],
        (f'=VLOOKUP($A{row},{DEMAND_SNAP},2,FALSE)',d["dest"]),
        (f'=VLOOKUP(B{row},{WH_SNAP},2,FALSE)',WHMAP[d["dest"]]["warehouse_name"]),
        (f'=VLOOKUP($A{row},{DEMAND_SNAP},3,FALSE)',d["source"]),
        (f'=VLOOKUP(D{row},{WH_SNAP},2,FALSE)',WHMAP[d["source"]]["warehouse_name"]),
        (f'=VLOOKUP($A{row},{DEMAND_SNAP},4,FALSE)',d["sku"]),
        (f'=VLOOKUP(F{row},{SKU_SNAP},2,FALSE)',SKUMAP[d["sku"]]["item_name"]),
        (f'=VLOOKUP($A{row},{DEMAND_SNAP},5,FALSE)',d["target_qty"]),
        (f'=VLOOKUP($A{row},{DEMAND_SNAP},6,FALSE)',d["onhand_qty"]),
        (f'=VLOOKUP($A{row},{DEMAND_SNAP},7,FALSE)',d["inbound_qty"]),
        (f'=MAX(H{row}-I{row}-J{row},0)',d["gap_qty"]),
        (f'=VLOOKUP(F{row},{SKU_SNAP},3,FALSE)',d["case_qty"]),
        (f'=INT(K{row}/MAX(L{row},1))*L{row}',d["request_qty"]),
        (f'=K{row}-M{row}',d["tail_qty"]),
        (f'=VLOOKUP($A{row},{DEMAND_SNAP},8,FALSE)',ser(d["required_date"])),
        (f'=VLOOKUP(VLOOKUP($A{row},{DEMAND_SNAP},9,FALSE),{LANE_SNAP},6,FALSE)',d["transit_days"]),
        (f'=O{row}-P{row}',ser(d["latest_ship_date"])),
        (f"=O{row}-'审批总览'!$B$3",d["days_to_required"]),
        (f'=IF(R{row}<=5,"特急",IF(R{row}<=8,"加急","常规"))',d["urgency"]),
        (f'=IF(K{row}=0,"无缺口",IF(M{row}=0,"暂缓-不足整箱","待分配"))',d["demand_status"]),
    ]
    fmts={8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:DATEFMT,16:INT,17:DATEFMT,18:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,12,20,12,20,14,24,12,12,12,12,10,14,12,14,12,14,12,10,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# 调出批次分配
ws = wb.create_sheet("调出批次分配")
headers = ["分配键","需求ID","优先级","SKU","批次号","调出仓","调入仓","需求日期","批次状态","批次数量","到期日","最低效期天数","剩余效期天数","状态合规","效期合规","合规可调量","箱规","批次整箱可调","行整箱申报量","分配前剩余量","本次分配量","分配后剩余量","单位成本","分配金额","约束结果"]
ws.cell(1,1,f"{ENTITY} · 调出批次分配与可调量计算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,c in enumerate(CANDIDATES):
    row = 4+i
    same = [x for x in CANDIDATES[:i] if x["demand_id"] == c["demand_id"]]
    if not same:
        remain_formula = f'=S{row}'
    else:
        first_row = CAND_ROW[same[0]["alloc_key"]]
        prev_row = CAND_ROW[same[-1]["alloc_key"]]
        remain_formula = f'=MAX(S{row}-SUM(U{first_row}:U{prev_row}),0)'
    vals = [
        c["alloc_key"],
        (f'=VLOOKUP($A{row},{CAND_SNAP},2,FALSE)',c["demand_id"]),
        (f'=VLOOKUP($A{row},{CAND_SNAP},4,FALSE)',c["priority"]),
        (f'=VLOOKUP(VLOOKUP($A{row},{CAND_SNAP},3,FALSE),{BATCH_SNAP},2,FALSE)',c["sku"]),
        (f'=VLOOKUP($A{row},{CAND_SNAP},3,FALSE)',c["batch_id"]),
        (f'=VLOOKUP(B{row},{DEMAND_SNAP},3,FALSE)',c["source"]),
        (f'=VLOOKUP(B{row},{DEMAND_SNAP},2,FALSE)',c["dest"]),
        (f'=VLOOKUP(B{row},{DEMAND_SNAP},8,FALSE)',ser(c["required_date"])),
        (f'=VLOOKUP(E{row},{BATCH_SNAP},4,FALSE)',c["batch_status"]),
        (f'=VLOOKUP(E{row},{BATCH_SNAP},5,FALSE)',c["batch_qty"]),
        (f'=VLOOKUP(E{row},{BATCH_SNAP},7,FALSE)',ser(c["expiry_date"])),
        (f'=VLOOKUP(D{row},{SKU_SNAP},5,FALSE)',c["min_shelf_days"]),
        (f'=K{row}-H{row}',c["shelf_days"]),
        (f'=IF(I{row}="合格品",1,0)',c["status_ok"]),
        (f'=IF(M{row}>=L{row},1,0)',c["expiry_ok"]),
        (f'=IF(AND(N{row}=1,O{row}=1),J{row},0)',c["eligible_qty"]),
        (f'=VLOOKUP(D{row},{SKU_SNAP},3,FALSE)',c["case_qty"]),
        (f'=INT(P{row}/MAX(Q{row},1))*Q{row}',c["case_avail_qty"]),
        (f'=VLOOKUP(B{row},\'需求缺口测算\'!$A$4:$M$15,13,FALSE)',c["line_request_qty"]),
        (remain_formula,c["remaining_before"]),
        (f'=MIN(R{row},T{row})',c["alloc_qty"]),
        (f'=MAX(T{row}-U{row},0)',c["remaining_after"]),
        (f'=VLOOKUP(D{row},{SKU_SNAP},4,FALSE)',money(c["unit_cost"])),
        (f'=ROUND(U{row}*W{row},2)',money(c["alloc_amount"])),
        (f'=IF(N{row}=0,"状态不满足",IF(O{row}=0,"效期不满足",IF(R{row}=0,"不足整箱","可调拨")))',c["constraint_result"]),
    ]
    fmts={3:INT,8:DATEFMT,10:INT,11:DATEFMT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:INT,22:INT,23:NUM2,24:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[14,10,8,14,10,10,10,14,12,10,14,12,12,10,10,12,10,14,14,14,12,14,12,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 箱规取整核验
ws = wb.create_sheet("箱规取整核验")
headers = ["需求ID","SKU","缺口件数","箱规","整箱申报量","尾数缺口","分配合计","满足率","未满足缺口","分配结果","箱规取整合规","数量勾稽差","说明"]
ws.cell(1,1,f"{ENTITY} · 箱规取整与分配闭合核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,d in enumerate(DEMANDS):
    row=4+i; dr=DEM_ROW[d["demand_id"]]
    vals=[
        (f"='需求缺口测算'!A{dr}",d["demand_id"]),
        (f"='需求缺口测算'!F{dr}",d["sku"]),
        (f"='需求缺口测算'!K{dr}",d["gap_qty"]),
        (f"='需求缺口测算'!L{dr}",d["case_qty"]),
        (f"='需求缺口测算'!M{dr}",d["request_qty"]),
        (f"='需求缺口测算'!N{dr}",d["tail_qty"]),
        (f"=SUMIFS('调出批次分配'!$U$4:$U$23,'调出批次分配'!$B$4:$B$23,$A{row})",d["alloc_qty"]),
        (f"=IF(C{row}=0,0,G{row}/MAX(C{row},1))",d["fill_rate"]),
        (f"=MAX(C{row}-G{row},0)",d["unmet_qty"]),
        (f"=IF(C{row}=0,\"无缺口\",IF(E{row}=0,\"暂缓-不足整箱\",IF(G{row}=0,\"暂缓-无合规可调量\",IF(G{row}>=E{row},\"全额批准\",\"部分批准\"))))",d["result"]),
        (f"=IF(G{row}=0,1,IF(INT(G{row}/MAX(D{row},1))*D{row}=G{row},1,0))",d["round_ok"]),
        (f"=ROUND(G{row}+I{row}-C{row},2)",d["qty_recon_diff"]),
        "分配合计+未满足缺口必须等于缺口件数",
    ]
    fmts={3:INT,4:INT,5:INT,6:INT,7:INT,8:PCT6,9:INT,11:INT,12:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,14,12,10,14,12,12,14,14,16,14,12,48]); wrap_all(ws,1); ws.freeze_panes="A4"

# 状态效期核验
ws = wb.create_sheet("状态效期核验")
headers = ["分配键","需求ID","SKU","批次号","批次状态","状态合规","批次到期日","需求日期","剩余效期天数","最低效期天数","效期合规","约束结果","批次数量","合规可调量","约束排除量"]
ws.cell(1,1,f"{ENTITY} · 库存状态与效期约束核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,c in enumerate(CANDIDATES):
    row=4+i; br=CAND_ROW[c["alloc_key"]]
    vals=[
        (f"='调出批次分配'!A{br}",c["alloc_key"]),(f"='调出批次分配'!B{br}",c["demand_id"]),
        (f"='调出批次分配'!D{br}",c["sku"]),(f"='调出批次分配'!E{br}",c["batch_id"]),
        (f"='调出批次分配'!I{br}",c["batch_status"]),(f"='调出批次分配'!N{br}",c["status_ok"]),
        (f"='调出批次分配'!K{br}",ser(c["expiry_date"])),(f"='调出批次分配'!H{br}",ser(c["required_date"])),
        (f"='调出批次分配'!M{br}",c["shelf_days"]),(f"='调出批次分配'!L{br}",c["min_shelf_days"]),
        (f"='调出批次分配'!O{br}",c["expiry_ok"]),(f"='调出批次分配'!Y{br}",c["constraint_result"]),
        (f"='调出批次分配'!J{br}",c["batch_qty"]),(f"='调出批次分配'!P{br}",c["eligible_qty"]),
        (f"=M{row}-N{row}",c["batch_qty"]-c["eligible_qty"]),
    ]
    fmts={6:INT,7:DATEFMT,8:DATEFMT,9:INT,10:INT,11:INT,13:INT,14:INT,15:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[14,10,14,10,12,10,14,14,12,12,10,14,10,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 审批分级时效
ws = wb.create_sheet("审批分级时效")
headers = ["需求ID","分配结果","调拨数量","单位成本","审批金额","调出仓","调入仓","跨区标记","温控标记","基础审批级","风险上调","最终审批级","审批时效天数","提交日期","审批截止日","最晚发货日","时效余量天数","时效标注","审批角色","纳入审批单","紧急度"]
ws.cell(1,1,f"{ENTITY} · 审批分级与时效标注").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,d in enumerate(DEMANDS):
    row=4+i; dr=DEM_ROW[d["demand_id"]]
    vals=[
        (f"='需求缺口测算'!A{dr}",d["demand_id"]),
        (f"='箱规取整核验'!J{dr}",d["result"]),
        (f"='箱规取整核验'!G{dr}",d["alloc_qty"]),
        (f"=VLOOKUP('需求缺口测算'!F{dr},{SKU_SNAP},4,FALSE)",money(d["unit_cost"])),
        (f"=ROUND(C{row}*D{row},2)",money(d["alloc_amount"])),
        (f"='需求缺口测算'!D{dr}",d["source"]),
        (f"='需求缺口测算'!B{dr}",d["dest"]),
        (f"=VLOOKUP(VLOOKUP(A{row},{DEMAND_SNAP},9,FALSE),{LANE_SNAP},8,FALSE)",d["cross_region"]),
        (f"=VLOOKUP('需求缺口测算'!F{dr},{SKU_SNAP},6,FALSE)",d["cold_chain"]),
        (f"=IF(E{row}>=25000,\"C级\",IF(E{row}>=10000,\"B级\",\"A级\"))",d["base_grade"]),
        (f"=IF(OR(H{row}=1,I{row}=1),1,0)",d["risk_bump"]),
        (f"=IF(J{row}=\"A级\",IF(K{row}=1,\"B级\",\"A级\"),IF(J{row}=\"B级\",IF(K{row}=1,\"C级\",\"B级\"),\"C级\"))",d["final_grade"]),
        (f"=IF(L{row}=\"A级\",1,IF(L{row}=\"B级\",2,3))",d["sla_days"]),
        (f"='审批总览'!$B$3",ser(SUBMIT_DATE)),
        (f"=N{row}+M{row}",ser(d["approval_deadline"])),
        (f"='需求缺口测算'!Q{dr}",ser(d["latest_ship_date"])),
        (f"=P{row}-O{row}",d["time_margin_days"]),
        (f"=IF(C{row}=0,\"不提交\",IF(Q{row}>=0,\"时效可满足\",\"需加急会签\"))",d["time_mark"]),
        (f"=IF(L{row}=\"A级\",\"仓储经理\",IF(L{row}=\"B级\",\"供应链经理\",\"供应链总监\"))",d["approver_role"]),
        (f"=IF(C{row}>0,1,0)",d["include_in_form"]),
        (f"='需求缺口测算'!S{dr}",d["urgency"]),
    ]
    fmts={3:INT,4:NUM2,5:NUM2,8:INT,9:INT,11:INT,13:INT,14:DATEFMT,15:DATEFMT,16:DATEFMT,17:INT,20:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,16,12,12,14,12,12,10,10,12,10,12,14,14,14,14,14,14,16,12,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 调拨审批单
ws = wb.create_sheet("调拨审批单")
ws.cell(1,1,f"{COMPANY} · {ENTITY}库存调拨审批单").font=TF; ws.merge_cells("A1:O1")
put(ws,3,1,"单据编号",bold=True); put(ws,3,2,FORM_NO)
put(ws,3,4,"提交日期",bold=True); put(ws,3,5,("='审批总览'!B3",ser(SUBMIT_DATE)),fmt=DATEFMT)
put(ws,3,7,"申请部门",bold=True); put(ws,3,8,"供应链计划部")
put(ws,3,10,"申请人",bold=True); put(ws,3,11,"库存调拨专员")
headers = ["序号","需求ID","SKU","品名","调出仓","调入仓","需求日期","最晚发货日","调拨数量","单位成本","审批金额","审批级别","审批角色","审批截止日","时效标注"]
for j,h in enumerate(headers,1): put(ws,6,j,h,bold=True,fill=HDR)
action_positions=[]
for seq,d in enumerate(ACTION_DEMANDS,1):
    row=6+seq; dr=DEM_ROW[d["demand_id"]]; action_positions.append((row,dr,d))
    vals=[
        seq,
        (f"='需求缺口测算'!A{dr}",d["demand_id"]),
        (f"='需求缺口测算'!F{dr}",d["sku"]),
        (f"='需求缺口测算'!G{dr}",SKUMAP[d["sku"]]["item_name"]),
        (f"='需求缺口测算'!E{dr}",WHMAP[d["source"]]["warehouse_name"]),
        (f"='需求缺口测算'!C{dr}",WHMAP[d["dest"]]["warehouse_name"]),
        (f"='需求缺口测算'!O{dr}",ser(d["required_date"])),
        (f"='需求缺口测算'!Q{dr}",ser(d["latest_ship_date"])),
        (f"='审批分级时效'!C{dr}",d["alloc_qty"]),
        (f"='审批分级时效'!D{dr}",money(d["unit_cost"])),
        (f"='审批分级时效'!E{dr}",money(d["alloc_amount"])),
        (f"='审批分级时效'!L{dr}",d["final_grade"]),
        (f"='审批分级时效'!S{dr}",d["approver_role"]),
        (f"='审批分级时效'!O{dr}",ser(d["approval_deadline"])),
        (f"='审批分级时效'!R{dr}",d["time_mark"]),
    ]
    fmts={1:INT,7:DATEFMT,8:DATEFMT,9:INT,10:NUM2,11:NUM2,14:DATEFMT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
tr=7+len(ACTION_DEMANDS)
put(ws,tr,1,"合计",bold=True)
put(ws,tr,9,(f"=SUM(I7:I{6+len(ACTION_DEMANDS)})",QTY_APPROVAL),fmt=INT,bold=True)
put(ws,tr,11,(f"=SUM(K7:K{6+len(ACTION_DEMANDS)})",money(APPROVAL_AMOUNT)),fmt=NUM2,bold=True)
notes=[
 "审批说明：本单仅纳入全额批准或部分批准需求；无缺口与不足整箱需求不提交。",
 "批次约束：待检、质量冻结、残损隔离批次不得调拨；效期不足批次不得调拨；所有数量按SKU箱规整箱执行。",
 "会签提示：需加急会签行须在审批截止前并行通知供应链总监与仓储经理。",
]
for k,n in enumerate(notes,tr+2):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=15)
for j,h in enumerate(["审批节点","角色","签署意见","签署日期"],1): put(ws,tr+6,j,h,bold=True,fill=HDR)
for r,(node,role) in enumerate([("一级审批","仓储经理"),("二级审批","供应链经理"),("三级审批","供应链总监")],tr+7):
    put(ws,r,1,node); put(ws,r,2,role); put(ws,r,3,"待签署"); put(ws,r,4,"")
autowidth(ws,[8,12,14,24,20,20,14,14,12,12,14,12,16,14,14]); wrap_all(ws,1); ws.freeze_panes="A7"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与勾稽核验").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
stat_defs = [
 ("批次分配金额合计","=SUM('调出批次分配'!$X$4:$X$23)",money(TOTAL_ALLOC_AMOUNT),NUM2,"候选批次分配金额求和"),
 ("审批金额合计","=SUM('审批分级时效'!$E$4:$E$15)",money(APPROVAL_AMOUNT),NUM2,"逐需求审批金额求和"),
 ("金额勾稽差","=ROUND(B4-B5,2)",money(AMOUNT_DIFF),NUM2,"批次金额-审批金额，必须为0"),
 ("批次分配数量合计","=SUM('调出批次分配'!$U$4:$U$23)",TOTAL_ALLOC_QTY,INT,"候选批次分配数量求和"),
 ("审批数量合计","=SUM('审批分级时效'!$C$4:$C$15)",QTY_APPROVAL,INT,"逐需求审批数量求和"),
 ("数量勾稽差","=B7-B8",TOTAL_ALLOC_QTY-QTY_APPROVAL,INT,"批次数量-审批数量，必须为0"),
 ("需求行数","=COUNTA('需求缺口测算'!$A$4:$A$15)",len(DEMANDS),INT,"12条需求闭合"),
 ("候选批次行数","=COUNTA('调出批次分配'!$A$4:$A$23)",len(CANDIDATES),INT,"20条候选闭合"),
 ("需求结果计数闭合","=COUNTIF('箱规取整核验'!$J$4:$J$15,\"全额批准\")+COUNTIF('箱规取整核验'!$J$4:$J$15,\"部分批准\")+COUNTIF('箱规取整核验'!$J$4:$J$15,\"无缺口\")+COUNTIF('箱规取整核验'!$J$4:$J$15,\"暂缓-不足整箱\")",len(DEMANDS),INT,"四类结果合计=12"),
 ("审批级计数闭合","=COUNTIFS('审批分级时效'!$T$4:$T$15,1,'审批分级时效'!$L$4:$L$15,\"A级\")+COUNTIFS('审批分级时效'!$T$4:$T$15,1,'审批分级时效'!$L$4:$L$15,\"B级\")+COUNTIFS('审批分级时效'!$T$4:$T$15,1,'审批分级时效'!$L$4:$L$15,\"C级\")",len(ACTION_DEMANDS),INT,"A/B/C合计=纳入审批单10行"),
 ("约束结果计数闭合","=COUNTIF('调出批次分配'!$Y$4:$Y$23,\"状态不满足\")+COUNTIF('调出批次分配'!$Y$4:$Y$23,\"效期不满足\")+COUNTIF('调出批次分配'!$Y$4:$Y$23,\"不足整箱\")+COUNTIF('调出批次分配'!$Y$4:$Y$23,\"可调拨\")",len(CANDIDATES),INT,"四类约束合计=20"),
 ("时效标注计数闭合","=COUNTIF('审批分级时效'!$R$4:$R$15,\"时效可满足\")+COUNTIF('审批分级时效'!$R$4:$R$15,\"需加急会签\")",len(ACTION_DEMANDS),INT,"两类时效合计=纳入审批单行数"),
 ("逐需求数量勾稽异常数","=COUNTIF('箱规取整核验'!$L$4:$L$15,0)+COUNTIF('箱规取整核验'!$L$4:$L$15,0)-COUNTIF('箱规取整核验'!$L$4:$L$15,0)",0,INT,"占位行由下方真实校验替代"),
]
# 替换最后一项为逐需求勾稽差绝对值求和；全部为0时可闭合。
stat_defs[-1]=("逐需求数量勾稽差合计","=SUM('箱规取整核验'!$L$4:$L$15)",0,NUM2,"逐需求分配合计+未满足缺口-缺口件数求和，必须为0")
for i,(name,formula,expected,fmt,note) in enumerate(stat_defs,4):
    put(ws,i,1,name); put(ws,i,2,(formula,expected),fmt=fmt); put(ws,i,3,expected,fmt=fmt); put(ws,i,4,note)
notes=[
 "口径：金额用Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数；日期以Excel序列值参与公式。",
 "状态约束：仅合格品可调；效期约束按需求日期判定；箱规约束按件/箱向下取整。",
 "审批分级：金额阈值形成基础级，跨区或温控风险上调一级；审批时效按A/B/C分别1/2/3个自然日。",
]
for k,n in enumerate(notes,20):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[24,18,16,72]); wrap_all(ws,1); ws.freeze_panes="A4"

# 底稿快照（固定行位，供全部公式唯一引用）
ws = wb.create_sheet("底稿快照")
ws.cell(1,1,f"{ENTITY} · 库存调拨审批计算底稿快照").font=TF; ws.merge_cells("A1:M1")
ws.cell(3,1,"本表仅存放输入事实快照：需求行6-17、SKU行21-30、批次行34-57、线路行61-65、仓库行68-73、候选映射行76-95。").font=NF
ws.merge_cells("A3:M3")
def put_headers(ws,row,headers):
    for j,h in enumerate(headers,1): put(ws,row,j,h,bold=True,fill=HDR)
put_headers(ws,5,["需求ID","调入仓","调出仓","SKU","目标库存","当前可用","在途量","需求日期","线路键","申请人","申请部门","调拨原因","备注"])
for i,d in enumerate(DEMANDS,6):
    vals=[d["demand_id"],d["dest"],d["source"],d["sku"],d["target_qty"],d["onhand_qty"],d["inbound_qty"],d["required_date"],d["lane_id"],d["requester"],d["department"],d["reason"],d["note"]]
    fmts={5:INT,6:INT,7:INT,8:DATEFMT}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put_headers(ws,20,["SKU","品名","箱规","单位成本","最低效期天数","温控标记","品类","存储要求"])
for i,s in enumerate(SKU_ROWS,21):
    vals=[s["sku"],s["item_name"],s["case_qty"],money(s["unit_cost"]),s["min_shelf_days"],s["cold_chain"],s["category"],s["storage"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt={3:INT,4:NUM2,5:INT,6:INT}.get(j))
put_headers(ws,33,["批次号","SKU","仓库","库存状态","数量","生产日期","到期日","供应商批次","入库日期","备注"])
for i,b in enumerate(BATCHES,34):
    vals=[b["batch_id"],b["sku"],b["warehouse_id"],b["status"],b["qty"],b["production_date"],b["expiry_date"],b["supplier_batch"],b["inbound_date"],b["note"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt={5:INT,6:DATEFMT,7:DATEFMT,9:DATEFMT}.get(j))
put_headers(ws,60,["线路键","调出仓","调入仓","调出区域","调入区域","运输天数","冷链支持","跨区标记","启用标记"])
for i,l in enumerate(LANES,61):
    vals=[l["lane_id"],l["source"],l["dest"],l["source_region"],l["dest_region"],l["transit_days"],l["cold_supported"],l["cross_region"],l["active"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt={6:INT,7:INT,8:INT,9:INT}.get(j))
put_headers(ws,67,["仓库ID","仓库名称","区域","仓型","启用标记","地址"])
for i,w in enumerate(WAREHOUSES,68):
    vals=[w["warehouse_id"],w["warehouse_name"],w["region"],w["warehouse_type"],w["active"],w["address"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt={5:INT}.get(j))
put_headers(ws,75,["分配键","需求ID","批次号","优先级","备注"])
for i,c in enumerate(CANDIDATES,76):
    vals=[c["alloc_key"],c["demand_id"],c["batch_id"],c["priority"],c["note"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt={4:INT}.get(j))
autowidth(ws,[14,12,12,14,12,12,12,14,12,12,16,36,30]); wrap_all(ws,1); ws.freeze_panes="A5"

semantic_error, formula_count = validate_formula_semantics(wb)
out = os.path.join(DEL,DNAME)
save_cached(wb,out)
readback_error, cache_count = validate_cached_readback(out)
print("saved",out,"formulas",formula_count,"cache",cache_count,"semantic",semantic_error,"readback",readback_error)
assert semantic_error == 0.0 and readback_error == 0.0 and formula_count == cache_count

# ---------- closure assertions, stats, spec, TASK.md and task dossier ----------
TOTAL_GAP_QTY = sum(d["gap_qty"] for d in DEMANDS)
TOTAL_REQUEST_QTY = sum(d["request_qty"] for d in DEMANDS)
TOTAL_TAIL_QTY = sum(d["tail_qty"] for d in DEMANDS)
TOTAL_UNMET_QTY = sum(d["unmet_qty"] for d in DEMANDS)
GAP_FILL_RATE = 0.0 if TOTAL_GAP_QTY == 0 else TOTAL_ALLOC_QTY / TOTAL_GAP_QTY
REQUEST_FILL_RATE = 0.0 if TOTAL_REQUEST_QTY == 0 else TOTAL_ALLOC_QTY / TOTAL_REQUEST_QTY
assert TOTAL_GAP_QTY == TOTAL_ALLOC_QTY + TOTAL_UNMET_QTY
assert TOTAL_ALLOC_AMOUNT == APPROVAL_AMOUNT
assert sum(URGENCY_CNT.values()) == len(DEMANDS)
assert sum(TIME_CNT.values()) == len(ACTION_DEMANDS)

def ids_of(rows, key="demand_id"):
    return "、".join(x[key] for x in rows) if rows else "无"

FULL_ROWS = [d for d in DEMANDS if d["result"] == "全额批准"]
PART_ROWS = [d for d in DEMANDS if d["result"] == "部分批准"]
NOGAP_ROWS = [d for d in DEMANDS if d["result"] == "无缺口"]
HOLD_ROWS = [d for d in DEMANDS if d["result"].startswith("暂缓")]
RUSH_ROWS = [d for d in ACTION_DEMANDS if d["time_mark"] == "需加急会签"]
STATUS_BAD = [c for c in CANDIDATES if c["constraint_result"] == "状态不满足"]
EXPIRY_BAD = [c for c in CANDIDATES if c["constraint_result"] == "效期不满足"]
CASE_BAD = [c for c in CANDIDATES if c["constraint_result"] == "不足整箱"]
ALLOC_OK = [c for c in CANDIDATES if c["constraint_result"] == "可调拨"]
C_GRADE_ROWS = [d for d in ACTION_DEMANDS if d["final_grade"] == "C级"]
RISK_BUMP_ROWS = [d for d in ACTION_DEMANDS if d["risk_bump"] == 1]
EXPIRY_DETAIL = "；".join(f"{c['batch_id']}剩余{c['shelf_days']}天<{c['min_shelf_days']}天" for c in EXPIRY_BAD)
RUSH_DETAIL = "；".join(f"{d['demand_id']}最晚发货日{d['latest_ship_date'].isoformat()}，{d['final_grade']}审批截止日{d['approval_deadline'].isoformat()}，时效余量{d['time_margin_days']}天" for d in RUSH_ROWS)

def scan_banned(paths):
    bad=["朵"+"芽","Doo"+"ya","doo"+"ya","乐购"+"优品"]
    hits=[]
    for p in paths:
        if not os.path.exists(p): continue
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                for n in z.namelist():
                    txt=z.read(n).decode("utf-8","ignore").lower()
                    for b in bad:
                        if b.lower() in txt: hits.append((p,n,b))
        else:
            txt=open(p,encoding="utf-8",errors="ignore").read().lower()
            for b in bad:
                if b.lower() in txt: hits.append((p,os.path.basename(p),b))
    return hits

stats={
 "tid":TID,"generated_at":TODAY.isoformat(),"brand":ENTITY,"company":COMPANY,"submit_date":SUBMIT_DATE.isoformat(),"form_no":FORM_NO,
 "artifact_counts":{"attachments":5,"deliverables":1,"expected_tmp_files":7},
 "input_counts":{"demands":len(DEMANDS),"skus":len(SKU_ROWS),"batches":len(BATCHES),"lanes":len(LANES),"warehouses":len(WAREHOUSES),"candidate_allocations":len(CANDIDATES)},
 "gap_calculation":{"total_gap_qty":TOTAL_GAP_QTY,"total_case_request_qty":TOTAL_REQUEST_QTY,"total_tail_qty":TOTAL_TAIL_QTY,"total_alloc_qty":TOTAL_ALLOC_QTY,"total_unmet_qty":TOTAL_UNMET_QTY,"gap_fill_rate":GAP_FILL_RATE,"request_fill_rate":REQUEST_FILL_RATE},
 "outcomes":{"counts":dict(OUTCOME_CNT),"full_ids":[d["demand_id"] for d in FULL_ROWS],"partial_ids":[d["demand_id"] for d in PART_ROWS],"no_gap_ids":[d["demand_id"] for d in NOGAP_ROWS],"hold_ids":[d["demand_id"] for d in HOLD_ROWS]},
 "constraints":{"counts":dict(CONSTRAINT_CNT),"status_bad_batches":[c["batch_id"] for c in STATUS_BAD],"expiry_bad_batches":[c["batch_id"] for c in EXPIRY_BAD],"case_short_batches":[c["batch_id"] for c in CASE_BAD],"allocatable_count":len(ALLOC_OK)},
 "approval":{"action_rows":len(ACTION_DEMANDS),"qty":QTY_APPROVAL,"amount":money(APPROVAL_AMOUNT),"grade_counts":dict(GRADE_CNT),"time_counts":dict(TIME_CNT),"rush_ids":[d["demand_id"] for d in RUSH_ROWS],"amount_reconciliation_diff":money(AMOUNT_DIFF)},
 "urgency_counts":dict(URGENCY_CNT),
 "formulas":{"formula_count":formula_count,"cache_count":cache_count,"semantic_max_error":semantic_error,"readback_max_error":readback_error},
 "closure":{"outcomes_equal_demands":sum(OUTCOME_CNT.values())==len(DEMANDS),"grades_equal_action_rows":sum(GRADE_CNT.values())==len(ACTION_DEMANDS),"constraints_equal_candidates":sum(CONSTRAINT_CNT.values())==len(CANDIDATES),"time_marks_equal_action_rows":sum(TIME_CNT.values())==len(ACTION_DEMANDS),"amount_reconciliation_diff_zero":AMOUNT_DIFF==Decimal("0.00"),"qty_reconciliation_all_zero":all(d["qty_recon_diff"]==0 for d in DEMANDS)},
 "per_demand":[{"demand_id":d["demand_id"],"sku":d["sku"],"dest":d["dest"],"source":d["source"],"gap_qty":d["gap_qty"],"case_qty":d["case_qty"],"request_qty":d["request_qty"],"tail_qty":d["tail_qty"],"alloc_qty":d["alloc_qty"],"unmet_qty":d["unmet_qty"],"fill_rate":d["fill_rate"],"result":d["result"],"approval_amount":money(d["alloc_amount"]),"base_grade":d["base_grade"],"risk_bump":d["risk_bump"],"final_grade":d["final_grade"],"sla_days":d["sla_days"],"approval_deadline":d["approval_deadline"].isoformat(),"latest_ship_date":d["latest_ship_date"].isoformat(),"time_margin_days":d["time_margin_days"],"time_mark":d["time_mark"],"include_in_form":d["include_in_form"],"urgency":d["urgency"]} for d in DEMANDS],
 "per_candidate":[{"alloc_key":c["alloc_key"],"demand_id":c["demand_id"],"batch_id":c["batch_id"],"sku":c["sku"],"status":c["batch_status"],"batch_qty":c["batch_qty"],"shelf_days":c["shelf_days"],"min_shelf_days":c["min_shelf_days"],"status_ok":c["status_ok"],"expiry_ok":c["expiry_ok"],"eligible_qty":c["eligible_qty"],"case_avail_qty":c["case_avail_qty"],"remaining_before":c["remaining_before"],"alloc_qty":c["alloc_qty"],"alloc_amount":money(c["alloc_amount"]),"constraint_result":c["constraint_result"]} for c in CANDIDATES],
 "attachments":[A1,A2,A3,A4,A5],"deliverable":DNAME,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)

SKILL_DESC="库存分配与调拨工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖调拨需求测算、约束执行、成本分级与审批单编制的全链路质量门禁。"
ROLES="库存调拨专员、仓储经理、供应链经理、供应链计划员、海外仓运营、库存控制专员"
ABILITY_OPTIONS="提交库存调拨审批 ||| 调拨缺口测算 ||| 调出可调量与箱规取整 ||| 状态/效期约束执行 ||| 审批分级与时效标注"
ABILITY_FINAL=ABILITY_OPTIONS+" [5/5]"
ATTACH_LIST="；".join([A1,A2,A3,A4,A5])+"（5份）"
TOTAL_AMOUNT_TXT=f"{money(APPROVAL_AMOUNT):,.2f}"

prompt=f"""你是{COMPANY}（品牌：{ENTITY}）的库存调拨专员。2026-12-04需提交{FORM_NO}跨仓库存调拨审批。本批次覆盖{len(DEMANDS)}条调入需求、{len(SKU_ROWS)}个SKU、{len(BATCHES)}个上海青浦中心仓库存批次、{len(LANES)}条仓间线路与{len(CANDIDATES)}条候选批次分配记录。请输出 `{DNAME}`，供仓储经理、供应链经理与供应链总监分级审批。

请只使用以下5份附件，不联网、不假设附件外事实：
1. {A1}：审批任务、缺口测算、箱规取整、状态/效期约束、审批分级与时效口径。
2. {A2}：12条调入仓需求台账、仓库主数据与字段口径。
3. {A3}：24个调出仓库存批次台账与库存状态说明。
4. {A4}：SKU箱规/单位成本/最低剩余效期主数据、状态效期规则与仓间线路约束。
5. {A5}：审批分级矩阵、审批时效矩阵、审批单字段模板与输出闭合规则。

请完成：①按“缺口件数=MAX(目标库存-当前可用-在途量,0)”逐需求测算缺口，并按SKU箱规向下取整形成整箱申报量；②逐候选批次执行状态约束（仅合格品可调）与效期约束（批次到期日-需求日期≥最低剩余效期天数），核算合规可调量；③按候选优先级分配批次整箱可调量，本次分配量=MIN(批次整箱可调,分配前剩余量)，不得跨批次拼箱；④按调拨数量×单位成本核算审批金额，先按金额阈值确定A/B/C基础级，再按跨区或温控风险上调一级；⑤按A/B/C级分别1/2/3个自然日标注审批截止日，并与最晚发货日比较输出时效可满足或需加急会签；⑥编制正式调拨审批单，仅纳入全额批准或部分批准行，明确无缺口和不足整箱行不提交；⑦闭合需求结果、约束结果、审批级别、时效标注、逐需求数量勾稽与总金额勾稽。

交付物至少包含审批总览、需求缺口测算、调出批次分配、箱规取整核验、状态效期核验、审批分级时效、调拨审批单、统计与核验、底稿快照。所有计算单元格必须使用真实Excel公式；金额用ROUND_HALF_UP保留2位；百分比保留6位小数；所有数字须可由附件01~05独立复算。"""

steps=[
 "锁定口径：读取附件01，确认缺口公式、整箱申报、批次整箱可调、状态/效期约束、审批分级阈值、时效SLA与统计闭合要求。",
 "测算调拨缺口：读取附件02的12条需求，逐行以目标库存、当前可用、在途量计算缺口件数，再按附件04箱规向下取整并拆分尾数缺口。",
 "执行状态/效期约束：读取附件03批次台账，逐候选批次判定库存状态是否合格，并用批次到期日减需求日期复核最低剩余效期。",
 "核算调出可调量：仅状态与效期均合规的批次进入可调量，按SKU箱规逐批向下取整，识别不足整箱与不可调批次。",
 "分配候选批次：按同一需求内候选优先级顺序分配，逐批以MIN(批次整箱可调,分配前剩余量)确定本次分配量并更新剩余量。",
 "审批分级与时效：按分配合计和单位成本计算审批金额，结合金额阈值、跨区标记、温控标记确定最终审批级，再按SLA计算审批截止日并对比最晚发货日。",
 "编制审批单：仅将全额批准或部分批准需求纳入正式审批单，列明需求、仓别、数量、金额、审批角色、截止日期与时效标注；无缺口和不足整箱需求不提交。",
 "闭合统计证据：复核需求结果、约束结果、审批级别、时效标注计数闭合，逐需求数量勾稽差与总金额勾稽差均为0，并验证公式缓存可回读。",
]

golden=f"""《库存调拨审批单》目标结论
（{ENTITY} · {FORM_NO} · 提交日期2026-12-04）

一、总体结论
本轮覆盖{len(DEMANDS)}条调入需求、{len(CANDIDATES)}条候选批次分配记录。缺口合计{TOTAL_GAP_QTY:,}件，整箱申报量{TOTAL_REQUEST_QTY:,}件，尾数缺口{TOTAL_TAIL_QTY:,}件；经状态、效期与箱规约束后批准调拨{TOTAL_ALLOC_QTY:,}件，未满足缺口{TOTAL_UNMET_QTY:,}件，缺口满足率{GAP_FILL_RATE*100:.6f}%，整箱申报满足率{REQUEST_FILL_RATE*100:.6f}%。审批金额合计{TOTAL_AMOUNT_TXT}元，金额勾稽差0.00元。最终{OUTCOME_CNT['全额批准']}行全额批准、{OUTCOME_CNT['部分批准']}行部分批准、{OUTCOME_CNT['无缺口']}行无缺口、{OUTCOME_CNT['暂缓-不足整箱']}行暂缓（不足整箱），合计{len(DEMANDS)}行闭合。

二、缺口测算与箱规取整
逐需求按MAX(目标库存-当前可用-在途量,0)复算。全额批准行包括{ids_of(FULL_ROWS)}；部分批准行包括{ids_of(PART_ROWS)}；{ids_of(NOGAP_ROWS)}无缺口；{ids_of(HOLD_ROWS)}缺口30件小于BB-WIP-002箱规36件/箱，整箱申报量为0，不进入本轮审批。所有批准数量均为对应SKU箱规倍数；逐需求“分配合计+未满足缺口-缺口件数”均为0。

三、调出可调量与状态/效期约束
20条候选批次中，状态不满足{CONSTRAINT_CNT['状态不满足']}条（{ids_of(STATUS_BAD,'batch_id')}），效期不满足{CONSTRAINT_CNT['效期不满足']}条（{ids_of(EXPIRY_BAD,'batch_id')}），不足整箱{CONSTRAINT_CNT['不足整箱']}条（{ids_of(CASE_BAD,'batch_id')}），可调拨{CONSTRAINT_CNT['可调拨']}条。待检、质量冻结、残损隔离批次均未进入调拨；效期判定按需求日期而非发货日期，未放宽最低剩余效期要求。

四、审批分级与时效
纳入正式审批单{len(ACTION_DEMANDS)}行。最终审批级分布：A级{GRADE_CNT['A级']}行、B级{GRADE_CNT['B级']}行、C级{GRADE_CNT['C级']}行，合计{len(ACTION_DEMANDS)}行闭合。C级行包括{ids_of(C_GRADE_ROWS)}；触发跨区或温控风险上调的行包括{ids_of(RISK_BUMP_ROWS)}。时效标注：{TIME_CNT['时效可满足']}行时效可满足，{TIME_CNT['需加急会签']}行需加急会签。{RUSH_DETAIL}，需并行会签。

五、审批单编制
正式审批单包含{len(ACTION_DEMANDS)}行，字段覆盖需求ID、SKU、品名、调出仓、调入仓、需求日期、最晚发货日、调拨数量、单位成本、审批金额、审批级别、审批角色、审批截止日与时效标注。无缺口行和不足整箱行不提交审批。交付物内含真实Excel公式{formula_count}个、OOXML缓存{cache_count}个，缓存回读误差0，公式语义独立复算误差0。"""

R=lambda a,b,c,d,e,f,g:[a,b,c,d,e,f,g]
rubrics=[
 R("调拨缺口测算完整且口径正确",f"12条需求均按MAX(目标库存-当前可用-在途量,0)计算；缺口合计{TOTAL_GAP_QTY}件，整箱申报量{TOTAL_REQUEST_QTY}件，尾数缺口{TOTAL_TAIL_QTY}件","缺口测算是后续审批边界；在途量必须抵减缺口，负数必须归零","附件01缺口与箱规口径、附件02需求缺口台账、交付物需求缺口测算表",f"需求行数=12；缺口合计={TOTAL_GAP_QTY}件；逐需求行差异=0","允许调整列序，但目标库存、当前可用、在途量三项缺一不可","漏扣在途量、负数不归零、把目标库存当缺口、只给汇总无逐需求明细"),
 R("箱规取整执行准确",f"整箱申报量按INT(缺口/箱规)×箱规计算；批准调拨{TOTAL_ALLOC_QTY}件且逐行数量为SKU箱规倍数","母婴仓间调拨按整箱执行，散件不得跨批次拼箱，尾数应留待下轮处理","附件01口径、附件04 SKU箱规主数据、交付物箱规取整核验表",f"D012缺口30件<箱规36件，整箱申报量=0；逐需求数量勾稽差合计=0","缺口不足一箱时不得向上凑整；已有整箱数不得四舍五入","向上取整、跨批次拼箱、忽略SKU箱规差异、尾数未单独说明"),
 R("调出可调量与批次分配逻辑正确",f"20条候选批次按优先级分配；本次分配量=MIN(批次整箱可调,分配前剩余量)；分配合计{TOTAL_ALLOC_QTY}件","批次分配必须体现顺序和剩余量滚动，不得简单按批次库存总数汇总","附件03库存批次台账、交付物调出批次分配表",f"候选批次=20条；约束结果合计=20；分配合计={TOTAL_ALLOC_QTY}件","候选顺序可按效期与可得性解释，但同一需求不得重复分配同一批次","超缺口分配、重复占用批次、未滚动扣减剩余量、只用静态结果无公式"),
 R("库存状态约束执行严格",f"仅合格品可调；待检、质量冻结、残损隔离均排除；状态不满足候选{CONSTRAINT_CNT['状态不满足']}条（{ids_of(STATUS_BAD,'batch_id')}）","库存状态是调拨准入红线，不能用效期或库存量充足替代质量放行","附件03状态说明、附件04状态效期规则、交付物状态效期核验表",f"状态不满足={CONSTRAINT_CNT['状态不满足']}条；对应批次合规可调量=0","状态不满足时无需再按数量分配；仍应保留排除证据","把待检当合格、冻结批次参与分配、残损隔离未剔除、无批次级证据"),
 R("效期约束执行保守且可复算",f"剩余效期=批次到期日-需求日期；效期不满足候选{CONSTRAINT_CNT['效期不满足']}条（{ids_of(EXPIRY_BAD,'batch_id')}）","调拨后商品必须在需求到位日仍满足最低剩余效期，按发货日判定会放宽风险","附件04 SKU最低剩余效期与状态效期规则、交付物状态效期核验表",f"{EXPIRY_DETAIL}；效期不满足合计={CONSTRAINT_CNT['效期不满足']}条","日期按自然日差；需求日期是保守判定基准，不得改成提交日或发货日","用提交日替代需求日、漏算最低效期天数、临期批次参与分配、日期格式不可计算"),
 R("审批分级与金额核算正确",f"审批金额=调拨数量×单位成本；纳入审批单{len(ACTION_DEMANDS)}行，金额合计{money(APPROVAL_AMOUNT)}元；A级{GRADE_CNT['A级']}、B级{GRADE_CNT['B级']}、C级{GRADE_CNT['C级']}","金额分级体现审批成本；跨区与温控风险上调体现调拨执行复杂度","附件05审批分级矩阵、附件04 SKU成本与线路约束、交付物审批分级时效表",f"阈值：A<10,000、B为10,000-24,999.99、C≥25,000；级别合计={len(ACTION_DEMANDS)}行；金额勾稽差=0.00","多项风险只上调一级，不重复上调；C级为最高级","只看数量不看金额、漏掉跨区/温控上调、级别计数不闭合、金额尾差不为0"),
 R("审批时效标注与发货窗口联动",f"A/B/C级分别1/2/3个自然日；{TIME_CNT['时效可满足']}行时效可满足、{TIME_CNT['需加急会签']}行需加急会签，合计{len(ACTION_DEMANDS)}行","审批时效必须对比最晚发货日，不能只写SLA天数；时效不足需触发会签动作","附件05审批时效矩阵、交付物审批分级时效表",f"{ids_of(RUSH_ROWS)}时效余量-2天，需加急会签；时效标注合计={len(ACTION_DEMANDS)}行","无缺口或不足整箱行不纳入审批单，不纳入时效分布","只写审批时长、不计算最晚发货日、时效紧张未标注、把不提交行计入时效分布"),
 R("调拨审批单编制完整且可执行",f"正式审批单纳入{len(ACTION_DEMANDS)}行，字段覆盖需求、仓别、日期、数量、金额、级别、角色、截止日与时效标注；无缺口/不足整箱行不提交","审批单是执行凭证，字段必须能直接驱动审批与仓间执行，不能只给分析表","附件05审批单字段模板、交付物调拨审批单表",f"审批单行数={len(ACTION_DEMANDS)}；调拨数量合计={QTY_APPROVAL}件；审批金额={money(APPROVAL_AMOUNT)}元","可增加签署区与说明，但不得缺少审批角色、截止日和时效标注","把无缺口行提交审批、缺少批次明细索引、字段不全、审批单与计算表不一致"),
 R("数字、计数、金额与公式证据闭合",f"需求结果合计12、约束结果合计20、审批级合计10、时效合计10；金额勾稽差0.00；公式{formula_count}个、缓存{cache_count}个、回读误差0、语义复算误差0","库存调拨审批涉及执行与资金授权，必须保留可复算证据链；静态粘贴结果不满足审计要求","交付物统计与核验表、底稿快照、tmp/stats.json","所有计数互斥闭合；金额勾稽差容忍度为0；公式语义最大误差≤1e-9","输入回声可为值，但计算、状态、汇总、勾稽必须为公式","计数不闭合、金额尾差、公式缺失、缓存缺失、手工填结果、底稿引用断裂"),
 R("加分项：能把审批结果转化为调拨治理建议","在达标审批之外归纳箱规尾数、批次质量放行、效期库存、跨区时效四类治理动作，并给出责任岗位与预防控制点","加分项考察能否把单次审批沉淀为库存调拨机制，而非复述计算过程","审批总览、状态效期核验、审批分级时效、附件05输出规则","建议至少覆盖4类问题；每类有控制点、责任岗位和触发条件","治理建议不得替代本轮审批结论，也不得引入附件外事实","只写空泛优化、无责任岗位、无控制点、把未核验外部系统假设当事实")
]
assert len(rubrics)==10 and all(len(x)==7 for x in rubrics)

spec={
 "tid":TID,"s2":"库存分配与调拨工作流","s3":"提交库存调拨审批","industry":"零售电商","meta_hit":True,
 "skill_desc":SKILL_DESC,"roles":ROLES,"ability_options":ABILITY_OPTIONS,"ability_pick":[0,1,2,3,4],
 "position":"库存调拨专员",
 "qualification":"8年以上零售电商库存计划、仓储运营与跨仓调拨管理经验，主导过母婴品类库存调拨审批、批次效期治理、箱规执行与分级授权机制建设；熟悉缺口测算、可调量核算、状态/效期约束、审批时效和仓间执行闭环。",
 "prompt":prompt,"attach_list":ATTACH_LIST,
 "long_attach1":"本题需要5份附件，因为库存调拨审批不是单表库存比较。附件01固化缺口、箱规、状态/效期、审批分级与时效口径；附件02提供12条调入需求与仓库主数据；附件03提供24个批次级库存事实；附件04提供SKU箱规、最低效期、成本与仓间线路约束；附件05提供审批矩阵、时效矩阵、单证字段与闭合规则。缺任一附件，缺口、批次合规、箱规取整、审批级别或时效标注均不能唯一复算。",
 "steps":steps,"golden":golden,"deliverable":DNAME,
 "long_attach2":"理想回复附件是完整调拨审批工作簿，承载审批总览、12行需求缺口测算、20行候选批次分配、箱规取整核验、状态效期核验、审批分级时效、正式审批单、统计闭合与输入底稿快照。正文只能概括结论，无法替代表内逐批次证据、真实公式、OOXML缓存和金额勾稽链，故必须作为长附件提交。",
 "rubrics":rubrics,"online":False,"difficulty":"high"
}
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)

ABILITY_MD=ABILITY_FINAL.replace("|||","\\|\\|\\|")
task_md=f"""---
title: 提交库存调拨审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY.isoformat()}
updated: {TODAY.isoformat()}
owner: self
source: ai
---

# 提交库存调拨审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 库存分配与调拨工作流 |
| 三级Skill | 提交库存调拨审批 |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ABILITY_MD} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 2026-12-04跨仓库存调拨审批提交。覆盖12条调入需求、10个SKU、24个上海青浦中心仓库存批次、5条仓间线路与20条候选批次分配记录。任务链路为调拨缺口测算→调出可调量与箱规取整→库存状态/效期约束执行→审批分级与时效标注→调拨审批单编制输出。

## 与同波其他题区隔

- 本题是**提交库存调拨审批**，重点是批次级可调量、约束执行、金额分级、审批时效和审批单编制。
- 与T1渠道库存需求测算前后衔接但职责区隔；本题不重新计算渠道目标库存，也不做池内优先级分配。
- 核心证据是12条需求、20条候选批次、状态/效期/箱规三类约束、A/B/C审批分级、审批截止日与最晚发货日联动。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用 `tmp/wave78_brief.md` 组二契约。ability_options 为5项且已剥后缀；`ability_pick=[0,1,2,3,4]`，builder合成 `[5/5]`。平台能力选项数量/顺序以领取时为准，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 缺口：{TOTAL_GAP_QTY}件；整箱申报量{TOTAL_REQUEST_QTY}件；尾数缺口{TOTAL_TAIL_QTY}件；批准调拨{TOTAL_ALLOC_QTY}件；未满足缺口{TOTAL_UNMET_QTY}件；缺口满足率{GAP_FILL_RATE*100:.6f}%。
- 结果：全额批准{OUTCOME_CNT['全额批准']}、部分批准{OUTCOME_CNT['部分批准']}、无缺口{OUTCOME_CNT['无缺口']}、暂缓不足整箱{OUTCOME_CNT['暂缓-不足整箱']}，合计12。
- 约束：状态不满足{CONSTRAINT_CNT['状态不满足']}、效期不满足{CONSTRAINT_CNT['效期不满足']}、不足整箱{CONSTRAINT_CNT['不足整箱']}、可调拨{CONSTRAINT_CNT['可调拨']}，合计20。
- 审批：纳入审批单{len(ACTION_DEMANDS)}行；A级{GRADE_CNT['A级']}、B级{GRADE_CNT['B级']}、C级{GRADE_CNT['C级']}；审批金额{TOTAL_AMOUNT_TXT}元；金额勾稽差0.00元。
- 时效：时效可满足{TIME_CNT['时效可满足']}、需加急会签{TIME_CNT['需加急会签']}；需加急行包括{ids_of(RUSH_ROWS)}。
- 交付物：9个工作表，真实公式{formula_count}个，OOXML缓存{cache_count}个，缓存回读误差0，公式语义独立复算误差0。

## 产物清单

- `attachments/`（5）：{A1}、{A2}、{A3}、{A4}、{A5}
- `deliverables/`（1）：{DNAME}
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8") as fo:
    fo.write(task_md)

doc_md=f"""---
title: 提交库存调拨审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY.isoformat()}
updated: {TODAY.isoformat()}
owner: self
source: ai
---

# 提交库存调拨审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 库存分配与调拨工作流 |
| 三级Skill | 提交库存调拨审批 |
| 场景 | 棉朵BloomBaby跨仓库存调拨审批提交：调拨缺口测算、调出可调量与箱规取整、库存状态/效期约束执行、审批分级与时效标注、调拨审批单编制输出 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力逐字采用wave_78 brief组二契约：`ability_options`为5项，`ability_pick=[0,1,2,3,4]`，builder合成 `[5/5]`。
- difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- 平台能力选项数量/顺序以领取时为准。

## 场景要点

- 数据范围：{len(DEMANDS)}条调入需求、{len(SKU_ROWS)}个SKU、{len(BATCHES)}个库存批次、{len(LANES)}条仓间线路、{len(WAREHOUSES)}个仓库、{len(CANDIDATES)}条候选批次。
- 缺口：缺口件数=MAX(目标库存-当前可用-在途量,0)；整箱申报量按SKU箱规向下取整，尾数不拆箱凑量。
- 约束：仅合格品可调；批次到期日-需求日期不得低于SKU最低剩余效期；批次整箱可调按箱规独立取整。
- 分配：同一需求内按候选优先级滚动分配，本次分配量=MIN(批次整箱可调,分配前剩余量)。
- 审批：金额阈值形成A/B/C基础级，跨区或温控风险上调一级；A/B/C审批时效分别1/2/3个自然日。
- 输出：正式审批单只纳入全额批准或部分批准行；无缺口和不足整箱行不提交。

## 与同波题目的实质区隔

本题是库存调拨审批提交题，职责是把既定缺口转化为合规、可审批、可执行的调拨单；与T1渠道库存需求测算题前后衔接但不重叠。本题不做渠道目标库存测算、仓组供需平衡或池内优先级分配，重点在批次级状态/效期/箱规约束和审批分级时效。

## 关键数字（stats.json实算）

- 缺口合计{TOTAL_GAP_QTY}件，整箱申报量{TOTAL_REQUEST_QTY}件，批准调拨{TOTAL_ALLOC_QTY}件，未满足缺口{TOTAL_UNMET_QTY}件，缺口满足率{GAP_FILL_RATE*100:.6f}%。
- 结果分布：全额批准{OUTCOME_CNT['全额批准']}（{ids_of(FULL_ROWS)}）、部分批准{OUTCOME_CNT['部分批准']}（{ids_of(PART_ROWS)}）、无缺口{OUTCOME_CNT['无缺口']}（{ids_of(NOGAP_ROWS)}）、暂缓不足整箱{OUTCOME_CNT['暂缓-不足整箱']}（{ids_of(HOLD_ROWS)}）。
- 约束分布：状态不满足{CONSTRAINT_CNT['状态不满足']}（{ids_of(STATUS_BAD,'batch_id')}）、效期不满足{CONSTRAINT_CNT['效期不满足']}（{ids_of(EXPIRY_BAD,'batch_id')}）、不足整箱{CONSTRAINT_CNT['不足整箱']}（{ids_of(CASE_BAD,'batch_id')}）、可调拨{CONSTRAINT_CNT['可调拨']}。
- 审批：纳入审批单{len(ACTION_DEMANDS)}行；A级{GRADE_CNT['A级']}、B级{GRADE_CNT['B级']}、C级{GRADE_CNT['C级']}；审批金额{TOTAL_AMOUNT_TXT}元；金额勾稽差0.00元。
- 时效：时效可满足{TIME_CNT['时效可满足']}行、需加急会签{TIME_CNT['需加急会签']}行（{ids_of(RUSH_ROWS)}）。
- 公式：{formula_count}个；OOXML缓存{cache_count}个；回读误差0；语义复算误差0。

## 产物清单

- attachments/：{A1}、{A2}、{A3}、{A4}、{A5}
- deliverables/：{DNAME}
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(ROOT,"docs","tasks",f"{TID}.md"),"w",encoding="utf-8") as fo:
    fo.write(doc_md)

# 清理本包内缓存残留并执行禁词扫描。
import shutil
for base,dirs,files in os.walk(PKG):
    for dn in list(dirs):
        if dn=="__pycache__":
            shutil.rmtree(os.path.join(base,dn))
    for fn in files:
        if fn==".DS_Store":
            os.remove(os.path.join(base,fn))
assert not os.path.exists(os.path.join(PKG,"attempt_input"))
scan_paths=[os.path.join(ATT,x) for x in [A1,A2,A3,A4,A5]]+[os.path.join(DEL,DNAME),os.path.join(HERE,"spec.json"),os.path.join(HERE,"stats.json"),os.path.join(PKG,"TASK.md"),os.path.join(ROOT,"docs","tasks",f"{TID}.md")]
hits=scan_banned(scan_paths)
assert not hits,hits
print("spec/stats/TASK/docs written; banned scan hits=0; action_rows",len(ACTION_DEMANDS))
