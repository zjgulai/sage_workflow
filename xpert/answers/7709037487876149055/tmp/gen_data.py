#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037487876149055 关闭采购订单（棉朵BloomBaby 18张PO生命周期末端关闭评估）。"""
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

TID = "7709037487876149055"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 11, 30)
INDUSTRY = "零售电商"
S2 = "采购订单管理工作流"
S3 = "关闭采购订单"
SKILL_DESC = "采购订单管理工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖采购需求确认、订单创建、审批提交、供应商确认、到货跟踪与订单关闭的全生命周期管理。"
ROLES = "采购专员、采购经理、供应链计划专员、品类采购"
ABILITY = "PO剩余量与状态盘点 ||| 覆盖周数与库存阈值判定 ||| 关闭规则适用 ||| 预付款核销测算 ||| 关闭审批分级 ||| 状态机迁移处理 [4/6]"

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

TAIL_ABS_QTY = 10
TAIL_PCT = Decimal("0.01")
LONG_OVERDUE_DAYS = 45
NO_MOVEMENT_DAYS = 30
L3_WRITEOFF_THRESHOLD = Decimal("1000.00")
L4_WRITEOFF_THRESHOLD = Decimal("3000.00")

# po, sku, 商品, 品类, 供应商, 采购员, 下单日, 承诺交期, 当前状态, 订购数量, 单价,
# 预付金额, 供应商确认可退, 质控冻结数量, 现有库存, 其他在途, 周均需求, 最低覆盖, 目标覆盖,
# 到货事件((日期,数量),...)
PO_ROWS = [
    ("PO-260901", "SKU-001", "婴儿纸尿裤M码", "快消耗材", "上海云棉供应链有限公司", "王倩", "2026-09-20", "2026-11-01", "到货完成", 1200, "18.60", "0.00", "0.00", 0, 3400, 800, 500, 6, 8, (("2026-10-05", 700), ("2026-10-28", 500))),
    ("PO-260902", "SKU-002", "宽口径奶瓶240ml", "喂养用品", "苏州贝安婴童用品有限公司", "李明", "2026-09-10", "2026-10-25", "到货完成", 800, "42.00", "5040.00", "0.00", 0, 1500, 400, 300, 4, 6, (("2026-10-02", 500), ("2026-10-18", 300))),
    ("PO-260903", "SKU-003", "婴儿手口湿巾80抽", "快消耗材", "宁波柔洁日用品有限公司", "赵磊", "2026-08-25", "2026-10-05", "到货完成", 1500, "9.80", "2940.00", "0.00", 0, 3500, 900, 800, 6, 8, (("2026-09-20", 900), ("2026-10-01", 600))),
    ("PO-260904", "SKU-004", "婴童纯棉连体衣", "服饰纺织", "杭州小舟针织有限公司", "陈晨", "2026-09-15", "2026-10-30", "到货完成", 600, "65.00", "0.00", "0.00", 0, 1050, 300, 180, 5, 7, (("2026-10-10", 300), ("2026-10-25", 300))),
    ("PO-260905", "SKU-005", "婴儿纯棉柔巾", "快消耗材", "无锡晨风纺织有限公司", "周敏", "2026-09-01", "2026-10-25", "到货完成", 1000, "24.50", "4900.00", "0.00", 0, 4300, 1200, 650, 6, 8, (("2026-09-25", 600), ("2026-10-12", 400))),
    ("PO-260906", "SKU-006", "婴儿酵素洗衣液", "洗护用品", "广州澄净洗护用品有限公司", "郑浩", "2026-10-05", "2026-11-05", "部分到货", 1000, "18.50", "3700.00", "25.00", 0, 1280, 400, 260, 4, 6, (("2026-10-25", 600), ("2026-11-08", 392))),
    ("PO-260907", "SKU-007", "婴儿纱布浴巾", "服饰纺织", "南通暖芯家纺有限公司", "王倩", "2026-10-12", "2026-11-08", "部分到货", 600, "42.00", "7560.00", "50.00", 0, 850, 200, 140, 5, 7, (("2026-11-01", 400), ("2026-11-12", 195))),
    ("PO-260908", "SKU-008", "婴儿细轴棉签", "快消耗材", "上海辰芯卫生用品有限公司", "李明", "2026-09-28", "2026-11-02", "部分到货", 2000, "12.80", "5120.00", "30.00", 0, 4700, 1200, 700, 6, 8, (("2026-10-20", 1200), ("2026-11-06", 785))),
    ("PO-260909", "SKU-009", "儿童硅胶餐具套装", "喂养用品", "台州启萌餐具制造有限公司", "赵磊", "2026-10-08", "2026-11-12", "部分到货", 900, "55.00", "0.00", "0.00", 0, 1040, 360, 220, 4, 6, (("2026-11-02", 500), ("2026-11-16", 391))),
    ("PO-260910", "SKU-010", "宝宝舒缓面霜", "洗护用品", "湖州植护生物科技有限公司", "陈晨", "2026-10-01", "2026-11-06", "部分到货", 1200, "22.00", "6600.00", "50.00", 0, 940, 210, 180, 4, 6, (("2026-10-28", 700), ("2026-11-10", 489))),
    ("PO-260911", "SKU-011", "婴儿护臀膏", "洗护用品", "金华康肤日用品有限公司", "周敏", "2026-08-05", "2026-09-15", "延期欠交", 1000, "16.00", "5600.00", "3500.00", 0, 800, 200, 150, 4, 6, (("2026-08-30", 180), ("2026-09-20", 120))),
    ("PO-260912", "SKU-012", "婴儿恒温睡袋", "服饰纺织", "苏州眠趣纺织有限公司", "郑浩", "2026-07-20", "2026-08-30", "延期欠交", 800, "35.00", "11200.00", "5300.00", 0, 700, 200, 120, 5, 7, (("2026-08-10", 120), ("2026-09-05", 80))),
    ("PO-260913", "SKU-013", "一次性溢乳垫", "妈妈用品", "上海馨悦护理用品有限公司", "王倩", "2026-08-10", "2026-09-25", "延期欠交", 1500, "12.00", "8100.00", "4800.00", 0, 1350, 350, 260, 4, 6, (("2026-09-01", 300), ("2026-10-01", 200))),
    ("PO-260914", "SKU-014", "婴儿床品套件", "服饰纺织", "青岛云朵家居用品有限公司", "李明", "2026-07-15", "2026-08-20", "延期欠交", 700, "58.00", "14210.00", "9000.00", 0, 530, 150, 90, 5, 7, (("2026-08-01", 120), ("2026-08-30", 80))),
    ("PO-260915", "SKU-015", "产妇护理垫", "妈妈用品", "杭州亲护母婴用品有限公司", "赵磊", "2026-10-01", "2026-11-05", "部分到货", 1000, "19.80", "5940.00", "0.00", 0, 1200, 300, 300, 4, 6, (("2026-10-25", 400), ("2026-11-08", 300))),
    ("PO-260916", "SKU-016", "婴儿安抚奶嘴", "喂养用品", "温州安哺塑胶制品有限公司", "陈晨", "2026-08-20", "2026-09-30", "延期欠交", 900, "31.00", "8370.00", "0.00", 0, 1100, 400, 400, 4, 6, (("2026-09-10", 300), ("2026-10-05", 200))),
    ("PO-260917", "SKU-017", "婴儿推车坐垫", "服饰纺织", "东莞途安婴童用品有限公司", "周敏", "2026-10-10", "2026-11-10", "部分到货", 600, "45.00", "8100.00", "100.00", 0, 1050, 300, 300, 5, 7, (("2026-11-01", 350), ("2026-11-15", 242))),
    ("PO-260918", "SKU-018", "哺乳内衣", "妈妈用品", "广州柔依服饰有限公司", "郑浩", "2026-08-01", "2026-09-10", "质量冻结", 1100, "28.00", "9240.00", "0.00", 20, 900, 192, 210, 4, 6, (("2026-08-20", 350), ("2026-09-20", 250))),
]

CLOSE_LABELS = {
    "R1全量到货": "建议关闭-全量到货",
    "R2尾差容忍": "建议关闭-尾差核销",
    "R3长期欠交": "建议关闭-欠交终止",
}
TARGET_STATES = {
    "R1全量到货": "已关闭-全量到货",
    "R2尾差容忍": "已关闭-尾差核销",
    "R3长期欠交": "已关闭-欠交终止",
}


def coverage_grade(coverage, minimum, target):
    if coverage >= target:
        return "覆盖充足"
    if coverage >= minimum:
        return "覆盖达标"
    return "覆盖不足"


def closure_facts(po):
    if po["remaining_qty"] == 0:
        return "R1全量到货", CLOSE_LABELS["R1全量到货"], "—"
    if po["quality_hold"] > 0:
        return "不适用-保持执行", "暂不关闭", "质控冻结待处理"
    if po["remaining_qty"] <= po["tail_limit"] and po["coverage"] >= po["min_cov"]:
        return "R2尾差容忍", CLOSE_LABELS["R2尾差容忍"], "—"
    if (po["days_overdue"] >= LONG_OVERDUE_DAYS
            and po["days_since_receipt"] >= NO_MOVEMENT_DAYS
            and po["coverage"] >= po["min_cov"]):
        return "R3长期欠交", CLOSE_LABELS["R3长期欠交"], "—"
    reason = "库存覆盖不足" if po["coverage"] < po["min_cov"] else "欠交未达关闭条件"
    return "不适用-保持执行", "暂不关闭", reason


def approval_level(rule, close_flag, writeoff):
    if not close_flag:
        return "不发起"
    if writeoff > L4_WRITEOFF_THRESHOLD:
        return "L4财务联合审批"
    if rule == "R3长期欠交" or writeoff > L3_WRITEOFF_THRESHOLD:
        return "L3供应链总监"
    if rule == "R2尾差容忍" or writeoff > 0:
        return "L2采购经理"
    return "L1采购专员备案"


def owner_deadline_action(po):
    if po["close_flag"]:
        if po["rule"] == "R1全量到货":
            return "采购专员", "2个工作日", "关闭订单、归档到货凭证并回写关闭流水"
        if po["rule"] == "R2尾差容忍":
            return "采购经理", "3个工作日", "关闭尾差、冻结剩余量并核销预付款差额"
        if po["approval"] == "L4财务联合审批":
            return "采购经理+财务负责人+供应链总监", "7个工作日", "终止未交量、完成财务联合核销并跟踪供应商追偿"
        return "供应链总监", "5个工作日", "终止未交量、核销预付款并沉淀供应商交付风险"
    if po["open_reason"] == "质控冻结待处理":
        return "采购经理+质量工程师", "3个工作日", "先完成质量冻结处置，解除冻结后重新评估关闭"
    if po["open_reason"] == "库存覆盖不足":
        return "采购专员+供应链计划专员", "7个工作日", "先补足库存覆盖，再复核关闭条件"
    return "采购专员", "5个工作日", "继续催交并在下个复核周期重估"


POS = []
EVENTS = []
for idx, row in enumerate(PO_ROWS, 1):
    (po, sku, product, category, supplier, buyer, order_d, promised_d, status, qty,
     price_s, prepaid_s, refund_s, quality_hold, on_hand, other_inbound, weekly_demand,
     min_cov, target_cov, receipt_parts) = row
    price = money(price_s)
    prepaid = money(prepaid_s)
    refund = money(refund_s)
    received = sum(int(q) for _dte, q in receipt_parts)
    remaining = qty - received
    order_amount = money(D(qty) * price)
    receipt_amount = money(D(received) * price)
    remaining_amount = money(D(remaining) * price)
    applied = money(prepaid * D(received) / D(qty)) if qty else Decimal("0.00")
    unapplied = money(prepaid - applied)
    writeoff_est = max(unapplied - refund, Decimal("0.00"))
    coverage = (on_hand + other_inbound) / weekly_demand
    cov_grade = coverage_grade(coverage, min_cov, target_cov)
    tail_limit = max(float(TAIL_ABS_QTY), qty * float(TAIL_PCT))
    last_receipt = max(dt(dte) for dte, _qty in receipt_parts)
    promised = dt(promised_d)
    po_obj = dict(
        idx=idx, po=po, sku=sku, product=product, category=category, supplier=supplier,
        buyer=buyer, order_date=dt(order_d), promised_date=promised, status=status,
        qty=qty, price=price, prepaid=prepaid, refund=refund, quality_hold=quality_hold,
        on_hand=on_hand, other_inbound=other_inbound, weekly_demand=weekly_demand,
        min_cov=min_cov, target_cov=target_cov, received=received, remaining_qty=remaining,
        order_amount=order_amount, receipt_amount=receipt_amount, remaining_amount=remaining_amount,
        prepay_applied=applied, unapplied=unapplied, writeoff_est=writeoff_est,
        coverage=coverage, coverage_grade=cov_grade, tail_limit=tail_limit,
        last_receipt=last_receipt,
        days_overdue=max((REPORT_DATE - promised).days, 0),
        days_since_receipt=max((REPORT_DATE - last_receipt).days, 0),
    )
    rule, recommendation, open_reason = closure_facts(po_obj)
    po_obj["rule"] = rule
    po_obj["recommendation"] = recommendation
    po_obj["open_reason"] = open_reason
    po_obj["close_flag"] = recommendation != "暂不关闭"
    po_obj["writeoff_book"] = writeoff_est if po_obj["close_flag"] else Decimal("0.00")
    po_obj["refund_book"] = min(unapplied, refund) if po_obj["close_flag"] else Decimal("0.00")
    po_obj["approval"] = approval_level(rule, po_obj["close_flag"], po_obj["writeoff_book"])
    po_obj["target_state"] = TARGET_STATES.get(rule, "保持执行中")
    po_obj["migration_type"] = ("不迁移" if not po_obj["close_flag"]
                                else "标准关闭迁移" if status == "到货完成" else "补正关闭迁移")
    po_obj["remaining_bucket"] = ("已清零" if remaining == 0
                                  else "尾差量" if remaining <= tail_limit else "大额剩余")
    owner, deadline, action = owner_deadline_action(po_obj)
    po_obj["owner"] = owner
    po_obj["deadline"] = deadline
    po_obj["action"] = action
    po_obj["prepay_diff"] = money(prepaid - applied - po_obj["refund_book"] - po_obj["writeoff_book"]) if po_obj["close_flag"] else Decimal("0.00")
    assert refund <= unapplied or refund == 0, (po, refund, unapplied)
    POS.append(po_obj)
    for ridx, (dte, q) in enumerate(receipt_parts, 1):
        EVENTS.append(dict(id=f"RC-{idx:02d}{ridx:02d}", po=po, sku=sku, day=dt(dte), qty=q,
                           batch=f"IN-{idx:02d}-{ridx}", status="验收合格入库"))

CNT_STATUS = Counter(p["status"] for p in POS)
CNT_BUCKET = Counter(p["remaining_bucket"] for p in POS)
CNT_RULE = Counter(p["rule"] for p in POS)
CNT_RECO = Counter(p["recommendation"] for p in POS)
CNT_COV = Counter(p["coverage_grade"] for p in POS)
CNT_APPR = Counter(p["approval"] for p in POS)
CNT_TARGET = Counter(p["target_state"] for p in POS)
CNT_MIG = Counter(p["migration_type"] for p in POS)
CLOSED = [p for p in POS if p["close_flag"]]
OPEN = [p for p in POS if not p["close_flag"]]

TOT = {
    "order_amount": sum((p["order_amount"] for p in POS), Decimal("0.00")),
    "receipt_amount": sum((p["receipt_amount"] for p in POS), Decimal("0.00")),
    "remaining_amount": sum((p["remaining_amount"] for p in POS), Decimal("0.00")),
    "prepaid": sum((p["prepaid"] for p in POS), Decimal("0.00")),
    "prepay_applied": sum((p["prepay_applied"] for p in POS), Decimal("0.00")),
    "unapplied": sum((p["unapplied"] for p in POS), Decimal("0.00")),
    "refund_est": sum((p["refund"] for p in POS), Decimal("0.00")),
    "writeoff_est": sum((p["writeoff_est"] for p in POS), Decimal("0.00")),
    "close_prepaid": sum((p["prepaid"] for p in CLOSED), Decimal("0.00")),
    "close_applied": sum((p["prepay_applied"] for p in CLOSED), Decimal("0.00")),
    "close_unapplied": sum((p["unapplied"] for p in CLOSED), Decimal("0.00")),
    "close_refund": sum((p["refund_book"] for p in CLOSED), Decimal("0.00")),
    "writeoff_book": sum((p["writeoff_book"] for p in POS), Decimal("0.00")),
}

assert len(POS) == 18
assert len(EVENTS) == 36
assert sum(CNT_STATUS.values()) == len(POS)
assert sum(CNT_BUCKET.values()) == len(POS)
assert sum(CNT_RULE.values()) == len(POS)
assert sum(CNT_COV.values()) == len(POS)
assert sum(CNT_APPR.values()) == len(POS)
assert sum(CNT_TARGET.values()) == len(POS)
assert sum(CNT_MIG.values()) == len(POS)
assert len(CLOSED) == 14 and len(OPEN) == 4
assert CNT_RULE == Counter({"R1全量到货": 5, "R2尾差容忍": 5, "不适用-保持执行": 4, "R3长期欠交": 4})
assert CNT_COV == Counter({"覆盖充足": 13, "覆盖不足": 3, "覆盖达标": 2})
assert CNT_APPR == Counter({"L2采购经理": 5, "L1采购专员备案": 5, "不发起": 4, "L3供应链总监": 3, "L4财务联合审批": 1})
assert TOT["order_amount"] == TOT["receipt_amount"] + TOT["remaining_amount"]
assert TOT["close_unapplied"] == TOT["close_refund"] + TOT["writeoff_book"]
assert all(p["prepay_diff"] == 0 for p in CLOSED)
for p in POS:
    if p["remaining_qty"] > 0:
        assert abs(p["remaining_qty"] - p["tail_limit"]) >= 1, (p["po"], p["remaining_qty"], p["tail_limit"])
    assert abs(p["coverage"] - p["min_cov"]) >= 0.2, (p["po"], p["coverage"], p["min_cov"])
    assert abs(p["coverage"] - p["target_cov"]) >= 0.2, (p["po"], p["coverage"], p["target_cov"])
    assert abs(p["days_overdue"] - LONG_OVERDUE_DAYS) >= 5, (p["po"], p["days_overdue"])
    if p["close_flag"]:
        assert abs(float(p["writeoff_book"] - L3_WRITEOFF_THRESHOLD)) >= 50
        assert abs(float(p["writeoff_book"] - L4_WRITEOFF_THRESHOLD)) >= 50

print("pos=18 events=36 closed=14 open=4")
print("rules:", dict(CNT_RULE), "coverage:", dict(CNT_COV), "approval:", dict(CNT_APPR))
print("writeoff_book=", TOT["writeoff_book"], "close_diff=", TOT["close_unapplied"] - TOT["close_refund"] - TOT["writeoff_book"])

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE = {}
EXPECT = {}
NUM2 = "0.00"
PCT6 = "0.000000%"
INT = "#,##0"
NUM6 = "0.000000"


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


def new_wb():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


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
    sheet_files = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (sheet, coord), value in CACHE.items():
        byfile.setdefault(sheet_files[sheet], {})[coord] = value
    for filename, values in byfile.items():
        root = ET.fromstring(files[filename])
        for c in root.iter(f"{{{ns}}}c"):
            coord = c.attrib.get("r")
            if coord not in values:
                continue
            value = values[coord]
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
        for name, blob in files.items():
            z.writestr(name, blob)
    CACHE.clear()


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
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))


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

    env = {
        "CELL": cell,
        "IF": lambda condition, yes, no: yes if condition else no,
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
        "ABS": abs,
        "VLOOKUP": xvlookup,
    }
    return eval(expr, {"__builtins__": {}}, env)


def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == "f"]
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _f in formulas}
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
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error


def normalize_cached_value(value):
    if isinstance(value, (date, datetime)):
        return float(to_excel(value))
    return value


def verify_cached_file(path):
    wbv = openpyxl.load_workbook(path, data_only=True)
    mismatches = []
    max_error = 0.0
    cached_count = 0
    for (sheet, coord), expected in EXPECT.items():
        got = normalize_cached_value(wbv[sheet][coord].value)
        exp = normalize_cached_value(expected)
        if got is not None:
            cached_count += 1
        if isinstance(got, str) or isinstance(exp, str):
            if got != exp:
                mismatches.append((sheet, coord, exp, got))
            continue
        if got is None:
            mismatches.append((sheet, coord, exp, got))
            continue
        diff = abs(float(got) - float(exp))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            mismatches.append((sheet, coord, exp, got))
    return {"formula_count": len(EXPECT), "cached_count": cached_count,
            "cache_max_error": max_error, "cache_mismatches": mismatches}

# ---------- attachments ----------
ATTACH_FILES = [
    "附件01_采购订单关闭任务书与口径规则.xlsx",
    "附件02_采购订单主数据台账.xlsx",
    "附件03_到货验收事件台账.xlsx",
    "附件04_SKU库存与周需求台账.xlsx",
    "附件05_预付款条款与审批迁移矩阵.xlsx",
]
DELIVERABLE_FILE = "采购订单关闭评估报告.xlsx"

# 附件01：任务书与统一口径
wb = new_wb()
sheet_table(wb, "关闭任务书", f"{ENTITY} · 采购订单关闭评估任务书", ["项目", "内容"], [
    ["评估主体", f"{COMPANY}（品牌：{ENTITY}）采购与供应链团队"],
    ["评估对象", "截至报告基准日仍未归档关闭的18张采购订单，覆盖快消耗材、喂养用品、服饰纺织、洗护用品、妈妈用品"],
    ["报告基准日", REPORT_DATE.isoformat()],
    ["任务链路", "PO剩余量与状态盘点→覆盖周数与库存阈值判定→关闭规则适用→预付款核销测算→关闭审批分级→状态机迁移处理"],
    ["输出文件", DELIVERABLE_FILE],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [22, 112])
sheet_table(wb, "关闭规则口径", f"{ENTITY} · 关闭规则统一口径", ["规则", "适用条件", "处理口径"], [
    ["R1全量到货", "剩余数量=0；不因覆盖周数不足而阻断", "关闭订单，归档到货凭证"],
    ["R2尾差容忍", "剩余数量>0，且剩余数量≤MAX(10件,订购数量×1%)，且覆盖周数≥最低覆盖周数，且无质控冻结", "关闭尾差，冻结剩余量并按比例核销预付款"],
    ["R3长期欠交", "剩余数量>0，逾期天数≥45天，最近到货距今≥30天，且覆盖周数≥最低覆盖周数，且无质控冻结", "终止未交量，完成退款/核销并沉淀供应商风险"],
    ["不适用-保持执行", "不满足以上任一规则，或质控冻结数量>0，或覆盖周数低于最低覆盖周数", "不迁移关闭状态，输出继续催交/补库存/质量处置动作"],
    ["优先级", "R1全量到货→质控冻结阻断→R2尾差容忍→R3长期欠交→不适用", "互斥分类，先命中先适用"],
], [18, 78, 62])
sheet_table(wb, "测算与审批口径", f"{ENTITY} · 覆盖、预付与审批口径", ["口径项", "规则", "说明"], [
    ["覆盖周数", "(现有库存+其他在途)/周均需求", "周均需求为过去8周滚动均值；分母为0时按1守卫"],
    ["覆盖判定", "覆盖周数≥目标覆盖为覆盖充足；≥最低覆盖且<目标覆盖为覆盖达标；<最低覆盖为覆盖不足", "最低覆盖是关闭剩余量的风险阈值"],
    ["预付款分摊", "到货比例核销=预付金额×累计到货数量/订购数量，Decimal+ROUND_HALF_UP保留2位", "预付与订单行数量按比例绑定，不按发票先后抵减"],
    ["未核销余额", "预付金额-到货比例核销", "关闭订单时不得为负"],
    ["核销损失", "MAX(0,未核销余额-供应商确认可退)", "保持执行订单只测算不入账"],
    ["入账核销", "仅建议关闭订单将核销损失入账；保持执行订单入账核销=0", "关闭单预付=到货核销+确认退款+入账核销，勾稽差=0"],
    ["L1采购专员备案", "全量到货且入账核销=0", "2个工作日"],
    ["L2采购经理", "尾差容忍关闭，或入账核销>0但未达到更高等级", "3个工作日"],
    ["L3供应链总监", "长期欠交关闭，或入账核销>1000元且≤3000元", "5个工作日"],
    ["L4财务联合审批", "入账核销>3000元", "7个工作日"],
], [20, 70, 68])
wb.save(os.path.join(ATT, ATTACH_FILES[0]))

# 附件02：采购订单主数据台账
wb = new_wb()
master_rows = [[p["po"], p["sku"], p["product"], p["category"], p["supplier"], p["buyer"],
                p["order_date"], p["promised_date"], p["status"], p["qty"], float(p["price"])]
               for p in POS]
sheet_table(wb, "PO主数据", f"{ENTITY} · 采购订单主数据台账",
    ["PO编号", "SKU", "商品名称", "品类", "供应商", "采购员", "下单日期", "承诺交期", "当前状态", "订购数量", "含税单价"],
    master_rows, [14, 12, 22, 12, 30, 10, 14, 14, 12, 12, 12],
    {7: "yyyy-mm-dd", 8: "yyyy-mm-dd", 10: INT, 11: NUM2},
    ["本表只提供订单原始事实，不提供累计到货、剩余数量或关闭结论；到货数量以附件03验收事件为准。"])
sheet_table(wb, "状态口径", f"{ENTITY} · 采购订单当前状态口径", ["当前状态", "业务含义", "是否允许直接关闭"], [
    ["到货完成", "供应商已完成全部订购数量交付", "可按R1全量到货关闭"],
    ["部分到货", "仍有未交数量，且最近仍有到货动账", "满足尾差或长期欠交规则才可关闭"],
    ["延期欠交", "承诺交期已过且欠交数量仍未补齐", "满足长期欠交规则才可关闭"],
    ["质量冻结", "存在待处理质量冻结数量", "禁止关闭，先完成质量处置"],
], [14, 70, 42])
sheet_table(wb, "字段说明", f"{ENTITY} · 主数据字段说明", ["字段", "说明"], [
    ["订购数量", "采购订单行确认数量，单位件"],
    ["含税单价", "订单行含税单价，单位元/件，金额勾稽统一保留2位"],
    ["承诺交期", "供应商最后确认的承诺交付截止日"],
    ["当前状态", "报告基准日业务系统状态；关闭评估不得直接修改该字段"],
    ["供应商/采购员", "用于审批分派与供应商追偿，不作为关闭规则判定条件"],
], [18, 110])
wb.save(os.path.join(ATT, ATTACH_FILES[1]))

# 附件03：到货验收事件台账
wb = new_wb()
event_rows = [[e["id"], e["po"], e["sku"], e["day"], e["qty"], e["batch"], e["status"]] for e in EVENTS]
sheet_table(wb, "到货验收明细", f"{ENTITY} · 到货验收事件明细",
    ["验收事件ID", "PO编号", "SKU", "到货日期", "验收数量", "入库批次", "验收状态"],
    event_rows, [14, 14, 12, 14, 12, 14, 14], {4: "yyyy-mm-dd", 5: INT},
    ["验收数量按收货批次逐笔列示；累计到货数量需在交付物中用SUMIFS复算，本附件不预置汇总结果。"])
sheet_table(wb, "验收口径", f"{ENTITY} · 到货验收口径", ["项目", "口径", "说明"], [
    ["计入范围", "验收状态=验收合格入库", "本批数据全部验收合格"],
    ["累计到货数量", "同一PO编号验收数量合计", "交付物必须从事件明细复算"],
    ["剩余数量", "订购数量-累计到货数量；低于0时按0列示", "本批数据无超收"],
    ["最近到货日", "同一PO编号最大到货日期", "用于长期欠交的无动账天数判定"],
    ["质控冻结", "质控冻结数量在附件05列示", "冻结数量不抵减验收数量，但阻断关闭"],
], [18, 54, 72])
wb.save(os.path.join(ATT, ATTACH_FILES[2]))

# 附件04：SKU库存与周需求台账
wb = new_wb()
inv_rows = [[p["sku"], p["product"], p["category"], p["on_hand"], p["other_inbound"], p["weekly_demand"], p["min_cov"], p["target_cov"]]
            for p in POS]
sheet_table(wb, "库存需求台账", f"{ENTITY} · SKU库存与周需求台账",
    ["SKU", "商品名称", "品类", "现有库存", "其他在途", "周均需求", "最低覆盖周数", "目标覆盖周数"],
    inv_rows, [12, 22, 12, 12, 12, 12, 14, 14], {4: INT, 5: INT, 6: INT, 7: NUM6, 8: NUM6},
    ["周均需求为过去8周滚动均值；其他在途不含本PO未交数量；本附件不预置覆盖周数结果。"])
sheet_table(wb, "库存阈值口径", f"{ENTITY} · 库存覆盖阈值口径", ["项目", "口径", "说明"], [
    ["可供库存", "现有库存+其他在途", "其他在途为已确认且不属于待关闭PO的供应"],
    ["覆盖周数", "可供库存/周均需求", "保留6位小数"],
    ["覆盖充足", "覆盖周数≥目标覆盖周数", "关闭剩余量后库存风险最低"],
    ["覆盖达标", "最低覆盖周数≤覆盖周数<目标覆盖周数", "允许在满足其他条件时关闭"],
    ["覆盖不足", "覆盖周数<最低覆盖周数", "阻断尾差或长期欠交关闭"],
    ["类别阈值", "快消耗材6/8周；服饰纺织5/7周；喂养用品、洗护用品、妈妈用品4/6周", "最低/目标覆盖周数按品类维护"],
], [18, 58, 74])
wb.save(os.path.join(ATT, ATTACH_FILES[3]))

# 附件05：预付款条款与审批迁移矩阵
wb = new_wb()
prepay_rows = [[p["po"], p["sku"], p["supplier"], float(p["prepaid"]), float(p["refund"]), p["quality_hold"], "按到货数量比例分摊"] for p in POS]
sheet_table(wb, "预付款条款", f"{ENTITY} · 预付款与供应商退款确认台账",
    ["PO编号", "SKU", "供应商", "预付金额", "供应商确认可退", "质控冻结数量", "合同分摊口径"],
    prepay_rows, [14, 12, 30, 14, 16, 14, 30], {4: NUM2, 5: NUM2, 6: INT},
    ["供应商确认可退为报告基准日前已取得的书面确认金额；本附件不预置核销损失或入账核销结果。"])
sheet_table(wb, "审批分级矩阵", f"{ENTITY} · 关闭审批分级矩阵", ["审批级别", "适用条件", "审批角色", "审批时限", "必备材料"], [
    ["不发起", "关闭建议=暂不关闭", "采购专员跟进", "下个复核周期", "催交/补库存/质量处置记录"],
    ["L1采购专员备案", "R1全量到货且入账核销=0", "采购专员", "2个工作日", "到货完整证明、订单关闭申请"],
    ["L2采购经理", "R2尾差容忍，或入账核销>0但未达L3/L4", "采购经理", "3个工作日", "尾差说明、覆盖周数复算、预付款核销表"],
    ["L3供应链总监", "R3长期欠交，或入账核销>1000元且≤3000元", "供应链总监", "5个工作日", "欠交原因说明、供应商退款确认、库存覆盖复核"],
    ["L4财务联合审批", "入账核销>3000元", "采购经理+财务负责人+供应链总监", "7个工作日", "财务核销测算、供应商退款协议、风险评估"],
], [18, 56, 30, 16, 58])
sheet_table(wb, "状态迁移矩阵", f"{ENTITY} · 状态机迁移处理矩阵", ["迁移类型", "原状态", "目标状态", "前置校验", "异常回退"], [
    ["标准关闭迁移", "到货完成", "已关闭-全量到货", "剩余数量=0且无未清质量冻结", "审批驳回则保持原状态"],
    ["补正关闭迁移", "部分到货/延期欠交", "已关闭-尾差核销", "尾差量在容忍上限内且覆盖周数达标", "核销或流水写入失败则不提交状态变更"],
    ["补正关闭迁移", "部分到货/延期欠交", "已关闭-欠交终止", "长期欠交条件成立且覆盖周数达标", "供应商追偿失败不改变已入账核销事实"],
    ["不迁移", "任意状态", "保持执行中", "不满足关闭规则或被质量/库存阻断", "继续催交、补库存或质量处置"],
], [18, 24, 24, 58, 58])
wb.save(os.path.join(ATT, ATTACH_FILES[4]))

print("attachments written:", len(ATTACH_FILES))

# ---------- deliverable ----------
PO0 = 7
PO_END = PO0 + len(POS) - 1       # 24
EV0 = 29
EV_END = EV0 + len(EVENTS) - 1    # 64
S_PO = "'PO逐项判定'"
S_COV = "'覆盖周数核验'"
S_PRE = "'预付款核销测算'"
S_APPR = "'审批分级清单'"
S_MIG = "'状态机迁移'"
S_SNAP = "'计算底稿'"

ROLE_MAP = {
    "不发起": "采购专员跟进",
    "L1采购专员备案": "采购专员",
    "L2采购经理": "采购经理",
    "L3供应链总监": "供应链总监",
    "L4财务联合审批": "采购经理+财务负责人+供应链总监",
}
MATERIAL_MAP = {
    "不发起": "催交/补库存/质量处置记录",
    "L1采购专员备案": "到货完整证明、订单关闭申请",
    "L2采购经理": "尾差说明、覆盖周数复算、预付款核销表",
    "L3供应链总监": "欠交原因说明、供应商退款确认、库存覆盖复核",
    "L4财务联合审批": "财务核销测算、供应商退款协议、风险评估",
}
DEADLINE_MAP = {
    "不发起": "下个复核周期",
    "L1采购专员备案": "2个工作日",
    "L2采购经理": "3个工作日",
    "L3供应链总监": "5个工作日",
    "L4财务联合审批": "7个工作日",
}
PROCESS_MAP = {
    "R1全量到货": "关闭剩余量并归档到货凭证",
    "R2尾差容忍": "关闭尾差、冻结剩余量并核销差额",
    "R3长期欠交": "终止未交量并执行退款/核销/追偿",
    "不适用-保持执行": "继续催交、补足覆盖或完成质量处置",
}

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "关闭评估总览"
ws.cell(1, 1, f"{ENTITY} · 采购订单关闭评估报告").font = TF
ws.merge_cells("A1:C1")
params = [
    (3, "报告基准日", REPORT_DATE, "yyyy-mm-dd"),
    (4, "尾差绝对上限（件）", TAIL_ABS_QTY, INT),
    (5, "尾差比例上限", float(TAIL_PCT), PCT6),
    (6, "长期欠交逾期天数", LONG_OVERDUE_DAYS, INT),
    (7, "无到货动账天数", NO_MOVEMENT_DAYS, INT),
    (8, "L3核销金额阈值", float(L3_WRITEOFF_THRESHOLD), NUM2),
    (9, "L4核销金额阈值", float(L4_WRITEOFF_THRESHOLD), NUM2),
    (10, "评估PO总数", len(POS), INT),
    (11, "到货事件总数", len(EVENTS), INT),
]
for row, label, value, fmt in params:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, value, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1):
    put(ws, 14, j, h, bold=True, fill=HDR)
count_close_formula = (f'=COUNTIF({S_PO}!Y4:Y21,"建议关闭-全量到货")+'
                       f'COUNTIF({S_PO}!Y4:Y21,"建议关闭-尾差核销")+'
                       f'COUNTIF({S_PO}!Y4:Y21,"建议关闭-欠交终止")')
overview_rows = [
    ("PO总数", f"=COUNTA({S_PO}!A4:A21)", len(POS), INT, "18张采购订单全覆盖"),
    ("到货事件总数", f"=COUNTA({S_SNAP}!A{EV0}:A{EV_END})", len(EVENTS), INT, "验收事件逐笔复算"),
    ("建议关闭合计", count_close_formula, len(CLOSED), INT, "R1+R2+R3"),
    ("暂不关闭合计", f'=COUNTIF({S_PO}!Y4:Y21,"暂不关闭")', len(OPEN), INT, "保持执行"),
    ("R1全量到货", f'=COUNTIF({S_PO}!X4:X21,"R1全量到货")', CNT_RULE["R1全量到货"], INT, "关闭规则"),
    ("R2尾差容忍", f'=COUNTIF({S_PO}!X4:X21,"R2尾差容忍")', CNT_RULE["R2尾差容忍"], INT, "关闭规则"),
    ("R3长期欠交", f'=COUNTIF({S_PO}!X4:X21,"R3长期欠交")', CNT_RULE["R3长期欠交"], INT, "关闭规则"),
    ("关闭规则不适用", f'=COUNTIF({S_PO}!X4:X21,"不适用-保持执行")', CNT_RULE["不适用-保持执行"], INT, "保持执行"),
    ("关闭规则合计", "=SUM(B19:B22)", len(POS), INT, "规则互斥合计"),
    ("覆盖充足", f'=COUNTIF({S_COV}!K4:K21,"覆盖充足")', CNT_COV["覆盖充足"], INT, "覆盖判定"),
    ("覆盖达标", f'=COUNTIF({S_COV}!K4:K21,"覆盖达标")', CNT_COV["覆盖达标"], INT, "覆盖判定"),
    ("覆盖不足", f'=COUNTIF({S_COV}!K4:K21,"覆盖不足")', CNT_COV["覆盖不足"], INT, "覆盖判定"),
    ("覆盖判定合计", "=SUM(B24:B26)", len(POS), INT, "三档互斥合计"),
    ("L1采购专员备案", f'=COUNTIF({S_APPR}!F4:F21,"L1采购专员备案")', CNT_APPR["L1采购专员备案"], INT, "审批分级"),
    ("L2采购经理", f'=COUNTIF({S_APPR}!F4:F21,"L2采购经理")', CNT_APPR["L2采购经理"], INT, "审批分级"),
    ("L3供应链总监", f'=COUNTIF({S_APPR}!F4:F21,"L3供应链总监")', CNT_APPR["L3供应链总监"], INT, "审批分级"),
    ("L4财务联合审批", f'=COUNTIF({S_APPR}!F4:F21,"L4财务联合审批")', CNT_APPR["L4财务联合审批"], INT, "审批分级"),
    ("不发起", f'=COUNTIF({S_APPR}!F4:F21,"不发起")', CNT_APPR["不发起"], INT, "审批分级"),
    ("审批分级合计", "=SUM(B28:B32)", len(POS), INT, "审批级别互斥合计"),
    ("目标已关闭-全量到货", f'=COUNTIF({S_PO}!AA4:AA21,"已关闭-全量到货")', CNT_TARGET["已关闭-全量到货"], INT, "状态机目标"),
    ("目标已关闭-尾差核销", f'=COUNTIF({S_PO}!AA4:AA21,"已关闭-尾差核销")', CNT_TARGET["已关闭-尾差核销"], INT, "状态机目标"),
    ("目标已关闭-欠交终止", f'=COUNTIF({S_PO}!AA4:AA21,"已关闭-欠交终止")', CNT_TARGET["已关闭-欠交终止"], INT, "状态机目标"),
    ("保持执行中", f'=COUNTIF({S_PO}!AA4:AA21,"保持执行中")', CNT_TARGET["保持执行中"], INT, "状态机目标"),
    ("目标状态合计", "=SUM(B34:B37)", len(POS), INT, "目标状态互斥合计"),
    ("订单金额合计", f"=SUM({S_PO}!L4:L21)", f2(TOT["order_amount"]), NUM2, "订购数量×含税单价"),
    ("到货金额合计", f"=SUM({S_PO}!M4:M21)", f2(TOT["receipt_amount"]), NUM2, "累计到货数量×含税单价"),
    ("剩余金额合计", f"=SUM({S_PO}!N4:N21)", f2(TOT["remaining_amount"]), NUM2, "剩余数量×含税单价"),
    ("入账核销金额合计", f"=SUM({S_PRE}!J4:J21)", f2(TOT["writeoff_book"]), NUM2, "仅关闭订单入账"),
    ("关闭单预付金额", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!D4:D21)', f2(TOT["close_prepaid"]), NUM2, "关闭订单预付原值"),
    ("关闭单未核销余额", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!F4:F21)', f2(TOT["close_unapplied"]), NUM2, "关闭订单预付未核销"),
    ("关闭单确认退款", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!K4:K21)', f2(TOT["close_refund"]), NUM2, "关闭订单供应商确认可退"),
    ("退款核销勾稽差", "=ROUND(B44-B45-B42,2)", 0.0, NUM2, "未核销余额-确认退款-入账核销=0"),
    ("订单金额勾稽差", "=ROUND(B39-B40-B41,2)", 0.0, NUM2, "订单金额-到货金额-剩余金额=0"),
]
for i, (name, formula, expected, fmt, note) in enumerate(overview_rows, 15):
    put(ws, i, 1, name)
    put(ws, i, 2, (formula, expected), fmt=fmt)
    put(ws, i, 3, note)
autowidth(ws, [28, 20, 56])
wrap_all(ws, 1)
ws.freeze_panes = "A14"

# 覆盖周数核验
ws = wb.create_sheet("覆盖周数核验")
ch = ["PO编号", "SKU", "商品名称", "品类", "现有库存", "其他在途", "可供库存", "覆盖周数", "周均需求", "最低覆盖周数", "覆盖判定", "目标覆盖周数", "库存阈值结论", "口径说明"]
ws.cell(1, 1, f"{ENTITY} · 覆盖周数与库存阈值判定").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
for j, h in enumerate(ch, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 36
for i, p in enumerate(POS):
    row = 4 + i
    sr = PO0 + i
    risk = "低于最低覆盖，阻断尾差/欠交关闭" if p["coverage_grade"] == "覆盖不足" else "满足关闭覆盖阈值"
    vals = [
        p["po"],
        (f"={S_SNAP}!B{sr}", p["sku"]),
        (f"={S_SNAP}!C{sr}", p["product"]),
        (f"={S_SNAP}!D{sr}", p["category"]),
        (f"={S_SNAP}!O{sr}", p["on_hand"]),
        (f"={S_SNAP}!P{sr}", p["other_inbound"]),
        (f"=SUM(E{row}:F{row})", p["on_hand"] + p["other_inbound"]),
        (f"=G{row}/MAX(I{row},1)", p["coverage"]),
        (f"={S_SNAP}!Q{sr}", p["weekly_demand"]),
        (f"={S_SNAP}!R{sr}", p["min_cov"]),
        (f'=IF(H{row}>=L{row},"覆盖充足",IF(H{row}>=J{row},"覆盖达标","覆盖不足"))', p["coverage_grade"]),
        (f"={S_SNAP}!S{sr}", p["target_cov"]),
        (f'=IF(K{row}="覆盖不足","低于最低覆盖，阻断尾差/欠交关闭","满足关闭覆盖阈值")', risk),
        "现有库存+其他在途，不含本PO未交量",
    ]
    fmts = {5: INT, 6: INT, 7: INT, 8: NUM6, 9: INT, 10: NUM6, 12: NUM6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
for j, h in enumerate(["核验项", "结果", "说明"], 1):
    put(ws, 24, j, h, bold=True, fill=HDR)
cov_checks = [
    ("覆盖充足", '=COUNTIF(K4:K21,"覆盖充足")', CNT_COV["覆盖充足"]),
    ("覆盖达标", '=COUNTIF(K4:K21,"覆盖达标")', CNT_COV["覆盖达标"]),
    ("覆盖不足", '=COUNTIF(K4:K21,"覆盖不足")', CNT_COV["覆盖不足"]),
    ("判定合计", "=SUM(B25:B27)", len(POS)),
]
for r, (name, formula, expected) in enumerate(cov_checks, 25):
    put(ws, r, 1, name)
    put(ws, r, 2, (formula, expected), fmt=INT)
    put(ws, r, 3, "18个SKU逐项判定，三档互斥")
autowidth(ws, [14, 12, 22, 12, 12, 12, 12, 12, 12, 14, 12, 14, 34, 42])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# PO逐项判定
ws = wb.create_sheet("PO逐项判定")
dh = ["PO编号", "SKU", "商品名称", "供应商", "当前状态", "订购数量", "累计到货数量", "剩余数量", "剩余比例", "到货率", "含税单价", "订单金额", "到货金额", "剩余金额", "承诺交期", "逾期天数", "最近到货日", "无到货动账天数", "质控冻结数量", "覆盖周数", "最低覆盖周数", "覆盖判定", "尾差容忍上限", "关闭规则适用", "关闭建议", "不关闭原因", "状态迁移目标", "审批级别", "入账核销金额", "责任岗位", "处理时限", "处理动作", "剩余量分档"]
ws.cell(1, 1, f"{ENTITY} · PO剩余量、关闭规则与迁移目标逐项判定").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dh))
for j, h in enumerate(dh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 46
for i, p in enumerate(POS):
    row = 4 + i
    sr = PO0 + i
    vals = [
        p["po"],
        (f"={S_SNAP}!B{sr}", p["sku"]),
        (f"={S_SNAP}!C{sr}", p["product"]),
        (f"={S_SNAP}!E{sr}", p["supplier"]),
        (f"={S_SNAP}!I{sr}", p["status"]),
        (f"={S_SNAP}!J{sr}", p["qty"]),
        (f'=SUMIFS({S_SNAP}!$D${EV0}:$D${EV_END},{S_SNAP}!$B${EV0}:$B${EV_END},"{p["po"]}")', p["received"]),
        (f"=MAX(0,F{row}-G{row})", p["remaining_qty"]),
        (f"=H{row}/MAX(F{row},1)", p["remaining_qty"] / p["qty"]),
        (f"=G{row}/MAX(F{row},1)", p["received"] / p["qty"]),
        (f"={S_SNAP}!K{sr}", float(p["price"])),
        (f"=ROUND(F{row}*K{row},2)", f2(p["order_amount"])),
        (f"=ROUND(G{row}*K{row},2)", f2(p["receipt_amount"])),
        (f"=ROUND(H{row}*K{row},2)", f2(p["remaining_amount"])),
        (f"={S_SNAP}!H{sr}", float(to_excel(p["promised_date"]))),
        (f"=MAX(0,'关闭评估总览'!$B$3-O{row})", p["days_overdue"]),
        (f"={S_SNAP}!T{sr}", float(to_excel(p["last_receipt"]))),
        (f"=MAX(0,'关闭评估总览'!$B$3-Q{row})", p["days_since_receipt"]),
        (f"={S_SNAP}!N{sr}", p["quality_hold"]),
        (f"={S_COV}!H{row}", p["coverage"]),
        (f"={S_SNAP}!R{sr}", p["min_cov"]),
        (f"={S_COV}!K{row}", p["coverage_grade"]),
        (f"=MAX('关闭评估总览'!$B$4,F{row}*'关闭评估总览'!$B$5)", p["tail_limit"]),
        (f'=IF(H{row}=0,"R1全量到货",IF(S{row}>0,"不适用-保持执行",IF(AND(H{row}<=W{row},T{row}>=U{row}),"R2尾差容忍",IF(AND(P{row}>=\'关闭评估总览\'!$B$6,R{row}>=\'关闭评估总览\'!$B$7,T{row}>=U{row}),"R3长期欠交","不适用-保持执行"))))', p["rule"]),
        (f'=IF(X{row}="R1全量到货","建议关闭-全量到货",IF(X{row}="R2尾差容忍","建议关闭-尾差核销",IF(X{row}="R3长期欠交","建议关闭-欠交终止","暂不关闭")))', p["recommendation"]),
        (f'=IF(Y{row}<>"暂不关闭","—",IF(S{row}>0,"质控冻结待处理",IF(T{row}<U{row},"库存覆盖不足","欠交未达关闭条件")))', p["open_reason"]),
        (f'=IF(X{row}="R1全量到货","已关闭-全量到货",IF(X{row}="R2尾差容忍","已关闭-尾差核销",IF(X{row}="R3长期欠交","已关闭-欠交终止","保持执行中")))', p["target_state"]),
        (f"={S_APPR}!F{row}", p["approval"]),
        (f"={S_PRE}!J{row}", f2(p["writeoff_book"])),
        p["owner"],
        p["deadline"],
        p["action"],
        (f'=IF(H{row}=0,"已清零",IF(H{row}<=W{row},"尾差量","大额剩余"))', p["remaining_bucket"]),
    ]
    fmts = {6: INT, 7: INT, 8: INT, 9: PCT6, 10: PCT6, 11: NUM2, 12: NUM2, 13: NUM2, 14: NUM2,
            15: "yyyy-mm-dd", 16: INT, 17: "yyyy-mm-dd", 18: INT, 19: INT, 20: NUM6, 21: NUM6,
            23: NUM6, 29: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [14, 12, 22, 30, 12, 12, 14, 12, 12, 12, 12, 14, 14, 14, 14, 12, 14, 14, 14, 12, 14, 12, 14, 18, 20, 18, 18, 18, 14, 28, 16, 54, 12])
wrap_all(ws, 1)
ws.freeze_panes = "F4"

# 预付款核销测算
ws = wb.create_sheet("预付款核销测算")
ph = ["PO编号", "订单金额", "到货金额", "预付金额", "到货比例核销", "未核销预付余额", "供应商确认可退", "核销损失测算", "是否关闭", "入账核销金额", "关闭确认退款", "核销勾稽差", "测算说明"]
ws.cell(1, 1, f"{ENTITY} · 预付款核销测算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 38
for i, p in enumerate(POS):
    row = 4 + i
    sr = PO0 + i
    note = "关闭时核销未退差额" if p["close_flag"] else "保持执行，预付不提前核销"
    vals = [
        p["po"],
        (f"={S_PO}!L{row}", f2(p["order_amount"])),
        (f"={S_PO}!M{row}", f2(p["receipt_amount"])),
        (f"={S_SNAP}!L{sr}", float(p["prepaid"])),
        (f"=ROUND(D{row}*{S_PO}!G{row}/MAX({S_PO}!F{row},1),2)", f2(p["prepay_applied"])),
        (f"=ROUND(D{row}-E{row},2)", f2(p["unapplied"])),
        (f"={S_SNAP}!M{sr}", float(p["refund"])),
        (f"=ROUND(MAX(0,F{row}-G{row}),2)", f2(p["writeoff_est"])),
        (f'=IF({S_PO}!Y{row}="暂不关闭","否","是")', "是" if p["close_flag"] else "否"),
        (f'=IF(I{row}="是",H{row},0)', f2(p["writeoff_book"])),
        (f'=IF(I{row}="是",MIN(F{row},G{row}),0)', f2(p["refund_book"])),
        (f'=IF(I{row}="是",ROUND(D{row}-E{row}-J{row}-K{row},2),0)', 0.0),
        note,
    ]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=NUM2 if j in (2, 3, 4, 5, 6, 7, 8, 10, 11, 12) else None)
put(ws, 23, 1, "合计", bold=True)
prepay_totals = {
    2: ("=SUM(B4:B21)", f2(TOT["order_amount"])),
    3: ("=SUM(C4:C21)", f2(TOT["receipt_amount"])),
    4: ("=SUM(D4:D21)", f2(TOT["prepaid"])),
    5: ("=SUM(E4:E21)", f2(TOT["prepay_applied"])),
    6: ("=SUM(F4:F21)", f2(TOT["unapplied"])),
    7: ("=SUM(G4:G21)", f2(TOT["refund_est"])),
    8: ("=SUM(H4:H21)", f2(TOT["writeoff_est"])),
    10: ("=SUM(J4:J21)", f2(TOT["writeoff_book"])),
    11: ("=SUM(K4:K21)", f2(TOT["close_refund"])),
    12: ("=SUM(L4:L21)", 0.0),
}
for col, (formula, expected) in prepay_totals.items():
    put(ws, 23, col, (formula, expected), fmt=NUM2, bold=True)
put(ws, 25, 1, "预付勾稽校验", bold=True)
ws.merge_cells("A25:F25")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 26, j, h, bold=True, fill=HDR)
close_pre_f = '=SUMIF(I4:I21,"是",D4:D21)'
close_applied_f = '=SUMIF(I4:I21,"是",E4:E21)'
close_write_f = '=SUMIF(I4:I21,"是",J4:J21)'
close_refund_f = '=SUMIF(I4:I21,"是",K4:K21)'
close_unapplied_f = '=SUMIF(I4:I21,"是",F4:F21)'
prepay_checks = [
    ("全部预付分摊勾稽", "=D23", f2(TOT["prepaid"]), "=E23+F23", f2(TOT["prepay_applied"] + TOT["unapplied"]), "预付=到货比例核销+未核销余额"),
    ("关闭单预付勾稽", close_pre_f, f2(TOT["close_prepaid"]), f"={close_applied_f[1:]}+{close_write_f[1:]}+{close_refund_f[1:]}", f2(TOT["close_applied"] + TOT["writeoff_book"] + TOT["close_refund"]), "关闭单预付=到货核销+入账核销+确认退款"),
    ("未核销余额勾稽", close_unapplied_f, f2(TOT["close_unapplied"]), f"={close_refund_f[1:]}+{close_write_f[1:]}", f2(TOT["close_refund"] + TOT["writeoff_book"]), "关闭单未核销=确认退款+入账核销"),
    ("保持执行入账核销", '=SUMIF(I4:I21,"否",J4:J21)', 0.0, "=0", 0.0, "保持执行订单不得提前核销"),
]
for r, (name, lf, lv, rf, rv, note) in enumerate(prepay_checks, 27):
    put(ws, r, 1, name)
    put(ws, r, 2, (lf, lv), fmt=NUM2)
    put(ws, r, 3, (rf, rv), fmt=NUM2)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},2)", 0.0), fmt=NUM2)
    put(ws, r, 5, (f'=IF(ABS(D{r})<0.005,"通过","失败")', "通过"))
    put(ws, r, 6, note)
autowidth(ws, [14, 14, 14, 14, 14, 16, 16, 14, 10, 14, 14, 12, 42])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 审批分级清单
ws = wb.create_sheet("审批分级清单")
ah = ["PO编号", "关闭建议", "关闭规则", "入账核销金额", "剩余金额", "审批级别", "审批角色", "必备材料", "审批时限", "处理口径"]
ws.cell(1, 1, f"{ENTITY} · 关闭审批分级清单").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ah))
for j, h in enumerate(ah, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, p in enumerate(POS):
    row = 4 + i
    vals = [
        p["po"],
        (f"={S_PO}!Y{row}", p["recommendation"]),
        (f"={S_PO}!X{row}", p["rule"]),
        (f"={S_PRE}!J{row}", f2(p["writeoff_book"])),
        (f"={S_PO}!N{row}", f2(p["remaining_amount"])),
        (f'=IF(B{row}="暂不关闭","不发起",IF(D{row}>\'关闭评估总览\'!$B$9,"L4财务联合审批",IF(OR(C{row}="R3长期欠交",D{row}>\'关闭评估总览\'!$B$8),"L3供应链总监",IF(OR(C{row}="R2尾差容忍",D{row}>0),"L2采购经理","L1采购专员备案"))))', p["approval"]),
        ROLE_MAP[p["approval"]],
        MATERIAL_MAP[p["approval"]],
        DEADLINE_MAP[p["approval"]],
        PROCESS_MAP[p["rule"]],
    ]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=NUM2 if j in (4, 5) else None)
for j, h in enumerate(["审批级别", "数量", "占比", "说明"], 1):
    put(ws, 24, j, h, bold=True, fill=HDR)
appr_order = ["L1采购专员备案", "L2采购经理", "L3供应链总监", "L4财务联合审批", "不发起"]
for k, level in enumerate(appr_order, 25):
    put(ws, k, 1, level)
    put(ws, k, 2, (f'=COUNTIF(F4:F21,"{level}")', CNT_APPR[level]), fmt=INT)
    put(ws, k, 3, (f"=B{k}/18", CNT_APPR[level] / 18), fmt=PCT6)
    put(ws, k, 4, MATERIAL_MAP[level])
put(ws, 31, 1, "审批分级合计", bold=True)
put(ws, 31, 2, ("=SUM(B25:B29)", len(POS)), fmt=INT, bold=True)
autowidth(ws, [14, 20, 18, 14, 14, 20, 32, 54, 16, 48])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 状态机迁移
ws = wb.create_sheet("状态机迁移")
mh = ["PO编号", "当前状态", "关闭建议", "目标状态", "迁移类型", "前置校验", "迁移动作", "异常回退", "关闭流水要求", "后续跟进"]
ws.cell(1, 1, f"{ENTITY} · 状态机迁移处理").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mh))
for j, h in enumerate(mh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 36
for i, p in enumerate(POS):
    row = 4 + i
    if p["close_flag"]:
        mig_action = "提交审批→冻结剩余量→核销预付款→写入关闭流水→归档"
        rollback = "审批驳回回退原状态；核销或流水写入失败不提交状态变更"
        ledger_req = "关闭流水记录原状态、目标状态、审批级别、剩余数量、入账核销金额"
        follow = "归档后跟踪供应商退款/追偿与品类复盘" if p["rule"] == "R3长期欠交" else "归档后进入月度订单质量复盘"
    else:
        mig_action = "不提交关闭迁移，保持原状态并生成跟进任务"
        rollback = "不适用；后续满足条件后重新发起评估"
        ledger_req = "不写关闭流水，仅记录跟进任务"
        follow = p["action"]
    vals = [
        p["po"],
        (f"={S_PO}!E{row}", p["status"]),
        (f"={S_PO}!Y{row}", p["recommendation"]),
        (f"={S_PO}!AA{row}", p["target_state"]),
        (f'=IF(C{row}="暂不关闭","不迁移",IF(B{row}="到货完成","标准关闭迁移","补正关闭迁移"))', p["migration_type"]),
        (f'=IF(C{row}="暂不关闭","不触发",IF(AND({S_PO}!S{row}=0,{S_PO}!H{row}>=0),"通过","阻断"))', "不触发" if not p["close_flag"] else "通过"),
        mig_action,
        rollback,
        ledger_req,
        follow,
    ]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v)
for j, h in enumerate(["迁移类型", "数量", "目标状态", "数量"], 1):
    put(ws, 24, j, h, bold=True, fill=HDR)
mig_order = ["标准关闭迁移", "补正关闭迁移", "不迁移"]
target_order = ["已关闭-全量到货", "已关闭-尾差核销", "已关闭-欠交终止", "保持执行中"]
for k, mt in enumerate(mig_order, 25):
    put(ws, k, 1, mt)
    put(ws, k, 2, (f'=COUNTIF(E4:E21,"{mt}")', CNT_MIG[mt]), fmt=INT)
for k, ts in enumerate(target_order, 25):
    put(ws, k, 3, ts)
    put(ws, k, 4, (f'=COUNTIF(D4:D21,"{ts}")', CNT_TARGET[ts]), fmt=INT)
put(ws, 29, 1, "迁移类型合计", bold=True)
put(ws, 29, 2, ("=SUM(B25:B27)", len(POS)), fmt=INT, bold=True)
put(ws, 29, 3, "目标状态合计", bold=True)
put(ws, 29, 4, ("=SUM(D25:D28)", len(POS)), fmt=INT, bold=True)
autowidth(ws, [14, 14, 20, 18, 16, 12, 62, 58, 58, 56])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验说明").font = TF
ws.merge_cells("A1:E1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
status_sum_f = '+'.join([f'COUNTIF({S_PO}!E4:E21,"{x}")' for x in ["到货完成", "部分到货", "延期欠交", "质量冻结"]])
bucket_sum_f = '+'.join([f'COUNTIF({S_PO}!AG4:AG21,"{x}")' for x in ["已清零", "尾差量", "大额剩余"]])
rule_sum_f = '+'.join([f'COUNTIF({S_PO}!X4:X21,"{x}")' for x in ["R1全量到货", "R2尾差容忍", "R3长期欠交", "不适用-保持执行"]])
cov_sum_f = '+'.join([f'COUNTIF({S_COV}!K4:K21,"{x}")' for x in ["覆盖充足", "覆盖达标", "覆盖不足"]])
appr_sum_f = '+'.join([f'COUNTIF({S_APPR}!F4:F21,"{x}")' for x in appr_order])
target_sum_f = '+'.join([f'COUNTIF({S_PO}!AA4:AA21,"{x}")' for x in target_order])
mig_sum_f = '+'.join([f'COUNTIF({S_MIG}!E4:E21,"{x}")' for x in mig_order])
stats_rows = [
    ("PO评估行数", f"=COUNTA({S_PO}!A4:A21)", len(POS), INT, "18张PO全覆盖"),
    ("到货事件行数", f"=COUNTA({S_SNAP}!A{EV0}:A{EV_END})", len(EVENTS), INT, "验收事件36条"),
    ("当前状态合计", "=" + status_sum_f, len(POS), INT, "到货完成/部分到货/延期欠交/质量冻结"),
    ("剩余量分档合计", "=" + bucket_sum_f, len(POS), INT, "已清零/尾差量/大额剩余"),
    ("关闭规则合计", "=" + rule_sum_f, len(POS), INT, "R1/R2/R3/不适用互斥"),
    ("覆盖判定合计", "=" + cov_sum_f, len(POS), INT, "覆盖充足/达标/不足互斥"),
    ("审批分级合计", "=" + appr_sum_f, len(POS), INT, "L1/L2/L3/L4/不发起互斥"),
    ("目标状态合计", "=" + target_sum_f, len(POS), INT, "三类关闭目标+保持执行"),
    ("迁移类型合计", "=" + mig_sum_f, len(POS), INT, "标准/补正/不迁移互斥"),
    ("R1全量到货", f'=COUNTIF({S_PO}!X4:X21,"R1全量到货")', CNT_RULE["R1全量到货"], INT, "关闭规则"),
    ("R2尾差容忍", f'=COUNTIF({S_PO}!X4:X21,"R2尾差容忍")', CNT_RULE["R2尾差容忍"], INT, "关闭规则"),
    ("R3长期欠交", f'=COUNTIF({S_PO}!X4:X21,"R3长期欠交")', CNT_RULE["R3长期欠交"], INT, "关闭规则"),
    ("关闭规则不适用", f'=COUNTIF({S_PO}!X4:X21,"不适用-保持执行")', CNT_RULE["不适用-保持执行"], INT, "保持执行"),
    ("建议关闭合计", count_close_formula, len(CLOSED), INT, "R1+R2+R3"),
    ("暂不关闭合计", f'=COUNTIF({S_PO}!Y4:Y21,"暂不关闭")', len(OPEN), INT, "保持执行"),
    ("订单金额合计", f"=SUM({S_PO}!L4:L21)", f2(TOT["order_amount"]), NUM2, "订购金额"),
    ("到货金额合计", f"=SUM({S_PO}!M4:M21)", f2(TOT["receipt_amount"]), NUM2, "到货金额"),
    ("剩余金额合计", f"=SUM({S_PO}!N4:N21)", f2(TOT["remaining_amount"]), NUM2, "剩余金额"),
    ("订单金额勾稽差", "=ROUND(B19-B20-B21,2)", 0.0, NUM2, "订单金额-到货金额-剩余金额=0"),
    ("关闭单预付金额", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!D4:D21)', f2(TOT["close_prepaid"]), NUM2, "关闭单预付原值"),
    ("关闭单到货核销", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!E4:E21)', f2(TOT["close_applied"]), NUM2, "到货比例核销"),
    ("关闭单未核销余额", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!F4:F21)', f2(TOT["close_unapplied"]), NUM2, "未核销余额"),
    ("关闭单确认退款", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!K4:K21)', f2(TOT["close_refund"]), NUM2, "供应商确认可退"),
    ("入账核销金额", f'=SUMIF({S_PRE}!I4:I21,"是",{S_PRE}!J4:J21)', f2(TOT["writeoff_book"]), NUM2, "关闭单入账核销"),
    ("关闭预付勾稽差", "=ROUND(B23-B24-B26-B27,2)", 0.0, NUM2, "预付-到货核销-确认退款-入账核销=0"),
    ("未核销余额勾稽差", "=ROUND(B25-B26-B27,2)", 0.0, NUM2, "未核销余额-确认退款-入账核销=0"),
    ("保持执行入账核销", f'=SUMIF({S_PRE}!I4:I21,"否",{S_PRE}!J4:J21)', 0.0, NUM2, "保持执行不得提前核销"),
    ("核销勾稽差合计", f"=SUM({S_PRE}!L4:L21)", 0.0, NUM2, "逐PO核销勾稽差合计"),
    ("质控冻结阻断数", f'=COUNTIF({S_PO}!Z4:Z21,"质控冻结待处理")', 1, INT, "PO-260918"),
    ("库存覆盖阻断数", f'=COUNTIF({S_PO}!Z4:Z21,"库存覆盖不足")', 2, INT, "PO-260916/PO-260917"),
    ("欠交条件不足数", f'=COUNTIF({S_PO}!Z4:Z21,"欠交未达关闭条件")', 1, INT, "PO-260915"),
]
for r, (name, formula, expected, fmt, note) in enumerate(stats_rows, 4):
    put(ws, r, 1, name)
    put(ws, r, 2, (formula, expected), fmt=fmt)
    put(ws, r, 3, expected, fmt=fmt)
    if fmt == NUM2:
        put(ws, r, 4, (f'=IF(ABS(B{r}-C{r})<0.005,"通过","失败")', "通过"))
    else:
        put(ws, r, 4, (f'=IF(B{r}=C{r},"通过","失败")', "通过"))
    put(ws, r, 5, note)
notes = [
    "勾稽要求：订单金额=到货金额+剩余金额；关闭单预付=到货比例核销+确认退款+入账核销；所有勾稽差必须为0。",
    "计数要求：当前状态、剩余量分档、关闭规则、覆盖判定、审批分级、目标状态、迁移类型均互斥且合计=18。",
    "预付款口径：预付按到货数量比例分摊；保持执行订单只展示测算，不提前入账核销。",
    "状态机红线：审批驳回回退原状态；核销或关闭流水写入失败时不得提交状态变更。",
]
for k, note in enumerate(notes, 38):
    ws.cell(k, 1, note).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=5)
autowidth(ws, [24, 18, 16, 10, 62])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 计算底稿（公式引用的唯一事实源）
ws = wb.create_sheet("计算底稿")
ws.cell(1, 1, f"{ENTITY} · 采购订单关闭计算底稿快照").font = TF
ws.merge_cells("A1:U1")
ws.cell(3, 1, "本表为交付物公式唯一数据源：PO主数据快照（行7-24，18张）、到货验收事件快照（行29-64，36条）。原始事实取自附件02/03/04/05，口径见附件01。").font = NF
ws.merge_cells("A3:U3")
ws.row_dimensions[3].height = 30
ws.cell(5, 1, "PO主数据快照").font = HF
snap_headers = ["PO编号", "SKU", "商品名称", "品类", "供应商", "采购员", "下单日期", "承诺交期", "当前状态", "订购数量", "含税单价", "预付金额", "供应商确认可退", "质控冻结数量", "现有库存", "其他在途", "周均需求", "最低覆盖周数", "目标覆盖周数", "最近到货日", "备注"]
for j, h in enumerate(snap_headers, 1):
    put(ws, 6, j, h, bold=True, fill=HDR)
ws.row_dimensions[6].height = 34
for i, p in enumerate(POS):
    row = PO0 + i
    vals = [p["po"], p["sku"], p["product"], p["category"], p["supplier"], p["buyer"], p["order_date"], p["promised_date"], p["status"], p["qty"], float(p["price"]), float(p["prepaid"]), float(p["refund"]), p["quality_hold"], p["on_hand"], p["other_inbound"], p["weekly_demand"], p["min_cov"], p["target_cov"], p["last_receipt"], "原始事实快照"]
    fmts = {7: "yyyy-mm-dd", 8: "yyyy-mm-dd", 10: INT, 11: NUM2, 12: NUM2, 13: NUM2, 14: INT, 15: INT, 16: INT, 17: INT, 18: NUM6, 19: NUM6, 20: "yyyy-mm-dd"}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
ws.cell(27, 1, "到货验收事件快照").font = HF
for j, h in enumerate(["验收事件ID", "PO编号", "到货日期", "验收数量", "入库批次", "验收状态"], 1):
    put(ws, 28, j, h, bold=True, fill=HDR)
for i, e in enumerate(EVENTS):
    row = EV0 + i
    vals = [e["id"], e["po"], e["day"], e["qty"], e["batch"], e["status"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 3 else INT if j == 4 else None)
autowidth(ws, [14, 12, 22, 12, 30, 10, 14, 14, 12, 12, 12, 14, 16, 14, 12, 12, 12, 14, 14, 14, 18])
wrap_all(ws, 1)
ws.freeze_panes = "A7"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, DELIVERABLE_FILE)
save_cached(wb, out)
cache_verify = verify_cached_file(out)
assert not cache_verify["cache_mismatches"], cache_verify["cache_mismatches"][:5]
assert cache_verify["cached_count"] == cache_verify["formula_count"]
print("saved", out, "formulas=", cache_verify["formula_count"], "cache_max_error=", cache_verify["cache_max_error"])

# ---------- spec / TASK.md / docs / stats ----------
TODAY = date.today().isoformat()
open_detail = "；".join(f"{p['po']}（{p['open_reason']}）" for p in OPEN)
l4_detail = "、".join(p["po"] for p in POS if p["approval"] == "L4财务联合审批")
l3_detail = "、".join(p["po"] for p in POS if p["approval"] == "L3供应链总监")
status_text = "、".join(f"{k}{CNT_STATUS[k]}" for k in ["到货完成", "部分到货", "延期欠交", "质量冻结"])
bucket_text = "、".join(f"{k}{CNT_BUCKET[k]}" for k in ["已清零", "尾差量", "大额剩余"])
rule_text = "、".join(f"{k}{CNT_RULE[k]}" for k in ["R1全量到货", "R2尾差容忍", "R3长期欠交", "不适用-保持执行"])
cov_text = "、".join(f"{k}{CNT_COV[k]}" for k in ["覆盖充足", "覆盖达标", "覆盖不足"])
appr_text = "、".join(f"{k}{CNT_APPR[k]}" for k in appr_order)
target_text = "、".join(f"{k}{CNT_TARGET[k]}" for k in target_order)
mig_text = "、".join(f"{k}{CNT_MIG[k]}" for k in mig_order)
writeoff_tail = sum((p["writeoff_book"] for p in POS if p["rule"] == "R2尾差容忍"), Decimal("0.00"))
writeoff_long = sum((p["writeoff_book"] for p in POS if p["rule"] == "R3长期欠交"), Decimal("0.00"))

prompt = f"""你是{ENTITY}采购经理。基于附件01-05，对截至{REPORT_DATE.isoformat()}仍未归档关闭的18张采购订单执行生命周期末端关闭评估。附件包含订单主数据、验收事件、SKU库存与周需求、预付款条款、审批分级和状态迁移矩阵。

请完成以下工作：
1. 逐PO汇总验收事件，盘点累计到货、剩余数量、剩余比例、当前状态和剩余量分档。
2. 按SKU计算覆盖周数，使用最低覆盖周数与目标覆盖周数判定覆盖充足、覆盖达标或覆盖不足。
3. 严格按优先级适用关闭规则：R1全量到货、R2尾差容忍、R3长期欠交；不满足条件时明确不关闭原因。
4. 按到货数量比例分摊预付款，测算到货比例核销、未核销余额、供应商确认可退、核销损失；区分关闭入账与保持执行测算。
5. 依据关闭规则和入账核销金额输出L1-L4审批分级或不发起，并给出审批角色、材料与时限。
6. 输出当前状态到目标状态的迁移类型、前置校验、迁移动作、异常回退、关闭流水要求和后续跟进。
7. 完成计数闭合和金额勾稽：订单金额=到货金额+剩余金额；关闭单预付=到货比例核销+确认退款+入账核销；所有勾稽差必须为0。

输出一份Excel报告《{DELIVERABLE_FILE}》，至少包含关闭评估总览、PO逐项判定、覆盖周数核验、预付款核销测算、审批分级清单、状态机迁移、统计与核验、计算底稿。不得改写原始事实，不得把保持执行订单的预付款提前核销，不得用口头判断替代公式复算。"""

steps = [
    "读取附件01的关闭口径、尾差阈值、长期欠交阈值、预付款分摊规则、审批矩阵和状态迁移红线，确认评估基准日与18张PO范围。",
    "读取附件02订单主数据，并按PO编号汇总附件03验收事件，复算累计到货数量、剩余数量、到货率、剩余比例、订单金额、到货金额、剩余金额和最近到货日。",
    "读取附件04库存与周需求，按SKU计算可供库存=现有库存+其他在途、覆盖周数=可供库存/周均需求，并对照最低/目标覆盖周数分档。",
    "按R1全量到货、质控冻结阻断、R2尾差容忍、R3长期欠交、不适用的优先级逐PO判定关闭规则；对暂不关闭订单输出质控、库存或欠交条件原因。",
    "读取附件05预付款条款，按到货数量比例计算到货比例核销和未核销余额，扣除供应商确认可退后得到核销损失；仅建议关闭订单确认入账核销。",
    "根据关闭规则与入账核销金额映射L1采购专员备案、L2采购经理、L3供应链总监、L4财务联合审批或不发起，并补齐角色、材料、时限。",
    "根据当前状态和关闭建议生成目标状态、迁移类型、前置校验、迁移动作、异常回退、关闭流水要求和后续跟进。",
    "在统计与核验表中闭合所有计数和金额：状态、剩余量分档、关闭规则、覆盖判定、审批分级、目标状态、迁移类型合计均为18；金额勾稽差为0。",
]

golden = f"""已完成{ENTITY}截至{REPORT_DATE.isoformat()}的18张采购订单关闭评估，交付物为《{DELIVERABLE_FILE}》。结论如下。

1. PO剩余量与状态盘点：18张PO、36条验收事件全部纳入。当前状态为{status_text}；剩余量分档为{bucket_text}。订单金额合计{TOT['order_amount']:,.2f}元，到货金额{TOT['receipt_amount']:,.2f}元，剩余金额{TOT['remaining_amount']:,.2f}元，订单金额勾稽差0.00元。
2. 覆盖周数与库存阈值：{cov_text}。PO-260916与PO-260917因覆盖低于最低阈值被阻断；PO-260903虽库存覆盖不足但已全量到货，按R1规则不受剩余量供应风险影响。
3. 关闭规则：{rule_text}。建议关闭14张，暂不关闭4张；暂不关闭明细为{open_detail}。
4. 预付款核销：关闭单预付原值{TOT['close_prepaid']:,.2f}元，到货比例核销{TOT['close_applied']:,.2f}元，未核销余额{TOT['close_unapplied']:,.2f}元，供应商确认退款{TOT['close_refund']:,.2f}元，入账核销{TOT['writeoff_book']:,.2f}元，勾稽差0.00元。尾差关闭入账核销{writeoff_tail:,.2f}元，长期欠交关闭入账核销{writeoff_long:,.2f}元；保持执行订单入账核销为0.00元。
5. 审批分级：{appr_text}。{l4_detail}因入账核销超过3000元进入财务联合审批；{l3_detail}为长期欠交关闭，由供应链总监审批。
6. 状态机迁移：目标状态为{target_text}；迁移类型为{mig_text}。所有关闭迁移均要求先完成审批、冻结剩余量、核销预付款并写入关闭流水；审批驳回回退原状态，核销或流水写入失败不得提交状态变更。

报告包含8个工作表：关闭评估总览、PO逐项判定、覆盖周数核验、预付款核销测算、审批分级清单、状态机迁移、统计与核验、计算底稿。全部关键结果由Excel公式复算并写入缓存，统计与核验表显示计数闭合、金额勾稽差均为0。"""

long_attach1 = "必须读取长附件。关闭判断依赖五份附件的联合约束：附件01提供规则优先级和阈值，附件02提供订单原始事实，附件03提供逐笔验收事件，附件04提供库存与周需求，附件05提供预付款、审批和状态机矩阵。缺少任一附件都会把剩余量、覆盖周数、核销金额、审批级别或迁移处理误判。"
long_attach2 = "理想回复附件是必要的，因为18张PO的逐行判定、36条验收事件复算、18个SKU覆盖周数、预付款逐笔勾稽、审批分级和状态迁移无法在一个短文本表格中完整审计。Excel交付物保留公式与计算底稿，可复核每个结果来源。"


def rubric(core, standard, professional, evidence, tolerance, boundary, failure):
    return [core, standard, professional, evidence, tolerance, boundary, failure]


rubrics = [
    rubric(
        "数据范围与PO状态盘点完整",
        f"覆盖18张PO和36条验收事件；当前状态分布必须为到货完成{CNT_STATUS['到货完成']}、部分到货{CNT_STATUS['部分到货']}、延期欠交{CNT_STATUS['延期欠交']}、质量冻结{CNT_STATUS['质量冻结']}；剩余量分档必须为已清零{CNT_BUCKET['已清零']}、尾差量{CNT_BUCKET['尾差量']}、大额剩余{CNT_BUCKET['大额剩余']}。",
        "关闭评估的第一步是建立对象全集和状态基线。若状态盘点不完整，后续关闭规则、审批级别和迁移目标都会失去可追溯对象。",
        "交付物《PO逐项判定》《统计与核验》；证据源为附件02 PO主数据与附件03到货验收事件。",
        "计数必须为整数且分组合计=18；事件总数必须=36；不允许任何计数容差。",
        "状态可用同义表述解释，但必须能映射回四类原始状态；不得把目标状态混入当前状态盘点。",
        "常见失败为抽样评估、漏算验收事件、把关闭建议当作当前状态、未区分已清零/尾差量/大额剩余。",
    ),
    rubric(
        "到货与剩余量复算准确",
        f"逐PO用验收事件SUMIFS复算累计到货；剩余数量=订购数量-累计到货；订单金额{TOT['order_amount']:,.2f}元=到货金额{TOT['receipt_amount']:,.2f}元+剩余金额{TOT['remaining_amount']:,.2f}元，勾稽差0.00元。",
        "剩余量是关闭规则的直接输入，必须从事件级事实复算，不能直接抄汇总或凭状态估算。金额勾稽能暴露漏单、重复计入和单价错用。",
        "交付物《PO逐项判定》《统计与核验》；计算底稿到货事件快照行29-64。",
        "数量必须为整数；金额保留2位；订单金额勾稽差容忍度为0.00元。",
        "可用透视表或等效SQL复核，但最终报告必须保留可追踪公式；超收时剩余数量按0列示的业务口径可接受，本批数据无超收。",
        "常见失败为直接引用订购数量当到货数量、漏掉第二批到货、用不含税价或错误单价、金额合计不闭合。",
    ),
    rubric(
        "覆盖周数与库存阈值判定正确",
        f"覆盖周数=(现有库存+其他在途)/周均需求；分布必须为覆盖充足{CNT_COV['覆盖充足']}、覆盖达标{CNT_COV['覆盖达标']}、覆盖不足{CNT_COV['覆盖不足']}；PO-260916与PO-260917因覆盖不足阻断关闭。",
        "库存覆盖反映关闭剩余供应后的需求风险。最低覆盖是关闭门槛，目标覆盖只是充足性分档，二者不能混用。",
        "交付物《覆盖周数核验》；证据源为附件04 SKU库存与周需求台账。",
        "覆盖周数保留6位小数；分档边界必须严格按≥目标、≥最低、<最低执行；计数合计=18。",
        "四舍五入显示格式可不同，但原始判定必须用未舍入值；其他在途不得包含本PO未交数量。",
        "常见失败为把本PO剩余量计入可供库存、用月需求代替周需求、颠倒最低/目标阈值、忽略覆盖不足对R2/R3的阻断。",
    ),
    rubric(
        "关闭规则适用与优先级正确",
        f"规则分布必须为R1全量到货{CNT_RULE['R1全量到货']}、R2尾差容忍{CNT_RULE['R2尾差容忍']}、R3长期欠交{CNT_RULE['R3长期欠交']}、不适用{CNT_RULE['不适用-保持执行']}；建议关闭{len(CLOSED)}、暂不关闭{len(OPEN)}。",
        "关闭规则是互斥判定，必须按R1、质控阻断、R2、R3、不适用的顺序执行。满足数量条件但库存不足或质量冻结时不得关闭。",
        "交付物《PO逐项判定》《关闭评估总览》；口径源为附件01关闭规则口径。",
        "尾差上限=MAX(10件,订购数量×1%)；长期欠交要求逾期≥45天且最近到货距今≥30天；计数不允许偏差。",
        "可用流程图或文字说明规则，只要条件和优先级完全一致；R1全量到货不因库存覆盖不足而阻断。",
        "常见失败为先看长期欠交再看尾差、忽略质控冻结、把剩余比例而非剩余件数用于尾差、未说明不适用原因。",
    ),
    rubric(
        "暂不关闭例外处理可执行",
        f"4张暂不关闭订单必须逐单给出原因：{open_detail}；并分别输出继续催交、补足库存或质量处置动作。",
        "关闭评估不是只输出可关闭清单。对不能关闭的订单，必须保留原状态并给出可执行的后续处置，否则会造成供应链跟进了断。",
        "交付物《PO逐项判定》不关闭原因/处理动作列、《状态机迁移》后续跟进列。",
        "暂不关闭计数必须=4；原因分类必须为质控冻结待处理1、库存覆盖不足2、欠交未达关闭条件1。",
        "处置措辞可调整，但必须与根因匹配；不得只因欠交金额大就越过规则关闭。",
        "常见失败为只写“暂不关闭”不写原因、所有例外都给同一建议、把质控冻结订单也提交关闭审批。",
    ),
    rubric(
        "预付款核销测算与入账边界正确",
        f"预付按到货数量比例分摊；关闭单预付{TOT['close_prepaid']:,.2f}元、到货核销{TOT['close_applied']:,.2f}元、未核销{TOT['close_unapplied']:,.2f}元、确认退款{TOT['close_refund']:,.2f}元、入账核销{TOT['writeoff_book']:,.2f}元；勾稽差0.00元。",
        "预付款核销既是财务问题也是关闭前置条件。保持执行订单可以展示测算，但不得提前入账核销，否则会虚增损失并扭曲审批级别。",
        "交付物《预付款核销测算》《统计与核验》；证据源为附件05预付款条款。",
        "金额保留2位，Decimal+ROUND_HALF_UP；关闭单预付=到货核销+确认退款+入账核销，勾稽差必须为0.00元。",
        "分摊公式可用等价的到货比例表达；若合同另有逐票抵减条款应说明，但本批合同口径为按到货数量比例分摊。",
        "常见失败为用订单金额比例而非数量比例、把供应商确认可退直接当核销损失、保持执行订单也入账、退款与核销重复计入。",
    ),
    rubric(
        "关闭审批分级正确",
        f"审批分布必须为L1采购专员备案{CNT_APPR['L1采购专员备案']}、L2采购经理{CNT_APPR['L2采购经理']}、L3供应链总监{CNT_APPR['L3供应链总监']}、L4财务联合审批{CNT_APPR['L4财务联合审批']}、不发起{CNT_APPR['不发起']}；{l4_detail}进入L4。",
        "审批分级要同时反映关闭类型和财务 exposure。长期欠交至少升级到供应链总监，高核销金额必须触发财务联合审批。",
        "交付物《审批分级清单》《关闭评估总览》；矩阵源为附件05审批分级矩阵。",
        "L4阈值为入账核销>3000元，L3阈值为>1000元或R3长期欠交；计数合计=18，不允许偏差。",
        "审批角色可因组织称谓略有差异，但不得降低级别；不发起订单不得伪造审批流。",
        "常见失败为只按剩余金额分级、漏掉L4高核销单、把长期欠交留在专员备案、审批材料和时限缺失。",
    ),
    rubric(
        "状态机迁移处理完整",
        f"目标状态分布必须为{target_text}；迁移类型分布必须为{mig_text}；关闭迁移必须有前置校验、迁移动作、异常回退和关闭流水要求。",
        "订单关闭是状态机变更，不是简单改状态字段。必须先审批、冻结剩余量、完成核销并写入流水；任何一步失败都不能提交状态变更。",
        "交付物《状态机迁移》；规则源为附件05状态迁移矩阵。",
        "目标状态和迁移类型计数均必须合计=18；不迁移必须=4；前置校验结果不允许空白。",
        "迁移动作措辞可调整，但必须表达审批、冻结、核销、流水、归档顺序；驳回回退语义不可省略。",
        "常见失败为直接把所有建议关闭订单改成已关闭、不区分标准/补正迁移、缺少失败回退、保持执行订单也写关闭流水。",
    ),
    rubric(
        "计数闭合与金额勾稽可审计",
        "统计与核验表必须同时闭合当前状态、剩余量分档、关闭规则、覆盖判定、审批分级、目标状态、迁移类型，所有合计=18；订单金额与预付款勾稽差均为0.00元。",
        "关闭评估跨订单、库存、财务和状态机四个域，只有计数闭合与金额勾稽同时为0，才能证明没有漏行、重复行或口径断裂。",
        "交付物《统计与核验》；同时抽查《关闭评估总览》和《预付款核销测算》校验区。",
        "计数容差为0；金额勾稽差容差为0.00元；百分比或覆盖率显示至少6位小数。",
        "可以增加额外审计维度，但不得用文本结论替代公式；若使用辅助底稿，底稿必须与附件原始事实一致。",
        "常见失败为只验总数不验分布、公式引用错误区域、用静态手工数代替公式、勾稽差用四舍五入掩盖。",
    ),
    rubric(
        "加分项：关闭决策的风险洞察与治理建议",
        "在准确判定之外，能识别高优先级风险：PO-260912入账核销3100.00元需财务联合审批；PO-260916/PO-260917需先补库存覆盖；PO-260918需先处理质量冻结；并给出供应商追偿、补货或复盘建议。",
        "优秀答案不仅执行规则，还能把关闭结果转化为采购治理动作，降低供应中断、资金损失和重复欠交风险。",
        "交付物《PO逐项判定》处理动作、《状态机迁移》后续跟进、《关闭评估总览》金额与审批摘要。",
        "加分项不改变必需项数值；若引用金额，PO-260912入账核销必须为3100.00元，总入账核销必须为5306.50元。",
        "风险排序可有合理差异，但必须基于核销金额、覆盖不足、质控冻结或长期欠交证据；不得泛泛而谈。",
        "常见失败为只复述规则无业务建议、把保持执行订单写成已关闭、忽略高核销供应商追偿、建议与责任岗位/时限缺失。",
    ),
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID,
    "meta_hit": True,
    "industry": INDUSTRY,
    "s2": S2,
    "s3": S3,
    "skill_desc": SKILL_DESC,
    "roles": ROLES,
    "ability": ABILITY,
    "prompt": prompt,
    "attach_list": "\n".join(ATTACH_FILES),
    "long_attach1": long_attach1,
    "steps": steps,
    "golden": golden,
    "deliverable": DELIVERABLE_FILE,
    "long_attach2": long_attach2,
    "rubrics": rubrics,
    "qualification": "5年以上采购运营/供应链计划经验，熟悉采购订单关闭、库存覆盖、预付款核销与审批控制；能审计Excel公式与状态机迁移。",
    "difficulty": "high",
    "online": False,
}
assert "ability_options" not in spec and "ability_pick" not in spec
assert spec["ability"] == ABILITY and ABILITY.count("[4/6]") == 1
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)

ability_md = ABILITY.replace("|||", r"\|\|\|")
task_md = f"""---
title: 关闭采购订单 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 关闭采购订单 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ability_md} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby采购订单关闭评估。18张PO处于生命周期末端，任务链路为PO剩余量与状态盘点→覆盖周数与库存阈值判定→关闭规则适用（全量到货/尾差容忍/长期欠交）→预付款核销测算→关闭审批分级→状态机迁移处理。报告基准日为{REPORT_DATE.isoformat()}。

## 与同波其他题区隔

- 本题是**关闭采购订单**（T2，生命周期末端关闭），与同波T1核验采购订单参数区隔：T1是下单/执行前置核验，本题是关闭前剩余量、库存、预付款、审批与状态迁移。
- 本题不创建采购订单草稿，不跟踪常规交期，不把计划需求转换为PO；这些分别属于同波P2题。
- 核心证据是18张PO、36条验收事件、18个SKU覆盖周数、关闭规则互斥适用、预付款按到货比例核销、L1-L4审批分级和状态机迁移回退红线。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组二契约。ability 为异常形态 verbatim：6项但带 `[4/6]` 后缀；`spec.json` 只写完整 `ability` 串，不写 `ability_options`/`ability_pick`。**平台能力选项数量/顺序以领取时为准**。

## 关键数字（tmp/stats.json 实算）

- 范围：18张PO、36条验收事件；当前状态{status_text}；剩余量分档{bucket_text}。
- 覆盖：{cov_text}；关闭规则{rule_text}；建议关闭{len(CLOSED)}、暂不关闭{len(OPEN)}。
- 金额：订单{TOT['order_amount']:,.2f}元、到货{TOT['receipt_amount']:,.2f}元、剩余{TOT['remaining_amount']:,.2f}元；订单金额勾稽差0.00元。
- 预付款：关闭单预付{TOT['close_prepaid']:,.2f}元、到货核销{TOT['close_applied']:,.2f}元、未核销{TOT['close_unapplied']:,.2f}元、确认退款{TOT['close_refund']:,.2f}元、入账核销{TOT['writeoff_book']:,.2f}元；勾稽差0.00元。
- 审批：{appr_text}；状态目标{target_text}；迁移类型{mig_text}。
- 交付物：8个工作表，公式{cache_verify['formula_count']}个，OOXML缓存{cache_verify['cached_count']}个，缓存回读最大误差{cache_verify['cache_max_error']}，公式语义独立复算最大误差{err}。

## 产物清单

- `attachments/`（5）：{ '、'.join(ATTACH_FILES) }
- `deliverables/`（1）：{DELIVERABLE_FILE}（真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as fo:
    fo.write(task_md)

doc_md = f"""---
title: 关闭采购订单 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 关闭采购订单

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | PO剩余量状态盘点、覆盖周数库存阈值、关闭规则、预付款核销、审批分级、状态机迁移 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：PO剩余量与状态盘点、覆盖周数与库存阈值判定、关闭规则适用、预付款核销测算、关闭审批分级、状态机迁移处理。
- ability为异常形态verbatim（6项带后缀）；spec.json只写完整ability串，不写ability_options/ability_pick；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 关闭对象：棉朵BloomBaby截至{REPORT_DATE.isoformat()}仍未归档关闭的18张采购订单，36条验收事件，覆盖快消耗材、喂养用品、服饰纺织、洗护用品、妈妈用品。
- 关闭规则优先级：R1全量到货→质控冻结阻断→R2尾差容忍→R3长期欠交→不适用；尾差上限=MAX(10件,订购数量×1%)；长期欠交要求逾期≥45天且最近到货距今≥30天。
- 覆盖周数=(现有库存+其他在途)/周均需求；其他在途不含本PO未交数量；低于最低覆盖周数时阻断R2/R3关闭。
- 预付款按到货数量比例分摊；关闭单预付=到货比例核销+确认退款+入账核销；保持执行订单只测算不提前入账。
- 审批分级：L1采购专员备案、L2采购经理、L3供应链总监、L4财务联合审批、不发起；入账核销>3000元必须L4。
- 状态机：审批驳回回退原状态；核销或关闭流水写入失败不得提交状态变更。

## 与同波题目的实质区隔

本题是“关闭采购订单”P1题（组二meta），处理采购订单生命周期末端。T1“核验采购订单参数”处理订单创建/执行前参数完整性与条款勾稽；T3/T6是创建采购订单草稿；T4是供应商交期跟踪；T5是采购计划需求转换。本题不新增订单、不做常规催交跟踪，而是决定是否可关闭剩余量、如何核销预付款、走哪级审批以及如何安全迁移状态机。

## 关键数字（stats.json实算）

- 范围：18张PO、36条验收事件；当前状态{status_text}；剩余量分档{bucket_text}。
- 覆盖：{cov_text}；规则：{rule_text}；建议关闭{len(CLOSED)}、暂不关闭{len(OPEN)}（{open_detail}）。
- 金额：订单{TOT['order_amount']:,.2f}元、到货{TOT['receipt_amount']:,.2f}元、剩余{TOT['remaining_amount']:,.2f}元，勾稽差0.00元。
- 预付款：关闭单预付{TOT['close_prepaid']:,.2f}元、到货核销{TOT['close_applied']:,.2f}元、未核销{TOT['close_unapplied']:,.2f}元、退款{TOT['close_refund']:,.2f}元、入账核销{TOT['writeoff_book']:,.2f}元，勾稽差0.00元。
- 审批：{appr_text}；目标状态：{target_text}；迁移：{mig_text}。
- 公式：{cache_verify['formula_count']}个；OOXML缓存：{cache_verify['cached_count']}个；缓存回读最大误差{cache_verify['cache_max_error']}；公式语义独立复算最大误差{err}。

## 产物清单

- attachments/：{ '、'.join(ATTACH_FILES) }
- deliverables/：{DELIVERABLE_FILE}（8表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as fo:
    fo.write(doc_md)

stats = {
    "tid": TID,
    "entity": ENTITY,
    "company": COMPANY,
    "report_date": REPORT_DATE.isoformat(),
    "po_count": len(POS),
    "receipt_events": len(EVENTS),
    "closed_count": len(CLOSED),
    "open_count": len(OPEN),
    "status_counts": {k: CNT_STATUS[k] for k in ["到货完成", "部分到货", "延期欠交", "质量冻结"]},
    "remaining_bucket_counts": {k: CNT_BUCKET[k] for k in ["已清零", "尾差量", "大额剩余"]},
    "rule_counts": {k: CNT_RULE[k] for k in ["R1全量到货", "R2尾差容忍", "R3长期欠交", "不适用-保持执行"]},
    "coverage_counts": {k: CNT_COV[k] for k in ["覆盖充足", "覆盖达标", "覆盖不足"]},
    "approval_counts": {k: CNT_APPR[k] for k in appr_order},
    "target_state_counts": {k: CNT_TARGET[k] for k in target_order},
    "migration_counts": {k: CNT_MIG[k] for k in mig_order},
    "amounts": {
        "order_amount": float(TOT["order_amount"]),
        "receipt_amount": float(TOT["receipt_amount"]),
        "remaining_amount": float(TOT["remaining_amount"]),
        "order_reconciliation_diff": float(TOT["order_amount"] - TOT["receipt_amount"] - TOT["remaining_amount"]),
        "prepaid_all": float(TOT["prepaid"]),
        "prepay_applied_all": float(TOT["prepay_applied"]),
        "unapplied_all": float(TOT["unapplied"]),
        "close_prepaid": float(TOT["close_prepaid"]),
        "close_applied": float(TOT["close_applied"]),
        "close_unapplied": float(TOT["close_unapplied"]),
        "close_refund": float(TOT["close_refund"]),
        "writeoff_book": float(TOT["writeoff_book"]),
        "close_reconciliation_diff": float(TOT["close_prepaid"] - TOT["close_applied"] - TOT["close_refund"] - TOT["writeoff_book"]),
        "unapplied_reconciliation_diff": float(TOT["close_unapplied"] - TOT["close_refund"] - TOT["writeoff_book"]),
        "writeoff_tail": float(writeoff_tail),
        "writeoff_long": float(writeoff_long),
    },
    "nonclosure": [{"po": p["po"], "reason": p["open_reason"], "action": p["action"]} for p in OPEN],
    "writeoff_by_po": {p["po"]: float(p["writeoff_book"]) for p in POS if p["writeoff_book"] > 0},
    "l4_pos": [p["po"] for p in POS if p["approval"] == "L4财务联合审批"],
    "per_po": [{
        "po": p["po"], "sku": p["sku"], "status": p["status"], "qty": p["qty"], "received": p["received"],
        "remaining_qty": p["remaining_qty"], "coverage": p["coverage"], "coverage_grade": p["coverage_grade"],
        "rule": p["rule"], "recommendation": p["recommendation"], "approval": p["approval"],
        "target_state": p["target_state"], "migration_type": p["migration_type"],
        "writeoff_book": float(p["writeoff_book"]), "refund_book": float(p["refund_book"]),
    } for p in POS],
    "thresholds": {
        "tail_abs_qty": TAIL_ABS_QTY,
        "tail_pct": float(TAIL_PCT),
        "long_overdue_days": LONG_OVERDUE_DAYS,
        "no_movement_days": NO_MOVEMENT_DAYS,
        "l3_writeoff_threshold": float(L3_WRITEOFF_THRESHOLD),
        "l4_writeoff_threshold": float(L4_WRITEOFF_THRESHOLD),
    },
    "attachments": ATTACH_FILES,
    "deliverable": DELIVERABLE_FILE,
    "worksheet_count": 8,
    "formula_count": cache_verify["formula_count"],
    "cached_count": cache_verify["cached_count"],
    "formula_semantics_max_error": err,
    "cache_max_error": cache_verify["cache_max_error"],
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("spec/TASK/docs/stats written")

# ---------- forbidden-brand scan and package hygiene ----------
import shutil

FORBIDDEN_TERMS = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]


def scan_text_blob(text, path, hits):
    low = text.lower()
    for term in FORBIDDEN_TERMS:
        if term in text or term.lower() in low:
            hits.append((path, term))


def scan_path(path, hits):
    if path.endswith(".xlsx"):
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if name.endswith((".xml", ".rels")):
                    scan_text_blob(z.read(name).decode("utf-8", "ignore"), f"{path}:{name}", hits)
        return
    try:
        with open(path, "r", encoding="utf-8") as fi:
            scan_text_blob(fi.read(), path, hits)
    except (UnicodeDecodeError, OSError):
        return


removed_hygiene = []
for root, dirs, files in os.walk(PKG):
    for d in list(dirs):
        if d == "__pycache__":
            target = os.path.join(root, d)
            shutil.rmtree(target)
            removed_hygiene.append(target)
    for f in files:
        if f == ".DS_Store":
            target = os.path.join(root, f)
            os.remove(target)
            removed_hygiene.append(target)

scan_hits = []
for root, _dirs, files in os.walk(PKG):
    for f in files:
        scan_path(os.path.join(root, f), scan_hits)
scan_path(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), scan_hits)
assert not scan_hits, scan_hits[:10]

stats_path = os.path.join(HERE, "stats.json")
with open(stats_path, encoding="utf-8") as fi:
    stats_obj = json.load(fi)
stats_obj["forbidden_scan"] = {"term_count": len(FORBIDDEN_TERMS), "hits": 0, "scope": "answers/<tid>含xlsx内部XML + docs/tasks/<tid>.md"}
stats_obj["hygiene_removed"] = removed_hygiene
with open(stats_path, "w", encoding="utf-8") as fo:
    json.dump(stats_obj, fo, ensure_ascii=False, indent=1)
print("forbidden scan hits=0; hygiene clean")
