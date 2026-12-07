#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037470616358697 采购订单参数核验答案包生成器。"""
import json, os, re, zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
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
TID = "7709037470616358697"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
TODAY = date(2026, 12, 4)
REPORT_DATE = date(2026, 11, 30)
PRICE_TOL = 0.01
AMOUNT_TOL = 0.01
FX_TOL = 0.000001
LOGISTICS_BUFFER_DAYS = 2
FX_RATES = {"CNY": 1.0, "USD": 7.12, "EUR": 7.78, "JPY": 0.0475}
for p in (ATT, DEL, HERE):
    os.makedirs(p, exist_ok=True)

def D(y, m, dd):
    return date(y, m, dd)

def blank(v):
    return v is None or v == ""

def num(v):
    return 0.0 if blank(v) else float(v)

def ser(v):
    return 0.0 if blank(v) else float(to_excel(v))

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def q2(value):
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

def money(value):
    return float(q2(value))

def line(line_id, po_id, line_no, supplier_id, supplier_name, sku, item_name, qty, unit_price, currency,
         tax_rate, order_date, required_date, address_code, buyer, requisition_id, lane_key, incoterm,
         payment_days, shipping_mode, cold_required, uom="件"):
    return dict(line_id=line_id, po_id=po_id, line_no=line_no, supplier_id=supplier_id,
                supplier_name=supplier_name, sku=sku, item_name=item_name, qty=qty, uom=uom,
                unit_price=unit_price, currency=currency, tax_rate=tax_rate, order_date=order_date,
                required_date=required_date, address_code=address_code, buyer=buyer,
                requisition_id=requisition_id, lane_key=lane_key, incoterm=incoterm,
                payment_days=payment_days, shipping_mode=shipping_mode, cold_required=cold_required,
                contract_key=f"{supplier_id}|{sku}")

LINES = [
 line("L001","PO-202611-001",1,"SUP-01","上海柔护供应链有限公司","BB-NBT-001","新生儿纸尿裤S码",1200,48.5,"CNY",0.13,D(2026,11,2),D(2026,12,6),"WH-SH-01","陈澈","RQ-1001","SH-SH-TRUCK","FOB",45,"公路",0),
 line("L002","PO-202611-001",2,"SUP-01","上海柔护供应链有限公司","BB-WIP-002","婴儿柔湿巾80抽",1800,12.8,"CNY",0.13,D(2026,11,2),D(2026,12,6),"WH-SH-01","陈澈","RQ-1002","SH-SH-TRUCK","FOB",45,"公路",0),
 line("L003","PO-202611-002",1,"SUP-02","杭州安婴智造有限公司","","宽口奶瓶240ml（SKU待补）",600,35.5,"CNY",0.13,D(2026,11,3),D(2026,12,12),"WH-SH-01","赵岚","RQ-1003","HZ-SH-TRUCK","FOB",30,"公路",0),
 line("L004","PO-202611-002",2,"SUP-02","杭州安婴智造有限公司","BB-STR-008","密封储奶袋50只装",900,8.6,"CNY",0.13,D(2026,11,3),D(2026,12,10),"WH-SH-01","赵岚","","HZ-SH-TRUCK","CIF",30,"公路",0),
 line("L005","PO-202611-003",1,"SUP-03","苏州贝洁生活用品有限公司","BB-TOW-009","六层纱布浴巾",None,69.0,"CNY",0.13,D(2026,11,4),D(2026,12,15),"WH-OLD-01","周宁","RQ-1005","SZ-SH-TRUCK","FOB",30,"公路",0),
 line("L006","PO-202611-003",2,"SUP-03","苏州贝洁生活用品有限公司","BB-BAT-007","婴儿洗发沐浴露",750,28.9,"CNY",0.13,D(2026,11,4),D(2026,12,10),"WH-SH-01","周宁","RQ-1006","SZ-SH-TRUCK","FOB",30,"公路",0),
 line("L007","PO-202611-004",1,"SUP-04","宁波童安服饰有限公司","BB-CLO-005","纯棉连体衣66码",500,None,"CNY",0.13,D(2026,11,5),D(2026,12,18),"WH-SH-01","吴笛","RQ-1007","NB-SH-TRUCK","FOB",30,"公路",0),
 line("L008","PO-202611-004",2,"SUP-04","宁波童安服饰有限公司","BB-TYE-010","硅胶牙胶",800,6.2,"CNY",0.13,D(2026,11,5),D(2026,12,20),"WH-SH-01","吴笛","RQ-1008","NB-SH-TRUCK","FOB",30,"公路",0),
 line("L009","PO-202611-005",1,"SUP-05","广州初乳营养品有限公司","BB-FRM-004","婴幼儿米粉1段",1000,55.0,"",0.13,D(2026,11,6),D(2026,12,18),"WH-SH-01","郑乔","RQ-1009","GZ-SH-TRUCK","CIF",45,"公路",0),
 line("L010","PO-202611-005",2,"SUP-05","广州初乳营养品有限公司","BB-PRO-011","婴幼儿益生菌滴剂",400,88.0,"USD",None,D(2026,11,6),D(2026,12,20),"WH-SH-02","郑乔","RQ-1010","GZ-SH-TRUCK","CIF",30,"公路",1),
 line("L011","PO-202611-006",1,"SUP-06","青岛婴童食品有限公司","BB-TOF-006","果蔬磨牙饼干",1400,15.5,"CNY",0.13,D(2026,11,9),D(2026,12,18),"WH-SH-01","孙澄","RQ-1011","QD-SH-RAIL","FOB",30,"铁路",0),
 line("L012","PO-202611-006",2,"SUP-06","青岛婴童食品有限公司","BB-FRM-004","婴幼儿米粉1段",600,52.8,"CNY",0.09,D(2026,11,9),None,"WH-SH-01","孙澄","RQ-1012","QD-SH-RAIL","FOB",30,"铁路",0),
 line("L013","PO-202611-007",1,"SUP-01","上海柔护供应链有限公司","BB-NBT-001","新生儿纸尿裤S码",1500,49.1,"CNY",0.13,D(2026,11,12),D(2026,11,25),"WH-SH-01","陈澈","RQ-1001","SH-SH-EXPRESS","FOB",30,"公路",0),
 line("L014","PO-202611-008",1,"SUP-02","杭州安婴智造有限公司","BB-BTL-003","宽口奶瓶240ml",300,34.6,"CNY",0.13,D(2026,11,12),D(2026,12,12),"","赵岚","RQ-1014","HZ-SH-TRUCK","FOB",30,"公路",0),
 line("L015","PO-202611-009",1,"SUP-03","苏州贝洁生活用品有限公司","BB-HAT-012","婴儿遮阳帽",650,25.8,"CNY",0.13,D(2026,11,10),D(2026,11,24),"WH-SU-01","周宁","RQ-1015","SZ-SH-TRUCK","FOB",30,"公路",0),
 line("L016","PO-202611-010",1,"SUP-04","宁波童安服饰有限公司","BB-BIB-013","婴儿防水围嘴",900,3.55,"USD",0.13,D(2026,11,16),D(2026,12,25),"WH-NB-01","吴笛","RQ-1016","NB-SH-TRUCK","FOB",60,"公路",0),
 line("L017","PO-202611-011",1,"SUP-05","广州初乳营养品有限公司","BB-PRO-011","婴幼儿益生菌滴剂",250,88.0,"USD",0.09,D(2026,11,18),D(2026,11,27),"WH-SH-02","郑乔","RQ-1017","GZ-SH-COLD-OLD","CIF",30,"公路",1),
 line("L018","PO-202611-012",1,"SUP-06","青岛婴童食品有限公司","BB-RUS-015","婴幼儿磨牙米饼",800,18.2,"CNY",0.13,D(2026,11,20),None,"","孙澄","RQ-1018","","FOB",30,"铁路",0),
 line("L019","PO-202611-013",1,"SUP-01","上海柔护供应链有限公司","BB-WIP-002","婴儿柔湿巾80抽",1000,12.8,"CNY",0.13,D(2026,11,23),D(2027,1,5),"WH-SH-01","陈澈","RQ-1019","SH-SH-TRUCK","FOB",45,"公路",0),
 line("L020","PO-202611-014",1,"SUP-03","苏州贝洁生活用品有限公司","BB-BAT-007","婴儿洗发沐浴露",600,28.9,"CNY",0.13,D(2026,11,24),D(2027,1,8),"WH-SH-01","周宁","RQ-1020","SZ-SH-TRUCK","FOB",30,"公路",0),
 line("L021","PO-202611-015",1,"SUP-06","青岛婴童食品有限公司","BB-RUS-015","婴幼儿磨牙米饼",700,18.2,"CNY",0.13,D(2026,11,25),D(2027,1,10),"WH-SH-01","孙澄","RQ-1021","QD-SH-RAIL","FOB",30,"铁路",0),
]

def req(req_id, sku, qty, requester, dept, approved_date, required_date, status):
    return dict(requisition_id=req_id, sku=sku, qty=qty, uom="件", requester=requester,
                department=dept, approved_date=approved_date, required_date=required_date, status=status)

REQS = [
 req("RQ-1001","BB-NBT-001",2000,"陈澈","商城运营部",D(2026,10,28),D(2026,12,6),"已批准"),
 req("RQ-1002","BB-WIP-002",1800,"陈澈","商城运营部",D(2026,10,28),D(2026,12,6),"已批准"),
 req("RQ-1003","BB-BTL-003",600,"赵岚","门店运营部",D(2026,10,29),D(2026,12,12),"已批准"),
 req("RQ-1004","BB-STR-008",400,"赵岚","门店运营部",D(2026,10,29),D(2026,12,20),"已批准"),
 req("RQ-1005","BB-TOW-009",500,"周宁","会员运营部",D(2026,10,30),D(2026,12,15),"已批准"),
 req("RQ-1006","BB-BAT-007",750,"周宁","会员运营部",D(2026,10,30),D(2026,12,10),"已批准"),
 req("RQ-1007","BB-CLO-005",500,"吴笛","品类管理部",D(2026,10,31),D(2026,12,18),"已批准"),
 req("RQ-1008","BB-TOW-009",1000,"吴笛","品类管理部",D(2026,10,31),D(2026,12,20),"已批准"),
 req("RQ-1009","BB-FRM-004",1000,"郑乔","营养品品类部",D(2026,11,1),D(2026,12,18),"已批准"),
 req("RQ-1010","BB-PRO-011",400,"郑乔","营养品品类部",D(2026,11,1),D(2026,12,20),"已批准"),
 req("RQ-1011","BB-TOF-006",1200,"孙澄","辅食零品类部",D(2026,11,2),D(2026,12,18),"已批准"),
 req("RQ-1012","BB-FRM-004",600,"孙澄","辅食零品类部",D(2026,11,2),D(2026,12,20),"已批准"),
 req("RQ-1013","BB-NBT-001",500,"陈澈","商城运营部",D(2026,11,3),D(2026,12,25),"已批准"),
 req("RQ-1014","BB-BTL-003",300,"赵岚","门店运营部",None,D(2026,12,12),"待批准"),
 req("RQ-1015","BB-HAT-012",650,"周宁","会员运营部",D(2026,11,4),D(2026,11,20),"已批准"),
 req("RQ-1016","BB-BIB-013",900,"吴笛","品类管理部",D(2026,11,5),D(2026,12,25),"已批准"),
 req("RQ-1017","BB-PRO-011",250,"郑乔","营养品品类部",D(2026,11,6),D(2026,12,5),"已批准"),
 req("RQ-1018","BB-RUS-015",800,"孙澄","辅食零品类部",D(2026,11,7),D(2026,12,20),"已批准"),
 req("RQ-1019","BB-WIP-002",1000,"陈澈","商城运营部",D(2026,11,20),D(2027,1,5),"已批准"),
 req("RQ-1020","BB-BAT-007",600,"周宁","会员运营部",D(2026,11,21),D(2027,1,8),"已批准"),
 req("RQ-1021","BB-RUS-015",700,"孙澄","辅食零品类部",D(2026,11,22),D(2027,1,10),"已批准"),
]
REQMAP = {r["requisition_id"]: r for r in REQS}

def contract(supplier_id, sku, contract_id, price, currency, tax_rate, moq, start, end, lead, payment, incoterm, active=1):
    return dict(contract_key=f"{supplier_id}|{sku}", contract_id=contract_id, supplier_id=supplier_id, sku=sku,
                agreement_price=price, currency=currency, tax_rate=tax_rate, moq=moq, uom="件",
                effective_start=start, effective_end=end, lead_time_days=lead, payment_days=payment,
                incoterm=incoterm, active_flag=active, contract_fx=FX_RATES[currency])

CONTRACTS = [
 contract("SUP-01","BB-NBT-001","CT-2601",48.5,"CNY",0.13,500,D(2026,1,1),D(2026,12,31),12,45,"FOB"),
 contract("SUP-01","BB-WIP-002","CT-2602",12.8,"CNY",0.13,1000,D(2026,1,1),D(2026,12,31),10,45,"FOB"),
 contract("SUP-02","BB-BTL-003","CT-2603",35.5,"CNY",0.13,500,D(2026,1,1),D(2026,12,31),15,30,"FOB"),
 contract("SUP-02","BB-STR-008","CT-2604",8.6,"CNY",0.13,500,D(2026,1,1),D(2026,12,31),14,30,"FOB"),
 contract("SUP-03","BB-TOW-009","CT-2605",69.0,"CNY",0.13,300,D(2026,1,1),D(2026,12,31),12,30,"FOB"),
 contract("SUP-03","BB-BAT-007","CT-2606",28.9,"CNY",0.13,500,D(2026,1,1),D(2026,12,31),10,30,"FOB"),
 contract("SUP-03","BB-HAT-012","CT-2607",25.8,"CNY",0.13,500,D(2025,12,1),D(2026,10,31),8,30,"FOB"),
 contract("SUP-04","BB-CLO-005","CT-2608",42.5,"CNY",0.13,400,D(2026,1,1),D(2026,12,31),16,30,"FOB"),
 contract("SUP-04","BB-TYE-010","CT-2609",6.2,"CNY",0.13,1000,D(2026,1,1),D(2026,12,31),9,30,"FOB"),
 contract("SUP-04","BB-BIB-013","CT-2610",3.2,"EUR",0.13,800,D(2026,1,1),D(2026,12,31),18,60,"FOB"),
 contract("SUP-05","BB-FRM-004","CT-2611",55.0,"CNY",0.13,600,D(2026,1,1),D(2026,12,31),15,45,"CIF"),
 contract("SUP-05","BB-PRO-011","CT-2612",88.0,"USD",0.09,200,D(2026,1,1),D(2026,12,31),15,30,"CIF"),
 contract("SUP-06","BB-TOF-006","CT-2613",15.5,"CNY",0.13,600,D(2026,1,1),D(2026,12,31),12,30,"FOB"),
 contract("SUP-06","BB-FRM-004","CT-2614",52.8,"CNY",0.13,400,D(2026,1,1),D(2026,12,31),14,30,"FOB"),
 contract("SUP-06","BB-RUS-015","CT-2615",18.2,"CNY",0.13,500,D(2026,1,1),D(2026,12,31),10,30,"FOB"),
]
CTMAP = {c["contract_key"]: c for c in CONTRACTS}
assert len(CTMAP) == len(CONTRACTS)

LANES = [
 dict(lane_key="SH-SH-TRUCK",origin="上海",dest="上海青浦中心仓",mode="公路",transit_days=2,capacity=5000,cold_chain=1,active=1,blackout_start=None,blackout_end=None,carrier="沪安运输"),
 dict(lane_key="SH-SH-EXPRESS",origin="上海",dest="上海青浦中心仓",mode="公路",transit_days=2,capacity=1200,cold_chain=0,active=1,blackout_start=D(2026,11,27),blackout_end=D(2026,11,30),carrier="沪捷快运"),
 dict(lane_key="HZ-SH-TRUCK",origin="杭州",dest="上海青浦中心仓",mode="公路",transit_days=3,capacity=4000,cold_chain=1,active=1,blackout_start=None,blackout_end=None,carrier="浙沪联运"),
 dict(lane_key="SZ-SH-TRUCK",origin="苏州",dest="上海青浦中心仓",mode="公路",transit_days=4,capacity=3000,cold_chain=0,active=1,blackout_start=None,blackout_end=None,carrier="苏沪专线"),
 dict(lane_key="NB-SH-TRUCK",origin="宁波",dest="上海青浦中心仓",mode="公路",transit_days=3,capacity=2500,cold_chain=0,active=1,blackout_start=None,blackout_end=None,carrier="甬沪运输"),
 dict(lane_key="GZ-SH-TRUCK",origin="广州",dest="上海青浦中心仓",mode="公路",transit_days=4,capacity=3000,cold_chain=0,active=1,blackout_start=None,blackout_end=None,carrier="穗沪专线"),
 dict(lane_key="QD-SH-RAIL",origin="青岛",dest="上海青浦中心仓",mode="铁路",transit_days=6,capacity=3500,cold_chain=0,active=1,blackout_start=None,blackout_end=None,carrier="青沪铁路"),
 dict(lane_key="GZ-SH-COLD-OLD",origin="广州",dest="上海浦东冷链仓",mode="公路",transit_days=5,capacity=1000,cold_chain=1,active=0,blackout_start=None,blackout_end=None,carrier="旧冷链专线"),
]
LANEMAP = {x["lane_key"]: x for x in LANES}

ADDRESSES = [
 dict(address_code="WH-SH-01",recipient="上海青浦中心仓",region="上海市青浦区",detail="华新镇母婴产业园8号库",active=1,cold_chain=1,window="周一至周六 08:00-18:00"),
 dict(address_code="WH-SH-02",recipient="上海浦东冷链仓",region="上海市浦东新区",detail="祝桥镇冷链物流园3号库",active=1,cold_chain=1,window="周一至周日 07:00-20:00"),
 dict(address_code="WH-HZ-01",recipient="杭州钱塘仓",region="杭州市钱塘区",detail="临江工业园12号库",active=1,cold_chain=0,window="周一至周六 08:30-17:30"),
 dict(address_code="WH-SU-01",recipient="苏州昆山仓",region="苏州市昆山市",detail="花桥镇仓储二路6号库",active=1,cold_chain=1,window="周一至周六 08:00-18:00"),
 dict(address_code="WH-NB-01",recipient="宁波北仑仓",region="宁波市北仑区",detail="保税物流园5号库",active=1,cold_chain=0,window="周一至周五 08:30-17:30"),
 dict(address_code="WH-OLD-01",recipient="上海旧仓",region="上海市嘉定区",detail="已停用旧址",active=0,cold_chain=0,window="停用"),
]
ADDRMAP = {x["address_code"]: x for x in ADDRESSES}

# ---------- Python mirror calculations ----------
def compute_terms():
    rows = []
    for ln in LINES:
        qty, price, tax = num(ln["qty"]), num(ln["unit_price"]), num(ln["tax_rate"])
        calc_net = xl_round(qty * price, 2)
        calc_tax = xl_round(calc_net * tax, 2)
        calc_gross = xl_round(calc_net + calc_tax, 2)
        net, taxv, gross = calc_net, calc_tax, calc_gross
        if ln["line_id"] == "L008":
            net = xl_round(net + 12.0, 2); gross = xl_round(gross + 12.0, 2)
        if ln["line_id"] == "L012":
            taxv = xl_round(taxv + 18.0, 2); gross = xl_round(gross + 18.0, 2)
        if ln["line_id"] == "L004":
            gross = xl_round(gross + 25.0, 2)
        fx = FX_RATES.get(ln["currency"], 0.0)
        if ln["line_id"] == "L016": fx = 7.35
        rows.append(dict(line_id=ln["line_id"], recorded_net=net, recorded_tax=taxv, recorded_gross=gross,
                         fx_rate=fx, payment_days=ln["payment_days"], incoterm=ln["incoterm"],
                         shipping_mode=ln["shipping_mode"], lane_key=ln["lane_key"],
                         promised_date=ln["required_date"], calc_net=calc_net, calc_tax=calc_tax,
                         calc_gross=calc_gross))
    return rows

TERMS = compute_terms()
TERMMAP = {t["line_id"]: t for t in TERMS}
MIRROR = {}

for idx, ln in enumerate(LINES, 4):
    lid = ln["line_id"]
    qty_num, price_num, tax_num = num(ln["qty"]), num(ln["unit_price"]), num(ln["tax_rate"])
    miss = {
        "SKU缺项": int(blank(ln["sku"])),
        "数量缺项/无效": int(qty_num <= 0),
        "单价缺项/无效": int(price_num <= 0),
        "币种缺项": int(blank(ln["currency"])),
        "税率缺项": int(blank(ln["tax_rate"])),
        "交期缺项": int(blank(ln["required_date"])),
        "地址缺项": int(blank(ln["address_code"])),
    }
    missing_count = sum(miss.values())
    comp_status = "完整" if missing_count == 0 else ("轻微缺项" if missing_count == 1 else "严重缺项")

    rq = REQMAP.get(ln["requisition_id"])
    found = int(rq is not None)
    req_qty = float(rq["qty"]) if rq else 0.0
    sku_match = int(bool(rq) and rq["sku"] == ln["sku"])
    approved = int(bool(rq) and rq["status"] == "已批准")
    same_req = [x for x in LINES if x["requisition_id"] == ln["requisition_id"] and not blank(ln["requisition_id"])]
    cum_qty = sum(num(x["qty"]) for x in same_req)
    req_line_count = len(same_req)
    line_over = int(bool(rq) and qty_num > req_qty)
    cum_over = int(bool(rq) and req_line_count > 1 and cum_qty > req_qty)
    req_required_serial = ser(rq["required_date"]) if rq else 0.0
    po_delivery_serial = ser(ln["required_date"])
    date_exc = int(bool(rq) and req_required_serial > 0 and po_delivery_serial > 0 and po_delivery_serial > req_required_serial)
    trace_parts = {
        "无申请单映射": int(not rq),
        "申请单SKU不一致": int(bool(rq) and not sku_match),
        "申请单未批准": int(bool(rq) and not approved),
        "单行数量超申请": line_over,
        "申请单累计超耗": cum_over,
        "订单交期晚于申请需求日": date_exc,
    }
    trace_count = sum(trace_parts.values())
    trace_status = "通过" if trace_count == 0 else ("一般异常" if trace_count == 1 else "重大异常")

    ct = CTMAP.get(ln["contract_key"])
    contract_rows = int(ct is not None)
    order_serial = ser(ln["order_date"])
    contract_fx = float(ct["contract_fx"]) if ct else 0.0
    po_std_fx = FX_RATES.get(ln["currency"], 0.0)
    active_on_order = int(bool(ct) and ct["active_flag"] == 1 and ser(ct["effective_start"]) <= order_serial <= ser(ct["effective_end"]))
    converted_price = xl_round(price_num * po_std_fx * (0 if contract_fx == 0 else 1) / max(contract_fx, 0.000001), 6)
    agreement_price = float(ct["agreement_price"]) if ct else 0.0
    price_var = 0.0 if not active_on_order else (converted_price - agreement_price) / max(agreement_price, 0.000001)
    currency_match = int(bool(ct) and ct["currency"] == ln["currency"])
    tax_match = int(bool(ct) and abs(float(ct["tax_rate"]) - tax_num) < 1e-12)
    price_exc = int(bool(active_on_order) and abs(price_var) > PRICE_TOL)
    moq = float(ct["moq"]) if ct else 0.0
    moq_exc = int(bool(active_on_order) and qty_num < moq)
    agreement_parts = {
        "无有效协议价目": int(not active_on_order),
        "协议币种不一致": int(bool(active_on_order) and not currency_match),
        "协议税率不一致": int(bool(active_on_order) and not tax_match),
        "单价超协议容差": price_exc,
        "数量低于MOQ": moq_exc,
    }
    agreement_count = sum(agreement_parts.values())
    agreement_status = "通过" if agreement_count == 0 else ("一般异常" if agreement_count == 1 else "重大异常")

    tm = TERMMAP[lid]
    calc_net, calc_tax, calc_gross = tm["calc_net"], tm["calc_tax"], tm["calc_gross"]
    net_diff = xl_round(calc_net - tm["recorded_net"], 2)
    tax_diff = xl_round(calc_tax - tm["recorded_tax"], 2)
    gross_diff = xl_round(calc_gross - tm["recorded_gross"], 2)
    net_match = int(abs(net_diff) <= AMOUNT_TOL)
    tax_match_amt = int(abs(tax_diff) <= AMOUNT_TOL)
    gross_match = int(abs(gross_diff) <= AMOUNT_TOL)
    fx_std = FX_RATES.get(ln["currency"], 0.0)
    fx_match = int(not blank(ln["currency"]) and abs(tm["fx_rate"] - fx_std) <= FX_TOL)
    calc_net_cny = xl_round(calc_net * fx_std, 2)
    calc_tax_cny = xl_round(calc_tax * fx_std, 2)
    calc_gross_cny = xl_round(calc_net_cny + calc_tax_cny, 2)
    rec_net_cny = xl_round(tm["recorded_net"] * tm["fx_rate"], 2)
    rec_tax_cny = xl_round(tm["recorded_tax"] * tm["fx_rate"], 2)
    rec_gross_cny = xl_round(rec_net_cny + rec_tax_cny, 2)
    amount_input_valid = int(qty_num > 0 and price_num > 0 and not blank(ln["tax_rate"]))
    contract_payment = float(ct["payment_days"]) if ct else 0.0
    payment_match = int(True if not ct else abs(tm["payment_days"] - contract_payment) < 1e-12)
    incoterm_match = int(True if not ct else tm["incoterm"] == ct["incoterm"])
    terms_parts = {
        "金额要素缺失不可复算": int(not amount_input_valid),
        "净额复算不一致": int(not net_match),
        "税额复算不一致": int(not tax_match_amt),
        "价税合计不一致": int(not gross_match),
        "币种汇率无效": int(not fx_match),
        "付款账期不一致": int(not payment_match),
        "贸易条款不一致": int(not incoterm_match),
    }
    terms_count = sum(terms_parts.values())
    terms_status = "通过" if terms_count == 0 else ("一般异常" if terms_count == 1 else "重大异常")

    lane = LANEMAP.get(ln["lane_key"])
    addr = ADDRMAP.get(ln["address_code"])
    lead = float(ct["lead_time_days"]) if ct else 0.0
    transit = float(lane["transit_days"]) if lane else 0.0
    lane_active = int(bool(lane) and lane["active"] == 1)
    lane_capacity = float(lane["capacity"]) if lane else 0.0
    lane_cold = int(bool(lane) and lane["cold_chain"] == 1)
    addr_active = int(bool(addr) and addr["active"] == 1)
    feasible = order_serial + lead + transit + LOGISTICS_BUFFER_DAYS
    lane_exc = int(lane_active != 1)
    addr_exc = int(addr_active != 1)
    cold_exc = int(bool(ln["cold_required"]) and lane_active == 1 and lane_cold == 0)
    cap_exc = int(lane_active == 1 and qty_num > lane_capacity)
    delivery_exc = int(po_delivery_serial == 0 or po_delivery_serial < feasible)
    bs, be = (ser(lane["blackout_start"]), ser(lane["blackout_end"])) if lane else (0.0, 0.0)
    blackout_exc = int(lane_active == 1 and bs > 0 and bs <= feasible <= be)
    logistics_parts = {
        "物流线路缺失或停用": lane_exc,
        "收货地址缺失或停用": addr_exc,
        "冷链能力不匹配": cold_exc,
        "线路单日产能不足": cap_exc,
        "要求交期早于可行交期": delivery_exc,
        "可行交期落入线路停运窗": blackout_exc,
    }
    logistics_count = sum(logistics_parts.values())
    logistics_status = "通过" if logistics_count == 0 else ("一般异常" if logistics_count == 1 else "重大异常")

    total_exc = missing_count + trace_count + agreement_count + terms_count + logistics_count
    score = missing_count * 2 + trace_count * 3 + agreement_count * 3 + terms_count * 3 + logistics_count * 2
    has_blocking = int(bool(missing_count >= 2 or trace_parts["无申请单映射"] or agreement_parts["无有效协议价目"] or logistics_parts["物流线路缺失或停用"]))
    final_result = "通过" if total_exc == 0 else ("阻断" if (score >= 6 or has_blocking) else "整改后放行")
    MIRROR[lid] = dict(row=idx, qty_num=qty_num, price_num=price_num, tax_num=tax_num, miss=miss,
        missing_count=missing_count, comp_status=comp_status, req_qty=req_qty, sku_match=sku_match,
        approved=approved, cum_qty=cum_qty, req_line_count=req_line_count, line_over=line_over,
        cum_over=cum_over, req_required_serial=req_required_serial, po_delivery_serial=po_delivery_serial,
        trace_parts=trace_parts, trace_count=trace_count, trace_status=trace_status, order_serial=order_serial,
        contract_rows=contract_rows, contract_fx=contract_fx, po_std_fx=po_std_fx, active_on_order=active_on_order,
        converted_price=converted_price, agreement_price=agreement_price, price_var=price_var,
        currency_match=currency_match, tax_match=tax_match, price_exc=price_exc, moq=moq, moq_exc=moq_exc,
        agreement_parts=agreement_parts, agreement_count=agreement_count, agreement_status=agreement_status,
        calc_net=calc_net, calc_tax=calc_tax, calc_gross=calc_gross, net_diff=net_diff, tax_diff=tax_diff,
        gross_diff=gross_diff, net_match=net_match, tax_match_amt=tax_match_amt, gross_match=gross_match,
        fx_std=fx_std, fx_match=fx_match, calc_net_cny=calc_net_cny, calc_tax_cny=calc_tax_cny,
        calc_gross_cny=calc_gross_cny, rec_net_cny=rec_net_cny, rec_tax_cny=rec_tax_cny,
        rec_gross_cny=rec_gross_cny, amount_input_valid=amount_input_valid,
        contract_payment=contract_payment, payment_match=payment_match,
        incoterm_match=incoterm_match, terms_parts=terms_parts, terms_count=terms_count,
        terms_status=terms_status, lead=lead, transit=transit, lane_active=lane_active,
        lane_capacity=lane_capacity, lane_cold=lane_cold, addr_active=addr_active, feasible=feasible,
        blackout_start=bs, blackout_end=be, logistics_parts=logistics_parts,
        logistics_count=logistics_count, logistics_status=logistics_status, total_exc=total_exc,
        score=score, has_blocking=has_blocking, final_result=final_result)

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
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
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
A1 = "附件01_PO核验任务书与判定口径.xlsx"
A2 = "附件02_采购申请与订单追溯台账.xlsx"
A3 = "附件03_协议价目与MOQ主数据.xlsx"
A4 = "附件04_订单条款金额与物流事实表.xlsx"
A5 = "附件05_核验规则与异常分级矩阵.xlsx"
DNAME = "采购订单参数核验报告.xlsx"

wb = openpyxl.Workbook()
sheet_table(wb,"核验任务书",f"{ENTITY} · 采购订单参数核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）采购订单管理链路"],["核验对象","2026-11月采购批次21条订单行，覆盖15张采购订单、6家供应商"],
 ["核验基准日",REPORT_DATE.isoformat()],["核验范围","SKU/数量/单价/币种/税率/交期/收货地址完整性，申请单追溯，协议价与MOQ，币种金额与条款，交期物流可行性"],
 ["输入附件","附件02至附件05"],["输出文件",DNAME],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[28,110])
sheet_table(wb,"必填参数口径",f"{ENTITY} · PO必填参数口径",["参数","有效口径","缺项严重度"],[
 ["SKU","非空且能与协议价目键匹配","重大"],["数量","数值>0，单位与申请单/协议一致","重大"],["单价","数值>0，按订单币种录入","重大"],
 ["币种","非空且存在于汇率主数据","重大"],["税率","非空且不得为负","重大"],["要求交期","非空日期","重大"],["收货地址","非空地址编码","重大"],
 ["严重缺项","同一订单行缺2项及以上","阻断"]],[24,80,18])
sheet_table(wb,"金额日期口径",f"{ENTITY} · 金额与日期核验口径",["口径项","规则","说明"],[
 ["净额","ROUND(数量×单价,2)","ROUND_HALF_UP，保留2位小数"],["税额","ROUND(净额×税率,2)","税率按PO行 captured 值复算"],
 ["价税合计","ROUND(净额+税额,2)","行级勾稽差必须为0"],["金额容差","0.01","超过0.01即列异常"],
 ["金额要素","数量>0、单价>0且税率非空才可复算","缺失时列金额要素缺失不可复算"],
 ["协议价容差","1.000000%","按订单币种标准汇率折算到协议币种后比较"],["可行交期","下单日+协议生产提前期+线路运输天数+2天缓冲","日期按自然日加总"],
 ["多币种汇总","先按标准汇率逐行折算CNY，再汇总","币种缺失行不得虚构汇率，按0折算并列异常"],
 ["汇率容差","0.000001","汇率主数据为金额本位币折算依据"]],[24,80,70])
wb.save(os.path.join(ATT,A1))

wb = openpyxl.Workbook()
req_rows=[[r["requisition_id"],r["sku"],r["qty"],r["uom"],r["requester"],r["department"],r["approved_date"],r["required_date"],r["status"]] for r in REQS]
sheet_table(wb,"采购申请台账",f"{ENTITY} · 采购申请台账",["申请单号","SKU","申请数量","单位","申请人","申请部门","批准日期","需求日期","状态"],req_rows,[16,16,12,10,12,18,14,14,12],{3:INT,7:DATEFMT,8:DATEFMT})
po_rows=[[x["line_id"],x["po_id"],x["line_no"],x["supplier_id"],x["supplier_name"],x["sku"],x["item_name"],x["qty"],x["uom"],x["unit_price"],x["currency"],x["tax_rate"],x["order_date"],x["required_date"],x["address_code"],x["buyer"],x["requisition_id"],x["contract_key"],x["lane_key"],x["incoterm"],x["payment_days"],x["shipping_mode"],x["cold_required"]] for x in LINES]
sheet_table(wb,"订单行台账",f"{ENTITY} · 采购订单行台账",["订单行ID","PO号","行号","供应商ID","供应商名称","SKU","品名","数量","单位","单价","币种","税率","下单日","要求交期","地址编码","采购员","申请单号","协议键","线路键","贸易条款","账期天数","运输方式","冷链要求"],po_rows,[14,16,8,12,24,14,24,10,8,10,8,10,12,12,12,10,12,24,18,10,10,10,10],{3:INT,8:NUM2,10:NUM2,12:PCT6,13:DATEFMT,14:DATEFMT,21:INT})
sheet_table(wb,"追溯口径",f"{ENTITY} · 申请单追溯口径",["核验项","规则"],[
 ["映射","订单行申请单号必须存在于采购申请台账"],["SKU一致","订单行SKU与申请单SKU必须一致"],["批准状态","申请单状态必须为已批准"],
 ["单行数量","订单行数量不得大于申请数量"],["累计占用","同一申请单被多行占用时，累计订单数量不得大于申请数量"],["需求日期","订单要求交期不得晚于申请需求日期"]],[24,100])
wb.save(os.path.join(ATT,A2))

wb = openpyxl.Workbook()
ct_rows=[[c["contract_key"],c["contract_id"],c["supplier_id"],c["sku"],c["agreement_price"],c["currency"],c["tax_rate"],c["moq"],c["uom"],c["effective_start"],c["effective_end"],c["lead_time_days"],c["payment_days"],c["incoterm"],c["active_flag"],c["contract_fx"]] for c in CONTRACTS]
sheet_table(wb,"协议价目主数据",f"{ENTITY} · 协议价目与MOQ主数据",["协议键","协议号","供应商ID","SKU","协议价","协议币种","协议税率","MOQ","单位","生效日期","失效日期","生产提前期天数","付款账期天数","贸易条款","启用标记","协议币种汇率"],ct_rows,[24,12,12,14,12,10,10,10,8,12,12,14,14,10,10,14],{5:NUM2,7:PCT6,8:INT,10:DATEFMT,11:DATEFMT,12:INT,13:INT,15:INT,16:"0.000000"})
fx_rows=[[k,v,"2026-11月采购批次标准折算汇率"] for k,v in FX_RATES.items()]
sheet_table(wb,"汇率主数据",f"{ENTITY} · 汇率主数据",["币种","折合CNY汇率","说明"],fx_rows,[12,14,60],{2:"0.000000"})
sheet_table(wb,"协议口径",f"{ENTITY} · 协议核验口径",["核验项","规则"],[
 ["协议有效性","协议启用标记=1，且下单日位于生效日期与失效日期之间"],["协议价比较","订单单价按标准汇率折算到协议币种后比较，容差1.000000%"],
 ["MOQ","订单数量不得低于协议MOQ"],["币种税率","订单币种与税率必须与协议主数据一致"],["键值","协议键=供应商ID|SKU"]],[24,100])
wb.save(os.path.join(ATT,A3))

wb = openpyxl.Workbook()
term_rows=[[t["line_id"],t["recorded_net"],t["recorded_tax"],t["recorded_gross"],t["fx_rate"],t["payment_days"],t["incoterm"],t["shipping_mode"],t["promised_date"],t["lane_key"]] for t in TERMS]
sheet_table(wb,"条款金额事实",f"{ENTITY} · 订单条款金额事实表",["订单行ID","系统净额","系统税额","系统价税合计","系统汇率","系统账期天数","系统贸易条款","运输方式","承诺交期","线路键"],term_rows,[14,14,14,16,12,12,12,10,12,18],{2:NUM2,3:NUM2,4:NUM2,5:"0.000000",6:INT,9:DATEFMT})
lane_rows=[[x["lane_key"],x["origin"],x["dest"],x["mode"],x["transit_days"],x["capacity"],x["cold_chain"],x["active"],x["blackout_start"],x["blackout_end"],x["carrier"]] for x in LANES]
sheet_table(wb,"物流线路主数据",f"{ENTITY} · 物流线路主数据",["线路键","起点","终点","运输方式","运输天数","单日产能件数","冷链能力","启用标记","停运开始","停运结束","承运商"],lane_rows,[20,10,20,10,10,14,10,10,12,12,16],{5:INT,6:INT,7:INT,8:INT,9:DATEFMT,10:DATEFMT})
addr_rows=[[x["address_code"],x["recipient"],x["region"],x["detail"],x["active"],x["cold_chain"],x["window"]] for x in ADDRESSES]
sheet_table(wb,"收货地址主数据",f"{ENTITY} · 收货地址主数据",["地址编码","收货仓","区域","详细地址","启用标记","冷链能力","收货窗口"],addr_rows,[14,18,18,36,10,10,24],{5:INT,6:INT})
wb.save(os.path.join(ATT,A4))

wb = openpyxl.Workbook()
sheet_table(wb,"判定规则矩阵",f"{ENTITY} · 核验判定规则矩阵",["核验域","通过条件","一般异常","重大/阻断异常"],[
 ["参数完整性","7项必填参数全部有效","缺1项","缺2项及以上"],["申请单追溯","映射、SKU、批准、数量、日期全部通过","单项异常","无映射或累计超耗"],
 ["协议价与MOQ","协议有效且价格/MOQ/币种/税率通过","单项偏差","无有效协议或多项偏差"],["币种金额条款","金额要素有效且净额、税额、合计、汇率、账期、条款全部勾稽","单项不一致或金额要素缺失","金额要素多项不一致"],
 ["交期物流","线路/地址启用且交期、冷链、产能、停运窗通过","单项异常","线路停用或交期不可行"],
 ["最终放行评分","加权分=0：通过","加权分1-5且无阻断级异常：整改后放行","加权分≥6或存在任一阻断级异常：阻断；权重=参数完整性2/申请单追溯3/协议价与MOQ3/币种金额条款3/交期物流2"]],[20,50,40,50])
sheet_table(wb,"异常分级矩阵",f"{ENTITY} · 异常分级矩阵",["严重度","判定标准","处置要求"],[
 ["阻断","无申请单映射、无有效协议、缺2项及以上、线路停用、关键金额或交期不可行","暂停订单提交，采购经理复核"],["重大","单域关键参数不一致或累计超耗","责任采购员2个工作日内整改"],
 ["一般","信息性偏差或低风险单项异常","1个工作日内补充证据"]],[14,80,50])
sheet_table(wb,"责任时限矩阵",f"{ENTITY} · 异常责任与时限矩阵",["异常域","责任岗位","复核岗位","标准时限"],[
 ["参数完整性","采购专员","采购经理","1个工作日"],["申请单追溯","采购专员","供应链计划专员","2个工作日"],["协议价与MOQ","品类采购","采购经理","2个工作日"],
 ["币种金额条款","采购专员","财务控制","1个工作日"],["交期物流","供应链计划专员","采购经理","2个工作日"]],[20,20,20,20])
sheet_table(wb,"输出字段口径",f"{ENTITY} · 核验异常清单输出字段口径",["字段","口径"],[
 ["异常ID","EX-三位序号，按订单行与核验域排序"],["异常域","参数完整性/申请单追溯/协议价与MOQ/币种金额条款/交期物流"],["异常类型","原子异常，不把多个原因合并"],
 ["证据位置","交付物对应核验表与订单行"],["处置建议","写明补齐、纠正、复核或阻断动作"]],[20,100])
wb.save(os.path.join(ATT,A5))

# ---------- exception list ----------
DOMAIN_OWNER = {"参数完整性":"采购专员","申请单追溯":"采购专员","协议价与MOQ":"品类采购","币种金额条款":"采购专员","交期物流":"供应链计划专员"}
DOMAIN_REVIEW = {"参数完整性":"采购经理","申请单追溯":"供应链计划专员","协议价与MOQ":"采购经理","币种金额条款":"财务控制","交期物流":"采购经理"}
DOMAIN_SLA = {"参数完整性":"1个工作日","申请单追溯":"2个工作日","协议价与MOQ":"2个工作日","币种金额条款":"1个工作日","交期物流":"2个工作日"}
ACTIONS = {
 "SKU缺项":"补齐有效SKU并重新匹配协议价目","数量缺项/无效":"更正为大于0的订单数量","单价缺项/无效":"补齐订单币种单价","币种缺项":"补齐订单币种并确认汇率","税率缺项":"补齐适用税率","交期缺项":"补齐要求交期","地址缺项":"补齐有效收货地址编码",
 "无申请单映射":"暂停提交并补建申请单映射","申请单SKU不一致":"核对申请单与订单SKU后更正","申请单未批准":"完成申请单批准后再提交PO","单行数量超申请":"拆分订单或追加申请数量","申请单累计超耗":"冻结超额数量并重新分配申请单","订单交期晚于申请需求日":"调整交期或更新申请需求日期",
 "无有效协议价目":"补签或启用有效协议价目","协议币种不一致":"更正订单币种或协议映射","协议税率不一致":"更正税率并重新计税","单价超协议容差":"按协议价改价或提交价格例外审批","数量低于MOQ":"合并需求或取得供应商MOQ豁免",
 "金额要素缺失不可复算":"补齐数量、单价或税率后重新复算金额","净额复算不一致":"更正系统净额","税额复算不一致":"更正系统税额","价税合计不一致":"更正价税合计","币种汇率无效":"维护有效币种汇率","付款账期不一致":"更正订单付款账期","贸易条款不一致":"更正贸易条款",
 "物流线路缺失或停用":"更换启用线路","收货地址缺失或停用":"更换有效收货仓","冷链能力不匹配":"切换冷链线路","线路单日产能不足":"拆批或更换产能线路","要求交期早于可行交期":"重谈交期或加急排产","可行交期落入线路停运窗":"避开停运窗或更换线路"}
def sev_for(domain, typ, line_id):
    if typ in {"无申请单映射","无有效协议价目","物流线路缺失或停用"}: return "阻断"
    if domain == "参数完整性" and MIRROR[line_id]["missing_count"] >= 2: return "阻断"
    if typ in {"申请单累计超耗","价税合计不一致","净额复算不一致","要求交期早于可行交期"}: return "重大"
    return "重大" if domain in {"协议价与MOQ","币种金额条款"} else "一般"

EXCEPTIONS=[]
for ln in LINES:
    lid=ln["line_id"]; m=MIRROR[lid]
    for typ,flag in m["miss"].items():
        if flag: EXCEPTIONS.append(dict(line_id=lid,domain="参数完整性",type=typ,severity=sev_for("参数完整性",typ,lid)))
    for typ,flag in m["trace_parts"].items():
        if flag: EXCEPTIONS.append(dict(line_id=lid,domain="申请单追溯",type=typ,severity=sev_for("申请单追溯",typ,lid)))
    for typ,flag in m["agreement_parts"].items():
        if flag: EXCEPTIONS.append(dict(line_id=lid,domain="协议价与MOQ",type=typ,severity=sev_for("协议价与MOQ",typ,lid)))
    for typ,flag in m["terms_parts"].items():
        if flag: EXCEPTIONS.append(dict(line_id=lid,domain="币种金额条款",type=typ,severity=sev_for("币种金额条款",typ,lid)))
    for typ,flag in m["logistics_parts"].items():
        if flag: EXCEPTIONS.append(dict(line_id=lid,domain="交期物流",type=typ,severity=sev_for("交期物流",typ,lid)))
for i,e in enumerate(EXCEPTIONS,1):
    e["exception_id"]=f"EX-{i:03d}"; e["owner"]=DOMAIN_OWNER[e["domain"]]; e["sla"]=DOMAIN_SLA[e["domain"]]; e["action"]=ACTIONS[e["type"]]

# ---------- deliverable workbook ----------
N0, N1 = 4, 3 + len(LINES)
RQ1, CT1, LANE1, ADDR1, FX1 = 3 + len(REQS), 3 + len(CONTRACTS), 3 + len(LANES), 3 + len(ADDRESSES), 3 + len(FX_RATES)
PO_S, RQ_S, CT_S, TM_S, LN_S, AD_S, FX_S = "底稿_PO行","底稿_申请单","底稿_协议","底稿_条款物流","底稿_线路","底稿_地址","底稿_汇率"
wb = openpyxl.Workbook(); wb.remove(wb.active)

# output sheets are created first; source snapshots follow at the end of the workbook.
ws_over = wb.create_sheet("核验总览")
ws_over.cell(1,1,f"{ENTITY} · 采购订单参数核验报告").font = TF
ws_over.merge_cells(start_row=1,start_column=1,end_row=1,end_column=4)
for r,(k,v,fmt) in enumerate([
 ("报告基准日",REPORT_DATE,DATEFMT),("协议价容差",PRICE_TOL,PCT6),("金额容差",AMOUNT_TOL,NUM2),
 ("汇率容差",FX_TOL,"0.000000"),("物流缓冲天数",LOGISTICS_BUFFER_DAYS,INT)],3):
    put(ws_over,r,1,k,bold=True); put(ws_over,r,2,v,fmt=fmt)
for j,h in enumerate(["指标","公式结果","说明"],1): put(ws_over,9,j,h,bold=True,fill=HDR)
autowidth(ws_over,[34,18,76]); ws_over.freeze_panes="A10"

comp_headers=["订单行ID","PO号","供应商ID","SKU缺项","数量值","数量缺项/无效","单价值","单价缺项/无效","币种缺项","税率值","税率缺项","交期缺项","地址缺项","缺项数","完整性状态","完整性异常标记"]
ws_comp=sheet_table(wb,"参数完整性核验",f"{ENTITY} · PO参数完整性核验",comp_headers,[],[14,16,12,10,10,14,10,14,10,10,10,10,10,10,14,14])
trace_headers=["订单行ID","申请单号","PO SKU","PO数量原始值","数量值","申请单存在","SKU匹配","申请数量","批准次数","批准有效","单行超申请","申请单累计订单量","占用订单行数","累计超耗","申请需求日序列","PO交期原始值","PO交期序列","交期追溯异常","追溯异常数","追溯状态","首要异常"]
ws_trace=sheet_table(wb,"申请单追溯核对",f"{ENTITY} · 申请单与订单追溯核对",trace_headers,[],[14,14,14,12,10,10,10,12,10,10,10,14,12,10,14,12,14,12,10,12,24])
agree_headers=["订单行ID","协议键","下单日原始值","下单日序列","协议行数","协议价","协议币种汇率","PO币种","PO标准汇率","币种匹配","PO税率原始值","税率值","税率匹配","启用标记","生效日序列","失效日序列","下单日协议有效","PO单价原始值","单价数值","折算协议币种单价","协议价偏差率","价格异常","MOQ","PO数量原始值","数量值","MOQ异常","协议异常数","协议状态","首要异常","生产提前期","协议账期"]
ws_agree=sheet_table(wb,"协议价MOQ校验",f"{ENTITY} · 协议价与MOQ校验",agree_headers,[],[14,24,12,12,10,12,12,10,12,10,10,10,10,10,12,12,12,10,10,14,14,10,10,10,10,10,10,12,24,12,12])
terms_headers=["订单行ID","数量原始值","单价原始值","税率原始值","币种","数量值","单价值","税率值","复算净额","系统净额","净额差","净额匹配","复算税额","系统税额","税额差","税额匹配","复算价税合计","系统价税合计","合计差","合计匹配","系统汇率","标准汇率","汇率匹配","系统账期","协议账期","账期匹配","系统贸易条款","条款匹配","条款金额异常数","条款金额状态","首要异常","复算净额CNY","复算税额CNY","复算价税CNY","系统净额CNY","系统税额CNY","系统价税CNY","CNY折算状态","金额要素有效"]
ws_terms=sheet_table(wb,"币种金额条款勾稽",f"{ENTITY} · 币种金额与条款勾稽",terms_headers,[],[14,10,10,10,8,10,10,10,12,12,10,10,12,12,10,10,14,14,10,10,10,10,10,10,10,10,12,10,12,12,24,14,14,14,14,14,14,16,14])
log_headers=["订单行ID","下单日","要求交期原始值","要求交期序列","生产提前期","线路键","运输天数","线路启用","线路产能","线路冷链","停运开始序列","停运结束序列","地址编码","地址启用","冷链要求","数量值","可行交期序列","线路异常","地址异常","冷链异常","产能异常","交期异常","停运窗异常","物流异常数","物流状态","完整性异常数","追溯异常数","协议异常数","条款异常数","异常总数","加权分","最终核验结果","首要异常域"]
ws_log=sheet_table(wb,"交期物流核验",f"{ENTITY} · 交期物流可行性核验",log_headers,[],[14,12,12,14,10,18,10,10,12,10,14,14,12,10,10,10,14,10,10,10,10,10,12,10,12,12,10,10,10,10,10,12,20])
ex_headers=["异常ID","订单行ID","异常域","异常类型","严重度","核验状态","证据位置","责任岗位","处置时限","处置建议"]
ws_ex=sheet_table(wb,"异常清单输出",f"{ENTITY} · 核验异常清单输出",ex_headers,[],[12,14,18,28,10,14,32,18,14,48])
stat_headers=["核验项","公式结果","期望值","说明"]
ws_stat=sheet_table(wb,"统计与核验",f"{ENTITY} · 统计闭合与核验说明",stat_headers,[],[30,18,18,70])

# source snapshots inside the deliverable make every formula independently reproducible.
po_snap=[[x["line_id"],x["po_id"],x["line_no"],x["supplier_id"],x["supplier_name"],x["sku"],x["item_name"],x["qty"],x["uom"],x["unit_price"],x["currency"],x["tax_rate"],x["order_date"],x["required_date"],x["address_code"],x["buyer"],x["requisition_id"],x["contract_key"],x["lane_key"],x["incoterm"],x["payment_days"],x["shipping_mode"],x["cold_required"]] for x in LINES]
sheet_table(wb,PO_S,f"{ENTITY} · PO行底稿快照",["订单行ID","PO号","行号","供应商ID","供应商名称","SKU","品名","数量","单位","单价","币种","税率","下单日","要求交期","地址编码","采购员","申请单号","协议键","线路键","贸易条款","账期天数","运输方式","冷链要求"],po_snap,[14,16,8,12,24,14,24,10,8,10,8,10,12,12,12,10,12,24,18,10,10,10,10],{3:INT,8:NUM2,10:NUM2,12:PCT6,13:DATEFMT,14:DATEFMT,21:INT})
sheet_table(wb,RQ_S,f"{ENTITY} · 申请单底稿快照",["申请单号","SKU","申请数量","单位","申请人","申请部门","批准日期","需求日期","状态"],req_rows,[16,16,12,10,12,18,14,14,12],{3:INT,7:DATEFMT,8:DATEFMT})
sheet_table(wb,CT_S,f"{ENTITY} · 协议价目底稿快照",["协议键","协议号","供应商ID","SKU","协议价","协议币种","协议税率","MOQ","单位","生效日期","失效日期","生产提前期天数","付款账期天数","贸易条款","启用标记","协议币种汇率"],ct_rows,[24,12,12,14,12,10,10,10,8,12,12,14,14,10,10,14],{5:NUM2,7:PCT6,8:INT,10:DATEFMT,11:DATEFMT,12:INT,13:INT,15:INT,16:"0.000000"})
sheet_table(wb,TM_S,f"{ENTITY} · 条款物流底稿快照",["订单行ID","系统净额","系统税额","系统价税合计","系统汇率","系统账期天数","系统贸易条款","运输方式","承诺交期","线路键"],term_rows,[14,14,14,16,12,12,12,10,12,18],{2:NUM2,3:NUM2,4:NUM2,5:"0.000000",6:INT,9:DATEFMT})
sheet_table(wb,LN_S,f"{ENTITY} · 物流线路底稿快照",["线路键","起点","终点","运输方式","运输天数","单日产能件数","冷链能力","启用标记","停运开始","停运结束","承运商"],lane_rows,[20,10,20,10,10,14,10,10,12,12,16],{5:INT,6:INT,7:INT,8:INT,9:DATEFMT,10:DATEFMT})
sheet_table(wb,AD_S,f"{ENTITY} · 收货地址底稿快照",["地址编码","收货仓","区域","详细地址","启用标记","冷链能力","收货窗口"],addr_rows,[14,18,18,36,10,10,24],{5:INT,6:INT})
sheet_table(wb,FX_S,f"{ENTITY} · 汇率底稿快照",["币种","折合CNY汇率","说明"],fx_rows,[12,14,60],{2:"0.000000"})

# detail sheet rows: parameters and traceability.
for ln in LINES:
    r=3+int(ln["line_id"][1:]); lid=ln["line_id"]; m=MIRROR[lid]
    put(ws_comp,r,1,(f"='{PO_S}'!A{r}",lid))
    put(ws_comp,r,2,(f"='{PO_S}'!B{r}",ln["po_id"]))
    put(ws_comp,r,3,(f"='{PO_S}'!D{r}",ln["supplier_id"]))
    put(ws_comp,r,4,(f"=IF('{PO_S}'!F{r}=\"\",1,0)",m["miss"]["SKU缺项"]))
    put(ws_comp,r,5,(f"=IF('{PO_S}'!H{r}=\"\",0,'{PO_S}'!H{r})",m["qty_num"]),fmt=NUM2)
    put(ws_comp,r,6,(f"=IF(E{r}<=0,1,0)",m["miss"]["数量缺项/无效"]))
    put(ws_comp,r,7,(f"=IF('{PO_S}'!J{r}=\"\",0,'{PO_S}'!J{r})",m["price_num"]),fmt=NUM2)
    put(ws_comp,r,8,(f"=IF(G{r}<=0,1,0)",m["miss"]["单价缺项/无效"]))
    put(ws_comp,r,9,(f"=IF('{PO_S}'!K{r}=\"\",1,0)",m["miss"]["币种缺项"]))
    put(ws_comp,r,10,(f"=IF('{PO_S}'!L{r}=\"\",0,'{PO_S}'!L{r})",m["tax_num"]),fmt=PCT6)
    put(ws_comp,r,11,(f"=IF('{PO_S}'!L{r}=\"\",1,IF(J{r}<0,1,0))",m["miss"]["税率缺项"]))
    put(ws_comp,r,12,(f"=IF('{PO_S}'!N{r}=\"\",1,0)",m["miss"]["交期缺项"]))
    put(ws_comp,r,13,(f"=IF('{PO_S}'!O{r}=\"\",1,0)",m["miss"]["地址缺项"]))
    put(ws_comp,r,14,(f"=SUM(D{r},F{r},H{r},I{r},K{r},L{r},M{r})",m["missing_count"]))
    put(ws_comp,r,15,(f"=IF(N{r}=0,\"完整\",IF(N{r}=1,\"轻微缺项\",\"严重缺项\"))",m["comp_status"]))
    put(ws_comp,r,16,(f"=IF(N{r}=0,0,1)",int(m["missing_count"]>0)))

    put(ws_trace,r,1,(f"='{PO_S}'!A{r}",lid))
    put(ws_trace,r,2,ln["requisition_id"])
    put(ws_trace,r,3,ln["sku"])
    put(ws_trace,r,4,ln["qty"],fmt=NUM2)
    put(ws_trace,r,5,(f"=IF('{PO_S}'!H{r}=\"\",0,'{PO_S}'!H{r})",m["qty_num"]),fmt=NUM2)
    put(ws_trace,r,6,(f"=COUNTIFS('{RQ_S}'!$A$4:$A${RQ1},B{r})",int(ln["requisition_id"] in REQMAP)))
    put(ws_trace,r,7,(f"=IF(F{r}=0,0,IF(COUNTIFS('{RQ_S}'!$A$4:$A${RQ1},B{r},'{RQ_S}'!$B$4:$B${RQ1},C{r})=0,0,1))",m["sku_match"]))
    put(ws_trace,r,8,(f"=SUMIFS('{RQ_S}'!$C$4:$C${RQ1},'{RQ_S}'!$A$4:$A${RQ1},B{r})",m["req_qty"]),fmt=NUM2)
    appr_cnt=int(bool(REQMAP.get(ln["requisition_id"])) and REQMAP[ln["requisition_id"]]["status"]=="已批准")
    put(ws_trace,r,9,(f"=COUNTIFS('{RQ_S}'!$A$4:$A${RQ1},B{r},'{RQ_S}'!$I$4:$I${RQ1},\"已批准\")",appr_cnt))
    put(ws_trace,r,10,(f"=IF(F{r}=0,0,IF(I{r}>0,1,0))",m["approved"]))
    put(ws_trace,r,11,(f"=IF(F{r}=0,0,IF(E{r}>H{r},1,0))",m["line_over"]))
    put(ws_trace,r,12,(f"=IF(B{r}=\"\",0,SUMIFS('{PO_S}'!$H$4:$H${N1},'{PO_S}'!$Q$4:$Q${N1},B{r}))",m["cum_qty"]),fmt=NUM2)
    put(ws_trace,r,13,(f"=IF(B{r}=\"\",0,COUNTIFS('{PO_S}'!$Q$4:$Q${N1},B{r}))",m["req_line_count"]))
    put(ws_trace,r,14,(f"=IF(F{r}=0,0,IF(M{r}<=1,0,IF(L{r}>H{r},1,0)))",m["cum_over"]))
    put(ws_trace,r,15,(f"=SUMIFS('{RQ_S}'!$H$4:$H${RQ1},'{RQ_S}'!$A$4:$A${RQ1},B{r})",m["req_required_serial"]),fmt="0")
    put(ws_trace,r,16,ln["required_date"],fmt=DATEFMT)
    put(ws_trace,r,17,(f"=IF('{PO_S}'!N{r}=\"\",0,'{PO_S}'!N{r})",m["po_delivery_serial"]),fmt="0")
    put(ws_trace,r,18,(f"=IF(F{r}=0,0,IF(O{r}=0,0,IF(Q{r}=0,0,IF(Q{r}>O{r},1,0))))",m["trace_parts"]["订单交期晚于申请需求日"]))
    put(ws_trace,r,19,(f"=IF(F{r}=0,1,0)+IF(F{r}=0,0,IF(G{r}=0,1,0))+IF(F{r}=0,0,IF(J{r}=0,1,0))+K{r}+N{r}+R{r}",m["trace_count"]))
    put(ws_trace,r,20,(f"=IF(S{r}=0,\"通过\",IF(S{r}=1,\"一般异常\",\"重大异常\"))",m["trace_status"]))
    primary="通过"
    for typ in ["无申请单映射","申请单SKU不一致","申请单未批准","单行数量超申请","申请单累计超耗","订单交期晚于申请需求日"]:
        if m["trace_parts"][typ]: primary=typ; break
    put(ws_trace,r,21,(f"=IF(F{r}=0,\"无申请单映射\",IF(G{r}=0,\"申请单SKU不一致\",IF(J{r}=0,\"申请单未批准\",IF(K{r}=1,\"单行数量超申请\",IF(N{r}=1,\"申请单累计超耗\",IF(R{r}=1,\"订单交期晚于申请需求日\",\"通过\"))))))",primary))

# detail sheet rows: agreement price/MOQ and amount terms.
for ln in LINES:
    r=3+int(ln["line_id"][1:]); lid=ln["line_id"]; m=MIRROR[lid]; ct=CTMAP.get(ln["contract_key"]); tm=TERMMAP[lid]
    active=m["active_on_order"]
    cur_match_formula=int(bool(active) and bool(ct) and ct["currency"]==ln["currency"])
    tax_match_formula=int(bool(active) and bool(ct) and abs(float(ct["tax_rate"])-m["tax_num"])<1e-12)
    put(ws_agree,r,1,(f"='{PO_S}'!A{r}",lid))
    put(ws_agree,r,2,ln["contract_key"])
    put(ws_agree,r,3,ln["order_date"],fmt=DATEFMT)
    put(ws_agree,r,4,(f"='{PO_S}'!M{r}",m["order_serial"]),fmt="0")
    put(ws_agree,r,5,(f"=COUNTIFS('{CT_S}'!$A$4:$A${CT1},B{r})",m["contract_rows"]))
    put(ws_agree,r,6,(f"=SUMIFS('{CT_S}'!$E$4:$E${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",m["agreement_price"]),fmt=NUM2)
    put(ws_agree,r,7,(f"=SUMIFS('{CT_S}'!$P$4:$P${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",m["contract_fx"]),fmt="0.000000")
    put(ws_agree,r,8,ln["currency"])
    put(ws_agree,r,9,(f"=SUMIFS('{FX_S}'!$B$4:$B${FX1},'{FX_S}'!$A$4:$A${FX1},H{r})",m["po_std_fx"]),fmt="0.000000")
    put(ws_agree,r,10,(f"=IF(Q{r}=0,0,IF(COUNTIFS('{CT_S}'!$A$4:$A${CT1},B{r},'{CT_S}'!$F$4:$F${CT1},H{r})=0,0,1))",cur_match_formula))
    put(ws_agree,r,11,ln["tax_rate"],fmt=PCT6)
    put(ws_agree,r,12,(f"=IF('{PO_S}'!L{r}=\"\",0,'{PO_S}'!L{r})",m["tax_num"]),fmt=PCT6)
    put(ws_agree,r,13,(f"=IF(Q{r}=0,0,IF(COUNTIFS('{CT_S}'!$A$4:$A${CT1},B{r},'{CT_S}'!$G$4:$G${CT1},L{r})=0,0,1))",tax_match_formula))
    put(ws_agree,r,14,(f"=SUMIFS('{CT_S}'!$O$4:$O${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",float(ct["active_flag"]) if ct else 0.0))
    put(ws_agree,r,15,(f"=SUMIFS('{CT_S}'!$J$4:$J${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",ser(ct["effective_start"]) if ct else 0.0),fmt="0")
    put(ws_agree,r,16,(f"=SUMIFS('{CT_S}'!$K$4:$K${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",ser(ct["effective_end"]) if ct else 0.0),fmt="0")
    active_formula=int(bool(ct) and ct["active_flag"]==1 and (ser(ct["effective_start"]) if ct else 0.0)<=m["order_serial"] and m["order_serial"]<=(ser(ct["effective_end"]) if ct else 0.0))
    put(ws_agree,r,17,(f"=IF(E{r}=0,0,IF(N{r}=0,0,IF(AND(O{r}<=D{r},D{r}<=P{r}),1,0)))",active_formula))
    put(ws_agree,r,18,ln["unit_price"],fmt=NUM2)
    put(ws_agree,r,19,(f"=IF('{PO_S}'!J{r}=\"\",0,'{PO_S}'!J{r})",m["price_num"]),fmt=NUM2)
    put(ws_agree,r,20,(f"=ROUND(S{r}*I{r}*IF(G{r}=0,0,1)/MAX(G{r},0.000001),6)",m["converted_price"]),fmt="0.000000")
    put(ws_agree,r,21,(f"=IF(Q{r}=0,0,(T{r}-F{r})/MAX(F{r},0.000001))",m["price_var"]),fmt=PCT6)
    put(ws_agree,r,22,(f"=IF(Q{r}=0,0,IF(ABS(U{r})>'核验总览'!$B$4,1,0))",m["price_exc"]))
    put(ws_agree,r,23,(f"=SUMIFS('{CT_S}'!$H$4:$H${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",m["moq"]),fmt=NUM2)
    put(ws_agree,r,24,ln["qty"],fmt=NUM2)
    put(ws_agree,r,25,(f"=IF('{PO_S}'!H{r}=\"\",0,'{PO_S}'!H{r})",m["qty_num"]),fmt=NUM2)
    put(ws_agree,r,26,(f"=IF(Q{r}=0,0,IF(Y{r}<W{r},1,0))",m["moq_exc"]))
    put(ws_agree,r,27,(f"=IF(Q{r}=0,1,0)+IF(AND(Q{r}=1,J{r}=0),1,0)+IF(AND(Q{r}=1,M{r}=0),1,0)+V{r}+Z{r}",m["agreement_count"]))
    put(ws_agree,r,28,(f"=IF(AA{r}=0,\"通过\",IF(AA{r}=1,\"一般异常\",\"重大异常\"))",m["agreement_status"]))
    aprimary="通过"
    for typ in ["无有效协议价目","协议币种不一致","协议税率不一致","单价超协议容差","数量低于MOQ"]:
        if m["agreement_parts"][typ]: aprimary=typ; break
    put(ws_agree,r,29,(f"=IF(Q{r}=0,\"无有效协议价目\",IF(J{r}=0,\"协议币种不一致\",IF(M{r}=0,\"协议税率不一致\",IF(V{r}=1,\"单价超协议容差\",IF(Z{r}=1,\"数量低于MOQ\",\"通过\")))))",aprimary))
    put(ws_agree,r,30,(f"=SUMIFS('{CT_S}'!$L$4:$L${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",m["lead"]),fmt=INT)
    put(ws_agree,r,31,(f"=SUMIFS('{CT_S}'!$M$4:$M${CT1},'{CT_S}'!$A$4:$A${CT1},B{r})",m["contract_payment"]),fmt=INT)

    put(ws_terms,r,1,(f"='{PO_S}'!A{r}",lid))
    put(ws_terms,r,2,ln["qty"],fmt=NUM2)
    put(ws_terms,r,3,ln["unit_price"],fmt=NUM2)
    put(ws_terms,r,4,ln["tax_rate"],fmt=PCT6)
    put(ws_terms,r,5,ln["currency"])
    put(ws_terms,r,6,(f"=IF('{PO_S}'!H{r}=\"\",0,'{PO_S}'!H{r})",m["qty_num"]),fmt=NUM2)
    put(ws_terms,r,7,(f"=IF('{PO_S}'!J{r}=\"\",0,'{PO_S}'!J{r})",m["price_num"]),fmt=NUM2)
    put(ws_terms,r,8,(f"=IF('{PO_S}'!L{r}=\"\",0,'{PO_S}'!L{r})",m["tax_num"]),fmt=PCT6)
    put(ws_terms,r,9,(f"=ROUND(F{r}*G{r},2)",m["calc_net"]),fmt=NUM2)
    put(ws_terms,r,10,tm["recorded_net"],fmt=NUM2)
    put(ws_terms,r,11,(f"=ROUND(I{r}-J{r},2)",m["net_diff"]),fmt=NUM2)
    put(ws_terms,r,12,(f"=IF(ABS(K{r})<='核验总览'!$B$5,1,0)",m["net_match"]))
    put(ws_terms,r,13,(f"=ROUND(I{r}*H{r},2)",m["calc_tax"]),fmt=NUM2)
    put(ws_terms,r,14,tm["recorded_tax"],fmt=NUM2)
    put(ws_terms,r,15,(f"=ROUND(M{r}-N{r},2)",m["tax_diff"]),fmt=NUM2)
    put(ws_terms,r,16,(f"=IF(ABS(O{r})<='核验总览'!$B$5,1,0)",m["tax_match_amt"]))
    put(ws_terms,r,17,(f"=ROUND(I{r}+M{r},2)",m["calc_gross"]),fmt=NUM2)
    put(ws_terms,r,18,tm["recorded_gross"],fmt=NUM2)
    put(ws_terms,r,19,(f"=ROUND(Q{r}-R{r},2)",m["gross_diff"]),fmt=NUM2)
    put(ws_terms,r,20,(f"=IF(ABS(S{r})<='核验总览'!$B$5,1,0)",m["gross_match"]))
    put(ws_terms,r,21,tm["fx_rate"],fmt="0.000000")
    put(ws_terms,r,22,(f"=SUMIFS('{FX_S}'!$B$4:$B${FX1},'{FX_S}'!$A$4:$A${FX1},E{r})",m["fx_std"]),fmt="0.000000")
    put(ws_terms,r,23,(f"=IF(E{r}=\"\",0,IF(ABS(U{r}-V{r})<='核验总览'!$B$6,1,0))",m["fx_match"]))
    put(ws_terms,r,24,tm["payment_days"],fmt=INT)
    put(ws_terms,r,25,(f"='协议价MOQ校验'!AE{r}",m["contract_payment"]),fmt=INT)
    put(ws_terms,r,26,(f"=IF('协议价MOQ校验'!E{r}=0,1,IF(X{r}=Y{r},1,0))",m["payment_match"]))
    put(ws_terms,r,27,tm["incoterm"])
    put(ws_terms,r,28,(f"=IF('协议价MOQ校验'!E{r}=0,1,COUNTIFS('{CT_S}'!$A$4:$A${CT1},'{PO_S}'!R{r},'{CT_S}'!$N$4:$N${CT1},AA{r}))",m["incoterm_match"]))
    put(ws_terms,r,29,(f"=(1-L{r})+(1-P{r})+(1-T{r})+(1-W{r})+(1-Z{r})+(1-AB{r})+(1-AM{r})",m["terms_count"]))
    put(ws_terms,r,30,(f"=IF(AC{r}=0,\"通过\",IF(AC{r}=1,\"一般异常\",\"重大异常\"))",m["terms_status"]))
    tprimary="通过"
    for typ,flag in [("金额要素缺失不可复算",not m["amount_input_valid"]),("净额复算不一致",not m["net_match"]),("税额复算不一致",not m["tax_match_amt"]),("价税合计不一致",not m["gross_match"]),("币种汇率无效",not m["fx_match"]),("付款账期不一致",not m["payment_match"]),("贸易条款不一致",not m["incoterm_match"])]:
        if flag: tprimary=typ; break
    put(ws_terms,r,31,(f"=IF(AM{r}=0,\"金额要素缺失不可复算\",IF(L{r}=0,\"净额复算不一致\",IF(P{r}=0,\"税额复算不一致\",IF(T{r}=0,\"价税合计不一致\",IF(W{r}=0,\"币种汇率无效\",IF(Z{r}=0,\"付款账期不一致\",IF(AB{r}=0,\"贸易条款不一致\",\"通过\")))))))",tprimary))
    put(ws_terms,r,32,(f"=ROUND(I{r}*V{r},2)",m["calc_net_cny"]),fmt=NUM2)
    put(ws_terms,r,33,(f"=ROUND(M{r}*V{r},2)",m["calc_tax_cny"]),fmt=NUM2)
    put(ws_terms,r,34,(f"=ROUND(AF{r}+AG{r},2)",m["calc_gross_cny"]),fmt=NUM2)
    put(ws_terms,r,35,(f"=ROUND(J{r}*U{r},2)",m["rec_net_cny"]),fmt=NUM2)
    put(ws_terms,r,36,(f"=ROUND(N{r}*U{r},2)",m["rec_tax_cny"]),fmt=NUM2)
    put(ws_terms,r,37,(f"=ROUND(AI{r}+AJ{r},2)",m["rec_gross_cny"]),fmt=NUM2)
    put(ws_terms,r,38,(f"=IF(V{r}>0,\"计入CNY汇总\",\"剔除-币种缺失\")","计入CNY汇总" if m["fx_std"]>0 else "剔除-币种缺失"))
    put(ws_terms,r,39,(f"=IF(F{r}<=0,0,IF(G{r}<=0,0,IF('{PO_S}'!L{r}=\"\",0,1)))",m["amount_input_valid"]))

# detail sheet rows: logistics feasibility, cross-domain rollup and exception output.
for ln in LINES:
    r=3+int(ln["line_id"][1:]); lid=ln["line_id"]; m=MIRROR[lid]
    lane=LANEMAP.get(ln["lane_key"]); addr=ADDRMAP.get(ln["address_code"])
    put(ws_log,r,1,(f"='{PO_S}'!A{r}",lid))
    put(ws_log,r,2,ln["order_date"],fmt=DATEFMT)
    put(ws_log,r,3,ln["required_date"],fmt=DATEFMT)
    put(ws_log,r,4,(f"=IF('{PO_S}'!N{r}=\"\",0,'{PO_S}'!N{r})",m["po_delivery_serial"]),fmt="0")
    put(ws_log,r,5,(f"='协议价MOQ校验'!AD{r}",m["lead"]),fmt=INT)
    put(ws_log,r,6,ln["lane_key"])
    put(ws_log,r,7,(f"=SUMIFS('{LN_S}'!$E$4:$E${LANE1},'{LN_S}'!$A$4:$A${LANE1},F{r})",m["transit"]),fmt=INT)
    put(ws_log,r,8,(f"=SUMIFS('{LN_S}'!$H$4:$H${LANE1},'{LN_S}'!$A$4:$A${LANE1},F{r})",float(lane["active"]) if lane else 0.0))
    put(ws_log,r,9,(f"=SUMIFS('{LN_S}'!$F$4:$F${LANE1},'{LN_S}'!$A$4:$A${LANE1},F{r})",m["lane_capacity"]),fmt=INT)
    put(ws_log,r,10,(f"=SUMIFS('{LN_S}'!$G$4:$G${LANE1},'{LN_S}'!$A$4:$A${LANE1},F{r})",float(lane["cold_chain"]) if lane else 0.0))
    put(ws_log,r,11,(f"=SUMIFS('{LN_S}'!$I$4:$I${LANE1},'{LN_S}'!$A$4:$A${LANE1},F{r})",m["blackout_start"]),fmt="0")
    put(ws_log,r,12,(f"=SUMIFS('{LN_S}'!$J$4:$J${LANE1},'{LN_S}'!$A$4:$A${LANE1},F{r})",m["blackout_end"]),fmt="0")
    put(ws_log,r,13,ln["address_code"])
    put(ws_log,r,14,(f"=SUMIFS('{AD_S}'!$E$4:$E${ADDR1},'{AD_S}'!$A$4:$A${ADDR1},M{r})",float(addr["active"]) if addr else 0.0))
    put(ws_log,r,15,ln["cold_required"])
    put(ws_log,r,16,(f"='参数完整性核验'!E{r}",m["qty_num"]),fmt=NUM2)
    put(ws_log,r,17,(f"=B{r}+E{r}+G{r}+'核验总览'!$B$7",m["feasible"]),fmt=DATEFMT)
    lp=m["logistics_parts"]
    put(ws_log,r,18,(f"=IF(H{r}=1,0,1)",lp["物流线路缺失或停用"]))
    put(ws_log,r,19,(f"=IF(N{r}=1,0,1)",lp["收货地址缺失或停用"]))
    put(ws_log,r,20,(f"=IF(O{r}=1,IF(AND(H{r}=1,J{r}=0),1,0),0)",lp["冷链能力不匹配"]))
    put(ws_log,r,21,(f"=IF(H{r}=1,IF(P{r}>I{r},1,0),0)",lp["线路单日产能不足"]))
    put(ws_log,r,22,(f"=IF(D{r}=0,1,IF(D{r}<Q{r},1,0))",lp["要求交期早于可行交期"]))
    put(ws_log,r,23,(f"=IF(H{r}=1,IF(AND(K{r}>0,Q{r}>=K{r},Q{r}<=L{r}),1,0),0)",lp["可行交期落入线路停运窗"]))
    put(ws_log,r,24,(f"=SUM(R{r}:W{r})",m["logistics_count"]))
    put(ws_log,r,25,(f"=IF(X{r}=0,\"通过\",IF(X{r}=1,\"一般异常\",\"重大异常\"))",m["logistics_status"]))
    put(ws_log,r,26,(f"='参数完整性核验'!N{r}",m["missing_count"]))
    put(ws_log,r,27,(f"='申请单追溯核对'!S{r}",m["trace_count"]))
    put(ws_log,r,28,(f"='协议价MOQ校验'!AA{r}",m["agreement_count"]))
    put(ws_log,r,29,(f"='币种金额条款勾稽'!AC{r}",m["terms_count"]))
    put(ws_log,r,30,(f"=SUM(Z{r}:AC{r})+X{r}",m["total_exc"]))
    put(ws_log,r,31,(f"=Z{r}*2+AA{r}*3+AB{r}*3+AC{r}*3+X{r}*2",m["score"]))
    put(ws_log,r,32,(f"=IF(AD{r}=0,\"通过\",IF(AE{r}>=6,\"阻断\",IF(COUNTIFS('异常清单输出'!$B$4:$B${3+len(EXCEPTIONS)},A{r},'异常清单输出'!$E$4:$E${3+len(EXCEPTIONS)},\"阻断\")>0,\"阻断\",\"整改后放行\")))",m["final_result"]))
    domains=[("参数完整性",m["missing_count"]),("申请单追溯",m["trace_count"]),("协议价与MOQ",m["agreement_count"]),("币种金额条款",m["terms_count"]),("交期物流",m["logistics_count"])]
    first_domain=next((d for d,c in domains if c),"无")
    put(ws_log,r,33,(f"=IF(Z{r}>0,\"参数完整性\",IF(AA{r}>0,\"申请单追溯\",IF(AB{r}>0,\"协议价与MOQ\",IF(AC{r}>0,\"币种金额条款\",IF(X{r}>0,\"交期物流\",\"无\")))))",first_domain))

STATUS_REF={"参数完整性":("参数完整性核验","O"),"申请单追溯":("申请单追溯核对","T"),"协议价与MOQ":("协议价MOQ校验","AB"),"币种金额条款":("币种金额条款勾稽","AD"),"交期物流":("交期物流核验","Y")}
for i,e in enumerate(EXCEPTIONS,4):
    ln=next(x for x in LINES if x["line_id"]==e["line_id"]); lr=MIRROR[e["line_id"]]["row"]
    sheet,col=STATUS_REF[e["domain"]]
    status={"参数完整性":MIRROR[e["line_id"]]["comp_status"],"申请单追溯":MIRROR[e["line_id"]]["trace_status"],"协议价与MOQ":MIRROR[e["line_id"]]["agreement_status"],"币种金额条款":MIRROR[e["line_id"]]["terms_status"],"交期物流":MIRROR[e["line_id"]]["logistics_status"]}[e["domain"]]
    put(ws_ex,i,1,e["exception_id"])
    put(ws_ex,i,2,(f"='参数完整性核验'!A{lr}",e["line_id"]))
    put(ws_ex,i,3,e["domain"]); put(ws_ex,i,4,e["type"]); put(ws_ex,i,5,e["severity"])
    put(ws_ex,i,6,(f"='{sheet}'!{col}{lr}",status))
    put(ws_ex,i,7,f"{sheet}!{col}{lr}")
    put(ws_ex,i,8,e["owner"]); put(ws_ex,i,9,e["sla"]); put(ws_ex,i,10,e["action"])
EX1=3+len(EXCEPTIONS)

# overview KPI rows.
comp_ok=sum(1 for x in LINES if MIRROR[x["line_id"]]["comp_status"]=="完整")
comp_bad=len(LINES)-comp_ok
missing_total=sum(MIRROR[x["line_id"]]["missing_count"] for x in LINES)
severe_lines=sum(1 for x in LINES if MIRROR[x["line_id"]]["comp_status"]=="严重缺项")
trace_ok=sum(1 for x in LINES if MIRROR[x["line_id"]]["trace_count"]==0)
agree_ok=sum(1 for x in LINES if MIRROR[x["line_id"]]["agreement_count"]==0)
terms_ok=sum(1 for x in LINES if MIRROR[x["line_id"]]["terms_count"]==0)
log_ok=sum(1 for x in LINES if MIRROR[x["line_id"]]["logistics_count"]==0)
final_counts=Counter(MIRROR[x["line_id"]]["final_result"] for x in LINES)
net_total=sum(MIRROR[x["line_id"]]["calc_net_cny"] for x in LINES)
rec_net_total=sum(MIRROR[x["line_id"]]["rec_net_cny"] for x in LINES)
tax_total=sum(MIRROR[x["line_id"]]["calc_tax_cny"] for x in LINES)
rec_tax_total=sum(MIRROR[x["line_id"]]["rec_tax_cny"] for x in LINES)
gross_total=sum(MIRROR[x["line_id"]]["calc_gross_cny"] for x in LINES)
rec_gross_total=sum(MIRROR[x["line_id"]]["rec_gross_cny"] for x in LINES)
amount_diff=xl_round((net_total+tax_total)-gross_total,2)
severities=Counter(e["severity"] for e in EXCEPTIONS)

overview_rows=[
 ("PO行覆盖数",f"=COUNTA('参数完整性核验'!A4:A{N1})",len(LINES),"21条订单行全覆盖"),
 ("完整参数行数",f"=COUNTIF('参数完整性核验'!O4:O{N1},\"完整\")",comp_ok,"完整性状态=完整"),
 ("参数异常行数",f"=B10-B11",comp_bad,"PO行数-完整参数行数"),
 ("缺项字段总数",f"=SUM('参数完整性核验'!N4:N{N1})",missing_total,"7类必填参数缺项合计"),
 ("严重缺项行数",f"=COUNTIF('参数完整性核验'!O4:O{N1},\"严重缺项\")",severe_lines,"同一行缺2项及以上"),
 ("追溯通过行数",f"=COUNTIF('申请单追溯核对'!T4:T{N1},\"通过\")",trace_ok,"申请单追溯状态=通过"),
 ("追溯异常行数",f"=B10-B15",len(LINES)-trace_ok,"存在至少1项追溯异常"),
 ("协议通过行数",f"=COUNTIF('协议价MOQ校验'!AB4:AB{N1},\"通过\")",agree_ok,"协议状态=通过"),
 ("协议异常行数",f"=B10-B17",len(LINES)-agree_ok,"存在至少1项协议异常"),
 ("条款通过行数",f"=COUNTIF('币种金额条款勾稽'!AD4:AD{N1},\"通过\")",terms_ok,"条款金额状态=通过"),
 ("条款异常行数",f"=B10-B19",len(LINES)-terms_ok,"存在至少1项条款金额异常"),
 ("物流通过行数",f"=COUNTIF('交期物流核验'!Y4:Y{N1},\"通过\")",log_ok,"物流状态=通过"),
 ("物流异常行数",f"=B10-B21",len(LINES)-log_ok,"存在至少1项物流异常"),
 ("异常清单总数",f"=COUNTA('异常清单输出'!A4:A{EX1})",len(EXCEPTIONS),"原子异常条目数"),
 ("阻断级异常数",f"=COUNTIF('异常清单输出'!E4:E{EX1},\"阻断\")",severities["阻断"],"严重度=阻断"),
 ("最终通过行数",f"=COUNTIF('交期物流核验'!AF4:AF{N1},\"通过\")",final_counts["通过"],"跨域最终核验结果"),
 ("整改后放行行数",f"=COUNTIF('交期物流核验'!AF4:AF{N1},\"整改后放行\")",final_counts["整改后放行"],"跨域最终核验结果"),
 ("阻断行数",f"=COUNTIF('交期物流核验'!AF4:AF{N1},\"阻断\")",final_counts["阻断"],"跨域最终核验结果"),
 ("复算净额CNY合计",f"=SUM('币种金额条款勾稽'!AF4:AF{N1})",net_total,"按数量×单价复算后以标准汇率折CNY"),
 ("系统净额CNY合计",f"=SUM('币种金额条款勾稽'!AI4:AI{N1})",rec_net_total,"按系统captured净额与系统汇率折CNY"),
 ("复算税额CNY合计",f"=SUM('币种金额条款勾稽'!AG4:AG{N1})",tax_total,"按复算税额以标准汇率折CNY"),
 ("系统税额CNY合计",f"=SUM('币种金额条款勾稽'!AJ4:AJ{N1})",rec_tax_total,"按系统captured税额与系统汇率折CNY"),
 ("复算价税CNY合计",f"=SUM('币种金额条款勾稽'!AH4:AH{N1})",gross_total,"复算净额CNY+复算税额CNY"),
 ("系统价税CNY合计",f"=SUM('币种金额条款勾稽'!AK4:AK{N1})",rec_gross_total,"系统净额CNY+系统税额CNY"),
 ("复算金额勾稽差",f"=ROUND((B28+B30)-B32,2)",amount_diff,"复算净额CNY+复算税额CNY-复算价税CNY合计，必须为0"),
]
for i,(metric,formula,expected,note) in enumerate(overview_rows,10):
    put(ws_over,i,1,metric)
    fmt=NUM2 if "合计" in metric or "勾稽差" in metric else INT
    put(ws_over,i,2,(formula,expected),fmt=fmt)
    put(ws_over,i,3,note)
wrap_all(ws_over,1)

# statistics sheet: closure checks use formulas and independent expected values.
stat_rows=[]
def add_stat(name,formula,expected,note): stat_rows.append((name,formula,expected,note))
add_stat("PO行数",f"=COUNTA('参数完整性核验'!A4:A{N1})",len(LINES),"订单行台账行数闭合")
add_stat("采购申请数",f"=COUNTA('{RQ_S}'!A4:A{RQ1})",len(REQS),"申请单底稿行数闭合")
add_stat("协议价目数",f"=COUNTA('{CT_S}'!A4:A{CT1})",len(CONTRACTS),"协议主数据行数闭合")
add_stat("条款事实数",f"=COUNTA('{TM_S}'!A4:A{N1})",len(TERMS),"条款事实行数=PO行数")
add_stat("线路主数据数",f"=COUNTA('{LN_S}'!A4:A{LANE1})",len(LANES),"线路主数据行数闭合")
add_stat("地址主数据数",f"=COUNTA('{AD_S}'!A4:A{ADDR1})",len(ADDRESSES),"地址主数据行数闭合")
add_stat("缺项字段总数",f"=SUM('参数完整性核验'!N4:N{N1})",missing_total,"逐行缺项数求和")
add_stat("追溯异常实例数",f"=SUM('申请单追溯核对'!S4:S{N1})",sum(MIRROR[x["line_id"]]["trace_count"] for x in LINES),"追溯原子异常合计")
add_stat("协议异常实例数",f"=SUM('协议价MOQ校验'!AA4:AA{N1})",sum(MIRROR[x["line_id"]]["agreement_count"] for x in LINES),"协议原子异常合计")
add_stat("条款异常实例数",f"=SUM('币种金额条款勾稽'!AC4:AC{N1})",sum(MIRROR[x["line_id"]]["terms_count"] for x in LINES),"条款金额原子异常合计")
add_stat("物流异常实例数",f"=SUM('交期物流核验'!X4:X{N1})",sum(MIRROR[x["line_id"]]["logistics_count"] for x in LINES),"物流原子异常合计")
add_stat("异常清单总数",f"=COUNTA('异常清单输出'!A4:A{EX1})",len(EXCEPTIONS),"异常清单与五域实例合计闭合")
add_stat("最终结果行数",f"=COUNTIF('交期物流核验'!AF4:AF{N1},\"通过\")+COUNTIF('交期物流核验'!AF4:AF{N1},\"整改后放行\")+COUNTIF('交期物流核验'!AF4:AF{N1},\"阻断\")",len(LINES),"通过+整改后放行+阻断=PO行数")
add_stat("复算金额勾稽差",f"=ROUND((SUM('币种金额条款勾稽'!AF4:AF{N1})+SUM('币种金额条款勾稽'!AG4:AG{N1}))-SUM('币种金额条款勾稽'!AH4:AH{N1}),2)",amount_diff,"必须为0")
for i,(name,formula,expected,note) in enumerate(stat_rows,4):
    put(ws_stat,i,1,name); put(ws_stat,i,2,(formula,expected),fmt=NUM2 if "金额" in name else INT); put(ws_stat,i,3,expected,fmt=NUM2 if "金额" in name else INT); put(ws_stat,i,4,note)
wrap_all(ws_stat,1)

semantic_error, formula_count = validate_formula_semantics(wb)
out = os.path.join(DEL,DNAME)
save_cached(wb,out)
readback_error, cache_count = validate_cached_readback(out)
print("saved",out,"formulas",formula_count,"cache",cache_count,"semantic",semantic_error,"readback",readback_error)

# ---------- closure assertions, stats, spec, TASK.md and task dossier ----------
trace_inst=sum(MIRROR[x["line_id"]]["trace_count"] for x in LINES)
agree_inst=sum(MIRROR[x["line_id"]]["agreement_count"] for x in LINES)
terms_inst=sum(MIRROR[x["line_id"]]["terms_count"] for x in LINES)
log_inst=sum(MIRROR[x["line_id"]]["logistics_count"] for x in LINES)
comp_affected=len({e["line_id"] for e in EXCEPTIONS if e["domain"]=="参数完整性"})
trace_affected=len({e["line_id"] for e in EXCEPTIONS if e["domain"]=="申请单追溯"})
agree_affected=len({e["line_id"] for e in EXCEPTIONS if e["domain"]=="协议价与MOQ"})
terms_affected=len({e["line_id"] for e in EXCEPTIONS if e["domain"]=="币种金额条款"})
log_affected=len({e["line_id"] for e in EXCEPTIONS if e["domain"]=="交期物流"})
assert comp_ok+comp_bad==len(LINES)
for pass_count, key in [(trace_ok,"trace_count"),(agree_ok,"agreement_count"),(terms_ok,"terms_count"),(log_ok,"logistics_count")]:
    assert pass_count+sum(1 for x in LINES if MIRROR[x["line_id"]][key]>0)==len(LINES)
assert sum(final_counts.values())==len(LINES)
assert len(EXCEPTIONS)==missing_total+trace_inst+agree_inst+terms_inst+log_inst
assert amount_diff==0.0
assert semantic_error==0.0 and readback_error==0.0 and formula_count==cache_count

dec_net=sum((q2(MIRROR[x["line_id"]]["calc_net_cny"]) for x in LINES),Decimal("0.00"))
dec_rec_net=sum((q2(MIRROR[x["line_id"]]["rec_net_cny"]) for x in LINES),Decimal("0.00"))
dec_tax=sum((q2(MIRROR[x["line_id"]]["calc_tax_cny"]) for x in LINES),Decimal("0.00"))
dec_rec_tax=sum((q2(MIRROR[x["line_id"]]["rec_tax_cny"]) for x in LINES),Decimal("0.00"))
dec_gross=sum((q2(MIRROR[x["line_id"]]["calc_gross_cny"]) for x in LINES),Decimal("0.00"))
dec_rec_gross=sum((q2(MIRROR[x["line_id"]]["rec_gross_cny"]) for x in LINES),Decimal("0.00"))
assert dec_net+dec_tax-dec_gross==Decimal("0.00")
fx_standard_lines=sum(1 for x in LINES if x["currency"] in FX_RATES)
unconvertible_lines=[x["line_id"] for x in LINES if x["currency"] not in FX_RATES]
assert fx_standard_lines+len(unconvertible_lines)==len(LINES)

def scan_banned(paths):
    bad=["朵"+"芽","Doo"+"ya","doo"+"ya","乐购"+"优品"]
    hits=[]
    for p in paths:
        if not os.path.exists(p): continue
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                for n in z.namelist():
                    txt=z.read(n).decode("utf-8","ignore")
                    for b in bad:
                        if b in txt: hits.append((p,n,b))
        else:
            txt=open(p,encoding="utf-8",errors="ignore").read()
            for b in bad:
                if b in txt: hits.append((p,os.path.basename(p),b))
    return hits

stats={
 "tid":TID,"generated_at":TODAY.isoformat(),"brand":ENTITY,"company":COMPANY,
 "artifact_counts":{"attachments":5,"deliverables":1,"expected_tmp_files":7},
 "source_counts":{"po_lines":len(LINES),"purchase_orders":len({x["po_id"] for x in LINES}),"suppliers":len({x["supplier_id"] for x in LINES}),"requisitions":len(REQS),"contracts":len(CONTRACTS),"lanes":len(LANES),"addresses":len(ADDRESSES)},
 "completeness":{"complete_lines":comp_ok,"affected_lines":comp_affected,"missing_fields":missing_total,"severe_lines":severe_lines},
 "exceptions":{"total":len(EXCEPTIONS),"severity_counts":dict(severities),"domain_instances":{"参数完整性":missing_total,"申请单追溯":trace_inst,"协议价与MOQ":agree_inst,"币种金额条款":terms_inst,"交期物流":log_inst},"domain_affected_lines":{"参数完整性":comp_affected,"申请单追溯":trace_affected,"协议价与MOQ":agree_affected,"币种金额条款":terms_affected,"交期物流":log_affected}},
 "domain_line_counts":{"trace_pass_lines":trace_ok,"agreement_pass_lines":agree_ok,"terms_pass_lines":terms_ok,"logistics_pass_lines":log_ok},
 "final_result_counts":dict(final_counts),
 "amounts":{"calc_net_cny_total":float(dec_net),"recorded_net_cny_total":float(dec_rec_net),"calc_tax_cny_total":float(dec_tax),"recorded_tax_cny_total":float(dec_rec_tax),"calc_gross_cny_total":float(dec_gross),"recorded_gross_cny_total":float(dec_rec_gross),"amount_reconciliation_diff":float(dec_net+dec_tax-dec_gross),"currency_conversion":{"standard_fx_available_lines":fx_standard_lines,"unconvertible_line_ids":unconvertible_lines,"basis":"逐行按标准汇率折算CNY；币种缺失行按0折算并列异常"}},
 "formulas":{"formula_count":formula_count,"cache_count":cache_count,"semantic_max_error":semantic_error,"readback_max_error":readback_error},
 "closure":{"exception_instances_equals_exception_rows":len(EXCEPTIONS)==missing_total+trace_inst+agree_inst+terms_inst+log_inst,"final_results_equals_po_lines":sum(final_counts.values())==len(LINES),"amount_reconciliation_diff_zero":dec_net+dec_tax-dec_gross==Decimal("0.00")}
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)

SKILL_DESC="采购订单管理工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖采购需求确认、订单创建、审批提交、供应商确认、到货跟踪与订单关闭的全生命周期管理。"
ROLES="采购专员、采购经理、供应链计划专员、品类采购"
ABILITY="PO参数完整性核验 ||| 申请单与订单追溯核对 ||| 协议价与MOQ校验 ||| 币种金额与条款勾稽 ||| 交期物流可行性核验 ||| 核验异常清单输出 [5/6]"
ATTACH_LIST="；".join([A1,A2,A3,A4,A5])

prompt=f"""你是{COMPANY}（品牌：{ENTITY}）的采购经理，负责在2026-11月采购批次提交审批前完成采购订单参数核验。本批次包含{len(LINES)}条订单行、{len({x['po_id'] for x in LINES})}张采购订单、{len({x['supplier_id'] for x in LINES})}家供应商，涉及CNY/USD/EUR等币种、常温与冷链品、不同运输线路和多个收货仓。

请只使用以下5份附件，不联网、不假设附件外事实：
1. {A1}：核验任务、必填参数、金额日期口径。
2. {A2}：采购申请、订单行与申请单追溯事实。
3. {A3}：协议价、MOQ、税率、账期、贸易条款、汇率主数据。
4. {A4}：系统金额条款、物流线路、收货地址事实。
5. {A5}：判定规则、异常分级、责任时限和输出字段口径。

请交付 `{DNAME}`，至少包含：核验总览、参数完整性核验、申请单追溯核对、协议价MOQ校验、币种金额条款勾稽、交期物流核验、异常清单输出、统计与核验，并内嵌可复算底稿。所有计算单元格必须使用真实Excel公式；金额用ROUND_HALF_UP保留2位；百分比至少6位小数；不得把结果写成静态值。

核验要求：
- 逐项核验SKU、数量、单价、币种、税率、要求交期、收货地址，区分完整、轻微缺项、严重缺项。
- 核对申请单映射、SKU、批准状态、单行数量、同一申请单累计占用和需求日期。
- 按下单日核验协议有效性；跨币种单价先按标准汇率折算到协议币种，再按1.000000%容差判定；同时核验MOQ、协议币种和税率。
- 复算净额、税额、价税合计，数量/单价/税率缺失时列金额要素不可复算；行级金额勾稽差必须为0；多币种汇总先按标准汇率逐行折算CNY，币种缺失行不得虚构汇率；核验系统汇率、付款账期和贸易条款。
- 按下单日+生产提前期+运输天数+2天缓冲复算可行交期，核验线路/地址启用、冷链、单日产能和停运窗。
- 输出原子异常清单，逐条给出异常域、类型、严重度、证据位置、责任岗位、时限与处置建议。
- 给出通过/整改后放行/阻断的最终核验结果；所有计数必须闭合，复算金额勾稽差必须等于0。"""

steps=[
 "读取附件01的核验范围和口径，建立7项必填参数、协议价容差、金额容差、汇率容差、物流缓冲和异常分级规则。",
 "盘点附件02订单行与申请单，逐行核验SKU、数量、单价、币种、税率、要求交期、收货地址完整性并统计缺项。",
 "按申请单号追溯订单行，核对映射存在性、SKU一致、批准状态、单行数量、同一申请单累计占用和申请需求日期。",
 "以供应商ID+SKU匹配附件03协议价目，核验下单日协议有效性、协议币种税率、折算后协议价偏差和MOQ。",
 "用附件04系统金额与附件03协议参数复算净额、税额、价税合计，先确认数量/单价/税率金额要素有效，再核验汇率、账期和贸易条款，确保行级勾稽差为0。",
 "结合协议生产提前期、附件04线路运输天数和2天缓冲计算可行交期，核验线路/地址启用、冷链、产能和停运窗。",
 "按附件05规则将五类核验结果拆成原子异常，分派严重度、责任岗位、时限和处置建议，并汇总能放行性。",
 "在统计与核验表中校验PO行数、底稿行数、异常实例数、最终结果行数和金额勾稽差，确认全部闭合并输出交付物。"
]

golden=f"""已完成{ENTITY} 2026-11月采购批次{len(LINES)}条订单行参数核验，交付物为 `{DNAME}`。核验覆盖{len({x['po_id'] for x in LINES})}张PO、{len({x['supplier_id'] for x in LINES})}家供应商、{len(REQS)}条申请单、{len(CONTRACTS)}条协议价目、{len(LANES)}条线路和{len(ADDRESSES)}个收货地址。

核心结论：最终通过{final_counts['通过']}行，整改后放行{final_counts['整改后放行']}行，阻断{final_counts['阻断']}行，合计{len(LINES)}行闭合。参数完整性完整{comp_ok}行、异常{comp_affected}行、缺项字段{missing_total}个，其中严重缺项{severe_lines}行。申请单追溯通过{trace_ok}行，发现{trace_inst}个原子异常，覆盖无映射、SKU不一致、未批准、数量超申请、累计超耗和交期晚于需求日。协议价与MOQ通过{agree_ok}行，发现{agree_inst}个原子异常，含无有效协议、币种/税率不一致、价格超1.000000%容差和低于MOQ。币种金额条款通过{terms_ok}行，发现{terms_inst}个原子异常。交期物流通过{log_ok}行，发现{log_inst}个原子异常，覆盖地址/线路停用、冷链不匹配、产能不足、交期不可行和停运窗冲突。

金额复算闭合：多币种金额已逐行按标准汇率折算CNY。可折算{fx_standard_lines}行，币种缺失{len(unconvertible_lines)}行（{'、'.join(unconvertible_lines)}）按0折算并列异常。复算净额{dec_net:,.2f}元、复算税额{dec_tax:,.2f}元、复算价税合计{dec_gross:,.2f}元；复算净额+复算税额-复算价税合计=0.00元。系统captured净额{dec_rec_net:,.2f}元、税额{dec_rec_tax:,.2f}元、价税合计{dec_rec_gross:,.2f}元，与复算口径的差异已在异常清单逐行定位。

异常清单共{len(EXCEPTIONS)}条原子异常：阻断{severities['阻断']}条、重大{severities['重大']}条、一般{severities['一般']}条。每条均给出证据位置、责任岗位、处置时限和动作建议；阻断级异常必须先完成采购经理复核，不得提交审批。交付物含真实Excel公式{formula_count}个、OOXML缓存{cache_count}个，缓存回读误差0，公式语义独立复算误差0。"""

R=lambda a,b,c,d,e,f,g:[a,b,c,d,e,f,g]
rubrics=[
 R("PO参数完整性核验完整且逐字段可追溯",f"完整覆盖SKU、数量、单价、币种、税率、要求交期、收货地址7项；完整{comp_ok}行、异常{comp_affected}行、缺项{missing_total}个、严重缺项{severe_lines}行","核验必须逐字段拆分，不得只写‘信息不完整’；严重缺项应按同行缺项数区分","参数完整性核验表、附件01必填参数口径、附件02订单行台账","缺1项=轻微缺项；缺2项及以上=严重缺项；数量/单价必须>0","字段为空、为0或负值均按无效处理；非关键描述字段不纳入7项","漏核字段、把0当有效值、未区分轻微与严重、只给汇总数无行级证据"),
 R("申请单与订单追溯逻辑正确",f"正确识别无映射、SKU不一致、未批准、单行超申请、累计超耗、交期晚于需求日；追溯异常{trace_inst}个、影响{trace_affected}行","累计占用必须跨订单行汇总同一申请单，不能只比较单行；无映射行不得再级联误判SKU/批准异常","申请单追溯核对表、附件02采购申请台账与订单行台账",f"申请数量、订单数量按件比较；日期按Excel日期序列比较；追溯异常实例数={trace_inst}","RQ-1001两行累计占用2700>2000应两行均标记；单行超申请与累计超耗是不同原子异常","未做累计占用、把未批准当已批准、忽略申请需求日期、无映射行产生重复级联异常"),
 R("协议价与MOQ校验专业准确",f"核验协议有效期、启用标记、协议币种、协议税率、跨币种折算单价和MOQ；协议异常{agree_inst}个、影响{agree_affected}行","跨币种比较必须先折算到协议币种；无有效协议行不得把缺失主数据重复展开为多个价格异常","协议价MOQ校验表、附件03协议价目主数据与汇率主数据","协议价容差1.000000%；折算单价保留6位；有效期按下单日闭区间","价格相等但币种不一致仍是异常；协议过期按无有效协议处理","直接比较不同币种数字、忽略生效/失效日期、漏判MOQ、把容差写成1元或0.01元"),
 R("币种金额与条款勾稽严密",f"复算净额、税额、价税合计并按标准汇率折算CNY，核验汇率、账期、贸易条款；条款异常{terms_inst}个、影响{terms_affected}行；复算金额勾稽差=0.00","金额必须先确认数量/单价/税率要素有效，再复算并与系统captured值比较；价税合计不能用未 rounded 的净额税额直接连算","币种金额条款勾稽表、附件04条款金额事实、附件01金额日期口径","金额容差0.01；汇率容差0.000001；原币净额/税额/价税合计保留2位并ROUND_HALF_UP；多币种汇总逐行折CNY","净额或税额错误导致合计同时差异时应保留原子证据，不得合并掩盖","只核对总金额、不写行级差异、用浮点截断、忽略付款账期或贸易条款"),
 R("交期物流可行性核验完整",f"按下单日+生产提前期+运输天数+2天缓冲计算可行交期，并核验线路、地址、冷链、产能、停运窗；物流异常{log_inst}个、影响{log_affected}行","物流可行性是日期、能力和主数据状态的联合判断，不能只看是否晚交","交期物流核验表、附件04物流线路主数据与收货地址主数据","缓冲固定2天；可行交期晚于要求交期或要求交期缺失均为异常；停运窗按闭区间","线路停用时冷链/产能不重复级联；地址缺失与停用同属地址异常但证据不同","漏算缓冲、不用协议提前期、忽略冷链要求、忽略线路产能或停运窗"),
 R("异常清单原子化且可处置",f"输出{len(EXCEPTIONS)}条原子异常，含异常域、类型、严重度、证据位置、责任岗位、时限和动作建议；阻断{severities['阻断']}条、重大{severities['重大']}条、一般{severities['一般']}条","异常清单是执行队列，不是散文总结；一行多异常必须拆条，且责任与时限符合附件05","异常清单输出表、附件05异常分级矩阵与责任时限矩阵",f"异常总数{len(EXCEPTIONS)}={missing_total}+{trace_inst}+{agree_inst}+{terms_inst}+{log_inst}；严重度计数必须闭合","同一订单行可有多条异常；不得因最终放行结论相同而合并","只列汇总不写行号、责任岗位缺失、无处置动作、严重度随意、异常计数不闭合"),
 R("最终核验结论与放行分级正确",f"最终通过{final_counts['通过']}行、整改后放行{final_counts['整改后放行']}行、阻断{final_counts['阻断']}行，合计{len(LINES)}行；每行均能回溯五域异常数与加权分","结论应由跨域证据驱动，不得只看异常条数或主观放行；阻断行需有明确阻断原因","交期物流核验表跨域汇总列、核验总览最终结果统计",f"通过+整改后放行+阻断={len(LINES)}；阈值0通过/1-5整改后放行/≥6阻断；任一阻断级异常直接阻断","加权模型可按附件05解释，但不得改变已产生的行级异常证据","结论计数不闭合、把存在阻断异常的行放行、未说明整改后放行条件"),
 R("数字、计数与金额闭合","PO行、申请单、协议、条款事实、线路、地址、异常实例、最终结果全部计数闭合；复算金额勾稽差=0.00","闭合校验是采购核验报告可信度底线；任何总数都必须能由明细求和得到","统计与核验表、核验总览、tmp/stats.json",f"{len(LINES)}条PO行、{len(REQS)}条申请、{len(CONTRACTS)}条协议、{len(EXCEPTIONS)}条异常；金额勾稽差容忍度为0","计数口径可按行/实例区分，但必须明确且互相一致","总数硬编码、明细与汇总不一致、金额有尾差、缺少计数闭合表"),
 R("交付物公式真实且可复算",f"计算单元格为真实Excel公式并带OOXML缓存；公式{formula_count}个、缓存{cache_count}个、回读误差0、语义复算误差0","采购核验需要审计追踪；静态粘贴结果不能证明计算过程，公式应直接引用内嵌底稿","交付物各核验表、底稿快照、统计与核验表","公式缓存差=0；语义复算最大误差≤1e-9；金额公式按2位ROUND","静态输入 echo 可以为值，但所有核验、汇总、状态和勾稽必须为公式","公式缺失、缓存缺失、手工填结果、公式引用不存在区域、打开文件需重算才有值"),
 R("加分项：异常根因与治理建议有采购业务洞察","在达标核验之外归纳主数据、申请单控制、协议治理、金额接口、物流主数据五类根因，并给出可执行预防控制","加分项考察能否把一次性核验转化为采购订单治理机制，而非复述异常清单","异常清单、核验总览、附件05规则矩阵","建议至少覆盖5类根因；每类有责任岗位与预防控制点","治理建议不得替代本题异常整改，也不得引入附件外事实","只写空泛建议、无根因归类、无责任控制点、把未核验的外部系统假设当事实")
]

spec={
 "tid":TID,"s2":"采购订单管理工作流","s3":"核验采购订单参数","industry":"零售电商","meta_hit":True,
 "skill_desc":SKILL_DESC,"roles":ROLES,"ability":ABILITY,
 "qualification":"8年以上零售电商采购与供应链运营管理经验，主导过采购订单主数据治理、供应商协议价管理、跨币种采购结算与交付核验体系搭建；熟悉PO全生命周期、MOQ/价格条款、贸易条款、税费勾稽和物流可行性复核。",
 "prompt":prompt,"attach_list":ATTACH_LIST,
 "long_attach1":"5份附件分别承载核验口径、申请单与订单台账、协议价目、条款物流事实和异常规则。数据跨21条订单行、21条申请单、15条协议、8条线路和6个地址，且需要逐行交叉引用；压缩进提示词会丢失行列证据、日期/金额精度与规则矩阵，故必须使用长附件。",
 "steps":steps,"golden":golden,"deliverable":DNAME,
 "long_attach2":"理想回复附件是完整核验报告，承载行级证据、跨表公式、异常清单、最终放行结论和统计闭合。正文只能概述结论，无法替代表内52条原子异常、五域明细和可复算公式，故必须作为长附件提交。",
 "rubrics":rubrics,"online":False,"difficulty":"high"
}
assert len(rubrics)==10 and all(len(x)==7 for x in rubrics)
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)

ABILITY_MD=ABILITY.replace("|||","\\|\\|\\|")
task_md=f"""---
title: 核验采购订单参数 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY.isoformat()}
updated: {TODAY.isoformat()}
owner: self
source: ai
---

# 核验采购订单参数 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 采购订单管理工作流 |
| 三级Skill | 核验采购订单参数 |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ABILITY_MD} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 2026-11月采购批次提交审批前核验。批次含{len(LINES)}条订单行、{len({x['po_id'] for x in LINES})}张PO、{len({x['supplier_id'] for x in LINES})}家供应商。任务链路为PO参数完整性核验→申请单与订单追溯核对→协议价与MOQ校验→币种金额与条款勾稽→交期物流可行性核验→核验异常清单输出。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用 `tmp/wave77_brief.md` 组一契约。ability 为6项但带异常后缀；`spec.json` 只写完整 `ability` 字段，不写 `ability_options` / `ability_pick`。平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 最终核验：通过{final_counts['通过']}行、整改后放行{final_counts['整改后放行']}行、阻断{final_counts['阻断']}行，合计{len(LINES)}行。
- 参数完整性：完整{comp_ok}行、异常{comp_affected}行、缺项{missing_total}个、严重缺项{severe_lines}行。
- 异常清单：{len(EXCEPTIONS)}条原子异常=参数完整性{missing_total}+申请单追溯{trace_inst}+协议价与MOQ{agree_inst}+币种金额条款{terms_inst}+交期物流{log_inst}；阻断{severities['阻断']}、重大{severities['重大']}、一般{severities['一般']}。
- 金额：多币种逐行折算CNY；复算净额{dec_net:,.2f}元、复算税额{dec_tax:,.2f}元、复算价税合计{dec_gross:,.2f}元；金额勾稽差0.00元；可折算{fx_standard_lines}行，币种缺失{len(unconvertible_lines)}行。
- 交付物：真实公式{formula_count}个、OOXML缓存{cache_count}个，缓存回读误差0、公式语义独立复算误差0。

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
title: 核验采购订单参数 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY.isoformat()}
updated: {TODAY.isoformat()}
owner: self
source: ai
---

# 核验采购订单参数

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 采购订单管理工作流 |
| 三级Skill | 核验采购订单参数 |
| 场景 | 棉朵BloomBaby采购订单参数核验：PO参数完整性、申请单追溯、协议价与MOQ、币种金额条款、交期物流、异常清单 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力逐字采用wave_77 brief组一异常形态；`spec.json`只写完整ability串，不写ability_options/ability_pick。
- difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- 平台能力选项数量/顺序以领取时为准。

## 场景要点

- 数据范围：{len(LINES)}条订单行、{len({x['po_id'] for x in LINES})}张PO、{len({x['supplier_id'] for x in LINES})}家供应商、{len(REQS)}条申请单、{len(CONTRACTS)}条协议价目、{len(LANES)}条物流线路、{len(ADDRESSES)}个收货地址。
- 完整性：SKU/数量/单价/币种/税率/交期/收货地址7项必填；缺1项轻微，缺2项及以上严重。
- 追溯：映射存在、SKU一致、批准状态、单行数量、同一申请单累计占用、申请需求日期。
- 协议：下单日有效性、币种税率一致、跨币种折算后协议价偏差1.000000%容差、MOQ。
- 金额条款：数量/单价/税率金额要素有效后复算净额/税额/价税合计，多币种汇总逐行按标准汇率折算CNY，汇率容差0.000001，账期与贸易条款核验；行级勾稽差为0。
- 物流：下单日+生产提前期+运输天数+2天缓冲；线路/地址启用、冷链、产能、停运窗联合判定。

## 与同波题目的实质区隔

本题是采购订单提交审批前的参数核验，重点是订单行级参数、协议、金额与物流可行性的前置控制；与同波T2关闭采购订单的生命周期末端场景不同，不处理剩余量、关闭规则、预付款核销或状态机迁移。

## 关键数字（stats.json实算）

- 最终核验：通过{final_counts['通过']}、整改后放行{final_counts['整改后放行']}、阻断{final_counts['阻断']}，合计{len(LINES)}。
- 完整性：完整{comp_ok}行、异常{comp_affected}行、缺项{missing_total}个、严重缺项{severe_lines}行。
- 异常：{len(EXCEPTIONS)}条原子异常；分域为{missing_total}/{trace_inst}/{agree_inst}/{terms_inst}/{log_inst}；严重度为阻断{severities['阻断']}、重大{severities['重大']}、一般{severities['一般']}。
- 金额：多币种逐行折算CNY；复算净额{dec_net:,.2f}元、税额{dec_tax:,.2f}元、价税合计{dec_gross:,.2f}元；金额勾稽差0.00元；可折算{fx_standard_lines}行，币种缺失{len(unconvertible_lines)}行。
- 公式：{formula_count}个；OOXML缓存{cache_count}个；回读误差0；语义复算误差0。

## 产物清单

- attachments/：{A1}、{A2}、{A3}、{A4}、{A5}
- deliverables/：{DNAME}
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(ROOT,"docs","tasks",f"{TID}.md"),"w",encoding="utf-8") as fo:
    fo.write(doc_md)

scan_paths=[os.path.join(ATT,x) for x in [A1,A2,A3,A4,A5]]+[os.path.join(DEL,DNAME),os.path.join(HERE,"spec.json"),os.path.join(HERE,"stats.json"),os.path.join(PKG,"TASK.md"),os.path.join(ROOT,"docs","tasks",f"{TID}.md")]
hits=scan_banned(scan_paths)
assert not hits,hits
print("spec/stats/TASK/docs written; banned scan hits=0; exceptions",len(EXCEPTIONS))
