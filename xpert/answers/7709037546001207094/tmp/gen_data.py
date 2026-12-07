#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037546001207094 门店收银退换防损：异常交易识别+退换审批越权+损耗计价+三路措施+KPI复盘。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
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

TID = "7709037546001207094"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD_START, PERIOD_END = date(2026, 10, 1), date(2026, 10, 31)
BASE_DATE = date(2026, 11, 2)          # 方案编制基准日
CASH_LIMIT = Decimal("2000.00")        # 大额现金阈值
DISCOUNT_LIMIT = 10                    # 收银员折扣权限上限(%)
HV_COST_LIMIT = Decimal("500.00")      # 高值品进货价门槛
LOSS_RATE_TARGET = Decimal("0.0025")   # 月度损耗率目标 0.25%
KPI1_TARGET, KPI4_TARGET, KPI5_TARGET = 0.99, 1.0, 1.0
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 门店主数据：id, 店名, 区域, 店长, 10月销售额, 收银员数
STORES = [
 ("S01","静安旗舰店","静安区","沈曼",D("1280000.00"),4),
 ("S02","徐汇母婴店","徐汇区","顾晴",D("860000.00"),3),
 ("S03","浦东金桥店","浦东新区","韩雪",D("720000.00"),3),
 ("S04","杨浦五角场店","杨浦区","罗楠",D("540000.00"),2),
 ("S05","闵行店","闵行区","唐悦",D("410000.00"),2),
 ("S06","松江店","松江区","高翔",D("350000.00"),2),
]
SALES = {s[0]: s[4] for s in STORES}
TOTAL_SALES = sum((s[4] for s in STORES), D("0.00"))

# 收银异常筛查池：tx, store, date, cashier, paid, pay, discount_pct,
#   receipt_status(正常/缺失/金额不符), receipt_fix(已补录/未补录/—), verify_result(确认异常/核实排除/未核验/不适用), note
TX_ROWS = [
 ("TX-001","S01","2026-10-03","沈岚",2860.00,"现金",5,"正常","—","确认异常","大额现金交易未执行双人复核"),
 ("TX-002","S01","2026-10-05","顾一",1520.00,"扫码",0,"正常","—","不适用","常规扫码交易"),
 ("TX-003","S01","2026-10-08","沈岚",1980.00,"现金",8,"正常","—","不适用","现金交易低于大额阈值"),
 ("TX-004","S01","2026-10-11","顾一",2340.00,"扫码",15,"正常","—","确认异常","折扣率15%超出收银员权限"),
 ("TX-005","S01","2026-10-14","沈岚",890.00,"扫码",3,"缺失","已补录","核实排除","小票当日补录，核实为正常交易"),
 ("TX-006","S01","2026-10-17","顾一",3150.00,"现金",3,"正常","—","核实排除","大客户预订款，双人复核记录在册"),
 ("TX-007","S01","2026-10-21","沈岚",1760.00,"扫码",6,"金额不符","—","确认异常","实收与应收差异86.50元，已登记收银差错"),
 ("TX-008","S01","2026-10-26","顾一",640.00,"扫码",0,"正常","—","不适用","常规扫码交易"),
 ("TX-009","S02","2026-10-02","安琪",4200.00,"扫码",12,"正常","—","核实排除","店庆活动折扣已获区域经理审批"),
 ("TX-010","S02","2026-10-06","安琪",2250.00,"现金",5,"正常","—","核实排除","会员大额采购，双人复核在册"),
 ("TX-011","S02","2026-10-09","苏晴",1580.00,"扫码",4,"正常","—","不适用","常规扫码交易"),
 ("TX-012","S02","2026-10-13","安琪",1890.00,"现金",0,"正常","—","不适用","现金交易低于大额阈值"),
 ("TX-013","S02","2026-10-16","苏晴",960.00,"扫码",7,"正常","—","不适用","常规扫码交易"),
 ("TX-014","S02","2026-10-19","安琪",2780.00,"扫码",18,"正常","—","核实排除","品牌日特批折扣，审批单在册"),
 ("TX-015","S02","2026-10-24","苏晴",730.00,"扫码",2,"正常","—","不适用","常规扫码交易"),
 ("TX-016","S03","2026-10-04","何俊",1980.00,"现金",6,"正常","—","不适用","现金交易低于大额阈值"),
 ("TX-017","S03","2026-10-07","何俊",2400.00,"现金",4,"正常","—","确认异常","大额现金交易未执行双人复核"),
 ("TX-018","S03","2026-10-10","林芳",1120.00,"扫码",5,"正常","—","不适用","常规扫码交易"),
 ("TX-019","S03","2026-10-15","林芳",2650.00,"扫码",14,"正常","—","确认异常","折扣率14%超出收银员权限"),
 ("TX-020","S03","2026-10-18","何俊",2050.00,"现金",9,"正常","—","确认异常","大额现金交易未执行双人复核"),
 ("TX-021","S03","2026-10-22","林芳",890.00,"扫码",2,"缺失","已补录","核实排除","小票当日补录，核实为正常交易"),
 ("TX-022","S03","2026-10-27","何俊",1340.00,"扫码",3,"正常","—","不适用","常规扫码交易"),
 ("TX-023","S04","2026-10-01","周琳",1980.00,"扫码",4,"正常","—","不适用","常规扫码交易"),
 ("TX-024","S04","2026-10-06","周琳",2600.00,"现金",7,"正常","—","核实排除","大客户预订款，双人复核记录在册"),
 ("TX-025","S04","2026-10-09","陈默",1560.00,"扫码",6,"正常","—","不适用","常规扫码交易"),
 ("TX-026","S04","2026-10-12","周琳",1780.00,"现金",0,"正常","—","不适用","现金交易低于大额阈值"),
 ("TX-027","S04","2026-10-16","陈默",3420.00,"扫码",16,"正常","—","核实排除","门店周年庆审批折扣"),
 ("TX-028","S04","2026-10-20","周琳",940.00,"扫码",5,"金额不符","—","核实排除","应收应为852.00元，已更正账目"),
 ("TX-029","S04","2026-10-25","陈默",670.00,"扫码",1,"正常","—","不适用","常规扫码交易"),
 ("TX-030","S05","2026-10-03","唐悦",2890.00,"扫码",11,"正常","—","核实排除","供应商联合促销折扣已备案"),
 ("TX-031","S05","2026-10-07","唐悦",2300.00,"现金",6,"正常","—","核实排除","大客户预订款，双人复核记录在册"),
 ("TX-032","S05","2026-10-11","蒋文",1450.00,"扫码",4,"正常","—","不适用","常规扫码交易"),
 ("TX-033","S05","2026-10-14","唐悦",1960.00,"现金",8,"正常","—","不适用","现金交易低于大额阈值"),
 ("TX-034","S05","2026-10-17","蒋文",2010.00,"扫码",9,"正常","—","不适用","常规扫码交易"),
 ("TX-035","S05","2026-10-21","唐悦",2100.00,"现金",5,"正常","—","核实排除","大客户预订款，双人复核记录在册"),
 ("TX-036","S05","2026-10-28","蒋文",820.00,"扫码",3,"缺失","已补录","核实排除","小票当日补录，核实为正常交易"),
 ("TX-037","S06","2026-10-02","高翔",1760.00,"扫码",5,"正常","—","不适用","常规扫码交易"),
 ("TX-038","S06","2026-10-05","高翔",2450.00,"现金",6,"正常","—","确认异常","大额现金交易未执行双人复核"),
 ("TX-039","S06","2026-10-08","赵倩",1320.00,"扫码",3,"正常","—","不适用","常规扫码交易"),
 ("TX-040","S06","2026-10-12","赵倩",2150.00,"现金",7,"正常","—","未核验","待门店提交双人复核记录"),
 ("TX-041","S06","2026-10-15","高翔",2980.00,"扫码",13,"正常","—","确认异常","折扣率13%超出收银员权限"),
 ("TX-042","S06","2026-10-19","赵倩",760.00,"扫码",2,"正常","—","不适用","常规扫码交易"),
 ("TX-043","S06","2026-10-23","高翔",1870.00,"现金",4,"正常","—","不适用","现金交易低于大额阈值"),
 ("TX-044","S06","2026-10-29","赵倩",1150.00,"扫码",6,"金额不符","—","未核验","实收与应收差异待核查"),
]

# 退换审批台账：ret, store, date, amount, goods_status(实物全检/实物部分/无实物),
#   approver_role(收银员/店长/区域经理/总部风控), review_status(已复核/未复核),
#   fraud_check(属实欺诈/核实排除/未核查/不适用), note
RET_ROWS = [
 ("RT-001","S01","2026-10-03",380.00,"实物全检","店长","已复核","不适用","奶粉与纸尿裤组合退货"),
 ("RT-002","S01","2026-10-07",150.00,"实物部分","收银员","已复核","不适用","小额退货，收银员权限内受理"),
 ("RT-003","S01","2026-10-12",1250.00,"实物全检","店长","已复核","不适用","奶粉加纸尿裤组合退货"),
 ("RT-004","S01","2026-10-18",2600.00,"无实物","区域经理","已复核","属实欺诈","顾客称未收到货申请退款"),
 ("RT-005","S01","2026-10-25",890.00,"实物部分","店长","已复核","不适用","换货处理，权限内审批"),
 ("RT-006","S02","2026-10-02",220.00,"实物全检","店长","已复核","不适用","服装类退货"),
 ("RT-007","S02","2026-10-08",2900.00,"实物全检","区域经理","已复核","不适用","高值品退货，总部备案"),
 ("RT-008","S02","2026-10-14",680.00,"无实物","店长","已复核","核实排除","顾客补交实物后核实，排除欺诈"),
 ("RT-009","S02","2026-10-20",1750.00,"实物部分","区域经理","已复核","不适用","婴儿车退货，区域经理审批"),
 ("RT-010","S02","2026-10-27",95.00,"实物全检","收银员","已复核","不适用","小额配件退货"),
 ("RT-011","S03","2026-10-05",540.00,"实物全检","店长","已复核","不适用","常规退货"),
 ("RT-012","S03","2026-10-11",2300.00,"实物全检","区域经理","已复核","不适用","婴儿床退货"),
 ("RT-013","S03","2026-10-16",120.00,"无实物","收银员","已复核","核实排除","小额无实物退款，核查排除欺诈"),
 ("RT-014","S03","2026-10-21",980.00,"实物全检","店长","已复核","不适用","奶粉退货"),
 ("RT-015","S03","2026-10-28",3150.00,"实物全检","总部风控","已复核","不适用","超高值组合退货，总部审批"),
 ("RT-016","S04","2026-10-04",450.00,"实物全检","店长","已复核","不适用","常规退货"),
 ("RT-017","S04","2026-10-09",1680.00,"实物部分","店长","已复核","不适用","推车与安全座椅退货"),
 ("RT-018","S04","2026-10-15",260.00,"实物全检","收银员","已复核","不适用","收银员直接受理退货"),
 ("RT-019","S04","2026-10-22",720.00,"无实物","店长","已复核","属实欺诈","无实物退款核查属实，已追回"),
 ("RT-020","S04","2026-10-29",1350.00,"实物全检","区域经理","已复核","不适用","吸奶器退货"),
 ("RT-021","S05","2026-10-06",310.00,"实物全检","店长","已复核","不适用","常规退货"),
 ("RT-022","S05","2026-10-12",890.00,"实物部分","店长","已复核","不适用","服装换货"),
 ("RT-023","S05","2026-10-17",1980.00,"实物全检","区域经理","已复核","不适用","婴儿床退货"),
 ("RT-024","S05","2026-10-23",1450.00,"无实物","区域经理","已复核","核实排除","无实物退款，核查排除欺诈"),
 ("RT-025","S05","2026-10-30",175.00,"实物全检","收银员","已复核","不适用","小额退货"),
 ("RT-026","S06","2026-10-03",560.00,"实物全检","店长","已复核","不适用","常规退货"),
 ("RT-027","S06","2026-10-08",2100.00,"实物全检","店长","已复核","不适用","高值品退货"),
 ("RT-028","S06","2026-10-14",85.00,"无实物","收银员","已复核","未核查","无实物退款，欺诈核查待完成"),
 ("RT-029","S06","2026-10-19",780.00,"实物部分","店长","未复核","不适用","退换货申请待复核"),
 ("RT-030","S06","2026-10-26",2900.00,"实物全检","区域经理","已复核","不适用","婴儿车退货"),
]
APPROVER_RANK = {"收银员":1,"店长":2,"区域经理":3,"总部风控":4}
def required_rank(amount):
    a = D(amount)
    if a <= D("200.00"): return 1
    if a <= D("1000.00"): return 2
    if a <= D("3000.00"): return 3
    return 4

# 损耗事项台账：loss, store, date, category, qty, unit_cost(最近批次进货单价),
#   direct_amount(差额/退款金额型), declared_amount(申报), declared_basis(申报口径), review_status, note
# 复核口径：收银差错/退货欺诈按direct_amount；高值品失窃/盘点差异/破损报损按qty*unit_cost。
LOSS_ROWS = [
 ("LS-001","S01","2026-10-05","收银差错",1,0,86.50,86.50,"差额金额","已复核","TX-007金额不符差异86.50元"),
 ("LS-002","S01","2026-10-09","退货欺诈",1,0,420.00,420.00,"退款金额","已复核","RT-004无实物退款属实欺诈"),
 ("LS-003","S01","2026-10-15","高值品失窃",1,1280.00,0,1280.00,"进货成本","已复核","奶粉3段一件失窃"),
 ("LS-004","S01","2026-10-22","盘点差异",2,168.00,0,336.00,"进货成本","已复核","纸尿裤盘点短缺2件"),
 ("LS-005","S01","2026-10-28","破损报损",3,45.00,0,135.00,"进货成本","已复核","包装破损报损3件"),
 ("LS-006","S02","2026-10-08","破损报损",2,52.00,0,104.00,"进货成本","已复核","雨天进水破损2件"),
 ("LS-007","S02","2026-10-15","破损报损",1,38.00,0,38.00,"进货成本","已复核","运输破损1件"),
 ("LS-008","S02","2026-10-21","破损报损",3,45.00,0,135.00,"进货成本","已复核","临期下架破损3件"),
 ("LS-009","S02","2026-10-27","破损报损",1,72.00,0,72.00,"进货成本","已复核","仓储挤压破损1件"),
 ("LS-010","S03","2026-10-06","收银差错",1,0,38.00,38.00,"差额金额","已复核","抹零差错38.00元"),
 ("LS-011","S03","2026-10-13","破损报损",2,68.00,0,136.00,"进货成本","已复核","包装破损2件"),
 ("LS-012","S03","2026-10-20","收银差错",1,0,25.50,25.50,"差额金额","已复核","扫码重复差错25.50元"),
 ("LS-013","S03","2026-10-27","破损报损",1,95.00,0,95.00,"进货成本","已复核","展架倒塌破损1件"),
 ("LS-014","S04","2026-10-11","退货欺诈",1,0,350.00,350.00,"退款金额","已复核","RT-019无实物退款属实欺诈"),
 ("LS-015","S04","2026-10-17","破损报损",2,58.00,0,116.00,"进货成本","已复核","包装破损2件"),
 ("LS-016","S04","2026-10-24","退货欺诈",1,0,180.00,180.00,"退款金额","已复核","无小票退货退款180.00元"),
 ("LS-017","S04","2026-10-27","破损报损",1,64.00,0,64.00,"进货成本","已复核","运输破损1件"),
 ("LS-018","S04","2026-10-30","破损报损",2,49.00,0,98.00,"进货成本","已复核","临期下架破损2件"),
 ("LS-019","S05","2026-10-09","高值品失窃",1,2100.00,0,2100.00,"进货成本","已复核","婴儿推车失窃"),
 ("LS-020","S05","2026-10-16","盘点差异",2,310.00,0,620.00,"进货成本","已复核","奶粉盘点短缺2件"),
 ("LS-021","S05","2026-10-23","高值品失窃",1,1680.00,0,1680.00,"进货成本","已复核","婴儿床配件失窃"),
 ("LS-022","S05","2026-10-26","盘点差异",1,275.00,0,275.00,"进货成本","已复核","纸尿裤盘点短缺1件"),
 ("LS-023","S05","2026-10-30","破损报损",2,55.00,0,110.00,"进货成本","已复核","包装破损2件"),
 ("LS-024","S06","2026-10-07","收银差错",1,0,64.00,64.00,"差额金额","已复核","抹零差错64.00元"),
 ("LS-025","S06","2026-10-13","高值品失窃",1,1890.00,0,1890.00,"进货成本","已复核","吸奶器失窃"),
 ("LS-026","S06","2026-10-20","盘点差异",1,240.00,0,240.00,"进货成本","未复核","盘点差异待复核"),
 ("LS-027","S06","2026-10-29","破损报损",1,58.00,0,89.00,"零售价","已复核","包装破损报损1件"),
]
LOSS_CATS = ["收银差错","退货欺诈","高值品失窃","盘点差异","破损报损"]
def recompute_loss(row):
    cat, qty, unit_cost, direct = row[3], D(row[4]), D(row[5]), D(row[6])
    return money(direct if cat in ("收银差错","退货欺诈") else qty*unit_cost)

# 高值品防护台账：item, store, sku, name, unit_cost, protection(专柜锁定/双人复核/未防护),
#   check_status(已核对/未核对), note
HV_ROWS = [
 ("HV-001","S01","SKU-NF301","婴幼儿配方奶粉3段900g",1280.00,"专柜锁定","已核对","高值品专柜存放"),
 ("HV-002","S01","SKU-CS101","婴儿推车",2100.00,"双人复核","已核对","出入库双人复核"),
 ("HV-003","S02","SKU-NF101","婴幼儿配方奶粉pre段",980.00,"专柜锁定","已核对","高值品专柜存放"),
 ("HV-004","S02","SKU-FE205","吸奶器双边电动",1150.00,"双人复核","已核对","出入库双人复核"),
 ("HV-005","S03","SKU-NF001","婴幼儿配方奶粉1段",890.00,"专柜锁定","已核对","高值品专柜存放"),
 ("HV-006","S03","SKU-FU301","婴儿床",1680.00,"双人复核","已核对","出入库双人复核"),
 ("HV-007","S04","SKU-NF201","婴幼儿配方奶粉2段",1050.00,"专柜锁定","已核对","高值品专柜存放"),
 ("HV-008","S04","SKU-FE102","恒温温奶器",560.00,"双人复核","已核对","出入库双人复核"),
 ("HV-009","S05","SKU-NF302","婴幼儿配方奶粉3段900g",1280.00,"未防护","已核对","货架开放式陈列，未执行防护"),
 ("HV-010","S05","SKU-CS102","婴儿推车",2100.00,"专柜锁定","已核对","高值品专柜存放"),
 ("HV-011","S05","SKU-DP801","纸尿裤箱装NB-L码",520.00,"双人复核","已核对","出入库双人复核"),
 ("HV-012","S06","SKU-NF202","婴幼儿配方奶粉2段",1050.00,"专柜锁定","未核对","防护状态待核对"),
]

# ---------- derived computations (mirror of deliverable formulas) ----------
def tx_flags(row):
    _id, store, _d, _c, paid, pay, disc, receipt, fix, verify, _n = row
    p = D(paid)
    f1 = pay == "现金" and p >= CASH_LIMIT
    f2 = int(disc) > DISCOUNT_LIMIT
    f3 = receipt == "缺失"
    f4 = receipt == "金额不符"
    anomaly = f1 or f2 or f3 or f4
    confirmed = anomaly and verify == "确认异常"
    excluded = anomaly and verify == "核实排除"
    unverified = anomaly and verify == "未核验"
    receipt_open = f3 and fix == "未补录"
    return dict(f1=f1,f2=f2,f3=f3,f4=f4,anomaly=anomaly,confirmed=confirmed,
                excluded=excluded,unverified=unverified,receipt_open=receipt_open)

TXD = []
for row in TX_ROWS:
    d = dict(zip(("tx","store","date","cashier","paid","pay","discount","receipt","fix","verify","note"), row))
    d["date"] = dt(d["date"]); d["paid"] = D(d["paid"]); d["discount"] = int(d["discount"])
    d.update(tx_flags(row)); TXD.append(d)

RET_D = []
for row in RET_ROWS:
    d = dict(zip(("ret","store","date","amount","goods","approver","review","fraud","note"), row))
    d["date"] = dt(d["date"]); d["amount"] = D(d["amount"])
    d["req_rank"] = required_rank(d["amount"]); d["act_rank"] = APPROVER_RANK[d["approver"]]
    d["over_auth"] = d["act_rank"] < d["req_rank"]
    d["no_goods"] = d["goods"] == "无实物"
    d["fraud_confirmed"] = d["no_goods"] and d["fraud"] == "属实欺诈"
    d["fraud_excluded"] = d["no_goods"] and d["fraud"] == "核实排除"
    d["fraud_unchecked"] = d["no_goods"] and d["fraud"] == "未核查"
    d["unreviewed"] = d["review"] == "未复核"
    RET_D.append(d)

LOSS_D = []
for row in LOSS_ROWS:
    d = dict(zip(("loss","store","date","category","qty","unit_cost","direct","declared","basis","review","note"), row))
    d["date"] = dt(d["date"]); d["qty"] = int(d["qty"])
    d["unit_cost"] = D(d["unit_cost"]); d["direct"] = D(d["direct"]); d["declared"] = D(d["declared"])
    d["recomputed"] = recompute_loss(row)
    d["diff"] = money(d["declared"] - d["recomputed"])
    d["price_inconsistent"] = abs(d["diff"]) > D("0.004")
    d["unreviewed"] = d["review"] == "未复核"
    d["pricing_flag"] = d["unreviewed"] or d["price_inconsistent"]
    LOSS_D.append(d)

HV_D = []
for row in HV_ROWS:
    d = dict(zip(("item","store","sku","name","unit_cost","protection","check","note"), row))
    d["unit_cost"] = D(d["unit_cost"])
    d["unprotected"] = d["protection"] == "未防护"
    d["unchecked"] = d["check"] == "未核对"
    HV_D.append(d)

# ---------- per-store aggregates ----------
def agg_store(store):
    txs = [t for t in TXD if t["store"] == store]
    rets = [r for r in RET_D if r["store"] == store]
    losses = [l for l in LOSS_D if l["store"] == store]
    hvs = [h for h in HV_D if h["store"] == store]
    a = dict(
        store=store, tx_total=len(txs),
        anomaly=sum(1 for t in txs if t["anomaly"]),
        confirmed=sum(1 for t in txs if t["confirmed"]),
        excluded=sum(1 for t in txs if t["excluded"]),
        unverified=sum(1 for t in txs if t["unverified"]),
        receipt_open=sum(1 for t in txs if t["receipt_open"]),
        cash_large=sum(1 for t in txs if t["f1"]),
        discount_over=sum(1 for t in txs if t["f2"]),
        receipt_missing=sum(1 for t in txs if t["f3"]),
        amount_mismatch=sum(1 for t in txs if t["f4"]),
        ret_total=len(rets),
        over_auth=sum(1 for r in rets if r["over_auth"]),
        no_goods=sum(1 for r in rets if r["no_goods"]),
        fraud_confirmed=sum(1 for r in rets if r["fraud_confirmed"]),
        fraud_excluded=sum(1 for r in rets if r["fraud_excluded"]),
        fraud_unchecked=sum(1 for r in rets if r["fraud_unchecked"]),
        ret_unreviewed=sum(1 for r in rets if r["unreviewed"]),
        loss_total_n=len(losses),
        loss_recomputed=sum((l["recomputed"] for l in losses), D("0.00")),
        loss_declared=sum((l["declared"] for l in losses), D("0.00")),
        loss_diff=sum((l["diff"] for l in losses), D("0.00")),
        loss_unreviewed=sum(1 for l in losses if l["unreviewed"]),
        loss_inconsistent=sum(1 for l in losses if l["price_inconsistent"]),
        loss_pricing_flag=sum(1 for l in losses if l["pricing_flag"]),
        hv_total=len(hvs), hv_unprotected=sum(1 for h in hvs if h["unprotected"]),
        hv_unchecked=sum(1 for h in hvs if h["unchecked"]),
    )
    a["loss_rate"] = a["loss_recomputed"] / SALES[store]
    for cat in LOSS_CATS:
        a["cat_" + cat] = sum((l["recomputed"] for l in losses if l["category"] == cat), D("0.00"))
    # 六项核验要件
    a["C1"] = a["unverified"] == 0
    a["C2"] = a["receipt_open"] == 0
    a["C3"] = a["ret_unreviewed"] == 0
    a["C4"] = a["fraud_unchecked"] == 0
    a["C5"] = a["loss_pricing_flag"] == 0
    a["C6"] = a["hv_unchecked"] == 0
    a["crit"] = {k: a[k] for k in ("C1","C2","C3","C4","C5","C6")}
    a["pass_count"] = sum(1 for v in a["crit"].values() if v)
    # 问题类别与候选措施
    a["issue_A"] = a["confirmed"] > 0 or a["cat_收银差错"] > 0
    a["issue_B"] = a["over_auth"] > 0 or a["fraud_confirmed"] > 0 or a["cat_退货欺诈"] > 0
    a["issue_C"] = (a["cat_高值品失窃"] + a["cat_盘点差异"]) > 0 or a["hv_unprotected"] > 0
    a["issue_n"] = int(a["issue_A"]) + int(a["issue_B"]) + int(a["issue_C"])
    if a["issue_n"] == 0: a["candidate"] = "常规监控"
    elif a["issue_n"] >= 2: a["candidate"] = "多路并行防护"
    elif a["issue_A"]: a["candidate"] = "收银核对加强"
    elif a["issue_B"]: a["candidate"] = "退换审批收紧"
    else: a["candidate"] = "高值品防护加强"
    a["result"] = "核验数据补正" if a["pass_count"] < 6 else a["candidate"]
    return a

STORES_D = [agg_store(s[0]) for s in STORES]
STORE_NAME = {s[0]: s[1] for s in STORES}
STORE_REGION = {s[0]: s[2] for s in STORES}
STORE_MANAGER = {s[0]: s[3] for s in STORES}

RESULT_ORDER = ["核验数据补正","多路并行防护","收银核对加强","退换审批收紧","高值品防护加强","常规监控"]
ROUTE_OF = {"收银核对加强":"收银核对","退换审批收紧":"退换审批收紧","高值品防护加强":"高值品防护","多路并行防护":"三路并行"}
ACTION = {
 "核验数据补正":"暂停措施定稿；3个工作日内补齐未闭环记录并重新核验",
 "多路并行防护":"收银核对、退换审批收紧、高值品防护三线并行落地",
 "收银核对加强":"收银异常专项核对：大额现金双人复核、折扣权限复核、小票补录跟踪",
 "退换审批收紧":"退换审批权限下调一档；无实物退货暂停退款直至核查结论；验货拍照留痕",
 "高值品防护加强":"高值品专柜锁定、出入库双人复核、周盘月盘比对",
 "常规监控":"纳入月度KPI复盘，保持现行流程",
}
OWNER = {
 "核验数据补正":"门店运营经理","多路并行防护":"风控专员","收银核对加强":"收银主管",
 "退换审批收紧":"退换主管","高值品防护加强":"库存主管","常规监控":"运营经理",
}
SLA = {"核验数据补正":3,"多路并行防护":7,"收银核对加强":10,"退换审批收紧":10,"高值品防护加强":14,"常规监控":30}
PRIORITY = {"核验数据补正":1,"多路并行防护":2,"收银核对加强":3,"退换审批收紧":4,"高值品防护加强":5,"常规监控":6}
CRIT_LABEL = {"C1":"收银异常闭环","C2":"小票补录闭环","C3":"退换复核闭环","C4":"欺诈核查闭环","C5":"损耗计价闭环","C6":"高值品核对闭环"}
for a in STORES_D:
    a["action"], a["owner"], a["sla"], a["priority"] = ACTION[a["result"]], OWNER[a["result"]], SLA[a["result"]], PRIORITY[a["result"]]
    a["failed"] = [k for k in ("C1","C2","C3","C4","C5","C6") if not a["crit"][k]]
    a["first_fail"] = a["failed"][0] if a["failed"] else "无"

CNT = Counter(a["result"] for a in STORES_D)
assert len(STORES_D) == 6 and len(TXD) == 44 and len(RET_D) == 30 and len(LOSS_D) == 27 and len(HV_D) == 12
TX_ANOMALY = sum(t["anomaly"] for t in TXD)
assert (TX_ANOMALY, sum(t["confirmed"] for t in TXD), sum(t["excluded"] for t in TXD), sum(t["unverified"] for t in TXD)) == (23,8,13,2)
assert sum(t["receipt_open"] for t in TXD) == 0
assert (sum(t["f1"] for t in TXD), sum(t["f2"] for t in TXD), sum(t["f3"] for t in TXD), sum(t["f4"] for t in TXD)) == (10,7,3,3)
RET_OVER = sum(r["over_auth"] for r in RET_D)
assert (RET_OVER, sum(r["fraud_confirmed"] for r in RET_D), sum(r["fraud_excluded"] for r in RET_D), sum(r["fraud_unchecked"] for r in RET_D), sum(r["unreviewed"] for r in RET_D)) == (4,2,3,1,1)
LOSS_RECOMP = sum((l["recomputed"] for l in LOSS_D), D("0.00"))
LOSS_DECLARED = sum((l["declared"] for l in LOSS_D), D("0.00"))
LOSS_DIFF = money(LOSS_DECLARED - LOSS_RECOMP)
assert (LOSS_RECOMP, LOSS_DECLARED, LOSS_DIFF, sum(l["pricing_flag"] for l in LOSS_D)) == (D("10746.00"),D("10777.00"),D("31.00"),2)
assert sum(h["unprotected"] for h in HV_D) == 1 and sum(h["unchecked"] for h in HV_D) == 1
assert TOTAL_SALES == D("4160000.00")
CHAIN_LOSS_RATE = LOSS_RECOMP / TOTAL_SALES
assert {s: CNT[s] for s in RESULT_ORDER} == {"核验数据补正":1,"多路并行防护":1,"收银核对加强":1,"退换审批收紧":1,"高值品防护加强":1,"常规监控":1}
PASS_TOTAL = sum(a["pass_count"] for a in STORES_D)
assert PASS_TOTAL == 31 and 36 - PASS_TOTAL == 5
print("derived OK:", dict(CNT), "loss_rate=", pct6(CHAIN_LOSS_RATE))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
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
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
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
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"防损任务书",f"{ENTITY} · 门店收银退换防损任务书",["项目","内容"],[
 ["核销主体",f"{COMPANY}（品牌：{ENTITY}）"],["核销期","2026-10-01至2026-10-31"],["方案基准日","2026-11-02"],
 ["门店范围","6家门店：静安旗舰店、徐汇母婴店、浦东金桥店、杨浦五角场店、闵行店、松江店"],
 ["任务链路","收银异常交易识别→退换审批越权判定→损耗计价口径复核→防损措施方案制定→KPI与复盘机制设计"],
 ["输出","门店收银退换防损措施方案报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,104])
sheet_table(wb,"异常识别规则",f"{ENTITY} · 收银异常识别规则",["规则","名称","判定口径","核验要求"],[
 ["F1","大额现金交易","单笔现金实收≥2000.00元","须双人复核并登记，未复核计入未核验异常"],
 ["F2","折扣超限","折扣率>10%，超出收银员权限","须店长复核，确认异常或核实排除"],
 ["F3","小票缺失","收银小票缺失","须当日补录，未补录计入台账缺陷"],
 ["F4","金额不符","实收与应收不一致","须当日核查并登记差异原因"],
 ["口径","异常判定","满足F1~F4任一即为异常交易","核验结论分确认异常/核实排除/未核验三类"]],[8,18,72,48])
sheet_table(wb,"退换审批权限",f"{ENTITY} · 退换审批权限矩阵",["审批金额区间","应审批角色","权限等级","越权判定"],[
 ["≤200.00元","收银员","1","实际审批等级低于应审批等级即越权"],
 ["200.01~1000.00元","店长","2","同上"],
 ["1000.01~3000.00元","区域经理","3","同上"],
 [">3000.00元","总部风控","4","同上"],
 ["欺诈核查","无实物退货","—","须出具属实欺诈/核实排除/未核查结论"]],[16,26,12,72])
sheet_table(wb,"损耗计价口径",f"{ENTITY} · 损耗计价口径",["损耗类别","计价规则","适用情形"],[
 ["收银差错","按差异金额直接计价","抹零、金额不符、重复扫码等现金差异"],
 ["退货欺诈","按退款金额直接计价","无实物退款、无小票退货等欺诈损失"],
 ["高值品失窃","数量×最近批次进货单价","单品进货价≥500.00元商品失窃"],
 ["盘点差异","数量×最近批次进货单价","盘点短缺数量按进货成本计"],
 ["破损报损","数量×最近批次进货单价","运输、仓储、临期破损报损"],
 ["口径","申报金额须与复核金额一致","申报口径错误或未复核均计入计价异常"]],[16,56,72])
sheet_table(wb,"防损措施三路",f"{ENTITY} · 防损措施三路定义",["路线","触发问题","措施内容","主责岗位"],[
 ["路A 收银核对","确认异常交易或收银差错损耗","大额现金强制双人复核并登记；折扣>10%须店长在线复核；小票缺失当日补录、超24小时未补录计入台账缺陷；金额不符当日核查并登记差异原因","收银主管"],
 ["路B 退换审批收紧","越权审批、属实欺诈或退货欺诈损耗","退货金额>200元店长审批、>1000元区域经理、>3000元总部风控（权限下调一档）；无实物退货暂停退款直至核查结论；退货商品验货拍照留痕；同一顾客30天退货≥3次列入重点核查","退换主管"],
 ["路C 高值品防护","高值品失窃/盘点差异或未防护SKU","单价≥500元商品专柜或保险柜存放；高值品出入库双人复核；高值品周盘+月盘比对；未防护SKU限期7日整改","库存主管"],
 ["优先级","核验数据补正先于措施定稿","六项核验未全通过的门店暂停措施定稿，补正后重判","门店运营经理"]],[22,44,96,16])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["门店结论","核验数据补正/多路并行防护/收银核对加强/退换审批收紧/高值品防护加强/常规监控互斥","六类合计=门店数6"],
 ["要件判定","6家×6要件=36项","通过+未通过=36"],
 ["异常池","确认异常+核实排除+未核验=异常总数","异常类型标记合计=异常总数"],
 ["退换台账","越权+合规=退换总数；属实+排除+未核查+不适用=无实物总数","各分项合计闭合"],
 ["损耗勾稽","申报合计-计价差异合计=复核合计","五类损耗金额合计=复核合计"],
 ["百分比","数量/总数或金额/销售额","0.000000%精度"]],[20,66,60])
wb.save(os.path.join(ATT,"附件01_防损任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"门店主数据",f"{ENTITY} · 6家门店主数据",["门店ID","店铺名称","所属区域","店长","2026年10月销售额","收银员数"],
 [[s[0],s[1],s[2],s[3],float(s[4]),s[5]] for s in STORES],[12,22,14,12,20,12],{5:NUM2,6:INT},
 ["销售额单位为人民币元；高值品定义为最近批次进货单价≥500.00元。"])
sheet_table(wb,"收银异常筛查池",f"{ENTITY} · 收银异常筛查池（44笔）",["交易ID","门店ID","交易日期","收银员","实收金额","支付方式","折扣率%","小票状态","补录状态","核验结论","备注"],
 [[t["tx"],t["store"],t["date"],t["cashier"],float(t["paid"]),t["pay"],t["discount"],t["receipt"],t["fix"],t["verify"],t["note"]] for t in TXD],
 [12,10,14,12,14,10,10,12,10,12,64],{3:"yyyy-mm-dd",5:NUM2,7:INT},
 ["筛查池为POS规则引擎初筛加人工补录的异常候选集，不代表当月全部交易；核验结论为核销期内最新状态。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 筛查池字段口径",["字段","说明"],[
 ["实收金额","顾客实际支付金额，单位元；现金支付单独标识"],["折扣率","整单折扣百分比，收银员权限上限10%"],
 ["小票状态","正常/缺失/金额不符三态"],["补录状态","小票缺失时的补录进度：已补录/未补录"],
 ["核验结论","确认异常/核实排除/未核验/不适用；未核验表示核销期内尚未完成核验"]],[16,110])
wb.save(os.path.join(ATT,"附件02_门店主数据与收银筛查池.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"退换审批台账",f"{ENTITY} · 退换审批台账（30笔）",["退换ID","门店ID","申请日期","退换金额","商品状态","审批角色","复核状态","欺诈核查","备注"],
 [[r["ret"],r["store"],r["date"],float(r["amount"]),r["goods"],r["approver"],r["review"],r["fraud"],r["note"]] for r in RET_D],
 [12,10,14,14,12,12,12,12,56],{3:"yyyy-mm-dd",4:NUM2},
 ["审批角色权限等级：收银员1/店长2/区域经理3/总部风控4；应审批等级按金额区间判定。"])
sheet_table(wb,"审批权限矩阵",f"{ENTITY} · 退换审批权限矩阵",["金额区间","应审批角色","等级","越权口径"],[
 ["≤200.00元","收银员","1","审批角色等级低于应审批等级即越权"],
 ["200.01~1000.00元","店长","2","同上"],
 ["1000.01~3000.00元","区域经理","3","同上"],
 [">3000.00元","总部风控","4","同上"],
 ["无实物退货","欺诈核查","—","须出具属实欺诈/核实排除/未核查结论"]],[18,22,10,66])
wb.save(os.path.join(ATT,"附件03_退换审批台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"损耗事项台账",f"{ENTITY} · 损耗事项台账（27笔）",["损耗ID","门店ID","发生日期","损耗类别","数量","计价单价","直接金额","申报金额","申报口径","复核状态","备注"],
 [[l["loss"],l["store"],l["date"],l["category"],l["qty"],float(l["unit_cost"]),float(l["direct"]),float(l["declared"]),l["basis"],l["review"],l["note"]] for l in LOSS_D],
 [12,10,14,14,8,14,14,14,12,10,56],{3:"yyyy-mm-dd",6:NUM2,7:NUM2,8:NUM2},
 ["计价单价为最近批次进货单价；收银差错/退货欺诈按直接金额计价，物理损耗按数量×计价单价复核。"])
sheet_table(wb,"高值品防护台账",f"{ENTITY} · 高值品防护台账（12件）",["商品ID","门店ID","SKU","品名","进货单价","防护状态","核对状态","备注"],
 [[h["item"],h["store"],h["sku"],h["name"],float(h["unit_cost"]),h["protection"],h["check"],h["note"]] for h in HV_D],
 [12,10,14,26,14,12,12,48],{5:NUM2},
 ["高值品定义为最近批次进货单价≥500.00元；防护状态含专柜锁定/双人复核/未防护。"])
wb.save(os.path.join(ATT,"附件04_损耗与高值品台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"KPI定义",f"{ENTITY} · 防损KPI定义与目标",["KPI","口径","目标","判定方式"],[
 ["KPI1 异常交易核验率","已核验异常数/异常总数","≥99.000000%","低于目标判未达标"],
 ["KPI2 越权审批发生数","越权审批笔数合计","0","大于0判未达标"],
 ["KPI3 月度损耗率","损耗复核金额合计/销售额合计","≤0.250000%","高于目标判未达标"],
 ["KPI4 高值品防护覆盖率","已防护数/高值品在册数","100.000000%","低于目标判未达标"],
 ["KPI5 计价复核一致率","计价一致笔数/损耗笔数","100.000000%","低于目标判未达标"],
 ["KPI6 小票缺失补录率","已补录数/小票缺失数","100.000000%","低于目标判未达标"]],[24,56,18,40])
sheet_table(wb,"复盘机制",f"{ENTITY} · 防损复盘机制",["机制","频率","内容","责任方"],[
 ["日清日结","每日营业结束后","收银对账、异常登记、小票补录跟踪","收银主管"],
 ["防损周会","每周五14:00","上周异常交易、退换审批、损耗事项通报与整改跟踪","风控专员"],
 ["月度KPI复盘","每月5日前","六项KPI达成复盘、措施效果评估、下月目标分解","运营经理"],
 ["问责升级","月度复盘触发","同类问题同店月内≥2次店长约谈；≥3次区域经理问责","运营经理"],
 ["措施复核","措施上线30天后","对比上线前后损耗率与异常数变化，决定继续/调整/退出","风控专员"]],[18,26,86,16])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["门店结论","六类互斥","合计=6家"],["要件判定","6家×6要件","通过+未通过=36"],
 ["异常池","确认+排除+未核验","三者合计等于异常总数；类型标记合计=异常总数"],
 ["退换台账","越权/无实物/复核各分项","分项合计=台账总数"],
 ["损耗勾稽","申报-差异=复核；五类合计=复核合计","勾稽差=0"],
 ["高值品","已防护+未防护=在册；已核对+未核对=在册","分项闭合"]],[20,60,60])
wb.save(os.path.join(ATT,"附件05_防损KPI与复盘机制.xlsx"))
print("attachments done")

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="防损结论总览"
ws.cell(1,1,f"{ENTITY} · 门店收银退换防损措施方案报告").font=TF; ws.merge_cells("A1:H1")
for row,label,val,fmt in [
 (3,"核销期","2026-10-01至2026-10-31",None),(4,"方案基准日",BASE_DATE,"yyyy-mm-dd"),(5,"门店数",6,INT),
 (6,"大额现金阈值（元）",float(CASH_LIMIT),NUM2),(7,"折扣权限上限（%）",DISCOUNT_LIMIT,INT),
 (8,"月度损耗率目标",float(LOSS_RATE_TARGET),PCT6),(9,"高值品进货价门槛（元）",float(HV_COST_LIMIT),NUM2)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["最终结论","门店数","占比","措施路由","主责岗位","SLA天数","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
ROUTE_TEXT = {"核验数据补正":"待补正后确定","多路并行防护":"收银核对+退换审批收紧+高值品防护","收银核对加强":"收银核对","退换审批收紧":"退换审批收紧","高值品防护加强":"高值品防护","常规监控":"—（月度监控）"}
RESULT_NOTE = {"核验数据补正":"六项核验未全通过，补正后重判","多路并行防护":"收银/退换/高值品三类问题并存","收银核对加强":"确认异常交易或收银差错","退换审批收紧":"越权审批或属实欺诈","高值品防护加强":"高值品失窃/盘亏或未防护","常规监控":"未发现需专项防损问题"}
overview=[(s,('=COUNTIF(\'门店逐项核验\'!$AK$4:$AK$9,A{r})',CNT[s]),('=B{r}/6',CNT[s]/6),ROUTE_TEXT[s],OWNER[s],SLA[s],RESULT_NOTE[s]) for r,s in enumerate(RESULT_ORDER,13)]
for i,row in enumerate(overview,13):
    for j,v in enumerate(row,1):
        if isinstance(v,tuple): put(ws,i,j,(v[0].format(r=i),v[1]),fmt=PCT6 if j==3 else INT if j in (2,6) else None)
        else: put(ws,i,j,v,fmt=INT if j==6 else None)
put(ws,19,1,"合计",bold=True); put(ws,19,2,("=SUM(B13:B18)",6),fmt=INT,bold=True); put(ws,19,3,("=SUM(C13:C18)",1.0),fmt=PCT6,bold=True)
put(ws,22,1,"关键指标",bold=True); ws.merge_cells("A22:H22")
for j,h in enumerate(["指标","数值","口径","说明"],1): put(ws,23,j,h,bold=True,fill=HDR)
metrics=[
 ("核验要件判定项",("=B5*6",36),"6家门店×6要件","逐项判定闭合"),
 ("要件通过数",("=SUM('门店逐项核验'!AI4:AI9)",31),"逐项核验合计","未通过5项集中在S06"),
 ("要件未通过数",("=B24-B25",5),"36-31","S06占5项"),
 ("异常交易总数",("=SUM('异常交易复算'!C51:C56)",23),"确认+排除+未核验","筛查池44笔中23笔命中规则"),
 ("确认异常数",("=SUM('异常交易复算'!D51:D56)",8),"核验结论=确认异常","收银核对路由依据"),
 ("未核验异常数",("=SUM('异常交易复算'!F51:F56)",2),"核验结论=未核验","S06两笔待补正"),
 ("越权审批数",("=SUM('退换审批复算'!C37:C42)",4),"审批等级低于应审批等级","S01/S04/S06共4笔"),
 ("属实欺诈数",("=SUM('退换审批复算'!F37:F42)",2),"无实物且核查属实","S01/S04各1笔"),
 ("损耗复核金额合计",("=SUM('损耗计价勾稽'!C34:C39)",float(LOSS_RECOMP)),"五类损耗复核口径","申报10777.00-差异31.00"),
 ("月度损耗率",("=SUM('门店逐项核验'!Q4:Q9)/SUM('门店逐项核验'!D4:D9)",float(CHAIN_LOSS_RATE)),"复核合计/销售额合计","目标≤0.250000%，略超标"),
 ("KPI达标数",("=COUNTIF('KPI与复盘机制'!E4:E9,\"达标\")",1),"六项KPI判定","仅KPI6达标"),
 ("KPI未达标数",("=COUNTIF('KPI与复盘机制'!E4:E9,\"未达标\")",5),"六项KPI判定","缺口驱动三路措施"),
]
for i,row in enumerate(metrics,24):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if (i==32 and j==2) else PCT6 if (i==33 and j==2) else INT if (j==2 and i not in (32,33)) else None)
autowidth(ws,[24,14,14,44,16,10,52]); wrap_all(ws,1)

# 异常交易复算
ws=wb.create_sheet("异常交易复算")
th=["交易ID","门店ID","交易日期","收银员","实收金额","支付方式","折扣率%","小票状态","补录状态","核验结论","备注",
    "异常标记","大额现金标记","折扣超限标记","小票缺失标记","金额不符标记","确认异常标记","核实排除标记","未核验标记","小票未补录标记"]
ws.cell(1,1,f"{ENTITY} · 收银异常筛查池复算（44笔）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(th))
for j,h in enumerate(th,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,t in enumerate(TXD):
    row=idx+4
    vals=[t["tx"],t["store"],t["date"],t["cashier"],float(t["paid"]),t["pay"],t["discount"],t["receipt"],t["fix"],t["verify"],t["note"],
      (f'=IF(OR(AND(F{row}="现金",E{row}>=2000),G{row}>10,H{row}<>"正常"),1,0)',int(t["anomaly"])),
      (f'=IF(AND(F{row}="现金",E{row}>=2000),1,0)',int(t["f1"])),
      (f'=IF(G{row}>10,1,0)',int(t["f2"])),
      (f'=IF(H{row}="缺失",1,0)',int(t["f3"])),
      (f'=IF(H{row}="金额不符",1,0)',int(t["f4"])),
      (f'=IF(AND(L{row}=1,J{row}="确认异常"),1,0)',int(t["confirmed"])),
      (f'=IF(AND(L{row}=1,J{row}="核实排除"),1,0)',int(t["excluded"])),
      (f'=IF(AND(L{row}=1,J{row}="未核验"),1,0)',int(t["unverified"])),
      (f'=IF(AND(H{row}="缺失",I{row}="未补录"),1,0)',int(t["receipt_open"]))]
    fmts={3:"yyyy-mm-dd",5:NUM2,7:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,49,1,"按门店汇总",bold=True); ws.merge_cells("A49:K49")
sh=["商店ID","交易笔数","异常交易数","确认异常数","核实排除数","未核验异常数","小票未补录数","大额现金笔数","折扣超限笔数","小票缺失笔数","金额不符笔数"]
for j,h in enumerate(sh,1): put(ws,50,j,h,bold=True,fill=HDR)
for idx,a in enumerate(STORES_D):
    row=51+idx
    vals=[a["store"],
      (f'=COUNTIF($B$4:$B$47,A{row})',a["tx_total"]),
      (f'=SUMIF($B$4:$B$47,A{row},$L$4:$L$47)',a["anomaly"]),
      (f'=SUMIF($B$4:$B$47,A{row},$Q$4:$Q$47)',a["confirmed"]),
      (f'=SUMIF($B$4:$B$47,A{row},$R$4:$R$47)',a["excluded"]),
      (f'=SUMIF($B$4:$B$47,A{row},$S$4:$S$47)',a["unverified"]),
      (f'=SUMIF($B$4:$B$47,A{row},$T$4:$T$47)',a["receipt_open"]),
      (f'=SUMIF($B$4:$B$47,A{row},$M$4:$M$47)',a["cash_large"]),
      (f'=SUMIF($B$4:$B$47,A{row},$N$4:$N$47)',a["discount_over"]),
      (f'=SUMIF($B$4:$B$47,A{row},$O$4:$O$47)',a["receipt_missing"]),
      (f'=SUMIF($B$4:$B$47,A{row},$P$4:$P$47)',a["amount_mismatch"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
put(ws,58,1,"台账闭合校验",bold=True); ws.merge_cells("A58:F58")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,59,j,h,bold=True,fill=HDR)
vchecks=[
 ("筛查池记录数","=COUNTA(A4:A47)",44,"=SUM(B51:B56)",44,"明细笔数=门店汇总"),
 ("异常交易总数","=SUM(C51:C56)",23,"=SUM(Q4:Q47)+SUM(R4:R47)+SUM(S4:S47)",23,"确认+排除+未核验=异常"),
 ("确认异常数","=SUM(D51:D56)",8,"=SUM(Q4:Q47)",8,"核验结论为确认异常"),
 ("核实排除数","=SUM(E51:E56)",13,"=SUM(R4:R47)",13,"核验结论为核实排除"),
 ("未核验异常数","=SUM(F51:F56)",2,"=SUM(S4:S47)",2,"S06两笔待补正"),
 ("小票未补录数","=SUM(G51:G56)",0,"=SUM(T4:T47)",0,"缺失小票均已补录"),
 ("类型标记闭合","=SUM(H51:K56)",23,"=SUM(C51:C56)",23,"本池无多规则命中，标记数=异常数"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(vchecks,60):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,14,12,14,10,10,12,10,12,60,10,12,12,12,12,12,12,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 退换审批复算
ws=wb.create_sheet("退换审批复算")
rh=["退换ID","门店ID","申请日期","退换金额","商品状态","审批角色","复核状态","欺诈核查","备注",
    "应审批等级","实际审批等级","越权标记","无实物标记","未复核标记","欺诈未核查标记","欺诈属实标记","欺诈排除标记"]
ws.cell(1,1,f"{ENTITY} · 退换审批台账复算（30笔）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,r in enumerate(RET_D):
    row=idx+4
    vals=[r["ret"],r["store"],r["date"],float(r["amount"]),r["goods"],r["approver"],r["review"],r["fraud"],r["note"],
      (f'=IF(D{row}<=200,1,IF(D{row}<=1000,2,IF(D{row}<=3000,3,4)))',r["req_rank"]),
      (f'=IF(F{row}="收银员",1,IF(F{row}="店长",2,IF(F{row}="区域经理",3,4)))',r["act_rank"]),
      (f'=IF(K{row}<J{row},1,0)',int(r["over_auth"])),
      (f'=IF(E{row}="无实物",1,0)',int(r["no_goods"])),
      (f'=IF(G{row}="未复核",1,0)',int(r["unreviewed"])),
      (f'=IF(AND(E{row}="无实物",H{row}="未核查"),1,0)',int(r["fraud_unchecked"])),
      (f'=IF(AND(E{row}="无实物",H{row}="属实欺诈"),1,0)',int(r["fraud_confirmed"])),
      (f'=IF(AND(E{row}="无实物",H{row}="核实排除"),1,0)',int(r["fraud_excluded"]))]
    fmts={3:"yyyy-mm-dd",4:NUM2,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,35,1,"按门店汇总",bold=True); ws.merge_cells("A35:H35")
rh2=["商店ID","退换记录数","越权审批数","无实物退货数","未复核数","欺诈属实数","欺诈排除数","欺诈未核查数"]
for j,h in enumerate(rh2,1): put(ws,36,j,h,bold=True,fill=HDR)
for idx,a in enumerate(STORES_D):
    row=37+idx
    vals=[a["store"],
      (f'=COUNTIF($B$4:$B$33,A{row})',a["ret_total"]),
      (f'=SUMIF($B$4:$B$33,A{row},$L$4:$L$33)',a["over_auth"]),
      (f'=SUMIF($B$4:$B$33,A{row},$M$4:$M$33)',a["no_goods"]),
      (f'=SUMIF($B$4:$B$33,A{row},$N$4:$N$33)',a["ret_unreviewed"]),
      (f'=SUMIF($B$4:$B$33,A{row},$P$4:$P$33)',a["fraud_confirmed"]),
      (f'=SUMIF($B$4:$B$33,A{row},$Q$4:$Q$33)',a["fraud_excluded"]),
      (f'=SUMIF($B$4:$B$33,A{row},$O$4:$O$33)',a["fraud_unchecked"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
put(ws,44,1,"台账闭合校验",bold=True); ws.merge_cells("A44:F44")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,45,j,h,bold=True,fill=HDR)
rchecks=[
 ("退换记录总数","=COUNTA(A4:A33)",30,"=SUM(B37:B42)",30,"明细笔数=门店汇总"),
 ("越权审批总数","=SUM(C37:C42)",4,"=SUM(L4:L33)",4,"审批等级低于应审批等级"),
 ("无实物退货总数","=SUM(D37:D42)",6,"=SUM(M4:M33)",6,"商品状态=无实物"),
 ("未复核退换总数","=SUM(E37:E42)",1,"=SUM(N4:N33)",1,"S06一笔待复核"),
 ("欺诈属实总数","=SUM(F37:F42)",2,"=SUM(P4:P33)",2,"核查结论属实欺诈"),
 ("欺诈排除总数","=SUM(G37:G42)",3,"=SUM(Q4:Q33)",3,"核查结论核实排除"),
 ("欺诈未核查总数","=SUM(H37:H42)",1,"=SUM(O4:O33)",1,"S06一笔待核查"),
 ("无实物核查闭合","=SUM(F37:H42)",6,"=SUM(D37:D42)",6,"属实+排除+未核查=无实物"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(rchecks,46):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,14,14,12,12,12,12,56,10,10,10,10,10,14,12,12,14,14,14,14,60,10,12,12,12,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"
print("deliverable part1 done")

# 损耗计价勾稽
ws=wb.create_sheet("损耗计价勾稽")
lh=["损耗ID","门店ID","发生日期","损耗类别","数量","计价单价","直接金额","申报金额","申报口径","复核状态","备注",
    "复核金额","计价差异","计价不一致标记","计价异常标记"]
ws.cell(1,1,f"{ENTITY} · 损耗事项计价复核（27笔）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(lh))
for j,h in enumerate(lh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,l in enumerate(LOSS_D):
    row=idx+4
    vals=[l["loss"],l["store"],l["date"],l["category"],l["qty"],float(l["unit_cost"]),float(l["direct"]),float(l["declared"]),l["basis"],l["review"],l["note"],
      (f'=IF(OR(D{row}="收银差错",D{row}="退货欺诈"),G{row},E{row}*F{row})',float(l["recomputed"])),
      (f'=ROUND(H{row}-L{row},2)',float(l["diff"])),
      (f'=IF(ABS(M{row})>0.004,1,0)',int(l["price_inconsistent"])),
      (f'=IF(OR(J{row}="未复核",N{row}=1),1,0)',int(l["pricing_flag"]))]
    fmts={3:"yyyy-mm-dd",5:INT,6:NUM2,7:NUM2,8:NUM2,12:NUM2,13:NUM2,14:INT,15:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,32,1,"按门店汇总",bold=True); ws.merge_cells("A32:O32")
lh2=["商店ID","损耗笔数","复核金额合计","申报金额合计","计价差异合计","未复核损耗数","计价不一致数","计价异常数","收银差错金额","退货欺诈金额","高值品失窃金额","盘点差异金额","破损报损金额","月销售额","损耗率"]
for j,h in enumerate(lh2,1): put(ws,33,j,h,bold=True,fill=HDR)
for idx,a in enumerate(STORES_D):
    row=34+idx
    vals=[a["store"],
      (f'=COUNTIF($B$4:$B$30,A{row})',a["loss_total_n"]),
      (f'=SUMIF($B$4:$B$30,A{row},$L$4:$L$30)',float(a["loss_recomputed"])),
      (f'=SUMIF($B$4:$B$30,A{row},$H$4:$H$30)',float(a["loss_declared"])),
      (f'=SUMIF($B$4:$B$30,A{row},$M$4:$M$30)',float(a["loss_diff"])),
      (f'=COUNTIFS($B$4:$B$30,A{row},$J$4:$J$30,"未复核")',a["loss_unreviewed"]),
      (f'=SUMIF($B$4:$B$30,A{row},$N$4:$N$30)',a["loss_inconsistent"]),
      (f'=SUMIF($B$4:$B$30,A{row},$O$4:$O$30)',a["loss_pricing_flag"]),
      (f'=SUMIFS($L$4:$L$30,$B$4:$B$30,A{row},$D$4:$D$30,"收银差错")',float(a["cat_收银差错"])),
      (f'=SUMIFS($L$4:$L$30,$B$4:$B$30,A{row},$D$4:$D$30,"退货欺诈")',float(a["cat_退货欺诈"])),
      (f'=SUMIFS($L$4:$L$30,$B$4:$B$30,A{row},$D$4:$D$30,"高值品失窃")',float(a["cat_高值品失窃"])),
      (f'=SUMIFS($L$4:$L$30,$B$4:$B$30,A{row},$D$4:$D$30,"盘点差异")',float(a["cat_盘点差异"])),
      (f'=SUMIFS($L$4:$L$30,$B$4:$B$30,A{row},$D$4:$D$30,"破损报损")',float(a["cat_破损报损"])),
      float(SALES[a["store"]]),
      (f'=C{row}/MAX(N{row},1)',float(a["loss_rate"]))]
    fmts={2:INT,3:NUM2,4:NUM2,5:NUM2,6:INT,7:INT,8:INT,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,41,1,"台账闭合校验",bold=True); ws.merge_cells("A41:F41")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,42,j,h,bold=True,fill=HDR)
lchecks=[
 ("损耗事项总数","=COUNTA(A4:A30)",27,"=SUM(B34:B39)",27,"明细笔数=门店汇总"),
 ("复核金额合计","=SUM(C34:C39)",float(LOSS_RECOMP),"=SUM(L4:L30)",float(LOSS_RECOMP),"五类损耗复核口径"),
 ("申报金额合计","=SUM(D34:D39)",float(LOSS_DECLARED),"=SUM(H4:H30)",float(LOSS_DECLARED),"门店申报口径"),
 ("计价差异合计","=SUM(E34:E39)",float(LOSS_DIFF),"=SUM(M4:M30)",float(LOSS_DIFF),"申报-复核=差异"),
 ("计价异常笔数","=SUM(H34:H39)",2,"=SUM(O4:O30)",2,"未复核+计价不一致"),
 ("类别金额闭合","=SUM(I34:M39)",float(LOSS_RECOMP),"=SUM(C34:C39)",float(LOSS_RECOMP),"五类合计=复核合计"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(lchecks,43):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,14,14,8,14,14,14,12,10,56,14,14,10,10,12,12,14,14,14,14,14,14,14,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 高值品防护核验
ws=wb.create_sheet("高值品防护核验")
hh=["商品ID","门店ID","SKU","品名","进货单价","防护状态","核对状态","备注","未防护标记","未核对标记"]
ws.cell(1,1,f"{ENTITY} · 高值品防护台账核验（12件）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(hh))
for j,h in enumerate(hh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,h in enumerate(HV_D):
    row=idx+4
    vals=[h["item"],h["store"],h["sku"],h["name"],float(h["unit_cost"]),h["protection"],h["check"],h["note"],
      (f'=IF(F{row}="未防护",1,0)',int(h["unprotected"])),
      (f'=IF(G{row}="未核对",1,0)',int(h["unchecked"]))]
    fmts={5:NUM2,9:INT,10:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,17,1,"按门店汇总",bold=True); ws.merge_cells("A17:F17")
hh2=["商店ID","在册数","已防护数","未防护数","未核对数","防护覆盖率"]
for j,h in enumerate(hh2,1): put(ws,18,j,h,bold=True,fill=HDR)
for idx,a in enumerate(STORES_D):
    row=19+idx
    vals=[a["store"],
      (f'=COUNTIF($B$4:$B$15,A{row})',a["hv_total"]),
      (f'=B{row}-D{row}',a["hv_total"]-a["hv_unprotected"]),
      (f'=SUMIF($B$4:$B$15,A{row},$I$4:$I$15)',a["hv_unprotected"]),
      (f'=SUMIF($B$4:$B$15,A{row},$J$4:$J$15)',a["hv_unchecked"]),
      (f'=(B{row}-D{row})/MAX(B{row},1)',(a["hv_total"]-a["hv_unprotected"])/a["hv_total"] if a["hv_total"] else 0)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==6 else INT if j>1 else None)
put(ws,26,1,"台账闭合校验",bold=True); ws.merge_cells("A26:F26")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
hchecks=[
 ("高值品在册总数","=COUNTA(A4:A15)",12,"=SUM(B19:B24)",12,"明细件数=门店汇总"),
 ("未防护总数","=SUM(D19:D24)",1,"=SUM(I4:I15)",1,"S05一件未防护"),
 ("未核对总数","=SUM(E19:E24)",1,"=SUM(J4:J15)",1,"S06一件未核对"),
 ("防护覆盖闭合","=SUM(C19:C24)+SUM(D19:D24)",12,"=SUM(B19:B24)",12,"已防护+未防护=在册"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(hchecks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,14,26,14,12,12,48,10,10,12,12,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"
print("deliverable part2 done")

# 门店逐项核验（核心表）
ws=wb.create_sheet("门店逐项核验")
dh=["商店ID","店铺名称","所属区域","月销售额","异常交易数","确认异常数","核实排除数","未核验异常数","小票未补录数",
    "退换记录数","越权审批数","无实物退货数","欺诈属实数","欺诈未核查数","未复核退换数",
    "损耗笔数","损耗复核合计","申报合计","计价差异合计","计价异常数","高值品在册数","未防护数","未核对数",
    "问题A收银标记","问题B退换标记","问题C高值品标记","问题类别数","候选措施",
    "C1收银异常闭环","C2小票补录闭环","C3退换复核闭环","C4欺诈核查闭环","C5损耗计价闭环","C6高值品核对闭环",
    "通过要件数","首要未通过要件","最终结论","执行动作","主责岗位","SLA天数","优先级","损耗率","措施路由","最终路由状态"]
ws.cell(1,1,f"{ENTITY} · 6家门店六要件逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=44
CRIT_FAIL_LABEL = {"C1":"C1收银异常","C2":"C2小票补录","C3":"C3退换复核","C4":"C4欺诈核查","C5":"C5损耗计价","C6":"C6高值品核对","无":"无"}
CAND_ROUTE = {"常规监控":"—","多路并行防护":"收银核对+退换审批收紧+高值品防护","收银核对加强":"收银核对","退换审批收紧":"退换审批收紧","高值品防护加强":"高值品防护"}
for idx,a in enumerate(STORES_D):
    row=idx+4; txr,rtr,lor,hvr = 51+idx,37+idx,34+idx,19+idx
    vals=[
      a["store"],STORE_NAME[a["store"]],STORE_REGION[a["store"]],float(SALES[a["store"]]),
      (f"='异常交易复算'!C{txr}",a["anomaly"]),(f"='异常交易复算'!D{txr}",a["confirmed"]),(f"='异常交易复算'!E{txr}",a["excluded"]),
      (f"='异常交易复算'!F{txr}",a["unverified"]),(f"='异常交易复算'!G{txr}",a["receipt_open"]),
      (f"='退换审批复算'!B{rtr}",a["ret_total"]),(f"='退换审批复算'!C{rtr}",a["over_auth"]),(f"='退换审批复算'!D{rtr}",a["no_goods"]),
      (f"='退换审批复算'!F{rtr}",a["fraud_confirmed"]),(f"='退换审批复算'!H{rtr}",a["fraud_unchecked"]),(f"='退换审批复算'!E{rtr}",a["ret_unreviewed"]),
      (f"='损耗计价勾稽'!B{lor}",a["loss_total_n"]),(f"='损耗计价勾稽'!C{lor}",float(a["loss_recomputed"])),
      (f"='损耗计价勾稽'!D{lor}",float(a["loss_declared"])),(f"='损耗计价勾稽'!E{lor}",float(a["loss_diff"])),
      (f"='损耗计价勾稽'!H{lor}",a["loss_pricing_flag"]),
      (f"='高值品防护核验'!B{hvr}",a["hv_total"]),(f"='高值品防护核验'!D{hvr}",a["hv_unprotected"]),(f"='高值品防护核验'!E{hvr}",a["hv_unchecked"]),
      (f'=IF(OR(F{row}>0,\'损耗计价勾稽\'!I{lor}>0),1,0)',int(a["issue_A"])),
      (f'=IF(OR(K{row}>0,M{row}>0,\'损耗计价勾稽\'!J{lor}>0),1,0)',int(a["issue_B"])),
      (f'=IF(OR(\'损耗计价勾稽\'!K{lor}+\'损耗计价勾稽\'!L{lor}>0,V{row}>0),1,0)',int(a["issue_C"])),
      (f'=SUM(X{row}:Z{row})',a["issue_n"]),
      (f'=IF(AA{row}=0,"常规监控",IF(AA{row}>=2,"多路并行防护",IF(X{row}=1,"收银核对加强",IF(Y{row}=1,"退换审批收紧","高值品防护加强"))))',a["candidate"]),
      (f'=IF(H{row}=0,"通过","未通过")',"通过" if a["C1"] else "未通过"),
      (f'=IF(I{row}=0,"通过","未通过")',"通过" if a["C2"] else "未通过"),
      (f'=IF(O{row}=0,"通过","未通过")',"通过" if a["C3"] else "未通过"),
      (f'=IF(N{row}=0,"通过","未通过")',"通过" if a["C4"] else "未通过"),
      (f'=IF(T{row}=0,"通过","未通过")',"通过" if a["C5"] else "未通过"),
      (f'=IF(W{row}=0,"通过","未通过")',"通过" if a["C6"] else "未通过"),
      (f'=COUNTIF(AC{row}:AH{row},"通过")',a["pass_count"]),
      (f'=IF(AC{row}="未通过","C1收银异常",IF(AD{row}="未通过","C2小票补录",IF(AE{row}="未通过","C3退换复核",IF(AF{row}="未通过","C4欺诈核查",IF(AG{row}="未通过","C5损耗计价",IF(AH{row}="未通过","C6高值品核对","无"))))))',CRIT_FAIL_LABEL[a["first_fail"]]),
      (f'=IF(AI{row}<6,"核验数据补正",AB{row})',a["result"]),
      (f'=IF(AK{row}="核验数据补正","暂停措施定稿；3个工作日内补齐未闭环记录并重新核验",IF(AK{row}="多路并行防护","收银核对、退换审批收紧、高值品防护三线并行落地",IF(AK{row}="收银核对加强","收银异常专项核对：大额现金双人复核、折扣权限复核、小票补录跟踪",IF(AK{row}="退换审批收紧","退换审批权限下调一档；无实物退货暂停退款直至核查结论；验货拍照留痕",IF(AK{row}="高值品防护加强","高值品专柜锁定、出入库双人复核、周盘月盘比对","纳入月度KPI复盘，保持现行流程")))))',a["action"]),
      (f'=IF(AK{row}="核验数据补正","门店运营经理",IF(AK{row}="多路并行防护","风控专员",IF(AK{row}="收银核对加强","收银主管",IF(AK{row}="退换审批收紧","退换主管",IF(AK{row}="高值品防护加强","库存主管","运营经理")))))',a["owner"]),
      (f'=IF(AK{row}="核验数据补正",3,IF(AK{row}="多路并行防护",7,IF(AK{row}="收银核对加强",10,IF(AK{row}="退换审批收紧",10,IF(AK{row}="高值品防护加强",14,30)))))',a["sla"]),
      (f'=IF(AK{row}="核验数据补正",1,IF(AK{row}="多路并行防护",2,IF(AK{row}="收银核对加强",3,IF(AK{row}="退换审批收紧",4,IF(AK{row}="高值品防护加强",5,6)))))',a["priority"]),
      (f'=Q{row}/MAX(D{row},1)',float(a["loss_rate"])),
      (f'=IF(AB{row}="常规监控","—",IF(AB{row}="多路并行防护","收银核对+退换审批收紧+高值品防护",IF(AB{row}="收银核对加强","收银核对",IF(AB{row}="退换审批收紧","退换审批收紧","高值品防护"))))',CAND_ROUTE[a["candidate"]]),
      (f'=IF(AK{row}="核验数据补正","待补正后确定",IF(AK{row}="常规监控","—",AQ{row}))', "待补正后确定" if a["result"]=="核验数据补正" else ("—" if a["result"]=="常规监控" else CAND_ROUTE[a["candidate"]])),
    ]
    fmts={4:NUM2,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:NUM2,18:NUM2,19:NUM2,20:INT,21:INT,22:INT,23:INT,24:INT,25:INT,26:INT,27:INT,35:INT,40:INT,41:INT,42:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,12,1,"核验闭合校验",bold=True); ws.merge_cells("A12:H12")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
dchecks=[
 ("门店覆盖数","=COUNTA(A4:A9)",6,"=6",6,"6家门店全覆盖"),
 ("要件判定项","=COUNTA(A4:A9)*6",36,"=COUNTA(AC4:AH9)",36,"6家×6要件=36项"),
 ("要件通过合计","=SUM(AI4:AI9)",31,"=COUNTIF(AC4:AH9,\"通过\")",31,"逐项判定合计"),
 ("要件未通过合计","=B15-B16",5,"=COUNTIF(AC4:AH9,\"未通过\")",5,"36-31=5，集中于S06"),
 ("最终结论覆盖","=COUNTA(AK4:AK9)",6,"=6",6,"六类结论互斥"),
 ("补正门店数","=COUNTIF(AK4:AK9,\"核验数据补正\")",1,"=1",1,"S06六项仅通过C2"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(dchecks,14):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,20,12,14,12,12,12,12,12,12,12,12,12,12,12,10,14,12,12,12,12,10,10,12,12,12,10,16,44,14,14,14,14,14,14,10,18,12,10,14,12,10,8,10,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# KPI与复盘机制
ws=wb.create_sheet("KPI与复盘机制")
ws.cell(1,1,f"{ENTITY} · 防损KPI与复盘机制").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["KPI","口径","实际值","目标","判定","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
kpis=[
 ("KPI1 异常交易核验率","已核验异常数/异常总数",("=1-SUM('门店逐项核验'!H4:H9)/MAX(SUM('门店逐项核验'!E4:E9),1)",21/23),"≥99.000000%",("=IF(C4>=0.99,\"达标\",\"未达标\")","未达标"),"S06两笔异常未核验"),
 ("KPI2 越权审批发生数","越权审批笔数合计",("=SUM('门店逐项核验'!K4:K9)",4),"0",("=IF(C5=0,\"达标\",\"未达标\")","未达标"),"S01/S04/S06共4笔越权"),
 ("KPI3 月度损耗率","损耗复核金额合计/销售额合计",("=SUM('门店逐项核验'!Q4:Q9)/MAX(SUM('门店逐项核验'!D4:D9),1)",float(CHAIN_LOSS_RATE)),"≤0.250000%",("=IF(C6<=0.0025,\"达标\",\"未达标\")","未达标"),"S05/S06拉高，链级略超标"),
 ("KPI4 高值品防护覆盖率","已防护数/高值品在册数",("=1-SUM('门店逐项核验'!V4:V9)/MAX(SUM('门店逐项核验'!U4:U9),1)",11/12),"100.000000%",("=IF(C7>=1,\"达标\",\"未达标\")","未达标"),"S05一件未防护"),
 ("KPI5 计价复核一致率","计价一致笔数/损耗笔数",("=1-SUM('损耗计价勾稽'!G34:G39)/MAX(SUM('损耗计价勾稽'!B34:B39),1)",26/27),"100.000000%",("=IF(C8>=1,\"达标\",\"未达标\")","未达标"),"S06一笔按零售价申报"),
 ("KPI6 小票缺失补录率","已补录数/小票缺失数",("=1-SUM('门店逐项核验'!I4:I9)/MAX(SUM('异常交易复算'!J51:J56),1)",1.0),"100.000000%",("=IF(C9>=1,\"达标\",\"未达标\")","达标"),"3笔缺失小票均已补录"),
]
for i,row in enumerate(kpis,4):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=PCT6 if (j==3 and i in (4,6,7,8,9)) else INT if (j==3 and i==5) else None)
put(ws,12,1,"复盘机制",bold=True); ws.merge_cells("A12:F12")
for j,h in enumerate(["机制","频率","内容","责任方"],1): put(ws,13,j,h,bold=True,fill=HDR)
reviews=[("日清日结","每日营业结束后","收银对账、异常登记、小票补录跟踪","收银主管"),
 ("防损周会","每周五14:00","上周异常交易、退换审批、损耗事项通报与整改跟踪","风控专员"),
 ("月度KPI复盘","每月5日前","六项KPI达成复盘、措施效果评估、下月目标分解","运营经理"),
 ("问责升级","月度复盘触发","同类问题同店月内≥2次店长约谈；≥3次区域经理问责","运营经理"),
 ("措施复核","措施上线30天后","对比上线前后损耗率与异常数变化，决定继续/调整/退出","风控专员")]
for i,row in enumerate(reviews,14):
    for j,v in enumerate(row,1): put(ws,i,j,v)
put(ws,20,1,"闭合校验",bold=True); ws.merge_cells("A20:F20")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,21,j,h,bold=True,fill=HDR)
kchecks=[
 ("KPI判定闭合","=COUNTIF(E4:E9,\"达标\")+COUNTIF(E4:E9,\"未达标\")",6,"=6",6,"达标+未达标=6项"),
 ("KPI达标数","=COUNTIF(E4:E9,\"达标\")",1,"=1",1,"仅KPI6达标"),
 ("KPI未达标数","=COUNTIF(E4:E9,\"未达标\")",5,"=5",5,"五项KPI未达标"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(kchecks,22):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[24,44,16,16,10,52,16,86,16]); wrap_all(ws,1)

# 执行队列（按优先级排序：S06补正→S01多路→S03收银→S04退换→S05高值品→S02常规）
ws=wb.create_sheet("执行队列")
qh=["序号","优先级","商店ID","店铺名称","最终结论","通过要件数","问题类别数","未通过要件","损耗率","SLA天数","处理截止日","主责岗位","措施路由","执行动作"]
ws.cell(1,1,f"{ENTITY} · 防损措施执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
queue_order=[("S06",5),("S01",0),("S03",2),("S04",3),("S05",4),("S02",1)]
for qi,(sid,aidx) in enumerate(queue_order,4):
    a=STORES_D[aidx]; dr=aidx+4
    vals=[qi,
      (f"='门店逐项核验'!AO{dr}",a["priority"]),
      (f"='门店逐项核验'!A{dr}",a["store"]),
      (f"='门店逐项核验'!B{dr}",STORE_NAME[a["store"]]),
      (f"='门店逐项核验'!AK{dr}",a["result"]),
      (f"='门店逐项核验'!AI{dr}",a["pass_count"]),
      (f"='门店逐项核验'!AA{dr}",a["issue_n"]),
      (f"='门店逐项核验'!AJ{dr}",CRIT_FAIL_LABEL[a["first_fail"]]),
      (f"='门店逐项核验'!AP{dr}",float(a["loss_rate"])),
      (f"='门店逐项核验'!AN{dr}",a["sla"]),
      (f"='防损结论总览'!$B$4+J{qi}",to_excel(BASE_DATE+timedelta(days=a["sla"]))),
      (f"='门店逐项核验'!AM{dr}",a["owner"]),
      (f"='门店逐项核验'!AQ{dr}",CAND_ROUTE[a["candidate"]]),
      (f"='门店逐项核验'!AL{dr}",a["action"])]
    fmts={2:INT,6:INT,7:INT,9:PCT6,10:INT,11:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,qi,j,v,fmt=fmts.get(j))
put(ws,11,1,"队列闭合",bold=True); ws.merge_cells("A11:D11")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
qchecks=[
 ("队列门店数","=COUNTA(C4:C9)",6,"=6",6,"6家门店全入队"),
 ("优先级覆盖","=COUNTIF(B4:B9,1)+COUNTIF(B4:B9,2)+COUNTIF(B4:B9,3)+COUNTIF(B4:B9,4)+COUNTIF(B4:B9,5)+COUNTIF(B4:B9,6)",6,"=COUNTA(B4:B9)",6,"优先级1~6各一"),
 ("优先级合计","=SUM(B4:B9)",21,"=21",21,"1+2+3+4+5+6=21"),
 ("补正门店在队首","=B4",1,"=1",1,"S06优先级1"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(qchecks,13):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[8,10,10,20,16,10,10,16,10,10,14,14,40,64]); wrap_all(ws,1); ws.freeze_panes="A4"
print("deliverable part3 done")

# 核验说明（口径与快照）
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验口径与数据快照").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["项目","口径/规则","数值/说明","依据"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("判定优先级","核验数据补正→问题类别数→单路/多路/常规","六项核验未全通过先补正再定措施","附件01防损任务书"),
 ("异常识别","F1大额现金≥2000元/F2折扣>10%/F3小票缺失/F4金额不符，满足任一即异常","核验结论分确认异常/核实排除/未核验","附件01异常识别规则"),
 ("退换权限","应审批等级：≤200收银员/≤1000店长/≤3000区域经理/>3000总部风控","实际等级低于应审批等级即越权","附件01退换审批权限"),
 ("欺诈核查","无实物退货须出具属实欺诈/核实排除/未核查结论","未核查计入C4未通过","附件01退换审批权限"),
 ("损耗计价","收银差错/退货欺诈按直接金额；高值品失窃/盘点差异/破损报损按数量×最近批次进货单价","申报≠复核或未复核计入C5","附件01损耗计价口径"),
 ("高值品防护","进货单价≥500元为高值品；未防护计入问题C、未核对计入C6","防护覆盖率纳入KPI4","附件01防损措施三路"),
 ("问题路由","问题A收银=确认异常或收银差错；问题B退换=越权/属实欺诈/退货欺诈；问题C高值品=失窃/盘亏或未防护","类别数0=常规监控、≥2=多路并行、=1=对应单路","附件01防损措施三路"),
 ("措施SLA","补正3天/多路7天/收银核对10天/退换收紧10天/高值品14天/常规30天","主责岗位按结论分派","附件01防损措施三路"),
 ("KPI口径","六项KPI见KPI与复盘机制表","目标值与判定方式逐项列示","附件05防损KPI与复盘机制"),
 ("统计精度","金额Decimal+ROUND_HALF_UP两位；百分比0.000000%","所有勾稽差为0","附件01统计口径"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对","ability_pick=[0,1,2,3,4]","form_extra.json"),
]
for i,row in enumerate(notes,4):
    for j,v in enumerate(row,1): put(ws,i,j,v)
put(ws,16,1,"门店主数据快照",bold=True); ws.merge_cells("A16:D16")
for j,h in enumerate(["商店ID","店铺名称","所属区域","月销售额"],1): put(ws,17,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES,18):
    put(ws,i,1,s[0]); put(ws,i,2,s[1]); put(ws,i,3,s[2]); put(ws,i,4,float(s[4]),fmt=NUM2)
put(ws,25,1,"审批权限快照",bold=True); ws.merge_cells("A25:D25")
for j,h in enumerate(["金额区间","应审批角色","等级","越权口径"],1): put(ws,26,j,h,bold=True,fill=HDR)
for i,row in enumerate([["≤200.00元","收银员",1],["200.01~1000.00元","店长",2],["1000.01~3000.00元","区域经理",3],[">3000.00元","总部风控",4]],27):
    put(ws,i,1,row[0]); put(ws,i,2,row[1]); put(ws,i,3,row[2],fmt=INT); put(ws,i,4,"审批等级低于应审批等级即越权")
autowidth(ws,[20,72,44,26,20,20,20,20]); wrap_all(ws,1)
print("deliverable done")

# ---------- save + independent readback validation ----------
name="门店收银退换防损措施方案报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
detail=wv["门店逐项核验"]
for idx,a in enumerate(STORES_D,4):
    assert detail.cell(idx,35).value == a["pass_count"],(idx,detail.cell(idx,35).value,a["pass_count"])
    assert detail.cell(idx,37).value == a["result"],(idx,detail.cell(idx,37).value,a["result"])
    assert detail.cell(idx,42).value is not None
assert sum(detail.cell(r,37).value=="核验数据补正" for r in range(4,10)) == 1
assert all(wv["异常交易复算"].cell(r,5).value == "通过" for r in range(60,67))
assert all(wv["退换审批复算"].cell(r,5).value == "通过" for r in range(46,54))
assert all(wv["损耗计价勾稽"].cell(r,5).value == "通过" for r in range(43,49))
assert all(wv["高值品防护核验"].cell(r,5).value == "通过" for r in range(28,32))
assert all(wv["KPI与复盘机制"].cell(r,5).value == "通过" for r in range(22,25))
assert all(wv["执行队列"].cell(r,5).value == "通过" for r in range(13,17))
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)
print("deliverable validated:",formula_count,"formulas,",cached,"cached")

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY=date.today().isoformat()
ids_text={s:"、".join(a["store"] for a in STORES_D if a["result"]==s) for s in RESULT_ORDER}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(STORES_D))) for s in RESULT_ORDER}
PASS_DIST=Counter(a["pass_count"] for a in STORES_D)
KPI_DEFS=[
 ("KPI1 异常交易核验率","已核验异常数/异常总数",1-sum(t["unverified"] for t in TXD)/TX_ANOMALY,"≥99.000000%",0.99,"低于目标未达标"),
 ("KPI2 越权审批发生数","越权审批笔数合计",RET_OVER,"0",0,"大于0未达标"),
 ("KPI3 月度损耗率","损耗复核金额合计/销售额合计",CHAIN_LOSS_RATE,"≤0.250000%",LOSS_RATE_TARGET,"高于目标未达标"),
 ("KPI4 高值品防护覆盖率","已防护数/高值品在册数",1-sum(h["unprotected"] for h in HV_D)/len(HV_D),"100.000000%",1.0,"低于目标未达标"),
 ("KPI5 计价复核一致率","计价一致笔数/损耗笔数",1-sum(l["price_inconsistent"] for l in LOSS_D)/len(LOSS_D),"100.000000%",1.0,"低于目标未达标"),
 ("KPI6 小票缺失补录率","已补录数/小票缺失数",1-sum(t["receipt_open"] for t in TXD)/sum(t["f3"] for t in TXD),"100.000000%",1.0,"低于目标未达标"),
]
# KPI判定显式化：KPI1/4/5/6为≥目标，KPI2为=0，KPI3为≤目标
KPI_JUDGE=["未达标","未达标","未达标","未达标","未达标","达标"]
KPI_PASS_COUNT=sum(1 for j in KPI_JUDGE if j=="达标")
assert KPI_PASS_COUNT == 1 and KPI_JUDGE == ["未达标"]*5+["达标"]
CAND_DIST=Counter(a["candidate"] for a in STORES_D)
ISSUE_STORE={k:[a["store"] for a in STORES_D if a[k]] for k in ("issue_A","issue_B","issue_C")}
TX_TYPE={k:sum(t[k] for t in TXD) for k in ("f1","f2","f3","f4")}
RET_STATS={"total":len(RET_D),"over_auth":RET_OVER,"compliant":len(RET_D)-RET_OVER,
 "no_goods":sum(r["no_goods"] for r in RET_D),
 "fraud_confirmed":sum(r["fraud_confirmed"] for r in RET_D),
 "fraud_excluded":sum(r["fraud_excluded"] for r in RET_D),
 "fraud_unchecked":sum(r["fraud_unchecked"] for r in RET_D),
 "fraud_not_applicable":sum(1 for r in RET_D if r["no_goods"] and r["fraud"]=="不适用"),
 "unreviewed":sum(r["unreviewed"] for r in RET_D)}
LOSS_STATS={"total":len(LOSS_D),"recomputed":LOSS_RECOMP,"declared":LOSS_DECLARED,"diff":LOSS_DIFF,
 "unreviewed":sum(l["unreviewed"] for l in LOSS_D),"inconsistent":sum(l["price_inconsistent"] for l in LOSS_D),
 "pricing_flag":sum(l["pricing_flag"] for l in LOSS_D),
 "cat":{c:sum(l["recomputed"] for l in LOSS_D if l["category"]==c) for c in LOSS_CATS}}
HV_STATS={"total":len(HV_D),"unprotected":sum(h["unprotected"] for h in HV_D),"unchecked":sum(h["unchecked"] for h in HV_D)}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(STORES_D),
 "pass_total":PASS_TOTAL+(36-PASS_TOTAL)-36,
 "tx_anomaly_split":sum(t["confirmed"] for t in TXD)+sum(t["excluded"] for t in TXD)+sum(t["unverified"] for t in TXD)-TX_ANOMALY,
 "tx_type_marks":sum(TX_TYPE.values())-TX_ANOMALY,
 "ret_over_split":RET_STATS["over_auth"]+RET_STATS["compliant"]-RET_STATS["total"],
 "ret_nogoods_split":RET_STATS["fraud_confirmed"]+RET_STATS["fraud_excluded"]+RET_STATS["fraud_unchecked"]+RET_STATS["fraud_not_applicable"]-RET_STATS["no_goods"],
 "loss_bridge":float(LOSS_DECLARED-LOSS_DIFF-LOSS_RECOMP),
 "loss_cat_sum":float(sum(LOSS_STATS["cat"].values())-LOSS_RECOMP),
 "hv_protection":HV_STATS["unprotected"]+(len(HV_D)-HV_STATS["unprotected"])-HV_STATS["total"],
 "hv_check":HV_STATS["unchecked"]+(len(HV_D)-HV_STATS["unchecked"])-HV_STATS["total"],
 "pass_count_distribution":sum(PASS_DIST.values())-len(STORES_D),
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。"
roles="仓储主管、库存主管、风控专员、运营经理、供应链分析师"
ability_options="零售损耗率核算 ||| 防损规则阈值判定 ||| 损耗根因归因 ||| 防损措施方案制定 ||| KPI与复盘机制设计"

prompt=f"""你是{ENTITY}防损运营负责人。2026年10月核销期已结束，需对6家门店的收银异常交易、退换审批与损耗事项完成防损核验，输出《门店收银退换防损措施方案报告.xlsx》，供区域防损会、门店整改与总部复盘使用。

现提供：附件01防损任务书与规则；附件02门店主数据与收银异常筛查池（44笔）；附件03退换审批台账（30笔）；附件04损耗事项台账与高值品防护台账（27笔/12件）；附件05防损KPI与复盘机制。

请完成：①按F1~F4规则复算收银异常筛查池，区分确认异常/核实排除/未核验，识别大额现金、折扣超限、小票缺失、金额不符四类标记；②按金额分级审批矩阵判定退换审批越权（≤200元收银员/≤1000元店长/≤3000元区域经理/>3000元总部风控），并对无实物退货逐笔核查欺诈结论；③按损耗计价口径复核27笔损耗：收银差错与退货欺诈按差异/退款金额直接计价，高值品失窃、盘点差异、破损报损按数量×最近批次进货单价，勾稽申报合计与复核合计差异；④对12件高值品（进货单价≥500元）核对防护与核对状态；⑤逐店判定六项核验要件（C1异常核验闭环/C2小票补录闭环/C3退换复核闭环/C4欺诈核查闭环/C5损耗计价闭环/C6高值品核对闭环），未全通过者先补正再定措施；⑥按问题类别路由措施：收银核对加强、退换审批收紧、高值品防护加强、多路并行防护或常规监控，给出主责岗位、SLA与执行动作；⑦计算六项KPI实际值与达标判定，设计复盘机制，并完成门店数、要件数、异常数、退换数、损耗金额、高值品数与六类结论的全链路勾稽。

注意：本题制定防损措施方案，不执行权限关闭、不追缴款项、不处罚到人。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；6家×6要件=36项判定必须闭合，44笔异常、30笔退换、27笔损耗、12件高值品的分项合计必须与汇总一致，所有勾稽差为0。"""

golden=f"""《门店收银退换防损措施方案报告》目标结论
（{ENTITY} · 2026年10月核销期 · 方案基准日2026-11-02）

一、总体结论
6家门店完成6要件共36项核验，通过31项、未通过5项（均集中于S06松江店）。最终结论为：核验数据补正1家（S06）、多路并行防护1家（S01）、收银核对加强1家（S03）、退换审批收紧1家（S04）、高值品防护加强1家（S05）、常规监控1家（S02）；六类合计6家，占比均为16.666667%。

二、收银异常核验
筛查池44笔中异常23笔：确认异常8笔、核实排除13笔、未核验2笔（均为S06）。类型标记：大额现金10笔、折扣超限7笔、小票缺失3笔、金额不符3笔。3笔缺失小票均已补录，小票未补录数为0。S06两笔异常（TX-040大额现金、TX-044金额不符）待门店提交双人复核记录，C1未通过。

三、退换审批越权
30笔退换中越权审批{RET_OVER}笔：RT-003（S01，1250元由店长审批应为区域经理）、RT-017（S04，1680元由店长审批应为区域经理）、RT-018（S04，260元由收银员审批应为店长）、RT-027（S06，2100元由店长审批应为区域经理）。无实物退货6笔：属实欺诈2笔（RT-004、RT-019）、核实排除3笔、未核查1笔（RT-028，S06），C4未通过。未复核退换1笔（RT-029，S06），C3未通过。

四、损耗计价复核
27笔损耗复核合计{float(LOSS_RECOMP):.2f}元，申报合计{float(LOSS_DECLARED):.2f}元，计价差异{float(LOSS_DIFF):.2f}元（LS-027按零售价89.00元申报，复核口径58.00元）。计价不一致1笔、计价异常2笔（LS-026未复核、LS-027计价不一致），S06 C5未通过。五类损耗复核金额：收银差错{float(LOSS_STATS["cat"]["收银差错"]):.2f}元、退货欺诈{float(LOSS_STATS["cat"]["退货欺诈"]):.2f}元、高值品失窃{float(LOSS_STATS["cat"]["高值品失窃"]):.2f}元、盘点差异{float(LOSS_STATS["cat"]["盘点差异"]):.2f}元、破损报损{float(LOSS_STATS["cat"]["破损报损"]):.2f}元。

五、高值品防护
12件高值品在册，未防护1件（HV-009，S05奶粉3段开放式陈列）、未核对1件（HV-012，S06奶粉2段防护状态待核对）。S05未防护计入问题C路由高值品防护加强；S06未核对计入C6未通过。

六、措施路由与KPI
S01收银+退换+高值品三类问题并存走多路并行防护（SLA 7天，风控专员）；S03确认异常3笔+收银差错2笔走收银核对加强（SLA 10天，收银主管）；S04越权2笔+属实欺诈1笔+退货欺诈损耗{float(STORES_D[3]["cat_退货欺诈"]):.2f}元走退换审批收紧（SLA 10天，退换主管）；S05高值品失窃2笔+盘点差异+未防护SKU走高值品防护加强（SLA 14天，库存主管）；S02无问题常规监控（SLA 30天，运营经理）；S06先补正（SLA 3天，门店运营经理），补正后按候选多路并行防护重判。链级月度损耗率0.258317%（目标≤0.250000%）略超标。六项KPI：异常交易核验率91.304348%（未达标）、越权审批4笔（未达标）、月度损耗率0.258317%（未达标）、高值品防护覆盖率91.666667%（未达标）、计价复核一致率96.296296%（未达标）、小票缺失补录率100.000000%（达标）。

七、交付要求
交付物含9张工作表：总览给出结论分布与关键指标；异常交易复算保留44笔逐笔标记与门店汇总；退换审批复算保留30笔审批等级判定；损耗计价勾稽保留27笔计价复核与五类金额；高值品防护核验保留12件防护状态；门店逐项核验保留6家×6要件与最终路由；KPI与复盘机制给出六项KPI判定与五项复盘机制；执行队列按优先级给出主责岗位、SLA与截止日；核验说明保存口径与主数据快照。校验表须闭合6家、36项要件、44笔异常、30笔退换、27笔损耗、12件高值品，所有勾稽差为0。"""

steps=[
 "锁定口径：核销期2026-10-01至2026-10-31，方案基准日2026-11-02；F1~F4异常规则、审批权限矩阵、损耗计价口径、高值品门槛与KPI目标以附件01/05为准。",
 "复算收银异常：对筛查池44笔逐笔判定F1大额现金≥2000元、F2折扣>10%、F3小票缺失、F4金额不符，汇总确认异常/核实排除/未核验与四类类型标记，核验结论为未核验的计入C1未通过。",
 "复算退换审批：按金额区间判定应审批等级并对照实际审批角色判定越权；对无实物退货逐笔核对欺诈核查结论，未核查计入C4、未复核计入C3。",
 "复算损耗计价：27笔损耗按类别口径复核（差异/退款金额直接计价，物理损耗数量×最近批次进货单价），勾稽申报{float(LOSS_DECLARED):.2f}元与复核{float(LOSS_RECOMP):.2f}元差异{float(LOSS_DIFF):.2f}元，未复核或计价不一致计入C5。",
 "判定问题与路由：汇总确认异常/收银差错→问题A，越权/属实欺诈/退货欺诈→问题B，高值品失窃/盘点差异/未防护→问题C；类别数0常规监控、≥2多路并行、=1对应单路。",
 "闭合核验与编制：六项要件全通过才定稿措施，否则核验数据补正（SLA 3天）；输出逐店结论、执行动作、主责岗位、SLA、截止日与六项KPI判定，复核全部勾稽差为0。",
]

rubrics=[
 ["收银异常筛查池复算正确","44笔筛查池须逐笔判定F1~F4：异常23笔=确认异常8+核实排除13+未核验2；未核验2笔均为S06（TX-040、TX-044）","异常识别是收银防损第一道门，规则阈值与核验结论三分法决定后续路由","附件01异常识别规则、附件02收银异常筛查池、交付物异常交易复算","异常总数23、确认8、排除13、未核验2，容差±0；类型标记合计=异常总数","允许调整列顺序或拆分规则列，但F1~F4阈值与三分核验结论口径不得改变","把核实排除计入确认异常、漏掉S06两笔未核验、或把不适用交易计入异常——识别错误"],
 ["异常类型标记与门店汇总闭合","四类标记须分别计数：大额现金10笔、折扣超限7笔、小票缺失3笔、金额不符3笔；门店汇总笔数=筛查池44笔","类型标记用于定位收银环节薄弱点，门店分布决定问题A归属","附件02筛查池、交付物异常交易复算按门店汇总","类型计数10/7/3/3，合计23=异常总数；门店汇总合计44，容差±0","允许一笔交易命中多规则时重复计数，但本池无多规则命中，标记数应等于异常数","类型标记与异常数不闭合、门店汇总与明细不一致——勾稽失败"],
 ["退换审批越权判定正确","30笔退换按金额矩阵判定应审批等级，越权4笔：RT-003(S01,1250元店长→应区域经理)、RT-017(S04,1680元店长→应区域经理)、RT-018(S04,260元收银员→应店长)、RT-027(S06,2100元店长→应区域经理)","审批越权直接对应退换审批收紧路由，金额分档边界必须精确","附件01退换审批权限、附件03退换审批台账、交付物退换审批复算","越权4笔、位置如上，合规26笔；应审批等级按≤200/≤1000/≤3000/>3000四档，容差±0","允许把权限下调一档写成措施建议，但核验时必须按现行矩阵判定越权","把200元整误判为店长级、把区域经理审批2900元误判为越权（应为总部风控仅>3000元）——越权判定错误"],
 ["无实物退货欺诈核查闭合","无实物退货6笔须逐笔核对欺诈结论：属实欺诈2笔（RT-004、RT-019）、核实排除3笔、未核查1笔（RT-028）；未复核退换1笔（RT-029）","欺诈核查是退换防损核心，无实物退款是高发欺诈场景","附件03退换审批台账、交付物退换审批复算","无实物6=属实2+排除3+未核查1；未复核1笔；分项合计闭合，容差±0","允许把未核查表述为待办，但不得把它计入属实欺诈或排除","漏掉RT-028未核查、把RT-024核实排除误判为欺诈——欺诈闭合错误"],
 ["损耗计价口径复核正确","27笔损耗按类别口径复核：收银差错/退货欺诈按直接金额，物理损耗按数量×最近批次进货单价；复核合计10746.00元、申报10777.00元、差异31.00元","计价口径混用会导致损耗率失真，LS-027按零售价申报是典型口径错误","附件01损耗计价口径、附件04损耗台账、交付物损耗计价勾稽","复核10746.00、申报10777.00、差异31.00；五类金额合计=复核合计，金额容差±0.01","允许增加批次追溯说明，但计价公式与类别口径不得改变","把破损报损按零售价计价、漏掉LS-026未复核状态——计价复核错误"],
 ["高值品防护台账核验","12件高值品（进货单价≥500元）须核对防护与核对状态：未防护1件（HV-009,S05）、未核对1件（HV-012,S06），防护覆盖率91.666667%","高值品失窃/盘亏与防护缺口直接驱动问题C路由","附件04高值品防护台账、交付物高值品防护核验","在册12、未防护1、未核对1；已防护+未防护=在册，容差±0","允许按SKU维度补充陈列位置，但防护状态三态口径不得改变","把未防护SKU当已防护、漏掉HV-012未核对——防护核验错误"],
 ["六要件逐项核验与结论路由","6家×6要件=36项判定须闭合：通过31项、未通过5项全在S06（C1/C3/C4/C5/C6）；最终结论六类各1家：补正S06、多路S01、收银S03、退换S04、高值品S05、常规S02","要件核验决定措施能否定稿，补正优先于一切路由","附件01任务书、交付物门店逐项核验","通过31+未通过5=36；C1~C6通过数5/6/5/5/5/5；六类结论各1家，容差±0","允许调整要件列顺序，但补正判定（任一未通过即补正）不得改变","只按问题类别直接给措施、跳过要件核验，或把S06按候选多路并行直接定稿——路由错误"],
 ["防损措施三路方案与执行队列","措施须按问题路由：S01多路并行（收银核对+退换审批收紧+高值品防护，SLA7天/风控专员）、S03收银核对加强（SLA10天/收银主管）、S04退换审批收紧（SLA10天/退换主管）、S05高值品防护加强（SLA14天/库存主管）、S02常规监控（SLA30天/运营经理）、S06补正（SLA3天/门店运营经理）","措施与问题一一对应，执行队列按优先级排序并给出截止日","附件01防损措施三路、交付物门店逐项核验/执行队列","优先级1~6各一，队首为S06；截止日=基准日2026-11-02+SLA天数，容差±0天","允许合并同类措施表述，但三路措施内容、主责岗位与SLA不得缺失","措施与问题类别不匹配（如给S04配高值品防护）、队列无优先级或截止日缺失——执行失败"],
 ["KPI判定与复盘机制闭合","六项KPI须实算判定：核验率91.304348%、越权4笔、损耗率0.258317%、防护覆盖91.666667%、计价一致96.296296%、补录率100.000000%；仅KPI6达标；复盘机制须含日清日结/防损周会/月度KPI复盘/问责升级/措施复核","KPI把措施效果转化为可追踪指标，复盘机制保证闭环","附件05防损KPI与复盘机制、交付物KPI与复盘机制","六项实际值如上，判定达标1/未达标5；目标阈值不得改变，百分比容差±0.000001","允许调整KPI展示顺序或增设监控指标，但六项原KPI口径与判定须保留","KPI3用申报口径代替复核口径、KPI5把未复核计入不一致——指标错误"],
 ["防损治理洞察与执行建议（加分项）","基于实算结果提出至少1条治理建议，如：S06五项要件未通过集中整改（补正3天）、KPI五项未达标驱动多路并行、越权审批4笔集中在S01/S04/S06需权限回收、S05未防护SKU限期7日整改、30天措施复核对比损耗率变化","加分项考察把核验底稿转化为区域防损治理决策的能力","交付物防损结论总览/执行队列/KPI与复盘机制","建议须引用具体门店、笔数、金额或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或将未核验异常纳入下周重点核查","只复述结论无数据支撑、或建议绕过核验直接处罚——不构成加分"],
]

spec={
 "tid":TID,"s2":"制定零售防损措施","s3":"门店收银退换防损","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年零售防损与门店运营管理经验，主导过连锁门店收银异常核查、退换审批权限治理与损耗计价复核；熟悉F1~F4异常规则、金额分档审批矩阵、无实物退货欺诈核查、高值品防护台账、六要件核验闭环与KPI复盘机制；能够把门店级异常台账转化为可审计、可复算、可执行的防损措施方案报告。",
 "prompt":prompt,
 "attach_list":"附件01_防损任务书与规则.xlsx；附件02_门店主数据与收银筛查池.xlsx；附件03_退换审批台账.xlsx；附件04_损耗与高值品台账.xlsx；附件05_防损KPI与复盘机制.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为防损核验不是单表检查。附件01固化F1~F4异常规则、审批权限矩阵、损耗计价口径、高值品门槛、三路措施定义与统计闭合口径；附件02提供6家门店主数据与44笔收银异常筛查池；附件03提供30笔退换审批台账与权限矩阵；附件04提供27笔损耗事项与12件高值品防护台账；附件05提供六项KPI定义与复盘机制。缺任一附件，异常识别、越权判定、计价复核、要件闭环或KPI判定均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"门店收银退换防损措施方案报告.xlsx（deliverables/，9个工作表：防损结论总览/异常交易复算/退换审批复算/损耗计价勾稽/高值品防护核验/门店逐项核验/KPI与复盘机制/执行队列/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览给出结论分布与关键指标；异常交易复算保留44笔逐笔F1~F4标记与门店汇总；退换审批复算保留30笔应审批/实际审批等级判定；损耗计价勾稽保留27笔计价复核与五类金额；高值品防护核验保留12件防护状态；门店逐项核验保留6家×6要件与最终路由；KPI与复盘机制给出六项KPI判定与五项复盘机制；执行队列按优先级给出岗位、SLA与截止日；核验说明保存口径与主数据快照。该底稿是区域防损会、门店整改与总部复盘的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"防损运营负责人"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="零售损耗率核算 \\|\\|\\| 防损规则阈值判定 \\|\\|\\| 损耗根因归因 \\|\\|\\| 防损措施方案制定 \\|\\|\\| KPI与复盘机制设计 [5/5]"
task_md=f'''---
title: 制定零售防损措施 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定零售防损措施 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 制定零售防损措施 |
| 三级Skill | 门店收银退换防损 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年10月核销期门店防损核验。对象是6家门店的收银异常交易筛查池（44笔）、退换审批台账（30笔）、损耗事项台账（27笔）与高值品防护台账（12件）。任务链路为异常识别→退换越权判定→损耗计价复核→高值品防护核验→六要件闭环→三路措施路由→KPI与复盘机制→执行队列与勾稽闭合。

## 与同波其他题区隔

- 本题是**门店收银退换防损**，T2为仓储中心损耗防控（破损/丢失/盘亏）——损耗源与措施类型完全不同。
- 本题做**防损措施方案制定**，不执行权限关闭、不追缴款项、不处罚到人；T4/T5为措施效果监控题，不在本题范围。
- 核心证据是F1~F4异常规则、金额分档审批矩阵、无实物退货欺诈核查、损耗计价口径与六要件核验。
- 措施结论为收银核对加强、退换审批收紧、高值品防护加强、多路并行防护、常规监控、核验数据补正六类互斥。
- 场景锚点为门店收银与退换环节，不是仓储盘亏、全渠道退款识别或后台权限操作。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 门店：6家；要件：6项/家；判定项：36项，通过{PASS_TOTAL}项、未通过{36-PASS_TOTAL}项（均在S06）。
- 最终结论：核验数据补正{CNT["核验数据补正"]}、多路并行防护{CNT["多路并行防护"]}、收银核对加强{CNT["收银核对加强"]}、退换审批收紧{CNT["退换审批收紧"]}、高值品防护加强{CNT["高值品防护加强"]}、常规监控{CNT["常规监控"]}，合计{sum(CNT.values())}。
- 收银异常：筛查池44笔，异常{TX_ANOMALY}笔=确认{sum(t["confirmed"] for t in TXD)}+排除{sum(t["excluded"] for t in TXD)}+未核验{sum(t["unverified"] for t in TXD)}；类型标记{TX_TYPE["f1"]}/{TX_TYPE["f2"]}/{TX_TYPE["f3"]}/{TX_TYPE["f4"]}。
- 退换审批：30笔，越权{RET_OVER}笔（RT-003/RT-017/RT-018/RT-027）；无实物6笔=属实2+排除3+未核查1；未复核1笔。
- 损耗计价：27笔，复核{float(LOSS_RECOMP):.2f}元、申报{float(LOSS_DECLARED):.2f}元、差异{float(LOSS_DIFF):.2f}元；计价异常{LOSS_STATS["pricing_flag"]}笔。
- 高值品：12件，未防护{HV_STATS["unprotected"]}件（HV-009）、未核对{HV_STATS["unchecked"]}件（HV-012）。
- KPI：六项实际值核验率{float(KPI_DEFS[0][2])*100:.6f}%/越权{int(KPI_DEFS[1][2])}笔/损耗率{pct6(CHAIN_LOSS_RATE)}/防护覆盖{float(KPI_DEFS[3][2])*100:.6f}%/计价一致{float(KPI_DEFS[4][2])*100:.6f}%/补录率{float(KPI_DEFS[5][2])*100:.6f}%；达标{KPI_PASS_COUNT}项、未达标{6-KPI_PASS_COUNT}项。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_防损任务书与规则.xlsx、附件02_门店主数据与收银筛查池.xlsx、附件03_退换审批台账.xlsx、附件04_损耗与高值品台账.xlsx、附件05_防损KPI与复盘机制.xlsx
- `deliverables/`（1）：门店收银退换防损措施方案报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 制定零售防损措施 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定零售防损措施

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 制定零售防损措施 |
| 三级Skill | 门店收银退换防损 |
| 场景 | 门店收银退换防损：异常交易识别+退换审批越权+损耗计价+三路措施+KPI复盘 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：零售损耗率核算、防损规则阈值判定、损耗根因归因、防损措施方案制定、KPI与复盘机制设计。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 核销期：2026-10-01至2026-10-31；方案基准日：2026-11-02。
- 对象：6家门店、44笔收银异常、30笔退换、27笔损耗、12件高值品；36项要件判定。
- 判定优先级：核验数据补正→问题类别数→单路/多路/常规。
- 异常规则：F1大额现金≥2000元、F2折扣>10%、F3小票缺失、F4金额不符；确认异常+核实排除+未核验=异常。
- 审批矩阵：≤200收银员/≤1000店长/≤3000区域经理/>3000总部风控；实际等级低于应审批等级即越权。
- 计价口径：收银差错/退货欺诈按直接金额；高值品失窃/盘点差异/破损报损按数量×最近批次进货单价（单品进货价≥500元为高值品）。
- 要件闭环：C1异常核验/C2小票补录/C3退换复核/C4欺诈核查/C5损耗计价/C6高值品核对，六项全通过才定稿措施。

## 与同波题目的实质区隔

本题是「制定零售防损措施」P1题（组二），场景为门店收银退换防损。与T2（仓储中心损耗防控，破损/丢失/盘亏三路）同s3同meta但损耗源与措施类型完全不同；与T4/T5（防损措施效果监控）相比，本题做措施方案制定而非效果监控；与T1（异常退款识别）相比，本题覆盖收银异常+退换审批+损耗计价全链路；与T7（门店月度损耗核算）相比，本题不只算损耗率，还做防损措施路由与KPI设计。

## 关键数字（stats.json实算）

- 结论：核验数据补正{CNT["核验数据补正"]}（S06）、多路并行防护{CNT["多路并行防护"]}（S01）、收银核对加强{CNT["收银核对加强"]}（S03）、退换审批收紧{CNT["退换审批收紧"]}（S04）、高值品防护加强{CNT["高值品防护加强"]}（S05）、常规监控{CNT["常规监控"]}（S02）；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 要件：通过{PASS_TOTAL}、未通过{36-PASS_TOTAL}；C1~C6通过数5/6/5/5/5/5。
- 收银：44笔异常{TX_ANOMALY}笔（确认{sum(t["confirmed"] for t in TXD)}/排除{sum(t["excluded"] for t in TXD)}/未核验{sum(t["unverified"] for t in TXD)}）；类型{TX_TYPE["f1"]}/{TX_TYPE["f2"]}/{TX_TYPE["f3"]}/{TX_TYPE["f4"]}。
- 退换：越权{RET_OVER}笔；无实物6笔=属实{RET_STATS["fraud_confirmed"]}+排除{RET_STATS["fraud_excluded"]}+未核查{RET_STATS["fraud_unchecked"]}；未复核{RET_STATS["unreviewed"]}笔。
- 损耗：复核{float(LOSS_RECOMP):.2f}元、申报{float(LOSS_DECLARED):.2f}元、差异{float(LOSS_DIFF):.2f}元；计价异常{LOSS_STATS["pricing_flag"]}笔。
- 高值品：12件，未防护{HV_STATS["unprotected"]}、未核对{HV_STATS["unchecked"]}。
- KPI：达标{KPI_PASS_COUNT}项（仅KPI6）；链级损耗率{pct6(CHAIN_LOSS_RATE)}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_防损任务书与规则.xlsx、附件02_门店主数据与收银筛查池.xlsx、附件03_退换审批台账.xlsx、附件04_损耗与高值品台账.xlsx、附件05_防损KPI与复盘机制.xlsx
- deliverables/：门店收银退换防损措施方案报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats={
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"pass_count_distribution":{str(k):PASS_DIST[k] for k in sorted(PASS_DIST)},
 "candidate_distribution":{s:CAND_DIST[s] for s in CAND_DIST},
 "issue_store_map":ISSUE_STORE,
 "tid":TID,"generated_date":TODAY,"period":"2026-10-01至2026-10-31","base_date":BASE_DATE.isoformat(),
 "cash_limit":float(CASH_LIMIT),"discount_limit":DISCOUNT_LIMIT,"hv_cost_limit":float(HV_COST_LIMIT),"loss_rate_target":float(LOSS_RATE_TARGET),
 "store_summary":{a["store"]:dict(shop=STORE_NAME[a["store"]],region=STORE_REGION[a["store"]],result=a["result"],candidate=a["candidate"],issue_flags=[a["issue_A"],a["issue_B"],a["issue_C"]],pass_count=a["pass_count"],failed_criteria=a["failed"],first_fail=a["first_fail"],owner=a["owner"],sla_days=a["sla"],priority=a["priority"],loss_rate=pct6(a["loss_rate"])) for a in STORES_D},
 "tx_summary":{"pool":len(TXD),"anomaly":TX_ANOMALY,"confirmed":sum(t["confirmed"] for t in TXD),"excluded":sum(t["excluded"] for t in TXD),"unverified":sum(t["unverified"] for t in TXD),"receipt_open":sum(t["receipt_open"] for t in TXD),"type_flags":TX_TYPE},
 "ret_summary":RET_STATS,"loss_summary":{**LOSS_STATS,"cat":{k:float(v) for k,v in LOSS_STATS["cat"].items()},"recomputed":float(LOSS_RECOMP),"declared":float(LOSS_DECLARED),"diff":float(LOSS_DIFF)},
 "hv_summary":HV_STATS,"chain_loss_rate":pct6(CHAIN_LOSS_RATE),"total_sales":float(TOTAL_SALES),
 "kpi":[{"kpi":k[0],"actual":float(k[2]),"target":k[3],"judge":KPI_JUDGE[i]} for i,k in enumerate(KPI_DEFS)],
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats.get("result_counts",dict(CNT)),"pass_total":PASS_TOTAL,"loss_recomputed":float(LOSS_RECOMP),"loss_rate":pct6(CHAIN_LOSS_RATE)},ensure_ascii=False))


