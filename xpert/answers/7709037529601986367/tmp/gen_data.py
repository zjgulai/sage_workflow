#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037529601986367 沙特 noon 单平台渠道进入方案。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import math
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037529601986367"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PLAN_START = date(2026, 7, 1)
LAUNCH_DATE = date(2026, 10, 1)
PLAN_END = date(2027, 6, 30)
FX_CNY_PER_SAR = Decimal("1.92")
VAT_RATE = Decimal("0.15")
PAYMENT_RATE = Decimal("0.015")
TARGET_MARGIN = Decimal("0.18")
COMPETITOR_TOLERANCE = Decimal("0.03")
BUDGET_CAP = Decimal("450000.00")
SHARED_COMPLIANCE = Decimal("7800.00")
SHARED_LOCALIZATION = Decimal("6800.00")
PLATFORM_DEPOSIT = Decimal("25000.00")
FIXED_OPS_MONTHLY = Decimal("7000.00")
INVENTORY_ROUNDING = Decimal("100.00")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)
def ceil95(x):
    x = D(x)
    k = int((x - D("0.95")).to_integral_value(rounding="ROUND_CEILING"))
    return D(k) + D("0.95")
def floor95(x):
    x = D(x)
    k = int((x - D("0.95")).to_integral_value(rounding="ROUND_FLOOR"))
    return D(k) + D("0.95")

# SKU 候选池：sku, 中文名, 阿语名, 类目, CNY成本, 竞品含税价SAR, 佣金率, 关税率,
# 履约成本SAR, 基础头程SAR, 高温敏感, 液体/膏霜, 单件促销SAR, 单件本地化SAR,
# 需求分, 差异化分, 认证类型, 认证费SAR, 认证天数, 一次性本地化费SAR,
# 基准月销件数, 初始变体数, 精简后变体上限
SKU_ROWS = [
("S-01","硅胶奶瓶240ml","زجاجة رضاعة سيليكون 240 مل","喂养",18,49.95,.12,.05,7.5,3.2,0,0,3.0,.8,88,80,"SASO/SABER食品接触",2200,30,2400,320,4,3),
("S-02","防胀气奶瓶套装","طقم زجاجات مضاد للمغص","喂养",34,89.95,.12,.05,8.2,3.8,0,0,3.5,1.0,84,82,"SASO/SABER食品接触",2600,30,2600,210,3,2),
("S-03","婴儿学饮杯","كوب تدريب للأطفال","喂养",16,42.95,.12,.05,7.0,3.0,0,0,3.0,.8,82,76,"SASO/SABER食品接触",1800,30,1800,240,3,2),
("S-04","辅食硅胶勺套装","طقم ملاعق سيليكون","喂养",8,24.95,.12,.05,6.5,2.6,0,0,2.6,.6,75,70,"SASO/SABER食品接触",1500,30,1200,180,2,1),
("S-05","婴儿润肤乳","لوشن ترطيب للأطفال","洗护",22,59.95,.15,.05,7.8,3.5,1,1,3.5,1.2,86,84,"SFDA化妆品+SASO",5200,55,3200,220,4,2),
("S-06","婴儿护臀膏","كريم حماية من الطفح","洗护",18,54.95,.15,.05,7.5,3.2,1,1,3.3,1.1,83,82,"SFDA化妆品+SASO",4800,55,2800,180,3,2),
("S-07","婴儿洗沐二合一","غسول وشامبو للأطفال","洗护",20,49.95,.15,.05,7.6,3.4,1,1,3.4,1.1,76,68,"SFDA化妆品+SASO",4600,55,2600,160,3,1),
("S-08","婴儿防晒霜","واقي شمس للأطفال","洗护",28,79.95,.15,.05,7.9,3.6,1,1,4.0,1.3,78,82,"SFDA防晒专项+SASO",5600,75,3400,140,3,2),
("S-09","纯棉连体衣","أفرول قطن للرضع","纺织",25,69.95,.13,.12,7.0,3.2,0,0,3.2,.9,81,72,"SASO纺织品+阿语标签",2400,28,3000,260,6,4),
("S-10","竹纤维睡袋","كيس نوم من ألياف الخيزران","纺织",38,109.95,.13,.12,7.5,3.8,0,0,3.5,1.0,79,78,"SASO纺织品+阿语标签",2500,28,2800,180,4,3),
("S-11","纱布浴巾","منشفة شاش للأطفال","纺织",20,55.95,.13,.12,6.8,3.0,0,0,3.0,.8,77,70,"SASO纺织品+阿语标签",2300,28,2400,230,4,3),
("S-12","婴儿抱被","بطانية لفافة للأطفال","纺织",30,84.95,.13,.12,7.2,3.5,0,0,3.2,.9,69,69,"SASO纺织品+阿语标签",2400,28,2600,170,4,2),
("S-13","折叠便携餐椅","كرسي طعام محمول قابل للطي","出行",75,199.95,.12,.05,15.0,9.5,0,0,6.5,1.5,65,70,"SASO儿童用品安全",4200,35,2200,50,2,1),
("S-14","婴儿背带","حاملة أطفال مريحة","出行",48,139.95,.12,.05,9.5,5.5,0,0,4.5,1.2,70,72,"SASO儿童用品安全",3000,35,2500,100,3,2),
("S-15","妈咪包","حقيبة مستلزمات الأم","出行",42,119.95,.12,.05,9.0,5.0,0,0,4.2,1.2,68,66,"SASO纺织品+阿语标签",2400,35,2400,80,3,2),
("S-16","推车凉席","وسادة تبريد لعربة الأطفال","出行",15,44.95,.12,.05,6.8,3.0,1,0,3.0,.8,82,76,"SASO纺织品+阿语标签",1800,30,1500,200,2,1),
("S-17","婴儿指甲护理套装","طقم العناية بأظافر الأطفال","护理",12,34.95,.12,.05,6.5,2.8,0,0,2.8,.7,69,65,"SASO儿童用品安全",2000,30,1400,160,2,1),
("S-18","硅胶围兜","مريلة سيليكون للأطفال","喂养",7,21.95,.12,.05,6.3,2.5,0,0,2.5,.6,62,55,"SASO食品接触",1400,30,1200,220,4,1),
("S-19","安抚牙胶","عضاضة تسنين للأطفال","喂养",9,26.95,.12,.05,6.4,2.6,0,0,2.7,.7,67,63,"SASO食品接触",1500,30,1400,150,2,1),
("S-20","奶瓶刷套装","طقم فرش تنظيف الرضاعات","喂养",6,19.95,.12,.05,6.2,2.4,0,0,2.4,.6,58,52,"SASO食品接触",1300,30,1200,170,2,1),
("S-21","婴儿湿巾","مناديل مبللة للأطفال","洗护",10,24.95,.15,.05,6.8,3.0,1,1,2.8,.9,73,56,"SFDA湿巾+SASO",5000,65,2800,400,5,2),
("S-22","婴儿洗衣液","منظف غسيل لملابس الأطفال","洗护",16,39.95,.15,.05,7.3,3.5,1,1,3.2,1.0,66,57,"SFDA清洁剂+SASO",4700,65,2600,210,3,1),
("S-23","儿童保温水杯","كوب حراري للأطفال","喂养",28,74.95,.12,.05,8.3,4.0,0,0,3.7,1.0,74,75,"SASO/SABER食品接触",2800,35,2200,150,3,2),
("S-24","婴儿安抚玩偶","دمية تهدئة للأطفال","玩具",22,59.95,.12,.12,7.0,3.2,0,0,3.2,.9,71,68,"GSO玩具+SASO",3900,50,2600,120,3,1),
]

PHASE_ORDER = ["P1首发", "P2条件", "P3暂缓"]
SKUS = []
for tup in SKU_ROWS:
    (sku,cn,ar,cat,cny,bench,comm,duty,fulfill,basein,heat,liquid,mkt_unit,loc_unit,
     demand,diff,cert_type,cert_cost,cert_lead,loc_once,base_units,vinit,vcap) = tup
    cnyD, benchD, commD, dutyD = D(cny), D(bench), D(comm), D(duty)
    fulfillD, baseinD, mktD, locuD = D(fulfill), D(basein), D(mkt_unit), D(loc_unit)
    product_cost = money(cnyD / FX_CNY_PER_SAR)
    heat_surcharge = money(D("1.4") * heat + D("1.1") * liquid)
    inbound_cost = money(baseinD + heat_surcharge)
    duty_amount = money((product_cost + inbound_cost) * dutyD)
    nonrate_cost = money(product_cost + inbound_cost + duty_amount + fulfillD + mktD + locuD)
    required_net = nonrate_cost / (D(1) - commD - PAYMENT_RATE - TARGET_MARGIN)
    required_gross_raw = required_net * (D(1) + VAT_RATE)
    min_price = ceil95(required_gross_raw)
    preferred_price = floor95(benchD * D("0.95"))
    price = max(min_price, preferred_price)
    net_revenue = money(price / (D(1) + VAT_RATE))
    commission_amount = money(net_revenue * commD)
    payment_amount = money(net_revenue * PAYMENT_RATE)
    contribution = money(net_revenue - commission_amount - payment_amount - nonrate_cost)
    margin_rate = contribution / net_revenue
    price_gap = money(benchD - price)
    over_ratio = (price - benchD) / benchD
    econ_score = max(0.0, min(100.0, float((margin_rate - D("0.12")) / (D("0.38") - D("0.12")) * 100)))
    compliance_score = 100 if cert_lead <= 28 else 95 if cert_lead <= 30 else 88 if cert_lead <= 35 else 72 if cert_lead <= 50 else 64 if cert_lead <= 55 else 44 if cert_lead <= 65 else 30
    localization_score = 100 if loc_unit <= .8 else 85 if loc_unit <= 1.0 else 70 if loc_unit <= 1.3 else 55
    logistics_score = 100 - heat * 12 - liquid * 8 - (15 if fulfill >= 9 else 0)
    ops_score = round(.6 * localization_score + .4 * logistics_score, 2)
    weighted_score = round(.25 * demand + .15 * diff + .30 * econ_score + .15 * compliance_score + .15 * ops_score, 2)
    p1_pass = weighted_score >= 72 and price_gap >= 0 and cert_lead <= 45 and margin_rate >= D("0.20") and demand >= 70
    hard_price_fail = over_ratio > COMPETITOR_TOLERANCE
    if hard_price_fail:
        phase = "P3暂缓"
    elif p1_pass:
        phase = "P1首发"
    elif weighted_score >= 62 and margin_rate >= D("0.18") and over_ratio <= COMPETITOR_TOLERANCE:
        phase = "P2条件"
    else:
        phase = "P3暂缓"
    if phase == "P1首发":
        reason = "总分、价格、认证与需求门槛均满足，进入首发"
    elif phase == "P2条件":
        blocks = []
        if weighted_score < 72: blocks.append("总分未达首发线")
        if cert_lead > 45: blocks.append("认证前置周期超45天")
        if demand < 70: blocks.append("需求分低于70")
        if margin_rate < D("0.20"): blocks.append("边际贡献率低于20%")
        reason = "、".join(blocks) + "；Gate4复核后扩张"
    else:
        reason = "目标价超竞品3%或总分/边际不足，当前暂缓"
    SKUS.append(dict(sku=sku,name_cn=cn,name_ar=ar,category=cat,cny_cost=cnyD,benchmark=benchD,
        commission_rate=commD,duty_rate=dutyD,fulfillment=fulfillD,base_inbound=baseinD,
        heat=heat,liquid=liquid,marketing_unit=mktD,localization_unit=locuD,demand_score=demand,
        diff_score=diff,cert_type=cert_type,cert_cost=Decimal(cert_cost),cert_lead=cert_lead,
        localization_once=Decimal(loc_once),base_units=base_units,variant_initial=vinit,variant_cap=vcap,
        product_cost=product_cost,heat_surcharge=heat_surcharge,inbound_cost=inbound_cost,duty_amount=duty_amount,
        nonrate_cost=nonrate_cost,required_net=required_net,required_gross_raw=required_gross_raw,
        min_price=min_price,preferred_price=preferred_price,price=price,net_revenue=net_revenue,
        commission_amount=commission_amount,payment_amount=payment_amount,contribution=contribution,
        margin_rate=margin_rate,price_gap=price_gap,over_ratio=over_ratio,econ_score=econ_score,
        compliance_score=compliance_score,localization_score=localization_score,logistics_score=logistics_score,
        ops_score=ops_score,weighted_score=weighted_score,p1_pass=p1_pass,hard_price_fail=hard_price_fail,
        phase=phase,active_variants=0 if phase=="P3暂缓" else vcap,reason=reason,
        landed_cost=money(product_cost+inbound_cost+duty_amount)))

BY_SKU = {s["sku"]:s for s in SKUS}
CNT = Counter(s["phase"] for s in SKUS)
P1 = [s for s in SKUS if s["phase"] == "P1首发"]
P2 = [s for s in SKUS if s["phase"] == "P2条件"]
P3 = [s for s in SKUS if s["phase"] == "P3暂缓"]
P1_IDS = [s["sku"] for s in P1]
P2_IDS = [s["sku"] for s in P2]
P3_IDS = [s["sku"] for s in P3]
assert len(SKUS) == 24
assert CNT == Counter({"P2条件":9,"P1首发":8,"P3暂缓":7})
assert P1_IDS == ["S-01","S-02","S-09","S-10","S-11","S-14","S-16","S-23"]
assert P2_IDS == ["S-03","S-05","S-06","S-08","S-12","S-13","S-15","S-17","S-24"]
assert P3_IDS == ["S-04","S-07","S-18","S-19","S-20","S-21","S-22"]
CERT_P1 = sum(s["cert_cost"] for s in P1)
CERT_P2 = sum(s["cert_cost"] for s in P2)
CERT_P3 = sum(s["cert_cost"] for s in P3)
LOC_P1 = sum(s["localization_once"] for s in P1)
LOC_P2 = sum(s["localization_once"] for s in P2)
LOC_P3 = sum(s["localization_once"] for s in P3)
assert (CERT_P1,CERT_P2,CERT_P3) == (Decimal(19600),Decimal(32300),Decimal(20000))
assert (LOC_P1,LOC_P2,LOC_P3) == (Decimal(19400),Decimal(22400),Decimal(13000))
VARIANT_INITIAL_TOTAL = sum(s["variant_initial"] for s in SKUS)
VARIANT_ACTIVE_TOTAL = sum(s["active_variants"] for s in SKUS)
VARIANT_P1_INITIAL = sum(s["variant_initial"] for s in P1)
VARIANT_P1_ACTIVE = sum(s["active_variants"] for s in P1)
VARIANT_P2_INITIAL = sum(s["variant_initial"] for s in P2)
VARIANT_P2_ACTIVE = sum(s["active_variants"] for s in P2)
assert (VARIANT_INITIAL_TOTAL,VARIANT_ACTIVE_TOTAL,VARIANT_P1_INITIAL,VARIANT_P1_ACTIVE,VARIANT_P2_INITIAL,VARIANT_P2_ACTIVE) == (77,35,29,20,27,15)
HEAT_TOTAL = sum(s["heat"] for s in SKUS)
HEAT_P1 = sum(s["heat"] for s in P1)
assert (HEAT_TOTAL,HEAT_P1) == (7,1)
MARGIN_GE20 = sum(1 for s in SKUS if s["margin_rate"] >= D("0.20"))
MARGIN_GE18 = sum(1 for s in SKUS if s["margin_rate"] >= D("0.18"))
assert (MARGIN_GE20,MARGIN_GE18) == (16,24)
SCORE_VALUES = [s["weighted_score"] for s in SKUS]
SCORE_MEAN = sum(SCORE_VALUES) / len(SCORE_VALUES)
SCORE_STDEV = (sum((x-SCORE_MEAN)**2 for x in SCORE_VALUES)/(len(SCORE_VALUES)-1)) ** 0.5
assert round(SCORE_STDEV,6) == round(11.472126396530463,6)

# 月度节奏：月份、里程碑、季节系数、营销预算SAR。固定运营费每月7000 SAR。
MONTH_ROWS = [
("2026-07","G0范围冻结；认证立项与竞品复核",D("0"),Decimal(5000)),
("2026-08","G1认证档案；阿语母版与RTL QA",D("0"),Decimal(8000)),
("2026-09","G2认证/标签齐套；订舱与Listing QA",D("0"),Decimal(10000)),
("2026-10","G3首发软启动；搜索词与详情页调优",D("0.35"),Decimal(16000)),
("2026-11","noon Yellow Friday；库存峰值与价格纪律",D("1.10"),Decimal(26000)),
("2026-12","补货与冬季纺织动销复盘",D("0.85"),Decimal(12000)),
("2027-01","G4扩张评审；P2认证补齐决策",D("0.75"),Decimal(7000)),
("2027-02","斋月窗口备货；P2分批上架准备",D("0.90"),Decimal(10000)),
("2027-03","斋月/Eid高峰；运营累计贡献转正",D("1.25"),Decimal(18000)),
("2027-04","高峰后价格与广告效率优化",D("0.80"),Decimal(5000)),
("2027-05","入夏前高温包装压力测试",D("0.95"),Decimal(7000)),
("2027-06","G5年度复盘；规模化或收缩决策",D("1.00"),Decimal(8000)),
]
MONTHS = []
cumulative = Decimal("0.00")
for idx,(month,milestone,factor,marketing) in enumerate(MONTH_ROWS):
    units = {s["sku"]: int((D(s["base_units"]) * factor).quantize(Decimal("1"), rounding=ROUND_HALF_UP)) for s in P1}
    total_units = sum(units.values())
    gmv = sum(D(units[s["sku"]]) * s["price"] for s in P1)
    net_sales = sum(D(units[s["sku"]]) * s["net_revenue"] for s in P1)
    contribution = sum(D(units[s["sku"]]) * s["contribution"] for s in P1)
    operating_net = money(contribution - marketing - FIXED_OPS_MONTHLY)
    cumulative = money(cumulative + operating_net)
    MONTHS.append(dict(index=idx+1,month=month,milestone=milestone,factor=factor,marketing=marketing,
                       fixed_ops=FIXED_OPS_MONTHLY,units=units,total_units=total_units,gmv=money(gmv),
                       net_sales=money(net_sales),contribution=money(contribution),operating_net=operating_net,
                       cumulative=cumulative))
EXPECTED_MONTH_UNITS = [0,0,0,579,1815,1404,1239,1485,2064,1320,1569,1650]
assert [m["total_units"] for m in MONTHS] == EXPECTED_MONTH_UNITS
ANNUAL_UNITS = sum(m["total_units"] for m in MONTHS)
ANNUAL_GMV = sum((m["gmv"] for m in MONTHS), Decimal("0.00"))
ANNUAL_NET_SALES = sum((m["net_sales"] for m in MONTHS), Decimal("0.00"))
ANNUAL_CONTRIBUTION = sum((m["contribution"] for m in MONTHS), Decimal("0.00"))
ANNUAL_MARKETING = sum((m["marketing"] for m in MONTHS), Decimal("0.00"))
ANNUAL_FIXED_OPS = sum((m["fixed_ops"] for m in MONTHS), Decimal("0.00"))
OPERATING_NET = money(ANNUAL_CONTRIBUTION - ANNUAL_MARKETING - ANNUAL_FIXED_OPS)
FIRST_POSITIVE_INDEX = next((m["index"] for m in MONTHS if m["cumulative"] > 0), 99)
FIRST_POSITIVE_MONTH = next((m["month"] for m in MONTHS if m["cumulative"] > 0), "未转正")
assert (ANNUAL_UNITS,ANNUAL_GMV,ANNUAL_NET_SALES,ANNUAL_CONTRIBUTION) == (13125,Decimal("900680.75"),Decimal("783216.59"),Decimal("276743.27"))
assert (ANNUAL_MARKETING,ANNUAL_FIXED_OPS,OPERATING_NET) == (Decimal("132000.00"),Decimal("84000.00"),Decimal("60743.27"))
assert (FIRST_POSITIVE_INDEX,FIRST_POSITIVE_MONTH) == (9,"2027-03")

FIRST90_MONTHS = MONTHS[3:6]
FIRST90_UNITS = sum(m["total_units"] for m in FIRST90_MONTHS)
FIRST90_BY_SKU = {s["sku"]: sum(m["units"][s["sku"]] for m in FIRST90_MONTHS) for s in P1}
INVENTORY_ACTUAL = money(sum(D(FIRST90_BY_SKU[s["sku"]]) * s["landed_cost"] for s in P1))
INVENTORY_BUDGET = (INVENTORY_ACTUAL / INVENTORY_ROUNDING).to_integral_value(rounding="ROUND_CEILING") * INVENTORY_ROUNDING
INVENTORY_BUFFER = money(INVENTORY_BUDGET - INVENTORY_ACTUAL)
assert (FIRST90_UNITS,INVENTORY_ACTUAL,INVENTORY_BUDGET,INVENTORY_BUFFER) == (3798,Decimal("70440.12"),Decimal("70500.00"),Decimal("59.88"))
ANNUAL_BY_SKU = {s["sku"]: sum(m["units"][s["sku"]] for m in MONTHS) for s in P1}
HEAT_SURCHARGE_ANNUAL = money(sum(D(ANNUAL_BY_SKU[s["sku"]]) * s["heat_surcharge"] for s in P1))
assert HEAT_SURCHARGE_ANNUAL == Decimal("2226.00")
assert ANNUAL_BY_SKU == {"S-01":2544,"S-02":1672,"S-09":2067,"S-10":1431,"S-11":1831,"S-14":795,"S-16":1590,"S-23":1195}

BUDGET_LINES = []
def add_budget(code,name,amount,nature,basis,gate):
    BUDGET_LINES.append(dict(code=code,name=name,amount=money(amount),nature=nature,basis=basis,gate=gate))
add_budget("B1","合规认证前置",CERT_P1+SHARED_COMPLIANCE,"刚性投入","P1认证费19600+共享进口人/平台合规7800","G1")
add_budget("B2","阿语本地化首发",LOC_P1+SHARED_LOCALIZATION,"刚性投入","P1本地化19400+共享RTL母版6800","G2")
add_budget("B3","首批90天库存与头程",INVENTORY_BUDGET,"刚性投入","实际70440.12按100 SAR粒度上进","G3")
add_budget("B4","首发营销",ANNUAL_MARKETING,"刚性投入","12个月营销预算逐项加总","G3/G4")
add_budget("B5","平台保证金与履约预充",PLATFORM_DEPOSIT,"刚性投入","noon保证金与履约预充","G3")
add_budget("B6","本地固定运营",ANNUAL_FIXED_OPS,"刚性投入","7000 SAR/月×12","G0")
add_budget("B7","P2认证与本地化储备",CERT_P2+LOC_P2,"条件储备","P2认证32300+本地化22400","G4")
BUDGET_COMMITTED = sum(x["amount"] for x in BUDGET_LINES if x["nature"] == "刚性投入")
BUDGET_CONDITIONAL = CERT_P2 + LOC_P2
CONTINGENCY = money(BUDGET_CAP - sum(x["amount"] for x in BUDGET_LINES))
add_budget("B8","风险、汇率与热链应急",CONTINGENCY,"风险储备","预算上限扣除前七项后的余额","G5")
BUDGET_RESERVE = CONTINGENCY
BUDGET_TOTAL = sum(x["amount"] for x in BUDGET_LINES)
assert (BUDGET_COMMITTED,BUDGET_CONDITIONAL,BUDGET_RESERVE,BUDGET_TOTAL) == (Decimal("365100.00"),Decimal("54700.00"),Decimal("30200.00"),Decimal("450000.00"))
assert BUDGET_TOTAL == BUDGET_CAP
FULLY_LOADED_NET = money(OPERATING_NET - (CERT_P1+SHARED_COMPLIANCE) - (LOC_P1+SHARED_LOCALIZATION))
assert FULLY_LOADED_NET == Decimal("7143.27")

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
def xl_match(value,criteria):
    if isinstance(criteria,str):
        for op in ("<=",">=","<>","<",">","="):
            if criteria.startswith(op):
                raw = criteria[len(op):]
                try: target = float(raw)
                except ValueError: target = raw
                if op == "<=": return value <= target
                if op == ">=": return value >= target
                if op == "<": return value < target
                if op == ">": return value > target
                if op == "=": return value == target
                return value != target
    return value == criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if xl_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xl_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if xl_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(xl_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def xceiling(number,significance=1):
    number=float(number); significance=float(significance)
    return math.ceil(number/significance - 1e-10) * significance
def xfloor(number,significance=1):
    number=float(number); significance=float(significance)
    return math.floor(number/significance + 1e-10) * significance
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
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'CEILING':xceiling,'FLOOR':xfloor}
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
sheet_table(wb,"进入任务书",f"{ENTITY} · 沙特 noon 渠道进入任务书",["项目","内容"],[
 ["进入主体",f"{COMPANY}（品牌：{ENTITY}）"],["渠道","沙特 noon 单平台；不做泰国Shopee或印尼双平台"],["币种","SAR；人民币成本按1 SAR=1.92 CNY折算"],["计划周期","2026-07-01至2027-06-30"],["首发上架","2026-10-01；Gate未达到不得上架"],["交付","沙特noon渠道进入方案.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,110])
sheet_table(wb,"测算规则",f"{ENTITY} · 定价、筛选与预算规则",["规则","口径","阈值/参数"],[
 ["汇率","CNY成本/1.92=SAR成本；金额Decimal+ROUND_HALF_UP保留2位","1.92 CNY/SAR"],
 ["VAT","消费者价为15% VAT含税价；净销售收入=含税价/1.15","15%"],
 ["支付费率","按净销售收入计提","1.5%"],["目标边际","单件贡献/净销售收入≥18%；首发优先≥20%","18%/20%"],
 ["心理价位","优选价=竞品价×95%后向下取x.95；最低价=目标边际所需价向上取x.95","x.95"],
 ["价格硬约束","上市价超竞品价3%以上即P3暂缓","3%"],
 ["加权总分","需求25%+差异化15%+经济性30%+合规15%+运营15%","首发线72分"],
 ["首发门槛","总分≥72、价差≥0、认证≤45天、边际≥20%、需求分≥70","五项同时满足"],
 ["预算","进入预算上限450000 SAR；分项+条件储备+风险储备闭合","450000 SAR"]],[22,78,24])
sheet_table(wb,"Gate口径",f"{ENTITY} · 进入Gate与阶段口径",["Gate/阶段","口径","证据"],[
 ["G0","范围冻结：24个候选SKU、单平台SAR口径、预算上限冻结","任务书"],
 ["G1","认证前置：P1所需SASO/SABER等档案提交且排期≤45天","认证台账"],
 ["G2","阿语本地化：P1详情页、标签、RTL QA和变体精简完成","本地化清单"],
 ["G3","首发：首批90天库存、平台保证金、Listing QA齐套","物流与预算"],
 ["G4","扩张：运营净贡献为正后释放P2条件储备","月度节奏"],
 ["G5","热链与年度复盘：高温验证、累计贡献和预算闭合","Gate风险"],
 ["P1/P2/P3","首发/条件扩张/暂缓互斥；三阶段合计必须等于24","SKU筛选"]],[18,88,34])
wb.save(os.path.join(ATT,"附件01_进入任务书与测算规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU候选池",f"{ENTITY} · 24个候选SKU池",["SKU","中文名称","类目","需求分","差异化分","基准月销件数","初始变体数","精简后变体上限","高温敏感","液体/膏霜"],
 [[s["sku"],s["name_cn"],s["category"],s["demand_score"],s["diff_score"],s["base_units"],s["variant_initial"],s["variant_cap"],s["heat"],s["liquid"]] for s in SKUS],
 [11,24,10,10,10,14,12,14,10,10],{4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT},
 ["需求分与差异化分为0~100分输入；基准月销仅用于节奏推演，不等于承诺销量。"])
sheet_table(wb,"阿语本地化",f"{ENTITY} · 阿语本地化与SKU精简底表",["SKU","中文名称","阿语名称","单件本地化SAR","一次性本地化费SAR","必备阿语元素","RTL QA"],
 [[s["sku"],s["name_cn"],s["name_ar"],float(s["localization_unit"]),float(s["localization_once"]),"品名/年龄段/材质/原产国/警示语/护理说明","强制"] for s in SKUS],
 [11,24,42,16,18,64,12],{4:NUM2,5:NUM2},
 ["阿语名称为本地化母版输入；最终上架文案需经沙特本地审校。单件本地化为每件标签/包装增量，一次性本地化费为母版与RTL QA投入；暂缓SKU当前激活变体按0计。"])
sheet_table(wb,"变体精简",f"{ENTITY} · 变体精简输入",["类目","SKU数","初始变体","精简后变体上限","精简原则"],[
 [cat,sum(1 for s in SKUS if s["category"]==cat),sum(s["variant_initial"] for s in SKUS if s["category"]==cat),sum(s["variant_cap"] for s in SKUS if s["category"]==cat),rule]
 for cat,rule in [("喂养","保留主流容量/材质，合并低价套装"),("洗护","按认证系列合并气味与规格"),("纺织","保留中性色和高温适用尺码"),("出行","保留单核心功能色"),("护理","合并低频组合"),("玩具","保留单款安全材质")]
],[12,10,12,16,72],{2:INT,3:INT,4:INT})
wb.save(os.path.join(ATT,"附件02_候选SKU与阿语本地化清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"定价输入",f"{ENTITY} · SAR定价与单位经济输入",["SKU","CNY成本","竞品含税价SAR","佣金率","关税率","履约成本SAR","基础头程SAR","单件促销SAR","单件本地化SAR"],
 [[s["sku"],float(s["cny_cost"]),float(s["benchmark"]),float(s["commission_rate"]),float(s["duty_rate"]),float(s["fulfillment"]),float(s["base_inbound"]),float(s["marketing_unit"]),float(s["localization_unit"])] for s in SKUS],
 [11,12,16,10,10,14,14,14,16],{2:NUM2,3:NUM2,4:'0.00%',5:'0.00%',6:NUM2,7:NUM2,8:NUM2,9:NUM2},
 ["竞品价为消费者含税价；佣金按净销售收入计提；VAT不进入单件成本。单件促销为随销量发生的券/广告分摊，附件05月度营销预算为媒介与活动预算，两者口径不同。"])
sheet_table(wb,"税费参数",f"{ENTITY} · 税费与心理价位参数",["参数","值","说明"],[
 ["汇率",1.92,"1 SAR=1.92 CNY"],["VAT",0.15,"沙特标准VAT口径；净销售=含税价/1.15"],["支付费率",0.015,"按净销售收入计提"],["目标边际率",0.18,"最低单位经济门槛"],["首发边际率",0.20,"首发优先门槛"],["竞品容忍",0.03,"上市价超竞品3%以上即暂缓"],["心理价位","x.95","向上/向下按规则取价"]],[24,16,88],{2:NUM2})
sheet_table(wb,"竞品基准",f"{ENTITY} · noon竞品价格基准",["SKU","竞品含税价SAR","对标口径","价格纪律"],
 [[s["sku"],float(s["benchmark"]),"noon沙特同功能主流成交价带","优选价为竞品95%心理价位；不得超3%"] for s in SKUS],
 [11,16,50,60],{2:NUM2})
wb.save(os.path.join(ATT,"附件03_SAR定价与单位经济底表.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"认证清单",f"{ENTITY} · 合规认证前置清单",["SKU","认证类型","认证费SAR","认证天数","前置文件","责任方"],
 [[s["sku"],s["cert_type"],float(s["cert_cost"]),s["cert_lead"],"测试报告、阿语标签、进口人授权、平台类目资质","合规专员"] for s in SKUS],
 [11,30,14,12,72,16],{3:NUM2,4:INT},
 ["P1未在Gate2前完成认证不得创建在售Listing；P2只释放储备，不自动上架。"])
sheet_table(wb,"高温物流输入",f"{ENTITY} · 高温物流输入",["SKU","高温敏感","液体/膏霜","基础头程SAR","高温附加SAR","温控要求"],
 [[s["sku"],s["heat"],s["liquid"],float(s["base_inbound"]),float(s["heat_surcharge"]),"45°C/8h包装验证；白天暴露≤4h" if s["heat"] or s["liquid"] else "常规避热"] for s in SKUS],
 [11,10,10,14,14,56],{2:INT,3:INT,4:NUM2,5:NUM2})
sheet_table(wb,"线路与验证",f"{ENTITY} · 物流线路与验证计划",["环节","线路/动作","时效","控制点"],[
 ["头程海运","上海/宁波—Jeddah Islamic Port","28-32天","集装箱避热、到港预报、单证一致"],
 ["港到仓","Jeddah—Riyadh noon FC","3-5天","高温季节夜间转运、温度记录"],
 ["末端履约","noon FC—消费者","平台SLA","白天暴露≤4h、异常批次隔离"],
 ["包装验证","45°C/8h热冲击+恢复测试","上架前","膏霜/液体/热敏SKU全数通过"],
 ["入库QC","外箱、阿语标签、批号、效期","每批","缺项不得入库"]],[16,54,18,70])
wb.save(os.path.join(ATT,"附件04_高温物流与合规认证台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"月度节奏输入",f"{ENTITY} · 12个月节奏与营销预算输入",["月份","里程碑","季节系数","营销预算SAR","固定运营SAR"],
 [[m["month"],m["milestone"],float(m["factor"]),float(m["marketing"]),float(FIXED_OPS_MONTHLY)] for m in MONTHS],
 [12,64,12,16,14],{3:'0.00',4:NUM2,5:NUM2},
 ["季节系数用于首发SKU基准月销乘法；0表示未开售。斋月窗口按平台最终日历校准。"])
sheet_table(wb,"预算参数",f"{ENTITY} · 进入预算参数",["参数","值SAR/数值","说明"],[
 ["预算上限",450000,"含刚性投入、条件储备与风险储备"],["共享合规",7800,"进口人、平台类目与合规代理共用成本"],["共享本地化",6800,"阿语母版、RTL模板与QA"],["平台保证金",25000,"保证金与履约预充"],["固定运营",7000,"每月本地运营与客服"],["库存预算粒度",100,"首批库存按100 SAR向上取整"]],[24,18,80],{2:NUM2})
sheet_table(wb,"Gate矩阵",f"{ENTITY} · Gate阈值矩阵",["Gate","计划日期","硬阈值","阻断动作"],[
 ["G0",date(2026,7,15),"P1候选不少于8个","重开SKU池"],
 ["G1",date(2026,8,15),"P1认证可前置覆盖率100%","推迟上架"],
 ["G2",date(2026,9,20),"P1激活变体20个且RTL QA通过","冻结Listing"],
 ["G3",date(2026,10,1),"首批库存预算无缺口","缩减首发量"],
 ["G4",date(2027,1,31),"当月运营净贡献>0","不释放P2储备"],
 ["G5",date(2027,5,31),"累计贡献第9个月前转正且热链验证通过","收缩或重构"]],[10,14,62,40],{2:"yyyy-mm-dd"})
sheet_table(wb,"风险登记册",f"{ENTITY} · 风险概率影响输入",["风险ID","风险","概率1-5","影响1-5","缓解动作","Owner"],[
 ["R1","SFDA/玩具认证延迟",3,4,"P2储备分段释放，认证周报升级","合规专员"],
 ["R2","高温导致膏霜/热敏品性能下降",3,5,"45°C/8h验证、夜间转运、批次隔离","物流经理"],
 ["R3","阿语RTL或标签信息错误",2,4,"母语审校+平台Listing预审","本地化经理"],
 ["R4","SAR/CNY汇率波动",3,3,"30200 SAR风险储备+季度价格复核","财务分析师"],
 ["R5","Yellow Friday断货",2,5,"首批90天库存+峰值周补货","供应链计划"],
 ["R6","低价SKU价格竞争加剧",4,3,"低价品暂缓，聚焦套装与差异化","渠道拓展经理"],
 ["R7","清关单证不一致",2,4,"单证双人复核+到港前预审","物流经理"],
 ["R8","平台账户/类目审核延迟",1,5,"共享合规预算前置，预留替代类目路径","平台运营"]],[10,42,10,10,64,18],{3:INT,4:INT})
wb.save(os.path.join(ATT,"附件05_预算节奏与Gate风险矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="进入方案总览"
ws.cell(1,1,f"{ENTITY} · 沙特 noon 单平台渠道进入方案").font=TF; ws.merge_cells("A1:F1")
base_rows=[
 (3,"计划开始日",PLAN_START,"yyyy-mm-dd"),(4,"首发上架日",LAUNCH_DATE,"yyyy-mm-dd"),
 (5,"汇率CNY/SAR",float(FX_CNY_PER_SAR),NUM2),(6,"VAT税率",float(VAT_RATE),PCT6),
 (7,"支付费率",float(PAYMENT_RATE),PCT6),(8,"目标边际率",float(TARGET_MARGIN),PCT6),
 (9,"进入预算上限SAR",float(BUDGET_CAP),NUM2),(10,"渠道模式","沙特 noon 单平台；SAR；阿语本地化",None)]
for row,label,val,fmt in base_rows:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["指标","数值","口径"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview = [
 ("候选SKU总数",("=COUNTA('SKU筛选评分'!A4:A27)",24),"候选池全量"),
 ("P1首发SKU",('=COUNTIF(\'SKU筛选评分\'!U4:U27,"P1首发")',8),"首发"),
 ("P2条件SKU",('=COUNTIF(\'SKU筛选评分\'!U4:U27,"P2条件")',9),"Gate4后扩张"),
 ("P3暂缓SKU",('=COUNTIF(\'SKU筛选评分\'!U4:U27,"P3暂缓")',7),"当前不进入"),
 ("阶段闭合差",("=B13-SUM(B14:B16)",0),"24=8+9+7"),
 ("初始变体数",("=SUM('SKU筛选评分'!X4:X27)",77),"未精简"),
 ("当前激活变体",("=SUM('SKU筛选评分'!Z4:Z27)",35),"P3按0"),
 ("变体精简率",("=1-B19/B18",1-35/77),"77→35"),
 ("P1激活变体",('=SUMIF(\'SKU筛选评分\'!U4:U27,"P1首发",\'SKU筛选评分\'!Z4:Z27)',20),"首发锁定"),
 ("年销量件数",("='月度节奏排布'!D20",13125),"首发8 SKU"),
 ("年GMV SAR",("='月度节奏排布'!G20",900680.75),"含税GMV"),
 ("年净销售SAR",("='月度节奏排布'!H20",783216.59),"剔除VAT"),
 ("年贡献额SAR",("='月度节奏排布'!I20",276743.27),"营销/固定费前"),
 ("贡献率",("=B25/B24",276743.27/783216.59),"贡献/净销售"),
 ("营销费用SAR",("='月度节奏排布'!E20",132000),"12个月"),
 ("固定运营费SAR",("='月度节奏排布'!F20",84000),"7000×12"),
 ("运营净贡献SAR",("='月度节奏排布'!J20",60743.27),"贡献-营销-固定费"),
 ("累计转正月份序号",("='月度节奏排布'!B21",9),"第9个月"),
 ("累计转正月份",("='月度节奏排布'!B22","2027-03"),"运营口径"),
 ("预算合计SAR",("='预算分项分配'!C12",450000),"分项闭合"),
 ("预算闭合差",("='预算分项分配'!C14",0),"合计-上限"),
 ("首批90天库存成本SAR",("='高温物流方案'!D12",70440.12),"3个月首发需求"),
 ("高温附加年费SAR",("='高温物流方案'!H12",2226),"P1热敏SKU"),
 ("P1认证费SAR",("='合规认证前置'!G28",19600),"不含共享合规"),
 ("P2认证储备SAR",("='合规认证前置'!I28",32300),"条件释放"),
 ("一次性合规本地化后净贡献SAR",("=B29-('预算分项分配'!C4+'预算分项分配'!C5)",7143.27),"库存成本已在单件贡献中扣除；保证金为可退占用，条件/风险储备未动用不计"),
 ("Gate通过数",('=COUNTIF(\'Gate风险方案\'!H4:H9,"通过")',6),"6道Gate"),
 ("高风险数",('=COUNTIF(\'Gate风险方案\'!F13:F20,"高")',1),"风险登记册"),
]
for row,(label,formula,note) in enumerate(overview,13):
    put(ws,row,1,label); put(ws,row,2,formula,fmt=PCT6 if row in (20,26) else NUM2 if row in (23,24,25,27,28,29,32,33,34,35,36,37,38) else INT if row not in (31,) else None); put(ws,row,3,note)
autowidth(ws,[30,24,60]); wrap_all(ws,1)

# SAR pricing sheet
ws=wb.create_sheet("SAR定价测算")
ph=["SKU","中文名称","类目","CNY成本","汇率","SAR成本","基础头程","高温/液体附加","高温敏感","液体膏霜","头程合计","关税率","关税额","履约成本","单件促销","单件本地化","非费率成本","佣金率","支付费率","目标边际率","所需净销价","所需含税价","最低价x.95","竞品含税价","优选价x.95","上市含税价","净销售收入","平台佣金","支付手续费","单件贡献","边际贡献率","竞品价差","超竞品比例"]
ws.cell(1,1,f"{ENTITY} · SAR定价与单位经济测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKUS,4):
    vals=[
      s["sku"],s["name_cn"],s["category"],float(s["cny_cost"]),float(FX_CNY_PER_SAR),
      (f"=ROUND(D{row}/E{row},2)",float(s["product_cost"])),
      float(s["base_inbound"]),(f'=IF(I{row}=1,1.4,0)+IF(J{row}=1,1.1,0)',float(s["heat_surcharge"])),s["heat"],s["liquid"],
      (f"=ROUND(G{row}+H{row},2)",float(s["inbound_cost"])),float(s["duty_rate"]),
      (f"=ROUND((F{row}+K{row})*L{row},2)",float(s["duty_amount"])),
      float(s["fulfillment"]),float(s["marketing_unit"]),float(s["localization_unit"]),
      (f"=ROUND(F{row}+K{row}+M{row}+N{row}+O{row}+P{row},2)",float(s["nonrate_cost"])),
      float(s["commission_rate"]),float(PAYMENT_RATE),float(TARGET_MARGIN),
      (f"=Q{row}/(1-R{row}-S{row}-T{row})",float(s["required_net"])),
      (f"=U{row}*(1+'进入方案总览'!$B$6)",float(s["required_gross_raw"])),
      (f"=CEILING(V{row}-0.95,1)+0.95",float(s["min_price"])),
      float(s["benchmark"]),
      (f"=FLOOR(X{row}*0.95-0.95,1)+0.95",float(s["preferred_price"])),
      (f"=MAX(W{row},Y{row})",float(s["price"])),
      (f"=ROUND(Z{row}/(1+'进入方案总览'!$B$6),2)",float(s["net_revenue"])),
      (f"=ROUND(AA{row}*R{row},2)",float(s["commission_amount"])),
      (f"=ROUND(AA{row}*S{row},2)",float(s["payment_amount"])),
      (f"=ROUND(AA{row}-AB{row}-AC{row}-Q{row},2)",float(s["contribution"])),
      (f"=AD{row}/AA{row}",float(s["margin_rate"])),
      (f"=X{row}-Z{row}",float(s["price_gap"])),
      (f"=(Z{row}-X{row})/X{row}",float(s["over_ratio"]))]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:INT,10:INT,11:NUM2,12:'0.00%',13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:'0.00%',19:'0.00%',20:'0.00%',21:NUM2,22:NUM2,23:NUM2,24:NUM2,25:NUM2,26:NUM2,27:NUM2,28:NUM2,29:NUM2,30:NUM2,31:PCT6,32:NUM2,33:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,30,1,"定价统计",bold=True); ws.merge_cells("A30:G30")
pricing_stats=[
 ("SKU总数","=COUNTA(A4:A27)",24,INT),
 ("边际≥18%数量",'=COUNTIF(AE4:AE27,">=0.18")',24,INT),
 ("边际≥20%数量",'=COUNTIF(AE4:AE27,">=0.2")',16,INT),
 ("最低边际率","=MIN(AE4:AE27)",float(min(s["margin_rate"] for s in SKUS)),PCT6),
 ("最高边际率","=MAX(AE4:AE27)",float(max(s["margin_rate"] for s in SKUS)),PCT6),
 ("平均边际率","=AVERAGE(AE4:AE27)",float(sum(s["margin_rate"] for s in SKUS)/24),PCT6),
]
for row,(name,formula,val,fmt) in enumerate(pricing_stats,31):
    put(ws,row,1,name); put(ws,row,2,(formula,val),fmt=fmt)
autowidth(ws,[11,22,10,11,10,11,11,14,10,10,11,10,11,11,11,13,13,10,10,12,13,13,12,13,12,13,13,12,12,12,13,12,13]); wrap_all(ws,1); ws.freeze_panes="A4"

# SKU scoring sheet
ws=wb.create_sheet("SKU筛选评分")
sh=["SKU","中文名称","需求分","差异化分","认证天数","单件本地化","高温敏感","液体膏霜","履约成本","边际贡献率","竞品价差","超竞品比例","经济得分","合规得分","本地化得分","物流得分","运营得分","加权总分","首发门槛命中","价格硬否决","阶段结论","一次性本地化费","认证费用","初始变体","变体上限","当前激活变体","需求门槛命中","结果说明"]
ws.cell(1,1,f"{ENTITY} · SKU分阶段筛选评分").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKUS,4):
    vals=[
      s["sku"],s["name_cn"],s["demand_score"],s["diff_score"],s["cert_lead"],float(s["localization_unit"]),s["heat"],s["liquid"],float(s["fulfillment"]),
      (f"='SAR定价测算'!AE{row}",float(s["margin_rate"])),(f"='SAR定价测算'!AF{row}",float(s["price_gap"])),(f"='SAR定价测算'!AG{row}",float(s["over_ratio"])),
      (f"=MAX(0,MIN(100,(J{row}-0.12)/(0.38-0.12)*100))",s["econ_score"]),
      (f'=IF(E{row}<=28,100,IF(E{row}<=30,95,IF(E{row}<=35,88,IF(E{row}<=50,72,IF(E{row}<=55,64,IF(E{row}<=65,44,30))))))',s["compliance_score"]),
      (f'=IF(F{row}<=0.8,100,IF(F{row}<=1,85,IF(F{row}<=1.3,70,55)))',s["localization_score"]),
      (f'=100-G{row}*12-H{row}*8-IF(I{row}>=9,15,0)',s["logistics_score"]),
      (f"=ROUND(0.6*O{row}+0.4*P{row},2)",s["ops_score"]),
      (f"=ROUND(0.25*C{row}+0.15*D{row}+0.3*M{row}+0.15*N{row}+0.15*Q{row},2)",s["weighted_score"]),
      (f'=IF(AND(R{row}>=72,K{row}>=0,E{row}<=45,J{row}>=0.2,C{row}>=70),1,0)',1 if s["p1_pass"] else 0),
      (f'=IF(L{row}>0.03,1,0)',1 if s["hard_price_fail"] else 0),
      (f'=IF(T{row}=1,"P3暂缓",IF(S{row}=1,"P1首发",IF(AND(R{row}>=62,J{row}>=0.18,L{row}<=0.03),"P2条件","P3暂缓")))',s["phase"]),
      float(s["localization_once"]),float(s["cert_cost"]),s["variant_initial"],s["variant_cap"],
      (f'=IF(U{row}="P3暂缓",0,Y{row})',s["active_variants"]),
      (f'=IF(C{row}>=70,1,0)',1 if s["demand_score"]>=70 else 0),s["reason"]]
    fmts={3:INT,4:INT,5:INT,6:NUM2,7:INT,8:INT,9:NUM2,10:PCT6,11:NUM2,12:PCT6,13:NUM2,14:INT,15:INT,16:INT,17:NUM2,18:NUM2,19:INT,20:INT,22:NUM2,23:NUM2,24:INT,25:INT,26:INT,27:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,30,1,"筛选统计",bold=True); ws.merge_cells("A30:H30")
selection_stats=[
 ("候选SKU总数","=COUNTA(A4:A27)",24,INT),
 ("P1首发",'=COUNTIF(U4:U27,"P1首发")',8,INT),
 ("P2条件",'=COUNTIF(U4:U27,"P2条件")',9,INT),
 ("P3暂缓",'=COUNTIF(U4:U27,"P3暂缓")',7,INT),
 ("阶段闭合差","=B31-SUM(B32:B34)",0,INT),
 ("初始变体","=SUM(X4:X27)",77,INT),
 ("当前激活变体","=SUM(Z4:Z27)",35,INT),
 ("变体精简率","=1-B37/B36",1-35/77,PCT6),
 ("P1激活变体",'=SUMIF(U4:U27,"P1首发",Z4:Z27)',20,INT),
 ("总分样本标准差","=_xlfn.STDEV.S(R4:R27)",SCORE_STDEV,NUM2),
]
for row,(name,formula,val,fmt) in enumerate(selection_stats,31):
    put(ws,row,1,name); put(ws,row,2,(formula,val),fmt=fmt)
autowidth(ws,[11,22,10,10,10,12,10,10,11,13,11,12,11,10,11,10,10,10,12,11,12,15,12,10,10,13,12,70]); wrap_all(ws,1); ws.freeze_panes="A4"

# Monthly cadence sheet
ws=wb.create_sheet("月度节奏排布")
lastcol=42  # AQ
ws.cell(1,1,f"{ENTITY} · 12个月月度节奏与贡献爬坡").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=lastcol)
put(ws,3,1,"行4为首发SKU单件/基准输入；行7-18为月度实算",bold=True)
# input row 4: L:S base units, T:AA price, AB:AI net revenue, AJ:AQ contribution
for idx,s in enumerate(P1):
    put(ws,4,12+idx,s["base_units"],fmt=INT)
    put(ws,4,20+idx,float(s["price"]),fmt=NUM2)
    put(ws,4,28+idx,float(s["net_revenue"]),fmt=NUM2)
    put(ws,4,36+idx,float(s["contribution"]),fmt=NUM2)
headers=["月份","里程碑","季节系数","总销量","营销预算","固定运营","GMV","净销售","贡献额","运营净贡献","累计净贡献"] + [f"{s['sku']}销量" for s in P1] + [f"{s['sku']}GMV" for s in P1] + [f"{s['sku']}净销售" for s in P1] + [f"{s['sku']}贡献" for s in P1]
for j,h in enumerate(headers,1): put(ws,5,j,h,bold=True,fill=HDR)
for ridx,m in enumerate(MONTHS,7):
    vals=[m["month"],m["milestone"],float(m["factor"]),
          (f"=SUM(L{ridx}:S{ridx})",m["total_units"]),float(m["marketing"]),float(m["fixed_ops"]),
          (f"=SUM(T{ridx}:AA{ridx})",float(m["gmv"])),(f"=SUM(AB{ridx}:AI{ridx})",float(m["net_sales"])),
          (f"=SUM(AJ{ridx}:AQ{ridx})",float(m["contribution"])),(f"=I{ridx}-E{ridx}-F{ridx}",float(m["operating_net"])),
          (f"=J{ridx}" if ridx==7 else f"=K{ridx-1}+J{ridx}",float(m["cumulative"]))]
    for idx,s in enumerate(P1):
        col=12+idx
        vals.append((f"=ROUND({get_column_letter(col)}$4*$C{ridx},0)",m["units"][s["sku"]]))
    for idx,s in enumerate(P1):
        ucol=get_column_letter(12+idx); pcol=get_column_letter(20+idx)
        vals.append((f"={ucol}{ridx}*{pcol}$4",float(D(m["units"][s["sku"]])*s["price"])))
    for idx,s in enumerate(P1):
        ucol=get_column_letter(12+idx); ncol=get_column_letter(28+idx)
        vals.append((f"={ucol}{ridx}*{ncol}$4",float(D(m["units"][s["sku"]])*s["net_revenue"])))
    for idx,s in enumerate(P1):
        ucol=get_column_letter(12+idx); ccol=get_column_letter(36+idx)
        vals.append((f"={ucol}{ridx}*{ccol}$4",float(D(m["units"][s["sku"]])*s["contribution"])))
    fmts={3:'0.00',4:INT,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2}
    for j in range(12,20): fmts[j]=INT
    for j in range(20,43): fmts[j]=NUM2
    for j,v in enumerate(vals,1): put(ws,ridx,j,v,fmt=fmts.get(j))
put(ws,20,1,"合计",bold=True)
total_expect=[("D",float(ANNUAL_UNITS),INT),("E",float(ANNUAL_MARKETING),NUM2),("F",float(ANNUAL_FIXED_OPS),NUM2),("G",float(ANNUAL_GMV),NUM2),("H",float(ANNUAL_NET_SALES),NUM2),("I",float(ANNUAL_CONTRIBUTION),NUM2),("J",float(OPERATING_NET),NUM2)]
for col,val,fmt in total_expect:
    put(ws,20,openpyxl.utils.column_index_from_string(col),(f"=SUM({col}7:{col}18)",val),fmt=fmt,bold=True)
put(ws,20,11,("=K18",float(MONTHS[-1]["cumulative"])),fmt=NUM2,bold=True)
# nested first-positive month index and month text
idx_expr="99"
month_expr='"未转正"'
for i in range(18,6,-1):
    mi=i-6
    idx_expr=f'IF(K{i}>0,{mi},{idx_expr})'
    month_expr=f'IF(K{i}>0,"{MONTHS[mi-1]["month"]}",{month_expr})'
put(ws,21,1,"累计转正月份序号",bold=True); put(ws,21,2,("="+idx_expr,FIRST_POSITIVE_INDEX),fmt=INT)
put(ws,22,1,"累计转正月份",bold=True); put(ws,22,2,("="+month_expr,FIRST_POSITIVE_MONTH))
put(ws,23,1,"营销/GMV",bold=True); put(ws,23,2,("=E20/G20",float(ANNUAL_MARKETING/ANNUAL_GMV)),fmt=PCT6)
put(ws,24,1,"贡献/净销售",bold=True); put(ws,24,2,("=I20/H20",float(ANNUAL_CONTRIBUTION/ANNUAL_NET_SALES)),fmt=PCT6)
put(ws,25,1,"运营净贡献/GMV",bold=True); put(ws,25,2,("=J20/G20",float(OPERATING_NET/ANNUAL_GMV)),fmt=PCT6)
autowidth(ws,[12,48,10,10,12,12,14,14,14,14,14]+[11]*8+[13]*8+[13]*8+[13]*8); wrap_all(ws,1); ws.freeze_panes="L7"

# Logistics sheet
ws=wb.create_sheet("高温物流方案")
lh=["SKU","首批90天销量","落地成本/件","首批库存成本","高温敏感","热链附加/件","年销量","年热链附加","线路与包装"]
ws.cell(1,1,f"{ENTITY} · 高温物流与首批库存方案").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(lh))
for j,h in enumerate(lh,1): put(ws,3,j,h,bold=True,fill=HDR)
sku_row_map={s["sku"]:i+4 for i,s in enumerate(SKUS)}
for idx,s in enumerate(P1):
    row=idx+4; src=sku_row_map[s["sku"]]; unit_col=get_column_letter(12+idx)
    vals=[s["sku"],
          (f"=SUM('月度节奏排布'!{unit_col}10:{unit_col}12)",FIRST90_BY_SKU[s["sku"]]),
          (f"=ROUND('SAR定价测算'!F{src}+'SAR定价测算'!K{src}+'SAR定价测算'!M{src},2)",float(s["landed_cost"])),
          (f"=ROUND(B{row}*C{row},2)",float(D(FIRST90_BY_SKU[s["sku"]])*s["landed_cost"])),s["heat"],
          (f"='SAR定价测算'!H{src}",float(s["heat_surcharge"])),
          (f"=SUM('月度节奏排布'!{unit_col}7:{unit_col}18)",ANNUAL_BY_SKU[s["sku"]]),
          (f"=ROUND(G{row}*F{row},2)",float(D(ANNUAL_BY_SKU[s["sku"]])*s["heat_surcharge"])),
          "45°C/8h验证+夜间转运" if s["heat"] else "常规避热+入库QC"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (2,5,7) else NUM2 if j in (3,4,6,8) else None)
put(ws,12,1,"合计",bold=True)
for col,val,fmt in [(2,float(FIRST90_UNITS),INT),(4,float(INVENTORY_ACTUAL),NUM2),(7,float(ANNUAL_UNITS),INT),(8,float(HEAT_SURCHARGE_ANNUAL),NUM2)]:
    L=get_column_letter(col); put(ws,12,col,(f"=SUM({L}4:{L}11)",val),fmt=fmt,bold=True)
put(ws,15,1,"线路设计",bold=True); ws.merge_cells("A15:I15")
for j,h in enumerate(["环节","线路/动作","时效","温度控制","异常处置","Owner"],1): put(ws,16,j,h,bold=True,fill=HDR)
lanes=[
 ["头程海运","上海/宁波—Jeddah Islamic Port","28-32天","集装箱避热","单证预审失败则延后订舱","物流经理"],
 ["港到仓","Jeddah—Riyadh noon FC","3-5天","热敏品夜间转运","温度记录缺失则隔离批次","物流经理"],
 ["末端履约","noon FC—消费者","平台SLA","白天暴露≤4h","客诉聚集即停售复盘","平台运营"],
]
for row,vals in enumerate(lanes,17):
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,22,1,"物流闭合指标",bold=True); ws.merge_cells("A22:C22")
for j,h in enumerate(["指标","数值","说明"],1): put(ws,23,j,h,bold=True,fill=HDR)
log_metrics=[
 ("P1热敏SKU数",'=COUNTIFS(\'SKU筛选评分\'!U4:U27,"P1首发",\'SKU筛选评分\'!G4:G27,1)',HEAT_P1,"COUNTIFS复算"),
 ("年热链附加SAR","=H12",float(HEAT_SURCHARGE_ANNUAL),"S-16热敏附加"),
 ("首批库存预算SAR","=CEILING(D12,100)",float(INVENTORY_BUDGET),"100 SAR粒度上进"),
 ("预算上进余量SAR","=B26-D12",float(INVENTORY_BUFFER),"不得为负"),
]
for row,(name,formula,val,note) in enumerate(log_metrics,24):
    put(ws,row,1,name); put(ws,row,2,(formula,val),fmt=INT if row==24 else NUM2); put(ws,row,3,note)
autowidth(ws,[11,14,14,16,10,14,12,14,42,18,20,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# Compliance sheet
ws=wb.create_sheet("合规认证前置")
ch=["SKU","阶段结论","认证类型","认证费SAR","认证天数","P1标记","P1认证费","P2标记","P2认证费","目标完成日","前置判断"]
ws.cell(1,1,f"{ENTITY} · 合规认证前置台账").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
cert_target_serial=float(to_excel(LAUNCH_DATE-timedelta(days=10)))
for row,s in enumerate(SKUS,4):
    vals=[s["sku"],(f"='SKU筛选评分'!U{row}",s["phase"]),s["cert_type"],float(s["cert_cost"]),s["cert_lead"],
          (f'=IF(B{row}="P1首发",1,0)',1 if s["phase"]=="P1首发" else 0),
          (f'=IF(F{row}=1,D{row},0)',float(s["cert_cost"] if s["phase"]=="P1首发" else Decimal(0))),
          (f'=IF(B{row}="P2条件",1,0)',1 if s["phase"]=="P2条件" else 0),
          (f'=IF(H{row}=1,D{row},0)',float(s["cert_cost"] if s["phase"]=="P2条件" else Decimal(0))),
          ("='进入方案总览'!$B$4-10",cert_target_serial),
          (f'=IF(AND(B{row}="P1首发",E{row}<=45),"可前置",IF(B{row}="P1首发","排期超期","条件排期"))',"可前置" if s["phase"]=="P1首发" and s["cert_lead"]<=45 else "排期超期" if s["phase"]=="P1首发" else "条件排期")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (4,7,9) else INT if j in (5,6,8) else "yyyy-mm-dd" if j==10 else None)
put(ws,28,1,"合计",bold=True)
for col,val,fmt in [(4,float(sum(s["cert_cost"] for s in SKUS)),NUM2),(6,float(len(P1)),INT),(7,float(CERT_P1),NUM2),(8,float(len(P2)),INT),(9,float(CERT_P2),NUM2)]:
    L=get_column_letter(col); put(ws,28,col,(f"=SUM({L}4:{L}27)",val),fmt=fmt,bold=True)
put(ws,31,1,"认证闭合指标",bold=True); ws.merge_cells("A31:D31")
for j,h in enumerate(["指标","数值","口径","说明"],1): put(ws,32,j,h,bold=True,fill=HDR)
p1_lead_formula="=MAX("+",".join(f"E{sku_row_map[sid]}" for sid in P1_IDS)+")"
cert_metrics=[
 ("P1认证可前置覆盖",'=COUNTIFS(B4:B27,"P1首发",E4:E27,"<=45")/COUNTIF(B4:B27,"P1首发")',1.0,"COUNTIFS复算","8/8"),
 ("P1最长认证天数",p1_lead_formula,35,"P1最大值","≤45天"),
 ("P1认证费","=G28",float(CERT_P1),"不含共享合规","19600"),
 ("P2认证储备","=I28",float(CERT_P2),"Gate4条件释放","32300"),
 ("P3暂缓认证费","=D28-G28-I28",float(CERT_P3),"不进入当前预算","20000"),
 ("认证费用闭合差","=D28-G28-I28-B37",0,"全量-P1-P2-P3","0"),
]
for row,(name,formula,val,basis,note) in enumerate(cert_metrics,33):
    put(ws,row,1,name); put(ws,row,2,(formula,val),fmt=PCT6 if row==33 else NUM2 if row not in (34,) else INT); put(ws,row,3,basis); put(ws,row,4,note)
autowidth(ws,[11,12,30,13,10,10,13,10,13,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Budget sheet
ws=wb.create_sheet("预算分项分配")
bh=["编码","分项","金额SAR","性质","计算依据","占比","释放Gate"]
ws.cell(1,1,f"{ENTITY} · 沙特 noon 进入预算分项分配").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
budget_formulas=[
 '=SUMIF(\'SKU筛选评分\'!$U$4:$U$27,"P1首发",\'SKU筛选评分\'!$W$4:$W$27)+\'口径与源数据\'!$B$5',
 '=SUMIF(\'SKU筛选评分\'!$U$4:$U$27,"P1首发",\'SKU筛选评分\'!$V$4:$V$27)+\'口径与源数据\'!$B$6',
 "='高温物流方案'!B26",
 "='月度节奏排布'!E20",
 "='口径与源数据'!B7",
 "='月度节奏排布'!F20",
 '=SUMIF(\'SKU筛选评分\'!$U$4:$U$27,"P2条件",\'SKU筛选评分\'!$W$4:$W$27)+SUMIF(\'SKU筛选评分\'!$U$4:$U$27,"P2条件",\'SKU筛选评分\'!$V$4:$V$27)',
 "='进入方案总览'!B9-SUM(C4:C10)",
]
for row,(line,formula) in enumerate(zip(BUDGET_LINES,budget_formulas),4):
    vals=[line["code"],line["name"],(formula,float(line["amount"])),line["nature"],line["basis"],(f"=C{row}/$C$12",float(line["amount"]/BUDGET_CAP)),line["gate"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j==3 else PCT6 if j==6 else None)
put(ws,12,1,"合计",bold=True); put(ws,12,2,"预算分项合计",bold=True); put(ws,12,3,("=SUM(C4:C11)",float(BUDGET_TOTAL)),fmt=NUM2,bold=True); put(ws,12,6,("=SUM(F4:F11)",1.0),fmt=PCT6,bold=True)
put(ws,14,1,"预算闭合差",bold=True); put(ws,14,3,("=C12-'进入方案总览'!B9",0.0),fmt=NUM2)
put(ws,15,1,"刚性投入",bold=True); put(ws,15,3,('=SUMIF(D4:D11,"刚性投入",C4:C11)',float(BUDGET_COMMITTED)),fmt=NUM2); put(ws,15,6,("=C15/C12",float(BUDGET_COMMITTED/BUDGET_CAP)),fmt=PCT6)
put(ws,16,1,"条件储备",bold=True); put(ws,16,3,('=SUMIF(D4:D11,"条件储备",C4:C11)',float(BUDGET_CONDITIONAL)),fmt=NUM2); put(ws,16,6,("=C16/C12",float(BUDGET_CONDITIONAL/BUDGET_CAP)),fmt=PCT6)
put(ws,17,1,"风险储备",bold=True); put(ws,17,3,('=SUMIF(D4:D11,"风险储备",C4:C11)',float(BUDGET_RESERVE)),fmt=NUM2); put(ws,17,6,("=C17/C12",float(BUDGET_RESERVE/BUDGET_CAP)),fmt=PCT6)
autowidth(ws,[10,26,16,14,58,14,12]); wrap_all(ws,1)

# Gate and risk sheet
ws=wb.create_sheet("Gate风险方案")
gh=["Gate","计划日期","阶段","准入/退出标准","指标","阈值","当前值","状态","责任岗位"]
ws.cell(1,1,f"{ENTITY} · Gate与风险方案").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
gate_rows=[
 ("G0",14,"范围冻结","候选池、单平台SAR口径、预算上限冻结","P1 SKU数",8,('=COUNTIF(\'SKU筛选评分\'!U4:U27,"P1首发")',8),'=IF(G{r}>=F{r},"通过","阻断")',"渠道拓展经理"),
 ("G1",45,"认证前置","P1认证均可在上架前完成","P1认证覆盖率",1,('=COUNTIFS(\'合规认证前置\'!B4:B27,"P1首发",\'合规认证前置\'!E4:E27,"<=45")/COUNTIF(\'合规认证前置\'!B4:B27,"P1首发")',1),'=IF(G{r}>=F{r},"通过","阻断")',"合规专员"),
 ("G2",81,"阿语本地化","P1阿语详情页、标签、RTL QA、变体精简完成","P1激活变体",20,('=SUMIF(\'SKU筛选评分\'!U4:U27,"P1首发",\'SKU筛选评分\'!Z4:Z27)',20),'=IF(G{r}>=F{r},"通过","阻断")',"本地化经理"),
 ("G3",92,"首发上架","首批90天库存预算无缺口","库存预算余量SAR",0,("='高温物流方案'!B27",float(INVENTORY_BUFFER)),'=IF(G{r}>=F{r},"通过","阻断")',"供应链计划"),
 ("G4",214,"扩张评审","2027-01当月运营净贡献为正","当月运营净贡献SAR",0,("='月度节奏排布'!J13",float(MONTHS[6]["operating_net"])),'=IF(G{r}>F{r},"通过","阻断")',"商业分析专员"),
 ("G5",334,"热链年度复盘","累计贡献第9个月前转正且热链验证完成","转正月份序号",9,("='月度节奏排布'!B21",FIRST_POSITIVE_INDEX),'=IF(G{r}<=F{r},"通过","阻断")',"渠道战略专员"),
]
for row,(gate,offset,stage,criteria,metric,threshold,current,status_tpl,owner) in enumerate(gate_rows,4):
    expected_date=float(to_excel(PLAN_START+timedelta(days=offset)))
    vals=[gate,(f"='进入方案总览'!$B$3+{offset}",expected_date),stage,criteria,metric,threshold,current,(status_tpl.format(r=row),"通过"),owner]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==2 else NUM2 if j in (6,7) and row not in (5,) else PCT6 if row==5 and j in (6,7) else INT if j in (6,7) else None)
put(ws,12,1,"风险登记册（概率×影响）",bold=True); ws.merge_cells("A12:I12")
rh=["风险ID","风险","概率","影响","分值","等级","缓解动作","触发器","Owner"]
for j,h in enumerate(rh,1): put(ws,13,j,h,bold=True,fill=HDR)
risk_rows=[
 ("R1","SFDA/玩具认证延迟",3,4,"P2储备分段释放，认证周报升级","任一认证里程碑滑期>7天","合规专员"),
 ("R2","高温导致膏霜/热敏品性能下降",3,5,"45°C/8h验证、夜间转运、批次隔离","热冲击测试失败或温度记录缺失","物流经理"),
 ("R3","阿语RTL或标签信息错误",2,4,"母语审校+平台Listing预审","平台审核驳回或消费者投诉","本地化经理"),
 ("R4","SAR/CNY汇率波动",3,3,"风险储备+季度价格复核","汇率偏离预算>3%","财务分析师"),
 ("R5","Yellow Friday断货",2,5,"首批90天库存+峰值周补货","可售库存低于21天","供应链计划"),
 ("R6","低价SKU价格竞争加剧",4,3,"低价品暂缓，聚焦套装与差异化","竞品降价超5%","渠道拓展经理"),
 ("R7","清关单证不一致",2,4,"单证双人复核+到港前预审","查验或补件","物流经理"),
 ("R8","平台账户/类目审核延迟",1,5,"共享合规预算前置，预留替代类目路径","审核超10个工作日","平台运营"),
]
for row,(rid,risk,prob,impact,mitigation,trigger,owner) in enumerate(risk_rows,14):
    score=prob*impact; level="高" if score>=15 else "中" if score>=8 else "低"
    vals=[rid,risk,prob,impact,(f"=C{row}*D{row}",score),(f'=IF(E{row}>=15,"高",IF(E{row}>=8,"中","低"))',level),mitigation,trigger,owner]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,4,5) else None)
put(ws,24,1,"风险统计",bold=True); ws.merge_cells("A24:D24")
risk_stats=[("高风险",'=COUNTIF(F14:F21,"高")',1),("中风险",'=COUNTIF(F14:F21,"中")',6),("低风险",'=COUNTIF(F14:F21,"低")',1),("Gate通过数",'=COUNTIF(H4:H9,"通过")',6)]
for row,(name,formula,val) in enumerate(risk_stats,25):
    put(ws,row,1,name); put(ws,row,2,(formula,val),fmt=INT)
autowidth(ws,[10,14,16,54,22,12,14,10,18]); wrap_all(ws,1)

# Source and audit sheet
ws=wb.create_sheet("口径与源数据")
ws.cell(1,1,f"{ENTITY} · 口径说明与源数据快照").font=TF; ws.merge_cells("A1:Z1")
for j,h in enumerate(["参数","值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
params=[
 ("汇率CNY/SAR",float(FX_CNY_PER_SAR),"附件01/03"),
 ("共享合规成本SAR",float(SHARED_COMPLIANCE),"进口人、平台类目与合规代理"),
 ("共享本地化成本SAR",float(SHARED_LOCALIZATION),"阿语母版、RTL模板与QA"),
 ("平台保证金SAR",float(PLATFORM_DEPOSIT),"保证金与履约预充"),
 ("库存预算粒度SAR",float(INVENTORY_ROUNDING),"向上取整"),
 ("进入预算上限SAR",float(BUDGET_CAP),"含刚性/条件/风险储备"),
 ("固定运营SAR/月",float(FIXED_OPS_MONTHLY),"12个月"),
 ("竞品容忍",float(COMPETITOR_TOLERANCE),"上市价超竞品3%即P3"),
 ("目标边际率",float(TARGET_MARGIN),"最低单位经济门槛"),
]
for row,(a,b,c) in enumerate(params,4): put(ws,row,1,a); put(ws,row,2,b,fmt=NUM2); put(ws,row,3,c)
notes=[
 ("区隔","本题为沙特 noon 单平台SAR方案，不是泰国Shopee THB题，也不是印尼Tokopedia+TikTok Shop双平台IDR题。"),
 ("阿语本地化","阿语名称、RTL详情页、标签与变体精简是进入门槛；P3当前激活变体为0。"),
 ("合规前置","P1未在Gate2前完成认证不得上架；SFDA/玩具类P2只在Gate4后释放。"),
 ("高温物流","45°C/8h包装验证、夜间转运和白天暴露≤4h为热链硬控制。"),
 ("促销与营销边界","单件促销是随销量发生的券/广告分摊；月度营销预算是媒介与活动预算，两者不重复。"),
 ("金额精度","Decimal+ROUND_HALF_UP保留2位；百分比输出6位小数。"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对。"),
]
for row,(a,b) in enumerate(notes,14): put(ws,row,1,a,bold=True); put(ws,row,2,b)
ws.cell(23,1,"SKU输入快照（附件02/03/04合并只读镜像）").font=TF; ws.merge_cells("A23:Z23")
snap_headers=["SKU","中文名","阿语名","类目","CNY成本","竞品价","佣金率","关税率","履约","基础头程","高温","液体","营销/件","本地化/件","需求","差异化","认证类型","认证费","认证天数","一次性本地化","基准月销","初始变体","变体上限"]
for j,h in enumerate(snap_headers,1): put(ws,24,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKUS,25):
    vals=[s["sku"],s["name_cn"],s["name_ar"],s["category"],float(s["cny_cost"]),float(s["benchmark"]),float(s["commission_rate"]),float(s["duty_rate"]),float(s["fulfillment"]),float(s["base_inbound"]),s["heat"],s["liquid"],float(s["marketing_unit"]),float(s["localization_unit"]),s["demand_score"],s["diff_score"],s["cert_type"],float(s["cert_cost"]),s["cert_lead"],float(s["localization_once"]),s["base_units"],s["variant_initial"],s["variant_cap"]]
    fmts={5:NUM2,6:NUM2,7:'0.00%',8:'0.00%',9:NUM2,10:NUM2,11:INT,12:INT,13:NUM2,14:NUM2,15:INT,16:INT,18:NUM2,19:INT,20:NUM2,21:INT,22:INT,23:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(51,1,"月度输入快照（附件05只读镜像）").font=TF; ws.merge_cells("A51:E51")
for j,h in enumerate(["月份","里程碑","季节系数","营销预算","固定运营"],1): put(ws,52,j,h,bold=True,fill=HDR)
for row,m in enumerate(MONTHS,53):
    vals=[m["month"],m["milestone"],float(m["factor"]),float(m["marketing"]),float(m["fixed_ops"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt='0.00' if j==3 else NUM2 if j in (4,5) else None)
autowidth(ws,[22,22,44,10,12,12,10,10,10,12,8,8,10,12,9,10,28,12,10,14,10,10,10]); wrap_all(ws,1)

# Save and independent readback validation.
name="沙特noon渠道进入方案.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final phase counts and core bridges from read-back cached evidence.
sel=wv["SKU筛选评分"]
readback_counts=Counter(sel.cell(r,21).value for r in range(4,28))
assert readback_counts == CNT,(readback_counts,CNT)
assert sum(sel.cell(r,26).value for r in range(4,28)) == VARIANT_ACTIVE_TOTAL
assert wv["月度节奏排布"]["D20"].value == ANNUAL_UNITS
assert abs(wv["预算分项分配"]["C14"].value) < 1e-8
assert wv["合规认证前置"]["B33"].value == 1
# XML cache presence.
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

# ---------- stats, spec, docs and forbidden-brand scan ----------
ids_text={p:"、".join(s["sku"] for s in SKUS if s["phase"]==p) for p in PHASE_ORDER}
RESULT_PCT={p:pct6(D(CNT[p])/D(len(SKUS))) for p in PHASE_ORDER}
TODAY=date.today().isoformat()
BUDGET_BY_CODE={x["code"]:x for x in BUDGET_LINES}
CLOSURE_DIFFS={
 "phase_count":sum(CNT.values())-len(SKUS),
 "variant_bridge":VARIANT_ACTIVE_TOTAL-(VARIANT_P1_ACTIVE+VARIANT_P2_ACTIVE),
 "budget_total":float(BUDGET_TOTAL-BUDGET_CAP),
 "budget_components":float(BUDGET_COMMITTED+BUDGET_CONDITIONAL+BUDGET_RESERVE-BUDGET_CAP),
 "monthly_units":sum(m["total_units"] for m in MONTHS)-ANNUAL_UNITS,
 "monthly_contribution":float(ANNUAL_CONTRIBUTION-ANNUAL_MARKETING-ANNUAL_FIXED_OPS-OPERATING_NET),
 "inventory_buffer":float(INVENTORY_BUDGET-INVENTORY_ACTUAL-INVENTORY_BUFFER),
 "cert_bridge":float(CERT_P1+CERT_P2+CERT_P3-sum(s["cert_cost"] for s in SKUS)),
 "localization_bridge":float(LOC_P1+LOC_P2+LOC_P3-sum(s["localization_once"] for s in SKUS)),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "sku_total":len(SKUS),"phase_counts":{p:CNT[p] for p in PHASE_ORDER},"phase_ids":{p:ids_text[p].split("、") for p in PHASE_ORDER},"phase_pct6":RESULT_PCT,
 "p1_ids":P1_IDS,"p2_ids":P2_IDS,"p3_ids":P3_IDS,
 "weighted_score_mean":SCORE_MEAN,"weighted_score_stdev":SCORE_STDEV,
 "margin_ge18_count":MARGIN_GE18,"margin_ge20_count":MARGIN_GE20,
 "margin_min":float(min(s["margin_rate"] for s in SKUS)),"margin_max":float(max(s["margin_rate"] for s in SKUS)),"margin_avg":float(sum(s["margin_rate"] for s in SKUS)/24),
 "variant_initial_total":VARIANT_INITIAL_TOTAL,"variant_active_total":VARIANT_ACTIVE_TOTAL,"variant_reduction_rate":1-VARIANT_ACTIVE_TOTAL/VARIANT_INITIAL_TOTAL,
 "variant_p1_initial":VARIANT_P1_INITIAL,"variant_p1_active":VARIANT_P1_ACTIVE,"variant_p1_reduction_rate":1-VARIANT_P1_ACTIVE/VARIANT_P1_INITIAL,
 "certification_cost_p1":float(CERT_P1),"certification_cost_p2":float(CERT_P2),"certification_cost_p3":float(CERT_P3),"certification_cost_total":float(sum(s["cert_cost"] for s in SKUS)),
 "localization_cost_p1":float(LOC_P1),"localization_cost_p2":float(LOC_P2),"localization_cost_p3":float(LOC_P3),"localization_cost_total":float(sum(s["localization_once"] for s in SKUS)),
 "heat_sensitive_total":HEAT_TOTAL,"heat_sensitive_p1":HEAT_P1,
 "annual_units":ANNUAL_UNITS,"annual_gmv_sar":float(ANNUAL_GMV),"annual_net_sales_sar":float(ANNUAL_NET_SALES),"annual_contribution_sar":float(ANNUAL_CONTRIBUTION),
 "contribution_rate_net_sales":float(ANNUAL_CONTRIBUTION/ANNUAL_NET_SALES),"annual_marketing_sar":float(ANNUAL_MARKETING),"annual_fixed_ops_sar":float(ANNUAL_FIXED_OPS),
 "operating_net_sar":float(OPERATING_NET),"fully_loaded_net_sar":float(FULLY_LOADED_NET),"first_positive_month_index":FIRST_POSITIVE_INDEX,"first_positive_month":FIRST_POSITIVE_MONTH,
 "marketing_to_gmv_rate":float(ANNUAL_MARKETING/ANNUAL_GMV),"operating_net_to_gmv_rate":float(OPERATING_NET/ANNUAL_GMV),
 "monthly_units":[m["total_units"] for m in MONTHS],"monthly_gmv_sar":[float(m["gmv"]) for m in MONTHS],"monthly_contribution_sar":[float(m["contribution"]) for m in MONTHS],"monthly_operating_net_sar":[float(m["operating_net"]) for m in MONTHS],"monthly_cumulative_sar":[float(m["cumulative"]) for m in MONTHS],
 "first90_units":FIRST90_UNITS,"inventory_actual_sar":float(INVENTORY_ACTUAL),"inventory_budget_sar":float(INVENTORY_BUDGET),"inventory_buffer_sar":float(INVENTORY_BUFFER),"heat_surcharge_annual_sar":float(HEAT_SURCHARGE_ANNUAL),
 "budget_cap_sar":float(BUDGET_CAP),"budget_total_sar":float(BUDGET_TOTAL),"budget_committed_sar":float(BUDGET_COMMITTED),"budget_conditional_sar":float(BUDGET_CONDITIONAL),"budget_reserve_sar":float(BUDGET_RESERVE),
 "budget_lines":{x["code"]:{"name":x["name"],"amount":float(x["amount"]),"nature":x["nature"],"share":float(x["amount"]/BUDGET_CAP)} for x in BUDGET_LINES},
}

skill_desc="渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。"
roles="渠道拓展经理、海外运营经理、渠道战略专员、市场进入经理、商业分析专员、增长策略经理"
ability_options="SKU分阶段筛选 ||| 泰铢定价计算 ||| 预算分项分配 ||| 月度节奏排布 ||| Gate与风险方案输出 [5/5]"

prompt=f"""你是{ENTITY}渠道拓展经理。公司计划在2026-07-01启动沙特 noon 单平台进入项目，2026-10-01首发上架，计划期至2027-06-30。请基于附件底表制定《沙特noon渠道进入方案.xlsx》，供G0~G5评审、首发执行和P2扩张决策使用。

现提供：附件01进入任务书与测算规则；附件02候选SKU与阿语本地化清单（24个SKU、77个初始变体、阿语名称与本地化成本）；附件03 SAR定价与单位经济底表（CNY成本、竞品含税价、佣金/关税/履约/促销/本地化）；附件04高温物流与合规认证台账（认证费/天数、热敏与液体标记、线路验证）；附件05预算节奏与Gate风险矩阵（12个月季节系数、营销预算、预算参数、Gate阈值、风险概率影响）。

请完成：①SKU分阶段筛选：按需求25%+差异化15%+经济性30%+合规15%+运营15%计算加权分，并按总分≥72、价差≥0、认证≤45天、边际≥20%、需求分≥70判定P1首发；上市价超竞品3%即P3暂缓，其余符合条件者进P2；②SAR定价计算：以1 SAR=1.92 CNY、15% VAT、1.5%支付费率、目标边际18%测算最低x.95价和优选x.95价，输出上市价、净销售收入、单件贡献和边际率；单件促销为变动成本，月度营销预算为媒介与活动预算，两者不得混同；③预算分项分配：450000 SAR预算上限内分配合规认证前置、阿语本地化、首批90天库存、营销、平台保证金、本地固定运营、P2条件储备和风险储备，分项合计必须闭合；④月度节奏排布：按季节系数生成2026-07至2027-06销量、GMV、净销售、贡献、营销、固定运营和累计净贡献；⑤高温物流与合规认证前置：明确45°C/8h验证、夜间转运、首批库存成本、热链附加和P1/P2认证费用；⑥输出G0~G5 Gate、风险等级、责任岗位、阻断动作和预算/计数勾稽。

注意：本题是沙特 noon 单平台SAR进入方案，不是泰国Shopee泰铢方案，也不是印尼双平台IDR方案。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；24个SKU三阶段计数、77→35变体精简、450000 SAR预算、12个月节奏和认证/本地化桥接必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《沙特noon渠道进入方案》目标结论
（{ENTITY} · 沙特 noon 单平台 · SAR口径 · 2026-07-01至2027-06-30）

一、进入结论
24个候选SKU完成三阶段筛选：P1首发8个（S-01/S-02/S-09/S-10/S-11/S-14/S-16/S-23）、P2条件扩张9个、P3暂缓7个，占比为33.333333%/37.500000%/29.166667%，计数闭合24。首发覆盖喂养、纺织和出行三类；S-16推车凉席作为唯一首发高温敏感SKU纳入热链验证。

二、SKU精简与阿语本地化
候选池初始77个变体，当前激活35个，精简率54.545455%；P1由29个初始变体精简为20个，精简率31.034483%。P1一次性本地化费19400.00 SAR，共享阿语母版与RTL QA 6800.00 SAR，首发本地化预算26200.00 SAR；P2条件本地化储备22400.00 SAR。阿语品名、年龄段、材质、原产国、警示语和护理说明未完成不得过G2。

三、SAR定价与单位经济
全部24个SKU均达到18%最低边际率，16个达到20%首发边际线；边际率最低18.429319%、最高45.653490%、平均28.202802%。定价规则为竞品95%心理x.95价与目标边际最低x.95价取高；7个低价/高合规SKU因上市价超竞品3%以上进入P3，避免用不可持续价格进入沙特 noon。

四、预算分配
450000.00 SAR预算闭合：合规认证前置27400.00、阿语本地化26200.00、首批90天库存70500.00、首发营销132000.00、平台保证金25000.00、本地固定运营84000.00、P2认证与本地化储备54700.00、风险/汇率/热链应急30200.00。刚性投入365100.00 SAR、条件储备54700.00 SAR、风险储备30200.00 SAR，预算差0.00；P2库存与追加营销不自动释放，须随Gate4另案审批。

五、月度节奏与贡献
首发8 SKU年销量13125件，年GMV 900680.75 SAR，净销售783216.59 SAR，贡献额276743.27 SAR，贡献/净销售35.334194%。营销132000.00 SAR、固定运营84000.00 SAR后，运营净贡献60743.27 SAR；累计净贡献在第9个月（2027-03）转正。扣除P1一次性合规与本地化后净贡献7143.27 SAR；平台保证金为可退占用，P2条件储备和风险储备未触发时不计入当期损益。

六、物流、认证、Gate与风险
首批90天销量3798件，对应库存落地成本70440.12 SAR，按100 SAR粒度上进预算70500.00 SAR，余量59.88 SAR。P1年热链附加2226.00 SAR。P1认证费19600.00 SAR且8/8可在45天内前置，最长35天；P2认证储备32300.00 SAR。G0~G5六道Gate均通过；风险登记册高/中/低为1/6/1，最高风险是高温导致性能下降，执行45°C/8h验证、夜间转运和批次隔离。"""

steps=[
 "锁定口径：沙特 noon 单平台、SAR币种、2026-07-01至2027-06-30计划期；读取附件01的汇率、VAT、支付费率、目标边际、价格容忍和Gate阈值。",
 "SKU分阶段筛选：合并附件02~04的24个SKU输入，计算经济/合规/本地化/物流分项分和加权总分，按五项首发门槛、3%价格硬约束和P2条件线输出P1/P2/P3。",
 "SAR定价计算：逐SKU折算SAR成本、头程、关税、履约、营销、本地化、佣金和支付费，生成最低x.95价、优选x.95价、上市价、净销售、单件贡献和边际率。",
 "预算分项分配：汇总P1认证与本地化、共享合规/母版、首批90天库存、12个月营销、平台保证金、固定运营、P2储备和风险储备，校验450000 SAR闭合。",
 "月度节奏排布：按附件05季节系数和首发SKU基准月销生成12个月销量、GMV、净销售、贡献、运营净贡献和累计转正月份。",
 "输出Gate与风险：把认证前置、阿语本地化、热链验证、库存余量、扩张评审和年度复盘映射到G0~G5，按概率×影响分级并给出Owner和阻断动作。",
]

rubrics=[
 ["SKU分阶段筛选完整且规则正确","24个SKU必须全部判定且互斥分为P1首发8、P2条件9、P3暂缓7；P1名单为S-01/S-02/S-09/S-10/S-11/S-14/S-16/S-23","分阶段筛选决定首发资源聚焦度，不能把高分但认证/价格不满足的SKU直接首发","附件01测算规则、附件02 SKU池、交付物SKU筛选评分","三阶段8/9/7合计24；P1五项门槛同时满足，计数容差±0","允许调整评分表列序，但权重、门槛、价格硬否决和名单不得改变","只按需求分排序、不做价格/认证门槛，或三阶段合计不是24——筛选失败"],
 ["SAR币种定价与单位经济计算正确","必须使用1 SAR=1.92 CNY、15% VAT、1.5%支付费率和目标边际18%；输出上市含税价、净销售、佣金、支付费、单件贡献、边际率","沙特 noon 以SAR消费者含税价交易，币种和VAT口径错误会连锁污染贡献与预算","附件03定价输入、交付物SAR定价测算","24/24 SKU边际≥18%，16/24≥20%；最低18.429319%、最高45.653490%，金额容差±0.01","允许增加汇率敏感性，但不得改币种、VAT或x.95心理价规则","把SAR当THB/IDR、用含税价直接当净销售、漏算支付费或佣金——定价失败"],
 ["价格竞争力与暂缓边界正确","上市价超竞品3%以上必须P3；S-04/S-07/S-18/S-19/S-20/S-21/S-22共7个低价或高合规SKU暂缓","价格硬约束防止低价日用品在沙特平台陷入不可持续价格战","附件01价格规则、附件03竞品基准、交付物SKU筛选评分","价格硬否决7个；其余17个上市价不高于竞品或价差≥0，容差±0","允许补充竞品区间分析，但最终P3名单必须一致","为提高GMV强行首发低价SKU，或只报毛利不看竞品价差——边界错误"],
 ["阿语本地化与SKU精简正确","77个初始变体须精简为当前激活35个；P1为29→20；P1本地化19400.00 SAR、共享6800.00 SAR、首发预算26200.00 SAR","阿语RTL、标签和变体精简直接影响沙特消费者理解、平台审核和履约效率","附件02阿语本地化清单、交付物SKU筛选评分/预算分项分配","总精简率54.545455%，P1精简率31.034483%；金额容差±0.01","允许细化到文案字段，但P3当前激活变体必须按0计","只做翻译不精简变体、漏RTL QA或把P3变体计入当前激活——本地化失败"],
 ["合规认证前置判定正确","P1认证费19600.00 SAR，8/8可在45天内前置且最长35天；P2认证储备32300.00 SAR；全量认证桥19600+32300+20000=71900","沙特母婴类目认证是上架前置条件，SFDA/玩具类周期必须进入Gate而非事后补证","附件04认证清单、交付物合规认证前置","P1/P2/P3认证费为19600/32300/20000，计数与金额容差±0","允许按证书类型另列明细，但P1未完成认证不得上架的优先级不得降低","把认证当成上架后补件、漏算SFDA/玩具周期或费用桥不闭合——合规失败"],
 ["高温物流与首批库存测算正确","首批90天销量3798件、落地库存成本70440.12 SAR、预算按100 SAR上进70500.00 SAR、余量59.88 SAR；P1年热链附加2226.00 SAR","沙特高温会造成热敏和膏霜品性能风险，热链成本与验证必须前置到进入方案","附件04高温物流台账、交付物高温物流方案","库存成本、预算上进和热链附加金额容差±0.01；P1热敏SKU=1","允许增加温区或保险方案，但45°C/8h验证、夜间转运和暴露≤4h不得删除","只报海运价不算热链附加，或首批库存与月度销量脱节——物流失败"],
 ["预算分项分配闭合正确","450000.00 SAR必须分为27400/26200/70500/132000/25000/84000/54700/30200八项；刚性365100、条件54700、风险30200","渠道进入预算必须同时覆盖刚性投入、条件扩张和风险缓冲，缺一不可","附件05预算参数、交付物预算分项分配","预算合计450000.00、闭合差0.00，占比合计100.000000%","允许调整展示顺序，但不得挪用P2条件储备或删掉风险储备","只列营销和库存、漏认证/本地化/固定运营，或分项合计不等于上限——预算失败"],
 ["月度节奏排布与贡献爬坡正确","2026-07至2027-06总销量13125件、GMV 900680.75 SAR、净销售783216.59 SAR、贡献276743.27 SAR；运营净贡献60743.27 SAR，累计第9个月2027-03转正","月度节奏把SKU、价格、营销和固定费连接起来，是Gate4扩张和备货决策依据","附件05月度节奏输入、交付物月度节奏排布","月度销量合计13125；营销132000、固定运营84000；首转正月份序号9，容差±0","允许增加周粒度执行表，但季节系数和月度勾稽不得改变","只做年度总数不排月、把累计转正算错或漏掉 pre-launch 费用——节奏失败"],
 ["统计闭合、舍入与OOXML公式缓存正确","阶段24、变体77→35、认证71900、本地化54800、预算450000、12个月销量13125均须闭合；金额Decimal+ROUND_HALF_UP两位，百分比6位小数","进入方案用于跨部门审批，计数、金额、公式缓存任何一项不一致都会造成不可复算","交付物全部工作表，特别是进入方案总览/预算分项分配/合规认证前置","所有勾稽差=0.00；交付物真实公式+OOXML缓存回读零误差","允许增加校验行，但不得用静态文本替代公式或改变精度","硬编码结果、公式无缓存、百分比少于6位或计数桥不闭合——统计失败"],
 ["进入策略洞察与风险行动（加分项）","提出至少1条基于实算结果的策略建议，例如用S-16验证热链后再释放3个P2热敏/膏霜SKU、将S-13/S-15作为高客单P2利润池、或把30200 SAR风险储备优先用于汇率和热链异常","加分项考察把测算转化为进入顺序、资源释放和风险控制的能力","交付物进入方案总览、SKU筛选评分、Gate风险方案","建议必须引用具体SKU、金额、月份或比例，不得为空泛表述","允许等价洞察，如Yellow Friday库存纪律或斋月窗口后价格复盘","只复述结论、无数据支撑，或建议绕过认证/热链Gate直接上架——不构成加分"],
]

spec={
 "tid":TID,"s2":"渠道战略与拓展工作流","s3":"制定渠道进入方案","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"9年跨境母婴渠道拓展与中东市场进入经验，主导过沙特noon、Amazon.sa及海湾线下母婴连锁的进入评审；熟悉SAR含税定价、SKU分阶段筛选、阿语本地化与RTL QA、SASO/SABER/SFDA/GSO认证前置、高温物流验证、进入预算分配、月度贡献爬坡和Gate风险管理；能够把候选SKU池转化为可审计、可复算、可执行的单平台进入方案。",
 "prompt":prompt,
 "attach_list":"附件01_进入任务书与测算规则.xlsx；附件02_候选SKU与阿语本地化清单.xlsx；附件03_SAR定价与单位经济底表.xlsx；附件04_高温物流与合规认证台账.xlsx；附件05_预算节奏与Gate风险矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为沙特 noon 进入方案不是单表定价。附件01固化SAR/VAT/目标边际、价格硬约束、评分权重和Gate口径；附件02提供24个SKU、阿语名称、本地化成本和变体精简输入；附件03提供CNY成本、竞品价、佣金、关税、履约、单件促销和本地化单位经济底表；附件04提供认证费/天数、热敏/液体标记、高温线路与验证要求；附件05提供12个月季节系数、营销预算、预算参数、Gate阈值和风险概率影响。缺任一附件，SKU分阶段、SAR定价、预算闭合、月度节奏或热链合规均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"沙特noon渠道进入方案.xlsx（deliverables/，9个工作表：进入方案总览/SAR定价测算/SKU筛选评分/月度节奏排布/高温物流方案/合规认证前置/预算分项分配/Gate风险方案/口径与源数据，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览汇总阶段、变体、销量、GMV、贡献、预算与Gate；SAR定价测算保留24个SKU从CNY成本到上市价和边际率的完整链路；SKU筛选评分保留权重、门槛、价格硬否决和三阶段结论；月度节奏排布保留12个月销量、GMV、净销售、贡献和累计转正；高温物流表桥接首批90天库存和热链附加；合规认证表桥接P1/P2/P3认证费与前置覆盖；预算表闭合450000 SAR；Gate风险表给出六道Gate和8项风险；口径表保存输入快照。该底稿是G0~G5评审、首发执行和P2扩张决策依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"渠道拓展经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="SKU分阶段筛选 \\|\\|\\| 泰铢定价计算 \\|\\|\\| 预算分项分配 \\|\\|\\| 月度节奏排布 \\|\\|\\| Gate与风险方案输出 [5/5]"
task_md=f'''---
title: 制定渠道进入方案 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定渠道进入方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 制定渠道进入方案 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby计划于2026-07-01启动沙特 noon 单平台进入，2026-10-01首发上架。任务链路为24个候选SKU分阶段筛选→SAR含税定价与单位经济→阿语本地化和变体精简→高温物流与合规认证前置→450000 SAR预算分项→12个月节奏→G0~G5 Gate与风险输出。

## 与同波其他题区隔

- 本题是**沙特 noon 单平台、SAR币种、阿语本地化**题。
- 姊妹题一为泰国 Shopee 单平台、THB币种；姊妹题二为印尼 Tokopedia+TikTok Shop 双平台、IDR币种。
- 本题不做泰国泰铢定价，不做印尼双平台预算拆分；核心区隔是沙特高温物流、SASO/SABER/SFDA/GSO认证前置和noon单平台Yellow Friday节奏。
- 能力选项文本按组一meta逐字保留，其中“泰铢定价计算”为平台能力原文；实际题目计算口径仍为SAR。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：24个；P1首发{CNT["P1首发"]}、P2条件{CNT["P2条件"]}、P3暂缓{CNT["P3暂缓"]}，合计{sum(CNT.values())}。
- 变体：初始{VARIANT_INITIAL_TOTAL}个、当前激活{VARIANT_ACTIVE_TOTAL}个，精简率{pct6(D(1)-D(VARIANT_ACTIVE_TOTAL)/D(VARIANT_INITIAL_TOTAL))}；P1为{VARIANT_P1_INITIAL}→{VARIANT_P1_ACTIVE}。
- 定价：24/24边际≥18%，{MARGIN_GE20}/24边际≥20%；平均边际{pct6(sum(s["margin_rate"] for s in SKUS)/D(24))}。
- 节奏：年销量{ANNUAL_UNITS}件、GMV {ANNUAL_GMV:.2f} SAR、贡献{ANNUAL_CONTRIBUTION:.2f} SAR、运营净贡献{OPERATING_NET:.2f} SAR；第{FIRST_POSITIVE_INDEX}个月（{FIRST_POSITIVE_MONTH}）累计转正。
- 预算：{BUDGET_TOTAL:.2f} SAR=刚性{BUDGET_COMMITTED:.2f}+条件{BUDGET_CONDITIONAL:.2f}+风险{BUDGET_RESERVE:.2f}，闭合差{CLOSURE_DIFFS["budget_total"]:.2f}。
- 库存/热链：首批90天{FIRST90_UNITS}件、库存成本{INVENTORY_ACTUAL:.2f} SAR、预算{INVENTORY_BUDGET:.2f} SAR；年热链附加{HEAT_SURCHARGE_ANNUAL:.2f} SAR。
- 认证/本地化：P1认证{CERT_P1:.2f} SAR、P2认证{CERT_P2:.2f} SAR；P1本地化{LOC_P1:.2f} SAR、P2本地化{LOC_P2:.2f} SAR。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_进入任务书与测算规则.xlsx、附件02_候选SKU与阿语本地化清单.xlsx、附件03_SAR定价与单位经济底表.xlsx、附件04_高温物流与合规认证台账.xlsx、附件05_预算节奏与Gate风险矩阵.xlsx
- `deliverables/`（1）：沙特noon渠道进入方案.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 制定渠道进入方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定渠道进入方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 制定渠道进入方案 |
| 场景 | 沙特 noon 单平台进入：SAR定价、阿语本地化SKU精简、高温物流、合规认证前置 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：SKU分阶段筛选、泰铢定价计算、预算分项分配、月度节奏排布、Gate与风险方案输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。
- meta按wave56组一逐字复制；能力选项中的“泰铢定价计算”是平台原文，本题实际币种仍为SAR。

## 场景要点

- 渠道：沙特 noon 单平台；币种：SAR；计划期：2026-07-01至2027-06-30。
- 对象：24个候选SKU、77个初始变体；首发8个SKU、当前激活35个变体。
- 定价：1 SAR=1.92 CNY；15% VAT；1.5%支付费率；目标边际18%；首发边际20%。
- 本地化：阿语名称、RTL详情页、标签、年龄/材质/原产国/警示语齐全；P3当前激活变体为0。
- 物流：45°C/8h热冲击验证、夜间转运、白天暴露≤4h；首批90天库存按100 SAR预算粒度上进。
- 合规：SASO/SABER/SFDA/GSO按品类前置；P1未认证不得上架，P2仅Gate4后释放。

## 与同波题目的实质区隔

本题是沙特 noon **单平台SAR**进入方案。泰国题为Shopee单平台THB，印尼题为Tokopedia+TikTok Shop双平台IDR。本题独有的实质约束是：阿语本地化与RTL QA、沙特高温热链、SASO/SABER/SFDA/GSO认证前置、noon Yellow Friday节奏；不做泰国语言/泰铢定价，也不做印尼双平台预算拆分。

## 关键数字（stats.json实算）

- 阶段：P1 {CNT["P1首发"]}、P2 {CNT["P2条件"]}、P3 {CNT["P3暂缓"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["phase_count"]}。
- 名单：P1={ids_text["P1首发"]}；P2={ids_text["P2条件"]}；P3={ids_text["P3暂缓"]}。
- 变体：初始{VARIANT_INITIAL_TOTAL}、激活{VARIANT_ACTIVE_TOTAL}、精简率{pct6(D(1)-D(VARIANT_ACTIVE_TOTAL)/D(VARIANT_INITIAL_TOTAL))}；P1 {VARIANT_P1_INITIAL}→{VARIANT_P1_ACTIVE}。
- 定价：边际≥18%共{MARGIN_GE18}个、≥20%共{MARGIN_GE20}个；最低{pct6(min(s["margin_rate"] for s in SKUS))}、最高{pct6(max(s["margin_rate"] for s in SKUS))}、平均{pct6(sum(s["margin_rate"] for s in SKUS)/D(24))}。
- 节奏：销量{ANNUAL_UNITS}件；GMV {ANNUAL_GMV:.2f} SAR；净销售{ANNUAL_NET_SALES:.2f} SAR；贡献{ANNUAL_CONTRIBUTION:.2f} SAR；运营净贡献{OPERATING_NET:.2f} SAR；第{FIRST_POSITIVE_INDEX}个月（{FIRST_POSITIVE_MONTH}）累计转正。
- 预算：总额{BUDGET_TOTAL:.2f} SAR；合规{BUDGET_BY_CODE["B1"]["amount"]:.2f}、本地化{BUDGET_BY_CODE["B2"]["amount"]:.2f}、库存{BUDGET_BY_CODE["B3"]["amount"]:.2f}、营销{BUDGET_BY_CODE["B4"]["amount"]:.2f}、保证金{BUDGET_BY_CODE["B5"]["amount"]:.2f}、固定运营{BUDGET_BY_CODE["B6"]["amount"]:.2f}、P2储备{BUDGET_BY_CODE["B7"]["amount"]:.2f}、风险储备{BUDGET_BY_CODE["B8"]["amount"]:.2f}。
- 物流：首批90天{FIRST90_UNITS}件、库存成本{INVENTORY_ACTUAL:.2f} SAR、预算{INVENTORY_BUDGET:.2f} SAR、余量{INVENTORY_BUFFER:.2f} SAR；热链附加{HEAT_SURCHARGE_ANNUAL:.2f} SAR。
- 认证/本地化：认证全量{sum(s["cert_cost"] for s in SKUS):.2f} SAR=P1 {CERT_P1:.2f}+P2 {CERT_P2:.2f}+P3 {CERT_P3:.2f}；本地化全量{sum(s["localization_once"] for s in SKUS):.2f} SAR=P1 {LOC_P1:.2f}+P2 {LOC_P2:.2f}+P3 {LOC_P3:.2f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_进入任务书与测算规则.xlsx、附件02_候选SKU与阿语本地化清单.xlsx、附件03_SAR定价与单位经济底表.xlsx、附件04_高温物流与合规认证台账.xlsx、附件05_预算节奏与Gate风险矩阵.xlsx
- deliverables/：沙特noon渠道进入方案.xlsx（{len(wb.sheetnames)}表）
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
junk=[]
for base,dirs,files in os.walk(PKG):
    if '__pycache__' in dirs: junk.append(os.path.join(base,'__pycache__'))
    if '.DS_Store' in files: junk.append(os.path.join(base,'.DS_Store'))
assert not junk,junk

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"plan_start":PLAN_START.isoformat(),"launch_date":LAUNCH_DATE.isoformat(),"plan_end":PLAN_END.isoformat(),
 "fx_cny_per_sar":float(FX_CNY_PER_SAR),"vat_rate":float(VAT_RATE),"payment_rate":float(PAYMENT_RATE),"target_margin_rate":float(TARGET_MARGIN),"competitor_tolerance":float(COMPETITOR_TOLERANCE),
 "sku_summary":{s["sku"]:dict(name_cn=s["name_cn"],category=s["category"],phase=s["phase"],weighted_score=s["weighted_score"],price_sar=float(s["price"]),net_revenue_sar=float(s["net_revenue"]),contribution_sar=float(s["contribution"]),margin_rate=float(s["margin_rate"]),price_gap_sar=float(s["price_gap"]),cert_cost_sar=float(s["cert_cost"]),cert_lead_days=s["cert_lead"],localization_once_sar=float(s["localization_once"]),initial_variants=s["variant_initial"],active_variants=s["active_variants"],heat=s["heat"],liquid=s["liquid"],reason=s["reason"]) for s in SKUS},
 "monthly_summary":{m["month"]:dict(factor=float(m["factor"]),marketing_sar=float(m["marketing"]),fixed_ops_sar=float(m["fixed_ops"]),units=m["total_units"],gmv_sar=float(m["gmv"]),net_sales_sar=float(m["net_sales"]),contribution_sar=float(m["contribution"]),operating_net_sar=float(m["operating_net"]),cumulative_sar=float(m["cumulative"])) for m in MONTHS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","phase_counts":stats["phase_counts"],"annual_units":ANNUAL_UNITS,"annual_gmv_sar":stats["annual_gmv_sar"],"operating_net_sar":stats["operating_net_sar"],"budget_total_sar":stats["budget_total_sar"]},ensure_ascii=False))
