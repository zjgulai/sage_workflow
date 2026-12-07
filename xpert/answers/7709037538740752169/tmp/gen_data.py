#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037538740752169 跨境新市场税务义务识别（棉朵BloomBaby 7区域×4渠道）。"""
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

TID = "7709037538740752169"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 12, 4)
PERIOD_START, PERIOD_END = date(2026, 1, 1), date(2026, 11, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1
YEAR_DAYS = 365
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def yesno(v): return "是" if v else "否"

CHANNELS = ["天猫国际", "京东国际", "抖音跨境", "独立站"]
RETAIL_SCOPE = "跨境B2C零售"
EXCLUDED_SCOPE = "B2B企业团购"
CATEGORIES = ["婴幼儿奶粉与辅食", "纸尿裤与洗护用品"]
REGION_ORDER = ["US-CA", "US-TX", "US-NY", "UK", "DE", "AU", "SG"]
REGION_RULES = {
 "US-CA": dict(name="美国加州", tax_type="销售税", threshold=D("3500000"), order_threshold=0,
               logic="SALES_ONLY", tax_rate=D("0.0825"), rule_code="US-CA-ECON-350W"),
 "US-TX": dict(name="美国德州", tax_type="销售税", threshold=D("3800000"), order_threshold=0,
               logic="SALES_ONLY", tax_rate=D("0.08"), rule_code="US-TX-ECON-380W"),
 "US-NY": dict(name="美国纽约州", tax_type="销售税", threshold=D("3200000"), order_threshold=1200,
               logic="AND", tax_rate=D("0.08875"), rule_code="US-NY-ECON-320W+1200"),
 "UK": dict(name="英国", tax_type="VAT", threshold=D("600000"), order_threshold=0,
            logic="SALES_ONLY", tax_rate=D("0.20"), rule_code="UK-VAT-60W"),
 "DE": dict(name="德国", tax_type="VAT", threshold=D("700000"), order_threshold=0,
            logic="SALES_ONLY", tax_rate=D("0.19"), rule_code="DE-VAT-70W"),
 "AU": dict(name="澳大利亚", tax_type="GST", threshold=D("550000"), order_threshold=0,
            logic="SALES_ONLY", tax_rate=D("0.10"), rule_code="AU-GST-55W"),
 "SG": dict(name="新加坡", tax_type="GST", threshold=D("600000"), order_threshold=0,
            logic="SALES_ONLY", tax_rate=D("0.09"), rule_code="SG-GST-60W"),
}
NET_TARGETS = {
 "US-CA": [D("1850000"), D("1260000"), D("940000"), D("2150000")],
 "US-TX": [D("1420000"), D("980000"), D("720000"), D("650000")],
 "US-NY": [D("1120000"), D("780000"), D("560000"), D("640000")],
 "UK": [D("520000"), D("410000"), D("260000"), D("330000")],
 "DE": [D("230000"), D("160000"), D("90000"), D("110000")],
 "AU": [D("240000"), D("150000"), D("100000"), D("130000")],
 "SG": [D("200000"), D("130000"), D("80000"), D("110000")],
}
ORDER_TARGETS = {
 "US-CA": [1600, 1100, 900, 2500], "US-TX": [1500, 1050, 850, 800],
 "US-NY": [1150, 850, 600, 700], "UK": [620, 460, 320, 400],
 "DE": [360, 240, 150, 200], "AU": [430, 280, 190, 250],
 "SG": [320, 200, 140, 190],
}
ACTUAL_COLLECT = {
 "US-CA": [1, 1, 1, 0], "US-TX": [1, 1, 0, 0], "US-NY": [1, 1, 1, 0],
 "UK": [1, 1, 0, 0], "DE": [1, 1, 0, 0], "AU": [1, 0, 1, 0], "SG": [1, 0, 0, 0],
}
COLLECT_RATIO = {
 ("US-CA", "天猫国际"): D("1"), ("US-CA", "京东国际"): D("0.96"), ("US-CA", "抖音跨境"): D("1"),
 ("US-TX", "天猫国际"): D("1"), ("US-TX", "京东国际"): D("0.88"),
 ("US-NY", "天猫国际"): D("1"), ("US-NY", "京东国际"): D("1"), ("US-NY", "抖音跨境"): D("1"),
 ("UK", "天猫国际"): D("1"), ("UK", "京东国际"): D("0.94"),
 ("DE", "天猫国际"): D("1"), ("DE", "京东国际"): D("1"),
 ("AU", "天猫国际"): D("1"), ("AU", "抖音跨境"): D("0.86"),
 ("SG", "天猫国际"): D("0.91"),
}
REFUND_RATE = {"天猫国际": D("0.050"), "京东国际": D("0.045"), "抖音跨境": D("0.070"), "独立站": D("0.060")}
EXCLUDED_NET = {"US-CA": D("88000"), "US-TX": D("62000"), "US-NY": D("54000"), "UK": D("31000"),
                "DE": D("18000"), "AU": D("22000"), "SG": D("19000")}
NEXUS_FACTS = {
 "US-CA": dict(local_wh=1, warehouse_type="加州海外仓", inventory=42000, first_inbound=date(2026, 1, 18),
               entity=0, entity_type="无", first_presence=None, evidence="NX-CA-001"),
 "US-TX": dict(local_wh=0, warehouse_type="无", inventory=0, first_inbound=None,
               entity=0, entity_type="无", first_presence=None, evidence="NX-TX-001"),
 "US-NY": dict(local_wh=0, warehouse_type="无", inventory=0, first_inbound=None,
               entity=1, entity_type="美国销售子公司", first_presence=date(2025, 8, 14), evidence="NX-NY-001"),
 "UK": dict(local_wh=1, warehouse_type="英国海外仓", inventory=18500, first_inbound=date(2026, 2, 6),
            entity=0, entity_type="无", first_presence=None, evidence="NX-UK-001"),
 "DE": dict(local_wh=0, warehouse_type="无", inventory=0, first_inbound=None,
            entity=0, entity_type="无", first_presence=None, evidence="NX-DE-001"),
 "AU": dict(local_wh=0, warehouse_type="无", inventory=0, first_inbound=None,
            entity=0, entity_type="无", first_presence=None, evidence="NX-AU-001"),
 "SG": dict(local_wh=1, warehouse_type="新加坡海外仓", inventory=9600, first_inbound=date(2026, 3, 15),
            entity=0, entity_type="无", first_presence=None, evidence="NX-SG-001"),
}
EXCLUSION_RULES = [
 ("X-B2B", "B2B企业团购", "业务口径为B2B企业团购", "不纳入跨境B2C零售年化销售证据；单独留档", "采购主体与合同/发票证据"),
 ("X-REFUND", "退款扣减", "同一订单退款证据闭合", "退款额从不含税销售额中扣减", "退款流水与平台结算批次一致"),
 ("X-OMP", "平台代收不重复申报", "平台已代收且凭证完整", "代收税额不纳入自查申报税额，但销售额仍用于nexus判断", "平台结算单与代收凭证"),
 ("X-BONDED", "非目的国保税仓", "仓库不在目的国或无目的国库存", "不单独构成实体nexus", "仓储合同与库存地址"),
 ("X-B2C", "零售范围边界", "仅跨境B2C零售订单进入本题模型", "其他业务口径列入排除边界清单", "业务口径字段与订单证据"),
]

def platform_required(region, channel):
    if channel == "独立站":
        return 0
    if region == "SG" and channel == "抖音跨境":
        return 0
    return 1

# ---------- 销售证据生成（56行零售 + 7行排除边界） ----------
ORDER_ROWS = []
eid = 0
for ri, region in enumerate(REGION_ORDER):
    facts = NEXUS_FACTS[region]
    for ci, channel in enumerate(CHANNELS):
        target = money(NET_TARGETS[region][ci])
        share = D("0.57") if (ri + ci) % 2 == 0 else D("0.62")
        net1 = money(target * share)
        net_values = [net1, money(target - net1)]
        total_orders = ORDER_TARGETS[region][ci]
        orders1 = int(round(total_orders * float(share)))
        order_values = [orders1, total_orders - orders1]
        for cat_i, (cat, net_value, order_count) in enumerate(zip(CATEGORIES, net_values, order_values)):
            refund_rate = REFUND_RATE[channel] + (D("0.005") if cat_i == 1 else D("0"))
            gross = money(net_value / (D("1") - refund_rate))
            refund = money(gross - net_value)
            assert money(gross - refund) == money(net_value)
            eid += 1
            ORDER_ROWS.append(dict(
                id=f"SE-{eid:04d}", region=region, region_name=REGION_RULES[region]["name"],
                channel=channel, category=cat, scope=RETAIL_SCOPE, orders=order_count,
                gross=gross, refund=refund, net=money(net_value),
                platform_flag=ACTUAL_COLLECT[region][ci], local_wh=facts["local_wh"],
                entity=facts["entity"], batch="2026M01-M11"))
for ri, region in enumerate(REGION_ORDER):
    net_value = money(EXCLUDED_NET[region])
    gross = money(net_value / D("0.94"))
    refund = money(gross - net_value)
    assert money(gross - refund) == money(net_value)
    facts = NEXUS_FACTS[region]
    eid += 1
    ORDER_ROWS.append(dict(
        id=f"SE-{eid:04d}", region=region, region_name=REGION_RULES[region]["name"],
        channel="独立站", category="喂养器具与耗材", scope=EXCLUDED_SCOPE,
        orders=6 + ri, gross=gross, refund=refund, net=money(net_value),
        platform_flag=0, local_wh=facts["local_wh"], entity=facts["entity"], batch="2026M01-M11"))

# ---------- 平台结算证据（28行） ----------
SETTLEMENT_ROWS = []
sid = 0
for region in REGION_ORDER:
    for ci, channel in enumerate(CHANNELS):
        sid += 1
        key = f"{region}|{channel}"
        net_value = sum((r["net"] for r in ORDER_ROWS
                         if r["region"] == region and r["channel"] == channel and r["scope"] == RETAIL_SCOPE), D("0.00"))
        required = platform_required(region, channel)
        expected_tax = money(net_value * REGION_RULES[region]["tax_rate"]) if required else D("0.00")
        actual_flag = ACTUAL_COLLECT[region][ci]
        actual_tax = money(expected_tax * COLLECT_RATIO.get((region, channel), D("0"))) if actual_flag else D("0.00")
        SETTLEMENT_ROWS.append(dict(id=f"PS-{sid:03d}", key=key, region=region, channel=channel,
                                    settle_net=net_value, platform_flag=actual_flag,
                                    collected_tax=actual_tax, status="已结算", evidence=f"EV-{sid:03d}"))

# ---------- 规则矩阵 ----------
PLATFORM_RULE_ROWS = []
for region in REGION_ORDER:
    for channel in CHANNELS:
        req = platform_required(region, channel)
        if channel == "独立站":
            basis = "独立站不属于平台代收主体，触发义务时由商家自查申报"
        elif region == "SG" and channel == "抖音跨境":
            basis = "模拟规则：该渠道未完成新加坡代收备案，平台责任不适用"
        else:
            basis = "模拟规则：跨境平台构成代收主体，应按适用税率代收并留存凭证"
        PLATFORM_RULE_ROWS.append(dict(key=f"{region}|{channel}", region=region, channel=channel,
                                       required=req, basis=basis))

# ---------- 实算：年化、nexus、申报责任、风险分级 ----------
FACTOR = D(YEAR_DAYS) / D(PERIOD_DAYS)
CHANNEL_SUMS = {}
for region in REGION_ORDER:
    for channel in CHANNELS:
        rows = [r for r in ORDER_ROWS if r["region"] == region and r["channel"] == channel and r["scope"] == RETAIL_SCOPE]
        ex_rows = [r for r in ORDER_ROWS if r["region"] == region and r["channel"] == channel and r["scope"] == EXCLUDED_SCOPE]
        gross = sum((r["gross"] for r in rows), D("0.00"))
        refund = sum((r["refund"] for r in rows), D("0.00"))
        net_value = sum((r["net"] for r in rows), D("0.00"))
        orders = sum(r["orders"] for r in rows)
        settlement = next(s for s in SETTLEMENT_ROWS if s["key"] == f"{region}|{channel}")
        CHANNEL_SUMS[(region, channel)] = dict(
            rows=len(rows), orders=orders, gross=gross, refund=refund, net=net_value,
            annual_net=net_value * FACTOR, annual_orders=D(orders) * FACTOR,
            settlement_net=settlement["settle_net"], recon=money(net_value - settlement["settle_net"]),
            excluded_net=sum((r["net"] for r in ex_rows), D("0.00")))

REGION_RESULTS = []
for region in REGION_ORDER:
    rule = REGION_RULES[region]
    keys = [(region, ch) for ch in CHANNELS]
    net_total = sum((CHANNEL_SUMS[k]["net"] for k in keys), D("0.00"))
    gross_total = sum((CHANNEL_SUMS[k]["gross"] for k in keys), D("0.00"))
    refund_total = sum((CHANNEL_SUMS[k]["refund"] for k in keys), D("0.00"))
    order_total = sum(CHANNEL_SUMS[k]["orders"] for k in keys)
    annual_net = net_total * FACTOR
    annual_orders = D(order_total) * FACTOR
    util = annual_net / rule["threshold"]
    if rule["logic"] == "AND":
        economic = annual_net > rule["threshold"] and annual_orders > D(rule["order_threshold"])
    elif rule["logic"] == "OR":
        economic = annual_net > rule["threshold"] or annual_orders > D(rule["order_threshold"])
    else:
        economic = annual_net > rule["threshold"]
    facts = NEXUS_FACTS[region]
    physical = bool(facts["local_wh"] or facts["entity"])
    obligation = bool(economic or physical)
    if economic and physical:
        basis = "经济nexus+实体nexus"
    elif economic:
        basis = "经济nexus"
    elif physical:
        basis = "实体nexus"
    else:
        basis = "未触发"
    REGION_RESULTS.append(dict(region=region, name=rule["name"], tax_type=rule["tax_type"],
        net=net_total, gross=gross_total, refund=refund_total, orders=order_total,
        annual_net=annual_net, annual_orders=annual_orders, threshold=rule["threshold"],
        order_threshold=rule["order_threshold"], util=util, logic=rule["logic"],
        economic=economic, local_wh=bool(facts["local_wh"]), entity=bool(facts["entity"]),
        physical=physical, obligation=obligation, basis=basis, rule=rule))

def responsibility_for(obligation, required, actual):
    if not obligation:
        return "未触发-持续监测"
    if required and actual:
        return "平台代收-核对留存"
    if required and not actual:
        return "平台未代收-自查补漏"
    return "自查申报"

def collection_status(required, actual, variance_rate):
    if not required:
        return "不适用"
    if not actual:
        return "未代收"
    av = abs(variance_rate)
    if av <= D("0.02"):
        return "代收一致"
    if av <= D("0.10"):
        return "轻微差异"
    return "重大差异"

def action_for(resp, status):
    if resp == "未触发-持续监测":
        return "季度复核阈值距离"
    if resp == "平台未代收-自查补漏":
        return "7日内补齐平台结算证据并评估补申报"
    if resp == "自查申报":
        return "30日内完成注册申报路径确认"
    if status == "代收一致":
        return "季度留存平台代收凭证"
    return "30日内核对代收差异"

CHANNEL_RESULTS = []
for region in REGION_ORDER:
    rr = next(x for x in REGION_RESULTS if x["region"] == region)
    for ci, channel in enumerate(CHANNELS):
        key = (region, channel)
        cs = CHANNEL_SUMS[key]
        st = next(s for s in SETTLEMENT_ROWS if s["key"] == f"{region}|{channel}")
        required = bool(platform_required(region, channel))
        actual = bool(st["platform_flag"])
        expected_tax = money(cs["net"] * REGION_RULES[region]["tax_rate"]) if required else D("0.00")
        assert expected_tax == (money(st["settle_net"] * REGION_RULES[region]["tax_rate"]) if required else D("0.00"))
        actual_tax = st["collected_tax"]
        variance = money(actual_tax - expected_tax)
        variance_rate = (variance / expected_tax) if expected_tax else D("0")
        resp = responsibility_for(rr["obligation"], required, actual)
        coll = collection_status(required, actual, variance_rate)
        util = rr["util"]
        score = 0
        score += 20 if resp != "未触发-持续监测" else 0
        score += 30 if resp in ("自查申报", "平台未代收-自查补漏") else 0
        score += 15 if rr["physical"] else 0
        score += 10 if util >= D("1.2") else 6 if util >= D("1") else 3 if util >= D("0.8") else 0
        av = abs(variance_rate)
        score += 25 if resp == "平台未代收-自查补漏" else 10 if av > D("0.1") else 4 if av > D("0.02") else 0
        grade = "高风险" if score >= 80 else "中风险" if score >= 50 else "低风险" if score >= 20 else "监测"
        priority = ("P0-7日内" if grade == "高风险" else "P1-30日内" if grade == "中风险"
                    else "P2-90日内" if grade == "低风险" else "P3-季度监测")
        if resp == "平台未代收-自查补漏":
            owner, deadline = "税务经理+税务专员", "7日内"
        elif resp == "自查申报":
            owner, deadline = "税务经理+税务代理对接人", "30日内"
        elif grade == "监测":
            owner, deadline = "税务专员", "季度复核"
        else:
            owner, deadline = "税务专员+税务代理对接人", "90日内"
        CHANNEL_RESULTS.append(dict(region=region, region_name=rr["name"], channel=channel,
            required=required, actual=actual, net=cs["net"], tax_rate=REGION_RULES[region]["tax_rate"],
            expected_tax=expected_tax, actual_tax=actual_tax, variance=variance, variance_rate=variance_rate,
            responsibility=resp, collection_status=coll, action=action_for(resp, coll),
            physical=rr["physical"], util=util, basis=rr["basis"], score=score, grade=grade,
            priority=priority, owner=owner, deadline=deadline))

# 区域申报形态与汇总动作
for rr in REGION_RESULTS:
    rows = [c for c in CHANNEL_RESULTS if c["region"] == rr["region"]]
    pc = sum(1 for c in rows if c["responsibility"] == "平台代收-核对留存")
    sc = sum(1 for c in rows if c["responsibility"] == "自查申报")
    gc = sum(1 for c in rows if c["responsibility"] == "平台未代收-自查补漏")
    mc = sum(1 for c in rows if c["responsibility"] == "未触发-持续监测")
    if not rr["obligation"]:
        status = "未触发-持续监测"
    elif pc and (sc + gc):
        status = "自查申报+平台代收并存"
    elif sc + gc:
        status = "全量自查申报"
    else:
        status = "平台代收为主"
    rr.update(platform_count=pc, self_count=sc, gap_count=gc, monitor_count=mc,
              filing_status=status, max_score=max(c["score"] for c in rows),
              high_count=sum(1 for c in rows if c["grade"] == "高风险"))
    rr["rule_mapping"] = ("R-ECO+R-PHY" if rr["basis"] == "经济nexus+实体nexus" else
                          "R-ECO" if rr["basis"] == "经济nexus" else
                          "R-PHY" if rr["basis"] == "实体nexus" else "R-MONITOR")
    rr["exclusion_status"] = "B2B企业团购排除" if any(c["excluded_net"] for k, c in CHANNEL_SUMS.items() if k[0] == rr["region"]) else "无排除"
    if status == "未触发-持续监测":
        rr["conclusion"] = "暂不产生注册申报义务"
    elif status == "自查申报+平台代收并存":
        rr["conclusion"] = "自查申报与平台代收并存"
    elif status == "全量自查申报":
        rr["conclusion"] = "按自查申报路径办理"
    else:
        rr["conclusion"] = "按平台代收留存"
    if rr["gap_count"]:
        rr["action"] = "优先核查平台未代收渠道，7日内形成补申报/追款决策；同步确认独立站注册路径"
        rr["owner"], rr["deadline"] = "税务经理+财务总监", "7日内"
    elif rr["self_count"]:
        rr["action"] = "确认自查申报辖区、税号与首次申报期，平台代收凭证按季度归档"
        rr["owner"], rr["deadline"] = "税务经理+税务代理对接人", "30日内"
    elif rr["obligation"]:
        rr["action"] = "留存平台代收凭证并复核税率适用，季度复测销售阈值"
        rr["owner"], rr["deadline"] = "税务专员", "90日内"
    else:
        rr["action"] = "不登记申报；维持季度销售阈值监测和仓储/实体存在变化监测"
        rr["owner"], rr["deadline"] = "税务专员", "季度复核"

# ---------- 计数与勾稽断言 ----------
RETAIL_ROWS = [r for r in ORDER_ROWS if r["scope"] == RETAIL_SCOPE]
EXCLUDED_ROWS = [r for r in ORDER_ROWS if r["scope"] == EXCLUDED_SCOPE]
assert len(RETAIL_ROWS) == 56 and len(EXCLUDED_ROWS) == 7 and len(ORDER_ROWS) == 63
assert len(SETTLEMENT_ROWS) == 28 and len(PLATFORM_RULE_ROWS) == 28 and len(REGION_RESULTS) == 7
for r in ORDER_ROWS:
    assert money(r["gross"] - r["refund"] - r["net"]) == D("0.00")
for k, cs in CHANNEL_SUMS.items():
    assert cs["rows"] == 2 and cs["recon"] == D("0.00")
    assert cs["gross"] - cs["refund"] == cs["net"]
for rr in REGION_RESULTS:
    assert rr["gross"] - rr["refund"] == rr["net"]
    assert abs(float(rr["util"] - D("1"))) > 0.04, (rr["region"], rr["util"])
    assert rr["platform_count"] + rr["self_count"] + rr["gap_count"] + rr["monitor_count"] == 4

CNT_BASIS = Counter(rr["basis"] for rr in REGION_RESULTS)
CNT_RESP = Counter(c["responsibility"] for c in CHANNEL_RESULTS)
CNT_GRADE = Counter(c["grade"] for c in CHANNEL_RESULTS)
CNT_PRIORITY = Counter(c["priority"] for c in CHANNEL_RESULTS)
CNT_COLL = Counter(c["collection_status"] for c in CHANNEL_RESULTS)
OBLIGATION_REGIONS = sum(1 for rr in REGION_RESULTS if rr["obligation"])
ECONOMIC_REGIONS = sum(1 for rr in REGION_RESULTS if rr["economic"])
PHYSICAL_REGIONS = sum(1 for rr in REGION_RESULTS if rr["physical"])
assert sum(CNT_RESP.values()) == 28 and sum(CNT_GRADE.values()) == 28 and sum(CNT_PRIORITY.values()) == 28
assert sum(CNT_BASIS.values()) == 7
RETAIL_GROSS = sum((r["gross"] for r in RETAIL_ROWS), D("0.00"))
RETAIL_REFUND = sum((r["refund"] for r in RETAIL_ROWS), D("0.00"))
RETAIL_NET = sum((r["net"] for r in RETAIL_ROWS), D("0.00"))
EXCLUDED_NET_TOTAL = sum((r["net"] for r in EXCLUDED_ROWS), D("0.00"))
ALL_NET = sum((r["net"] for r in ORDER_ROWS), D("0.00"))
EXPECTED_TAX_TOTAL = sum((c["expected_tax"] for c in CHANNEL_RESULTS), D("0.00"))
ACTUAL_TAX_TOTAL = sum((c["actual_tax"] for c in CHANNEL_RESULTS), D("0.00"))
TAX_VARIANCE_TOTAL = money(ACTUAL_TAX_TOTAL - EXPECTED_TAX_TOTAL)
assert money(RETAIL_GROSS - RETAIL_REFUND - RETAIL_NET) == D("0.00")
assert money(RETAIL_NET + EXCLUDED_NET_TOTAL - ALL_NET) == D("0.00")
print("order_rows=", len(ORDER_ROWS), "retail=", len(RETAIL_ROWS), "excluded=", len(EXCLUDED_ROWS))
print("obligation:", OBLIGATION_REGIONS, "basis:", dict(CNT_BASIS))
print("responsibility:", dict(CNT_RESP), "grades:", dict(CNT_GRADE), "priority:", dict(CNT_PRIORITY))
print("retail_net=", RETAIL_NET, "tax variance=", TAX_VARIANCE_TOTAL)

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
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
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
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()

def validate_cache_readback(path):
    wbv = openpyxl.load_workbook(path, data_only=True)
    errors, max_error = [], 0.0
    for (sheet, coord), expected in EXPECT.items():
        got = wbv[sheet][coord].value
        if isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got))
        else:
            if got is None:
                errors.append((sheet, coord, expected, got))
                continue
            diff = abs(float(got) - float(expected))
            max_error = max(max_error, diff)
            if diff > 1e-7:
                errors.append((sheet, coord, expected, got))
    assert not errors, errors[:10]
    return max_error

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
    return sum(1 for i in range(len(ranges[0]))
               if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values, sums = flatten(rng), flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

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
    parts, depth, in_string, start, i = [], 0, False, 0, 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row]
                           for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round, 'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s, 'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache, errors, max_error = {}, [], 0.0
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

# ---------- attachments ----------
ATT1 = "附件01_税务义务识别任务书与判定口径.xlsx"
ATT2 = "附件02_区域渠道销售证据汇总.xlsx"
ATT3 = "附件03_平台结算与代收证据.xlsx"
ATT4 = "附件04_仓储实体与nexus证据.xlsx"
ATT5 = "附件05_模拟税制门槛与排除规则.xlsx"
DELIVERABLE = "跨境新市场税务义务识别报告.xlsx"

# 附件01：任务书与判定口径
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "识别任务书", f"{ENTITY} · 跨境新市场税务义务识别任务书", ["项目", "内容"], [
 ["识别主体", f"{COMPANY}（品牌：{ENTITY}）跨境零售业务"],
 ["证据期间", f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}，共{PERIOD_DAYS}天；年化系数=365/{PERIOD_DAYS}"],
 ["覆盖区域", "美国加州、美国德州、美国纽约州、英国、德国、澳大利亚、新加坡，共7个模拟税制区域"],
 ["覆盖渠道", "天猫国际、京东国际、抖音跨境、独立站，共4个销售渠道"],
 ["业务范围", "跨境B2C零售订单；B2B企业团购仅列入排除边界清单，不纳入零售年化销售证据"],
 ["输出文件", DELIVERABLE],
 ["工作性质", "内部模拟税制规则下的税务义务识别与风险分级，不替代当地税务法律意见"],
 ["金额币种", "全部证据已按财务结算口径折算为人民币元，金额保留2位小数"],
 ["平台能力选项数量/顺序以领取时为准", "本题能力串按wave_80 brief异常形态逐字透传"]], [28, 118])
sheet_table(wb, "计算口径", f"{ENTITY} · 销售证据年化与勾稽口径", ["口径项", "规则", "说明"], [
 ["净销售额", "净销售额=不含税销售额-退款额", "退款必须同订单证据闭合；金额为人民币元"],
 ["年化销售额", "年化净销售额=期间净销售额×365/334", "2026-01-01至2026-11-30共334天"],
 ["年化订单数", "年化订单数=期间订单数×365/334", "仅在门槛逻辑要求订单数时使用"],
 ["区域归集", "同一区域4渠道跨境B2C零售净销售额合并后判断经济nexus", "不得按单一渠道分别判断注册门槛"],
 ["平台代收", "平台代收税额不纳入商家自查申报税额，但销售额仍纳入nexus证据", "避免平台代收与自查申报重复"],
 ["排除边界", "B2B企业团购不进入跨境B2C零售年化销售证据", "排除行仍须列示金额、规则码和证据"],
 ["金额勾稽", "不含税销售额-退款额=净销售额；零售净额+排除净额=全部证据净额", "所有勾稽差必须为0.00"],
 ["证据闭合", "销售证据、平台结算、仓储实体证据、税制规则必须同区域渠道键闭合", "计数闭合与金额闭合同时成立"]], [18, 58, 72])
sheet_table(wb, "义务判定口径", f"{ENTITY} · nexus与申报责任判定口径", ["判定项", "规则", "输出"], [
 ["经济nexus", "按区域年化净销售额与模拟注册门槛比较；订单门槛逻辑为AND时须同时超过订单门槛", "是/否"],
 ["实体nexus", "目的国本地仓标记=1或实体存在标记=1即触发", "是/否"],
 ["义务依据", "经济触发与实体触发均成立=经济nexus+实体nexus；仅其一成立取对应依据；均不成立=未触发", "经济nexus+实体nexus/经济nexus/实体nexus/未触发"],
 ["平台代收责任", "平台规则矩阵要求代收且结算证据显示已代收", "平台代收-核对留存"],
 ["平台未代收", "平台规则矩阵要求代收但结算证据未显示代收，且区域义务已触发", "平台未代收-自查补漏"],
 ["自查申报", "区域义务已触发且平台责任不适用（含独立站）", "自查申报"],
 ["持续监测", "区域义务未触发", "未触发-持续监测"],
 ["申报形态", "同一区域可同时存在平台代收渠道与自查申报渠道", "自查申报+平台代收并存/全量自查申报/平台代收为主/未触发"]], [20, 80, 54])
sheet_table(wb, "风险评分口径", f"{ENTITY} · 风险分级与处置优先级口径", ["评分项", "分值规则", "说明"], [
 ["义务触发", "渠道责任不是未触发-持续监测：+20分", "反映存在申报或代收核对义务"],
 ["自查/补漏", "责任为自查申报或平台未代收-自查补漏：+30分", "反映商家直接申报责任"],
 ["实体nexus", "区域实体nexus触发：+15分", "本地仓或实体存在提高持续合规要求"],
 ["阈值接近", "年化利用率≥120%:+10；≥100%:+6；≥80%:+3；否则+0", "利用率为年化净销售额/注册门槛"],
 ["平台差异", "平台未代收补漏:+25；代收差异率绝对值>10%:+10；>2%:+4；否则+0", "平台差异按应代收税额计算"],
 ["风险分级", "总分≥80高风险；50-79中风险；20-49低风险；<20监测", "互斥分档"],
 ["处置优先级", "高风险=P0-7日内；中风险=P1-30日内；低风险=P2-90日内；监测=P3-季度监测", "逐项渠道输出"],
 ["责任岗位", "高风险由税务经理牵头；平台代收核对由税务专员与税务代理对接人协同", "与meta岗位保持一致"]], [20, 70, 70])
wb.save(os.path.join(ATT, ATT1))

# 附件02：区域渠道销售证据汇总
wb = openpyxl.Workbook(); wb.remove(wb.active)
order_table = [[r["id"], r["region"], r["region_name"], r["channel"], r["category"], r["scope"],
                r["orders"], f2(r["gross"]), f2(r["refund"]), r["platform_flag"], r["local_wh"], r["entity"], r["batch"]]
               for r in ORDER_ROWS]
sheet_table(wb, "销售证据明细", f"{ENTITY} · 2026年1-11月区域渠道销售证据明细",
 ["证据编号", "区域代码", "区域", "渠道", "商品类目", "业务口径", "订单数", "不含税销售额", "退款额", "平台代收标记", "本地仓标记", "实体存在标记", "数据批次"],
 order_table, [12, 11, 13, 12, 20, 15, 10, 15, 14, 13, 12, 13, 15], {7: INT, 8: NUM2, 9: NUM2, 10: INT, 11: INT, 12: INT},
 ["金额为人民币元；业务口径=跨境B2C零售的行进入年化销售证据；B2B企业团购仅进入排除边界清单。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 销售证据字段口径", ["字段", "口径", "说明"], [
 ["订单数", "证据期间内已完成支付订单数，取消单不计入", "用于年化订单数测算"],
 ["不含税销售额", "商品销售口径，不含目的国VAT/GST/销售税", "单位为人民币元"],
 ["退款额", "同期间已确认退款金额", "净销售额=不含税销售额-退款额"],
 ["平台代收标记", "1=平台结算证据显示已代收目的国税额；0=未显示", "不直接等同平台应承担代收责任"],
 ["本地仓标记", "1=目的国存在本地仓或库存；0=不存在", "实体nexus输入"],
 ["实体存在标记", "1=目的国存在公司/固定营业场所等实体存在；0=不存在", "实体nexus输入"],
 ["业务口径", "跨境B2C零售纳入本题；B2B企业团购排除", "排除行必须单列"],
 ["数据批次", "2026M01-M11表示2026年1-11月汇总证据", "非逐月结果表"]], [18, 72, 62])
wb.save(os.path.join(ATT, ATT2))

# 附件03：平台结算与代收证据
wb = openpyxl.Workbook(); wb.remove(wb.active)
settle_table = [[s["id"], s["key"], s["region"], REGION_RULES[s["region"]]["name"], s["channel"],
                 f2(s["settle_net"]), s["platform_flag"], f2(s["collected_tax"]), s["status"], s["evidence"]]
                for s in SETTLEMENT_ROWS]
sheet_table(wb, "平台结算明细", f"{ENTITY} · 平台结算与代收证据（2026年1-11月）",
 ["结算编号", "区域渠道键", "区域代码", "区域", "渠道", "结算净销售额", "平台代收标记", "平台已代收税额", "结算状态", "证据编号"],
 settle_table, [11, 22, 11, 13, 12, 16, 13, 16, 11, 12], {6: NUM2, 7: INT, 8: NUM2},
 ["结算净销售额为平台/支付通道确认的跨境B2C零售净额；与销售证据复算净额勾稽差必须为0.00。"])
sheet_table(wb, "结算口径", f"{ENTITY} · 平台结算证据口径", ["字段", "口径", "说明"], [
 ["区域渠道键", "区域代码|渠道", "用于与销售证据、平台责任矩阵连接"],
 ["结算净销售额", "平台或支付通道确认的不含税净销售额", "只含跨境B2C零售，不含B2B企业团购"],
 ["平台代收标记", "1=结算证据显示平台已代收目的国税额；0=未显示", "须与平台责任矩阵区分"],
 ["平台已代收税额", "平台在证据期间实际代收并留存凭证的税额", "单位为人民币元"],
 ["结算状态", "已结算表示期间结算单已关闭", "未关闭期间不得用于最终判断"],
 ["证据编号", "平台结算单或支付通道对账文件编号", "作为审计追溯索引"]], [18, 72, 62])
wb.save(os.path.join(ATT, ATT3))

# 附件04：仓储实体与nexus证据
wb = openpyxl.Workbook(); wb.remove(wb.active)
nexus_table = []
for region in REGION_ORDER:
    f = NEXUS_FACTS[region]
    nexus_table.append([region, REGION_RULES[region]["name"], f["local_wh"], f["warehouse_type"], f["inventory"],
                        f["first_inbound"] if f["first_inbound"] else "不适用", f["entity"], f["entity_type"],
                        f["first_presence"] if f["first_presence"] else "不适用", f["evidence"]])
sheet_table(wb, "仓储实体证据", f"{ENTITY} · 目的国仓储与实体存在证据",
 ["区域代码", "区域", "本地仓标记", "仓库类型", "库存件数", "首次入库日", "实体存在标记", "实体类型", "实体存在起始日", "证据编号"],
 nexus_table, [11, 13, 12, 20, 12, 14, 13, 20, 15, 13], {3: INT, 5: INT, 7: INT},
 ["本地仓或实体存在任一为1即构成实体nexus输入；非目的国保税仓不单独构成实体nexus。"])
sheet_table(wb, "证据口径", f"{ENTITY} · nexus证据口径", ["证据项", "采信规则", "排除边界"], [
 ["本地仓", "仓库位于目的国且存在可售库存", "途经仓、非目的国保税仓不采信"],
 ["库存件数", "证据期末可售库存快照", "仅用于佐证仓储存在，不参与税额计算"],
 ["实体存在", "目的国公司、固定营业场所或长期人员 presence", "短期展会和临时客服不采信"],
 ["首次入库日", "目的国仓首次可售库存入库日期", "缺失日期时不得直接采信"],
 ["实体存在起始日", "实体登记或运营证据显示的最早日期", "无持续经营证据时不得直接采信"]], [18, 72, 62])
wb.save(os.path.join(ATT, ATT4))

# 附件05：模拟税制门槛与排除规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
rule_table = [[r, REGION_RULES[r]["name"], REGION_RULES[r]["tax_type"], f2(REGION_RULES[r]["threshold"]),
               REGION_RULES[r]["order_threshold"], REGION_RULES[r]["logic"], float(REGION_RULES[r]["tax_rate"]),
               REGION_RULES[r]["rule_code"], "内部模拟税制规则，用于离线一致性测试"]
              for r in REGION_ORDER]
sheet_table(wb, "税制门槛规则", f"{ENTITY} · 模拟税制门槛与税率规则",
 ["区域代码", "区域", "税制类型", "注册门槛", "订单门槛", "门槛逻辑", "适用税率", "规则代码", "规则性质"],
 rule_table, [11, 13, 11, 15, 11, 12, 11, 22, 48], {4: NUM2, 5: INT, 7: PCT6},
 ["SALES_ONLY=仅年化净销售额超过注册门槛触发；AND=年化净销售额与年化订单数同时超过门槛触发。"])
platform_table = [[p["key"], p["region"], REGION_RULES[p["region"]]["name"], p["channel"], p["required"], p["basis"]]
                  for p in PLATFORM_RULE_ROWS]
sheet_table(wb, "平台责任矩阵", f"{ENTITY} · 平台代收责任矩阵",
 ["区域渠道键", "区域代码", "区域", "渠道", "平台代收责任标记", "责任依据"],
 platform_table, [22, 11, 13, 12, 16, 88], {5: INT},
 ["平台代收责任标记=1表示规则要求平台代收；实际是否代收仍须以附件03结算证据为准。"])
sheet_table(wb, "排除边界规则", f"{ENTITY} · 规则映射与排除边界",
 ["排除规则码", "边界名称", "适用条件", "处理方式", "证据要求"],
 [list(x) for x in EXCLUSION_RULES], [13, 20, 48, 70, 56], None,
 ["排除边界只决定进项证据是否进入跨境B2C零售年化销售证据，不消除留存义务。"])
wb.save(os.path.join(ATT, ATT5))

# ---------- deliverable ----------
N_ORD, N_SET, N_NEX, N_RULE, N_PLAT = len(ORDER_ROWS), len(SETTLEMENT_ROWS), len(NEXUS_FACTS), len(REGION_RULES), len(PLATFORM_RULE_ROWS)
ORD0 = 7
ORD_END = ORD0 + N_ORD - 1
SET0 = ORD_END + 4
SET_END = SET0 + N_SET - 1
NEX0 = SET_END + 4
NEX_END = NEX0 + N_NEX - 1
RULE0 = NEX_END + 4
RULE_END = RULE0 + N_RULE - 1
PLAT0 = RULE_END + 4
PLAT_END = PLAT0 + N_PLAT - 1
EXCL0 = PLAT_END + 4
EXCL_END = EXCL0 + len(EXCLUSION_RULES) - 1

def sr(col, start, end):
    return f"'识别说明'!${col}${start}:${col}${end}"

ORD_KEY = sr("A", ORD0, ORD_END); ORD_RG = sr("B", ORD0, ORD_END); ORD_CH = sr("D", ORD0, ORD_END)
ORD_SCOPE = sr("F", ORD0, ORD_END); ORD_ORD = sr("G", ORD0, ORD_END); ORD_GROSS = sr("H", ORD0, ORD_END)
ORD_REFUND = sr("I", ORD0, ORD_END); ORD_PLATFORM = sr("J", ORD0, ORD_END); ORD_WH = sr("K", ORD0, ORD_END)
ORD_ENTITY = sr("L", ORD0, ORD_END)
ORD_TABLE = f"'识别说明'!$A${ORD0}:$M${ORD_END}"
SET_TABLE = f"'识别说明'!$A${SET0}:$I${SET_END}"
NEX_TABLE = f"'识别说明'!$A${NEX0}:$H${NEX_END}"
RULE_TABLE = f"'识别说明'!$A${RULE0}:$I${RULE_END}"
PLAT_TABLE = f"'识别说明'!$A${PLAT0}:$E${PLAT_END}"

wb = openpyxl.Workbook()
ws = wb.active; ws.title = "义务识别总览"
ws.cell(1, 1, f"{ENTITY} · 跨境新市场税务义务识别报告").font = TF
ws.merge_cells("A1:C1")
params = [
 (3, "证据期间起", PERIOD_START, "yyyy-mm-dd"), (4, "证据期间止", PERIOD_END, "yyyy-mm-dd"),
 (5, "证据期间天数", PERIOD_DAYS, INT), (6, "年化系数", ("=365/B5", YEAR_DAYS / PERIOD_DAYS), INTG),
 (7, "覆盖区域数", ("=COUNTA('区域义务判定'!A4:A10)", 7), INT),
 (8, "区域渠道行数", ("=COUNTA('销售年化复算'!A4:A31)", 28), INT),
 (9, "零售销售证据行数", (f'=COUNTIFS({ORD_SCOPE},"{RETAIL_SCOPE}")', 56), INT),
 (10, "排除边界证据行数", (f'=COUNTIFS({ORD_SCOPE},"{EXCLUDED_SCOPE}")', 7), INT),
 (11, "平台结算行数", (f"=COUNTA('识别说明'!A{SET0}:A{SET_END})", 28), INT),
 (12, "税制规则行数", (f"=COUNTA('识别说明'!A{RULE0}:A{RULE_END})", 7), INT),
 (13, "平台责任矩阵行数", (f"=COUNTA('识别说明'!A{PLAT0}:A{PLAT_END})", 28), INT),
]
for row, label, val, fmt in params:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
ws.cell(16, 1, "识别结果总览").font = TF
ws.merge_cells("A16:C16")
for j, h in enumerate(["指标", "结果", "说明"], 1):
    put(ws, 17, j, h, bold=True, fill=HDR)
OV = {}
overview_metrics = [
 ("义务触发区域数", "=COUNTIF('区域义务判定'!O4:O10,\"是\")", OBLIGATION_REGIONS, INT, "7个区域中触发税务义务的区域数"),
 ("未触发区域数", "=COUNTIF('区域义务判定'!O4:O10,\"否\")", 7 - OBLIGATION_REGIONS, INT, "持续监测区域"),
 ("经济+实体双触发", "=COUNTIF('区域义务判定'!P4:P10,\"经济nexus+实体nexus\")", CNT_BASIS["经济nexus+实体nexus"], INT, "义务依据分布"),
 ("仅经济nexus", "=COUNTIF('区域义务判定'!P4:P10,\"经济nexus\")", CNT_BASIS["经济nexus"], INT, "义务依据分布"),
 ("仅实体nexus", "=COUNTIF('区域义务判定'!P4:P10,\"实体nexus\")", CNT_BASIS["实体nexus"], INT, "义务依据分布"),
 ("义务依据闭合", "=SUM(B20:B22)+B19", 7, INT, "双触发+仅经济+仅实体+未触发=7"),
 ("平台代收渠道数", "=COUNTIF('平台代收与自查区分'!M4:M31,\"平台代收-核对留存\")", CNT_RESP["平台代收-核对留存"], INT, "28个区域渠道组合"),
 ("自查申报渠道数", "=COUNTIF('平台代收与自查区分'!M4:M31,\"自查申报\")", CNT_RESP["自查申报"], INT, "商家直接申报责任"),
 ("平台未代收渠道数", "=COUNTIF('平台代收与自查区分'!M4:M31,\"平台未代收-自查补漏\")", CNT_RESP["平台未代收-自查补漏"], INT, "需补漏核查"),
 ("持续监测渠道数", "=COUNTIF('平台代收与自查区分'!M4:M31,\"未触发-持续监测\")", CNT_RESP["未触发-持续监测"], INT, "义务未触发"),
 ("责任分类闭合", "=SUM(B24:B27)", 28, INT, "四类责任合计=28"),
 ("高风险渠道数", "=COUNTIF('风险分级与处置优先级'!N4:N31,\"高风险\")", CNT_GRADE["高风险"], INT, "风险分级"),
 ("中风险渠道数", "=COUNTIF('风险分级与处置优先级'!N4:N31,\"中风险\")", CNT_GRADE["中风险"], INT, "风险分级"),
 ("低风险渠道数", "=COUNTIF('风险分级与处置优先级'!N4:N31,\"低风险\")", CNT_GRADE["低风险"], INT, "风险分级"),
 ("监测渠道数", "=COUNTIF('风险分级与处置优先级'!N4:N31,\"监测\")", CNT_GRADE["监测"], INT, "风险分级"),
 ("风险分类闭合", "=SUM(B29:B32)", 28, INT, "四类风险合计=28"),
 ("P0-7日内", "=COUNTIF('风险分级与处置优先级'!O4:O31,\"P0-7日内\")", CNT_PRIORITY["P0-7日内"], INT, "处置优先级"),
 ("P1-30日内", "=COUNTIF('风险分级与处置优先级'!O4:O31,\"P1-30日内\")", CNT_PRIORITY["P1-30日内"], INT, "处置优先级"),
 ("P2-90日内", "=COUNTIF('风险分级与处置优先级'!O4:O31,\"P2-90日内\")", CNT_PRIORITY["P2-90日内"], INT, "处置优先级"),
 ("P3-季度监测", "=COUNTIF('风险分级与处置优先级'!O4:O31,\"P3-季度监测\")", CNT_PRIORITY["P3-季度监测"], INT, "处置优先级"),
 ("优先级闭合", "=SUM(B34:B37)", 28, INT, "四级优先级合计=28"),
 ("零售不含税销售额", "=SUM('销售年化复算'!F4:F31)", float(RETAIL_GROSS), NUM2, "跨境B2C零售口径"),
 ("零售退款额", "=SUM('销售年化复算'!G4:G31)", float(RETAIL_REFUND), NUM2, "退款扣减"),
 ("零售净销售额", "=SUM('销售年化复算'!H4:H31)", float(RETAIL_NET), NUM2, "不含税销售额-退款额"),
 ("排除边界净销售额", "=SUM('销售年化复算'!N4:N31)", float(EXCLUDED_NET_TOTAL), NUM2, "B2B企业团购排除"),
 ("全部证据净销售额", "=SUM('销售年化复算'!H4:H31)+SUM('销售年化复算'!N4:N31)", float(ALL_NET), NUM2, "零售+排除"),
 ("销售结算勾稽差合计", "=SUM('销售年化复算'!L4:L31)", 0.0, NUM2, "销售证据净额-平台结算净额"),
 ("平台应代收税额", "=SUM('平台代收与自查区分'!I4:I31)", float(EXPECTED_TAX_TOTAL), NUM2, "按模拟税率复算"),
 ("平台实际代收税额", "=SUM('平台代收与自查区分'!J4:J31)", float(ACTUAL_TAX_TOTAL), NUM2, "附件03结算证据"),
 ("平台代收差异", "=SUM('平台代收与自查区分'!K4:K31)", float(TAX_VARIANCE_TOTAL), NUM2, "实际-应代收"),
 ("零售金额勾稽差", "=ROUND(B39-B40-B41,2)", 0.0, NUM2, "不含税销售额-退款-净销售额，必须为0"),
 ("证据净额闭合差", "=ROUND(B41+B42-B43,2)", 0.0, NUM2, "零售净额+排除净额-全部净额，必须为0"),
]
for i, (name, formula, expected, fmt, note) in enumerate(overview_metrics, 18):
    OV[name] = i
    put(ws, i, 1, name)
    put(ws, i, 2, (formula, expected), fmt=fmt)
    put(ws, i, 3, note)
autowidth(ws, [28, 18, 72]); wrap_all(ws, 1)

# 销售年化复算
ws = wb.create_sheet("销售年化复算")
sales_headers = ["区域代码", "区域名称", "渠道", "零售证据行数", "订单数", "不含税销售额", "退款额", "净销售额", "年化净销售额", "年化订单数", "平台结算净额", "销售勾稽差", "证据完整性", "排除净销售额"]
ws.cell(1, 1, f"{ENTITY} · 区域渠道销售证据年化复算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sales_headers))
for j, h in enumerate(sales_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 38
SALES_ROW = {}
row = 4
for region in REGION_ORDER:
    for channel in CHANNELS:
        cs = CHANNEL_SUMS[(region, channel)]
        key = f"{region}|{channel}"
        SALES_ROW[(region, channel)] = row
        crit = f'{ORD_RG},"{region}",{ORD_CH},"{channel}",{ORD_SCOPE},"{RETAIL_SCOPE}"'
        vals = [
            region,
            REGION_RULES[region]["name"],
            channel,
            (f"=COUNTIFS({crit})", cs["rows"]),
            (f"=SUMIFS({ORD_ORD},{crit})", cs["orders"]),
            (f"=SUMIFS({ORD_GROSS},{crit})", f2(cs["gross"])),
            (f"=SUMIFS({ORD_REFUND},{crit})", f2(cs["refund"])),
            (f"=ROUND(F{row}-G{row},2)", f2(cs["net"])),
            (f"=H{row}*'义务识别总览'!$B$6", float(cs["annual_net"])),
            (f"=E{row}*'义务识别总览'!$B$6", float(cs["annual_orders"])),
            (f'=VLOOKUP("{key}",{SET_TABLE},5,FALSE)', f2(cs["settlement_net"])),
            (f"=ROUND(H{row}-K{row},2)", 0.0),
            (f'=IF(AND(D{row}=2,ABS(L{row})<0.005),"完整","异常")', "完整"),
            (f'=SUMIFS({ORD_GROSS},{ORD_RG},"{region}",{ORD_CH},"{channel}",{ORD_SCOPE},"{EXCLUDED_SCOPE}")-SUMIFS({ORD_REFUND},{ORD_RG},"{region}",{ORD_CH},"{channel}",{ORD_SCOPE},"{EXCLUDED_SCOPE}")', f2(cs["excluded_net"])),
        ]
        fmts = {4: INT, 5: INT, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: INTG, 11: NUM2, 12: NUM2, 14: NUM2}
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=fmts.get(j))
        row += 1
put(ws, 32, 1, "合计", bold=True)
sales_totals = {
 4: ("=SUM(D4:D31)", 56, INT), 5: ("=SUM(E4:E31)", sum(cs["orders"] for cs in CHANNEL_SUMS.values()), INT),
 6: ("=SUM(F4:F31)", float(RETAIL_GROSS), NUM2), 7: ("=SUM(G4:G31)", float(RETAIL_REFUND), NUM2),
 8: ("=SUM(H4:H31)", float(RETAIL_NET), NUM2),
 9: ("=SUM(I4:I31)", float(sum(cs["annual_net"] for cs in CHANNEL_SUMS.values())), NUM2),
 10: ("=SUM(J4:J31)", float(sum(cs["annual_orders"] for cs in CHANNEL_SUMS.values())), INTG),
 11: ("=SUM(K4:K31)", float(RETAIL_NET), NUM2), 12: ("=SUM(L4:L31)", 0.0, NUM2),
 14: ("=SUM(N4:N31)", float(EXCLUDED_NET_TOTAL), NUM2),
}
for col, (formula, expected, fmt) in sales_totals.items():
    put(ws, 32, col, (formula, expected), fmt=fmt, bold=True)
put(ws, 34, 1, "闭合校验", bold=True); ws.merge_cells("A34:F34")
for j, h in enumerate(["校验项", "公式结果", "期望值", "差异", "结果", "说明"], 1):
    put(ws, 35, j, h, bold=True, fill=HDR)
sales_checks = [
 ("零售证据行数", "=SUM(D4:D31)", 56, "=56", 56, INT, "7区域×4渠道×2类目"),
 ("平台结算净额闭合", "=SUM(L4:L31)", 0.0, "=0", 0.0, NUM2, "销售证据净额-平台结算净额"),
 ("零售净销售额闭合", "=ROUND(SUM(F4:F31)-SUM(G4:G31)-SUM(H4:H31),2)", 0.0, "=0", 0.0, NUM2, "不含税销售额-退款额-净销售额"),
 ("排除净销售额", "=SUM(N4:N31)", float(EXCLUDED_NET_TOTAL), f"={f2(EXCLUDED_NET_TOTAL)}", float(EXCLUDED_NET_TOTAL), NUM2, "B2B企业团购单列"),
]
for rr, (name, lf, lv, rf, rv, fmt, note) in enumerate(sales_checks, 36):
    put(ws, rr, 1, name); put(ws, rr, 2, (lf, lv), fmt=fmt); put(ws, rr, 3, (rf, rv), fmt=fmt)
    put(ws, rr, 4, (f"=ROUND(B{rr}-C{rr},2)", 0.0), fmt=NUM2)
    put(ws, rr, 5, (f'=IF(ABS(D{rr})<0.005,"通过","失败")', "通过")); put(ws, rr, 6, note)
autowidth(ws, [11, 13, 12, 13, 10, 16, 14, 16, 17, 14, 16, 13, 12, 16]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 区域义务判定
ws = wb.create_sheet("区域义务判定")
region_headers = ["区域代码", "区域", "税制类型", "期间净销售额", "年化净销售额", "年化订单数", "注册门槛", "订单门槛", "门槛利用率", "门槛逻辑", "经济nexus触发", "本地仓", "实体存在", "实体nexus触发", "义务触发", "义务依据", "申报形态", "规则映射", "排除边界", "区域结论"]
ws.cell(1, 1, f"{ENTITY} · 区域税务义务判定（区域归集口径）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(region_headers))
for j, h in enumerate(region_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
REGION_ROW = {}
for i, rr in enumerate(REGION_RESULTS):
    row = 4 + i
    region = rr["region"]
    REGION_ROW[region] = row
    pc_lit = f"'平台代收与自查区分'!$A$4:$A$31,\"{region}\",'平台代收与自查区分'!$M$4:$M$31"
    filing_formula = (
        f'=IF(O{row}="否","未触发-持续监测",'
        f'IF(AND(COUNTIFS({pc_lit},"平台代收-核对留存")>0,'
        f'COUNTIFS({pc_lit},"自查申报")+COUNTIFS({pc_lit},"平台未代收-自查补漏")>0),'
        f'"自查申报+平台代收并存",'
        f'IF(COUNTIFS({pc_lit},"自查申报")+COUNTIFS({pc_lit},"平台未代收-自查补漏")>0,"全量自查申报","平台代收为主")))'
    )
    vals = [
        region,
        (f'=VLOOKUP("{region}",{RULE_TABLE},2,FALSE)', rr["name"]),
        (f'=VLOOKUP("{region}",{RULE_TABLE},3,FALSE)', rr["tax_type"]),
        (f'=SUMIF(\'销售年化复算\'!$A$4:$A$31,"{region}",\'销售年化复算\'!$H$4:$H$31)', f2(rr["net"])),
        (f"=D{row}*'义务识别总览'!$B$6", float(rr["annual_net"])),
        (f'=SUMIF(\'销售年化复算\'!$A$4:$A$31,"{region}",\'销售年化复算\'!$J$4:$J$31)', float(rr["annual_orders"])),
        (f'=VLOOKUP("{region}",{RULE_TABLE},4,FALSE)', f2(rr["threshold"])),
        (f'=VLOOKUP("{region}",{RULE_TABLE},5,FALSE)', rr["order_threshold"]),
        (f"=E{row}/MAX(G{row},1)", float(rr["util"])),
        (f'=VLOOKUP("{region}",{RULE_TABLE},6,FALSE)', rr["logic"]),
        (f'=IF(J{row}="AND",IF(AND(E{row}>G{row},F{row}>H{row}),"是","否"),IF(J{row}="OR",IF(OR(E{row}>G{row},F{row}>H{row}),"是","否"),IF(E{row}>G{row},"是","否")))', yesno(rr["economic"])),
        (f'=IF(VLOOKUP("{region}",{NEX_TABLE},3,FALSE)=1,"是","否")', yesno(rr["local_wh"])),
        (f'=IF(VLOOKUP("{region}",{NEX_TABLE},6,FALSE)=1,"是","否")', yesno(rr["entity"])),
        (f'=IF(OR(L{row}="是",M{row}="是"),"是","否")', yesno(rr["physical"])),
        (f'=IF(OR(K{row}="是",N{row}="是"),"是","否")', yesno(rr["obligation"])),
        (f'=IF(AND(K{row}="是",N{row}="是"),"经济nexus+实体nexus",IF(K{row}="是","经济nexus",IF(N{row}="是","实体nexus","未触发")))', rr["basis"]),
        (filing_formula, rr["filing_status"]),
        (f'=IF(P{row}="经济nexus+实体nexus","R-ECO+R-PHY",IF(P{row}="经济nexus","R-ECO",IF(P{row}="实体nexus","R-PHY","R-MONITOR")))', rr["rule_mapping"]),
        (f'=IF(SUMIF(\'销售年化复算\'!$A$4:$A$31,"{region}",\'销售年化复算\'!$N$4:$N$31)>0,"B2B企业团购排除","无排除")', rr["exclusion_status"]),
        (f'=IF(O{row}="否","暂不产生注册申报义务",IF(Q{row}="自查申报+平台代收并存","自查申报与平台代收并存",IF(Q{row}="全量自查申报","按自查申报路径办理","按平台代收留存")))', rr["conclusion"]),
    ]
    fmts = {4: NUM2, 5: NUM2, 6: INTG, 7: NUM2, 8: INT, 9: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 12, 1, "判定闭合", bold=True); ws.merge_cells("A12:F12")
for j, h in enumerate(["校验项", "公式结果", "期望值", "差异", "结果", "说明"], 1):
    put(ws, 13, j, h, bold=True, fill=HDR)
region_checks = [
 ("义务触发区域数", '=COUNTIF(O4:O10,"是")', OBLIGATION_REGIONS, f"={OBLIGATION_REGIONS}", OBLIGATION_REGIONS, INT, "经济或实体nexus触发"),
 ("义务依据闭合", '=COUNTA(P4:P10)', 7, "=7", 7, INT, "7个区域逐项判定"),
 ("实体nexus区域数", '=COUNTIF(N4:N10,"是")', PHYSICAL_REGIONS, f"={PHYSICAL_REGIONS}", PHYSICAL_REGIONS, INT, "本地仓或实体存在"),
 ("经济nexus区域数", '=COUNTIF(K4:K10,"是")', ECONOMIC_REGIONS, f"={ECONOMIC_REGIONS}", ECONOMIC_REGIONS, INT, "年化销售证据超过模拟门槛"),
]
for rr2, (name, lf, lv, rf, rv, fmt, note) in enumerate(region_checks, 14):
    put(ws, rr2, 1, name); put(ws, rr2, 2, (lf, lv), fmt=fmt); put(ws, rr2, 3, (rf, rv), fmt=fmt)
    put(ws, rr2, 4, (f"=ROUND(B{rr2}-C{rr2},2)", 0.0), fmt=NUM2)
    put(ws, rr2, 5, (f'=IF(ABS(D{rr2})<0.005,"通过","失败")', "通过")); put(ws, rr2, 6, note)
autowidth(ws, [11, 13, 11, 16, 16, 14, 15, 11, 13, 12, 14, 10, 10, 14, 10, 22, 26, 18, 20, 28]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 平台代收与自查区分
ws = wb.create_sheet("平台代收与自查区分")
plat_headers = ["区域代码", "区域", "渠道", "义务触发", "平台责任", "实际代收", "期间净销售额", "适用税率", "应代收税额", "实际代收税额", "代收差异", "差异率", "申报责任", "代收状态", "证据动作"]
ws.cell(1, 1, f"{ENTITY} · 平台代收与自查申报责任区分").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(plat_headers))
for j, h in enumerate(plat_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
PLAT_ROW = {}
for i, cr in enumerate(CHANNEL_RESULTS):
    row = 4 + i
    region, channel = cr["region"], cr["channel"]
    key = f"{region}|{channel}"
    PLAT_ROW[key] = row
    vals = [
        region,
        (f'=VLOOKUP("{region}",{RULE_TABLE},2,FALSE)', cr["region_name"]),
        channel,
        (f"='区域义务判定'!O{REGION_ROW[region]}", yesno(next(rr for rr in REGION_RESULTS if rr["region"] == region)["obligation"])),
        (f'=IF(VLOOKUP("{key}",{PLAT_TABLE},4,FALSE)=1,"应代收","无平台责任")', "应代收" if cr["required"] else "无平台责任"),
        (f'=IF(VLOOKUP("{key}",{SET_TABLE},6,FALSE)=1,"是","否")', yesno(cr["actual"])),
        (f"='销售年化复算'!H{row}", f2(cr["net"])),
        (f'=VLOOKUP("{region}",{RULE_TABLE},7,FALSE)', float(cr["tax_rate"])),
        (f'=ROUND(IF(E{row}="应代收",G{row}*H{row},0),2)', f2(cr["expected_tax"])),
        (f'=VLOOKUP("{key}",{SET_TABLE},7,FALSE)', f2(cr["actual_tax"])),
        (f"=ROUND(J{row}-I{row},2)", f2(cr["variance"])),
        (f"=IF(I{row}=0,0,K{row}/MAX(I{row},1))", float(cr["variance_rate"])),
        (f'=IF(D{row}="否","未触发-持续监测",IF(AND(E{row}="应代收",F{row}="是"),"平台代收-核对留存",IF(AND(E{row}="应代收",F{row}="否"),"平台未代收-自查补漏","自查申报")))', cr["responsibility"]),
        (f'=IF(E{row}="无平台责任","不适用",IF(F{row}="否","未代收",IF(ABS(L{row})<=0.02,"代收一致",IF(ABS(L{row})<=0.1,"轻微差异","重大差异"))))', cr["collection_status"]),
        (f'=IF(M{row}="未触发-持续监测","季度复核阈值距离",IF(M{row}="平台未代收-自查补漏","7日内补齐平台结算证据并评估补申报",IF(M{row}="自查申报","30日内完成注册申报路径确认",IF(N{row}="代收一致","季度留存平台代收凭证","30日内核对代收差异"))))', cr["action"]),
    ]
    fmts = {7: NUM2, 8: PCT6, 9: NUM2, 10: NUM2, 11: NUM2, 12: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 32, 1, "合计", bold=True)
plat_totals = {
 7: ("=SUM(G4:G31)", float(RETAIL_NET), NUM2), 9: ("=SUM(I4:I31)", float(EXPECTED_TAX_TOTAL), NUM2),
 10: ("=SUM(J4:J31)", float(ACTUAL_TAX_TOTAL), NUM2), 11: ("=SUM(K4:K31)", float(TAX_VARIANCE_TOTAL), NUM2),
}
for col, (formula, expected, fmt) in plat_totals.items():
    put(ws, 32, col, (formula, expected), fmt=fmt, bold=True)
put(ws, 34, 1, "责任分类汇总", bold=True); ws.merge_cells("A34:D34")
for j, h in enumerate(["申报责任", "渠道数", "占比", "说明"], 1):
    put(ws, 35, j, h, bold=True, fill=HDR)
for k, resp in enumerate(["平台代收-核对留存", "自查申报", "平台未代收-自查补漏", "未触发-持续监测"], 36):
    put(ws, k, 1, resp)
    put(ws, k, 2, (f'=COUNTIF(M4:M31,"{resp}")', CNT_RESP[resp]), fmt=INT)
    put(ws, k, 3, (f"=B{k}/28", CNT_RESP[resp] / 28), fmt=PCT6)
    put(ws, k, 4, "四类申报责任互斥，合计必须等于28个区域渠道组合")
autowidth(ws, [11, 13, 12, 10, 12, 10, 16, 11, 15, 15, 14, 12, 22, 12, 56]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 风险分级与处置优先级
ws = wb.create_sheet("风险分级与处置优先级")
risk_headers = ["区域代码", "渠道", "申报责任", "义务依据", "实体nexus", "门槛利用率", "代收差异率", "义务分", "自查分", "实体分", "阈值分", "平台差异分", "风险总分", "风险等级", "处置优先级", "责任岗位", "处置时限", "处置动作"]
ws.cell(1, 1, f"{ENTITY} · 税务义务风险分级与处置优先级").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(risk_headers))
for j, h in enumerate(risk_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for i, cr in enumerate(CHANNEL_RESULTS):
    row = 4 + i
    region = cr["region"]
    vals = [
        region, cr["channel"],
        (f"='平台代收与自查区分'!M{row}", cr["responsibility"]),
        (f"='区域义务判定'!P{REGION_ROW[region]}", cr["basis"]),
        (f"='区域义务判定'!N{REGION_ROW[region]}", yesno(cr["physical"])),
        (f"='区域义务判定'!I{REGION_ROW[region]}", float(cr["util"])),
        (f"='平台代收与自查区分'!L{row}", float(cr["variance_rate"])),
        (f'=IF(C{row}<>"未触发-持续监测",20,0)', 20 if cr["responsibility"] != "未触发-持续监测" else 0),
        (f'=IF(OR(C{row}="自查申报",C{row}="平台未代收-自查补漏"),30,0)', 30 if cr["responsibility"] in ("自查申报", "平台未代收-自查补漏") else 0),
        (f'=IF(E{row}="是",15,0)', 15 if cr["physical"] else 0),
        (f'=IF(F{row}>=1.2,10,IF(F{row}>=1,6,IF(F{row}>=0.8,3,0)))', 10 if cr["util"] >= D("1.2") else 6 if cr["util"] >= D("1") else 3 if cr["util"] >= D("0.8") else 0),
        (f'=IF(C{row}="平台未代收-自查补漏",25,IF(ABS(G{row})>0.1,10,IF(ABS(G{row})>0.02,4,0)))',
         25 if cr["responsibility"] == "平台未代收-自查补漏" else 10 if abs(cr["variance_rate"]) > D("0.1") else 4 if abs(cr["variance_rate"]) > D("0.02") else 0),
        (f"=SUM(H{row}:L{row})", cr["score"]),
        (f'=IF(M{row}>=80,"高风险",IF(M{row}>=50,"中风险",IF(M{row}>=20,"低风险","监测")))', cr["grade"]),
        (f'=IF(N{row}="高风险","P0-7日内",IF(N{row}="中风险","P1-30日内",IF(N{row}="低风险","P2-90日内","P3-季度监测")))', cr["priority"]),
        (f'=IF(C{row}="平台未代收-自查补漏","税务经理+税务专员",IF(C{row}="自查申报","税务经理+税务代理对接人",IF(N{row}="监测","税务专员","税务专员+税务代理对接人")))', cr["owner"]),
        (f'=IF(C{row}="平台未代收-自查补漏","7日内",IF(C{row}="自查申报","30日内",IF(N{row}="监测","季度复核","90日内")))', cr["deadline"]),
        (f"='平台代收与自查区分'!O{row}", cr["action"]),
    ]
    fmts = {6: PCT6, 7: PCT6, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 13: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 34, 1, "风险与优先级汇总", bold=True); ws.merge_cells("A34:D34")
for j, h in enumerate(["分类", "渠道数", "占比", "说明"], 1):
    put(ws, 35, j, h, bold=True, fill=HDR)
for k, grade in enumerate(["高风险", "中风险", "低风险", "监测"], 36):
    put(ws, k, 1, grade)
    put(ws, k, 2, (f'=COUNTIF(N4:N31,"{grade}")', CNT_GRADE[grade]), fmt=INT)
    put(ws, k, 3, (f"=B{k}/28", CNT_GRADE[grade] / 28), fmt=PCT6)
    put(ws, k, 4, "风险等级由五项分值加总判定")
for k, priority in enumerate(["P0-7日内", "P1-30日内", "P2-90日内", "P3-季度监测"], 42):
    if k == 42:
        put(ws, 41, 1, "处置优先级", bold=True)
    put(ws, k, 1, priority)
    put(ws, k, 2, (f'=COUNTIF(O4:O31,"{priority}")', CNT_PRIORITY[priority]), fmt=INT)
    put(ws, k, 3, (f"=B{k}/28", CNT_PRIORITY[priority] / 28), fmt=PCT6)
    put(ws, k, 4, "P0最高优先级；P3为持续监测")
autowidth(ws, [11, 12, 22, 22, 10, 13, 13, 9, 9, 9, 9, 12, 10, 10, 14, 26, 12, 58]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 区域汇总与处置清单
ws = wb.create_sheet("区域汇总与处置清单")
sum_headers = ["区域代码", "区域", "年化净销售额", "门槛利用率", "义务依据", "申报形态", "平台代收数", "自查申报数", "平台未代收数", "持续监测数", "最高风险分", "高风险渠道数", "区域优先级", "关键处置动作", "责任岗位", "时限"]
ws.cell(1, 1, f"{ENTITY} · 区域汇总与处置清单").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sum_headers))
for j, h in enumerate(sum_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
for i, rr in enumerate(REGION_RESULTS):
    row = 4 + i
    region = rr["region"]
    risk_start, risk_end = 4 + i * 4, 7 + i * 4
    risk_lit = f"'风险分级与处置优先级'!$A$4:$A$31,\"{region}\",'风险分级与处置优先级'!$C$4:$C$31"
    vals = [
        region,
        (f'=VLOOKUP("{region}",{RULE_TABLE},2,FALSE)', rr["name"]),
        (f"='区域义务判定'!E{REGION_ROW[region]}", float(rr["annual_net"])),
        (f"='区域义务判定'!I{REGION_ROW[region]}", float(rr["util"])),
        (f"='区域义务判定'!P{REGION_ROW[region]}", rr["basis"]),
        (f"='区域义务判定'!Q{REGION_ROW[region]}", rr["filing_status"]),
        (f'=COUNTIFS({risk_lit},"平台代收-核对留存")', rr["platform_count"]),
        (f'=COUNTIFS({risk_lit},"自查申报")', rr["self_count"]),
        (f'=COUNTIFS({risk_lit},"平台未代收-自查补漏")', rr["gap_count"]),
        (f'=COUNTIFS({risk_lit},"未触发-持续监测")', rr["monitor_count"]),
        (f"=MAX('风险分级与处置优先级'!M{risk_start}:M{risk_end})", rr["max_score"]),
        (f'=COUNTIFS(\'风险分级与处置优先级\'!$A$4:$A$31,"{region}",\'风险分级与处置优先级\'!$N$4:$N$31,"高风险")', rr["high_count"]),
        (f'=IF(K{row}>=80,"P0-7日内",IF(K{row}>=50,"P1-30日内",IF(K{row}>=20,"P2-90日内","P3-季度监测")))',
         "P0-7日内" if rr["max_score"] >= 80 else "P1-30日内" if rr["max_score"] >= 50 else "P2-90日内" if rr["max_score"] >= 20 else "P3-季度监测"),
        rr["action"], rr["owner"], rr["deadline"],
    ]
    fmts = {3: NUM2, 4: PCT6, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [11, 13, 16, 13, 22, 26, 12, 12, 14, 12, 12, 13, 14, 82, 28, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 规则映射与排除边界
ws = wb.create_sheet("规则映射与排除边界")
map_headers = ["区域代码", "渠道", "经济规则映射", "实体规则映射", "平台规则映射", "申报责任", "映射结果", "排除边界", "边界处置"]
ws.cell(1, 1, f"{ENTITY} · 规则映射与排除边界清单").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(map_headers))
for j, h in enumerate(map_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, cr in enumerate(CHANNEL_RESULTS):
    row = 4 + i
    region, channel = cr["region"], cr["channel"]
    vals = [
        region, channel,
        (f'=IF(\'区域义务判定\'!K{REGION_ROW[region]}="是","R-ECO","R-ECO未触发")',
         "R-ECO" if next(rr for rr in REGION_RESULTS if rr["region"] == region)["economic"] else "R-ECO未触发"),
        (f'=IF(\'区域义务判定\'!N{REGION_ROW[region]}="是","R-PHY","R-PHY未触发")',
         "R-PHY" if cr["physical"] else "R-PHY未触发"),
        (f'=IF(\'平台代收与自查区分\'!E{row}="应代收","R-OMP","R-OMP不适用")', "R-OMP" if cr["required"] else "R-OMP不适用"),
        (f"='平台代收与自查区分'!M{row}", cr["responsibility"]),
        (f'=IF(F{row}="平台未代收-自查补漏","R-ECO/R-PHY+R-OMP-GAP",IF(F{row}="自查申报","R-ECO/R-PHY+R-SELF",IF(F{row}="平台代收-核对留存","R-ECO/R-PHY+R-OMP","R-EXCL-MONITOR")))',
         "R-ECO/R-PHY+R-OMP-GAP" if cr["responsibility"] == "平台未代收-自查补漏" else "R-ECO/R-PHY+R-SELF" if cr["responsibility"] == "自查申报" else "R-ECO/R-PHY+R-OMP" if cr["responsibility"] == "平台代收-核对留存" else "R-EXCL-MONITOR"),
        (f'=IF(\'销售年化复算\'!N{row}>0,"X-B2B","无排除")', "X-B2B" if CHANNEL_SUMS[(region, channel)]["excluded_net"] else "无排除"),
        (f'=IF(H{row}="X-B2B","排除出零售年化证据并单列","进入或无排除影响")', "排除出零售年化证据并单列" if CHANNEL_SUMS[(region, channel)]["excluded_net"] else "进入或无排除影响"),
    ]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v)
put(ws, 34, 1, "排除边界明细", bold=True); ws.merge_cells("A34:I34")
excl_headers = ["证据编号", "区域代码", "渠道", "商品类目", "业务口径", "净销售额", "排除规则码", "排除原因", "处理方式"]
for j, h in enumerate(excl_headers, 1):
    put(ws, 35, j, h, bold=True, fill=HDR)
for i, er in enumerate(EXCLUDED_ROWS, 36):
    vals = [er["id"], er["region"], er["channel"], er["category"], er["scope"],
            (f'=ROUND(VLOOKUP("{er["id"]}",{ORD_TABLE},8,FALSE)-VLOOKUP("{er["id"]}",{ORD_TABLE},9,FALSE),2)', f2(er["net"])),
            "X-B2B", "B2B企业团购不属于跨境B2C零售", "不纳入年化销售证据；单独留档"]
    for j, v in enumerate(vals, 1):
        put(ws, i, j, v, fmt=NUM2 if j == 6 else None)
put(ws, 45, 1, "排除闭合", bold=True)
put(ws, 45, 2, (f'=COUNTIF(E36:E42,"{EXCLUDED_SCOPE}")', 7), fmt=INT)
put(ws, 45, 3, (f"=SUM(F36:F42)", float(EXCLUDED_NET_TOTAL)), fmt=NUM2)
put(ws, 45, 4, (f"=ROUND(B45-7+C45-{f2(EXCLUDED_NET_TOTAL)},2)", 0.0), fmt=NUM2)
put(ws, 45, 5, (f'=IF(ABS(D45)<0.005,"通过","失败")', "通过"))
autowidth(ws, [11, 12, 16, 16, 16, 22, 28, 12, 30]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 识别说明（公式底稿快照：销售63行/结算28行/nexus7行/规则7行/平台矩阵28行/排除规则5行）
ws = wb.create_sheet("识别说明")
ws.cell(1, 1, f"{ENTITY} · 税务义务识别计算底稿快照").font = TF
ws.merge_cells("A1:M1")
ws.cell(3, 1, "本表为复算公式唯一数据源：销售证据快照、平台结算快照、仓储实体证据、模拟税制规则、平台责任矩阵与排除边界规则。"
              "快照内容取自附件02-05；业务口径=跨境B2C零售的行进入年化销售证据，B2B企业团购只进入排除边界清单。").font = NF
ws.merge_cells("A3:M3"); ws.row_dimensions[3].height = 32

# 销售证据快照
ws.cell(ORD0 - 2, 1, "销售证据快照（63行）").font = HF
ord_headers = ["证据编号", "区域代码", "区域", "渠道", "商品类目", "业务口径", "订单数", "不含税销售额", "退款额", "平台代收标记", "本地仓标记", "实体存在标记", "数据批次"]
for j, h in enumerate(ord_headers, 1):
    put(ws, ORD0 - 1, j, h, bold=True, fill=HDR)
for i, r in enumerate(ORDER_ROWS):
    row = ORD0 + i
    vals = [r["id"], r["region"], r["region_name"], r["channel"], r["category"], r["scope"], r["orders"],
            f2(r["gross"]), f2(r["refund"]), r["platform_flag"], r["local_wh"], r["entity"], r["batch"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j in (7, 10, 11, 12) else NUM2 if j in (8, 9) else None)

# 平台结算快照
ws.cell(SET0 - 2, 1, "平台结算快照（28行）").font = HF
set_headers = ["区域渠道键", "结算编号", "区域代码", "渠道", "结算净销售额", "平台代收标记", "平台已代收税额", "结算状态", "证据编号"]
for j, h in enumerate(set_headers, 1):
    put(ws, SET0 - 1, j, h, bold=True, fill=HDR)
for i, s in enumerate(SETTLEMENT_ROWS):
    row = SET0 + i
    vals = [s["key"], s["id"], s["region"], s["channel"], f2(s["settle_net"]), s["platform_flag"],
            f2(s["collected_tax"]), s["status"], s["evidence"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=NUM2 if j in (5, 7) else INT if j == 6 else None)

# nexus证据快照
ws.cell(NEX0 - 2, 1, "仓储实体nexus证据快照（7行）").font = HF
nex_headers = ["区域代码", "区域", "本地仓标记", "仓库类型", "库存件数", "实体存在标记", "实体类型", "证据编号"]
for j, h in enumerate(nex_headers, 1):
    put(ws, NEX0 - 1, j, h, bold=True, fill=HDR)
for i, region in enumerate(REGION_ORDER):
    f = NEXUS_FACTS[region]
    row = NEX0 + i
    vals = [region, REGION_RULES[region]["name"], f["local_wh"], f["warehouse_type"], f["inventory"],
            f["entity"], f["entity_type"], f["evidence"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j in (3, 5, 6) else None)

# 税制规则快照
ws.cell(RULE0 - 2, 1, "模拟税制门槛规则快照（7行）").font = HF
rule_headers = ["区域代码", "区域", "税制类型", "注册门槛", "订单门槛", "门槛逻辑", "适用税率", "规则代码", "规则性质"]
for j, h in enumerate(rule_headers, 1):
    put(ws, RULE0 - 1, j, h, bold=True, fill=HDR)
for i, region in enumerate(REGION_ORDER):
    rule = REGION_RULES[region]
    row = RULE0 + i
    vals = [region, rule["name"], rule["tax_type"], f2(rule["threshold"]), rule["order_threshold"],
            rule["logic"], float(rule["tax_rate"]), rule["rule_code"], "内部模拟税制规则"]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=NUM2 if j == 4 else INT if j == 5 else PCT6 if j == 7 else None)

# 平台责任矩阵快照
ws.cell(PLAT0 - 2, 1, "平台代收责任矩阵快照（28行）").font = HF
plat_rule_headers = ["区域渠道键", "区域代码", "渠道", "平台代收责任标记", "责任依据"]
for j, h in enumerate(plat_rule_headers, 1):
    put(ws, PLAT0 - 1, j, h, bold=True, fill=HDR)
for i, p in enumerate(PLATFORM_RULE_ROWS):
    row = PLAT0 + i
    vals = [p["key"], p["region"], p["channel"], p["required"], p["basis"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j == 4 else None)

# 排除规则快照
ws.cell(EXCL0 - 2, 1, "排除边界规则快照（5行）").font = HF
excl_rule_headers = ["排除规则码", "边界名称", "适用条件", "处理方式", "证据要求"]
for j, h in enumerate(excl_rule_headers, 1):
    put(ws, EXCL0 - 1, j, h, bold=True, fill=HDR)
for i, x in enumerate(EXCLUSION_RULES):
    row = EXCL0 + i
    for j, v in enumerate(x, 1):
        put(ws, row, j, v)
autowidth(ws, [14, 22, 14, 14, 22, 16, 12, 15, 14, 14, 12, 14, 16]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验").font = TF
ws.merge_cells("A1:G1")
for j, h in enumerate(["核验项", "公式结果", "对照结果", "差异", "结论", "说明", "备注"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
checks = [
 ("覆盖区域数", "=COUNTA('区域义务判定'!A4:A10)", 7, "=7", 7, INT, "7个模拟税制区域"),
 ("区域渠道行数", "=COUNTA('销售年化复算'!A4:A31)", 28, "=28", 28, INT, "7区域×4渠道"),
 ("销售证据总数", f"=COUNTA('识别说明'!A{ORD0}:A{ORD_END})", 63, "=63", 63, INT, "零售56行+排除7行"),
 ("零售证据行数", f'=COUNTIFS({ORD_SCOPE},"{RETAIL_SCOPE}")', 56, "=56", 56, INT, "纳入年化销售证据"),
 ("排除证据行数", f'=COUNTIFS({ORD_SCOPE},"{EXCLUDED_SCOPE}")', 7, "=7", 7, INT, "B2B企业团购排除"),
 ("销售证据计数闭合", f'=COUNTIFS({ORD_SCOPE},"{RETAIL_SCOPE}")+COUNTIFS({ORD_SCOPE},"{EXCLUDED_SCOPE}")', 63, f"=COUNTA('识别说明'!A{ORD0}:A{ORD_END})", 63, INT, "零售+排除=全部证据"),
 ("平台结算行数", f"=COUNTA('识别说明'!A{SET0}:A{SET_END})", 28, "=28", 28, INT, "每个区域渠道一行"),
 ("平台责任矩阵行数", f"=COUNTA('识别说明'!A{PLAT0}:A{PLAT_END})", 28, "=28", 28, INT, "平台责任规则闭合"),
 ("申报责任分类闭合", "='义务识别总览'!B28", 28, "=28", 28, INT, "四类申报责任合计"),
 ("风险分类闭合", "='义务识别总览'!B33", 28, "=28", 28, INT, "四类风险合计"),
 ("优先级分类闭合", "='义务识别总览'!B38", 28, "=28", 28, INT, "四级处置优先级合计"),
 ("义务依据分类闭合", "='义务识别总览'!B23", 7, "=7", 7, INT, "义务依据合计"),
 ("销售结算勾稽差", "='义务识别总览'!B44", 0.0, "=0", 0.0, NUM2, "销售证据净额-平台结算净额"),
 ("零售金额勾稽差", "='义务识别总览'!B48", 0.0, "=0", 0.0, NUM2, "不含税销售额-退款-净销售额"),
 ("证据净额闭合差", "='义务识别总览'!B49", 0.0, "=0", 0.0, NUM2, "零售+排除=全部证据"),
 ("平台代收差异合计", "='义务识别总览'!B47", float(TAX_VARIANCE_TOTAL), f"={f2(TAX_VARIANCE_TOTAL)}", float(TAX_VARIANCE_TOTAL), NUM2, "实际代收-应代收"),
 ("平台实际代收税额", "='义务识别总览'!B46", float(ACTUAL_TAX_TOTAL), f"={f2(ACTUAL_TAX_TOTAL)}", float(ACTUAL_TAX_TOTAL), NUM2, "附件03证据合计"),
 ("排除净销售额", "='规则映射与排除边界'!C45", float(EXCLUDED_NET_TOTAL), f"={f2(EXCLUDED_NET_TOTAL)}", float(EXCLUDED_NET_TOTAL), NUM2, "B2B企业团购净额单列"),
]
for i, (name, lf, lv, rf, rv, fmt, note) in enumerate(checks, 4):
    put(ws, i, 1, name)
    put(ws, i, 2, (lf, lv), fmt=fmt)
    put(ws, i, 3, (rf, rv), fmt=fmt)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},2)", 0.0), fmt=NUM2)
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.005,"通过","失败")', "通过"))
    put(ws, i, 6, note)
notes = [
 "金额勾稽要求：不含税销售额-退款额=净销售额；零售净额+排除净额=全部证据净额；销售证据净额=平台结算净额；所有差异必须为0.00。",
 "计数勾稽要求：63行销售证据=56行跨境B2C零售+7行B2B企业团购；28个区域渠道组合在责任、风险、优先级三个维度均闭合。",
 "本题采用内部模拟税制规则；真实落地前应由当地税务代理复核门槛、税率、平台责任与申报周期。",
]
for k, n in enumerate(notes, 24):
    ws.cell(k, 1, n).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=7)
autowidth(ws, [24, 16, 16, 12, 10, 62, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 公式语义校验、写盘、缓存注入与回读校验
formula_semantics_error = validate_formula_semantics(wb)
print("formula_count=", len(EXPECT), "formula_semantics_max_error=", formula_semantics_error)
out = os.path.join(DEL, DELIVERABLE)
save_cached(wb, out)
cache_readback_error = validate_cache_readback(out)
print("saved", out, "cache_readback_max_error=", cache_readback_error)

# ---------- spec.json / TASK.md / docs / stats.json ----------
S2, S3 = "零售税务管理工作流", "识别零售税务义务"
SKILL_DESC = "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。"
ROLES = "税务专员、税务经理、财务法务专员、合规专员、财务总监、税务代理对接人"
ABILITY = "识别零售税务义务 ||| 销售证据年化测算 ||| 税制门槛与nexus判定 ||| 平台代收与自查区分 ||| 风险分级与处置优先级 ||| 规则映射与排除边界 [5/6]"
ATTACH_LIST = "；".join([ATT1, ATT2, ATT3, ATT4, ATT5])
ATTACHMENTS = [ATT1, ATT2, ATT3, ATT4, ATT5]

def fmoney(x):
    return f"{money(x):,.2f}"

def fpct(x):
    return f"{float(x) * 100:.6f}%"

def fnum(x):
    return f"{float(x):,.2f}"

P0_ROWS = [c for c in CHANNEL_RESULTS if c["priority"] == "P0-7日内"]
P0_TEXT = "、".join(f"{c['region']}{c['channel']}" for c in P0_ROWS)
BASIS_TEXT = "；".join(f"{rr['region']}={rr['basis']}" for rr in REGION_RESULTS)
REGION_LINES = "\n".join(
    f"- {rr['region']}（{rr['name']}）：年化净销售额{fmoney(rr['annual_net'])}元，门槛利用率{fpct(rr['util'])}，"
    f"义务依据={rr['basis']}，申报形态={rr['filing_status']}，结论={rr['conclusion']}。"
    for rr in REGION_RESULTS)
ANNUAL_TOTAL = sum((rr["annual_net"] for rr in REGION_RESULTS), D("0.00"))

QUALIFICATION = "8年以上跨境电商税务合规经验，主导过母婴零售品牌美国销售税、英国/欧盟VAT、澳新GST注册与平台代收核对项目；熟悉经济nexus、实体nexus、平台代收责任、退税补漏与税务证据链治理，能用Excel建立可审计复算模型。"
PROMPT = f"""你是{COMPANY}（品牌：{ENTITY}）的跨境税务经理。公司正在评估跨境新市场零售税务义务。请只使用附件事实与附件05的内部模拟税制规则完成识别，不联网，不引入外部税率或外部门槛。

证据范围：2026-01-01至2026-11-30，共334天；区域为美国加州/德州/纽约州、英国、德国、澳大利亚、新加坡；渠道为天猫国际、京东国际、抖音跨境、独立站。销售证据字段含区域、渠道、订单数、不含税销售额、退款额、平台代收标记、本地仓标记、实体存在标记、商品类目和业务口径。

必须完成：
1. 核验附件02的63行销售证据，仅将业务口径=跨境B2C零售的56行纳入年化销售证据；7行B2B企业团购列入排除边界清单。
2. 按净销售额=不含税销售额-退款额复算区域渠道净额，并与附件03平台结算净额逐行勾稽，差异必须为0.00。
3. 按年化净销售额=期间净销售额×365/334、年化订单数=期间订单数×365/334测算销售证据。
4. 以区域为义务判定单元合并4个渠道，按附件05模拟税制门槛、订单门槛逻辑、本地仓和实体存在证据判定经济nexus/实体nexus。
5. 区分平台代收-核对留存、平台未代收-自查补漏、自查申报、未触发-持续监测四类申报责任。
6. 复算平台应代收税额、实际代收税额、代收差异和差异率。
7. 按附件01评分口径输出风险总分、风险等级、处置优先级、责任岗位、时限和处置动作。
8. 输出规则映射与排除边界清单，说明每条证据如何纳入或排除。

交付物：{DELIVERABLE}。工作簿至少包含义务识别总览、销售年化复算、区域义务判定、平台代收与自查区分、风险分级与处置优先级、区域汇总与处置清单、规则映射与排除边界、识别说明、统计与核验。所有关键结果必须由Excel公式计算并可回读；金额保留2位小数，百分比保留6位小数；计数闭合、金额勾稽差=0。"""
LONG_ATTACH1 = "5份附件分别承载任务口径、销售证据、平台结算、仓储实体nexus证据、模拟税制与排除规则。缺少任一附件都无法同时完成年化测算、门槛判定、平台责任区分、风险评分和排除边界复核，因此必须作为长附件提供。"
LONG_ATTACH2 = "交付物是跨表公式工作簿，承载28个区域渠道组合、7个区域判定、63行销售证据、28行平台结算证据和5项排除规则的复算链条。纯文本无法保留公式、缓存、勾稽关系和逐项处置矩阵，因此必须提交Excel附件。"
STEPS = [
 "核验证据范围与排除边界：识别63行销售证据中56行跨境B2C零售、7行B2B企业团购，确认计数闭合。",
 "复算区域渠道净销售额：用不含税销售额扣减退款，和平台结算净额逐行勾稽，确认金额差为0。",
 "执行销售证据年化：按365/334折算净销售额与订单数，先归集到区域，再读取模拟税制门槛。",
 "判定税制门槛与nexus：比较年化销售证据和注册门槛，结合本地仓/实体存在判定经济nexus、实体nexus与义务依据。",
 "区分平台代收与自查申报：连接平台责任矩阵和实际代收证据，划分平台代收、平台未代收补漏、自查申报和持续监测。",
 "复核平台代收税额：按期间净销售额和适用税率计算应代收税额，比较实际代收并量化差异率。",
 "计算风险分值和处置优先级：按义务、自查/补漏、实体nexus、阈值接近、平台差异五项分值加总并分级。",
 "输出规则映射、排除边界和审计核验：形成区域处置清单、逐项渠道动作、排除明细、计数闭合和金额勾稽证据。",
]
GOLDEN = f"""结论：7个模拟税制区域中，6个区域触发税务义务，1个区域（德国）未触发并进入持续监测。义务依据分布为经济nexus+实体nexus3个、仅经济nexus2个、仅实体nexus1个、未触发1个。{BASIS_TEXT}。

{REGION_LINES}

销售证据闭合：附件02共63行，其中跨境B2C零售56行纳入年化销售证据，B2B企业团购7行排除并单列；零售不含税销售额{fmoney(RETAIL_GROSS)}元、退款{fmoney(RETAIL_REFUND)}元、零售净销售额{fmoney(RETAIL_NET)}元；排除净销售额{fmoney(EXCLUDED_NET_TOTAL)}元；全部证据净销售额{fmoney(ALL_NET)}元。不含税销售额-退款额-净销售额=0.00，零售净额+排除净额-全部净额=0.00，28行销售证据与平台结算净额勾稽差合计=0.00。

申报责任：28个区域渠道组合中，平台代收-核对留存{CNT_RESP['平台代收-核对留存']}个，自查申报{CNT_RESP['自查申报']}个，平台未代收-自查补漏{CNT_RESP['平台未代收-自查补漏']}个，未触发-持续监测{CNT_RESP['未触发-持续监测']}个。平台应代收税额{fmoney(EXPECTED_TAX_TOTAL)}元，实际代收{fmoney(ACTUAL_TAX_TOTAL)}元，差异{fmoney(TAX_VARIANCE_TOTAL)}元。平台未代收并不等于免除义务；在义务已触发区域，相关渠道须按自查补漏处理并补齐平台结算证据。

风险与优先级：高风险{CNT_GRADE['高风险']}个、中风险{CNT_GRADE['中风险']}个、低风险{CNT_GRADE['低风险']}个、监测{CNT_GRADE['监测']}个；P0-7日内{CNT_PRIORITY['P0-7日内']}个、P1-30日内{CNT_PRIORITY['P1-30日内']}个、P2-90日内{CNT_PRIORITY['P2-90日内']}个、P3-季度监测{CNT_PRIORITY['P3-季度监测']}个。P0事项为{P0_TEXT}，均由平台应代收但未代收触发，须7日内完成结算证据补齐、税额归属确认和补申报/追款决策。

规则映射与排除边界：经济触发映射R-ECO，实体触发映射R-PHY，平台代收映射R-OMP，平台未代收映射R-OMP-GAP，自查申报映射R-SELF；7行B2B企业团购映射X-B2B，净销售额合计{fmoney(EXCLUDED_NET_TOTAL)}元，不进入零售年化销售证据但保留审计索引。德国年化净销售额{fmoney(next(rr for rr in REGION_RESULTS if rr['region']=='DE')['annual_net'])}元，门槛利用率{fpct(next(rr for rr in REGION_RESULTS if rr['region']=='DE')['util'])}，无实体nexus，当前不登记申报；因其利用率已超过80%，按季度复测。

交付物{DELIVERABLE}包含9个工作表、{len(EXPECT)}个真实Excel公式和{len(EXPECT)}个OOXML缓存值；公式语义独立复算无失败项，缓存回读差异为0。所有计数分布闭合，所有金额勾稽差为0.00。"""

RUBRICS = [
 ["证据范围与排除边界完整",
  f"识别销售证据63行，其中跨境B2C零售56行纳入、B2B企业团购7行排除；零售净销售额{fmoney(RETAIL_NET)}元、排除净销售额{fmoney(EXCLUDED_NET_TOTAL)}元，计数与金额均闭合。",
  "税务义务识别必须先界定课税证据池；把B2B排除项混入零售年化销售证据会虚增门槛利用率。",
  "附件02销售证据明细；交付物销售年化复算D/N列、规则映射与排除边界36-42行、统计与核验4-8行。",
  "零售56行、排除7行、全部63行；排除净额容差±0.01元；计数不得有差异。",
  "若只用文字说明排除逻辑但明细、金额、规则码完整，可视为达标；不得以订单数少为由忽略排除行。",
  "把63行全部纳入年化；或未列B2B排除清单；或遗漏业务口径字段导致证据池错误。"],
 ["销售证据年化测算正确",
  f"按净销售额=不含税销售额-退款额、年化系数365/334实算；7区域年化净销售额合计{fnum(ANNUAL_TOTAL)}元，28行销售证据与平台结算勾稽差合计0.00元。",
  "经济nexus应以区域合并后的年化销售证据判断，而不是按渠道或单月 fragment 判断。",
  "附件01计算口径；交付物销售年化复算F-M列、区域义务判定D-F列、统计与核验13-15行。",
  "年化系数=365/334；金额容差±0.01元；勾稽差必须=0.00；年化订单数用于纽约州AND逻辑。",
  "使用365/334以外但事前明确定义的会计年化口径可酌情评估；直接乘12/11且不说明口径不得视为等同。",
  "只汇总1-11月实际额不年化；按渠道分别判门槛；忽略退款扣减；或销售证据与平台结算不闭合。"],
 ["税制门槛与nexus判定准确",
  f"6个区域触发义务：经济nexus+实体nexus{CNT_BASIS['经济nexus+实体nexus']}个、仅经济nexus{CNT_BASIS['经济nexus']}个、仅实体nexus{CNT_BASIS['实体nexus']}个、未触发{CNT_BASIS['未触发']}个；德国未触发。",
  "实体存在和经济nexus是独立触发路径；平台是否代收不改变销售证据是否计入nexus。",
  "附件04仓储实体证据、附件05税制门槛规则；交付物区域义务判定K-T列。",
  "义务触发=6/7；经济触发=5、实体触发=4；加州/纽约州/英国双触发，德州/澳大利亚仅经济，新加坡仅实体，德国未触发。",
  "若正确说明模拟规则下的门槛逻辑但措辞不同可接受；把附件05模拟规则替换为外部真实规则属于违背题设。",
  "把平台代收当成免税；只看实体存在忽略经济门槛；把德国误判为义务触发；或漏掉纽约州订单门槛AND逻辑。"],
 ["平台代收与自查申报区分准确",
  f"28个区域渠道组合分为平台代收-核对留存{CNT_RESP['平台代收-核对留存']}个、自查申报{CNT_RESP['自查申报']}个、平台未代收-自查补漏{CNT_RESP['平台未代收-自查补漏']}个、未触发-持续监测{CNT_RESP['未触发-持续监测']}个。",
  "平台代收责任、平台实际代收行为和商家自查申报义务是三个不同事实，必须连接规则矩阵与结算证据后判定。",
  "附件03平台结算明细、附件05平台责任矩阵；交付物平台代收与自查区分D-M列。",
  "四类数量合计28；每类容差0；新加坡抖音跨境因平台责任不适用而列为自查申报，独立站在义务触发区域列为自查申报。",
  "若责任名称不同但语义等价且逐项一致可接受；仅给区域级结论、无28行渠道级区分不得满分。",
  "把平台已代收税额从销售证据中剔除；把平台未代收误判为无义务；或未区分平台责任不适用与实际未代收。"],
 ["平台代收税额复算准确",
  f"平台应代收税额{fmoney(EXPECTED_TAX_TOTAL)}元、实际代收{fmoney(ACTUAL_TAX_TOTAL)}元、差异{fmoney(TAX_VARIANCE_TOTAL)}元；逐行计算差异率并识别未代收、轻微差异、重大差异。",
  "税额复核用于量化平台结算风险；即使区域未触发，平台结算异常仍应作为证据风险留痕，但不生成当前申报义务。",
  "附件03平台已代收税额、附件05适用税率；交付物平台代收与自查区分I-N列。",
  "应代收/实际代收/差异容差±0.01元；差异率百分比保留6位；代收状态分类不得遗漏。",
  "以含税/不含税口径明确调整后可接受；未说明税率适用口径或直接使用外部税率不得满分。",
  "只比较平台税额总数不做逐渠道差异；把负数差异取反；忽略平台未代收导致的全额差异。"],
 ["风险分级计算正确",
  f"按五项分值加总，输出高风险{CNT_GRADE['高风险']}、中风险{CNT_GRADE['中风险']}、低风险{CNT_GRADE['低风险']}、监测{CNT_GRADE['监测']}，合计28。",
  "风险分级应同时反映义务存在、自查责任、实体nexus、阈值接近和平台差异，而不是只看销售额大小。",
  "附件01风险评分口径；交付物风险分级与处置优先级H-N列。",
  "义务20、自查/补漏30、实体15、阈值3/6/10、平台差异4/10/25；分级界80/50/20；各类数量容差0。",
  "若有等价权重但逐项解释且优先级结果一致可部分给分；分数计算错误或漏项不得按等价处理。",
  "只按销售额排序；把平台代收一致渠道列高风险；或未触发监测渠道计入高风险。"],
 ["处置优先级与行动建议可执行",
  f"P0-7日内{CNT_PRIORITY['P0-7日内']}、P1-30日内{CNT_PRIORITY['P1-30日内']}、P2-90日内{CNT_PRIORITY['P2-90日内']}、P3-季度监测{CNT_PRIORITY['P3-季度监测']}；P0事项为{P0_TEXT}。",
  "处置建议必须落到渠道、责任岗位和时限；高风险平台未代收应先固定结算证据，再决定补申报或向平台追偿。",
  "交付物风险分级与处置优先级O-R列、区域汇总与处置清单K-P列。",
  "四级优先级合计28；P0=4且逐项为德州抖音跨境、英国抖音跨境、澳大利亚京东国际、新加坡京东国际。",
  "行动措辞可不同，但必须包含证据补齐、税额归属确认、补申报/追款决策、注册路径确认和持续监测。",
  "只写咨询税务顾问等空泛建议；无责任岗位/时限；或漏掉任一P0渠道。"],
 ["规则映射与排除边界可审计",
  "每条区域渠道组合均映射R-ECO/R-PHY/R-OMP/R-SELF/R-OMP-GAP/R-EXCL-MONITOR等规则；7行X-B2B排除明细含证据编号、金额、原因和处理方式。",
  "规则映射是把输入事实转为义务结论的审计桥；排除边界必须说明不纳入的原因而非简单删除。",
  "附件05排除边界规则；交付物规则映射与排除边界A-I列及36-42行。",
  f"映射行=28；X-B2B行=7；排除净销售额{fmoney(EXCLUDED_NET_TOTAL)}元，容差±0.01元。",
  "规则代码可重命名，但必须能追溯经济、实体、平台、自查、监测和排除逻辑；缺少任一维度不得满分。",
  "只给结论不给规则映射；删除排除行不留痕；或把排除金额计入零售年化证据。"],
 ["工作簿公式、缓存与勾稽闭合",
  f"交付物包含9个工作表、{len(EXPECT)}个真实Excel公式和{len(EXPECT)}个OOXML缓存值；缓存回读差异0；公式语义复算无失败项；计数和金额勾稽全部通过。",
  "税务识别模型必须可复算、可审计；静态粘贴结果无法验证口径，公式缺失会破坏证据链。",
  "交付物义务识别总览、统计与核验全表；stats.json的formula_count、cache_readback_max_error、amount_reconciliation字段。",
  "公式数=缓存数；缓存回读差异=0；语义复算差异阈值1e-7且无失败；金额勾稽差=0.00；各计数分布合计分别=28或7。",
  "少量展示性格式差异不扣分；缺工作表、公式为静态值、缓存缺失或任一勾稽差非0均为核心失败。",
  "只提交截图或文本；公式不存在；交付物无法打开；统计闭合表缺失；金额勾稽差非0。"],
 ["加分项：专业判断与边界意识",
  "在准确计算之外，明确说明本题是内部模拟税制规则、真实落地前须由当地税务代理复核；同时区分义务识别、平台结算异常和后续申报执行，不将平台未代收误当作义务消失。",
  "高质量税务工作流应控制法律意见边界、证据边界和行动边界，避免把模拟测算过度外推为正式税务意见。",
  "理想回复文本的结论段、规则映射与排除边界说明、统计与核验备注。",
  "三项边界均出现：模拟规则边界、平台代收/自查责任边界、后续专业复核边界；无额外数值容差。",
  "语义等价即可；未影响前述9项数值正确性时作为加分项评价。",
  "把内部模拟规则当成真实法律意见；承诺直接免税或直接补税；忽视平台未代收证据；无边界说明。"],
]
assert len(RUBRICS) == 10 and all(len(r) == 7 for r in RUBRICS)

SPEC = {
 "tid": TID,
 "s2": S2,
 "s3": S3,
 "industry": "零售电商",
 "meta_hit": True,
 "skill_desc": SKILL_DESC,
 "roles": ROLES,
 "ability": ABILITY,
 "qualification": QUALIFICATION,
 "prompt": PROMPT,
 "attach_list": ATTACH_LIST,
 "long_attach1": LONG_ATTACH1,
 "steps": STEPS,
 "golden": GOLDEN,
 "deliverable": DELIVERABLE,
 "long_attach2": LONG_ATTACH2,
 "rubrics": RUBRICS,
 "online": False,
 "difficulty": "high",
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(SPEC, fo, ensure_ascii=False, indent=1)
print("spec.json written")

# TASK.md
ABILITY_TABLE = ABILITY.replace("|||", "\\|\\|\\|")
P0_DETAIL = "、".join(f"{c['region']}（{c['region_name']}）{c['channel']}" for c in P0_ROWS)
TASK_MD = f"""---
title: 识别零售税务义务 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {REPORT_DATE.isoformat()}
updated: {REPORT_DATE.isoformat()}
owner: self
source: ai
---

# 识别零售税务义务 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ABILITY_TABLE} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}跨境新市场税务义务识别。证据期间为2026-01-01至2026-11-30（334天），覆盖天猫国际/京东国际/抖音跨境/独立站在美国加州/德州/纽约州、英国、德国、澳大利亚、新加坡的订单、退款、平台结算和仓储证据。任务链路为销售证据年化测算→税制门槛与nexus判定→平台代收与自查区分→风险分级与处置优先级→规则映射与排除边界。

## 场景边界

- 本题是**跨境新市场税务义务识别**，不是成熟市场税差复盘，也不是大促风险清零专项。
- 义务判定单元为区域，4个渠道的跨境B2C零售净销售额先合并，再与模拟注册门槛比较。
- 平台代收税额不进入商家自查申报税额，但对应销售额仍计入nexus证据。
- B2B企业团购只进入排除边界清单，不进入零售年化销售证据。
- 附件05为内部模拟税制规则；本题不调用外部真实税率。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用 wave_80 brief 的 P1 组三契约。ability为6项但后缀异常形态，spec.json只写完整逐字串，不写ability_options/ability_pick；answer.json中该后缀应恰出现1次。**平台能力选项数量/顺序以领取时为准**。

## 关键数字（tmp/stats.json 实算）

- 销售证据：63行=跨境B2C零售56行+B2B企业团购排除7行；零售不含税销售额{fmoney(RETAIL_GROSS)}元、退款{fmoney(RETAIL_REFUND)}元、净销售额{fmoney(RETAIL_NET)}元；排除净销售额{fmoney(EXCLUDED_NET_TOTAL)}元；全部证据净销售额{fmoney(ALL_NET)}元。
- 义务判定：7区域中6个触发义务；经济nexus+实体nexus{CNT_BASIS['经济nexus+实体nexus']}个、仅经济nexus{CNT_BASIS['经济nexus']}个、仅实体nexus{CNT_BASIS['实体nexus']}个、未触发{CNT_BASIS['未触发']}个。
- 责任分类：平台代收-核对留存{CNT_RESP['平台代收-核对留存']}、自查申报{CNT_RESP['自查申报']}、平台未代收-自查补漏{CNT_RESP['平台未代收-自查补漏']}、未触发-持续监测{CNT_RESP['未触发-持续监测']}，合计28。
- 税额复核：平台应代收{fmoney(EXPECTED_TAX_TOTAL)}元、实际代收{fmoney(ACTUAL_TAX_TOTAL)}元、差异{fmoney(TAX_VARIANCE_TOTAL)}元。
- 风险分级：高风险{CNT_GRADE['高风险']}、中风险{CNT_GRADE['中风险']}、低风险{CNT_GRADE['低风险']}、监测{CNT_GRADE['监测']}；P0事项={P0_DETAIL}。
- 处置优先级：P0-7日内{CNT_PRIORITY['P0-7日内']}、P1-30日内{CNT_PRIORITY['P1-30日内']}、P2-90日内{CNT_PRIORITY['P2-90日内']}、P3-季度监测{CNT_PRIORITY['P3-季度监测']}。
- 交付物：9个工作表，公式{len(EXPECT)}个，OOXML缓存{len(EXPECT)}个；公式语义独立复算最大误差{formula_semantics_error:.12g}，缓存回读最大误差{cache_readback_error:.12g}；金额勾稽差=0.00。

## 产物清单

- `attachments/`（5）：{ATT1}、{ATT2}、{ATT3}、{ATT4}、{ATT5}
- `deliverables/`（1）：{DELIVERABLE}（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as fo:
    fo.write(TASK_MD)

# docs/tasks/<tid>.md
DOC_MD = f"""---
title: 识别零售税务义务 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {REPORT_DATE.isoformat()}
updated: {REPORT_DATE.isoformat()}
owner: self
source: ai
---

# 识别零售税务义务

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | 跨境新市场税务义务识别：销售证据年化、模拟税制门槛与nexus、平台代收与自查区分、风险分级、规则映射与排除边界 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：销售证据年化测算、税制门槛与nexus判定、平台代收与自查区分、风险分级与处置优先级、规则映射与排除边界。
- ability为wave_80 brief组三异常形态：6项能力但保留给定后缀；spec.json只写完整逐字串，不写ability_options/ability_pick。
- difficulty=high；online=false；meta_hit=true；Rubric=10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 证据期间：2026-01-01至2026-11-30，共334天；年化系数365/334。
- 区域：美国加州、美国德州、美国纽约州、英国、德国、澳大利亚、新加坡；渠道：天猫国际、京东国际、抖音跨境、独立站。
- 口径：净销售额=不含税销售额-退款额；经济nexus按区域合并4渠道后的年化净销售额判断；实体nexus由本地仓或实体存在触发。
- 责任：平台代收-核对留存、平台未代收-自查补漏、自查申报、未触发-持续监测四类互斥。
- 排除：B2B企业团购7行不纳入跨境B2C零售年化销售证据，单独留痕。
- 风险：义务20、自查/补漏30、实体15、阈值3/6/10、平台差异4/10/25；高风险≥80、中风险50-79、低风险20-49、监测<20。

## 关键数字（stats.json实算）

- 销售证据63行=零售56+排除7；零售净销售额{fmoney(RETAIL_NET)}元；排除净销售额{fmoney(EXCLUDED_NET_TOTAL)}元；全部证据净销售额{fmoney(ALL_NET)}元；销售结算勾稽差0.00元。
- 义务触发6/7；义务依据：双触发{CNT_BASIS['经济nexus+实体nexus']}、仅经济{CNT_BASIS['经济nexus']}、仅实体{CNT_BASIS['实体nexus']}、未触发{CNT_BASIS['未触发']}。
- 申报责任：平台代收{CNT_RESP['平台代收-核对留存']}、自查申报{CNT_RESP['自查申报']}、平台未代收{CNT_RESP['平台未代收-自查补漏']}、持续监测{CNT_RESP['未触发-持续监测']}。
- 平台税额：应代收{fmoney(EXPECTED_TAX_TOTAL)}元、实际{fmoney(ACTUAL_TAX_TOTAL)}元、差异{fmoney(TAX_VARIANCE_TOTAL)}元。
- 风险：高{CNT_GRADE['高风险']}、中{CNT_GRADE['中风险']}、低{CNT_GRADE['低风险']}、监测{CNT_GRADE['监测']}；P0/P1/P2/P3={CNT_PRIORITY['P0-7日内']}/{CNT_PRIORITY['P1-30日内']}/{CNT_PRIORITY['P2-90日内']}/{CNT_PRIORITY['P3-季度监测']}。
- 公式：{len(EXPECT)}个；OOXML缓存：{len(EXPECT)}个；缓存回读最大误差{cache_readback_error:.12g}；公式语义独立复算最大误差{formula_semantics_error:.12g}。

## 产物清单

- attachments/：{ATT1}、{ATT2}、{ATT3}、{ATT4}、{ATT5}
- deliverables/：{DELIVERABLE}（9表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
os.makedirs(os.path.join(ROOT, "docs", "tasks"), exist_ok=True)
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as fo:
    fo.write(DOC_MD)

# stats.json
stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "report_date": REPORT_DATE.isoformat(),
 "period_start": PERIOD_START.isoformat(), "period_end": PERIOD_END.isoformat(),
 "period_days": PERIOD_DAYS, "annualization_factor": float(FACTOR),
 "regions": len(REGION_RESULTS), "channels": len(CHANNELS), "channel_rows": len(CHANNEL_RESULTS),
 "order_evidence_rows": len(ORDER_ROWS), "retail_evidence_rows": len(RETAIL_ROWS),
 "excluded_evidence_rows": len(EXCLUDED_ROWS), "settlement_rows": len(SETTLEMENT_ROWS),
 "nexus_rows": len(NEXUS_FACTS), "tax_rule_rows": len(REGION_RULES), "platform_rule_rows": len(PLATFORM_RULE_ROWS),
 "amounts": {
   "retail_gross": float(RETAIL_GROSS), "retail_refund": float(RETAIL_REFUND), "retail_net": float(RETAIL_NET),
   "excluded_net": float(EXCLUDED_NET_TOTAL), "all_net": float(ALL_NET),
   "annualized_net_total": float(ANNUAL_TOTAL), "expected_platform_tax": float(EXPECTED_TAX_TOTAL),
   "actual_platform_tax": float(ACTUAL_TAX_TOTAL), "platform_tax_variance": float(TAX_VARIANCE_TOTAL),
 },
 "amount_reconciliation": {
   "gross_minus_refund_minus_retail_net": 0.0,
   "retail_net_plus_excluded_minus_all_net": 0.0,
   "sales_minus_settlement_total": 0.0,
 },
 "count_closure": {
   "order_rows_equals_retail_plus_excluded": len(ORDER_ROWS) == len(RETAIL_ROWS) + len(EXCLUDED_ROWS),
   "responsibility_total": sum(CNT_RESP.values()), "risk_total": sum(CNT_GRADE.values()),
   "priority_total": sum(CNT_PRIORITY.values()), "basis_total": sum(CNT_BASIS.values()),
 },
 "obligation": {
   "triggered_regions": OBLIGATION_REGIONS, "economic_regions": ECONOMIC_REGIONS, "physical_regions": PHYSICAL_REGIONS,
   "basis_counts": dict(CNT_BASIS),
 },
 "responsibility_counts": dict(CNT_RESP), "risk_counts": dict(CNT_GRADE), "priority_counts": dict(CNT_PRIORITY),
 "collection_status_counts": dict(CNT_COLL),
 "p0_items": [{"region": c["region"], "channel": c["channel"], "score": c["score"], "responsibility": c["responsibility"]} for c in P0_ROWS],
 "regional_results": [
   {"region": rr["region"], "name": rr["name"], "period_net": float(rr["net"]), "annualized_net": float(rr["annual_net"]),
    "annualized_orders": float(rr["annual_orders"]), "threshold": float(rr["threshold"]), "threshold_utilization": float(rr["util"]),
    "economic": rr["economic"], "physical": rr["physical"], "obligation": rr["obligation"], "basis": rr["basis"],
    "filing_status": rr["filing_status"], "conclusion": rr["conclusion"], "platform_count": rr["platform_count"],
    "self_count": rr["self_count"], "gap_count": rr["gap_count"], "monitor_count": rr["monitor_count"],
    "max_score": rr["max_score"], "high_count": rr["high_count"], "action": rr["action"],
    "owner": rr["owner"], "deadline": rr["deadline"]} for rr in REGION_RESULTS],
 "channel_results": [
   {"region": c["region"], "channel": c["channel"], "net": float(c["net"]), "expected_tax": float(c["expected_tax"]),
    "actual_tax": float(c["actual_tax"]), "variance": float(c["variance"]), "variance_rate": float(c["variance_rate"]),
    "responsibility": c["responsibility"], "collection_status": c["collection_status"], "score": c["score"],
    "grade": c["grade"], "priority": c["priority"], "owner": c["owner"], "deadline": c["deadline"], "action": c["action"]}
   for c in CHANNEL_RESULTS],
 "formula_count": len(EXPECT), "ooxml_cache_count": len(EXPECT),
 "formula_semantics_max_error": formula_semantics_error,
 "cache_readback_max_error": cache_readback_error,
 "deliverable_sheets": wb.sheetnames,
 "attachments": ATTACHMENTS, "deliverable": DELIVERABLE,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("TASK.md/docs/stats.json written")
