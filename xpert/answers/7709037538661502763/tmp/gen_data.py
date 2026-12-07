#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037538661502763 KA线下连锁渠道合作审批。"""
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

TID = "7709037538661502763"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
APPROVAL_DATE = date(2026, 12, 15)
TARGET_LAUNCH = date(2027, 1, 15)
TRIAL_DAYS = 90
CAPITAL_RATE = Decimal("0.06")
APPROVE_SCORE = Decimal("80")
CONDITIONAL_SCORE = Decimal("65")
DIRECT_MARGIN_MIN = Decimal("0.08")
DIRECT_ACCOUNT_MAX = 60
DIRECT_DEDUCTION_MAX = Decimal("0.28")
DIRECT_BURDEN_MAX = Decimal("0.20")
CORE_REQUIRED = 6
CATEGORY_REQUIRED = 5
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: x if isinstance(x, Decimal) else Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def score2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def int_round(x): return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

CATEGORY_ORDER = ["尿裤", "纸品", "洗护", "喂养", "用品"]
CORE_IDS = {"S01", "S02", "S03", "S04", "S05", "S06"}

SKU_ROWS = [
 ("S01","棉朵云柔纸尿裤S码","尿裤","核心","79.00","51.00",36),
 ("S02","棉朵云柔纸尿裤M码","尿裤","核心","79.00","51.00",42),
 ("S03","棉朵云柔纸尿裤L码","尿裤","核心","82.00","53.00",38),
 ("S04","棉朵柔护婴儿湿巾80抽","纸品","核心","16.80","9.20",90),
 ("S05","棉朵温和洗发沐浴露","洗护","核心","39.90","22.50",28),
 ("S06","棉朵婴儿柔纸巾100抽","纸品","核心","12.90","7.40",85),
 ("S07","棉朵云柔拉拉裤L码","尿裤","战略","89.00","58.00",30),
 ("S08","棉朵云柔拉拉裤XL码","尿裤","战略","92.00","60.00",26),
 ("S09","棉朵婴儿润肤乳","洗护","战略","49.90","27.80",24),
 ("S10","棉朵奶瓶果蔬清洗剂","喂养","战略","29.90","16.50",22),
 ("S11","棉朵婴儿洗衣皂","洗护","标准","19.90","11.60",20),
 ("S12","棉朵婴儿护臀膏","洗护","标准","45.00","25.20",16),
 ("S13","棉朵婴儿棉签","用品","标准","9.90","5.60",18),
 ("S14","棉朵婴儿学饮杯","喂养","标准","59.00","34.50",12),
 ("S15","棉朵纱布口水巾3条装","用品","标准","35.00","20.50",15),
]
SKUS = {}
for sid, name, cat, priority, wholesale, cost, base_units in SKU_ROWS:
    SKUS[sid] = dict(id=sid, name=name, category=cat, priority=priority,
                     wholesale=D(wholesale), cost=D(cost), base_units=base_units,
                     core_flag=1 if sid in CORE_IDS else 0)

CHAIN_ROWS = [
 dict(id="C01", name="安贝佳华东连锁", region="华东", cities=["上海","苏州","杭州","南京"], stores=86, multiplier="1.18", account_days=45,
      deductions=["0.18","0.02","0.03","0.01"], fixed_fee="80000.00", store_fee="1200.00", barcode_fee="120.00", display_fee="60000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=4, overlap_control=3, logistics_fit=4,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S09","S10","S11","S12","S14","S15"]),
 dict(id="C02", name="北童汇母婴连锁", region="华北", cities=["北京","天津","石家庄"], stores=74, multiplier="1.08", account_days=60,
      deductions=["0.20","0.025","0.03","0.015"], fixed_fee="70000.00", store_fee="1100.00", barcode_fee="110.00", display_fee="52000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=5, overlap_control=5, logistics_fit=4,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S09","S10","S11","S12"]),
 dict(id="C03", name="南贝亲子连锁", region="华南", cities=["广州","深圳","佛山"], stores=68, multiplier="1.12", account_days=50,
      deductions=["0.19","0.02","0.04","0.01"], fixed_fee="65000.00", store_fee="1050.00", barcode_fee="105.00", display_fee="48000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=5, overlap_control=5, logistics_fit=4,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S09","S10","S13","S14"]),
 dict(id="C04", name="西蜀婴童连锁", region="西南", cities=["成都","重庆","昆明"], stores=61, multiplier="1.04", account_days=55,
      deductions=["0.185","0.03","0.035","0.01"], fixed_fee="58000.00", store_fee="1000.00", barcode_fee="100.00", display_fee="45000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=5, overlap_control=5, logistics_fit=3,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S09","S10","S15"]),
 dict(id="C05", name="中汉母婴连锁", region="华中", cities=["武汉","长沙","郑州"], stores=55, multiplier="0.98", account_days=60,
      deductions=["0.21","0.025","0.03","0.015"], fixed_fee="52000.00", store_fee="950.00", barcode_fee="95.00", display_fee="42000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=4, overlap_control=4, logistics_fit=3,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S09","S11","S14"]),
 dict(id="C06", name="浙里精品母婴连锁", region="华东", cities=["上海","杭州","宁波"], stores=42, multiplier="1.22", account_days=35,
      deductions=["0.17","0.015","0.025","0.01"], fixed_fee="45000.00", store_fee="900.00", barcode_fee="90.00", display_fee="35000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=3, overlap_control=2, logistics_fit=4,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S09","S10","S12","S13","S14"]),
 dict(id="C07", name="齐鲁亲子连锁", region="山东", cities=["济南","青岛","烟台"], stores=38, multiplier="1.00", account_days=65,
      deductions=["0.20","0.02","0.025","0.015"], fixed_fee="40000.00", store_fee="850.00", barcode_fee="85.00", display_fee="32000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=5, overlap_control=5, logistics_fit=3,
      selected=["S01","S02","S03","S04","S06","S07","S08","S10","S11"]),
 dict(id="C08", name="丝路母婴连锁", region="西北", cities=["西安","兰州","银川"], stores=34, multiplier="0.94", account_days=75,
      deductions=["0.205","0.03","0.025","0.015"], fixed_fee="34000.00", store_fee="800.00", barcode_fee="80.00", display_fee="28000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=6, overlap_control=5, logistics_fit=2,
      selected=["S01","S02","S03","S04","S05","S07","S09","S13"]),
 dict(id="C09", name="关东亲子连锁", region="东北", cities=["沈阳","大连","长春"], stores=29, multiplier="0.82", account_days=100,
      deductions=["0.23","0.03","0.04","0.02"], fixed_fee="30000.00", store_fee="750.00", barcode_fee="75.00", display_fee="24000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=5, overlap_control=5, logistics_fit=3,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S10","S12"]),
 dict(id="C10", name="豫州母婴连锁", region="华中", cities=["郑州","洛阳","开封"], stores=26, multiplier="0.90", account_days=70,
      deductions=["0.27","0.04","0.05","0.02"], fixed_fee="28000.00", store_fee="720.00", barcode_fee="70.00", display_fee="22000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=3, overlap_control=2, logistics_fit=3,
      selected=["S01","S02","S03","S04","S05","S06","S07","S11","S14"]),
 dict(id="C11", name="闽滨亲子连锁", region="福建", cities=["福州","厦门","泉州"], stores=22, multiplier="0.96", account_days=55,
      deductions=["0.20","0.02","0.03","0.01"], fixed_fee="26000.00", store_fee="700.00", barcode_fee="70.00", display_fee="20000.00",
      exclusive=True, compliance_ok=True, unlimited_returns=False, whitespace=5, overlap_control=5, logistics_fit=3,
      selected=["S01","S02","S03","S04","S05","S06","S07","S08","S09","S15"]),
 dict(id="C12", name="皖邻社区母婴连锁", region="华东", cities=["合肥","芜湖","南京"], stores=18, multiplier="0.78", account_days=80,
      deductions=["0.24","0.035","0.04","0.01"], fixed_fee="24000.00", store_fee="650.00", barcode_fee="65.00", display_fee="18000.00",
      exclusive=False, compliance_ok=True, unlimited_returns=False, whitespace=3, overlap_control=2, logistics_fit=2,
      selected=["S01","S02","S04","S06","S11","S13"]),
]

VETO_RULES = [
 ("H1", "账期硬上限", "账期>90天", "资金链路不可接受，直接驳回"),
 ("H2", "扣点硬上限", "综合扣点>35%", "扣点后经济性不可修复，直接驳回"),
 ("H3", "排他冲突", "要求区域或品类排他", "与既有渠道和组合协同冲突，直接驳回"),
 ("H4", "准入合规", "连锁资质或增值税发票链路不合规", "不得进入审批"),
 ("H5", "退货责任", "退货或质量责任无上限", "责任敞口不可接受"),
]
DECISION_ORDER = ["批准", "有条件批准", "驳回"]
ROUTE = {"批准":"标准审批通道", "有条件批准":"渠道委员会加签", "驳回":"终止/重谈归档"}
SLA = {"批准":10, "有条件批准":15, "驳回":20}
OWNER = {"批准":"渠道拓展经理", "有条件批准":"渠道战略分析师", "驳回":"商务拓展代表"}


def settlement_score(days):
    if days <= 30: return Decimal("20")
    if days <= 45: return Decimal("17")
    if days <= 60: return Decimal("14")
    if days <= 75: return Decimal("10")
    if days <= 90: return Decimal("5")
    return Decimal("0")


def fee_score(burden):
    if burden <= Decimal("0.10"): return Decimal("15")
    if burden <= Decimal("0.15"): return Decimal("12")
    if burden <= Decimal("0.20"): return Decimal("9")
    if burden <= Decimal("0.25"): return Decimal("6")
    if burden <= Decimal("0.30"): return Decimal("3")
    return Decimal("0")


CHAINS = {}
SELECTIONS = []
for raw in CHAIN_ROWS:
    ch = dict(raw)
    cid = ch["id"]
    ch["multiplier"] = D(ch["multiplier"])
    ch["deduction_components"] = [D(x) for x in ch["deductions"]]
    ch["comprehensive_deduction_rate"] = sum(ch["deduction_components"], Decimal("0"))
    for k in ("fixed_fee", "store_fee", "barcode_fee", "display_fee"):
        ch[k] = D(ch[k])
    selected = list(dict.fromkeys(ch["selected"]))
    ch["selected"] = selected
    ch["sku_count"] = len(selected)
    ch["core_count"] = sum(1 for s in selected if s in CORE_IDS)
    ch["category_count"] = len({SKUS[s]["category"] for s in selected})
    ch["missing_core"] = [s for s in sorted(CORE_IDS) if s not in selected]
    ch["missing_categories"] = [c for c in CATEGORY_ORDER if c not in {SKUS[s]["category"] for s in selected}]
    ch["sku_store_placements"] = ch["stores"] * ch["sku_count"]
    ch["core_store_placements"] = ch["stores"] * ch["core_count"]
    revenue = Decimal("0"); cost_total = Decimal("0"); units_total = 0
    for sid in selected:
        sku = SKUS[sid]
        adjusted_units = int_round(D(sku["base_units"]) * ch["multiplier"])
        total_units = adjusted_units * ch["stores"]
        row_revenue = money(D(ch["stores"]) * D(adjusted_units) * sku["wholesale"])
        row_cost = money(D(ch["stores"]) * D(adjusted_units) * sku["cost"])
        row_gross = money(row_revenue - row_cost)
        units_total += total_units
        revenue += row_revenue
        cost_total += row_cost
        SELECTIONS.append(dict(chain=cid, sku=sid, adjusted_units=adjusted_units, total_units=total_units,
                               revenue=row_revenue, cost=row_cost, gross=row_gross))
    ch["monthly_units"] = units_total
    ch["monthly_revenue"] = money(revenue)
    ch["monthly_cost"] = money(cost_total)
    ch["monthly_gross"] = money(ch["monthly_revenue"] - ch["monthly_cost"])
    ch["gross_margin_rate"] = ch["monthly_gross"] / ch["monthly_revenue"]
    ch["deduction_amount"] = money(ch["monthly_revenue"] * ch["comprehensive_deduction_rate"])
    ch["contribution_before_entry"] = money(ch["monthly_gross"] - ch["deduction_amount"])
    ch["entry_store_fee_total"] = D(ch["stores"]) * ch["store_fee"]
    ch["entry_barcode_fee_total"] = D(ch["stores"]) * D(ch["sku_count"]) * ch["barcode_fee"]
    ch["entry_fee_total"] = ch["fixed_fee"] + ch["entry_store_fee_total"] + ch["entry_barcode_fee_total"] + ch["display_fee"]
    ch["entry_monthly_amortization"] = money(ch["entry_fee_total"] / D(12))
    ch["working_capital_cost"] = money(ch["monthly_revenue"] * D(ch["account_days"]) / D(365) * CAPITAL_RATE)
    ch["risk_adjusted_contribution"] = money(ch["contribution_before_entry"] - ch["entry_monthly_amortization"] - ch["working_capital_cost"])
    ch["risk_margin"] = ch["risk_adjusted_contribution"] / ch["monthly_revenue"]
    ch["annual_before_entry"] = ch["contribution_before_entry"] * D(12)
    ch["entry_fee_burden"] = min(Decimal("1"), ch["entry_fee_total"] / ch["annual_before_entry"]) if ch["annual_before_entry"] > 0 else Decimal("1")
    ch["h1"] = 1 if ch["account_days"] > 90 else 0
    ch["h2"] = 1 if ch["comprehensive_deduction_rate"] > Decimal("0.35") else 0
    ch["h3"] = 1 if ch["exclusive"] else 0
    ch["h4"] = 0 if ch["compliance_ok"] else 1
    ch["h5"] = 1 if ch["unlimited_returns"] else 0
    ch["veto_hits"] = ch["h1"] + ch["h2"] + ch["h3"] + ch["h4"] + ch["h5"]
    ch["veto_hit_codes"] = [code for code, flag in zip(("H1","H2","H3","H4","H5"), (ch["h1"],ch["h2"],ch["h3"],ch["h4"],ch["h5"])) if flag]
    ch["econ_score"] = score2(max(Decimal("0"), min(ch["risk_margin"] / Decimal("0.12"), Decimal("1"))) * Decimal("30"))
    ch["settlement_score"] = settlement_score(ch["account_days"])
    ch["fee_score"] = fee_score(ch["entry_fee_burden"])
    ch["assortment_score"] = score2(D(ch["core_count"]) / D(6) * D(12) + D(ch["category_count"]) / D(5) * D(8))
    ch["synergy_score"] = D(ch["whitespace"] + ch["overlap_control"] + ch["logistics_fit"])
    ch["total_score"] = score2(ch["econ_score"] + ch["settlement_score"] + ch["fee_score"] + ch["assortment_score"] + ch["synergy_score"])
    clean_direct = (ch["total_score"] >= APPROVE_SCORE and ch["risk_margin"] >= DIRECT_MARGIN_MIN and
                    ch["account_days"] <= DIRECT_ACCOUNT_MAX and ch["comprehensive_deduction_rate"] <= DIRECT_DEDUCTION_MAX and
                    ch["entry_fee_burden"] <= DIRECT_BURDEN_MAX and ch["core_count"] == CORE_REQUIRED and ch["category_count"] == CATEGORY_REQUIRED)
    conditional_floor = ch["total_score"] >= CONDITIONAL_SCORE and ch["risk_adjusted_contribution"] > 0 and ch["core_count"] >= 4
    ch["direct_clean_flag"] = 1 if clean_direct else 0
    ch["conditional_floor_flag"] = 1 if conditional_floor else 0
    ch["candidate_decision"] = "批准" if clean_direct else "有条件批准" if conditional_floor else "驳回"
    ch["decision"] = "驳回" if ch["veto_hits"] > 0 else ch["candidate_decision"]
    ch["veto_override"] = 1 if ch["veto_hits"] > 0 and ch["candidate_decision"] != "驳回" else 0
    ch["route"] = ROUTE[ch["decision"]]
    ch["sla_days"] = SLA[ch["decision"]]
    ch["due_date"] = APPROVAL_DATE + timedelta(days=ch["sla_days"])
    ch["owner"] = OWNER[ch["decision"]]
    constraints = []
    if ch["decision"] == "有条件批准":
        if ch["account_days"] > DIRECT_ACCOUNT_MAX:
            constraints.append(f"账期由{ch['account_days']}天压至≤60天，未落实不得首批铺货")
        if ch["comprehensive_deduction_rate"] > DIRECT_DEDUCTION_MAX:
            constraints.append(f"综合扣点由{pct6(ch['comprehensive_deduction_rate'])}压至≤28.000000%")
        if ch["entry_fee_burden"] > Decimal("0.15"):
            constraints.append(f"进场费负担率{pct6(ch['entry_fee_burden'])}超过15%，首期现金支付不得超过总额50%")
        if ch["risk_margin"] < DIRECT_MARGIN_MIN:
            constraints.append(f"风险调整贡献率{pct6(ch['risk_margin'])}低于8%，连续两月未恢复至≥8%即暂停补货并复谈扣点")
        if ch["missing_core"]:
            constraints.append("补齐核心SKU：" + "、".join(ch["missing_core"]))
        if ch["missing_categories"]:
            constraints.append("补齐缺失类目：" + "、".join(ch["missing_categories"]))
        cap = int_round(D(ch["monthly_units"]) * Decimal("1.2"))
        constraints.append(f"90天试销，首批订单不得超过月预测120%（{cap}件）")
    ch["constraints"] = constraints
    ch["constraint_count"] = len(constraints)
    ch["first_order_cap"] = int_round(D(ch["monthly_units"]) * Decimal("1.2")) if ch["decision"] == "有条件批准" else 0
    if ch["veto_hits"]:
        ch["decision_reason"] = "硬否决命中：" + "、".join(ch["veto_hit_codes"])
    elif ch["decision"] == "批准":
        ch["decision_reason"] = "总分与账期、扣点、进场费、核心SKU、类目覆盖均达直批门槛"
    elif ch["decision"] == "有条件批准":
        ch["decision_reason"] = "达到有条件批准底线，但存在账期、费用、类目或核心SKU约束"
    else:
        ch["decision_reason"] = "无硬否决但总分、经济性或铺货组合低于准入底线"
    CHAINS[cid] = ch

CHAIN_LIST = [CHAINS[c["id"]] for c in CHAIN_ROWS]
CHAIN_IDS = [c["id"] for c in CHAIN_LIST]
DECISION_COUNT = Counter(c["decision"] for c in CHAIN_LIST)
IDS_BY_DECISION = {s: [c["id"] for c in CHAIN_LIST if c["decision"] == s] for s in DECISION_ORDER}
POSITIVE_IDS = IDS_BY_DECISION["批准"] + IDS_BY_DECISION["有条件批准"]
POSITIVE = [CHAINS[cid] for cid in POSITIVE_IDS]
REJECTED = [c for c in CHAIN_LIST if c["decision"] == "驳回"]

assert len(CHAIN_LIST) == 12 and len(SKUS) == 15 and len(SELECTIONS) == 125
assert IDS_BY_DECISION == {
    "批准":["C01","C03","C04","C06"],
    "有条件批准":["C02","C05","C07","C08"],
    "驳回":["C09","C10","C11","C12"],
}
assert [c["total_score"] for c in CHAIN_LIST] == [Decimal("90.00"),Decimal("79.71"),Decimal("84.10"),Decimal("82.55"),Decimal("70.33"),Decimal("91.00"),Decimal("72.15"),Decimal("66.01"),Decimal("36.74"),Decimal("36.40"),Decimal("80.23"),Decimal("27.95")]
assert [c["veto_hits"] for c in CHAIN_LIST] == [0,0,0,0,0,0,0,0,1,1,1,0]
assert CHAINS["C11"]["candidate_decision"] == "有条件批准" and CHAINS["C11"]["veto_override"] == 1
assert sum(c["constraint_count"] for c in CHAIN_LIST) == 16

POS = {}
POS["chain_count"] = len(POSITIVE)
POS["stores"] = sum(c["stores"] for c in POSITIVE)
POS["revenue"] = sum((c["monthly_revenue"] for c in POSITIVE), Decimal("0.00"))
POS["cost"] = sum((c["monthly_cost"] for c in POSITIVE), Decimal("0.00"))
POS["gross"] = sum((c["monthly_gross"] for c in POSITIVE), Decimal("0.00"))
POS["deduction"] = sum((c["deduction_amount"] for c in POSITIVE), Decimal("0.00"))
POS["before_entry"] = sum((c["contribution_before_entry"] for c in POSITIVE), Decimal("0.00"))
POS["entry_total"] = sum((c["entry_fee_total"] for c in POSITIVE), Decimal("0.00"))
POS["entry_amortization"] = sum((c["entry_monthly_amortization"] for c in POSITIVE), Decimal("0.00"))
POS["working_capital"] = sum((c["working_capital_cost"] for c in POSITIVE), Decimal("0.00"))
POS["net"] = sum((c["risk_adjusted_contribution"] for c in POSITIVE), Decimal("0.00"))
POS["units"] = sum(c["monthly_units"] for c in POSITIVE)
POS["placements"] = sum(c["sku_store_placements"] for c in POSITIVE)
POS["core_placements"] = sum(c["core_store_placements"] for c in POSITIVE)
POS["sku_chain_combinations"] = sum(c["sku_count"] for c in POSITIVE)
POS["margin"] = POS["net"] / POS["revenue"]
POS["entry_burden"] = POS["entry_total"] / (POS["before_entry"] * D(12))
assert (POS["chain_count"],POS["stores"],POS["placements"],POS["core_placements"],POS["sku_chain_combinations"],POS["units"]) == (8,458,5344,2676,90,219333)
assert (POS["revenue"],POS["cost"],POS["gross"],POS["deduction"],POS["before_entry"],POS["entry_total"],POS["entry_amortization"],POS["working_capital"],POS["net"]) == (
    Decimal("10210804.50"),Decimal("6341799.50"),Decimal("3869005.00"),Decimal("2611645.13"),Decimal("1257359.87"),Decimal("1804935.00"),Decimal("150411.26"),Decimal("88740.99"),Decimal("1018207.62"))

ALL_ENTRY = sum((c["entry_fee_total"] for c in CHAIN_LIST), Decimal("0.00"))
ALL_STORES = sum(c["stores"] for c in CHAIN_LIST)
ALL_PLACEMENTS = sum(c["sku_store_placements"] for c in CHAIN_LIST)
ALL_CORE_PLACEMENTS = sum(c["core_store_placements"] for c in CHAIN_LIST)
ALL_UNITS = sum(c["monthly_units"] for c in CHAIN_LIST)
assert (ALL_ENTRY,ALL_STORES,ALL_PLACEMENTS,ALL_CORE_PLACEMENTS) == (Decimal("2125055.00"),553,6196,3210)

CITY_ORDER = []
for c in POSITIVE:
    for city in c["cities"]:
        if city not in CITY_ORDER:
            CITY_ORDER.append(city)
CITY_COVERAGE = {}
for city in CITY_ORDER:
    positive_hits = [c["id"] for c in POSITIVE if city in c["cities"]]
    CITY_COVERAGE[city] = positive_hits
CITY_TOUCHPOINTS = sum(len(c["cities"]) for c in POSITIVE)
UNIQUE_CITIES = len({city for c in POSITIVE for city in c["cities"]})
OVERLAP_TOUCHPOINTS = CITY_TOUCHPOINTS - UNIQUE_CITIES
OVERLAP_CITIES = [city for city in CITY_ORDER if len(CITY_COVERAGE[city]) > 1]
OVERLAP_RATE = D(OVERLAP_TOUCHPOINTS) / D(CITY_TOUCHPOINTS)
overlap_pair_keys = []
for i, a in enumerate(POSITIVE):
    for b in POSITIVE[i+1:]:
        common = sorted(set(a["cities"]) & set(b["cities"]))
        if common:
            overlap_pair_keys.append((a["id"], b["id"], common))
assert (len(CITY_ORDER),CITY_TOUCHPOINTS,UNIQUE_CITIES,OVERLAP_TOUCHPOINTS,OVERLAP_CITIES,len(overlap_pair_keys)) == (23,25,23,2,["上海","杭州"],1)
assert overlap_pair_keys[0][0:2] == ("C01","C06")

POS_SKUS = sorted({sid for c in POSITIVE for sid in c["selected"]})
POS_CORE_SKUS = sorted({sid for sid in POS_SKUS if sid in CORE_IDS})
POS_CATEGORIES = [cat for cat in CATEGORY_ORDER if any(SKUS[s]["category"] == cat for s in POS_SKUS)]
assert (len(POS_SKUS),len(POS_CORE_SKUS),len(POS_CATEGORIES)) == (15,6,5)
VETO_TYPE_HITS = {code:sum(c[code.lower()] for c in CHAIN_LIST) for code, _n, _r, _x in VETO_RULES}
VETO_HIT_TOTAL = sum(c["veto_hits"] for c in CHAIN_LIST)
VETO_AFFECTED = sum(1 for c in CHAIN_LIST if c["veto_hits"] > 0)
assert VETO_TYPE_HITS == {"H1":1,"H2":1,"H3":1,"H4":0,"H5":0}
assert (VETO_HIT_TOTAL,VETO_AFFECTED) == (3,3)
CONSTRAINT_TOTAL = sum(c["constraint_count"] for c in CHAIN_LIST)
SCORES = [float(c["total_score"]) for c in CHAIN_LIST]
SCORE_MEAN = sum(SCORES) / len(SCORES)
SCORE_STDEV = (sum((x - SCORE_MEAN) ** 2 for x in SCORES) / (len(SCORES) - 1)) ** 0.5

CLOSURE_DIFFS = {
 "decision_count": sum(DECISION_COUNT.values()) - len(CHAIN_LIST),
 "selection_split": POS["sku_chain_combinations"] + sum(c["sku_count"] for c in REJECTED) - len(SELECTIONS),
 "city_overlap": CITY_TOUCHPOINTS - UNIQUE_CITIES - OVERLAP_TOUCHPOINTS,
 "positive_store_sum": POS["stores"] + sum(c["stores"] for c in REJECTED) - ALL_STORES,
 "placement_sum": POS["placements"] + sum(c["sku_store_placements"] for c in REJECTED) - ALL_PLACEMENTS,
 "core_placement_sum": POS["core_placements"] + sum(c["core_store_placements"] for c in REJECTED) - ALL_CORE_PLACEMENTS,
 "money_gross": float(POS["revenue"] - POS["cost"] - POS["gross"]),
 "money_before_entry": float(POS["gross"] - POS["deduction"] - POS["before_entry"]),
 "money_contribution": float(POS["before_entry"] - POS["entry_amortization"] - POS["working_capital"] - POS["net"]),
 "entry_bridge": float(sum((c["fixed_fee"] + c["entry_store_fee_total"] + c["entry_barcode_fee_total"] + c["display_fee"] - c["entry_fee_total"] for c in CHAIN_LIST), Decimal("0.00"))),
 "constraint_count": CONSTRAINT_TOTAL - 16,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, DATEFMT = '0.00', '0.000000%', '#,##0', 'yyyy-mm-dd'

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
    ws = wb.create_sheet(name)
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
sheet_table(wb,"审批任务书",f"{ENTITY} · KA线下连锁渠道合作审批任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（品牌：{ENTITY}）"],["审批批次","2027年春季KA线下连锁进场批次"],["审批委员会日期","2026-12-15"],["目标进场日","2027-01-15"],
 ["候选对象","12家区域KA线下连锁，553家门店"],["输出","KA线下连锁渠道合作审批报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"评分与路由规则",f"{ENTITY} · 审批评分、分档与路由",["规则项","口径","分值/门槛"],[
 ["经济贡献","风险调整贡献率=（扣点后贡献-进场费月摊销-资金成本）/月度出货额；按12%满分线性折算",30],
 ["结算风险","账期≤30/45/60/75/90天分别20/17/14/10/5分，>90天0分且触发H1",20],
 ["进场费负担","进场费/年扣点后贡献≤10%/15%/20%/25%/30%分别15/12/9/6/3分，更高为0分",15],
 ["铺货组合","核心SKU覆盖6支满分12分，五类目覆盖满分8分",20],
 ["组合协同","空白市场0-6分+重叠控制0-5分+物流适配0-4分",15],
 ["批准","无硬否决，总分≥80，且账期≤60天、综合扣点≤28%、负担率≤20%、核心SKU=6、类目=5、贡献率≥8%","标准审批通道"],
 ["有条件批准","无硬否决，总分≥65、风险调整贡献>0、核心SKU≥4；未达直批清洁门槛","渠道委员会加签"],
 ["驳回","硬否决命中，或未达有条件批准底线","终止/重谈归档"]],[20,92,18])
sheet_table(wb,"硬否决与约束库",f"{ENTITY} · 硬性否决与有条件批准约束",["编码/类型","规则","处理口径"],[
 [code,name+"："+rule,action] for code,name,rule,action in VETO_RULES
]+[
 ["R1","账期>60天","压至≤60天；未落实不得首批铺货"],
 ["R2","进场费负担率>15%","首期现金支付不得超过总额50%"],
 ["R3","贡献率<8%","90天试销并逐月复盘"],
 ["R4","核心SKU或类目缺口","进场前补齐指定SKU/类目"],
 ["R5","试销订单","首批订单不得超过月预测120%"]],[18,72,72])
wb.save(os.path.join(ATT,"附件01_KA渠道审批任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"连锁商务条件",f"{ENTITY} · 12家候选KA线下连锁商务条件",["连锁ID","连锁名称","区域","城市","门店数","需求系数","账期天数","基础扣点","物流扣点","促销扣点","返利扣点","排他要求","准入合规","退货责任无上限","固定进场费","单店开户费","条码费/SKU/店","陈列费","空白市场分","重叠控制分","物流适配分"],
 [[c["id"],c["name"],c["region"],"、".join(c["cities"]),c["stores"],float(c["multiplier"]),c["account_days"],float(c["deduction_components"][0]),float(c["deduction_components"][1]),float(c["deduction_components"][2]),float(c["deduction_components"][3]),"是" if c["exclusive"] else "否","是" if c["compliance_ok"] else "否","是" if c["unlimited_returns"] else "否",float(c["fixed_fee"]),float(c["store_fee"]),float(c["barcode_fee"]),float(c["display_fee"]),c["whitespace"],c["overlap_control"],c["logistics_fit"]] for c in CHAIN_LIST],
 [12,22,10,34,10,10,10,10,10,10,10,10,10,14,14,14,16,14,12,12,12],
 {5:INT,7:INT,8:PCT6,9:PCT6,10:PCT6,11:PCT6,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:INT,20:INT,21:INT},
 ["扣点四项相加为综合扣点；金额单位均为人民币元；需求系数用于把SKU基准销量调整为单店月销量。"])
sheet_table(wb,"费用测算口径",f"{ENTITY} · 进场费与资金成本口径",["项目","公式/口径","审批含义"],[
 ["固定进场费","连锁级一次性费用","计入首年进场费"],
 ["门店开户费","门店数×单店开户费","计入首年进场费"],
 ["条码费","门店数×铺货SKU种数×条码费/SKU/店","计入首年进场费"],
 ["陈列费","连锁级首年陈列/端架费用","计入首年进场费"],
 ["月度摊销","首年进场费/12","从月度扣点后贡献中扣除"],
 ["资金成本","月度出货额×账期天数/365×6%","反映账期占用"],
 ["进场费负担率","首年进场费/(月度扣点后贡献×12)，扣点后贡献≤0时按100%处理","费用可承受性"]],[20,72,62])
wb.save(os.path.join(ATT,"附件02_候选KA连锁商务条件.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU主数据",f"{ENTITY} · 15支SKU主数据",["SKU ID","SKU名称","类目","优先级","出货价","成本价","基准件/店/月","核心标记"],
 [[s["id"],s["name"],s["category"],s["priority"],float(s["wholesale"]),float(s["cost"]),s["base_units"],s["core_flag"]] for s in SKUS.values()],
 [12,28,12,12,12,12,16,12],{5:NUM2,6:NUM2,7:INT,8:INT},
 ["核心SKU为S01~S06；五类目为尿裤、纸品、洗护、喂养、用品。"])
matrix_rows=[]
for sku in SKU_ROWS:
    sid=sku[0]
    matrix_rows.append([sid,sku[1],sku[2],sku[3]]+[1 if sid in c["selected"] else 0 for c in CHAIN_LIST])
sheet_table(wb,"连锁铺货矩阵",f"{ENTITY} · 连锁×SKU铺货组合矩阵",["SKU ID","SKU名称","类目","优先级"]+CHAIN_IDS,
 matrix_rows,[12,28,12,12]+[10]*12,{j:INT for j in range(5,17)},
 ["1表示该连锁拟铺货；0表示不铺货。矩阵共125个连锁-SKU组合。"])
sheet_table(wb,"组合口径",f"{ENTITY} · 铺货组合判定口径",["项目","口径"],[
 ["SKU种数","连锁已选SKU去重计数"],["核心SKU种数","S01~S06中已选数量"],["类目覆盖数","尿裤/纸品/洗护/喂养/用品五类中已覆盖数量"],["SKU-门店铺位","门店数×SKU种数"],["核心SKU-门店铺位","门店数×核心SKU种数"],["首批上限","有条件批准连锁按月预测销量的120%控制"]],[22,100])
wb.save(os.path.join(ATT,"附件03_SKU主数据与铺货组合.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
forecast_rows=[]
for row in SELECTIONS:
    c=CHAINS[row["chain"]]; s=SKUS[row["sku"]]
    forecast_rows.append([row["chain"],c["name"],row["sku"],s["name"],s["category"],c["stores"],float(c["multiplier"]),s["base_units"],row["adjusted_units"],row["total_units"],float(s["wholesale"]),float(s["cost"]),float(row["revenue"]),float(row["cost"]),float(row["gross"])])
sheet_table(wb,"SKU月度预测",f"{ENTITY} · 连锁×SKU月度销售预测",["连锁ID","连锁名称","SKU ID","SKU名称","类目","门店数","需求系数","基准件/店/月","调整件/店/月","月销量件数","出货价","成本价","月度出货额","月度成本","毛利额"],
 forecast_rows,[12,22,12,28,12,10,10,16,16,14,12,12,16,16,16],
 {6:INT,7:'0.00',8:INT,9:INT,10:INT,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2},
 ["调整后件/店/月=ROUND(基准件×需求系数,0)，正数按ROUND_HALF_UP；再乘门店数、出货价和成本价。"])
sheet_table(wb,"连锁费用汇总",f"{ENTITY} · 连锁费用与账期汇总",["连锁ID","固定进场费","门店开户费合计","条码费合计","陈列费","进场费合计","月度摊销","账期天数","月度资金成本"],
 [[c["id"],float(c["fixed_fee"]),float(c["entry_store_fee_total"]),float(c["entry_barcode_fee_total"]),float(c["display_fee"]),float(c["entry_fee_total"]),float(c["entry_monthly_amortization"]),c["account_days"],float(c["working_capital_cost"])] for c in CHAIN_LIST],
 [12,16,18,16,14,16,14,12,16],{2:NUM2,3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:INT,9:NUM2})
wb.save(os.path.join(ATT,"附件04_销售预测与费用测算底稿.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"否决证据",f"{ENTITY} · 硬性否决证据台账",["连锁ID","账期天数","综合扣点","排他要求","准入合规","退货责任无上限","H1账期","H2扣点","H3排他","H4合规","H5退货","证据摘要"],
 [[c["id"],c["account_days"],float(c["comprehensive_deduction_rate"]),"是" if c["exclusive"] else "否","是" if c["compliance_ok"] else "否","是" if c["unlimited_returns"] else "否",c["h1"],c["h2"],c["h3"],c["h4"],c["h5"],
   ("账期100天超过90天硬上限" if c["id"]=="C09" else "综合扣点38%超过35%硬上限" if c["id"]=="C10" else "要求福建区域纸尿裤类目排他" if c["id"]=="C11" else "未命中硬否决")] for c in CHAIN_LIST],
 [12,12,14,12,12,16,10,10,10,10,10,64],{2:INT,3:PCT6,7:INT,8:INT,9:INT,10:INT,11:INT},
 ["H1~H5任一命中均直接驳回；C11虽然经济性达到有条件批准底线，但排他要求覆盖该候选结论。"])
sheet_table(wb,"路由矩阵",f"{ENTITY} · 审批分档路由矩阵",["结论","适用条件","路由","SLA天数","主责岗位"],[
 ["批准","无硬否决且全部清洁直批门槛通过","标准审批通道",10,"渠道拓展经理"],
 ["有条件批准","无硬否决，总分≥65且贡献>0、核心SKU≥4","渠道委员会加签",15,"渠道战略分析师"],
 ["驳回","硬否决命中或低于有条件底线","终止/重谈归档",20,"商务拓展代表"]],[16,76,22,12,20],{4:INT})
city_rows=[]
for city in CITY_ORDER:
    city_rows.append([city]+[1 if city in c["cities"] else 0 for c in CHAIN_LIST]+["、".join(CITY_COVERAGE[city]) if CITY_COVERAGE[city] else ""])
sheet_table(wb,"城市覆盖矩阵",f"{ENTITY} · 城市覆盖与组合重叠矩阵",["城市"]+CHAIN_IDS+["正向组合覆盖连锁"],
 city_rows,[14]+[10]*12+[34],{j:INT for j in range(2,14)},
 ["正向组合为批准+有条件批准。上海、杭州同时被C01与C06覆盖，形成2个城市重叠触点。"])
sheet_table(wb,"协同分析口径",f"{ENTITY} · 渠道组合协同分析口径",["项目","口径"],[
 ["正向组合","批准与有条件批准连锁合计"],["城市触点","正向连锁城市覆盖次数加总"],["唯一城市","正向组合城市去重"],["重叠触点","城市触点-唯一城市"],["重叠率","重叠触点/城市触点"],["SKU组合","正向连锁SKU去重覆盖、SKU-门店铺位和核心铺位"],["协同判读","重叠率≤10%为可接受，但重叠城市须统一价格和促销节奏"]],[22,100])
wb.save(os.path.join(ATT,"附件05_否决证据与审批路由矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="审批结论总览"
ws.cell(1,1,f"{ENTITY} · KA线下连锁渠道合作审批报告").font=TF; ws.merge_cells("A1:F1")
constants=[
 (3,"审批委员会日期",APPROVAL_DATE,DATEFMT),(4,"目标进场日",TARGET_LAUNCH,DATEFMT),(5,"试销天数",TRIAL_DAYS,INT),
 (6,"直批总分门槛",float(APPROVE_SCORE),NUM2),(7,"年资金成本率",float(CAPITAL_RATE),PCT6),(8,"有条件总分门槛",float(CONDITIONAL_SCORE),NUM2),
 (9,"直批贡献率门槛",float(DIRECT_MARGIN_MIN),PCT6),(10,"直批账期上限",DIRECT_ACCOUNT_MAX,INT),(11,"直批综合扣点上限",float(DIRECT_DEDUCTION_MAX),PCT6),
 (12,"直批进场费负担上限",float(DIRECT_BURDEN_MAX),PCT6),(13,"核心SKU要求",CORE_REQUIRED,INT),(14,"类目覆盖要求",CATEGORY_REQUIRED,INT),
]
for row,label,val,fmt in constants:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,15,1,"试销截止日",bold=True); put(ws,15,2,("=B4+B5-1",float(to_excel(TARGET_LAUNCH+timedelta(days=TRIAL_DAYS-1)))),fmt=DATEFMT)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,18,j,h,bold=True,fill=HDR)
overview_rows=[
 ("候选连锁数",("=COUNTA('评分与决策'!A4:A15)",12),"12家区域KA线下连锁"),
 ("批准",('=COUNTIF(\'评分与决策\'!O4:O15,"批准")',DECISION_COUNT["批准"]),"标准审批通道"),
 ("有条件批准",('=COUNTIF(\'评分与决策\'!O4:O15,"有条件批准")',DECISION_COUNT["有条件批准"]),"渠道委员会加签"),
 ("驳回",('=COUNTIF(\'评分与决策\'!O4:O15,"驳回")',DECISION_COUNT["驳回"]),"硬否决或低于底线"),
 ("决策合计",("=SUM(B20:B22)",12),"批准+有条件+驳回"),
 ("硬否决命中次数",("=SUM('硬性否决核查'!M4:M15)",VETO_HIT_TOTAL),"H1/H2/H3合计3次"),
 ("硬否决影响连锁",("=SUM('硬性否决核查'!O4:O15)",VETO_AFFECTED),"C09/C10/C11"),
 ("正向组合连锁数",("=SUM('审批路由与约束'!F4:F15)",POS["chain_count"]),"批准+有条件批准"),
 ("覆盖门店数",("='渠道组合协同'!B5",POS["stores"]),"正向组合门店"),
 ("月度出货额",("='渠道组合协同'!B8",float(POS["revenue"])),"正向组合预测"),
 ("风险调整贡献",("='渠道组合协同'!B9",float(POS["net"])),"扣点、进场费摊销、资金成本后"),
 ("风险调整贡献率",("=B29/B28",float(POS["margin"])),"贡献/出货额"),
 ("正向进场费合计",("=SUMIF('审批路由与约束'!F4:F15,1,'商务条件测算'!U4:U15)",float(POS["entry_total"])),"首年进场费"),
 ("条件约束总数",("=SUM('审批路由与约束'!G4:G15)",CONSTRAINT_TOTAL),"4家有条件批准合计16条"),
 ("SKU-门店铺位",("='渠道组合协同'!B6",POS["placements"]),"正向组合"),
 ("核心SKU-门店铺位",("='渠道组合协同'!B7",POS["core_placements"]),"正向组合"),
 ("唯一覆盖城市",("='渠道组合协同'!B12",UNIQUE_CITIES),"23城"),
 ("城市重叠率",("='渠道组合协同'!B14",float(OVERLAP_RATE)),"上海/杭州为重叠触点"),
 ("覆盖SKU数",("='渠道组合协同'!B15",len(POS_SKUS)),"15/15"),
 ("覆盖核心SKU数",("='渠道组合协同'!B16",len(POS_CORE_SKUS)),"6/6"),
 ("覆盖类目数",("='渠道组合协同'!B17",len(POS_CATEGORIES)),"5/5"),
 ("全部候选进场费",("=SUM('商务条件测算'!U4:U15)",float(ALL_ENTRY)),"12家合计"),
]
for i,(label,formula_val,note) in enumerate(overview_rows,19):
    put(ws,i,1,label); put(ws,i,2,formula_val,fmt=PCT6 if label in ("风险调整贡献率","城市重叠率") else NUM2 if "额" in label or "贡献" in label or "进场费" in label else INT); put(ws,i,3,note)
autowidth(ws,[28,32,58]); wrap_all(ws,1)

# SKU detail sheet
ws=wb.create_sheet("SKU铺货组合")
sh=["连锁ID","SKU ID","SKU名称","类目","优先级","门店数","需求系数","基准件/店/月","调整件/店/月","月度出货额","月度成本","月销量件数","核心标记","毛利额"]
ws.cell(1,1,f"{ENTITY} · 连锁×SKU铺货组合与月度预测").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP_CHAIN="'核验说明'!$A$17:$Y$28"
SNAP_SKU="'核验说明'!$A$33:$H$47"
SEL_START=4; SEL_END=SEL_START+len(SELECTIONS)-1
for idx,rowdata in enumerate(SELECTIONS):
    row=SEL_START+idx; ch=CHAINS[rowdata["chain"]]; sku=SKUS[rowdata["sku"]]
    vals=[rowdata["chain"],rowdata["sku"],
      (f'=IFERROR(VLOOKUP(B{row},{SNAP_SKU},2,FALSE),"")',sku["name"]),
      (f'=IFERROR(VLOOKUP(B{row},{SNAP_SKU},3,FALSE),"")',sku["category"]),
      (f'=IFERROR(VLOOKUP(B{row},{SNAP_SKU},4,FALSE),"")',sku["priority"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},5,FALSE),0)',ch["stores"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},6,FALSE),0)',float(ch["multiplier"])),
      (f'=IFERROR(VLOOKUP(B{row},{SNAP_SKU},7,FALSE),0)',sku["base_units"]),
      (f'=ROUND(G{row}*H{row},0)',rowdata["adjusted_units"]),
      (f'=ROUND(F{row}*I{row}*VLOOKUP(B{row},{SNAP_SKU},5,FALSE),2)',float(rowdata["revenue"])),
      (f'=ROUND(F{row}*I{row}*VLOOKUP(B{row},{SNAP_SKU},6,FALSE),2)',float(rowdata["cost"])),
      (f'=F{row}*I{row}',rowdata["total_units"]),
      (f'=IFERROR(VLOOKUP(B{row},{SNAP_SKU},8,FALSE),0)',sku["core_flag"]),
      (f'=ROUND(J{row}-K{row},2)',float(rowdata["gross"]))]
    fmts={6:INT,7:'0.00',8:INT,9:INT,10:NUM2,11:NUM2,12:INT,13:INT,14:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
SUM_TITLE=130; SUM_HDR=131; SUM_START=132; SUM_END=SUM_START+len(CHAIN_LIST)-1; SUM_TOTAL=SUM_END+1
ws.cell(SUM_TITLE,1,"按连锁汇总").font=TF; ws.merge_cells(start_row=SUM_TITLE,start_column=1,end_row=SUM_TITLE,end_column=10)
sum_headers=["连锁ID","SKU种数","核心SKU种数","门店数","SKU-门店铺位","核心SKU-门店铺位","月度销量件数","月度出货额","月度成本","毛利额"]
for j,h in enumerate(sum_headers,1): put(ws,SUM_HDR,j,h,bold=True,fill=HDR)
for idx,c in enumerate(CHAIN_LIST):
    row=SUM_START+idx
    vals=[c["id"],
      (f'=COUNTIF($A${SEL_START}:$A${SEL_END},A{row})',c["sku_count"]),
      (f'=COUNTIFS($A${SEL_START}:$A${SEL_END},A{row},$M${SEL_START}:$M${SEL_END},1)',c["core_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},5,FALSE),0)',c["stores"]),
      (f'=B{row}*D{row}',c["sku_store_placements"]),
      (f'=C{row}*D{row}',c["core_store_placements"]),
      (f'=SUMIF($A${SEL_START}:$A${SEL_END},A{row},$L${SEL_START}:$L${SEL_END})',c["monthly_units"]),
      (f'=SUMIF($A${SEL_START}:$A${SEL_END},A{row},$J${SEL_START}:$J${SEL_END})',float(c["monthly_revenue"])),
      (f'=SUMIF($A${SEL_START}:$A${SEL_END},A{row},$K${SEL_START}:$K${SEL_END})',float(c["monthly_cost"])),
      (f'=ROUND(H{row}-I{row},2)',float(c["monthly_gross"]))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (8,9,10) else INT if j>1 else None)
put(ws,SUM_TOTAL,1,"合计",bold=True)
all_revenue=sum((c["monthly_revenue"] for c in CHAIN_LIST),Decimal("0.00")); all_cost=sum((c["monthly_cost"] for c in CHAIN_LIST),Decimal("0.00")); all_gross=money(all_revenue-all_cost)
for col,val in [(2,len(SELECTIONS)),(3,sum(c["core_count"] for c in CHAIN_LIST)),(4,ALL_STORES),(5,ALL_PLACEMENTS),(6,ALL_CORE_PLACEMENTS),(7,ALL_UNITS),(8,float(all_revenue)),(9,float(all_cost)),(10,float(all_gross))]:
    L=get_column_letter(col); put(ws,SUM_TOTAL,col,(f'=SUM({L}{SUM_START}:{L}{SUM_END})',val),fmt=NUM2 if col in (8,9,10) else INT,bold=True)
autowidth(ws,[12,12,28,12,12,10,10,16,16,16,16,14,10,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Commercial economics sheet
ws=wb.create_sheet("商务条件测算")
bh=["连锁ID","连锁名称","区域","门店数","账期天数","基础扣点","物流扣点","促销扣点","返利扣点","综合扣点","月度出货额","月度成本","毛利额","毛利率","扣点金额","扣点后贡献","固定进场费","门店开户费","条码费","陈列费","进场费合计","月度摊销","资金成本","风险调整贡献","风险调整贡献率","年扣点后贡献","进场费负担率","SKU种数","核心SKU种数","类目覆盖数","SKU-门店铺位","核心SKU-门店铺位","月度销量件数"]
ws.cell(1,1,f"{ENTITY} · 商务条件、进场费与账期经济测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
SUMMARY_RANGE=f"'SKU铺货组合'!$A${SUM_START}:$J${SUM_END}"
for idx,c in enumerate(CHAIN_LIST):
    row=4+idx
    vals=[c["id"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},2,FALSE),"")',c["name"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},3,FALSE),"")',c["region"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},5,FALSE),0)',c["stores"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},7,FALSE),0)',c["account_days"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},8,FALSE),0)',float(c["deduction_components"][0])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},9,FALSE),0)',float(c["deduction_components"][1])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},10,FALSE),0)',float(c["deduction_components"][2])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},11,FALSE),0)',float(c["deduction_components"][3])),
      (f'=SUM(F{row}:I{row})',float(c["comprehensive_deduction_rate"])),
      (f'=IFERROR(VLOOKUP(A{row},{SUMMARY_RANGE},8,FALSE),0)',float(c["monthly_revenue"])),
      (f'=IFERROR(VLOOKUP(A{row},{SUMMARY_RANGE},9,FALSE),0)',float(c["monthly_cost"])),
      (f'=ROUND(K{row}-L{row},2)',float(c["monthly_gross"])),
      (f'=M{row}/K{row}',float(c["gross_margin_rate"])),
      (f'=ROUND(K{row}*J{row},2)',float(c["deduction_amount"])),
      (f'=ROUND(M{row}-O{row},2)',float(c["contribution_before_entry"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},15,FALSE),0)',float(c["fixed_fee"])),
      (f'=D{row}*VLOOKUP(A{row},{SNAP_CHAIN},16,FALSE)',float(c["entry_store_fee_total"])),
      (f'=D{row}*VLOOKUP(A{row},{SNAP_CHAIN},22,FALSE)*VLOOKUP(A{row},{SNAP_CHAIN},17,FALSE)',float(c["entry_barcode_fee_total"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},18,FALSE),0)',float(c["display_fee"])),
      (f'=SUM(Q{row}:T{row})',float(c["entry_fee_total"])),
      (f'=ROUND(U{row}/12,2)',float(c["entry_monthly_amortization"])),
      (f'=ROUND(K{row}*E{row}/365*\'审批结论总览\'!$B$7,2)',float(c["working_capital_cost"])),
      (f'=ROUND(P{row}-V{row}-W{row},2)',float(c["risk_adjusted_contribution"])),
      (f'=X{row}/K{row}',float(c["risk_margin"])),
      (f'=P{row}*12',float(c["annual_before_entry"])),
      (f'=IF(Z{row}>0,MIN(1,U{row}/Z{row}),1)',float(c["entry_fee_burden"])),
      (f'=IFERROR(VLOOKUP(A{row},{SUMMARY_RANGE},2,FALSE),0)',c["sku_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SUMMARY_RANGE},3,FALSE),0)',c["core_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},24,FALSE),0)',c["category_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SUMMARY_RANGE},5,FALSE),0)',c["sku_store_placements"]),
      (f'=IFERROR(VLOOKUP(A{row},{SUMMARY_RANGE},6,FALSE),0)',c["core_store_placements"]),
      (f'=IFERROR(VLOOKUP(A{row},{SUMMARY_RANGE},7,FALSE),0)',c["monthly_units"])]
    fmts={4:INT,5:INT,6:PCT6,7:PCT6,8:PCT6,9:PCT6,10:PCT6,11:NUM2,12:NUM2,13:NUM2,14:PCT6,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:NUM2,20:NUM2,21:NUM2,22:NUM2,23:NUM2,24:NUM2,25:PCT6,26:NUM2,27:PCT6,28:INT,29:INT,30:INT,31:INT,32:INT,33:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,17,1,"合计",bold=True)
total_expected={4:ALL_STORES,11:float(all_revenue),12:float(all_cost),13:float(all_gross),15:float(sum((c["deduction_amount"] for c in CHAIN_LIST),Decimal("0.00"))),16:float(sum((c["contribution_before_entry"] for c in CHAIN_LIST),Decimal("0.00"))),17:float(sum((c["fixed_fee"] for c in CHAIN_LIST),Decimal("0.00"))),18:float(sum((c["entry_store_fee_total"] for c in CHAIN_LIST),Decimal("0.00"))),19:float(sum((c["entry_barcode_fee_total"] for c in CHAIN_LIST),Decimal("0.00"))),20:float(sum((c["display_fee"] for c in CHAIN_LIST),Decimal("0.00"))),21:float(ALL_ENTRY),22:float(sum((c["entry_monthly_amortization"] for c in CHAIN_LIST),Decimal("0.00"))),23:float(sum((c["working_capital_cost"] for c in CHAIN_LIST),Decimal("0.00"))),24:float(sum((c["risk_adjusted_contribution"] for c in CHAIN_LIST),Decimal("0.00"))),26:float(sum((c["annual_before_entry"] for c in CHAIN_LIST),Decimal("0.00"))),31:ALL_PLACEMENTS,32:ALL_CORE_PLACEMENTS,33:ALL_UNITS}
for col,val in total_expected.items():
    L=get_column_letter(col); put(ws,17,col,(f'=SUM({L}4:{L}15)',val),fmt=NUM2 if col in (11,12,13,15,16,17,18,19,20,21,22,23,24,26) else INT,bold=True)
put(ws,17,14,("=M17/K17",float(all_gross/all_revenue)),fmt=PCT6,bold=True)
all_net=sum((c["risk_adjusted_contribution"] for c in CHAIN_LIST),Decimal("0.00"))
put(ws,17,25,("=X17/K17",float(all_net/all_revenue)),fmt=PCT6,bold=True)
put(ws,17,27,("=IF(Z17>0,MIN(1,U17/Z17),1)",float(min(Decimal("1"),ALL_ENTRY/sum((c["annual_before_entry"] for c in CHAIN_LIST),Decimal("0.00"))))),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,20,j,h,bold=True,fill=HDR)
checks=[
 ("出货额闭合","=K17",float(all_revenue),f"='SKU铺货组合'!H{SUM_TOTAL}",float(all_revenue),"连锁汇总=SKU明细汇总"),
 ("成本闭合","=L17",float(all_cost),f"='SKU铺货组合'!I{SUM_TOTAL}",float(all_cost),"连锁汇总=SKU明细汇总"),
 ("进场费桥接","=Q17+R17+S17+T17",float(ALL_ENTRY),"=U17",float(ALL_ENTRY),"固定+开户+条码+陈列=合计"),
 ("贡献桥接","=P17-V17-W17",float(all_net),"=X17",float(all_net),"扣点后贡献-摊销-资金成本=风险调整贡献"),
 ("明细行数",f"=COUNTA('SKU铺货组合'!A{SEL_START}:A{SEL_END})",125,"=125",125,"连锁×SKU组合行数"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(checks,21):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,22,10,10,10]+[11]*5+[16]*13+[14,16,12,12,12,16,16,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Hard veto sheet
ws=wb.create_sheet("硬性否决核查")
eh=["连锁ID","连锁名称","账期天数","综合扣点","排他要求","准入合规","退货责任无上限","H1账期","H2扣点","H3排他","H4合规","H5退货","否决命中数","否决状态","受影响标记","证据摘要"]
ws.cell(1,1,f"{ENTITY} · 硬性否决逐项核查").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,c in enumerate(CHAIN_LIST):
    row=4+idx
    evidence="账期100天超过90天硬上限" if c["id"]=="C09" else "综合扣点38%超过35%硬上限" if c["id"]=="C10" else "要求福建区域纸尿裤类目排他" if c["id"]=="C11" else "未命中硬否决"
    vals=[c["id"],(f"='商务条件测算'!B{row}",c["name"]),(f"='商务条件测算'!E{row}",c["account_days"]),(f"='商务条件测算'!J{row}",float(c["comprehensive_deduction_rate"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},12,FALSE),0)',1 if c["exclusive"] else 0),(f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},13,FALSE),0)',1 if c["compliance_ok"] else 0),(f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},14,FALSE),0)',1 if c["unlimited_returns"] else 0),
      (f'=IF(C{row}>90,1,0)',c["h1"]),(f'=IF(D{row}>0.35,1,0)',c["h2"]),(f'=IF(E{row}=1,1,0)',c["h3"]),(f'=IF(F{row}=0,1,0)',c["h4"]),(f'=IF(G{row}=1,1,0)',c["h5"]),
      (f'=SUM(H{row}:L{row})',c["veto_hits"]),(f'=IF(M{row}>0,"命中否决","未命中")',"命中否决" if c["veto_hits"] else "未命中"),(f'=IF(M{row}>0,1,0)',1 if c["veto_hits"] else 0),evidence]
    fmts={3:INT,4:PCT6,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,15:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,18,1,"否决类型汇总",bold=True); ws.merge_cells("A18:F18")
for j,h in enumerate(["编码","规则","命中次数","受影响连锁数","受影响占比","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
veto_cols={"H1":"H","H2":"I","H3":"J","H4":"K","H5":"L"}
for row,(code,name,rule,action) in enumerate(VETO_RULES,20):
    col=veto_cols[code]; hit=VETO_TYPE_HITS[code]
    vals=[code,name+"："+rule,(f'=SUM({col}4:{col}15)',hit),(f'=COUNTIF({col}4:{col}15,1)',hit),(f'=D{row}/12',hit/12),action]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,25,1,"合计",bold=True); put(ws,25,3,("=SUM(C20:C24)",VETO_HIT_TOTAL),fmt=INT,bold=True); put(ws,25,4,("=SUM(O4:O15)",VETO_AFFECTED),fmt=INT,bold=True); put(ws,25,5,("=D25/12",VETO_AFFECTED/12),fmt=PCT6,bold=True)
autowidth(ws,[12,22,12,14,12,12,16,10,10,10,10,10,12,14,12,68]); wrap_all(ws,1); ws.freeze_panes="A4"

# Scoring and decision sheet
ws=wb.create_sheet("评分与决策")
dh=["连锁ID","连锁名称","经济贡献分","结算风险分","进场费负担分","铺货组合分","空白市场分","重叠控制分","物流适配分","协同小计","总分","否决命中数","有条件底线","直批清洁门槛","最终结论","无否决候选结论","否决覆盖标记","结论依据"]
ws.cell(1,1,f"{ENTITY} · 渠道合作条件评分与审批分档").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,c in enumerate(CHAIN_LIST):
    row=4+idx
    vals=[c["id"],(f"='商务条件测算'!B{row}",c["name"]),
      (f'=ROUND(MAX(0,MIN(\'商务条件测算\'!Y{row}/0.12,1))*30,2)',float(c["econ_score"])),
      (f'=IF(\'商务条件测算\'!E{row}<=30,20,IF(\'商务条件测算\'!E{row}<=45,17,IF(\'商务条件测算\'!E{row}<=60,14,IF(\'商务条件测算\'!E{row}<=75,10,IF(\'商务条件测算\'!E{row}<=90,5,0)))))',float(c["settlement_score"])),
      (f'=IF(\'商务条件测算\'!AA{row}<=0.1,15,IF(\'商务条件测算\'!AA{row}<=0.15,12,IF(\'商务条件测算\'!AA{row}<=0.2,9,IF(\'商务条件测算\'!AA{row}<=0.25,6,IF(\'商务条件测算\'!AA{row}<=0.3,3,0)))))',float(c["fee_score"])),
      (f'=ROUND(\'商务条件测算\'!AC{row}/6*12+\'商务条件测算\'!AD{row}/5*8,2)',float(c["assortment_score"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},19,FALSE),0)',c["whitespace"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},20,FALSE),0)',c["overlap_control"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP_CHAIN},21,FALSE),0)',c["logistics_fit"]),
      (f'=SUM(G{row}:I{row})',float(c["synergy_score"])),
      (f'=ROUND(C{row}+D{row}+E{row}+F{row}+J{row},2)',float(c["total_score"])),
      (f"='硬性否决核查'!M{row}",c["veto_hits"]),
      (f'=IF(AND(K{row}>=\'审批结论总览\'!$B$8,\'商务条件测算\'!X{row}>0,\'商务条件测算\'!AC{row}>=4),1,0)',c["conditional_floor_flag"]),
      (f'=IF(AND(K{row}>=\'审批结论总览\'!$B$6,\'商务条件测算\'!Y{row}>=\'审批结论总览\'!$B$9,\'商务条件测算\'!E{row}<=\'审批结论总览\'!$B$10,\'商务条件测算\'!J{row}<=\'审批结论总览\'!$B$11,\'商务条件测算\'!AA{row}<=\'审批结论总览\'!$B$12,\'商务条件测算\'!AC{row}=\'审批结论总览\'!$B$13,\'商务条件测算\'!AD{row}=\'审批结论总览\'!$B$14),1,0)',c["direct_clean_flag"]),
      (f'=IF(L{row}>0,"驳回",IF(N{row}=1,"批准",IF(M{row}=1,"有条件批准","驳回")))',c["decision"]),
      (f'=IF(N{row}=1,"批准",IF(M{row}=1,"有条件批准","驳回"))',c["candidate_decision"]),
      (f'=IF(AND(L{row}>0,P{row}<>"驳回"),1,0)',c["veto_override"]),c["decision_reason"]]
    fmts={3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:INT,8:INT,9:INT,10:NUM2,11:NUM2,12:INT,13:INT,14:INT,17:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,18,1,"决策统计",bold=True); ws.merge_cells("A18:F18")
for j,h in enumerate(["结论","数量","占比","连锁ID","路由","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
ids_text={s:"、".join(IDS_BY_DECISION[s]) for s in DECISION_ORDER}
for row,s in enumerate(DECISION_ORDER,20):
    vals=[s,(f'=COUNTIF($O$4:$O$15,A{row})',DECISION_COUNT[s]),(f'=B{row}/12',DECISION_COUNT[s]/12),ids_text[s],ROUTE[s],"互斥分档；硬否决优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,23,1,"合计",bold=True); put(ws,23,2,("=SUM(B20:B22)",12),fmt=INT,bold=True); put(ws,23,3,("=SUM(C20:C22)",1.0),fmt=PCT6,bold=True)
put(ws,25,1,"总分均值",bold=True); put(ws,25,2,("=AVERAGE(K4:K15)",SCORE_MEAN),fmt=NUM2)
put(ws,26,1,"总分样本标准差",bold=True); put(ws,26,2,("=_xlfn.STDEV.S(K4:K15)",SCORE_STDEV),fmt=NUM2)
put(ws,27,1,"否决覆盖候选结论",bold=True); put(ws,27,2,("=SUM(Q4:Q15)",1),fmt=INT)
autowidth(ws,[12,22,14,14,14,14,12,12,12,12,12,12,14,14,16,18,14,72]); wrap_all(ws,1); ws.freeze_panes="A4"

# Routing and constraints sheet
ws=wb.create_sheet("审批路由与约束")
rh=["连锁ID","最终结论","审批路由","SLA天数","完成截止日","纳入正向组合","约束条数","有条件批准约束","主责岗位","首批上限件数","重谈/执行要点","否决覆盖标记"]
ws.cell(1,1,f"{ENTITY} · 审批路由、SLA与有条件批准约束").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,c in enumerate(CHAIN_LIST):
    row=4+idx
    constraint_text="；".join(c["constraints"]) if c["constraints"] else ("不适用；按标准合同条款执行" if c["decision"]=="批准" else "不进入执行；"+c["decision_reason"])
    action="签订进场协议并启动首批订单" if c["decision"]=="批准" else "完成约束谈判后提交渠道委员会复核" if c["decision"]=="有条件批准" else "归档；硬条件变化后方可重谈"
    vals=[c["id"],(f"='评分与决策'!O{row}",c["decision"]),
      (f'=IF(B{row}="批准","标准审批通道",IF(B{row}="有条件批准","渠道委员会加签","终止/重谈归档"))',c["route"]),
      (f'=IF(B{row}="批准",10,IF(B{row}="有条件批准",15,20))',c["sla_days"]),
      (f'=\'审批结论总览\'!$B$3+D{row}',float(to_excel(c["due_date"]))),
      (f'=IF(OR(B{row}="批准",B{row}="有条件批准"),1,0)',1 if c["decision"] in ("批准","有条件批准") else 0),
      c["constraint_count"],constraint_text,
      (f'=IF(B{row}="批准","渠道拓展经理",IF(B{row}="有条件批准","渠道战略分析师","商务拓展代表"))',c["owner"]),
      c["first_order_cap"],action,(f"='评分与决策'!Q{row}",c["veto_override"])]
    fmts={4:INT,5:DATEFMT,6:INT,7:INT,10:INT,12:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,18,1,"路由闭合",bold=True); ws.merge_cells("A18:F18")
for j,h in enumerate(["结论","COUNTIFS复核","占比","SLA","纳入组合","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
for row,s in enumerate(DECISION_ORDER,20):
    activation=1 if s in ("批准","有条件批准") else 0
    vals=[s,(f'=COUNTIFS($B$4:$B$15,A{row},$F$4:$F$15,{activation})',DECISION_COUNT[s]),(f'=B{row}/12',DECISION_COUNT[s]/12),SLA[s],activation,"结论与纳入标记双条件复核"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,4,5) else None)
put(ws,23,1,"合计",bold=True); put(ws,23,2,("=SUM(B20:B22)",12),fmt=INT,bold=True); put(ws,23,5,("=SUM(F4:F15)",POS["chain_count"]),fmt=INT,bold=True)
put(ws,25,1,"条件约束总数",bold=True); put(ws,25,2,("=SUM(G4:G15)",CONSTRAINT_TOTAL),fmt=INT)
put(ws,26,1,"首批上限合计",bold=True); put(ws,26,2,("=SUM(J4:J15)",sum(c["first_order_cap"] for c in CHAIN_LIST)),fmt=INT)
autowidth(ws,[12,16,22,10,14,14,10,92,18,14,58,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Portfolio synergy sheet
ws=wb.create_sheet("渠道组合协同")
ws.cell(1,1,f"{ENTITY} · 渠道组合与协同分析").font=TF; ws.merge_cells("A1:R1")
summary_rows=[
 (4,"正向连锁数",("=SUM('审批路由与约束'!F4:F15)",POS["chain_count"]),INT),
 (5,"覆盖门店数",("=SUMIF('审批路由与约束'!F4:F15,1,'商务条件测算'!D4:D15)",POS["stores"]),INT),
 (6,"SKU-门店铺位",("=SUMIF('审批路由与约束'!F4:F15,1,'商务条件测算'!AE4:AE15)",POS["placements"]),INT),
 (7,"核心SKU-门店铺位",("=SUMIF('审批路由与约束'!F4:F15,1,'商务条件测算'!AF4:AF15)",POS["core_placements"]),INT),
 (8,"月度出货额",("=SUMIF('审批路由与约束'!F4:F15,1,'商务条件测算'!K4:K15)",float(POS["revenue"])),NUM2),
 (9,"风险调整贡献",("=SUMIF('审批路由与约束'!F4:F15,1,'商务条件测算'!X4:X15)",float(POS["net"])),NUM2),
 (10,"组合贡献率",("=B9/B8",float(POS["margin"])),PCT6),
]
for row,label,val,fmt in summary_rows:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)

CITY_TITLE=19; CITY_HDR=20; CITY_FLAG_ROW=21
CITY_START=22; CITY_END=CITY_START+len(CITY_ORDER)-1
CITY_TOTAL_ROW=CITY_END+2
ws.cell(CITY_TITLE,1,"城市覆盖矩阵（批准+有条件批准加权）").font=TF; ws.merge_cells(start_row=CITY_TITLE,start_column=1,end_row=CITY_TITLE,end_column=18)
city_headers=["城市","序号"]+CHAIN_IDS+["正向覆盖数","唯一覆盖标记","重叠标记","C01×C06重叠"]
for j,h in enumerate(city_headers,1): put(ws,CITY_HDR,j,h,bold=True,fill=HDR)
put(ws,CITY_FLAG_ROW,1,"纳入标记",bold=True)
for idx,c in enumerate(CHAIN_LIST):
    col=3+idx; rowref=4+idx
    put(ws,CITY_FLAG_ROW,col,(f"='审批路由与约束'!F{rowref}",1 if c["decision"] in ("批准","有条件批准") else 0),fmt=INT)
chain_cols=[get_column_letter(3+i) for i in range(len(CHAIN_LIST))]
for ridx,city in enumerate(CITY_ORDER):
    row=CITY_START+ridx
    put(ws,row,1,city); put(ws,row,2,ridx+1,fmt=INT)
    for cidx,c in enumerate(CHAIN_LIST): put(ws,row,3+cidx,1 if city in c["cities"] else 0,fmt=INT)
    terms="+".join(f"{col}{row}*{col}${CITY_FLAG_ROW}" for col in chain_cols)
    pos_count=len(CITY_COVERAGE[city])
    put(ws,row,15,(f"={terms}",pos_count),fmt=INT)
    put(ws,row,16,(f'=IF(O{row}>0,1,0)',1 if pos_count else 0),fmt=INT)
    put(ws,row,17,(f'=IF(O{row}>1,1,0)',1 if pos_count>1 else 0),fmt=INT)
    put(ws,row,18,(f'=C{row}*H{row}',1 if city in CHAINS["C01"]["cities"] and city in CHAINS["C06"]["cities"] else 0),fmt=INT)
put(ws,CITY_TOTAL_ROW,1,"合计",bold=True)
put(ws,CITY_TOTAL_ROW,15,(f'=SUM(O{CITY_START}:O{CITY_END})',CITY_TOUCHPOINTS),fmt=INT,bold=True)
put(ws,CITY_TOTAL_ROW,16,(f'=SUM(P{CITY_START}:P{CITY_END})',UNIQUE_CITIES),fmt=INT,bold=True)
put(ws,CITY_TOTAL_ROW,17,(f'=SUM(Q{CITY_START}:Q{CITY_END})',OVERLAP_TOUCHPOINTS),fmt=INT,bold=True)
put(ws,CITY_TOTAL_ROW,18,(f'=SUM(R{CITY_START}:R{CITY_END})',len(OVERLAP_CITIES)),fmt=INT,bold=True)
put(ws,CITY_TOTAL_ROW+1,1,"重叠率",bold=True); put(ws,CITY_TOTAL_ROW+1,2,(f'=Q{CITY_TOTAL_ROW}/O{CITY_TOTAL_ROW}',float(OVERLAP_RATE)),fmt=PCT6)
put(ws,CITY_TOTAL_ROW+2,1,"重叠连锁对",bold=True); put(ws,CITY_TOTAL_ROW+2,2,(f'=IF(R{CITY_TOTAL_ROW}>0,1,0)',1),fmt=INT)

SKU_MATRIX_TITLE=51; SKU_HDR=53; SKU_START=54; SKU_END=SKU_START+len(SKU_ROWS)-1; SKU_TOTAL=SKU_END+2
ws.cell(SKU_MATRIX_TITLE,1,"SKU覆盖矩阵（批准+有条件批准加权）").font=TF; ws.merge_cells(start_row=SKU_MATRIX_TITLE,start_column=1,end_row=SKU_MATRIX_TITLE,end_column=18)
sku_headers=["SKU ID","核心标记"]+CHAIN_IDS+["正向覆盖连锁数","SKU并集标记","核心并集标记","类目"]
for j,h in enumerate(sku_headers,1): put(ws,SKU_HDR,j,h,bold=True,fill=HDR)
for ridx,sku_row in enumerate(SKU_ROWS):
    row=SKU_START+ridx; sid=sku_row[0]; sku=SKUS[sid]
    put(ws,row,1,sid); put(ws,row,2,sku["core_flag"],fmt=INT)
    for cidx,c in enumerate(CHAIN_LIST): put(ws,row,3+cidx,1 if sid in c["selected"] else 0,fmt=INT)
    terms="+".join(f"{col}{row}*{col}${CITY_FLAG_ROW}" for col in chain_cols)
    pos_count=sum(1 for c in POSITIVE if sid in c["selected"])
    put(ws,row,15,(f"={terms}",pos_count),fmt=INT)
    put(ws,row,16,(f'=IF(O{row}>0,1,0)',1 if pos_count else 0),fmt=INT)
    put(ws,row,17,(f'=B{row}*P{row}',sku["core_flag"] if pos_count else 0),fmt=INT)
    put(ws,row,18,sku["category"])
put(ws,SKU_TOTAL,1,"合计",bold=True)
put(ws,SKU_TOTAL,15,(f'=SUM(O{SKU_START}:O{SKU_END})',POS["sku_chain_combinations"]),fmt=INT,bold=True)
put(ws,SKU_TOTAL,16,(f'=SUM(P{SKU_START}:P{SKU_END})',len(POS_SKUS)),fmt=INT,bold=True)
put(ws,SKU_TOTAL,17,(f'=SUM(Q{SKU_START}:Q{SKU_END})',len(POS_CORE_SKUS)),fmt=INT,bold=True)

CAT_TITLE=SKU_TOTAL+3; CAT_HDR=CAT_TITLE+1; CAT_START=CAT_HDR+1
ws.cell(CAT_TITLE,1,"类目覆盖复核").font=TF; ws.merge_cells(start_row=CAT_TITLE,start_column=1,end_row=CAT_TITLE,end_column=5)
for j,h in enumerate(["类目","覆盖标记","相关SKU"],1): put(ws,CAT_HDR,j,h,bold=True,fill=HDR)
sku_row_by_id={sku[0]:SKU_START+i for i,sku in enumerate(SKU_ROWS)}
for ridx,cat in enumerate(CATEGORY_ORDER):
    row=CAT_START+ridx; related=[sid for sid in [x[0] for x in SKU_ROWS] if SKUS[sid]["category"]==cat]
    refs=",".join(f"P{sku_row_by_id[sid]}" for sid in related)
    covered=1 if cat in POS_CATEGORIES else 0
    put(ws,row,1,cat); put(ws,row,2,(f'=IF(SUM({refs})>0,1,0)',covered),fmt=INT); put(ws,row,3,"、".join(related))
CAT_TOTAL=CAT_START+len(CATEGORY_ORDER)
put(ws,CAT_TOTAL,1,"合计",bold=True); put(ws,CAT_TOTAL,2,(f'=SUM(B{CAT_START}:B{CAT_TOTAL-1})',len(POS_CATEGORIES)),fmt=INT,bold=True)

put(ws,11,1,"城市触点",bold=True); put(ws,11,2,(f'=O{CITY_TOTAL_ROW}',CITY_TOUCHPOINTS),fmt=INT)
put(ws,12,1,"唯一城市",bold=True); put(ws,12,2,(f'=P{CITY_TOTAL_ROW}',UNIQUE_CITIES),fmt=INT)
put(ws,13,1,"重叠触点",bold=True); put(ws,13,2,(f'=Q{CITY_TOTAL_ROW}',OVERLAP_TOUCHPOINTS),fmt=INT)
put(ws,14,1,"重叠率",bold=True); put(ws,14,2,(f'=Q{CITY_TOTAL_ROW}/O{CITY_TOTAL_ROW}',float(OVERLAP_RATE)),fmt=PCT6)
put(ws,15,1,"覆盖SKU数",bold=True); put(ws,15,2,(f'=P{SKU_TOTAL}',len(POS_SKUS)),fmt=INT)
put(ws,16,1,"覆盖核心SKU数",bold=True); put(ws,16,2,(f'=Q{SKU_TOTAL}',len(POS_CORE_SKUS)),fmt=INT)
put(ws,17,1,"覆盖类目数",bold=True); put(ws,17,2,(f'=B{CAT_TOTAL}',len(POS_CATEGORIES)),fmt=INT)
autowidth(ws,[18,12]+[10]*12+[16,14,14,16]); wrap_all(ws,1)

# Audit notes and source snapshots. Positions are contractual for formulas above.
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 审批说明与源数据快照").font=TF; ws.merge_cells("A1:Y1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("场景边界","本批为KA线下连锁渠道审批，核心是进场费、账期、扣点、铺货SKU和区域组合协同；不是新平台入驻批量，也不是存量续约变更"),
 ("金额口径","金额用Decimal+ROUND_HALF_UP保留2位；单店月销量先按ROUND_HALF_UP取整数件"),
 ("扣点口径","综合扣点=基础扣点+物流扣点+促销扣点+返利扣点"),
 ("资金成本",f"月度出货额×账期天数/365×{float(CAPITAL_RATE)*100:.1f}%年资金成本率"),
 ("进场费","固定进场费+门店开户费+SKU条码费+陈列费；按12个月摊销"),
 ("硬否决","账期>90天、综合扣点>35%、排他、准入不合规、退货责任无上限任一命中即驳回"),
 ["直批门槛",f"总分≥80且贡献率≥8%、账期≤60天、综合扣点≤28%、进场费负担≤20%、核心SKU=6、类目=5"],
 ["有条件底线","总分≥65、风险调整贡献>0、核心SKU≥4，未达直批清洁门槛则加签"],
 ("统计","百分比格式0.000000%；计数、金额、城市、SKU与约束条数勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"连锁主数据快照（附件02/05合并只读镜像）").font=TF; ws.merge_cells("A15:Y15")
snap_headers=["连锁ID","连锁名称","区域","城市","门店数","需求系数","账期天数","基础扣点","物流扣点","促销扣点","返利扣点","排他要求","准入合规","退货责任无上限","固定进场费","单店开户费","条码费/SKU/店","陈列费","空白市场分","重叠控制分","物流适配分","SKU种数","核心SKU种数","类目覆盖数","已选SKU"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,c in enumerate(CHAIN_LIST,17):
    vals=[c["id"],c["name"],c["region"],"、".join(c["cities"]),c["stores"],float(c["multiplier"]),c["account_days"],float(c["deduction_components"][0]),float(c["deduction_components"][1]),float(c["deduction_components"][2]),float(c["deduction_components"][3]),1 if c["exclusive"] else 0,1 if c["compliance_ok"] else 0,1 if c["unlimited_returns"] else 0,float(c["fixed_fee"]),float(c["store_fee"]),float(c["barcode_fee"]),float(c["display_fee"]),c["whitespace"],c["overlap_control"],c["logistics_fit"],c["sku_count"],c["core_count"],c["category_count"],"、".join(c["selected"])]
    fmts={5:INT,7:INT,8:PCT6,9:PCT6,10:PCT6,11:PCT6,12:INT,13:INT,14:INT,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:INT,20:INT,21:INT,22:INT,23:INT,24:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(31,1,"SKU主数据快照（附件03只读镜像）").font=TF; ws.merge_cells("A31:H31")
for j,h in enumerate(["SKU ID","SKU名称","类目","优先级","出货价","成本价","基准件/店/月","核心标记"],1): put(ws,32,j,h,bold=True,fill=HDR)
for row,sku_row in enumerate(SKU_ROWS,33):
    sid,name,cat,priority,wholesale,cost,base=sku_row
    vals=[sid,name,cat,priority,float(D(wholesale)),float(D(cost)),base,1 if sid in CORE_IDS else 0]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (5,6) else INT if j in (7,8) else None)
ws.cell(50,1,"否决规则快照").font=TF; ws.merge_cells("A50:D50")
for j,h in enumerate(["编码","名称","规则","处理"],1): put(ws,51,j,h,bold=True,fill=HDR)
for row,rule in enumerate(VETO_RULES,52):
    for j,v in enumerate(rule,1): put(ws,row,j,v)
autowidth(ws,[22,28,16,36,12,12,12,12,12,12,12,12,12,14,14,14,16,14,12,12,12,12,14,14,60]); wrap_all(ws,1)

# Save and independent readback validation.
sheet_order=["审批结论总览","商务条件测算","硬性否决核查","评分与决策","审批路由与约束","SKU铺货组合","渠道组合协同","核验说明"]
wb._sheets=[wb[s] for s in sheet_order]
name="KA线下连锁渠道合作审批报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final decisions from read-back evidence fields.
score_ws=wv["评分与决策"]
for idx,c in enumerate(CHAIN_LIST,4):
    veto=score_ws.cell(idx,12).value
    direct=score_ws.cell(idx,14).value
    conditional=score_ws.cell(idx,13).value
    expected="驳回" if veto>0 else "批准" if direct==1 else "有条件批准" if conditional==1 else "驳回"
    assert expected == score_ws.cell(idx,15).value,(idx,expected,score_ws.cell(idx,15).value)
assert sum(wv["评分与决策"].cell(r,2).value for r in range(20,23)) == 12
assert all(wv["商务条件测算"].cell(r,4).value == 0 for r in range(21,26))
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
TODAY=date.today().isoformat()
RESULT_PCT={s:pct6(D(DECISION_COUNT[s])/D(len(CHAIN_LIST))) for s in DECISION_ORDER}
positive_ids_text="、".join(POSITIVE_IDS)
rejected_ids_text="、".join(IDS_BY_DECISION["驳回"])
constraint_by_chain={c["id"]:c["constraint_count"] for c in CHAIN_LIST if c["constraint_count"]}
stats_core={
 "chain_total":len(CHAIN_LIST),"sku_master_total":len(SKUS),"selection_rows":len(SELECTIONS),
 "decision_counts":{s:DECISION_COUNT[s] for s in DECISION_ORDER},"decision_ids":IDS_BY_DECISION,"decision_pct6":RESULT_PCT,
 "hard_veto_type_hits":VETO_TYPE_HITS,"hard_veto_hit_total":VETO_HIT_TOTAL,"hard_veto_affected_chains":VETO_AFFECTED,
 "veto_override_count":sum(c["veto_override"] for c in CHAIN_LIST),"veto_override_ids":[c["id"] for c in CHAIN_LIST if c["veto_override"]],
 "positive_chain_count":POS["chain_count"],"positive_store_count":POS["stores"],"positive_monthly_revenue":float(POS["revenue"]),
 "positive_monthly_cost":float(POS["cost"]),"positive_monthly_gross":float(POS["gross"]),"positive_deduction_amount":float(POS["deduction"]),
 "positive_before_entry_contribution":float(POS["before_entry"]),"positive_entry_fee_total":float(POS["entry_total"]),
 "positive_entry_monthly_amortization":float(POS["entry_amortization"]),"positive_working_capital_cost":float(POS["working_capital"]),
 "positive_risk_adjusted_contribution":float(POS["net"]),"positive_risk_margin_pct6":pct6(POS["margin"]),
 "positive_entry_burden_pct6":pct6(POS["entry_burden"]),"positive_monthly_units":POS["units"],
 "positive_sku_store_placements":POS["placements"],"positive_core_sku_store_placements":POS["core_placements"],
 "positive_sku_chain_combinations":POS["sku_chain_combinations"],"positive_unique_sku_count":len(POS_SKUS),
 "positive_unique_core_sku_count":len(POS_CORE_SKUS),"positive_category_count":len(POS_CATEGORIES),
 "city_touchpoints":CITY_TOUCHPOINTS,"unique_cities":UNIQUE_CITIES,"overlap_touchpoints":OVERLAP_TOUCHPOINTS,
 "overlap_rate_pct6":pct6(OVERLAP_RATE),"overlap_cities":OVERLAP_CITIES,"overlap_pair_count":len(overlap_pair_keys),
 "overlap_pairs":[{"pair":a+"×"+b,"cities":common} for a,b,common in overlap_pair_keys],
 "constraint_total":CONSTRAINT_TOTAL,"constraint_by_chain":constraint_by_chain,
 "score_mean":SCORE_MEAN,"score_stdev_sample":SCORE_STDEV,
 "all_candidate_entry_fee_total":float(ALL_ENTRY),"all_store_count":ALL_STORES,"all_sku_store_placements":ALL_PLACEMENTS,
}

skill_desc="渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新渠道/新市场尽调评估、合作条件核验、盈利模型测算、进入方案制定与渠道合作审批提交的完整拓展链路。"
roles="渠道拓展经理、渠道运营专员、海外市场经理、渠道战略分析师、商务拓展代表"
ability_options="渠道合作条件评估与评分 ||| 硬性否决条件逐项核查 ||| 审批决策分档与路由判定 ||| 有条件批准约束设定 ||| 渠道组合与协同分析"

prompt=f"""你是{ENTITY}渠道拓展经理。2026-12-15审批委员会需要审议2027年春季KA线下连锁进场批次，对象为12家区域KA连锁、553家门店。请提交《KA线下连锁渠道合作审批报告.xlsx》，用于标准审批、渠道委员会加签和驳回归档。

现提供：附件01审批任务书与规则；附件02候选KA连锁商务条件（账期、四项扣点、固定进场费、单店开户费、条码费、陈列费、排他与合规标记）；附件03 SKU主数据与铺货组合（15支SKU、6支核心SKU、五类目、12家连锁铺货矩阵）；附件04销售预测与费用测算底稿；附件05否决证据与审批路由矩阵（含城市覆盖）。

请完成：①逐家复算月度出货额、成本、毛利、综合扣点、扣点后贡献、首年进场费、月度摊销、账期资金成本和风险调整贡献；②逐项核查H1账期>90天、H2综合扣点>35%、H3排他要求、H4准入合规、H5退货责任无上限，任一命中即驳回；③按经济贡献30分、结算风险20分、进场费负担15分、铺货组合20分、组合协同15分计算总分；④按直批、有条件批准、驳回三档路由：直批须总分≥80且贡献率≥8%、账期≤60天、综合扣点≤28%、进场费负担率≤20%、核心SKU=6、类目=5；有条件批准须总分≥65、风险调整贡献>0、核心SKU≥4；⑤为有条件批准连锁设定账期、费用、贡献率、核心SKU、类目和90天试销约束；⑥分析批准+有条件批准组合的门店、SKU-门店铺位、核心铺位、城市重叠、SKU并集和类目覆盖。

注意：本题是线下KA连锁渠道审批，重点是进场费/账期/扣点结构与铺货SKU组合；不是新平台入驻批量审批，也不是存量渠道续约或条件变更。单店月销量先取整数件，金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；12家连锁、125个连锁-SKU组合、城市、SKU、约束条数和金额勾稽必须闭合。"""

golden=f"""《KA线下连锁渠道合作审批报告》目标结论
（{ENTITY} · 2027年春季KA线下连锁进场批次 · 审批委员会2026-12-15）

一、审批结论
12家候选KA线下连锁完成审批分档：批准4家（C01/C03/C04/C06）、有条件批准4家（C02/C05/C07/C08）、驳回4家（C09/C10/C11/C12），三类占比均为33.333333%，合计12家。批准连锁走标准审批通道，有条件批准连锁走渠道委员会加签，驳回连锁进入终止/重谈归档。

二、硬性否决核查
H1~H5逐项核查后共命中3次、影响3家：C09账期100天触发H1，C10综合扣点38.000000%触发H2，C11要求福建区域纸尿裤类目排他触发H3；H4准入合规与H5退货责任无上限均0命中。C11总分80.23且扣除否决后本可达到有条件批准底线，但排他要求一票否决，体现否决覆盖优先级。

三、经济测算与评分
正向组合（批准+有条件批准）8家、458家门店，月度出货额10210804.50元、月度成本6341799.50元、毛利3869005.00元、综合扣点金额2611645.13元、扣点后贡献1257359.87元。首年进场费1804935.00元，月度摊销150411.26元，账期资金成本88740.99元，风险调整贡献1018207.62元，组合贡献率9.971865%，组合进场费负担率11.962466%。全部12家候选首年进场费合计2125055.00元。

四、有条件批准约束
4家有条件批准连锁共16条约束。C02补用品类目并执行90天试销；C05控制进场费首期现金支付、修复7.170814%的贡献率、补用品类目并试销；C07账期65天压至≤60天、补核心SKU S05、补用品类目并试销；C08账期75天压至≤60天、控制进场费付款节点、修复7.044177%的贡献率、补核心SKU S06与喂养类目并试销。首批订单均不得超过月预测120%。

五、铺货SKU组合
正向组合形成5344个SKU-门店铺位，其中核心SKU铺位2676个；连锁-SKU组合90个，占全部125个候选组合的72.000000%。SKU并集覆盖15/15支，核心SKU覆盖6/6支，类目覆盖5/5类。正向组合月销量219333件。

六、渠道组合协同
正向组合覆盖25个城市触点，去重后23个唯一城市；上海、杭州同时被C01与C06覆盖，形成2个重叠触点，重叠率8.000000%，重叠连锁对1对。重叠率处于可接受区间，但C01与C06必须统一上海、杭州的价格带、促销节奏和陈列资源，避免同一城市内部价格冲突。

七、交付要求
交付物须保留12家逐家商务测算、五项硬否决、五维评分、三档路由、有条件批准约束、125行连锁-SKU预测、城市矩阵和SKU矩阵。计数须闭合12家、125个组合、458家正向门店、5344个铺位、16条约束；金额勾稽差须为0.00。"""

steps=[
 "锁定审批口径：以2026-12-15为审批委员会日期，确认线下KA进场费、账期、扣点、铺货SKU、硬否决和三档路由规则。",
 "复算SKU与商务经济性：把15支SKU需求系数调整为整数单店月销量，逐家计算出货额、成本、毛利、扣点金额、进场费、摊销、资金成本和风险调整贡献。",
 "逐项核查硬否决：按H1~H5检查账期、综合扣点、排他、准入合规和退货责任，确认C09/C10/C11的命中证据及C11的否决覆盖。",
 "计算评分并分档路由：按30/20/15/20/15分维度评分，先执行否决优先，再按直批清洁门槛与有条件批准底线分为批准、有条件批准、驳回。",
 "设定有条件批准约束：对C02/C05/C07/C08逐家形成账期、费用、贡献率、核心SKU、类目和90天试销约束，并给出首批订单120%上限。",
 "完成组合协同与闭合：汇总批准+有条件批准组合的门店、铺位、SKU并集、城市重叠和贡献，复核12家、125行、金额、城市、SKU和约束条数勾稽差均为0。",
]

rubrics=[
 ["渠道合作条件评估与评分完整准确","12家均须完成经济贡献30分、结算风险20分、进场费负担15分、铺货组合20分、组合协同15分；总分序列为90.00/79.71/84.10/82.55/70.33/91.00/72.15/66.01/36.74/36.40/80.23/27.95","线下KA审批必须把账期、扣点、进场费和铺货质量转成可比较分值，不能只凭销售规模判断","附件01评分规则、交付物评分与决策/商务条件测算","总分均值68.10、样本标准差22.11；12家总分容差±0.01","允许调整评分表列顺序，但维度权重、门槛和逐家分数必须一致","只做收入排名或主观打分、不拆五个维度、漏算账期资金成本——评分失败"],
 ["月度经济性与进场费结构复算正确","逐家复算出货额、成本、毛利、扣点、扣点后贡献、固定/开户/条码/陈列四类进场费、摊销和资金成本；正向组合出货额10210804.50元、风险调整贡献1018207.62元","进场费结构和账期资金成本是线下KA利润真实性的核心，漏项会高估渠道价值","附件02/04、交付物商务条件测算/SKU铺货组合","正向组合毛利3869005.00、扣点2611645.13、摊销150411.26、资金成本88740.99；金额容差±0.01","允许改变展示粒度，但必须能从125行连锁-SKU预测复算到连锁汇总","只算毛利不扣扣点、把进场费当一次性无所谓、漏掉条码费或资金成本——测算失败"],
 ["硬性否决条件逐项核查正确","H1/H2/H3/H4/H5逐项核查；命中为1/1/1/0/0，合计3次、影响3家；C09账期100天、C10扣点38.000000%、C11排他要求定位准确","硬否决是审批红线，逐项核查能防止高分连锁绕过合规或商业底线","附件05否决证据、交付物硬性否决核查","否决命中3次、受影响3家；H4/H5必须为0命中，容差±0","允许增加证据摘录，但五项否决均须逐家出现且不得合并成一项","只写‘存在风险’、漏查排他或把高扣点当可谈判普通事项——否决失败"],
 ["审批决策分档与路由判定正确","批准4家C01/C03/C04/C06，有条件批准4家C02/C05/C07/C08，驳回4家C09/C10/C11/C12；路由分别为标准审批、委员会加签、终止/重谈归档","分档和路由决定审批效率与风险控制，必须先否决再分档","附件01路由规则、交付物评分与决策/审批路由与约束","三类各4家、合计12家；SLA为10/15/20天，容差±0","允许增加审批人角色说明，但三档结论、名单和路由不得变化","先评分后附带否决、把C11放入有条件批准或把C12放入试销——路由失败"],
 ["否决覆盖判例识别正确","C11总分80.23且扣除否决后达到有条件批准底线，但因H3排他要求最终驳回；交付物须保留无否决候选结论和覆盖标记","该判例检验是否理解硬否决优先级，而不是机械按分数排序","交付物评分与决策/硬性否决核查","否决覆盖标记合计1，且仅C11；容差±0","可用文字说明替代覆盖标记，但必须明确候选结论被否决覆盖","忽略C11高分事实、未说明排他覆盖或把覆盖规则写成可豁免——判例失败"],
 ["有条件批准约束设定可执行","C02/C05/C07/C08合计16条约束；须覆盖账期压降、进场费付款节点、贡献率修复、核心SKU补齐、类目补齐和90天试销首批120%上限","有条件批准不是模糊放行，约束必须能进入谈判、合同和试销复盘","附件01约束库、交付物审批路由与约束","C02/C05/C07/C08约束数为2/4/4/6，总计16；容差±0","允许合并语义相同的约束，但每条对象、阈值和动作必须清晰","只写‘加强管理’或‘后续观察’、无阈值无期限无责任动作——约束失败"],
 ["铺货SKU组合分析正确","正向组合5344个SKU-门店铺位、2676个核心SKU铺位、90个连锁-SKU组合；SKU并集15/15、核心6/6、类目5/5，月销量219333件","铺货组合决定线下渠道动销和陈列效率，核心SKU与类目缺口必须转化为准入约束","附件03/04、交付物SKU铺货组合/渠道组合协同","全部候选125个连锁-SKU组合；正向组合占比72.000000%，计数容差±0","允许按类目或优先级增加透视，但SKU明细、连锁汇总和组合指标必须闭合","只看SKU种数不看门店铺位、漏算核心SKU或把 rejected 连锁并入正向组合——组合失败"],
 ["渠道组合协同与城市重叠分析正确","正向组合8家、458家门店、25个城市触点、23个唯一城市、2个重叠触点、重叠率8.000000%；C01×C06在上海、杭州重叠","组合协同要同时看增量覆盖和内部冲突，不能只加总门店数","附件05城市覆盖矩阵、交付物渠道组合协同","重叠连锁对1对；上海/杭州为指定重叠城市，容差±0","允许增加城市群或配送半径分析，但城市矩阵和重叠率口径不得改变","把城市触点当唯一城市、漏掉C01/C06重叠或把重叠解释为必然负面——协同失败"],
 ["统计闭合、舍入与精度控制正确","12家决策4/4/4闭合；125行连锁-SKU明细与连锁汇总一致；金额桥接、铺位、城市、SKU、约束条数勾稽差均为0；金额Decimal+ROUND_HALF_UP两位、百分比6位小数","审批报告会被商务、财务和渠道委员会复用，任何计数或金额漂移都会破坏可信度","交付物审批结论总览/商务条件测算/核验说明","正向组合贡献率9.971865%、进场费负担率11.962466%、城市重叠率8.000000%；勾稽差0.00，金额容差±0.01","允许增加更多校验表，但不得改变分母、互斥分类、精度或舍入规则","百分比只保留2位、用银行家舍入、总数不闭合或公式无缓存——统计失败"],
 ["KA线下渠道审批洞察与谈判建议（加分项）","提出至少1条基于实算结果的渠道策略建议，如优先锁定C01/C03/C04/C06直批、把C07/C08账期压降作为谈判主线、对C01×C06上海/杭州统一价盘，或拒绝C11排他要求","加分项考察把审批底稿转化为渠道组合策略和谈判动作的能力","交付物审批结论总览/审批路由与约束/渠道组合协同","建议必须引用具体连锁、金额、门店、SKU、城市或比例，不得空泛","允许其他等价洞察，如按城市重叠设价格委员会或按贡献率设试销退出线","只复述审批名单、无数据支撑，或建议接受排他/放宽硬否决——不构成加分"],
]

spec={
 "tid":TID,"s2":"渠道战略与拓展工作流","s3":"提交渠道合作审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"9年母婴消费品线下KA渠道拓展、连锁进场谈判与渠道盈利模型经验，主导过区域母婴连锁进场费、账期、扣点、条码费和陈列费结构谈判；熟悉硬否决逐项核查、审批分档路由、有条件批准约束、核心SKU铺货组合和城市渠道协同分析；能够把连锁级商务条件转化为可审计、可复算、可执行的渠道合作审批报告。",
 "prompt":prompt,
 "attach_list":"附件01_KA渠道审批任务书与规则.xlsx；附件02_候选KA连锁商务条件.xlsx；附件03_SKU主数据与铺货组合.xlsx；附件04_销售预测与费用测算底稿.xlsx；附件05_否决证据与审批路由矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为线下KA连锁审批不是单一报价判断。附件01固化评分权重、硬否决、分档路由和约束库；附件02提供12家连锁的账期、四项扣点、四类进场费、排他与合规标记；附件03提供15支SKU、核心SKU、五类目和连锁铺货矩阵；附件04提供125行连锁-SKU销售预测及费用测算底稿；附件05提供否决证据、路由矩阵、城市覆盖与协同口径。缺任一附件，经济性、否决、分档、约束或组合协同均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"KA线下连锁渠道合作审批报告.xlsx（deliverables/，8个工作表：审批结论总览/商务条件测算/硬性否决核查/评分与决策/审批路由与约束/SKU铺货组合/渠道组合协同/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出审批门槛、三档结论和组合关键数字；商务测算保留12家逐家出货、扣点、进场费、账期资金成本和风险调整贡献；否决核查保留H1~H5逐项证据；评分决策保留五维得分、无否决候选结论和覆盖标记；路由约束保留SLA、截止日和16条约束；SKU铺货保留125行明细与连锁汇总；协同表保留城市矩阵、SKU矩阵和类目覆盖；说明表保存源数据快照。该底稿是审批提交、商务谈判和试销复盘的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"渠道拓展经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="渠道合作条件评估与评分 \\|\\|\\| 硬性否决条件逐项核查 \\|\\|\\| 审批决策分档与路由判定 \\|\\|\\| 有条件批准约束设定 \\|\\|\\| 渠道组合与协同分析 [5/5]"
task_md=f'''---
title: 提交渠道合作审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交渠道合作审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 提交渠道合作审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2027年春季KA线下连锁进场批次。审批委员会日期为2026-12-15，对象是12家区域KA线下连锁、553家门店。任务链路为商务条件测算→硬性否决逐项核查→五维评分→三档审批路由→有条件批准约束→铺货SKU与渠道组合协同。

## 与同波其他题区隔

- 本题只做**线下KA连锁渠道审批**，核心结构是进场费、账期、扣点、条码费、陈列费和铺货SKU组合。
- 姊妹题“新市场平台入驻审批批量”处理平台入驻批量与尽调评分，不处理线下门店进场费结构。
- 姊妹题“存量渠道续约与条件变更审批”处理既有渠道续约、扣点/账期变化与退出对比，不处理新进场条码费、开户费和首批铺货组合。
- 本题不生成海外平台进入方案，不做存量续约对比，也不审核合同条款文本。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；旧格式后缀已剥离，`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 连锁：12家；SKU：15支；连锁-SKU预测行：125行。
- 最终结论：批准{DECISION_COUNT["批准"]}、有条件批准{DECISION_COUNT["有条件批准"]}、驳回{DECISION_COUNT["驳回"]}，合计{sum(DECISION_COUNT.values())}。
- 硬否决：命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}家；H1/H2/H3/H4/H5={VETO_TYPE_HITS["H1"]}/{VETO_TYPE_HITS["H2"]}/{VETO_TYPE_HITS["H3"]}/{VETO_TYPE_HITS["H4"]}/{VETO_TYPE_HITS["H5"]}。
- 正向组合：{POS["chain_count"]}家、{POS["stores"]}家门店；月度出货额{POS["revenue"]:.2f}元、风险调整贡献{POS["net"]:.2f}元、贡献率{pct6(POS["margin"])}。
- 进场费：正向首年{POS["entry_total"]:.2f}元；全部候选{ALL_ENTRY:.2f}元；组合负担率{pct6(POS["entry_burden"])}。
- 铺货：正向SKU-门店铺位{POS["placements"]}个、核心铺位{POS["core_placements"]}个；SKU并集{len(POS_SKUS)}/15、核心{len(POS_CORE_SKUS)}/6、类目{len(POS_CATEGORIES)}/5。
- 协同：城市触点{CITY_TOUCHPOINTS}、唯一城市{UNIQUE_CITIES}、重叠触点{OVERLAP_TOUCHPOINTS}、重叠率{pct6(OVERLAP_RATE)}。
- 约束：{CONSTRAINT_TOTAL}条；交付物{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_KA渠道审批任务书与规则.xlsx、附件02_候选KA连锁商务条件.xlsx、附件03_SKU主数据与铺货组合.xlsx、附件04_销售预测与费用测算底稿.xlsx、附件05_否决证据与审批路由矩阵.xlsx
- `deliverables/`（1）：KA线下连锁渠道合作审批报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 提交渠道合作审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交渠道合作审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 提交渠道合作审批 |
| 场景 | KA线下连锁渠道审批：进场费/账期/扣点结构、有条件批准约束、铺货SKU组合、城市协同 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：渠道合作条件评估与评分、硬性否决条件逐项核查、审批决策分档与路由判定、有条件批准约束设定、渠道组合与协同分析。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 审批委员会：2026-12-15；目标进场日：2027-01-15；试销90天。
- 对象：12家区域KA线下连锁、553家门店、15支SKU、125个连锁-SKU预测组合。
- 综合扣点=基础+物流+促销+返利；进场费=固定进场费+门店开户费+条码费+陈列费。
- 硬否决：账期>90天、综合扣点>35%、排他要求、准入不合规、退货责任无上限。
- 分档：批准、有条件批准、驳回；否决优先于分数。
- 协同：批准+有条件批准组合的城市重叠、SKU并集、核心铺位和类目覆盖。

## 与同波题目的实质区隔

本题是线下KA连锁渠道审批。T4是新市场平台入驻审批批量，核心是平台尽调评分和批量入驻路由；T5是存量渠道续约与条件变更审批，核心是续约/退出对比和变更影响。本题核心是新线下KA进场结构，必须处理固定进场费、单店开户费、SKU条码费、陈列费、首批铺货组合和城市门店协同；不得套用平台入驻或存量续约口径。

## 关键数字（stats.json实算）

- 结论：批准{DECISION_COUNT["批准"]}、有条件批准{DECISION_COUNT["有条件批准"]}、驳回{DECISION_COUNT["驳回"]}；合计{sum(DECISION_COUNT.values())}，闭合差{CLOSURE_DIFFS["decision_count"]}。
- 判例：批准={ids_text["批准"]}；有条件={ids_text["有条件批准"]}；驳回={ids_text["驳回"]}。
- 硬否决：H1/H2/H3/H4/H5={VETO_TYPE_HITS["H1"]}/{VETO_TYPE_HITS["H2"]}/{VETO_TYPE_HITS["H3"]}/{VETO_TYPE_HITS["H4"]}/{VETO_TYPE_HITS["H5"]}；C11是唯一否决覆盖候选结论。
- 经济性：正向月度出货额{POS["revenue"]:.2f}元、毛利{POS["gross"]:.2f}元、扣点{POS["deduction"]:.2f}元、风险调整贡献{POS["net"]:.2f}元、贡献率{pct6(POS["margin"])}。
- 进场费：正向首年{POS["entry_total"]:.2f}元，月度摊销{POS["entry_amortization"]:.2f}元；全部候选{ALL_ENTRY:.2f}元。
- 铺货：正向组合{POS["sku_chain_combinations"]}个连锁-SKU组合、{POS["placements"]}个SKU-门店铺位、{POS["core_placements"]}个核心铺位、月销量{POS["units"]}件。
- 协同：{POS["stores"]}家门店、城市触点{CITY_TOUCHPOINTS}、唯一城市{UNIQUE_CITIES}、重叠触点{OVERLAP_TOUCHPOINTS}、重叠率{pct6(OVERLAP_RATE)}、重叠连锁对{len(overlap_pair_keys)}对。
- 约束：{CONSTRAINT_TOTAL}条；C02/C05/C07/C08分别为{CHAINS["C02"]["constraint_count"]}/{CHAINS["C05"]["constraint_count"]}/{CHAINS["C07"]["constraint_count"]}/{CHAINS["C08"]["constraint_count"]}条。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_KA渠道审批任务书与规则.xlsx、附件02_候选KA连锁商务条件.xlsx、附件03_SKU主数据与铺货组合.xlsx、附件04_销售预测与费用测算底稿.xlsx、附件05_否决证据与审批路由矩阵.xlsx
- deliverables/：KA线下连锁渠道合作审批报告.xlsx（{len(wb.sheetnames)}表）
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

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"approval_date":APPROVAL_DATE.isoformat(),"target_launch_date":TARGET_LAUNCH.isoformat(),"trial_days":TRIAL_DAYS,
 "trial_end_date":(TARGET_LAUNCH+timedelta(days=TRIAL_DAYS-1)).isoformat(),"capital_rate":float(CAPITAL_RATE),
 "thresholds":{"approve_score":float(APPROVE_SCORE),"conditional_score":float(CONDITIONAL_SCORE),"direct_margin":float(DIRECT_MARGIN_MIN),"direct_account_days":DIRECT_ACCOUNT_MAX,"direct_deduction_rate":float(DIRECT_DEDUCTION_MAX),"direct_entry_burden":float(DIRECT_BURDEN_MAX),"core_required":CORE_REQUIRED,"category_required":CATEGORY_REQUIRED},
 "chain_summary":{c["id"]:dict(name=c["name"],region=c["region"],stores=c["stores"],account_days=c["account_days"],deduction_rate=float(c["comprehensive_deduction_rate"]),sku_count=c["sku_count"],core_count=c["core_count"],category_count=c["category_count"],monthly_revenue=float(c["monthly_revenue"]),entry_fee_total=float(c["entry_fee_total"]),risk_adjusted_contribution=float(c["risk_adjusted_contribution"]),risk_margin=float(c["risk_margin"]),entry_fee_burden=float(c["entry_fee_burden"]),total_score=float(c["total_score"]),veto_hits=c["veto_hits"],candidate_decision=c["candidate_decision"],decision=c["decision"],constraint_count=c["constraint_count"],due_date=c["due_date"].isoformat()) for c in CHAIN_LIST},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","decisions":stats["decision_counts"],"positive_revenue":stats["positive_monthly_revenue"],"positive_net":stats["positive_risk_adjusted_contribution"],"entry_fee":stats["positive_entry_fee_total"],"overlap":stats["overlap_rate_pct6"]},ensure_ascii=False))
