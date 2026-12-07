#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037536355012395 存量渠道续约与条件变更审批。"""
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

TID = "7709037536355012395"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
AS_OF = date(2026, 11, 30)
CONTRACT_END = date(2026, 12, 31)
RENEWAL_START = date(2027, 1, 1)
PERIOD_START = date(2025, 12, 1)
CAPITAL_COST = Decimal("0.06")
TARGET_MARGIN = Decimal("0.15")
EXIT_INVERSION_THRESHOLD = Decimal("500000.00")
CHANNEL_TOTAL = 18
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dp6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def score2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

# id,name,type,segment,gmv,yoy,refund,gross_margin,ad,logistics,current_comm,proposed_comm,
# current_days,proposed_days,current_fixed,proposed_fixed,on_time,complaint,strategic,
# compliance,data_auth,major_penalties,exclusivity,credit_support,deposit,exit_penalty,liquidation,migration_cost
CHANNEL_ROWS = [
("R-01","星启综合商城","综合电商","家庭囤货人群","6200000","0.18","0.06","0.42","0.075","0.025","0.050","0.055",30,35,"120000","130000","0.96","0.012",90,"有效","完整",0,"无","未提供","70000","25000","18000","12000"),
("R-02","贝云母婴平台","母婴垂直平台","母婴精准人群","3800000","0.12","0.05","0.45","0.060","0.020","0.060","0.062",30,30,"80000","85000","0.95","0.010",86,"有效","完整",0,"无","未提供","50000","15000","10000","8000"),
("R-03","潮涌内容电商","内容电商","内容种草人群","4500000","0.28","0.09","0.40","0.110","0.025","0.070","0.080",25,35,"100000","110000","0.93","0.018",88,"有效","完整",0,"无","未提供","50000","20000","15000","10000"),
("R-04","邻聚社群团购","社群团购","社区价格敏感人群","2100000","0.08","0.04","0.38","0.035","0.030","0.055","0.068",20,35,"45000","50000","0.94","0.016",70,"有效","完整",0,"无","未提供","30000","10000","8000","6000"),
("R-05","闪达即时零售","即时零售","即时补货人群","1600000","0.22","0.03","0.35","0.050","0.070","0.080","0.085",15,20,"60000","65000","0.95","0.014",82,"有效","完整",0,"无","未提供","25000","10000","7000","5000"),
("R-06","优家会员商城","会员电商","高复购会员","2600000","0.06","0.05","0.43","0.040","0.020","0.045","0.048",30,30,"70000","72000","0.97","0.008",95,"有效","完整",0,"无","未提供","40000","12000","8000","6000"),
("R-07","乐淘优选平台","综合电商","泛流量人群","1900000","-0.03","0.07","0.36","0.055","0.025","0.048","0.060",30,45,"55000","70000","0.91","0.022",58,"有效","完整",0,"无","未提供","30000","12000","10000","7000"),
("R-08","星播直播联盟","内容电商","直播冲动人群","1400000","-0.12","0.12","0.32","0.130","0.030","0.090","0.110",20,35,"80000","95000","0.86","0.045",45,"有效","完整",0,"无","未提供","25000","15000","12000","8000"),
("R-09","省心团购平台","社群团购","社区价格敏感人群","1000000","0.02","0.06","0.34","0.045","0.035","0.055","0.070",25,40,"30000","42000","0.92","0.020",63,"有效","完整",0,"无","未提供","20000","8000","7000","5000"),
("R-10","亲子严选平台","母婴垂直平台","母婴精准人群","2300000","0.15","0.045","0.44","0.050","0.020","0.058","0.061",30,32,"60000","65000","0.96","0.009",87,"有效","完整",0,"无","未提供","40000","12000","9000","6000"),
("R-11","悦享内容商城","内容电商","内容种草人群","1800000","0.10","0.08","0.39","0.090","0.025","0.075","0.078",25,30,"65000","68000","0.94","0.015",72,"有效","完整",0,"无","未提供","30000","10000","9000","6000"),
("R-12","快骆跨境分销","跨境分销","跨境分销人群","1200000","0.09","0.04","0.37","0.035","0.045","0.065","0.072",35,70,"40000","48000","0.93","0.012",68,"有效","缺失",0,"无","未提供","25000","10000","8000","5000"),
("R-13","惠众团购联盟","社群团购","低价团购人群","850000","-0.06","0.05","0.33","0.040","0.040","0.058","0.070",20,40,"28000","40000","0.89","0.030",50,"有效","完整",0,"无","未提供","15000","8000","6000","4000"),
("R-14","家邻即时零售","即时零售","即时补货人群","1300000","0.17","0.035","0.36","0.045","0.065","0.078","0.080",15,18,"45000","48000","0.95","0.013",88,"有效","完整",0,"无","未提供","25000","8000","7000","5000"),
("R-15","臻品会员店","会员电商","高复购会员","900000","0.04","0.04","0.46","0.030","0.018","0.042","0.045",30,30,"35000","36000","0.98","0.006",95,"有效","完整",0,"无","未提供","20000","6000","5000","4000"),
("R-16","蓝鲸分销平台","综合分销","分销客群","1500000","0.05","0.055","0.35","0.040","0.030","0.052","0.065",30,50,"45000","60000","0.92","0.018",62,"有效","完整",0,"无","已提供","25000","10000","9000","6000"),
("R-17","禾选优选电商","综合电商","泛流量人群","1100000","-0.02","0.06","0.37","0.050","0.025","0.050","0.064",30,42,"35000","48000","0.90","0.025",55,"有效","完整",0,"无","未提供","20000","9000","7000","5000"),
("R-18","童梦内容渠道","内容电商","直播冲动人群","700000","-0.15","0.11","0.31","0.120","0.030","0.085","0.105",20,40,"30000","42000","0.84","0.045",35,"过期","完整",0,"无","未提供","15000","8000","6000","4000"),
]

# source,target,type,interaction_weight,migration_share,receiving_margin,joint_lift,active
SYNERGY_ROWS = [
("R-01","R-02","互补协同","0.30","0.10","0.20","0.16",1),("R-01","R-06","替代承接","0.20","0.08","0.19","0.14",1),("R-01","R-10","互补协同","0.15","0.06","0.20","0.18",1),
("R-02","R-01","互补协同","0.28","0.09","0.18","0.15",1),("R-02","R-10","互补协同","0.24","0.08","0.20","0.17",1),("R-02","R-15","替代承接","0.14","0.07","0.21","0.13",1),
("R-03","R-11","互补协同","0.25","0.08","0.16","0.18",1),("R-03","R-01","替代承接","0.22","0.10","0.18","0.12",1),("R-03","R-14","互补协同","0.12","0.04","0.15","0.16",1),
("R-04","R-09","替代承接","0.20","0.07","0.13","0.10",1),("R-04","R-02","互补协同","0.18","0.06","0.18","0.12",1),
("R-05","R-14","替代承接","0.22","0.08","0.14","0.11",1),("R-05","R-01","互补协同","0.16","0.05","0.18","0.13",1),
("R-06","R-15","互补协同","0.24","0.10","0.21","0.16",1),("R-06","R-02","互补协同","0.20","0.08","0.19","0.15",1),("R-06","R-01","替代承接","0.10","0.06","0.18","0.12",1),
("R-07","R-01","替代承接","0.16","0.06","0.17","0.08",1),("R-07","R-17","冲突竞争","0.18","0.04","0.12","0.05",1),
("R-08","R-03","替代承接","0.15","0.05","0.12","0.06",1),("R-08","R-11","冲突竞争","0.15","0.03","0.10","0.04",1),
("R-09","R-04","替代承接","0.18","0.06","0.13","0.09",1),("R-09","R-02","互补协同","0.14","0.05","0.17","0.12",1),("R-09","R-13","冲突竞争","0.12","0.02","0.10","0.04",1),("R-09","R-06","互补协同","0.10","0.02","0.19","0.15",1),("R-09","R-10","互补协同","0.10","0.02","0.19","0.16",1),
("R-10","R-02","互补协同","0.24","0.09","0.20","0.16",1),("R-10","R-15","替代承接","0.16","0.07","0.21","0.14",1),("R-10","R-01","互补协同","0.14","0.06","0.18","0.15",1),
("R-11","R-03","互补协同","0.20","0.07","0.16","0.15",1),("R-11","R-14","替代承接","0.14","0.05","0.14","0.10",1),
("R-12","R-16","替代承接","0.16","0.06","0.13","0.08",1),("R-12","R-01","互补协同","0.12","0.04","0.17","0.10",1),
("R-13","R-09","替代承接","0.14","0.05","0.11","0.06",1),("R-13","R-17","冲突竞争","0.14","0.03","0.09","0.04",1),("R-13","R-04","互补协同","0.12","0.03","0.13","0.12",1),("R-13","R-06","互补协同","0.08","0.02","0.19","0.15",1),
("R-14","R-05","替代承接","0.20","0.08","0.14","0.12",1),("R-14","R-10","互补协同","0.16","0.06","0.18","0.15",1),("R-14","R-01","互补协同","0.10","0.04","0.17","0.14",1),("R-14","R-06","互补协同","0.12","0.03","0.19","0.17",1),
("R-15","R-06","互补协同","0.22","0.10","0.20","0.17",1),("R-15","R-10","互补协同","0.16","0.07","0.20","0.16",1),("R-15","R-02","互补协同","0.12","0.03","0.20","0.18",1),
("R-16","R-12","替代承接","0.16","0.06","0.13","0.08",1),("R-16","R-02","互补协同","0.12","0.05","0.17","0.10",1),
("R-17","R-07","替代承接","0.14","0.05","0.12","0.06",1),("R-17","R-01","互补协同","0.12","0.04","0.16","0.09",1),
("R-18","R-08","替代承接","0.12","0.04","0.09","0.04",1),("R-18","R-11","冲突竞争","0.10","0.02","0.08","0.03",1),
]

HARD_CHECKS = [
 ("H1","合规资质有效","合规状态必须为有效"),
 ("H2","数据授权完整","用户数据与经营数据授权必须完整"),
 ("H3","重大处罚清零","重大平台处罚或监管处罚必须为0"),
 ("H4","履约红线达成","准时履约率≥85%且投诉率≤4%"),
 ("H5","排他冲突解除","排他或利益冲突状态必须为无"),
 ("H6","现金流红线","账期延长≤30天，或已提供增信"),
]
DECISION_ORDER = ["批准续约","有条件批准","重谈暂缓","退出评审"]
SCORE_BANDS = ["≥80","65-79.99","50-64.99","<50"]
ROUTES = {
 "批准续约":"渠道运营负责人标准路由",
 "有条件批准":"商务委员会增强路由",
 "重谈暂缓":"渠道战略复核会重谈路由",
 "退出评审":"渠道退出评审组退出路由",
}
SLA = {"批准续约":5,"有条件批准":8,"重谈暂缓":10,"退出评审":7}

SYN = {}
for row in SYNERGY_ROWS:
    source,target,typ,weight,mshare,rmargin,lift,active = row
    weight,mshare,rmargin,lift = D(weight),D(mshare),D(rmargin),D(lift)
    SYN.setdefault(source,[]).append(dict(target=target,type=typ,weight=weight,migration_share=mshare,receiving_margin=rmargin,joint_lift=lift,active=active))
SYN_SUMMARY = {}
for cid,rows in SYN.items():
    active_rows = [r for r in rows if r["active"] == 1]
    capture = sum((r["migration_share"] for r in active_rows), Decimal("0"))
    weight_total = sum((r["weight"] for r in active_rows), Decimal("0"))
    lift = sum((r["weight"]*r["joint_lift"] for r in active_rows), Decimal("0")) / weight_total if weight_total else Decimal("0")
    comp = sum(1 for r in active_rows if r["type"] == "互补协同")
    conflict = sum(1 for r in active_rows if r["type"] == "冲突竞争")
    coeff = sum((r["migration_share"]*r["receiving_margin"] for r in active_rows), Decimal("0"))
    mig_score = min(Decimal("60"), capture / Decimal("0.30") * Decimal("60"))
    lift_score = min(Decimal("25"), lift / Decimal("0.20") * Decimal("25"))
    comp_score = min(Decimal("15"), Decimal(comp) / Decimal("3") * Decimal("15"))
    conflict_penalty = Decimal(conflict) * Decimal("10")
    raw = score2(max(Decimal("0"), min(Decimal("100"), mig_score + lift_score + comp_score - conflict_penalty)))
    SYN_SUMMARY[cid] = dict(capture_rate=capture,interaction_weight=weight_total,weighted_lift=dp6(lift),complement_links=comp,
                            conflict_links=conflict,migration_coeff=coeff,migration_score=score2(mig_score),lift_score=score2(lift_score),
                            complement_score=score2(comp_score),conflict_penalty=conflict_penalty,synergy_raw=raw,active_relations=len(active_rows))

CHANNELS = {}
for row in CHANNEL_ROWS:
    (cid,name,typ,segment,gmv,yoy,refund,gm,ad,logi,cc,pc,cdays,pdays,cfixed,pfixed,ontime,complaint,strategic,
     compliance,data_auth,major_penalties,exclusivity,credit,deposit,exit_penalty,liquidation,migration_cost) = row
    gmv,yoy,refund,gm,ad,logi,cc,pc = D(gmv),D(yoy),D(refund),D(gm),D(ad),D(logi),D(cc),D(pc)
    cfixed,pfixed = money(cfixed),money(pfixed)
    deposit,exit_penalty,liquidation,migration_cost = money(deposit),money(exit_penalty),money(liquidation),money(migration_cost)
    net_sales = money(gmv * (Decimal("1") - refund))
    gross_profit = money(net_sales * gm)
    variable_cost = money(net_sales * (ad + logi))
    current_comm_amount = money(net_sales * cc)
    proposed_comm_amount = money(net_sales * pc)
    commission_increase = money(proposed_comm_amount - current_comm_amount)
    current_financing = money(net_sales / Decimal("365") * Decimal(cdays) * CAPITAL_COST)
    proposed_financing = money(net_sales / Decimal("365") * Decimal(pdays) * CAPITAL_COST)
    financing_increase = money(proposed_financing - current_financing)
    fixed_increase = money(pfixed - cfixed)
    current_contribution = gross_profit - current_comm_amount - variable_cost - current_financing - cfixed
    proposed_contribution = gross_profit - proposed_comm_amount - variable_cost - proposed_financing - pfixed
    contribution_change = money(proposed_contribution - current_contribution)
    margin_rate = dp6(proposed_contribution / net_sales)
    profitability = score2(max(Decimal("0"), min(Decimal("100"), margin_rate / TARGET_MARGIN * Decimal("100"))))
    growth = score2(max(Decimal("0"), min(Decimal("100"), (yoy + Decimal("0.10")) / Decimal("0.40") * Decimal("100"))))
    service = score2(max(Decimal("0"), min(Decimal("100"), D(ontime) * Decimal("100") - D(complaint) * Decimal("800"))))
    syn = SYN_SUMMARY[cid]
    total_score = score2(profitability*Decimal("0.30") + growth*Decimal("0.20") + service*Decimal("0.15") + Decimal(strategic)*Decimal("0.15") + syn["synergy_raw"]*Decimal("0.20"))
    hard = {
      "H1": compliance == "有效",
      "H2": data_auth == "完整",
      "H3": major_penalties == 0,
      "H4": D(ontime) >= Decimal("0.85") and D(complaint) <= Decimal("0.04"),
      "H5": exclusivity == "无",
      "H6": (pdays - cdays) <= 30 or credit == "已提供",
    }
    veto_hits = sum(1 for ok in hard.values() if not ok)
    migration_value = money(net_sales * syn["migration_coeff"])
    exit_value = money(migration_value + deposit - exit_penalty - liquidation - migration_cost)
    renewal_advantage = money(proposed_contribution - exit_value)
    if veto_hits > 0 or total_score < Decimal("50") or proposed_contribution <= 0 or exit_value - proposed_contribution >= EXIT_INVERSION_THRESHOLD:
        decision = "退出评审"
    elif total_score >= Decimal("80") and proposed_contribution > exit_value:
        decision = "批准续约"
    elif total_score >= Decimal("65") and proposed_contribution > exit_value:
        decision = "有条件批准"
    else:
        decision = "重谈暂缓"
    if total_score >= Decimal("80"): band = "≥80"
    elif total_score >= Decimal("65"): band = "65-79.99"
    elif total_score >= Decimal("50"): band = "50-64.99"
    else: band = "<50"
    m = dict(id=cid,name=name,type=typ,segment=segment,gmv=gmv,yoy_growth=yoy,refund_rate=refund,net_sales=net_sales,
      gross_margin_rate=gm,gross_profit=gross_profit,ad_ratio=ad,logistics_ratio=logi,variable_cost=variable_cost,
      current_comm_rate=cc,proposed_comm_rate=pc,current_comm_amount=current_comm_amount,proposed_comm_amount=proposed_comm_amount,
      commission_increase=commission_increase,current_days=cdays,proposed_days=pdays,day_change=pdays-cdays,
      current_financing_cost=current_financing,proposed_financing_cost=proposed_financing,financing_increase=financing_increase,
      current_fixed=cfixed,proposed_fixed=pfixed,fixed_increase=fixed_increase,current_contribution=current_contribution,
      proposed_contribution=proposed_contribution,contribution_change=contribution_change,proposed_margin_rate=margin_rate,
      on_time_rate=D(ontime),complaint_rate=D(complaint),strategic_raw=Decimal(strategic),profitability_raw=profitability,
      growth_raw=growth,service_raw=service,capture_rate=syn["capture_rate"],weighted_lift=syn["weighted_lift"],
      complement_links=syn["complement_links"],conflict_links=syn["conflict_links"],synergy_raw=syn["synergy_raw"],total_score=total_score,
      compliance_status=compliance,data_auth=data_auth,major_penalties=major_penalties,exclusivity_status=exclusivity,credit_support=credit,
      hard=hard,veto_hits=veto_hits,veto_flag=1 if veto_hits else 0,migration_coeff=syn["migration_coeff"],migration_value=migration_value,
      deposit=deposit,exit_penalty=exit_penalty,liquidation_loss=liquidation,migration_cost=migration_cost,exit_value=exit_value,
      renewal_advantage=renewal_advantage,decision=decision,route=ROUTES[decision],sla_days=SLA[decision],
      due_date=AS_OF+timedelta(days=SLA[decision]),score_band=band,economic_view="续约占优" if renewal_advantage >= 0 else "退出占优")
    constraint_flags = {
      "扣点复核": decision == "有条件批准" and (pc - cc) >= Decimal("0.005"),
      "账期监控": decision == "有条件批准" and (pdays - cdays) >= 5,
      "盈利修复": decision == "有条件批准" and margin_rate < TARGET_MARGIN,
      "协同试点": decision == "有条件批准" and syn["synergy_raw"] < Decimal("50"),
      "履约整改": decision == "有条件批准" and service < Decimal("85"),
    }
    m["constraint_flags"] = constraint_flags
    m["constraint_count"] = sum(1 for ok in constraint_flags.values() if ok)
    CHANNELS[cid] = m

MVALUES = list(CHANNELS.values())
CNT = Counter(m["decision"] for m in MVALUES)
BAND_CNT = Counter(m["score_band"] for m in MVALUES)
ROUTE_CNT = Counter(m["route"] for m in MVALUES)
ECON_CNT = Counter(m["economic_view"] for m in MVALUES)
HARD_PASS = {k:sum(1 for m in MVALUES if m["hard"][k]) for k,_n,_d in HARD_CHECKS}
HARD_FAIL = {k:len(MVALUES)-HARD_PASS[k] for k,_n,_d in HARD_CHECKS}
HARD_EVALS = len(MVALUES)*len(HARD_CHECKS)
HARD_PASS_TOTAL = sum(HARD_PASS.values())
HARD_FAIL_TOTAL = HARD_EVALS-HARD_PASS_TOTAL
VETO_HIT_TOTAL = sum(m["veto_hits"] for m in MVALUES)
VETO_AFFECTED = sum(m["veto_flag"] for m in MVALUES)
assert len(MVALUES) == 18 and len(SYNERGY_ROWS) == 49
assert {s:CNT[s] for s in DECISION_ORDER} == {"批准续约":7,"有条件批准":5,"重谈暂缓":3,"退出评审":3}
assert (HARD_EVALS,HARD_PASS_TOTAL,HARD_FAIL_TOTAL,VETO_HIT_TOTAL,VETO_AFFECTED) == (108,103,5,5,3)
assert {s:BAND_CNT[s] for s in SCORE_BANDS} == {"≥80":7,"65-79.99":6,"50-64.99":3,"<50":2}

TOT = {}
for key in ["gmv","net_sales","gross_profit","variable_cost","current_comm_amount","proposed_comm_amount","commission_increase",
            "current_financing_cost","proposed_financing_cost","financing_increase","current_fixed","proposed_fixed","fixed_increase",
            "current_contribution","proposed_contribution","contribution_change","migration_value","deposit","exit_penalty",
            "liquidation_loss","migration_cost","exit_value","renewal_advantage"]:
    TOT[key] = sum((m[key] for m in MVALUES), Decimal("0"))
SCORES = [m["total_score"] for m in MVALUES]
SCORE_AVG = sum(SCORES)/Decimal(len(SCORES))
SCORE_MIN, SCORE_MAX = min(SCORES), max(SCORES)
SCORE_MEAN_F = float(SCORE_AVG)
SCORE_STDEV = Decimal(str((sum((float(x)-SCORE_MEAN_F)**2 for x in SCORES)/(len(SCORES)-1))**0.5))
AVG_CAPTURE = sum((m["capture_rate"] for m in MVALUES), Decimal("0")) / Decimal(len(MVALUES))
AVG_SYNERGY = sum((m["synergy_raw"] for m in MVALUES), Decimal("0")) / Decimal(len(MVALUES))
REL_TYPE_CNT = Counter(r[2] for r in SYNERGY_ROWS)
CONSTRAINT_COUNT = sum(m["constraint_count"] for m in MVALUES)
CLOSURE = {
 "decision_count":sum(CNT.values())-len(MVALUES),
 "score_band_count":sum(BAND_CNT.values())-len(MVALUES),
 "hard_evaluations":HARD_PASS_TOTAL+HARD_FAIL_TOTAL-HARD_EVALS,
 "hard_pass_cross":sum(HARD_PASS.values())-HARD_PASS_TOTAL,
 "cost_bridge":TOT["contribution_change"]+TOT["commission_increase"]+TOT["financing_increase"]+TOT["fixed_increase"],
 "exit_bridge":TOT["migration_value"]+TOT["deposit"]-TOT["exit_penalty"]-TOT["liquidation_loss"]-TOT["migration_cost"]-TOT["exit_value"],
 "advantage_bridge":TOT["proposed_contribution"]-TOT["exit_value"]-TOT["renewal_advantage"],
 "relation_type_count":sum(REL_TYPE_CNT.values())-len(SYNERGY_ROWS),
}
assert all(v == 0 for v in CLOSURE.values()), CLOSURE

CONSTRAINT_META = {
 "扣点复核":("商务拓展代表",180,"扣点涨幅达到50bp，6个月复核；净贡献率低于15%即恢复原扣点或重新审批"),
 "账期监控":("渠道运营专员",30,"账期延长达到5天，30天内提交月度回款预测；逾期率超过2%即触发复审"),
 "盈利修复":("渠道战略分析师",90,"90天内将净贡献率修复至15%以上，否则暂停追加资源投入"),
 "协同试点":("渠道拓展经理",180,"纳入跨渠道协同试点；连续两季协同评分低于50不得追加预算"),
 "履约整改":("渠道运营专员",60,"60天内完成准时履约率和投诉率整改，复核服务评分达到85以上"),
}
CONSTRAINTS = []
for m in MVALUES:
    if m["decision"] != "有条件批准":
        continue
    for typ in ["扣点复核","账期监控","盈利修复","协同试点","履约整改"]:
        if not m["constraint_flags"][typ]:
            continue
        owner,offset,text = CONSTRAINT_META[typ]
        CONSTRAINTS.append(dict(id=f"C-{len(CONSTRAINTS)+1:02d}",channel_id=m["id"],channel_name=m["name"],decision=m["decision"],type=typ,
                                content=text,owner=owner,due_offset=offset,due_date=AS_OF+timedelta(days=offset),status="待执行",
                                trigger={"扣点复核":f"扣点上调{pct6(m['proposed_comm_rate']-m['current_comm_rate'])}",
                                         "账期监控":f"账期延长{m['day_change']}天",
                                         "盈利修复":f"净贡献率{pct6(m['proposed_margin_rate'])}低于15%",
                                         "协同试点":f"协同评分{m['synergy_raw']:.2f}低于50",
                                         "履约整改":f"服务评分{m['service_raw']:.2f}低于85"}[typ]))
CONSTRAINT_TYPE_CNT = Counter(c["type"] for c in CONSTRAINTS)
assert len(CONSTRAINTS) == CONSTRAINT_COUNT == 20
assert sum(CONSTRAINT_TYPE_CNT.values()) == CONSTRAINT_COUNT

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
sheet_table(wb,"审批任务书",f"{ENTITY} · 存量渠道续约与条件变更审批任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（品牌：{ENTITY}）"],["批次","2027年度存量线上渠道续约与条件变更批次"],["评估截止日","2026-11-30"],["现合同到期日","2026-12-31"],["新约生效日","2027-01-01"],
 ["对象","18个存量线上/分销渠道；不含新平台入驻，不含KA线下连锁"],["输出","存量渠道续约与条件变更审批报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"评分模型",f"{ENTITY} · 渠道续约审批评分模型",["维度","权重","计算口径"],[
 ["盈利影响","30%","拟议净贡献率/15%×100，0~100封顶"],["增长动能","20%","(GMV同比+10%)/40%×100，0~100封顶"],["履约服务","15%","准时履约率×100-投诉率×800，0~100封顶"],["战略匹配","15%","渠道战略评估原始分，0~100"],["协同贡献","20%","迁移承接分(≤60)+联合营销分(≤25)+互补链接分(≤15)-冲突惩罚"],
 ["总分","100%","五维加权，ROUND_HALF_UP保留2位"],["目标净贡献率","15%","盈利影响满分锚点"]],[20,12,100])
sheet_table(wb,"否决与路由",f"{ENTITY} · 硬性否决、决策分档与审批路由",["规则","口径","路由/SLA"],[
 ["硬性否决","H1~H6任一未通过即退出评审；不因高分豁免","渠道退出评审组/7天"],
 ["批准续约","无否决，总分≥80且拟议净贡献>退出价值","渠道运营负责人/5天"],
 ["有条件批准","无否决，总分65~79.99且拟议净贡献>退出价值","商务委员会/8天"],
 ["重谈暂缓","无否决但总分50~64.99，或高分经济倒挂未达退出阈值","渠道战略复核会/10天"],
 ["退出评审","硬性否决、总分<50、拟议净贡献≤0，或退出价值倒挂≥500000元","渠道退出评审组/7天"],
 ["区隔","本题只处理存量续约与条件变更；新平台入驻批量、KA线下连锁进场另有题目","范围约束"]],[20,88,34])
wb.save(os.path.join(ATT,"附件01_续约审批任务书与评分规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"续约条件台账",f"{ENTITY} · 18个存量渠道续约条件台账",["渠道ID","渠道名称","渠道类型","客群定位","当前扣点","拟议扣点","扣点变化bp","当前账期天数","拟议账期天数","账期变化","当前固定费","拟议固定费","固定费变化"],
 [[m["id"],m["name"],m["type"],m["segment"],float(m["current_comm_rate"]),float(m["proposed_comm_rate"]),float((m["proposed_comm_rate"]-m["current_comm_rate"])*10000),m["current_days"],m["proposed_days"],m["day_change"],float(m["current_fixed"]),float(m["proposed_fixed"]),float(m["fixed_increase"])] for m in MVALUES],
 [12,20,16,22,12,12,12,14,14,12,14,14,14],{5:PCT6,6:PCT6,7:NUM2,8:INT,9:INT,10:INT,11:NUM2,12:NUM2,13:NUM2},
 ["扣点变化bp=(拟议扣点-当前扣点)×10000；账期变化按自然日计算。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 续约条件字段口径",["字段","说明"],[
 ["当前扣点/拟议扣点","按净销售额计提的平台扣点"],["账期天数","平台确认销售后向品牌回款的自然日账期"],["固定费","年度框架、技术服务或资源包固定费用"],["渠道范围","均为已有合作渠道，不是新入驻候选平台，也不是KA线下连锁"]],[24,104])
wb.save(os.path.join(ATT,"附件02_存量渠道续约条件台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"经营绩效台账",f"{ENTITY} · 近12个月经营绩效与成本台账",["渠道ID","GMV","退款率","净销售毛利率","广告费率","物流补贴率","GMV同比","准时履约率","投诉率","战略匹配原始分"],
 [[m["id"],float(m["gmv"]),float(m["refund_rate"]),float(m["gross_margin_rate"]),float(m["ad_ratio"]),float(m["logistics_ratio"]),float(m["yoy_growth"]),float(m["on_time_rate"]),float(m["complaint_rate"]),float(m["strategic_raw"])] for m in MVALUES],
 [12,16,12,14,12,14,12,14,12,16],{2:NUM2,3:PCT6,4:PCT6,5:PCT6,6:PCT6,7:PCT6,8:PCT6,9:PCT6,10:NUM2},
 [f"经营窗口：{PERIOD_START.isoformat()}至{AS_OF.isoformat()}；净销售额=GMV×(1-退款率)。"])
sheet_table(wb,"资金参数",f"{ENTITY} · 资金占用测算参数",["参数","值","说明"],[
 ["年化资金成本",float(CAPITAL_COST),"用于账期变化的资金占用成本测算"],["目标净贡献率",float(TARGET_MARGIN),"盈利影响满分锚点"],["退出倒挂阈值",float(EXIT_INVERSION_THRESHOLD),"退出价值高于拟议净贡献达到该金额即触发退出评审"],["金额舍入","Decimal+ROUND_HALF_UP，2位","所有金额分项先保留2位再桥接"]],[24,18,86],None,
 ["资金成本=净销售额/365×账期天数×年化资金成本。"])
wb.save(os.path.join(ATT,"附件03_经营绩效与资金参数台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"协同关系矩阵",f"{ENTITY} · 渠道组合协同与迁移承接矩阵",["源渠道","目标渠道","关系类型","交互权重","迁移承接占比","承接方净贡献率","联合营销提升","活跃标记"],
 [[r[0],r[1],r[2],float(D(r[3])),float(D(r[4])),float(D(r[5])),float(D(r[6])),r[7]] for r in SYNERGY_ROWS],
 [12,12,14,12,14,16,14,10],{4:PCT6,5:PCT6,6:PCT6,7:PCT6,8:INT},
 ["迁移承接占比指源渠道退出后，可由目标渠道承接的源渠道净销售额比例；联合营销提升用于协同评分。"])
sheet_table(wb,"协同计分口径",f"{ENTITY} · 渠道组合协同计分口径",["组件","上限","计算口径"],[
 ["迁移承接分","60","迁移承接率/30%×60"],["联合营销分","25","交互加权联合营销提升/20%×25"],["互补链接分","15","互补协同链接数/3×15"],["冲突惩罚","不限项数","冲突竞争链接数×10，作为扣减"],["协同评分","100","组件合计，下限0、上限100"]],[24,12,86])
wb.save(os.path.join(ATT,"附件04_渠道组合协同矩阵.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"否决核查台账",f"{ENTITY} · 硬性否决输入台账",["渠道ID","合规状态","数据授权","重大处罚数","排他冲突","增信状态","当前账期","拟议账期","准时履约率","投诉率"],
 [[m["id"],m["compliance_status"],m["data_auth"],m["major_penalties"],m["exclusivity_status"],m["credit_support"],m["current_days"],m["proposed_days"],float(m["on_time_rate"]),float(m["complaint_rate"])] for m in MVALUES],
 [12,12,12,12,12,12,12,12,14,12],{3:INT,7:INT,8:INT,9:PCT6,10:PCT6},
 ["H1~H6逐项判定；任一未通过即触发退出评审，不能因总分较高豁免。"])
sheet_table(wb,"退出参数台账",f"{ENTITY} · 退出对比一次性参数",["渠道ID","可回收保证金","退出违约金","库存清理损失","迁移执行成本","合同到期日"],
 [[m["id"],float(m["deposit"]),float(m["exit_penalty"]),float(m["liquidation_loss"]),float(m["migration_cost"]),CONTRACT_END] for m in MVALUES],
 [12,16,16,16,16,14],{2:NUM2,3:NUM2,4:NUM2,5:NUM2,6:"yyyy-mm-dd"},
 ["退出价值=迁移承接价值+可回收保证金-退出违约金-库存清理损失-迁移执行成本。"])
sheet_table(wb,"否决规则",f"{ENTITY} · 硬性否决六项规则",["编号","名称","执行口径"],[list(x) for x in HARD_CHECKS],[12,22,96])
wb.save(os.path.join(ATT,"附件05_硬性否决与退出对比参数.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="审批结论总览"
ws.cell(1,1,f"{ENTITY} · 存量渠道续约与条件变更审批报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"评估截止日",AS_OF,"yyyy-mm-dd"),(4,"现合同到期日",CONTRACT_END,"yyyy-mm-dd"),(5,"新约生效日",RENEWAL_START,"yyyy-mm-dd"),
 (6,"年化资金成本",float(CAPITAL_COST),PCT6),(7,"目标净贡献率",float(TARGET_MARGIN),PCT6),(8,"退出倒挂阈值",float(EXIT_INVERSION_THRESHOLD),NUM2),(9,"审批渠道数",CHANNEL_TOTAL,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["审批渠道数",("=COUNTA('渠道逐项审批'!A4:A21)",18),"存量渠道续约批次"],
 ["近12月GMV",("=SUM('渠道逐项审批'!E4:E21)",float(TOT["gmv"])),"附件03经营绩效台账"],
 ["净销售额",("=SUM('渠道逐项审批'!G4:G21)",float(TOT["net_sales"])),"GMV扣除退款"],
 ["现行净贡献",("=SUM('渠道逐项审批'!AA4:AA21)",float(TOT["current_contribution"])),"当前扣点与账期"],
 ["拟议净贡献",("=SUM('渠道逐项审批'!AB4:AB21)",float(TOT["proposed_contribution"])),"条件变更后"],
 ["净贡献变化",("=SUM('渠道逐项审批'!AC4:AC21)",float(TOT["contribution_change"])),"拟议-现行"],
 ["扣点增量成本",("=SUM('渠道逐项审批'!Q4:Q21)",float(TOT["commission_increase"])),"扣点上调影响"],
 ["账期资金增量成本",("=SUM('渠道逐项审批'!W4:W21)",float(TOT["financing_increase"])),"账期延长资金占用"],
 ["固定费增量成本",("=SUM('渠道逐项审批'!Z4:Z21)",float(TOT["fixed_increase"])),"年度固定费变化"],
 ["增量成本闭合差",("=ROUND(B18+B19+B20+B17,2)",0),"扣点+账期+固定费+净贡献变化=0"],
 ["批准续约",('=COUNTIF(\'渠道逐项审批\'!BM4:BM21,"批准续约")',CNT["批准续约"]),"标准路由"],
 ["有条件批准",('=COUNTIF(\'渠道逐项审批\'!BM4:BM21,"有条件批准")',CNT["有条件批准"]),"增强路由"],
 ["重谈暂缓",('=COUNTIF(\'渠道逐项审批\'!BM4:BM21,"重谈暂缓")',CNT["重谈暂缓"]),"重谈路由"],
 ["退出评审",('=COUNTIF(\'渠道逐项审批\'!BM4:BM21,"退出评审")',CNT["退出评审"]),"退出路由"],
 ["决策合计",("=SUM(B22:B25)",18),"四类互斥"],
 ["硬性核查项",("=COUNTA('渠道逐项审批'!AW4:BB21)",HARD_EVALS),"18渠道×6项"],
 ["否决命中次数",("=SUM('渠道逐项审批'!BC4:BC21)",VETO_HIT_TOTAL),"H1~H6未通过次数"],
 ["否决影响渠道",("=SUM('渠道逐项审批'!BD4:BD21)",VETO_AFFECTED),"任一未通过即影响"],
 ["约束条数",("=SUM('渠道逐项审批'!BQ4:BQ21)",CONSTRAINT_COUNT),"有条件批准约束"],
 ["协同关系数",("=COUNTA('渠道协同分析'!A4:A52)",len(SYNERGY_ROWS)),"渠道组合矩阵"],
 ["平均迁移承接率",("=AVERAGE('渠道逐项审批'!AL4:AL21)",float(AVG_CAPTURE)),"方向性承接率均值"],
]
for i,row in enumerate(overview,12):
    fmt = PCT6 if i==32 else NUM2 if i in (13,14,15,16,17,18,19,20,21) else INT if i!=12 or True else None
    if i in (22,23,24,25,26,27,28,29,30,31): fmt=INT
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=fmt if j==2 else None)
autowidth(ws,[28,34,58]); wrap_all(ws,1)

# Synergy evidence and scoring sheet.
ws=wb.create_sheet("渠道协同分析")
sh=["源渠道","目标渠道","关系类型","交互权重","迁移承接占比","承接方净贡献率","联合营销提升","活跃标记","加权提升组件","迁移价值系数组件"]
ws.cell(1,1,f"{ENTITY} · 渠道组合协同矩阵复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,r in enumerate(SYNERGY_ROWS):
    row=idx+4; snap=40+idx
    src,target,typ,weight,mshare,rmargin,lift,active=r
    base=[src,target,typ,float(D(weight)),float(D(mshare)),float(D(rmargin)),float(D(lift)),active]
    vals=[]
    for col,val in enumerate(base,1):
        vals.append((f"='审批说明'!{get_column_letter(col)}{snap}",val))
    vals += [
      (f'=ROUND(D{row}*G{row}*H{row},8)',float(D(weight)*D(lift)*D(active))),
      (f'=ROUND(E{row}*F{row}*H{row},8)',float(D(mshare)*D(rmargin)*D(active)))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (4,5,6,7) else INT if j==8 else '0.00000000' if j in (9,10) else None)
put(ws,54,1,"按源渠道汇总",bold=True); ws.merge_cells("A54:M54")
sum_headers=["渠道ID","迁移承接率","交互权重合计","加权联合营销提升","互补链接数","冲突链接数","迁移价值系数","迁移承接分","联合营销分","互补链接分","冲突惩罚","协同评分","活跃关系数"]
for j,h in enumerate(sum_headers,1): put(ws,55,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+56; syn=SYN_SUMMARY[m["id"]]
    vals=[m["id"],
      (f'=SUMIFS($E$4:$E$52,$A$4:$A$52,A{row},$H$4:$H$52,1)',float(syn["capture_rate"])),
      (f'=SUMIFS($D$4:$D$52,$A$4:$A$52,A{row},$H$4:$H$52,1)',float(syn["interaction_weight"])),
      (f'=ROUND(IF(C{row}=0,0,SUMIFS($I$4:$I$52,$A$4:$A$52,A{row},$H$4:$H$52,1)/C{row}),6)',float(syn["weighted_lift"])),
      (f'=COUNTIFS($A$4:$A$52,A{row},$C$4:$C$52,"互补协同",$H$4:$H$52,1)',syn["complement_links"]),
      (f'=COUNTIFS($A$4:$A$52,A{row},$C$4:$C$52,"冲突竞争",$H$4:$H$52,1)',syn["conflict_links"]),
      (f'=ROUND(SUMIFS($J$4:$J$52,$A$4:$A$52,A{row},$H$4:$H$52,1),8)',float(syn["migration_coeff"])),
      (f'=ROUND(MIN(60,B{row}/0.3*60),2)',float(syn["migration_score"])),
      (f'=ROUND(MIN(25,D{row}/0.2*25),2)',float(syn["lift_score"])),
      (f'=ROUND(MIN(15,E{row}/3*15),2)',float(syn["complement_score"])),
      (f'=F{row}*10',float(syn["conflict_penalty"])),
      (f'=ROUND(MAX(0,MIN(100,H{row}+I{row}+J{row}-K{row})),2)',float(syn["synergy_raw"])),
      (f'=COUNTIFS($A$4:$A$52,A{row},$H$4:$H$52,1)',syn["active_relations"])]
    fmts={2:PCT6,3:PCT6,4:PCT6,5:INT,6:INT,7:'0.00000000',8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,76,1,"矩阵闭合校验",bold=True); ws.merge_cells("A76:F76")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,77,j,h,bold=True,fill=HDR)
schecks=[
 ("关系总数","=COUNTA(A4:A52)",len(SYNERGY_ROWS),f"={len(SYNERGY_ROWS)}",len(SYNERGY_ROWS),"矩阵行数闭合"),
 ("活跃关系数","=SUM(H4:H52)",len(SYNERGY_ROWS),f"={len(SYNERGY_ROWS)}",len(SYNERGY_ROWS),"全部处于活跃状态"),
 ("互补链接","=COUNTIF(C4:C52,\"互补协同\")",REL_TYPE_CNT["互补协同"],"=27",27,"关系类型拆分"),
 ("替代承接","=COUNTIF(C4:C52,\"替代承接\")",REL_TYPE_CNT["替代承接"],"=17",17,"关系类型拆分"),
 ("冲突竞争","=COUNTIF(C4:C52,\"冲突竞争\")",REL_TYPE_CNT["冲突竞争"],"=5",5,"关系类型拆分"),
 ("汇总渠道数","=COUNTA(A56:A73)",18,"=18",18,"18个源渠道")]
for row,(name,lf,lv,rf,rv,note) in enumerate(schecks,78):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,14,12,14,16,14,10,16,18,16,14,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Main approval detail sheet. Column positions are contractual for all downstream sheets.
ws=wb.create_sheet("渠道逐项审批")
detail_headers=["渠道ID","渠道名称","渠道类型","客群定位","GMV","退款率","净销售额","毛利率","毛利润","广告费率","物流补贴率","变动运营成本","当前扣点","拟议扣点","当前扣点金额","拟议扣点金额","扣点增量","当前账期","拟议账期","账期变化","当前资金成本","拟议资金成本","资金成本增量","当前固定费","拟议固定费","固定费增量","现行净贡献","拟议净贡献","净贡献变化","拟议净贡献率","GMV同比","准时履约率","投诉率","战略匹配分","盈利影响分","增长动能分","履约服务分","迁移承接率","加权联合提升","互补链接数","冲突链接数","协同评分","综合总分","合规状态","数据授权","重大处罚数","排他冲突","增信状态","H1合规资质","H2数据授权","H3重大处罚","H4履约红线","H5排他冲突","H6现金红线","否决命中数","否决影响标记","迁移价值系数","迁移承接价值","可回收保证金","退出违约金","库存清理损失","迁移执行成本","退出价值","续约净优势","审批结论","审批路由","SLA天数","审批截止日","约束条数","分数档","经济判断"]
assert len(detail_headers)==71
ws.cell(1,1,f"{ENTITY} · 18个存量渠道续约逐项审批").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(detail_headers))
for j,h in enumerate(detail_headers,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'审批说明'!$A$17:$AB$34"
SYNSUM="'渠道协同分析'!$A$56:$M$73"
for row,m in enumerate(MVALUES,4):
    vals=[
      m["id"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},2,FALSE),"")',m["name"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},3,FALSE),"")',m["type"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},4,FALSE),"")',m["segment"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},5,FALSE),0)',float(m["gmv"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},6,FALSE),0)',float(m["refund_rate"])),
      (f'=ROUND(E{row}*(1-F{row}),2)',float(m["net_sales"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},7,FALSE),0)',float(m["gross_margin_rate"])),
      (f'=ROUND(G{row}*H{row},2)',float(m["gross_profit"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},8,FALSE),0)',float(m["ad_ratio"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},9,FALSE),0)',float(m["logistics_ratio"])),
      (f'=ROUND(G{row}*(J{row}+K{row}),2)',float(m["variable_cost"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},10,FALSE),0)',float(m["current_comm_rate"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},11,FALSE),0)',float(m["proposed_comm_rate"])),
      (f'=ROUND(G{row}*M{row},2)',float(m["current_comm_amount"])),
      (f'=ROUND(G{row}*N{row},2)',float(m["proposed_comm_amount"])),
      (f'=ROUND(P{row}-O{row},2)',float(m["commission_increase"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},12,FALSE),0)',m["current_days"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},13,FALSE),0)',m["proposed_days"]),
      (f'=S{row}-R{row}',m["day_change"]),
      (f'=ROUND(G{row}/365*R{row}*\'审批结论总览\'!$B$6,2)',float(m["current_financing_cost"])),
      (f'=ROUND(G{row}/365*S{row}*\'审批结论总览\'!$B$6,2)',float(m["proposed_financing_cost"])),
      (f'=ROUND(V{row}-U{row},2)',float(m["financing_increase"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},14,FALSE),0)',float(m["current_fixed"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},15,FALSE),0)',float(m["proposed_fixed"])),
      (f'=ROUND(Y{row}-X{row},2)',float(m["fixed_increase"])),
      (f'=ROUND(I{row}-O{row}-L{row}-U{row}-X{row},2)',float(m["current_contribution"])),
      (f'=ROUND(I{row}-P{row}-L{row}-V{row}-Y{row},2)',float(m["proposed_contribution"])),
      (f'=ROUND(AB{row}-AA{row},2)',float(m["contribution_change"])),
      (f'=ROUND(AB{row}/G{row},6)',float(m["proposed_margin_rate"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},16,FALSE),0)',float(m["yoy_growth"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},17,FALSE),0)',float(m["on_time_rate"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},18,FALSE),0)',float(m["complaint_rate"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},19,FALSE),0)',float(m["strategic_raw"])),
      (f'=ROUND(MIN(100,MAX(0,AD{row}/\'审批结论总览\'!$B$7*100)),2)',float(m["profitability_raw"])),
      (f'=ROUND(MIN(100,MAX(0,(AE{row}+0.1)/0.4*100)),2)',float(m["growth_raw"])),
      (f'=ROUND(MIN(100,MAX(0,AF{row}*100-AG{row}*800)),2)',float(m["service_raw"])),
      (f'=IFERROR(VLOOKUP(A{row},{SYNSUM},2,FALSE),0)',float(m["capture_rate"])),
      (f'=IFERROR(VLOOKUP(A{row},{SYNSUM},4,FALSE),0)',float(m["weighted_lift"])),
      (f'=IFERROR(VLOOKUP(A{row},{SYNSUM},5,FALSE),0)',m["complement_links"]),
      (f'=IFERROR(VLOOKUP(A{row},{SYNSUM},6,FALSE),0)',m["conflict_links"]),
      (f'=IFERROR(VLOOKUP(A{row},{SYNSUM},12,FALSE),0)',float(m["synergy_raw"])),
      (f'=ROUND(AI{row}*0.3+AJ{row}*0.2+AK{row}*0.15+AH{row}*0.15+AP{row}*0.2,2)',float(m["total_score"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},20,FALSE),"")',m["compliance_status"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},21,FALSE),"")',m["data_auth"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},22,FALSE),0)',m["major_penalties"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},23,FALSE),"")',m["exclusivity_status"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},24,FALSE),"")',m["credit_support"]),
      (f'=IF(AR{row}="有效","通过","未通过")',"通过" if m["hard"]["H1"] else "未通过"),
      (f'=IF(AS{row}="完整","通过","未通过")',"通过" if m["hard"]["H2"] else "未通过"),
      (f'=IF(AT{row}=0,"通过","未通过")',"通过" if m["hard"]["H3"] else "未通过"),
      (f'=IF(AND(AF{row}>=0.85,AG{row}<=0.04),"通过","未通过")',"通过" if m["hard"]["H4"] else "未通过"),
      (f'=IF(AU{row}="无","通过","未通过")',"通过" if m["hard"]["H5"] else "未通过"),
      (f'=IF(OR(T{row}<=30,AV{row}="已提供"),"通过","未通过")',"通过" if m["hard"]["H6"] else "未通过"),
      (f'=COUNTIF(AW{row}:BB{row},"未通过")',m["veto_hits"]),
      (f'=IF(BC{row}>0,1,0)',m["veto_flag"]),
      (f'=IFERROR(VLOOKUP(A{row},{SYNSUM},7,FALSE),0)',float(m["migration_coeff"])),
      (f'=ROUND(G{row}*BE{row},2)',float(m["migration_value"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},25,FALSE),0)',float(m["deposit"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},26,FALSE),0)',float(m["exit_penalty"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},27,FALSE),0)',float(m["liquidation_loss"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},28,FALSE),0)',float(m["migration_cost"])),
      (f'=ROUND(BF{row}+BG{row}-BH{row}-BI{row}-BJ{row},2)',float(m["exit_value"])),
      (f'=ROUND(AB{row}-BK{row},2)',float(m["renewal_advantage"])),
      (f'=IF(BC{row}>0,"退出评审",IF(OR(AQ{row}<50,AB{row}<=0,BK{row}-AB{row}>=\'审批结论总览\'!$B$8),"退出评审",IF(AND(AQ{row}>=80,AB{row}>BK{row}),"批准续约",IF(AND(AQ{row}>=65,AB{row}>BK{row}),"有条件批准","重谈暂缓"))))',m["decision"]),
      (f'=IF(BM{row}="批准续约","{ROUTES["批准续约"]}",IF(BM{row}="有条件批准","{ROUTES["有条件批准"]}",IF(BM{row}="重谈暂缓","{ROUTES["重谈暂缓"]}","{ROUTES["退出评审"]}")))',m["route"]),
      (f'=IF(BM{row}="批准续约",5,IF(BM{row}="有条件批准",8,IF(BM{row}="重谈暂缓",10,7)))',m["sla_days"]),
      (f"='审批结论总览'!$B$3+BO{row}",float(to_excel(m["due_date"]))),
      (f'=IF(BM{row}<>"有条件批准",0,IF(N{row}-M{row}>=0.005,1,0)+IF(T{row}>=5,1,0)+IF(AD{row}<0.15,1,0)+IF(AP{row}<50,1,0)+IF(AK{row}<85,1,0))',m["constraint_count"]),
      (f'=IF(AQ{row}>=80,"≥80",IF(AQ{row}>=65,"65-79.99",IF(AQ{row}>=50,"50-64.99","<50")))',m["score_band"]),
      (f'=IF(BL{row}>=0,"续约占优","退出占优")',m["economic_view"])]
    assert len(vals)==71,(len(vals),m["id"])
    money_cols={5,7,9,12,15,16,17,21,22,23,24,25,26,27,28,29,58,59,60,61,62,63,64}
    pct_cols={6,8,10,11,13,14,30,31,32,33,38,39,57}
    int_cols={18,19,20,34,35,36,37,40,41,42,43,46,55,56,67,69}
    fmts={}
    for c in money_cols: fmts[c]=NUM2
    for c in pct_cols: fmts[c]=PCT6
    for c in int_cols: fmts[c]=NUM2 if c in (35,36,37,42,43) else INT
    fmts[68]="yyyy-mm-dd"
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
widths=[12,20,16,22,14,10,14,10,14,10,12,14,10,10,14,14,14,10,10,10,14,14,14,14,14,12,14,14,14,14,10,12,10,12,12,12,12,12,12,10,10,12,12,12,12,12,12,12,14,14,14,14,14,14,12,12,14,14,14,14,14,14,14,14,16,26,10,14,10,10,12]
autowidth(ws,widths); wrap_all(ws,1); ws.freeze_panes="A4"

# Condition-change measurement sheet.
ws=wb.create_sheet("条件变更测算")
ch=["渠道ID","渠道名称","净销售额","当前扣点","拟议扣点","扣点变化","当前扣点金额","拟议扣点金额","扣点增量成本","当前账期","拟议账期","账期变化","当前资金成本","拟议资金成本","资金成本增量","当前固定费","拟议固定费","固定费增量","增量成本合计","现行净贡献","拟议净贡献","净贡献变化","桥接差异"]
ws.cell(1,1,f"{ENTITY} · 扣点与账期变化影响测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+4
    refs=["A","B","G","M","N",None,"O","P","Q","R","S","T","U","V","W","X","Y","Z",None,"AA","AB","AC",None]
    vals=[]
    static_expect=[m["id"],m["name"],float(m["net_sales"]),float(m["current_comm_rate"]),float(m["proposed_comm_rate"]),None,float(m["current_comm_amount"]),float(m["proposed_comm_amount"]),float(m["commission_increase"]),m["current_days"],m["proposed_days"],m["day_change"],float(m["current_financing_cost"]),float(m["proposed_financing_cost"]),float(m["financing_increase"]),float(m["current_fixed"]),float(m["proposed_fixed"]),float(m["fixed_increase"]),None,float(m["current_contribution"]),float(m["proposed_contribution"]),float(m["contribution_change"]),None]
    for col,(src,exp) in enumerate(zip(refs,static_expect),1):
        if col==6:
            vals.append((f'=ROUND(E{row}-D{row},6)',float(dp6(m["proposed_comm_rate"]-m["current_comm_rate"]))))
        elif col==19:
            vals.append((f'=ROUND(I{row}+O{row}+R{row},2)',float(m["commission_increase"]+m["financing_increase"]+m["fixed_increase"])))
        elif col==23:
            vals.append((f'=ROUND(V{row}+S{row},2)',0))
        else:
            vals.append((f"='渠道逐项审批'!{src}{row}",exp))
    fmts={3:NUM2,4:PCT6,5:PCT6,6:PCT6,7:NUM2,8:NUM2,9:NUM2,10:INT,11:INT,12:INT,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:NUM2,20:NUM2,21:NUM2,22:NUM2,23:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,22,1,"合计",bold=True)
for col,key in [(3,"net_sales"),(7,"current_comm_amount"),(8,"proposed_comm_amount"),(9,"commission_increase"),(13,"current_financing_cost"),(14,"proposed_financing_cost"),(15,"financing_increase"),(16,"current_fixed"),(17,"proposed_fixed"),(18,"fixed_increase"),(20,"current_contribution"),(21,"proposed_contribution"),(22,"contribution_change")]:
    L=get_column_letter(col); put(ws,22,col,(f"=SUM({L}4:{L}21)",float(TOT[key])),fmt=NUM2,bold=True)
put(ws,22,19,("=ROUND(I22+O22+R22,2)",float(TOT["commission_increase"]+TOT["financing_increase"]+TOT["fixed_increase"])),fmt=NUM2,bold=True)
put(ws,22,23,("=ROUND(V22+S22,2)",0),fmt=NUM2,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
cchecks=[
 ("扣点分项闭合","=H22-G22",float(TOT["commission_increase"]),"=I22",float(TOT["commission_increase"]),"拟议扣点金额-当前扣点金额=扣点增量"),
 ("账期分项闭合","=N22-M22",float(TOT["financing_increase"]),"=O22",float(TOT["financing_increase"]),"拟议资金成本-当前资金成本=资金增量"),
 ("固定费闭合","=Q22-P22",float(TOT["fixed_increase"]),"=R22",float(TOT["fixed_increase"]),"拟议固定费-当前固定费=固定费增量"),
 ("净贡献桥接","=U22-T22",float(TOT["contribution_change"]),"=V22",float(TOT["contribution_change"]),"拟议净贡献-现行净贡献=净贡献变化"),
 ("增量成本桥接","=S22",float(-TOT["contribution_change"]),"=-V22",float(-TOT["contribution_change"]),"三项增量成本=-净贡献变化"),
 ("逐行桥接差异","=SUM(W4:W21)",0,"=0",0,"每行V+S=0")]
for row,(name,lf,lv,rf,rv,note) in enumerate(cchecks,26):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,20,14,10,10,12,14,14,14,10,10,10,14,14,14,14,14,14,14,14,14,14,12]); wrap_all(ws,1)

# Renewal-versus-exit comparison sheet.
ws=wb.create_sheet("续约退出对比")
xh=["渠道ID","渠道名称","净销售额","拟议净贡献","迁移价值系数","迁移承接价值","可回收保证金","退出违约金","库存清理损失","迁移执行成本","退出价值","续约净优势","优势率","经济判断","审批结论"]
ws.cell(1,1,f"{ENTITY} · 续约与退出价值对比").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(xh))
for j,h in enumerate(xh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+4
    vals=[
      (f"='渠道逐项审批'!A{row}",m["id"]),(f"='渠道逐项审批'!B{row}",m["name"]),(f"='渠道逐项审批'!G{row}",float(m["net_sales"])),
      (f"='渠道逐项审批'!AB{row}",float(m["proposed_contribution"])),(f"='渠道逐项审批'!BE{row}",float(m["migration_coeff"])),
      (f"='渠道逐项审批'!BF{row}",float(m["migration_value"])),(f"='渠道逐项审批'!BG{row}",float(m["deposit"])),
      (f"='渠道逐项审批'!BH{row}",float(m["exit_penalty"])),(f"='渠道逐项审批'!BI{row}",float(m["liquidation_loss"])),
      (f"='渠道逐项审批'!BJ{row}",float(m["migration_cost"])),(f"='渠道逐项审批'!BK{row}",float(m["exit_value"])),
      (f"='渠道逐项审批'!BL{row}",float(m["renewal_advantage"])),(f'=ROUND(L{row}/C{row},6)',float(dp6(m["renewal_advantage"]/m["net_sales"]))),
      (f"='渠道逐项审批'!BS{row}",m["economic_view"]),(f"='渠道逐项审批'!BM{row}",m["decision"])]
    fmts={3:NUM2,4:NUM2,5:PCT6,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,22,1,"合计",bold=True)
for col,key in [(3,"net_sales"),(4,"proposed_contribution"),(6,"migration_value"),(7,"deposit"),(8,"exit_penalty"),(9,"liquidation_loss"),(10,"migration_cost"),(11,"exit_value"),(12,"renewal_advantage")]:
    L=get_column_letter(col); put(ws,22,col,(f"=SUM({L}4:{L}21)",float(TOT[key])),fmt=NUM2,bold=True)
put(ws,22,13,("=ROUND(L22/C22,6)",float(dp6(TOT["renewal_advantage"]/TOT["net_sales"]))),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
xchecks=[
 ("退出价值桥接","=F22+G22-H22-I22-J22",float(TOT["exit_value"]),"=K22",float(TOT["exit_value"]),"迁移价值+保证金-三项退出成本"),
 ("续约优势桥接","=D22-K22",float(TOT["renewal_advantage"]),"=L22",float(TOT["renewal_advantage"]),"拟议净贡献-退出价值"),
 ("续约占优渠道",'=COUNTIF(N4:N21,"续约占优")',ECON_CNT["续约占优"],f"={ECON_CNT['续约占优']}",ECON_CNT["续约占优"],"经济判断不等于最终审批"),
 ("退出占优渠道",'=COUNTIF(N4:N21,"退出占优")',ECON_CNT["退出占优"],f"={ECON_CNT['退出占优']}",ECON_CNT["退出占优"],"R-08/R-18经济退出占优"),
 ("审批结论闭合","=COUNTA(O4:O21)",18,"=18",18,"18个渠道均有互斥结论")]
for row,(name,lf,lv,rf,rv,note) in enumerate(xchecks,26):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,20,14,14,14,16,16,14,14,14,14,14,12,12,14]); wrap_all(ws,1)

# Scoring, hard-veto and routing statistics.
ws=wb.create_sheet("评分与路由统计")
ws.cell(1,1,f"{ENTITY} · 评分、否决与审批路由统计").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["核查项","名称","通过数","未通过数","通过率","未通过渠道","规则来源","处置"],1): put(ws,3,j,h,bold=True,fill=HDR)
hard_col={"H1":"AW","H2":"AX","H3":"AY","H4":"AZ","H5":"BA","H6":"BB"}
hard_fail_ids={k:"、".join(m["id"] for m in MVALUES if not m["hard"][k]) or "无" for k,_n,_d in HARD_CHECKS}
for row,(cid,name,desc) in enumerate(HARD_CHECKS,4):
    col=hard_col[cid]
    vals=[cid,name,(f'=COUNTIF(\'渠道逐项审批\'!${col}$4:${col}$21,"通过")',HARD_PASS[cid]),(f'=COUNTIF(\'渠道逐项审批\'!${col}$4:${col}$21,"未通过")',HARD_FAIL[cid]),(f'=C{row}/18',HARD_PASS[cid]/18),hard_fail_ids[cid],desc,"任一未通过即退出评审"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,10,1,"合计",bold=True); put(ws,10,2,"6项×18渠道",bold=True)
put(ws,10,3,("=SUM(C4:C9)",HARD_PASS_TOTAL),fmt=INT,bold=True); put(ws,10,4,("=SUM(D4:D9)",HARD_FAIL_TOTAL),fmt=INT,bold=True)
put(ws,10,5,("=C10/108",HARD_PASS_TOTAL/HARD_EVALS),fmt=PCT6,bold=True)
put(ws,12,1,"审批结论分布",bold=True); ws.merge_cells("A12:H12")
for j,h in enumerate(["审批结论","数量","占比","路由","SLA天数","渠道ID","经济含义","闭合口径"],1): put(ws,13,j,h,bold=True,fill=HDR)
ids_by_decision={s:"、".join(m["id"] for m in MVALUES if m["decision"]==s) for s in DECISION_ORDER}
for row,s in enumerate(DECISION_ORDER,14):
    vals=[s,(f'=COUNTIF(\'渠道逐项审批\'!$BM$4:$BM$21,A{row})',CNT[s]),(f'=B{row}/18',CNT[s]/18),ROUTES[s],SLA[s],ids_by_decision[s],"按硬性否决优先，再按分数与经济价值分档","四类互斥，合计18"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,5) else None)
put(ws,18,1,"合计",bold=True); put(ws,18,2,("=SUM(B14:B17)",18),fmt=INT,bold=True); put(ws,18,3,("=SUM(C14:C17)",1.0),fmt=PCT6,bold=True)
put(ws,20,1,"综合总分分数档",bold=True); ws.merge_cells("A20:D20")
for j,h in enumerate(["分数档","渠道数","占比","说明"],1): put(ws,21,j,h,bold=True,fill=HDR)
band_notes={"≥80":"达到批准续约分数门槛","65-79.99":"达到有条件批准分数门槛","50-64.99":"优先重谈条件","<50":"低分退出评审"}
for row,band in enumerate(SCORE_BANDS,22):
    vals=[band,(f'=COUNTIF(\'渠道逐项审批\'!$BR$4:$BR$21,A{row})',BAND_CNT[band]),(f'=B{row}/18',BAND_CNT[band]/18),band_notes[band]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,26,1,"合计",bold=True); put(ws,26,2,("=SUM(B22:B25)",18),fmt=INT,bold=True); put(ws,26,3,("=SUM(C22:C25)",1.0),fmt=PCT6,bold=True)
put(ws,28,1,"审批路由分布",bold=True); ws.merge_cells("A28:D28")
for j,h in enumerate(["审批路由","渠道数","占比","对应结论"],1): put(ws,29,j,h,bold=True,fill=HDR)
route_to_decision={ROUTES[s]:s for s in DECISION_ORDER}
for row,route in enumerate([ROUTES[s] for s in DECISION_ORDER],30):
    vals=[route,(f'=COUNTIF(\'渠道逐项审批\'!$BN$4:$BN$21,A{row})',ROUTE_CNT[route]),(f'=B{row}/18',ROUTE_CNT[route]/18),route_to_decision[route]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,34,1,"合计",bold=True); put(ws,34,2,("=SUM(B30:B33)",18),fmt=INT,bold=True); put(ws,34,3,("=SUM(C30:C33)",1.0),fmt=PCT6,bold=True)
put(ws,36,1,"评分明细统计",bold=True); ws.merge_cells("A36:D36")
metric_rows=[
 ("综合总分均值","=AVERAGE('渠道逐项审批'!AQ4:AQ21)",float(SCORE_AVG),"18渠道算术平均"),
 ("综合总分最小值","=MIN('渠道逐项审批'!AQ4:AQ21)",float(SCORE_MIN),"最低为退出风险信号"),
 ("综合总分最大值","=MAX('渠道逐项审批'!AQ4:AQ21)",float(SCORE_MAX),"最高为R-03"),
 ("综合总分样本标准差","=_xlfn.STDEV.S('渠道逐项审批'!AQ4:AQ21)",float(SCORE_STDEV),"样本标准差"),
 ("协同评分均值","=AVERAGE('渠道逐项审批'!AP4:AP21)",float(AVG_SYNERGY),"组合协同基础"),
]
for row,(name,formula,val,note) in enumerate(metric_rows,37):
    put(ws,row,1,name); put(ws,row,2,(formula,val),fmt=NUM2); put(ws,row,3,note)
autowidth(ws,[24,24,12,12,14,52,46,34]); wrap_all(ws,1)

# Conditional approval constraints.
ws=wb.create_sheet("执行约束清单")
qh=["约束ID","渠道ID","渠道名称","审批结论","约束类型","约束内容","主责岗位","到期天数","截止日","状态","触发依据"]
ws.cell(1,1,f"{ENTITY} · 有条件批准约束执行清单").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
row_lookup={m["id"]:idx+4 for idx,m in enumerate(MVALUES)}
for idx,c in enumerate(CONSTRAINTS):
    row=idx+4; src=row_lookup[c["channel_id"]]
    vals=[c["id"],(f"='渠道逐项审批'!A{src}",c["channel_id"]),(f"='渠道逐项审批'!B{src}",c["channel_name"]),(f"='渠道逐项审批'!BM{src}",c["decision"]),
          c["type"],c["content"],c["owner"],c["due_offset"],(f"='审批结论总览'!$B$3+H{row}",float(to_excel(c["due_date"]))),c["status"],c["trigger"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==9 else INT if j==8 else None)
put(ws,26,1,"约束类型闭合",bold=True); ws.merge_cells("A26:D26")
for j,h in enumerate(["约束类型","条数","占比","执行要求"],1): put(ws,27,j,h,bold=True,fill=HDR)
constraint_order=["扣点复核","账期监控","盈利修复","协同试点","履约整改"]
constraint_note={"扣点复核":"6个月复核扣点影响","账期监控":"月度监控现金回款","盈利修复":"90天盈利修复","协同试点":"纳入跨渠道试点","履约整改":"60天服务整改"}
for row,typ in enumerate(constraint_order,28):
    put(ws,row,1,typ); put(ws,row,2,(f'=COUNTIF($E$4:$E$23,A{row})',CONSTRAINT_TYPE_CNT[typ]),fmt=INT); put(ws,row,3,(f'=B{row}/20',CONSTRAINT_TYPE_CNT[typ]/20),fmt=PCT6); put(ws,row,4,constraint_note[typ])
put(ws,33,1,"合计",bold=True); put(ws,33,2,("=SUM(B28:B32)",CONSTRAINT_COUNT),fmt=INT,bold=True); put(ws,33,3,("=SUM(C28:C32)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,12,20,14,14,76,18,10,14,10,34]); wrap_all(ws,1)

# Audit notes and source snapshots. Positions are contractual for formulas above.
ws=wb.create_sheet("审批说明")
ws.cell(1,1,f"{ENTITY} · 审批说明与源数据快照").font=TF; ws.merge_cells("A1:AB1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("适用范围","存量线上/分销渠道续约与条件变更审批；不含新平台入驻批量，不含KA线下连锁进场"),
 ("经营窗口",f"{PERIOD_START.isoformat()}至{AS_OF.isoformat()}；评估截止日为{AS_OF.isoformat()}"),
 ("金额口径","净销售额=GMV×(1-退款率)；所有金额分项用Decimal+ROUND_HALF_UP保留2位后再桥接"),
 ("账期成本","净销售额/365×账期天数×6%年化资金成本；账期延长增加现金占用"),
 ("评分权重","盈利30%+增长20%+服务15%+战略15%+协同20%；总分保留2位"),
 ("硬性否决","H1~H6任一未通过即退出评审；否决优先于分数和经济价值"),
 ("决策分档","批准≥80；有条件65~79.99；50~64.99或轻度经济倒挂重谈；低分/负贡献/严重倒挂退出"),
 ("退出价值","迁移承接价值+可回收保证金-违约金-库存损失-迁移执行成本"),
 ("统计精度","百分比格式0.000000%；计数、金额、类型分布闭合差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"渠道主数据快照（附件02/03/05合并只读镜像）").font=TF; ws.merge_cells("A15:AB15")
snap_headers=["渠道ID","渠道名称","渠道类型","客群定位","GMV","退款率","毛利率","广告费率","物流补贴率","当前扣点","拟议扣点","当前账期","拟议账期","当前固定费","拟议固定费","GMV同比","准时履约率","投诉率","战略匹配分","合规状态","数据授权","重大处罚数","排他冲突","增信状态","可回收保证金","退出违约金","库存清理损失","迁移执行成本"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,17):
    vals=[m["id"],m["name"],m["type"],m["segment"],float(m["gmv"]),float(m["refund_rate"]),float(m["gross_margin_rate"]),float(m["ad_ratio"]),float(m["logistics_ratio"]),float(m["current_comm_rate"]),float(m["proposed_comm_rate"]),m["current_days"],m["proposed_days"],float(m["current_fixed"]),float(m["proposed_fixed"]),float(m["yoy_growth"]),float(m["on_time_rate"]),float(m["complaint_rate"]),float(m["strategic_raw"]),m["compliance_status"],m["data_auth"],m["major_penalties"],m["exclusivity_status"],m["credit_support"],float(m["deposit"]),float(m["exit_penalty"]),float(m["liquidation_loss"]),float(m["migration_cost"])]
    fmts={5:NUM2,6:PCT6,7:PCT6,8:PCT6,9:PCT6,10:PCT6,11:PCT6,12:INT,13:INT,14:NUM2,15:NUM2,16:PCT6,17:PCT6,18:PCT6,19:NUM2,22:INT,25:NUM2,26:NUM2,27:NUM2,28:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(38,1,"协同矩阵快照（附件04只读镜像）").font=TF; ws.merge_cells("A38:H38")
for j,h in enumerate(["源渠道","目标渠道","关系类型","交互权重","迁移承接占比","承接方净贡献率","联合营销提升","活跃标记"],1): put(ws,39,j,h,bold=True,fill=HDR)
for row,r in enumerate(SYNERGY_ROWS,40):
    vals=[r[0],r[1],r[2],float(D(r[3])),float(D(r[4])),float(D(r[5])),float(D(r[6])),r[7]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (4,5,6,7) else INT if j==8 else None)
ws.cell(91,1,"审批路由快照").font=TF; ws.merge_cells("A91:D91")
for j,h in enumerate(["审批结论","审批路由","SLA天数","优先级"],1): put(ws,92,j,h,bold=True,fill=HDR)
for row,s in enumerate(DECISION_ORDER,93):
    vals=[s,ROUTES[s],SLA[s],row-92]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,4) else None)
autowidth(ws,[22,24,18,22,14,12,12,12,12,12,12,12,12,14,14,12,12,12,12,12,12,12,12,12,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="存量渠道续约与条件变更审批报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["渠道逐项审批"]
for idx,m in enumerate(MVALUES,4):
    veto=detail.cell(idx,55).value
    score=detail.cell(idx,43).value
    prop=detail.cell(idx,28).value
    exitv=detail.cell(idx,63).value
    if veto>0 or score<50 or prop<=0 or exitv-prop>=float(EXIT_INVERSION_THRESHOLD): expected="退出评审"
    elif score>=80 and prop>exitv: expected="批准续约"
    elif score>=65 and prop>exitv: expected="有条件批准"
    else: expected="重谈暂缓"
    assert expected == detail.cell(idx,65).value,(idx,expected,detail.cell(idx,65).value)
assert sum(wv["评分与路由统计"].cell(r,3).value for r in range(4,10)) == HARD_PASS_TOTAL
assert all(wv["条件变更测算"].cell(r,4).value == 0 for r in range(26,32))
assert all(wv["续约退出对比"].cell(r,4).value == 0 for r in range(26,31))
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
def fm(x): return f"{float(x):,.2f}"
def fm0(x): return f"{float(x):,.0f}"
ids_text={s:"、".join(m["id"] for m in MVALUES if m["decision"]==s) for s in DECISION_ORDER}
band_ids={s:"、".join(m["id"] for m in MVALUES if m["score_band"]==s) for s in SCORE_BANDS}
hard_ids={k:"、".join(m["id"] for m in MVALUES if not m["hard"][k]) or "无" for k,_n,_d in HARD_CHECKS}
DECISION_PCT={s:pct6(D(CNT[s])/D(len(MVALUES))) for s in DECISION_ORDER}
BAND_PCT={s:pct6(D(BAND_CNT[s])/D(len(MVALUES))) for s in SCORE_BANDS}
HARD_PASS_PCT={k:pct6(D(HARD_PASS[k])/D(len(MVALUES))) for k,_n,_d in HARD_CHECKS}
TODAY=date.today().isoformat()

skill_desc="渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新渠道/新市场尽调评估、合作条件核验、盈利模型测算、进入方案制定与渠道合作审批提交的完整拓展链路。"
roles="渠道拓展经理、渠道运营专员、海外市场经理、渠道战略分析师、商务拓展代表"
ability_options="渠道合作条件评估与评分 ||| 硬性否决条件逐项核查 ||| 审批决策分档与路由判定 ||| 有条件批准约束设定 ||| 渠道组合与协同分析"

prompt=f"""你是{ENTITY}渠道拓展经理。2026-11-30为2027年度存量线上渠道续约审批截止日，现有18个合作渠道的合同将于2026-12-31到期。渠道方本轮提出扣点、账期和固定费调整方案，需完成《存量渠道续约与条件变更审批报告.xlsx》，供标准审批、商务委员会增强审批、重谈排期和退出评审使用。

现提供：附件01续约审批任务书与评分规则；附件02存量渠道续约条件台账（当前/拟议扣点、账期、固定费）；附件03经营绩效与资金参数台账（近12个月GMV、退款、毛利、广告物流、履约、增长和资金成本参数）；附件04渠道组合协同矩阵（49条替代承接、互补协同、冲突竞争关系）；附件05硬性否决与退出对比参数（合规、数据授权、处罚、排他、增信、退出成本）。

请完成：①逐渠道测算净销售额、毛利润、变动运营成本、当前/拟议扣点金额、当前/拟议账期资金成本、固定费变化、现行/拟议净贡献和净贡献变化；资金成本=净销售额/365×账期天数×6%年化资金成本，金额分项先用Decimal+ROUND_HALF_UP保留2位再桥接；②按盈利30%、增长20%、服务15%、战略15%、协同20%计算五维评分和综合总分；③逐项核查H1合规资质、H2数据授权、H3重大处罚、H4履约红线、H5排他冲突、H6现金流红线，任一未通过即退出评审；④基于49条协同关系计算迁移承接率、加权联合营销提升、互补/冲突链接、迁移价值系数和协同评分；⑤将续约拟议净贡献与退出价值对比，退出价值=迁移承接价值+可回收保证金-退出违约金-库存清理损失-迁移执行成本，输出续约净优势；⑥按“否决优先→退出红线→批准/有条件/重谈”顺序判定审批结论和路由，为有条件批准渠道设定约束，并完成计数、金额、关系类型和分数档闭合。

注意：本题只处理存量渠道续约与条件变更审批，不处理新平台入驻批量审批，也不处理KA线下连锁进场费、铺货SKU或线下门店条款。所有百分比保留6位小数；18渠道×6项硬性核查=108项必须闭合；所有数字须可由附件01~05独立复算。"""

golden=f"""《存量渠道续约与条件变更审批报告》目标结论
（{ENTITY} · 2027年度存量渠道续约批次 · 评估截止日2026-11-30）

一、总体结论
18个存量渠道完成审批。批准续约7家、有条件批准5家、重谈暂缓3家、退出评审3家，合计18家；占比为{DECISION_PCT['批准续约']}/{DECISION_PCT['有条件批准']}/{DECISION_PCT['重谈暂缓']}/{DECISION_PCT['退出评审']}。批准渠道为{ids_text['批准续约']}；有条件批准渠道为{ids_text['有条件批准']}；重谈渠道为{ids_text['重谈暂缓']}；退出评审渠道为{ids_text['退出评审']}。

二、扣点、账期与固定费影响
近12个月GMV为{fm0(TOT['gmv'])}元，净销售额为{fm(TOT['net_sales'])}元。按拟议条件测算，净贡献由现行{fm(TOT['current_contribution'])}元降至{fm(TOT['proposed_contribution'])}元，变化{fm(TOT['contribution_change'])}元。净贡献下降由扣点增量成本{fm(TOT['commission_increase'])}元、账期资金增量成本{fm(TOT['financing_increase'])}元、固定费增量成本{fm(TOT['fixed_increase'])}元构成，三项合计{fm(TOT['commission_increase']+TOT['financing_increase']+TOT['fixed_increase'])}元，与净贡献下降绝对值勾稽差为0.00元。

三、评分与硬性否决
综合总分均值{float(SCORE_AVG):.2f}分、最低{float(SCORE_MIN):.2f}分、最高{float(SCORE_MAX):.2f}分。分数档为≥80分7家、65~79.99分6家、50~64.99分3家、<50分2家。硬性核查共108项，通过103项、未通过5项，通过率{pct6(D(HARD_PASS_TOTAL)/D(HARD_EVALS))}。R-08未通过H4履约红线；R-12未通过H2数据授权和H6现金流红线；R-18未通过H1合规资质和H4履约红线。否决命中5次、影响3家，均优先路由至退出评审。

四、渠道组合协同
49条活跃协同关系包括互补协同27条、替代承接17条、冲突竞争5条，合计49条闭合。18个渠道平均迁移承接率为{pct6(AVG_CAPTURE)}，协同评分均值{float(AVG_SYNERGY):.2f}分。高协同渠道支撑批准或有条件批准；R-07、R-13、R-17协同评分分别为18.01、36.52、32.23，虽仍续约占优，但分数不足以直接批准，应重谈扣点、账期和资源投入。

五、续约与退出对比
迁移承接价值合计{fm(TOT['migration_value'])}元；加回可回收保证金{fm(TOT['deposit'])}元，扣除退出违约金{fm(TOT['exit_penalty'])}元、库存清理损失{fm(TOT['liquidation_loss'])}元和迁移执行成本{fm(TOT['migration_cost'])}元后，退出价值合计{fm(TOT['exit_value'])}元。拟议净贡献减退出价值后，续约净优势合计{fm(TOT['renewal_advantage'])}元。经济上续约占优16家、退出占优2家；R-08和R-18拟议净贡献为负且退出占优，R-12虽经济上续约占优，但因H2/H6硬性否决仍进入退出评审。

六、有条件批准与执行要求
R-04、R-05、R-09、R-11、R-16适用有条件批准，共生成20条约束：扣点复核4条、账期监控5条、盈利修复2条、协同试点4条、履约整改5条。交付物须保留逐渠道扣点、账期、资金成本、净贡献、五维评分、六项否决、协同指标、退出对比、审批结论、路由、SLA和截止日；校验表须闭合18家、108项核查、49条关系、20条约束和四类决策18家，所有勾稽差为0.00。"""

steps=[
 "锁定范围与口径：评估截止日为2026-11-30，合同到期日为2026-12-31；对象为18个存量线上/分销渠道，不纳入新平台入驻或KA线下连锁。",
 "测算条件变更影响：逐渠道复算净销售额、毛利润、变动成本、扣点金额、账期资金成本和固定费，桥接现行净贡献、拟议净贡献与三类增量成本。",
 "执行硬性否决核查：逐渠道核查H1~H6共108项，任一未通过即优先进入退出评审，并保留未通过条件与证据来源。",
 "复算评分与协同：按五维权重计算综合总分；基于49条协同关系计算迁移承接率、联合营销提升、互补/冲突链接、迁移价值系数和协同评分。",
 "比较续约与退出：逐渠道计算迁移承接价值、可回收保证金、违约金、库存损失、迁移执行成本、退出价值和续约净优势。",
 "判定结论并编制报告：按否决优先和分档规则输出批准、有条件批准、重谈、退出及路由SLA；为有条件批准生成约束，复核所有计数和金额勾稽差为0。",
]

rubrics=[
 ["扣点变化影响测算正确","逐渠道计算当前/拟议扣点金额与扣点增量；扣点增量成本合计258408.00元","扣点是本轮条件变更的最直接利润冲击，必须分渠道定位","附件02续约条件台账、交付物条件变更测算","净销售额34515000.00元；扣点增量258408.00元，金额容差±0.01","允许增加敏感性分析，但不得改变净销售额与扣点计提口径","只用综合扣点率估算、不按渠道净销售额逐算或漏掉拟议扣点——扣点测算错误"],
 ["账期资金成本与固定费影响正确","资金成本=净销售额/365×账期天数×6%；账期增量成本48213.62元，固定费增量151000.00元","账期变化不是利润表费用但会形成资金占用成本，审批必须量化","附件03资金参数、交付物条件变更测算","三类增量成本合计457621.62元，与净贡献下降457621.62元勾稽差0.00","允许披露机会成本假设，但年化6%和365天口径不得更改","忽略账期变化、用月数粗算或把固定费并入扣点——资金影响错误"],
 ["五维评分计算正确","盈利30%、增长20%、服务15%、战略15%、协同20%；综合总分均值66.30、最低13.74、最高88.63","审批分档依赖统一评分，权重或封顶规则错误会改变路由","附件01评分模型、交付物渠道逐项审批/评分与路由统计","分数档为7/6/3/2家；R-09为65.09分，R-14为80.10分，R-15为80.46分，容差±0.01","允许增加解释字段，但五维权重、0~100封顶和ROUND_HALF_UP两位不得改变","自行改权重、不算协同分、用主观等级替代数值分——评分失败"],
 ["硬性否决逐项核查正确","18×6=108项核查，通过103项、未通过5项；R-08/H4、R-12/H2+H6、R-18/H1+H4定位准确","硬性否决优先级高于分数和经济价值，漏项会错误放行高风险渠道","附件05否决核查台账、交付物渠道逐项审批/评分与路由统计","否决命中5次、影响3家；H1/H2/H4/H6通过数为17/17/16/17，容差±0","允许增加证据说明，但六项规则和任一未通过即退出评审不得改变","只看总分不看否决、漏掉R-12账期+35天无增信或漏掉R-18合规过期——否决判定失败"],
 ["审批分档与路由判定正确","批准续约7家、有条件批准5家、重谈暂缓3家、退出评审3家；路由、SLA和截止日逐渠道正确","分档决定审批权限和时限，不能用分数或经济价值单一因素替代完整规则","附件01否决与路由、交付物渠道逐项审批/评分与路由统计","四类占比38.888889%/27.777778%/16.666667%/16.666667%；决策合计18，容差±0","允许调整表述顺序，但批准、有条件、重谈、退出必须互斥且合计闭合","把65~79.99直接批准、把50~64.99直接退出或忽略经济倒挂红线——路由错误"],
 ["有条件批准约束设定正确","R-04/R-05/R-09/R-11/R-16共生成20条约束；扣点复核4、账期监控5、盈利修复2、协同试点4、履约整改5","有条件批准不是无条件放行，约束必须可执行、可追踪、可复审","交付物执行约束清单、渠道逐项审批","约束类型合计20条；每条有主责岗位、到期天数、截止日和触发依据，容差±0","允许合并展示同一渠道约束，但类型、责任人和截止日不得缺失","只写‘加强管理’、不设量化触发条件或给批准/退出渠道乱加约束——约束设定失败"],
 ["渠道组合协同分析正确","49条关系=互补27+替代17+冲突5；平均迁移承接率15.500000%；协同评分均值49.79","协同关系决定退出后的迁移承接价值，也影响续约评分和组合治理","附件04协同矩阵、交付物渠道协同分析","迁移承接价值1116936.50元；协同关系类型闭合49条，容差±0","允许增加图表，但必须保留源渠道、目标渠道、关系类型、迁移占比和联合提升","把协同当定性描述、漏掉冲突扣减或把迁移承接率当静态输入——协同分析失败"],
 ["续约与退出对比正确","退出价值=迁移承接价值+保证金-违约金-库存损失-迁移执行成本；退出价值1190936.50元，续约净优势5506620.35元","续约审批必须比较继续合作与退出迁移的经济后果，不能只看拟议净贡献","附件05退出参数、交付物续约退出对比","续约占优16家、退出占优2家；R-08拟议净贡献-40488.22元，R-18为-11831.44元，容差±0.01","允许补充一年以上视角，但12个月对比桥接必须先闭合","只比较GMV、不算迁移承接价值或把保证金回收当利润重复计算——对比失败"],
 ["统计闭合、舍入与精度正确","决策7/5/3/3合计18；硬性核查103+5=108；关系27+17+5=49；金额Decimal+ROUND_HALF_UP两位，百分比6位小数","审批报告需要可审计复算，勾稽差和精度错误会影响财务承诺","交付物审批结论总览、条件变更测算、续约退出对比、评分与路由统计","净贡献变化-457621.62元；成本桥接、退出桥接、优势桥接差异均为0.00","允许增加校验项，但分母、互斥分类、金额精度和百分比精度不得改变","百分比只留2位、类别重叠、勾稽差非零或用手工填数替代公式——统计失败"],
 ["渠道组合治理洞察与审批建议（加分项）","提出至少1条基于实算结果的治理建议，如优先处理R-12数据授权和账期增信、重谈R-07/R-13/R-17扣点账期、对20条约束设复核看板或复盘5条冲突竞争关系","加分项考察把审批底稿转化为渠道组合治理和2027续约策略的能力","交付物审批结论总览、执行约束清单、渠道协同分析","建议必须引用具体渠道、金额、评分、约束条数或关系数，不得为空泛表述","允许其他等价洞察，如按路由SLA编排审批节奏或针对低协同渠道调整资源","只复述结论、无数据支撑，或建议绕过硬性否决直接续约——不构成加分"],
]
assert len(rubrics)==10 and all(len(r)==7 for r in rubrics)

spec={
 "tid":TID,"s2":"渠道战略与拓展工作流","s3":"提交渠道合作审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"9年渠道战略、渠道商务谈判与渠道组合治理经验，主导过存量渠道年度续约、扣点与账期变更测算、跨渠道迁移承接和退出评审；熟悉五维加权评分、硬性否决条件、审批分档路由、有条件批准约束及渠道协同分析；能够把经营绩效、资金占用、组合协同和退出对比整合为可审计的渠道合作审批报告。",
 "prompt":prompt,
 "attach_list":"附件01_续约审批任务书与评分规则.xlsx；附件02_存量渠道续约条件台账.xlsx；附件03_经营绩效与资金参数台账.xlsx；附件04_渠道组合协同矩阵.xlsx；附件05_硬性否决与退出对比参数.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为存量渠道续约审批不是单一合同条款核对。附件01固化评分权重、硬性否决、分档路由和SLA；附件02提供当前/拟议扣点、账期和固定费；附件03提供近12个月经营绩效、履约、增长和资金成本参数；附件04提供49条渠道协同、迁移承接和冲突关系；附件05提供六项否决输入、退出成本、保证金和合同到期信息。缺任一附件，条件变更影响、协同价值、否决判定、续约退出对比或审批路由均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"存量渠道续约与条件变更审批报告.xlsx（deliverables/，8个工作表：审批结论总览/渠道协同分析/渠道逐项审批/条件变更测算/续约退出对比/评分与路由统计/执行约束清单/审批说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览汇总评估参数、金额影响、决策分布、否决和约束；协同分析保留49条关系和18渠道协同评分；逐项审批保留财务测算、五维评分、六项否决、退出对比、结论和路由；条件变更表桥接扣点、账期、固定费和净贡献；续约退出表核对迁移价值、保证金、退出成本和续约净优势；统计表闭合硬性核查、分数档和路由；约束清单列出20条可执行任务；说明表保存源数据快照。压缩会丢失审批证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"渠道拓展经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text=ability_options.replace("|||","\\|\\|\\|")+" [5/5]"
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

棉朵BloomBaby 2027年度存量线上渠道续约批次。评估截止日为2026-11-30，18个既有合作渠道的合同将于2026-12-31到期。渠道方提出扣点、账期和固定费变更。任务链路为条件变更影响测算→五维评分→硬性否决逐项核查→渠道协同与迁移承接分析→续约 vs 退出对比→审批分档路由→有条件批准约束。

## 与同波其他题区隔

- 本题只做**存量渠道续约与条件变更审批**。18个渠道均为既有合作渠道。
- 姊妹题“新市场平台入驻审批批量”处理候选新平台尽调和首次入驻，本题不处理新平台入驻。
- 姊妹题“KA线下连锁渠道审批”处理进场费、铺货SKU和线下门店条款，本题不处理KA线下连锁。
- 核心证据是扣点/账期/固定费变化、资金占用、协同迁移承接、退出价值、六项硬性否决和审批路由。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约。`ability_options` 在 `spec.json` 中写剥掉后缀的5项原文，`ability_pick=[0,1,2,3,4]`，构建器合成最终能力串。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 渠道：18家；决策：批准{CNT["批准续约"]}、有条件{CNT["有条件批准"]}、重谈{CNT["重谈暂缓"]}、退出{CNT["退出评审"]}，合计{sum(CNT.values())}。
- 硬性核查：18×6=108项；通过{HARD_PASS_TOTAL}、未通过{HARD_FAIL_TOTAL}；命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}家。
- 金额：GMV {fm0(TOT["gmv"])}元；净销售额{fm(TOT["net_sales"])}元；拟议净贡献{fm(TOT["proposed_contribution"])}元；净贡献变化{fm(TOT["contribution_change"])}元。
- 条件影响：扣点增量{fm(TOT["commission_increase"])}元；账期资金增量{fm(TOT["financing_increase"])}元；固定费增量{fm(TOT["fixed_increase"])}元；桥接差0.00元。
- 续约对比：退出价值{fm(TOT["exit_value"])}元；续约净优势{fm(TOT["renewal_advantage"])}元；续约占优{ECON_CNT["续约占优"]}家、退出占优{ECON_CNT["退出占优"]}家。
- 协同：49条关系=互补{REL_TYPE_CNT["互补协同"]}+替代{REL_TYPE_CNT["替代承接"]}+冲突{REL_TYPE_CNT["冲突竞争"]}；平均迁移承接率{pct6(AVG_CAPTURE)}。
- 约束：有条件批准5家，约束{CONSTRAINT_COUNT}条。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_续约审批任务书与评分规则.xlsx、附件02_存量渠道续约条件台账.xlsx、附件03_经营绩效与资金参数台账.xlsx、附件04_渠道组合协同矩阵.xlsx、附件05_硬性否决与退出对比参数.xlsx
- `deliverables/`（1）：存量渠道续约与条件变更审批报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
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
| 场景 | 存量线上渠道续约与条件变更：扣点/账期变化影响、协同分析、续约 vs 退出对比、审批路由 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：渠道合作条件评估与评分、硬性否决条件逐项核查、审批决策分档与路由判定、有条件批准约束设定、渠道组合与协同分析。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- `ability_options` 按组二旧格式契约剥掉原后缀后写入5项原文，由构建器合成最终能力串。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 评估截止日：2026-11-30；现合同到期日：2026-12-31；新约生效日：2027-01-01。
- 对象：18个存量线上/分销渠道，近12个月窗口为2025-12-01至2026-11-30。
- 财务口径：净销售额=GMV×(1-退款率)；账期资金成本=净销售额/365×账期天数×6%。
- 评分口径：盈利30%+增长20%+服务15%+战略15%+协同20%。
- 硬性否决：H1~H6任一未通过即退出评审，否决优先于总分和经济价值。
- 决策分档：批准续约、有条件批准、重谈暂缓、退出评审四类互斥。
- 退出价值：迁移承接价值+可回收保证金-违约金-库存损失-迁移执行成本。

## 与同波题目的实质区隔

本题是“提交渠道合作审批”组二P1题，聚焦**存量渠道续约与条件变更**。T4是新市场平台入驻审批批量，核心是候选新平台尽调、首次入驻与分档路由；T6是KA线下连锁渠道审批，核心是进场费、账期扣点结构、铺货SKU组合和线下门店约束。本题不处理新平台入驻，也不处理KA线下连锁；本题核心是既有合同到期后的扣点/账期变化、资金占用、跨渠道迁移承接、续约 vs 退出价值和续约审批约束。

## 关键数字（stats.json实算）

- 决策：批准{CNT["批准续约"]}、有条件{CNT["有条件批准"]}、重谈{CNT["重谈暂缓"]}、退出{CNT["退出评审"]}；合计{sum(CNT.values())}，闭合差{CLOSURE["decision_count"]}。
- 判例：批准={ids_text["批准续约"]}；有条件={ids_text["有条件批准"]}；重谈={ids_text["重谈暂缓"]}；退出={ids_text["退出评审"]}。
- 硬性核查：108项=通过{HARD_PASS_TOTAL}+未通过{HARD_FAIL_TOTAL}；命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}家；R-08/H4，R-12/H2+H6，R-18/H1+H4。
- 分数档：≥80分{BAND_CNT["≥80"]}家、65~79.99分{BAND_CNT["65-79.99"]}家、50~64.99分{BAND_CNT["50-64.99"]}家、<50分{BAND_CNT["<50"]}家；总分均值{float(SCORE_AVG):.2f}。
- 金额：GMV {fm0(TOT["gmv"])}元；净销售额{fm(TOT["net_sales"])}元；现行净贡献{fm(TOT["current_contribution"])}元；拟议净贡献{fm(TOT["proposed_contribution"])}元；变化{fm(TOT["contribution_change"])}元。
- 条件影响：扣点{fm(TOT["commission_increase"])}元、账期资金{fm(TOT["financing_increase"])}元、固定费{fm(TOT["fixed_increase"])}元；三项合计{fm(TOT["commission_increase"]+TOT["financing_increase"]+TOT["fixed_increase"])}元，桥接差0.00元。
- 对比：迁移承接价值{fm(TOT["migration_value"])}元；退出价值{fm(TOT["exit_value"])}元；续约净优势{fm(TOT["renewal_advantage"])}元；续约占优{ECON_CNT["续约占优"]}家、退出占优{ECON_CNT["退出占优"]}家。
- 协同：49条关系=互补{REL_TYPE_CNT["互补协同"]}+替代{REL_TYPE_CNT["替代承接"]}+冲突{REL_TYPE_CNT["冲突竞争"]}；平均迁移承接率{pct6(AVG_CAPTURE)}；协同均值{float(AVG_SYNERGY):.2f}。
- 约束：{CONSTRAINT_COUNT}条=扣点复核{CONSTRAINT_TYPE_CNT["扣点复核"]}+账期监控{CONSTRAINT_TYPE_CNT["账期监控"]}+盈利修复{CONSTRAINT_TYPE_CNT["盈利修复"]}+协同试点{CONSTRAINT_TYPE_CNT["协同试点"]}+履约整改{CONSTRAINT_TYPE_CNT["履约整改"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_续约审批任务书与评分规则.xlsx、附件02_存量渠道续约条件台账.xlsx、附件03_经营绩效与资金参数台账.xlsx、附件04_渠道组合协同矩阵.xlsx、附件05_硬性否决与退出对比参数.xlsx
- deliverables/：存量渠道续约与条件变更审批报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"as_of":AS_OF.isoformat(),"contract_end":CONTRACT_END.isoformat(),"renewal_start":RENEWAL_START.isoformat(),
 "period_start":PERIOD_START.isoformat(),"capital_cost_rate":float(CAPITAL_COST),"target_margin_rate":float(TARGET_MARGIN),
 "channel_total":len(MVALUES),"decision_counts":{s:CNT[s] for s in DECISION_ORDER},"decision_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in DECISION_ORDER},
 "decision_pct6":DECISION_PCT,"score_band_counts":{s:BAND_CNT[s] for s in SCORE_BANDS},"score_band_ids":{s:band_ids[s].split("、") if band_ids[s] else [] for s in SCORE_BANDS},"score_band_pct6":BAND_PCT,
 "hard_evaluations":HARD_EVALS,"hard_pass_total":HARD_PASS_TOTAL,"hard_fail_total":HARD_FAIL_TOTAL,"hard_pass_counts":HARD_PASS,"hard_fail_counts":HARD_FAIL,"hard_pass_pct6":HARD_PASS_PCT,"hard_fail_ids":hard_ids,
 "veto_hit_total":VETO_HIT_TOTAL,"veto_affected_channels":VETO_AFFECTED,
 "gmv_total":float(TOT["gmv"]),"net_sales_total":float(TOT["net_sales"]),"gross_profit_total":float(TOT["gross_profit"]),"variable_cost_total":float(TOT["variable_cost"]),
 "current_contribution_total":float(TOT["current_contribution"]),"proposed_contribution_total":float(TOT["proposed_contribution"]),"contribution_change_total":float(TOT["contribution_change"]),
 "commission_increase_total":float(TOT["commission_increase"]),"financing_increase_total":float(TOT["financing_increase"]),"fixed_increase_total":float(TOT["fixed_increase"]),
 "migration_value_total":float(TOT["migration_value"]),"deposit_total":float(TOT["deposit"]),"exit_penalty_total":float(TOT["exit_penalty"]),"liquidation_loss_total":float(TOT["liquidation_loss"]),"migration_cost_total":float(TOT["migration_cost"]),
 "exit_value_total":float(TOT["exit_value"]),"renewal_advantage_total":float(TOT["renewal_advantage"]),
 "economic_view_counts":{s:ECON_CNT[s] for s in ("续约占优","退出占优")},
 "score_avg":float(SCORE_AVG),"score_min":float(SCORE_MIN),"score_max":float(SCORE_MAX),"score_stdev_sample":float(SCORE_STDEV),
 "synergy_relation_total":len(SYNERGY_ROWS),"synergy_relation_type_counts":{k:REL_TYPE_CNT[k] for k in ("互补协同","替代承接","冲突竞争")},
 "avg_capture_rate":float(AVG_CAPTURE),"avg_capture_pct6":pct6(AVG_CAPTURE),"avg_synergy_score":float(AVG_SYNERGY),
 "constraint_total":CONSTRAINT_COUNT,"constraint_type_counts":{k:CONSTRAINT_TYPE_CNT[k] for k in ["扣点复核","账期监控","盈利修复","协同试点","履约整改"]},
 "closure_differences":{k:float(v) for k,v in CLOSURE.items()},
 "channel_summary":{m["id"]:dict(name=m["name"],type=m["type"],net_sales=float(m["net_sales"]),current_contribution=float(m["current_contribution"]),proposed_contribution=float(m["proposed_contribution"]),contribution_change=float(m["contribution_change"]),proposed_margin_rate=float(m["proposed_margin_rate"]),total_score=float(m["total_score"]),synergy_raw=float(m["synergy_raw"]),capture_rate=float(m["capture_rate"]),veto_hits=m["veto_hits"],exit_value=float(m["exit_value"]),renewal_advantage=float(m["renewal_advantage"]),decision=m["decision"],route=m["route"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat(),constraint_count=m["constraint_count"],score_band=m["score_band"],economic_view=m["economic_view"]) for m in MVALUES},
 "constraints":[dict(id=c["id"],channel_id=c["channel_id"],type=c["type"],owner=c["owner"],due_offset=c["due_offset"],due_date=c["due_date"].isoformat(),trigger=c["trigger"]) for c in CONSTRAINTS],
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits,
}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","decisions":stats["decision_counts"],"hard_pass":HARD_PASS_TOTAL,"proposed_contribution_total":stats["proposed_contribution_total"],"renewal_advantage_total":stats["renewal_advantage_total"],"constraints":CONSTRAINT_COUNT},ensure_ascii=False))
