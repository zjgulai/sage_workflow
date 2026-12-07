#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037470617259817 泰国 Shopee 单一平台渠道进入方案。"""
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

TID = "7709037470617259817"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PLAN_DATE = date(2026, 12, 15)
LAUNCH_START = date(2027, 1, 1)
PLAN_END = date(2027, 6, 30)
FX = Decimal("4.72")  # THB/CNY
VAT_RATE = Decimal("0.07")
COMMISSION_RATE = Decimal("0.08")
PAYMENT_RATE = Decimal("0.02")
PROMO_RATE = Decimal("0.05")
VARIABLE_FEE_RATE = COMMISSION_RATE + PAYMENT_RATE + PROMO_RATE
TARGET_MARGIN = Decimal("0.20")
MIN_MARGIN = Decimal("0.19")
MAX_PRICE_INDEX = Decimal("1.10")
MIN_DEMAND = 65
MAX_COMPETITION = 75
SAFETY_MIN = 80
MAX_WEIGHT = Decimal("2.5")
INVENTORY_MAX = 25
QUALITY_MIN = 82
PORTFOLIO_MIN = 80
BUDGET_TOTAL = Decimal("1800000.00")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

# SKU 候选池：sku, 名称, 类目, 成本CNY, 重量kg, 国际运费THB, 关税率, 尾程THB, 泰语包装THB,
# 竞品价THB, 需求分, 竞争分, 质量分, 备货天数, 合规资质, 受限标记, 泰语标签, 安全文档分,
# 组合优先级, 激活月份, 首6个月预测销量
SKU_ROWS = [
 ("S01","婴儿云柔连体衣","服饰","38","0.28","32","0.10","39","12","459",88,62,91,14,1,0,1,92,95,1,1600),
 ("S02","新生儿纱布包巾","服饰","22","0.18","24","0.10","35","10","299",84,58,90,12,1,0,1,91,93,1,1300),
 ("S03","婴儿隔尿垫","寝居","28","0.35","34","0.10","42","11","399",82,60,89,16,1,0,1,90,91,2,1200),
 ("S04","硅胶安抚奶嘴","喂养","15","0.08","16","0.05","30","9","209",86,66,88,15,1,0,1,93,90,2,1900),
 ("S05","婴儿洗沐二合一","洗护","24","0.35","32","0.05","42","12","249",80,60,86,18,0,0,0,72,80,0,0),
 ("S06","婴儿保湿面霜","洗护","30","0.12","18","0.05","32","13","329",83,59,90,18,1,0,1,90,89,3,1050),
 ("S07","婴儿棉柔巾","纸品","17","0.22","26","0.05","36","8","249",90,68,87,20,1,0,1,88,88,3,2100),
 ("S08","婴儿湿巾80抽","纸品","16","0.45","38","0.05","45","8","219",89,78,86,19,1,0,1,88,79,0,0),
 ("S09","婴儿童趣餐具套装","喂养","34","0.42","36","0.10","44","13","429",78,57,89,21,1,0,1,91,87,3,800),
 ("S10","防漏学饮杯","喂养","32","0.30","32","0.10","40","13","399",81,61,90,17,1,0,1,92,86,3,1150),
 ("S11","婴儿背带腰凳","出行","88","1.80","128","0.10","98","20","999",68,58,88,30,1,0,1,89,82,0,0),
 ("S12","婴儿推车凉席","出行","20","0.35","32","0.10","40","10","299",74,55,84,22,1,0,1,87,78,5,300),
 ("S13","婴儿床品三件套","寝居","52","0.90","72","0.10","62","15","599",62,76,86,24,1,0,1,88,75,0,0),
 ("S14","婴儿睡袋","服饰","45","0.55","48","0.10","48","14","529",79,63,90,26,1,0,1,90,84,5,220),
 ("S15","奶瓶晾干架","喂养","18","0.50","40","0.05","44","9","229",61,52,82,19,1,0,1,84,70,0,0),
 ("S16","婴儿指甲护理套装","护理","14","0.15","20","0.05","31","8","199",76,54,85,15,1,0,1,87,79,6,420),
 ("S17","智能体温贴","健康","58","0.10","22","0.00", "34","18","649",75,48,90,12,0,1,1,70,85,0,0),
 ("S18","吸奶器配件套装","喂养","48","0.65","58","0.05","52","16","599",67,50,84,23,1,0,1,85,76,6,180),
 ("S19","婴儿米糊辅食","食品","20","0.30","30","0.10","38","10","259",82,65,88,16,0,0,0,70,80,0,0),
 ("S20","婴幼儿维生素滴剂","健康","36","0.08","18","0.00", "30","14","499",70,52,87,14,0,1,1,66,78,0,0),
 ("S21","婴儿驱蚊贴","洗护","12","0.05","14","0.05","28","8","169",77,57,83,13,0,0,0,69,74,0,0),
 ("S22","婴儿泳池浮圈","出行","26","0.90","78","0.10","72","12","349",66,49,80,20,1,1,1,62,72,0,0),
 ("S23","孕妇托腹带","孕产","30","0.42","38","0.10","42","12","399",63,59,85,18,1,0,1,86,73,0,0),
 ("S24","哺乳巾","孕产","24","0.26","30","0.10","38","11","329",64,64,84,16,1,0,1,85,72,0,0),
]

SKUS = []
for row in SKU_ROWS:
    (sku,name,cat,cost_cny,weight,freight,duty_rate,fulfillment,packaging,competitor,
     demand,competition,quality,inventory_days,cert,restricted,label,safety,portfolio,
     activation_month,units) = row
    cost_cny, weight, freight = D(cost_cny), D(weight), D(freight)
    duty_rate, fulfillment, packaging, competitor = D(duty_rate), D(fulfillment), D(packaging), D(competitor)
    product_thb = money(cost_cny * FX)
    duty_amt = money((product_thb + freight) * duty_rate)
    import_vat = money((product_thb + freight + duty_amt) * VAT_RATE)
    fixed_cost = money(product_thb + freight + duty_amt + import_vat + fulfillment + packaging)
    raw_price = money(fixed_cost / (Decimal("1") - VARIABLE_FEE_RATE - TARGET_MARGIN))
    list_price = D(int((raw_price + Decimal("0.999")) / Decimal("10")) * 10 + 9)
    variable_fee = money(list_price * VARIABLE_FEE_RATE)
    unit_contribution = money(list_price - variable_fee - fixed_cost)
    margin = unit_contribution / list_price
    price_index = list_price / competitor
    s1crit = {
        "合规资质": cert == 1,
        "非受限品类": restricted == 0,
        "泰语标签": label == 1,
        "安全文档": safety >= SAFETY_MIN,
        "重量限制": weight <= MAX_WEIGHT,
    }
    s1pass = all(s1crit.values())
    s2crit = {
        "贡献毛利率": margin >= MIN_MARGIN,
        "价格指数": price_index <= MAX_PRICE_INDEX,
        "需求分": demand >= MIN_DEMAND,
        "竞争分": competition <= MAX_COMPETITION,
    }
    s2pass = s1pass and all(s2crit.values())
    s3crit = {
        "备货周期": inventory_days <= INVENTORY_MAX,
        "质量分": quality >= QUALITY_MIN,
        "组合优先级": portfolio >= PORTFOLIO_MIN,
    }
    s3pass = s2pass and all(s3crit.values())
    outcome = "首发进入" if s3pass else "储备观察" if s2pass else "Stage2淘汰" if s1pass else "Stage1淘汰"
    if restricted:
        s1reason = "受限品类/成分"
    elif not cert:
        s1reason = "合规资质未齐"
    elif not label:
        s1reason = "泰语标签未就绪"
    elif safety < SAFETY_MIN:
        s1reason = "安全文档不足"
    elif weight > MAX_WEIGHT:
        s1reason = "重量/物流限制"
    else:
        s1reason = "通过"
    if s2pass:
        s2reason = "通过"
    elif not s1pass:
        s2reason = "Stage1未过"
    elif margin < MIN_MARGIN:
        s2reason = "毛利率不足"
    elif price_index > MAX_PRICE_INDEX:
        s2reason = "价格竞争力不足"
    elif demand < MIN_DEMAND:
        s2reason = "需求分不足"
    else:
        s2reason = "竞争度过高"
    if s3pass:
        s3reason = "首发通过"
    elif not s2pass:
        s3reason = "未入Stage3"
    elif inventory_days > INVENTORY_MAX:
        s3reason = "备货周期超限"
    elif quality < QUALITY_MIN:
        s3reason = "质量分不足"
    else:
        s3reason = "组合优先级不足"
    action = ("按激活月上架并进入月度复盘" if outcome == "首发进入" else
              "保留资料，Gate复核后激活" if outcome == "储备观察" else
              "优化定价/需求证据后重评" if outcome == "Stage2淘汰" else "补齐合规证据后重评")
    SKUS.append(dict(
        sku=sku,name=name,category=cat,cost_cny=cost_cny,weight=weight,freight=freight,duty_rate=duty_rate,
        fulfillment=fulfillment,packaging=packaging,competitor=competitor,demand=demand,competition=competition,
        quality=quality,inventory_days=inventory_days,cert=cert,restricted=restricted,label=label,safety=safety,
        portfolio=portfolio,activation_month=activation_month,units=units,product_thb=product_thb,duty_amt=duty_amt,
        import_vat=import_vat,fixed_cost=fixed_cost,raw_price=raw_price,list_price=list_price,variable_fee=variable_fee,
        unit_contribution=unit_contribution,margin=margin,price_index=price_index,s1crit=s1crit,s1pass=s1pass,
        s2crit=s2crit,s2pass=s2pass,s3crit=s3crit,s3pass=s3pass,outcome=outcome,s1reason=s1reason,
        s2reason=s2reason,s3reason=s3reason,action=action,forecast_gmv=money(list_price*units),
        forecast_contribution=money(unit_contribution*units),first_wave=1 if outcome=="首发进入" else 0,
    ))

OUTCOME_ORDER = ["首发进入","储备观察","Stage2淘汰","Stage1淘汰"]
CNT = Counter(s["outcome"] for s in SKUS)
assert len(SKUS) == 24
assert {k:CNT[k] for k in OUTCOME_ORDER} == {"首发进入":8,"储备观察":4,"Stage2淘汰":6,"Stage1淘汰":6}
assert sum(1 for s in SKUS if s["s1pass"]) == 18
assert sum(1 for s in SKUS if s["s2pass"]) == 12
assert sum(1 for s in SKUS if s["s3pass"]) == 8
S1_PASS_EVAL = {k:sum(1 for s in SKUS if s["s1crit"][k]) for k in ("合规资质","非受限品类","泰语标签","安全文档","重量限制")}
assert S1_PASS_EVAL == {"合规资质":19,"非受限品类":21,"泰语标签":21,"安全文档":18,"重量限制":24}
S1_EVAL_TOTAL = len(SKUS)*5
S1_PASS_TOTAL = sum(S1_PASS_EVAL.values())
S1_FAIL_TOTAL = S1_EVAL_TOTAL - S1_PASS_TOTAL
S2_ENTRANTS = [s for s in SKUS if s["s1pass"]]
S2_PASS_EVAL = {k:sum(1 for s in S2_ENTRANTS if s["s2crit"][k]) for k in ("贡献毛利率","价格指数","需求分","竞争分")}
assert S2_PASS_EVAL == {"贡献毛利率":18,"价格指数":14,"需求分":14,"竞争分":16}
S2_EVAL_TOTAL = len(S2_ENTRANTS)*4
S2_PASS_TOTAL = sum(S2_PASS_EVAL.values())
S2_FAIL_TOTAL = S2_EVAL_TOTAL - S2_PASS_TOTAL
S3_ENTRANTS = [s for s in SKUS if s["s2pass"]]
S3_PASS_EVAL = {k:sum(1 for s in S3_ENTRANTS if s["s3crit"][k]) for k in ("备货周期","质量分","组合优先级")}
assert S3_PASS_EVAL == {"备货周期":11,"质量分":12,"组合优先级":9}
S3_EVAL_TOTAL = len(S3_ENTRANTS)*3
S3_PASS_TOTAL = sum(S3_PASS_EVAL.values())
S3_FAIL_TOTAL = S3_EVAL_TOTAL - S3_PASS_TOTAL
STAGE_EVAL_TOTAL = S1_EVAL_TOTAL + S2_EVAL_TOTAL + S3_EVAL_TOTAL
STAGE_PASS_TOTAL = S1_PASS_TOTAL + S2_PASS_TOTAL + S3_PASS_TOTAL
STAGE_FAIL_TOTAL = STAGE_EVAL_TOTAL - STAGE_PASS_TOTAL
assert (STAGE_EVAL_TOTAL,STAGE_PASS_TOTAL,STAGE_FAIL_TOTAL) == (228,197,31)

UNITS_TOTAL = sum(s["units"] for s in SKUS)
GMV_TOTAL = sum((s["forecast_gmv"] for s in SKUS), Decimal("0.00"))
CONTRIBUTION_TOTAL = sum((s["forecast_contribution"] for s in SKUS), Decimal("0.00"))
FEES_TOTAL = sum((money(s["variable_fee"]*s["units"]) for s in SKUS), Decimal("0.00"))
FIXED_COST_TOTAL = sum((money(s["fixed_cost"]*s["units"]) for s in SKUS), Decimal("0.00"))
WEIGHTED_MARGIN = CONTRIBUTION_TOTAL / GMV_TOTAL
LAUNCH = [s for s in SKUS if s["outcome"] == "首发进入"]
RESERVE = [s for s in SKUS if s["outcome"] == "储备观察"]
LAUNCH_AVG_PRICE = sum((s["list_price"] for s in LAUNCH), Decimal("0.00")) / D(len(LAUNCH))
LAUNCH_AVG_MARGIN = sum((s["margin"] for s in LAUNCH), Decimal("0.00")) / D(len(LAUNCH))
LAUNCH_AVG_INDEX = sum((s["price_index"] for s in LAUNCH), Decimal("0.00")) / D(len(LAUNCH))
assert UNITS_TOTAL == 12220
assert GMV_TOTAL == Decimal("4199880.00")
assert CONTRIBUTION_TOTAL == Decimal("893111.20")
assert money(FEES_TOTAL + FIXED_COST_TOTAL + CONTRIBUTION_TOTAL) == money(GMV_TOTAL)
assert LAUNCH_AVG_PRICE == Decimal("357.75")
ACTIVATION_COUNT = Counter(s["activation_month"] for s in SKUS if s["activation_month"] > 0)
assert [ACTIVATION_COUNT[i] for i in range(1,7)] == [2,2,4,0,2,2]
ACTIVE_CUM = []
for m in range(1,7): ACTIVE_CUM.append(sum(1 for s in SKUS if 1 <= s["activation_month"] <= m))
assert ACTIVE_CUM == [2,4,8,8,10,12]

# 预算分项：id, 分项, 总预算THB, 1~6月占比，用途
BUDGET_ROWS = [
 ("B01","平台效果广告","540000.00",["0.10","0.15","0.20","0.20","0.20","0.15"],"搜索/推荐/直播引流，按ACOS阈值滚动加减仓"),
 ("B02","KOL与内容种草","324000.00",["0.15","0.20","0.20","0.15","0.15","0.15"],"泰语短视频、母婴垂类达人测评与素材复用"),
 ("B03","平台大促与券补贴","270000.00",["0.05","0.10","0.20","0.25","0.25","0.15"],"3.3、宋干节后返场与6.6大促券补贴"),
 ("B04","跨境物流与尾程保障","216000.00",["0.20","0.20","0.20","0.15","0.15","0.10"],"双线路运输、尾程时效保险与逆向物流"),
 ("B05","泰语本地化与客服","162000.00",["0.25","0.20","0.20","0.15","0.10","0.10"],"标题、详情页、说明书、客服知识库与外包坐席"),
 ("B06","合规认证与检测","144000.00",["0.40","0.25","0.15","0.10","0.05","0.05"],"泰国标签、检测、进口文件和平台资质补正"),
 ("B07","风险预备金","144000.00",["0.05","0.10","0.15","0.20","0.25","0.25"],"汇率、物流、合规和价格战的触发式预算"),
]
BUDGET = []
for bid,name,total_s,ps,use in BUDGET_ROWS:
    total = D(total_s)
    pcts = [D(x) for x in ps]
    amounts = [money(total*p) for p in pcts]
    assert sum(amounts) == total,(bid,sum(amounts),total)
    assert sum(pcts) == Decimal("1")
    BUDGET.append(dict(id=bid,name=name,total=total,pcts=pcts,amounts=amounts,use=use))
MONTH_BUDGET = [sum((b["amounts"][i] for b in BUDGET), Decimal("0.00")) for i in range(6)]
assert MONTH_BUDGET == [Decimal("264600.00"),Decimal("298800.00"),Decimal("345600.00"),Decimal("324000.00"),Decimal("315900.00"),Decimal("251100.00")]
assert sum(MONTH_BUDGET) == BUDGET_TOTAL
assert sum((b["total"] for b in BUDGET), Decimal("0.00")) == BUDGET_TOTAL

MONTH_ROWS = [
 (1,date(2027,1,31),"准入搭建与试销",180000,430,"店铺入驻、合规建档、S01/S02试销、双物流线路压测","G1",date(2027,1,31),"未达G1则冻结付费投放，仅保留自然流量测试"),
 (2,date(2027,2,28),"首发验证",360000,858,"S03/S04上架，搜索词包测试，完成首轮泰语客服话术校准","G2",date(2027,2,28),"毛利率或GMV未达时暂停扩品并重估价格带"),
 (3,date(2027,3,31),"首发全量与3.3大促",640000,1520,"S06/S07/S09/S10上架，参加3.3大促，建立周度价格监控","G3",date(2027,3,31),"售罄率不足时削减补货并转向内容种草"),
 (4,date(2027,4,30),"宋干节履约稳定",780000,1845,"执行宋干节物流预案，控制缺货与延迟，复盘评价关键词","G4",date(2027,4,30),"准时履约率低于94%时切换备用尾程并限量接单"),
 (5,date(2027,5,31),"储备SKU复核激活",980000,2325,"激活S12/S14，复核库存周转，压缩低效广告组","G5",date(2027,5,31),"库存周转超过10周时停止补货并做捆绑清库"),
 (6,date(2027,6,30),"6.6扩量与半年度决策",1259880,2882,"激活S16/S18，参加6.6大促，输出下半年扩量/保持/退出决策","G6",date(2027,6,30),"G6未达则冻结新增投入并保留最小运营组合"),
]
GMV_MONTH = [D(x[3]) for x in MONTH_ROWS]
ORDERS_MONTH = [x[4] for x in MONTH_ROWS]
assert sum(GMV_MONTH) == GMV_TOTAL
assert sum(ORDERS_MONTH) == 9860
AOV_TOTAL = GMV_TOTAL / D(sum(ORDERS_MONTH))

# Gate 明细：gate, 截止日, 指标, 目标, 计划值, 方向, 严重级别, 纠偏动作, 责任岗位
GATE_ROWS = [
 ("G1",date(2027,1,31),"合规档案完成率",100,100,">=","致命","暂停上架，补齐泰国进口与标签档案","渠道战略专员"),
 ("G1",date(2027,1,31),"物流线路签约数",2,2,">=","重大","启用备选承运商并延后首发","海外运营经理"),
 ("G1",date(2027,1,31),"首批上架SKU数",2,2,">=","重大","缩减首发范围但不得带合规缺口上架","海外运营经理"),
 ("G1",date(2027,1,31),"严重合规事件数",0,0,"<=","致命","立即停止投放并召回问题页面","渠道战略专员"),
 ("G2",date(2027,2,28),"在售SKU数",4,4,">=","重大","暂缓追加SKU，先修复 listing 审核","海外运营经理"),
 ("G2",date(2027,2,28),"累计GMV",500000,540000,">=","重大","收紧广告并复估价格带","增长策略经理"),
 ("G2",date(2027,2,28),"单位贡献毛利率",19,20.6,">=","重大","下调券补贴或重谈采购价","商业分析专员"),
 ("G2",date(2027,2,28),"严重合规事件数",0,0,"<=","致命","立即停止投放并召回问题页面","渠道战略专员"),
 ("G3",date(2027,3,31),"在售SKU数",8,8,">=","重大","暂缓储备SKU激活","海外运营经理"),
 ("G3",date(2027,3,31),"累计GMV",1100000,1180000,">=","重大","压缩低转化广告组","增长策略经理"),
 ("G3",date(2027,3,31),"售罄率",30,32,">=","重大","降低补货量并调整券包","渠道拓展经理"),
 ("G3",date(2027,3,31),"广告ACOS",32,29,"<=","重大","暂停ACOS超限广告组","增长策略经理"),
 ("G4",date(2027,4,30),"准时履约率",94,93.6,">=","重大","切换备用尾程并启用限量接单","海外运营经理"),
 ("G4",date(2027,4,30),"订单缺陷率",3,2.8,"<=","重大","冻结缺陷批次并执行售后补偿","海外运营经理"),
 ("G4",date(2027,4,30),"单位贡献毛利率",20,20.4,">=","重大","下调券补贴或重谈采购价","商业分析专员"),
 ("G4",date(2027,4,30),"价格指数",1.08,1.05,"<=","重大","暂停跟价并复查竞品规格","商业分析专员"),
 ("G5",date(2027,5,31),"在售SKU数",10,10,">=","重大","延后第二批储备SKU","海外运营经理"),
 ("G5",date(2027,5,31),"复购率",8,8.6,">=","重大","加强老客券与客服回访","增长策略经理"),
 ("G5",date(2027,5,31),"库存周转周数",10,10.4,"<=","重大","停止补货并做捆绑清库","渠道拓展经理"),
 ("G5",date(2027,5,31),"预算偏差率",5,3.3,"<=","重大","冻结超预算分项并走变更审批","渠道拓展经理"),
 ("G6",date(2027,6,30),"累计GMV",4000000,4199880,">=","重大","未达则保持小规模运营","渠道拓展经理"),
 ("G6",date(2027,6,30),"单位贡献毛利率",21,21.6,">=","重大","未达则不扩量并重算价格","商业分析专员"),
 ("G6",date(2027,6,30),"严重合规事件数",0,0,"<=","致命","立即停止投放并召回问题页面","渠道战略专员"),
 ("G6",date(2027,6,30),"预算偏差率",5,3.8,"<=","重大","冻结超预算分项并走变更审批","渠道拓展经理"),
]
GATES = []
for gid,day,metric,target,forecast,direction,severity,action,owner in GATE_ROWS:
    ok = forecast >= target if direction == ">=" else forecast <= target if direction == "<=" else forecast == target
    GATES.append(dict(gate=gid,date=day,metric=metric,target=target,forecast=forecast,direction=direction,
                      severity=severity,pass_flag=1 if ok else 0,result="通过" if ok else "未达目标",action=action,owner=owner))
GATE_ORDER = ["G1","G2","G3","G4","G5","G6"]
GATE_SUMMARY = {}
for gid in GATE_ORDER:
    rows = [g for g in GATES if g["gate"] == gid]
    passed = sum(g["pass_flag"] for g in rows)
    critical_fail = sum(1 for g in rows if g["severity"] == "致命" and not g["pass_flag"])
    if critical_fail:
        decision = "暂停"
    elif passed == 4:
        decision = "通过"
    elif passed == 3:
        decision = "有条件通过"
    else:
        decision = "暂停"
    GATE_SUMMARY[gid] = dict(total=len(rows),passed=passed,failed=len(rows)-passed,critical_fail=critical_fail,decision=decision)
assert [GATE_SUMMARY[g]["decision"] for g in GATE_ORDER] == ["通过","通过","通过","有条件通过","有条件通过","通过"]
assert sum(g["pass_flag"] for g in GATES) == 22
assert len(GATES) == 24
assert sum(1 for g in GATES if not g["pass_flag"]) == 2
assert sum(1 for g in GATES if g["severity"] == "致命" and not g["pass_flag"]) == 0

# 风险登记：id, 情景, 类别, 概率, 影响, 触发器, 缓释, 应急, 责任岗位, Gate, 缓释预算
RISK_ROWS = [
 ("R01","泰铢兑人民币汇率走弱，采购成本抬升","汇率",4,4,"THB/CNY连续5个交易日低于4.55","锁汇30%采购额并重算价格带","毛利低于19%时暂停券补贴并提价","商业分析专员","G2",24000),
 ("R02","Shopee平台佣金或活动费率上调","平台政策",2,5,"平台公告费率上调超过1个百分点","保留活动ROI底线并重谈资源包","变动费率纳入价格重算，必要时退出低效活动","渠道拓展经理","G5",12000),
 ("R03","泰国标签、检测或进口文件补正延误","合规",3,5,"任一首发SKU文件在Gate前7天未齐","前置送检并设置合规文件红黄灯","未齐SKU不得上架，替换为储备SKU","渠道战略专员","G1",30000),
 ("R04","宋干节期间跨境与尾程时效延误","物流",4,4,"节前14天线路时效预测低于94%","双线路分流并提前备货至泰国仓","启动限量接单与备用尾程","海外运营经理","G4",24000),
 ("R05","竞品发起低价促销压缩价格带","竞争",4,3,"价格指数连续7天高于1.08","监控同规格竞品并设置最低价红线","暂停跟价，转向组合装和内容差异化","商业分析专员","G4",12000),
 ("R06","广告转化低于计划导致ACOS超限","增长",3,4,"广告ACOS连续7天高于32%","分词包止损并保留高转化素材","削减50%低效广告组并复盘素材","增长策略经理","G3",18000),
 ("R07","储备SKU激活后库存周转超限","库存",3,4,"库存周转周数高于10周","小批量补货和销量滚动预测","停止补货并做捆绑清库","渠道拓展经理","G5",12000),
 ("R08","达人内容交付不及预期","内容",3,3,"约定内容上线率低于80%","签约备选达人并分批付款","未交付预算转入平台效果广告","增长策略经理","G3",6000),
 ("R09","知识产权或仿品投诉影响店铺权重","合规",2,4,"任一投诉进入平台调查","保留原创设计证据和授权链路","下架争议素材并提交申诉","渠道战略专员","G4",4000),
 ("R10","平台结算或跨境回款延迟","资金",2,3,"回款周期超过计划7天","维持双周现金流预测","启用备用收付路径并压缩非关键支出","商业分析专员","G6",2000),
]
RISKS = []
for rid,scene,cat,prob,impact,trigger,mitigation,contingency,owner,gate,budget in RISK_ROWS:
    exposure = prob*impact
    level = "高" if exposure >= 15 else "中" if exposure >= 8 else "低"
    RISKS.append(dict(id=rid,scene=scene,category=cat,probability=prob,impact=impact,exposure=exposure,level=level,
                      trigger=trigger,mitigation=mitigation,contingency=contingency,owner=owner,gate=gate,budget=D(budget)))
RISK_LEVEL_CNT = Counter(r["level"] for r in RISKS)
RISK_EXPOSURE_TOTAL = sum(r["exposure"] for r in RISKS)
RISK_BUDGET_TOTAL = sum((r["budget"] for r in RISKS), Decimal("0.00"))
assert len(RISKS) == 10
assert (RISK_LEVEL_CNT["高"],RISK_LEVEL_CNT["中"],RISK_LEVEL_CNT["低"]) == (3,6,1)
assert RISK_EXPOSURE_TOTAL == 116
assert RISK_BUDGET_TOTAL == Decimal("144000.00")

ACTION_ROWS = [
 ("A01","泰国主体资料、店铺入驻与税务档案建档","海外运营经理",date(2026,12,16),date(2027,1,10),"G1","B06","平台入驻资料齐备","店铺与档案清单","计划"),
 ("A02","泰语标签、说明书与详情页本地化","渠道战略专员",date(2026,12,16),date(2027,1,15),"G1","B05","SKU候选池确认","泰语标签与内容包","计划"),
 ("A03","首发SKU检测、进口文件与平台资质补正","渠道战略专员",date(2027,1,1),date(2027,1,31),"G1","B06","A01完成","合规档案包","计划"),
 ("A04","S01/S02试销上架与客服知识库上线","海外运营经理",date(2027,1,10),date(2027,1,31),"G1","B05","A02完成","试销 listing 与客服库","计划"),
 ("A05","双物流线路、泰国仓与逆向物流SLA压测","海外运营经理",date(2027,1,5),date(2027,2,15),"G1","B04","物流合同签署","双线路SLA报告","计划"),
 ("A06","首发广告小额测试与搜索词包分层","增长策略经理",date(2027,2,1),date(2027,3,15),"G2","B01","A04完成","广告词包与素材矩阵","计划"),
 ("A07","母婴垂类达人内容种草与二次分发","增长策略经理",date(2027,2,1),date(2027,4,30),"G3","B02","达人合同签署","泰语内容素材库","计划"),
 ("A08","3.3大促 campaign 与券补贴节奏执行","渠道拓展经理",date(2027,3,1),date(2027,3,31),"G3","B03","首发8SKU全量上架","3.3复盘报告","计划"),
 ("A09","宋干节物流与库存预案执行","海外运营经理",date(2027,4,1),date(2027,4,30),"G4","B04","A05完成","履约稳定性复盘","计划"),
 ("A10","S12/S14储备SKU激活复核","商业分析专员",date(2027,5,1),date(2027,5,15),"G5","B07","G4结果出具","储备SKU激活单","计划"),
 ("A11","6.6大促扩量与S16/S18激活","增长策略经理",date(2027,5,20),date(2027,6,15),"G6","B03","G5结果出具","6.6扩量复盘","计划"),
 ("A12","半年度Gate复盘与扩量/保持/退出决策","渠道拓展经理",date(2027,6,20),date(2027,6,30),"G6","B07","G6指标齐备","下半年渠道决策备忘录","计划"),
]
ACTIONS = [dict(id=a,name=b,owner=c,start=d,end=e,duration=(e-d).days+1,gate=f,budget_line=g,dependency=h,output=i,status=j)
           for a,b,c,d,e,f,g,h,i,j in ACTION_ROWS]
assert len(ACTIONS) == 12
assert sum(a["duration"] for a in ACTIONS) == 398

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, NUM4 = '0.00', '0.000000%', '#,##0', '0.0000'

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
def criteria_match(value,criteria):
    if isinstance(criteria,str):
        for op in (">=","<=","<>",">","<","="):
            if criteria.startswith(op):
                raw=criteria[len(op):]
                try: comp=float(raw)
                except ValueError: comp=raw
                if op == ">=": return value >= comp
                if op == "<=": return value <= comp
                if op == ">": return value > comp
                if op == "<": return value < comp
                if op == "<>": return value != comp
                return value == comp
    return value == criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if criteria_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(criteria_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if criteria_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(criteria_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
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
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,'INT':lambda value: int(float(value)//1),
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
ATTACH_NAMES = [
 "附件01_泰国Shopee进入任务书与决策口径.xlsx",
 "附件02_SKU候选池与合规商业评分.xlsx",
 "附件03_泰铢成本定价与竞品参数.xlsx",
 "附件04_预算分项与月度节奏计划.xlsx",
 "附件05_Gate指标与风险登记.xlsx",
]

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"进入任务书",f"{ENTITY} · 泰国 Shopee 渠道进入任务书",["项目","内容"],[
 ["任务主体",f"{COMPANY}（品牌：{ENTITY}）"],["目标市场","泰国；平台仅限 Shopee；币种 THB"],["规划基准日",PLAN_DATE],["启动窗口","2027-01-01至2027-06-30"],["决策输出","有条件进入、进入、暂停三档；本题输出Gate与风险方案"],["预算上限","1800000.00 THB"],["候选池","24个SKU，执行合规→经济→组合三阶段筛选"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,108],{3:"yyyy-mm-dd"})
sheet_table(wb,"定价与筛选口径",f"{ENTITY} · 泰铢定价与SKU筛选口径",["参数","数值","说明"],[
 ["汇率THB/CNY",float(FX),"规划基准汇率；所有人民币成本折算为泰铢"],["进口VAT",float(VAT_RATE),"按商品成本+国际运费+关税计提"],["平台佣金",float(COMMISSION_RATE),"Shopee泰国站规划费率"],["支付费率",float(PAYMENT_RATE),"跨境支付与结算综合费率"],["促销让利率",float(PROMO_RATE),"平台券与店铺券平均让利率"],["目标贡献毛利率",float(TARGET_MARGIN),"定价公式目标"],["最低贡献毛利率",float(MIN_MARGIN),"Stage2经济准入门槛"],["价格指数上限",float(MAX_PRICE_INDEX),"计划价/竞品价不得超过1.10"],["需求分下限",MIN_DEMAND,"Stage2商业门槛"],["竞争分上限",MAX_COMPETITION,"分数越高竞争越激烈"],["安全文档分下限",SAFETY_MIN,"Stage1合规门槛"],["重量上限kg",float(MAX_WEIGHT),"跨境小包与尾程成本约束"],["备货天数上限",INVENTORY_MAX,"Stage3首发容量约束"],["质量分下限",QUALITY_MIN,"Stage3首发容量约束"],["组合优先级下限",PORTFOLIO_MIN,"Stage3首发容量约束"]],[26,18,88],{2:NUM4})
sheet_table(wb,"Gate决策规则",f"{ENTITY} · Gate决策规则",["规则","口径","优先级"],[
 ["致命失败","任一致命指标未通过即暂停进入或暂停扩量","1"],["全量通过","4项指标全部通过且无致命失败为通过","2"],["有条件通过","4项中3项通过且无致命失败为有条件通过","3"],["暂停","通过数≤2或存在致命失败","4"],["纠偏闭环","每个未通过指标必须有触发器、责任岗位、纠偏动作和复核Gate","执行"]],[20,92,12])
wb.save(os.path.join(ATT,ATTACH_NAMES[0]))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU候选池",f"{ENTITY} · 24个SKU候选池合规与商业评分",["SKU","名称","类目","需求分","竞争分","质量分","备货天数","合规资质","受限标记","泰语标签","安全文档分","组合优先级","激活月份","首6个月预测销量"],
 [[s["sku"],s["name"],s["category"],s["demand"],s["competition"],s["quality"],s["inventory_days"],s["cert"],s["restricted"],s["label"],s["safety"],s["portfolio"],s["activation_month"],s["units"]] for s in SKUS],
 [10,24,12,10,10,10,12,10,10,10,12,12,10,14],{4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT},
 ["合规资质、受限标记、泰语标签为1/0标记；激活月份仅对通过Stage2的组合有效，0表示不进入首6个月激活计划。"])
sheet_table(wb,"筛选规则",f"{ENTITY} · SKU三阶段筛选规则",["阶段","判定口径","输出"],[
 ["Stage1合规准入","合规资质=1、受限标记=0、泰语标签=1、安全文档分≥80、重量≤2.5kg","通过者进入Stage2；任一失败即Stage1淘汰"],
 ["Stage2经济筛选","Stage1通过且贡献毛利率≥19%、价格指数≤1.10、需求分≥65、竞争分≤75","通过者进入Stage3；任一失败即Stage2淘汰"],
 ["Stage3组合筛选","Stage2通过且备货天数≤25、质量分≥82、组合优先级≥80","全部通过为首发进入；未全通过但过Stage2为储备观察"],
 ["结果闭合","首发进入+储备观察+Stage2淘汰+Stage1淘汰=24","8+4+6+6=24"]],[18,96,42])
wb.save(os.path.join(ATT,ATTACH_NAMES[1]))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"成本与竞品参数",f"{ENTITY} · SKU成本、物流与竞品价格参数",["SKU","名称","成本CNY","重量kg","国际运费THB","关税率","尾程THB","泰语包装THB","竞品价THB"],
 [[s["sku"],s["name"],float(s["cost_cny"]),float(s["weight"]),float(s["freight"]),float(s["duty_rate"]),float(s["fulfillment"]),float(s["packaging"]),float(s["competitor"])] for s in SKUS],
 [10,24,12,10,14,10,12,14,12],{3:NUM2,4:NUM2,5:NUM2,6:PCT6,7:NUM2,8:NUM2,9:NUM2},
 ["金额均为单件口径；国际运费、尾程和包装已按THB计；关税率按品类输入。"])
sheet_table(wb,"定价公式",f"{ENTITY} · 泰铢定价公式",["步骤","公式","说明"],[
 ["商品成本THB","成本CNY×4.72","汇率使用规划基准值"],["关税","(商品成本THB+国际运费)×关税率","Decimal+ROUND_HALF_UP保留2位"],["进口VAT","(商品成本THB+国际运费+关税)×7%","作为首入现金流成本"],["单件固定成本","商品成本+国际运费+关税+VAT+尾程+泰语包装","不含量平台佣金、支付费和促销让利"],["理论底价","单件固定成本/(1-15%-20%)","15%为佣金8%+支付2%+促销5%；20%为目标贡献毛利率"],["上牌价","INT((理论底价+0.999)/10)*10+9","向上取泰铢9结尾价格带"],["贡献毛利率","(上牌价-上牌价×15%-单件固定成本)/上牌价","Stage2门槛为19%"],["价格指数","上牌价/竞品价","Stage2上限为1.10"]],[22,58,72])
wb.save(os.path.join(ATT,ATTACH_NAMES[2]))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预算分项",f"{ENTITY} · 180万THB预算分项与月度占比",["预算线ID","分项","总预算THB","1月","2月","3月","4月","5月","6月","用途"],
 [[b["id"],b["name"],float(b["total"]),*[float(x) for x in b["pcts"]],b["use"]] for b in BUDGET],
 [12,24,16,10,10,10,10,10,10,72],{3:NUM2,4:PCT6,5:PCT6,6:PCT6,7:PCT6,8:PCT6,9:PCT6},
 ["每行1~6月占比合计必须为100.000000%；金额=总预算×月度占比，分项合计与月度合计必须双向闭合。"])
sheet_table(wb,"月度节奏计划",f"{ENTITY} · 2027年1~6月月度节奏",["月份序号","月末日期","阶段主题","预测GMV THB","预测订单","核心动作","Gate","风控动作"],
 [[m,day,theme,float(gmv),orders,action,gate,risk] for m,day,theme,gmv,orders,action,gate,gdate,risk in MONTH_ROWS],
 [10,14,24,16,12,86,10,64],{2:"yyyy-mm-dd",4:NUM2,5:INT})
wb.save(os.path.join(ATT,ATTACH_NAMES[3]))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"Gate指标台账",f"{ENTITY} · Gate指标、目标与计划值",["Gate","截止日","指标","目标值","计划值","方向","严重级别","纠偏动作","责任岗位"],
 [[g["gate"],g["date"],g["metric"],g["target"],g["forecast"],g["direction"],g["severity"],g["action"],g["owner"]] for g in GATES],
 [10,14,26,14,14,10,12,72,18],{2:"yyyy-mm-dd",4:NUM2,5:NUM2},
 ["百分比类指标按百分数单位录入，例如94表示94%；金额指标单位为THB。"])
sheet_table(wb,"风险登记",f"{ENTITY} · Gate联动风险登记",["风险ID","情景","类别","概率","影响","触发器","缓释动作","应急方案","责任岗位","联动Gate","缓释预算THB"],
 [[r["id"],r["scene"],r["category"],r["probability"],r["impact"],r["trigger"],r["mitigation"],r["contingency"],r["owner"],r["gate"],float(r["budget"])] for r in RISKS],
 [10,48,12,10,10,48,54,54,18,12,14],{4:INT,5:INT,11:NUM2},
 ["暴露分=概率×影响；≥15为高，8~14为中，≤7为低。缓释预算合计必须等于风险预备金144000.00 THB。"])
sheet_table(wb,"Gate判例说明",f"{ENTITY} · Gate判例与闭合口径",["项目","口径","闭合要求"],[
 ["指标判定","24项=6个Gate×4项；方向可为>=、<=或=","通过22+未通过2=24"],["Gate结论","通过/有条件通过/暂停互斥","通过4+有条件通过2+暂停0=6"],["关键未通过","G4准时履约率93.6<94；G5库存周转10.4>10","均触发纠偏动作"],["风险分布","高/中/低互斥","高3+中6+低1=10"],["缓释预算","10项风险预算合计","合计144000.00 THB"]],[20,78,56])
wb.save(os.path.join(ATT,ATTACH_NAMES[4]))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="进入结论总览"
ws.cell(1,1,f"{ENTITY} · 泰国 Shopee 渠道进入方案").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"规划基准日",PLAN_DATE,"yyyy-mm-dd"),(4,"启动日",LAUNCH_START,"yyyy-mm-dd"),(5,"规划截止日",PLAN_END,"yyyy-mm-dd"),
 (6,"汇率THB/CNY",float(FX),NUM4),(7,"进口VAT",float(VAT_RATE),PCT6),(8,"平台变动费率",float(VARIABLE_FEE_RATE),PCT6),
 (9,"目标贡献毛利率",float(TARGET_MARGIN),PCT6),(10,"最低贡献毛利率",float(MIN_MARGIN),PCT6),(11,"价格指数上限",float(MAX_PRICE_INDEX),NUM4),
 (12,"需求分下限",MIN_DEMAND,INT),(13,"竞争分上限",MAX_COMPETITION,INT),(14,"安全文档分下限",SAFETY_MIN,INT),
 (15,"重量上限kg",float(MAX_WEIGHT),NUM2),(16,"备货天数上限",INVENTORY_MAX,INT),(17,"质量分下限",QUALITY_MIN,INT),
 (18,"组合优先级下限",PORTFOLIO_MIN,INT),(19,"预算上限THB",float(BUDGET_TOTAL),NUM2),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,21,1,"核心结论",bold=True); ws.merge_cells("A21:D21")
for j,h in enumerate(["指标","结果","口径","说明"],1): put(ws,22,j,h,bold=True,fill=HDR)
overview=[
 ("候选SKU总数",("=COUNTA('SKU三阶段筛选'!A4:A27)",24),"候选池","24个SKU进入三阶段筛选"),
 ("Stage1通过SKU",("=SUM('SKU三阶段筛选'!I4:I27)",18),"合规准入","6个SKU因合规证据或受限条件淘汰"),
 ("Stage2通过SKU",("=SUM('SKU三阶段筛选'!O4:O27)",12),"经济筛选","12个SKU进入组合筛选"),
 ("首发进入",('=COUNTIF(\'SKU三阶段筛选\'!U4:U27,"首发进入")',8),"最终结果","首发8SKU"),
 ("储备观察",('=COUNTIF(\'SKU三阶段筛选\'!U4:U27,"储备观察")',4),"最终结果","储备4SKU，Gate后激活"),
 ("Stage2淘汰",('=COUNTIF(\'SKU三阶段筛选\'!U4:U27,"Stage2淘汰")',6),"最终结果","价格、需求或竞争不满足"),
 ("Stage1淘汰",('=COUNTIF(\'SKU三阶段筛选\'!U4:U27,"Stage1淘汰")',6),"最终结果","合规准入不满足"),
 ("结果闭合差",("=B23-SUM(B26:B29)",0),"闭合校验","必须等于0"),
 ("首6月预测销量",("=SUM('SKU三阶段筛选'!W4:W27)",UNITS_TOTAL),"件","12个可激活SKU"),
 ("预测GMV",("=SUM('SKU三阶段筛选'!X4:X27)",float(GMV_TOTAL)),"THB","按上牌价×预测销量逐SKU汇总"),
 ("预测贡献额",("=SUM('SKU三阶段筛选'!Y4:Y27)",float(CONTRIBUTION_TOTAL)),"THB","扣除平台变动费与单件固定成本后"),
 ("加权贡献毛利率",("=B33/B32",float(WEIGHTED_MARGIN)),"贡献额/GMV","加权口径"),
 ("首发SKU均价",("='泰铢定价测算'!B34",float(LAUNCH_AVG_PRICE)),"THB","首发8SKU简单平均"),
 ("预算上限",("='预算分项分配'!C11",float(BUDGET_TOTAL)),"THB","7个预算分项合计"),
 ("预算投入强度",("=B36/B32",float(BUDGET_TOTAL/GMV_TOTAL)),"预算/GMV","首6个月投入窗口"),
 ("预测订单合计",("='月度节奏排布'!H10",sum(ORDERS_MONTH)),"订单","月度节奏闭合"),
 ("平均客单价",("=B32/B38",float(AOV_TOTAL)),"THB/订单","GMV/订单"),
 ("Gate通过数",('=COUNTIF(\'Gate判定矩阵\'!G31:G36,"通过")',4),"Gate","G1/G2/G3/G6"),
 ("Gate有条件通过数",('=COUNTIF(\'Gate判定矩阵\'!G31:G36,"有条件通过")',2),"Gate","G4/G5"),
 ("Gate指标通过数",("=SUM('Gate判定矩阵'!D31:D36)",22),"24项指标","未通过2项均带纠偏"),
 ("高风险数",('=COUNTIF(\'风险方案与执行队列\'!G4:G13,"高")',3),"风险登记","暴露分≥15"),
 ("风险缓释预算",("='风险方案与执行队列'!M15",float(RISK_BUDGET_TOTAL)),"THB","等于风险预备金"),
 ("进入建议",('=IF(SUM(\'Gate判定矩阵\'!F31:F36)>0,"暂停进入",IF(COUNTIF(\'Gate判定矩阵\'!G31:G36,"有条件通过")>0,"有条件进入","进入"))',"有条件进入"),"决策","G4/G5带条件，无致命失败"),
]
for i,(label,formula,note,desc) in enumerate(overview,23):
    put(ws,i,1,label); put(ws,i,2,formula,fmt=PCT6 if i in (34,37) else NUM2 if i in (32,33,35,36,39,44) else INT if i not in (45,) else None)
    put(ws,i,3,note); put(ws,i,4,desc)
autowidth(ws,[26,22,24,70]); wrap_all(ws,1)

# Pricing sheet
ws=wb.create_sheet("泰铢定价测算")
ph=["SKU","成本CNY","商品成本THB","国际运费THB","关税率","关税THB","进口VAT THB","尾程THB","泰语包装THB","单件固定成本THB","平台变动费率","目标毛利率","理论底价THB","上牌价THB","平台变动费THB","单件贡献THB","贡献毛利率","竞品价THB","价格指数","毛利率达标","价格指数达标","定价结论","首发标记"]
ws.cell(1,1,f"{ENTITY} · 泰铢定价逐SKU测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'口径与源数据快照'!$A$17:$U$40"
for row,s in enumerate(SKUS,4):
    vals=[
      s["sku"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},4,FALSE),0)',float(s["cost_cny"])),
      (f'=ROUND(B{row}*\'进入结论总览\'!$B$6,2)',float(s["product_thb"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},6,FALSE),0)',float(s["freight"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},7,FALSE),0)',float(s["duty_rate"])),
      (f'=ROUND((C{row}+D{row})*E{row},2)',float(s["duty_amt"])),
      (f'=ROUND((C{row}+D{row}+F{row})*\'进入结论总览\'!$B$7,2)',float(s["import_vat"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},8,FALSE),0)',float(s["fulfillment"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},9,FALSE),0)',float(s["packaging"])),
      (f'=ROUND(C{row}+D{row}+F{row}+G{row}+H{row}+I{row},2)',float(s["fixed_cost"])),
      (f"='进入结论总览'!$B$8",float(VARIABLE_FEE_RATE)),
      (f"='进入结论总览'!$B$9",float(TARGET_MARGIN)),
      (f'=ROUND(J{row}/(1-K{row}-L{row}),2)',float(s["raw_price"])),
      (f'=INT((M{row}+0.999)/10)*10+9',float(s["list_price"])),
      (f'=ROUND(N{row}*K{row},2)',float(s["variable_fee"])),
      (f'=ROUND(N{row}-O{row}-J{row},2)',float(s["unit_contribution"])),
      (f'=P{row}/N{row}',float(s["margin"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},10,FALSE),0)',float(s["competitor"])),
      (f'=N{row}/R{row}',float(s["price_index"])),
      (f'=IF(Q{row}>=\'进入结论总览\'!$B$10,1,0)',1 if s["margin"]>=MIN_MARGIN else 0),
      (f'=IF(S{row}<=\'进入结论总览\'!$B$11,1,0)',1 if s["price_index"]<=MAX_PRICE_INDEX else 0),
      (f'=IF(AND(T{row}=1,U{row}=1),"价格带通过","价格带复核")',"价格带通过" if s["margin"]>=MIN_MARGIN and s["price_index"]<=MAX_PRICE_INDEX else "价格带复核"),
      (f'=IF(\'SKU三阶段筛选\'!U{row}="首发进入",1,0)',s["first_wave"]),
    ]
    fmts={2:NUM2,3:NUM2,4:NUM2,5:PCT6,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:PCT6,12:PCT6,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:PCT6,18:NUM2,19:NUM4,20:INT,21:INT,23:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,30,1,"汇总与桥接",bold=True); ws.merge_cells("A30:E30")
pricing_checks=[
 ("SKU覆盖数","=COUNTA(A4:A27)",24,"候选池全覆盖"),
 ("毛利率达标SKU","=SUM(T4:T27)",sum(1 for s in SKUS if s["margin"]>=MIN_MARGIN),"全部24个SKU按目标价达到19%门槛"),
 ("价格指数达标SKU","=SUM(U4:U27)",sum(1 for s in SKUS if s["price_index"]<=MAX_PRICE_INDEX),"7个SKU价格竞争力不足"),
 ("首发SKU均价",'=SUMIF(W4:W27,1,N4:N27)/SUM(W4:W27)',float(LAUNCH_AVG_PRICE),"首发8SKU简单平均"),
 ("首发平均毛利率",'=SUMIF(W4:W27,1,Q4:Q27)/SUM(W4:W27)',float(LAUNCH_AVG_MARGIN),"首发8SKU简单平均"),
 ("首发平均价格指数",'=SUMIF(W4:W27,1,S4:S27)/SUM(W4:W27)',float(LAUNCH_AVG_INDEX),"首发8SKU简单平均"),
 ("固定成本桥接差","=ROUND(SUM(C4:C27)+SUM(D4:D27)+SUM(F4:F27)+SUM(G4:G27)+SUM(H4:H27)+SUM(I4:I27)-SUM(J4:J27),2)",0.0,"分项合计-单件固定成本合计=0"),
 ("收入桥接差","=ROUND(SUM(O4:O27)+SUM(J4:J27)+SUM(P4:P27)-SUM(N4:N27),2)",0.0,"变动费+固定成本+贡献-上牌价=0"),
]
for row,(name,formula,expected,note) in enumerate(pricing_checks,31):
    put(ws,row,1,name); put(ws,row,2,(formula,expected),fmt=PCT6 if row in (35,) else NUM4 if row==36 else NUM2 if row in (34,37,38) else INT); put(ws,row,3,note)
autowidth(ws,[10,12,14,14,10,12,14,12,14,16,14,14,14,12,14,14,14,12,12,12,12,14,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# SKU funnel sheet
ws=wb.create_sheet("SKU三阶段筛选")
sh=["SKU","名称","类目","合规资质","受限标记","泰语标签","安全文档分","重量kg","Stage1通过","Stage1主因","需求分","竞争分","贡献毛利率","价格指数","Stage2通过","Stage2主因","备货天数","质量分","组合优先级","Stage3通过","最终结果","激活月份","预测销量","预测GMV THB","预测贡献额THB","Stage1通过项数","Stage2通过项数","Stage3通过项数","处置动作"]
ws.cell(1,1,f"{ENTITY} · SKU三阶段筛选明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKUS,4):
    vals=[
      s["sku"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},2,FALSE),"")',s["name"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},3,FALSE),"")',s["category"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},15,FALSE),0)',s["cert"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},16,FALSE),0)',s["restricted"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},17,FALSE),0)',s["label"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},18,FALSE),0)',s["safety"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},5,FALSE),0)',float(s["weight"])),
      (f'=IF(AND(D{row}=1,E{row}=0,F{row}=1,G{row}>=\'进入结论总览\'!$B$14,H{row}<=\'进入结论总览\'!$B$15),1,0)',1 if s["s1pass"] else 0),
      (f'=IF(I{row}=1,"通过",IF(E{row}=1,"受限品类/成分",IF(D{row}=0,"合规资质未齐",IF(F{row}=0,"泰语标签未就绪",IF(G{row}<\'进入结论总览\'!$B$14,"安全文档不足","重量/物流限制")))))',s["s1reason"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},11,FALSE),0)',s["demand"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},12,FALSE),0)',s["competition"]),
      (f"='泰铢定价测算'!Q{row}",float(s["margin"])),
      (f"='泰铢定价测算'!S{row}",float(s["price_index"])),
      (f'=IF(AND(I{row}=1,M{row}>=\'进入结论总览\'!$B$10,N{row}<=\'进入结论总览\'!$B$11,K{row}>=\'进入结论总览\'!$B$12,L{row}<=\'进入结论总览\'!$B$13),1,0)',1 if s["s2pass"] else 0),
      (f'=IF(O{row}=1,"通过",IF(I{row}=0,"Stage1未过",IF(M{row}<\'进入结论总览\'!$B$10,"毛利率不足",IF(N{row}>\'进入结论总览\'!$B$11,"价格竞争力不足",IF(K{row}<\'进入结论总览\'!$B$12,"需求分不足","竞争度过高")))))',s["s2reason"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},14,FALSE),0)',s["inventory_days"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},13,FALSE),0)',s["quality"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},19,FALSE),0)',s["portfolio"]),
      (f'=IF(AND(O{row}=1,Q{row}<=\'进入结论总览\'!$B$16,R{row}>=\'进入结论总览\'!$B$17,S{row}>=\'进入结论总览\'!$B$18),1,0)',1 if s["s3pass"] else 0),
      (f'=IF(T{row}=1,"首发进入",IF(O{row}=1,"储备观察",IF(I{row}=1,"Stage2淘汰","Stage1淘汰")))',s["outcome"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},20,FALSE),0)',s["activation_month"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},21,FALSE),0)',s["units"]),
      (f"='泰铢定价测算'!N{row}*W{row}",float(s["forecast_gmv"])),
      (f"='泰铢定价测算'!P{row}*W{row}",float(s["forecast_contribution"])),
      (f'=(D{row}=1)+(E{row}=0)+(F{row}=1)+(G{row}>=\'进入结论总览\'!$B$14)+(H{row}<=\'进入结论总览\'!$B$15)',sum(s["s1crit"].values())),
      (f'=(M{row}>=\'进入结论总览\'!$B$10)+(N{row}<=\'进入结论总览\'!$B$11)+(K{row}>=\'进入结论总览\'!$B$12)+(L{row}<=\'进入结论总览\'!$B$13)',sum(s["s2crit"].values())),
      (f'=(Q{row}<=\'进入结论总览\'!$B$16)+(R{row}>=\'进入结论总览\'!$B$17)+(S{row}>=\'进入结论总览\'!$B$18)',sum(s["s3crit"].values())),
      (f'=IF(U{row}="首发进入","按激活月上架并进入月度复盘",IF(U{row}="储备观察","保留资料，Gate复核后激活",IF(U{row}="Stage2淘汰","优化定价/需求证据后重评","补齐合规证据后重评")))',s["action"]),
    ]
    fmts={4:INT,5:INT,6:INT,7:INT,8:NUM2,9:INT,11:INT,12:INT,13:PCT6,14:NUM4,15:INT,17:INT,18:INT,19:INT,20:INT,22:INT,23:INT,24:NUM2,25:NUM2,26:INT,27:INT,28:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,30,1,"结果分布",bold=True); ws.merge_cells("A30:F30")
for j,h in enumerate(["最终结果","数量","占比","闭合要求","SKU","说明"],1): put(ws,31,j,h,bold=True,fill=HDR)
ids_by_outcome={k:"、".join(s["sku"] for s in SKUS if s["outcome"]==k) for k in OUTCOME_ORDER}
for row,k in enumerate(OUTCOME_ORDER,32):
    vals=[k,(f'=COUNTIF($U$4:$U$27,A{row})',CNT[k]),(f'=B{row}/24',CNT[k]/24),"互斥且合计24",ids_by_outcome[k],"三阶段筛选结果"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,36,1,"合计",bold=True); put(ws,36,2,("=SUM(B32:B35)",24),fmt=INT,bold=True); put(ws,36,3,("=SUM(C32:C35)",1.0),fmt=PCT6,bold=True)
put(ws,38,1,"阶段评估闭合",bold=True); ws.merge_cells("A38:F38")
for j,h in enumerate(["阶段","评估数","通过数","未通过数","通过率","说明"],1): put(ws,39,j,h,bold=True,fill=HDR)
stage_checks=[
 ("Stage1合规准入","=COUNTA(A4:A27)*5",S1_EVAL_TOTAL,"=SUM(Z4:Z27)",S1_PASS_TOTAL,"24SKU×5项合规要件"),
 ("Stage2经济筛选","=SUM(I4:I27)*4",S2_EVAL_TOTAL,"=SUMIFS(AA4:AA27,I4:I27,1)",S2_PASS_TOTAL,"18个Stage1通过SKU×4项经济要件"),
 ("Stage3组合筛选","=SUM(O4:O27)*3",S3_EVAL_TOTAL,"=SUMIFS(AB4:AB27,O4:O27,1)",S3_PASS_TOTAL,"12个Stage2通过SKU×3项组合要件"),
]
for row,(stage,ef,ev,pf,pv,note) in enumerate(stage_checks,40):
    put(ws,row,1,stage); put(ws,row,2,(ef,ev),fmt=INT); put(ws,row,3,(pf,pv),fmt=INT)
    put(ws,row,4,(f"=B{row}-C{row}",ev-pv),fmt=INT); put(ws,row,5,(f"=C{row}/B{row}",pv/ev),fmt=PCT6); put(ws,row,6,note)
put(ws,43,1,"三阶段合计",bold=True); put(ws,43,2,("=SUM(B40:B42)",STAGE_EVAL_TOTAL),fmt=INT,bold=True); put(ws,43,3,("=SUM(C40:C42)",STAGE_PASS_TOTAL),fmt=INT,bold=True)
put(ws,43,4,("=B43-C43",STAGE_FAIL_TOTAL),fmt=INT,bold=True); put(ws,43,5,("=C43/B43",STAGE_PASS_TOTAL/STAGE_EVAL_TOTAL),fmt=PCT6,bold=True)
autowidth(ws,[10,24,12,10,10,10,12,10,12,20,10,10,14,12,12,20,12,10,12,12,14,10,12,14,16,14,14,14,42]); wrap_all(ws,1); ws.freeze_panes="A4"

# Budget allocation sheet
ws=wb.create_sheet("预算分项分配")
bh=["预算线ID","分项","总预算THB","预算占比","1月占比","2月占比","3月占比","4月占比","5月占比","6月占比","1月金额","2月金额","3月金额","4月金额","5月金额","6月金额","月度金额合计","闭合差","用途"]
ws.cell(1,1,f"{ENTITY} · 泰国 Shopee 预算分项分配").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,b in enumerate(BUDGET,4):
    vals=[b["id"],b["name"],float(b["total"]),(f'=C{row}/\'进入结论总览\'!$B$19',float(b["total"]/BUDGET_TOTAL))]
    vals += [float(x) for x in b["pcts"]]
    for i,amount in enumerate(b["amounts"]):
        col = get_column_letter(5+i)
        vals.append((f'=ROUND(C{row}*{col}{row},2)',float(amount)))
    vals += [(f'=SUM(K{row}:P{row})',float(sum(b["amounts"]))),(f'=ROUND(Q{row}-C{row},2)',0.0),b["use"]]
    fmts={3:NUM2,4:PCT6,5:PCT6,6:PCT6,7:PCT6,8:PCT6,9:PCT6,10:PCT6,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,11,1,"合计",bold=True); put(ws,11,2,"7个预算分项",bold=True)
for col in [3,4,11,12,13,14,15,16,17,18]:
    L=get_column_letter(col)
    if col==3: val=float(BUDGET_TOTAL)
    elif col==4: val=1.0
    elif col==17: val=float(BUDGET_TOTAL)
    elif col==18: val=0.0
    else: val=float(MONTH_BUDGET[col-11])
    put(ws,11,col,(f"=SUM({L}4:{L}10)",val),fmt=PCT6 if col==4 else NUM2,bold=True)
put(ws,13,1,"闭合校验",bold=True); ws.merge_cells("A13:F13")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,14,j,h,bold=True,fill=HDR)
bchecks=[
 ("预算上限闭合","=C11",float(BUDGET_TOTAL),"='进入结论总览'!B19",float(BUDGET_TOTAL),"分项合计=预算上限"),
 ("月度合计闭合","=SUM(K11:P11)",float(BUDGET_TOTAL),"=C11",float(BUDGET_TOTAL),"六个月金额合计=分项合计"),
 ("分项行闭合","=SUM(R4:R10)",0.0,"=0",0.0,"每行月度金额合计-总预算=0"),
 ("预算占比闭合","=D11",1.0,"=1",1.0,"七个分项占比合计=100%"),
 ("预算线数量","=COUNTA(A4:A10)",7,"=7",7,"预算分项数量闭合"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(bchecks,15):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,24,16,14,10,10,10,10,10,10,14,14,14,14,14,14,16,12,70]); wrap_all(ws,1); ws.freeze_panes="A4"

# Monthly cadence sheet
ws=wb.create_sheet("月度节奏排布")
mh=["月份序号","月末日期","阶段主题","当月激活SKU","累计可售SKU","预测GMV THB","累计GMV THB","预测订单","客单价THB","当月预算THB","累计预算THB","当月投入强度","累计投入强度","核心动作","Gate","Gate截止日","Gate结果","主要风控动作"]
ws.cell(1,1,f"{ENTITY} · 泰国 Shopee 月度节奏排布").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
month_cols=["K","L","M","N","O","P"]
for idx,(m,day,theme,gmv,orders,action,gate,gdate,risk) in enumerate(MONTH_ROWS):
    row=idx+4; n=m
    vals=[
      m,day,theme,
      (f'=COUNTIF(\'SKU三阶段筛选\'!$V$4:$V$27,A{row})',ACTIVATION_COUNT[n]),
      (f'=COUNTIFS(\'SKU三阶段筛选\'!$V$4:$V$27,">0",\'SKU三阶段筛选\'!$V$4:$V$27,"<={n}")',ACTIVE_CUM[n-1]),
      float(gmv),
      (f'=SUM($F$4:F{row})',float(sum(GMV_MONTH[:n]))),
      orders,
      (f'=F{row}/H{row}',float(gmv/D(orders))),
      (f"='预算分项分配'!{month_cols[idx]}11",float(MONTH_BUDGET[idx])),
      (f'=SUM($J$4:J{row})',float(sum(MONTH_BUDGET[:n]))),
      (f'=J{row}/F{row}',float(MONTH_BUDGET[idx]/gmv)),
      (f'=K{row}/G{row}',float(sum(MONTH_BUDGET[:n])/sum(GMV_MONTH[:n]))),
      action,gate,gdate,(f"='Gate判定矩阵'!G{30+n}",GATE_SUMMARY[gate]["decision"]),risk,
    ]
    fmts={1:INT,2:"yyyy-mm-dd",4:INT,5:INT,6:NUM2,7:NUM2,8:INT,9:NUM2,10:NUM2,11:NUM2,12:PCT6,13:PCT6,16:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,10,1,"合计",bold=True); put(ws,10,3,"6个月",bold=True)
put(ws,10,6,("=SUM(F4:F9)",float(GMV_TOTAL)),fmt=NUM2,bold=True); put(ws,10,8,("=SUM(H4:H9)",sum(ORDERS_MONTH)),fmt=INT,bold=True)
put(ws,10,9,("=F10/H10",float(AOV_TOTAL)),fmt=NUM2,bold=True); put(ws,10,10,("=SUM(J4:J9)",float(BUDGET_TOTAL)),fmt=NUM2,bold=True)
put(ws,10,12,("=J10/F10",float(BUDGET_TOTAL/GMV_TOTAL)),fmt=PCT6,bold=True)
put(ws,12,1,"闭合校验",bold=True); ws.merge_cells("A12:F12")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
mchecks=[
 ("GMV与SKU闭合","=F10",float(GMV_TOTAL),"=SUM('SKU三阶段筛选'!X4:X27)",float(GMV_TOTAL),"月度GMV=SKU预测GMV"),
 ("预算与分项闭合","=J10",float(BUDGET_TOTAL),"='预算分项分配'!C11",float(BUDGET_TOTAL),"月度预算=预算分项"),
 ("末月SKU数闭合","=E9",ACTIVE_CUM[-1],"=SUM('SKU三阶段筛选'!O4:O27)",12,"累计可售SKU=Stage2通过SKU"),
 ("订单合计闭合","=H10",sum(ORDERS_MONTH),"=SUM(H4:H9)",sum(ORDERS_MONTH),"订单分项合计一致"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(mchecks,14):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,14,24,12,12,14,14,12,12,14,14,14,14,84,10,14,14,66]); wrap_all(ws,1); ws.freeze_panes="A4"

# Gate matrix sheet
ws=wb.create_sheet("Gate判定矩阵")
gh=["Gate","截止日","指标","目标值","计划值","方向","严重级别","通过标记","判定","纠偏动作","责任岗位"]
ws.cell(1,1,f"{ENTITY} · Gate指标判定矩阵").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,g in enumerate(GATES,4):
    vals=[g["gate"],g["date"],g["metric"],g["target"],g["forecast"],g["direction"],g["severity"],
      (f'=IF(F{row}=">=",IF(E{row}>=D{row},1,0),IF(F{row}="<=",IF(E{row}<=D{row},1,0),IF(E{row}=D{row},1,0)))',g["pass_flag"]),
      (f'=IF(H{row}=1,"通过","未达目标")',g["result"]),g["action"],g["owner"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==2 else NUM2 if j in (4,5) else INT if j==8 else None)
put(ws,29,1,"Gate汇总",bold=True); ws.merge_cells("A29:H29")
for j,h in enumerate(["Gate","截止日","指标数","通过数","未通过数","致命未通过数","Gate判定","强制动作"],1): put(ws,30,j,h,bold=True,fill=HDR)
for row,gid in enumerate(GATE_ORDER,31):
    gs=GATE_SUMMARY[gid]; day=GATE_ORDER and [g for g in GATES if g["gate"]==gid][0]["date"]
    action="按计划进入下一Gate" if gs["decision"]=="通过" else "执行纠偏后复核，未关闭前不得扩大投入"
    vals=[gid,day,
      (f'=COUNTIF($A$4:$A$27,A{row})',gs["total"]),
      (f'=COUNTIFS($A$4:$A$27,A{row},$H$4:$H$27,1)',gs["passed"]),
      (f'=C{row}-D{row}',gs["failed"]),
      (f'=COUNTIFS($A$4:$A$27,A{row},$G$4:$G$27,"致命",$H$4:$H$27,0)',gs["critical_fail"]),
      (f'=IF(F{row}>0,"暂停",IF(D{row}=4,"通过",IF(D{row}=3,"有条件通过","暂停")))',gs["decision"]),action]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==2 else INT if j in (3,4,5,6) else None)
put(ws,38,1,"闭合校验",bold=True); ws.merge_cells("A38:F38")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,39,j,h,bold=True,fill=HDR)
gchecks=[
 ("指标总数","=SUM(C31:C36)",24,"=COUNTA(A4:A27)",24,"6个Gate×4项指标"),
 ("指标通过数","=SUM(D31:D36)",22,'=COUNTIF(H4:H27,1)',22,"明细与汇总一致"),
 ("指标未通过数","=SUM(E31:E36)",2,'=COUNTIF(H4:H27,0)',2,"G4履约与G5库存"),
 ("致命未通过数","=SUM(F31:F36)",0,"=0",0,"无致命失败"),
 ("Gate结论数","=COUNTA(G31:G36)",6,"=6",6,"6个Gate全覆盖"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(gchecks,40):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,14,28,12,12,10,12,10,12,70,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Risk and execution sheet
ws=wb.create_sheet("风险方案与执行队列")
rh=["风险ID","情景","类别","概率","影响","暴露分","等级","触发器","缓释动作","应急方案","责任岗位","联动Gate","缓释预算THB","预算占比"]
ws.cell(1,1,f"{ENTITY} · Gate联动风险方案").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,r in enumerate(RISKS,4):
    vals=[r["id"],r["scene"],r["category"],r["probability"],r["impact"],
      (f'=D{row}*E{row}',r["exposure"]),
      (f'=IF(F{row}>=15,"高",IF(F{row}>=8,"中","低"))',r["level"]),
      r["trigger"],r["mitigation"],r["contingency"],r["owner"],r["gate"],float(r["budget"]),(f'=M{row}/$M$15',float(r["budget"]/RISK_BUDGET_TOTAL))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (4,5,6) else NUM2 if j==13 else PCT6 if j==14 else None)
put(ws,15,1,"合计",bold=True); put(ws,15,6,("=SUM(F4:F13)",RISK_EXPOSURE_TOTAL),fmt=INT,bold=True); put(ws,15,13,("=SUM(M4:M13)",float(RISK_BUDGET_TOTAL)),fmt=NUM2,bold=True); put(ws,15,14,("=SUM(N4:N13)",1.0),fmt=PCT6,bold=True)
for row,(label,level) in enumerate([("高风险","高"),("中风险","中"),("低风险","低")],16):
    put(ws,row,1,label); put(ws,row,2,(f'=COUNTIF($G$4:$G$13,"{level}")',RISK_LEVEL_CNT[level]),fmt=INT); put(ws,row,3,(f'=B{row}/10',RISK_LEVEL_CNT[level]/10),fmt=PCT6)
put(ws,20,1,"执行队列",bold=True); ws.merge_cells("A20:N20")
qh=["动作ID","执行动作","责任岗位","开始日","截止日","工期天数","联动Gate","预算线","前置依赖","输出物","状态","优先级","风险联动","闭合说明"]
for j,h in enumerate(qh,1): put(ws,21,j,h,bold=True,fill=HDR)
for row,a in enumerate(ACTIONS,22):
    priority={"G1":1,"G2":2,"G3":3,"G4":4,"G5":5,"G6":6}[a["gate"]]
    vals=[a["id"],a["name"],a["owner"],a["start"],a["end"],(f'=E{row}-D{row}+1',a["duration"]),a["gate"],a["budget_line"],a["dependency"],a["output"],a["status"],priority,"按联动Gate触发风险预案","动作、日期、Gate三向闭合"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j in (4,5) else INT if j in (6,12) else None)
put(ws,35,1,"执行闭合",bold=True); ws.merge_cells("A35:F35")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,36,j,h,bold=True,fill=HDR)
achecks=[
 ("动作数量","=COUNTA(A22:A33)",12,"=12",12,"12项执行动作"),
 ("工期合计","=SUM(F22:F33)",398,"=398",398,"按开始日至截止日含首尾日"),
 ("风险数量","=COUNTA(A4:A13)",10,"=10",10,"10项风险"),
 ("风险预算闭合","=M15",float(RISK_BUDGET_TOTAL),"='预算分项分配'!C10",float(BUDGET[-1]["total"]),"风险缓释预算=B07风险预备金"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(achecks,37):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,50,12,12,12,12,10,12,42,52,16,10,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Audit notes and source snapshots. Positions are contractual for VLOOKUP formulas above.
ws=wb.create_sheet("口径与源数据快照")
ws.cell(1,1,f"{ENTITY} · 口径说明与源数据快照").font=TF; ws.merge_cells("A1:U1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("市场边界","泰国Shopee单一平台；不覆盖印尼双平台、沙特noon或其他站点"),
 ("币种","THB；人民币成本按4.72 THB/CNY折算；金额Decimal+ROUND_HALF_UP保留2位"),
 ("定价公式","固定成本/(1-15%-20%)后向上取9结尾价格带；毛利率门槛19%、价格指数上限1.10"),
 ("SKU筛选","Stage1合规→Stage2经济→Stage3组合；结果互斥为首发/储备/Stage2淘汰/Stage1淘汰"),
 ("预算","7个分项合计1800000.00 THB；分项与月度双向闭合"),
 ("Gate","24项指标=6个Gate×4项；4项全过为通过，3项且无致命失败为有条件通过"),
 ("风险","暴露分=概率×影响；高≥15、中8~14、低≤7；缓释预算合计144000.00 THB"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"SKU候选池快照（附件02/03合并只读镜像）").font=TF; ws.merge_cells("A15:U15")
snap_headers=["SKU","名称","类目","成本CNY","重量kg","国际运费THB","关税率","尾程THB","泰语包装THB","竞品价THB","需求分","竞争分","质量分","备货天数","合规资质","受限标记","泰语标签","安全文档分","组合优先级","激活月份","预测销量"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKUS,17):
    vals=[s["sku"],s["name"],s["category"],float(s["cost_cny"]),float(s["weight"]),float(s["freight"]),float(s["duty_rate"]),float(s["fulfillment"]),float(s["packaging"]),float(s["competitor"]),s["demand"],s["competition"],s["quality"],s["inventory_days"],s["cert"],s["restricted"],s["label"],s["safety"],s["portfolio"],s["activation_month"],s["units"]]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:PCT6,8:NUM2,9:NUM2,10:NUM2,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(43,1,"预算快照（附件04只读镜像）").font=TF; ws.merge_cells("A43:I43")
for j,h in enumerate(["预算线ID","分项","总预算THB","1月","2月","3月","4月","5月","6月"],1): put(ws,44,j,h,bold=True,fill=HDR)
for row,b in enumerate(BUDGET,45):
    vals=[b["id"],b["name"],float(b["total"]),*[float(x) for x in b["pcts"]]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j==3 else PCT6 if j>=4 else None)
ws.cell(54,1,"风险快照（附件05只读镜像）").font=TF; ws.merge_cells("A54:K54")
for j,h in enumerate(["风险ID","类别","概率","影响","暴露分","等级","责任岗位","联动Gate","缓释预算THB","触发器","应急方案"],1): put(ws,55,j,h,bold=True,fill=HDR)
for row,r in enumerate(RISKS,56):
    vals=[r["id"],r["category"],r["probability"],r["impact"],r["exposure"],r["level"],r["owner"],r["gate"],float(r["budget"]),r["trigger"],r["contingency"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,4,5) else NUM2 if j==9 else None)
autowidth(ws,[22,28,18,14,12,14,12,12,14,14,12,12,12,12,12,12,12,14,14,12,12]); wrap_all(ws,1)

# Save and independent readback validation.
name="泰国Shopee渠道进入方案.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]; max_readback_error=0.0
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    if isinstance(exp,str):
        ok=(got == exp)
    else:
        diff=abs(float(got)-float(exp)) if got is not None else float("inf")
        max_readback_error=max(max_readback_error,diff)
        ok=(diff < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
assert max_readback_error == 0.0,max_readback_error
# Recompute final outcomes from read-back evidence fields.
detail=wv["SKU三阶段筛选"]
for idx,s in enumerate(SKUS,4):
    s1=detail.cell(idx,9).value
    s2=detail.cell(idx,15).value
    s3=detail.cell(idx,20).value
    expected="首发进入" if s3==1 else "储备观察" if s2==1 else "Stage2淘汰" if s1==1 else "Stage1淘汰"
    assert expected == detail.cell(idx,21).value,(idx,expected,detail.cell(idx,21).value)
assert sum(detail.cell(r,23).value for r in range(4,28)) == UNITS_TOTAL
assert abs(sum(detail.cell(r,24).value for r in range(4,28))-float(GMV_TOTAL)) < 1e-7
assert all(wv["预算分项分配"].cell(r,4).value == 0 for r in range(15,20))
assert all(wv["月度节奏排布"].cell(r,4).value == 0 for r in range(14,18))
assert all(wv["Gate判定矩阵"].cell(r,4).value == 0 for r in range(40,45))
assert all(wv["风险方案与执行队列"].cell(r,4).value == 0 for r in range(37,41))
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
ids_text={k:"、".join(s["sku"] for s in SKUS if s["outcome"]==k) for k in OUTCOME_ORDER}
GATE_DECISION_CNT=Counter(GATE_SUMMARY[g]["decision"] for g in GATE_ORDER)
RESULT_PCT={k:pct6(D(CNT[k])/D(len(SKUS))) for k in OUTCOME_ORDER}
STAGE_PASS_PCT={
 "Stage1":pct6(D(S1_PASS_TOTAL)/D(S1_EVAL_TOTAL)),
 "Stage2":pct6(D(S2_PASS_TOTAL)/D(S2_EVAL_TOTAL)),
 "Stage3":pct6(D(S3_PASS_TOTAL)/D(S3_EVAL_TOTAL)),
 "total":pct6(D(STAGE_PASS_TOTAL)/D(STAGE_EVAL_TOTAL)),
}
MONTH_PCT=[m/BUDGET_TOTAL for m in MONTH_BUDGET]
TODAY=date.today().isoformat()
CLOSURE_DIFFS={
 "outcome_count":sum(CNT.values())-len(SKUS),
 "stage_evaluations":(STAGE_PASS_TOTAL+STAGE_FAIL_TOTAL)-STAGE_EVAL_TOTAL,
 "sku_gmv_month":float(sum(GMV_MONTH)-GMV_TOTAL),
 "sku_revenue_bridge":float(FEES_TOTAL+FIXED_COST_TOTAL+CONTRIBUTION_TOTAL-GMV_TOTAL),
 "budget_line_total":float(sum((b["total"] for b in BUDGET),Decimal("0.00"))-BUDGET_TOTAL),
 "budget_month_total":float(sum(MONTH_BUDGET)-BUDGET_TOTAL),
 "budget_cross_total":float(sum((sum(b["amounts"]) for b in BUDGET),Decimal("0.00"))-sum(MONTH_BUDGET)),
 "gate_metric_split":sum(g["pass_flag"] for g in GATES)+sum(1 for g in GATES if not g["pass_flag"])-len(GATES),
 "gate_decision_count":sum(GATE_DECISION_CNT.values())-len(GATE_ORDER),
 "risk_level_count":sum(RISK_LEVEL_CNT.values())-len(RISKS),
 "risk_budget":float(RISK_BUDGET_TOTAL-BUDGET[-1]["total"]),
 "action_count":len(ACTIONS)-12,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。"
roles="渠道拓展经理、海外运营经理、渠道战略专员、市场进入经理、商业分析专员、增长策略经理"
ability_options="SKU分阶段筛选 ||| 泰铢定价计算 ||| 预算分项分配 ||| 月度节奏排布 ||| Gate与风险方案输出 [5/5]"

prompt=f"""你是{ENTITY}渠道拓展经理。规划基准日为2026-12-15，需制定泰国Shopee单一平台2027年1~6月渠道进入方案，输出《泰国Shopee渠道进入方案.xlsx》，供市场准入评审、首发SKU排期、预算控制和Gate复盘使用。

现提供：附件01泰国Shopee进入任务书与决策口径；附件02SKU候选池与合规商业评分（24个SKU）；附件03泰铢成本定价与竞品参数；附件04预算分项与月度节奏计划（预算上限1800000.00 THB）；附件05Gate指标与风险登记。

请完成：①按三阶段筛选SKU：Stage1合规准入（资质、受限、泰语标签、安全文档、重量）、Stage2经济筛选（贡献毛利率、价格指数、需求分、竞争分）、Stage3组合筛选（备货周期、质量分、组合优先级），结果互斥为首发进入、储备观察、Stage2淘汰、Stage1淘汰；②逐SKU进行泰铢定价：人民币成本按4.72 THB/CNY折算，计入国际运费、关税、7%进口VAT、尾程和泰语包装，平台变动费率为15%，目标贡献毛利率20%，上牌价向上取9结尾价格带，复算贡献毛利率和价格指数；③分配1800000.00 THB预算，7个分项与6个月节奏必须双向闭合；④排布2027年1~6月激活节奏、GMV、订单、预算投入强度和月度动作；⑤按6个Gate×4项指标判定通过/有条件通过/暂停，任一致命失败优先暂停；⑥输出风险登记、触发器、缓释动作、应急方案、责任岗位、执行队列和全部计数/金额勾稽。

注意：本题只覆盖泰国Shopee单一平台和THB，不覆盖印尼双平台IDR或沙特noon SAR；不提交渠道审批，也不执行真实上架。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；24个SKU、228项阶段评估、24项Gate指标、7条预算线、6个月、10项风险与12项执行动作必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《泰国Shopee渠道进入方案》目标结论
（{ENTITY} · 泰国Shopee单一平台 · 规划基准日2026-12-15）

一、总体进入结论
建议为有条件进入。24个候选SKU完成三阶段共228项评估，通过197项、未通过31项，评估通过率86.403509%。最终首发进入8个、储备观察4个、Stage2淘汰6个、Stage1淘汰6个，结果占比33.333333%/16.666667%/25.000000%/25.000000%，合计24个。首6个月预测销量12220件、预测GMV 4199880.00 THB、预测订单9860笔、平均客单价425.95 THB；预算上限1800000.00 THB，预算投入强度42.858367%。

二、SKU三阶段筛选
Stage1合规准入24×5=120项，通过103项、未通过17项，18个SKU进入Stage2；Stage2经济筛选18×4=72项，通过62项、未通过10项，12个SKU进入Stage3；Stage3组合筛选12×3=36项，通过32项、未通过4项，8个SKU首发。首发SKU为{ids_text["首发进入"]}；储备SKU为{ids_text["储备观察"]}；Stage2淘汰为{ids_text["Stage2淘汰"]}；Stage1淘汰为{ids_text["Stage1淘汰"]}。

三、泰铢定价测算
定价使用4.72 THB/CNY、进口VAT 7.000000%、平台变动费率15.000000%（佣金8%+支付2%+促销5%）和目标贡献毛利率20.000000%。首发8SKU上牌价分别为469/309/389/219/349/259/449/419 THB，简单均价357.75 THB，简单平均贡献毛利率21.372158%，简单平均价格指数1.034464。含储备激活后的组合预测贡献额893111.20 THB，加权贡献毛利率21.265160%；平台变动费629982.00 THB、单件固定成本2676786.80 THB、贡献额与GMV桥接差0.00。

四、预算分项分配
预算总额1800000.00 THB：平台效果广告540000.00、KOL与内容种草324000.00、平台大促与券补贴270000.00、跨境物流与尾程保障216000.00、泰语本地化与客服162000.00、合规认证与检测144000.00、风险预备金144000.00。1~6月预算为264600.00/298800.00/345600.00/324000.00/315900.00/251100.00 THB，月度占比14.700000%/16.600000%/19.200000%/18.000000%/17.550000%/13.950000%，分项合计、月度合计和交叉合计均闭合。

五、月度节奏与Gate
1~6月累计可售SKU为2/4/8/8/10/12；预测GMV为180000.00/360000.00/640000.00/780000.00/980000.00/1259880.00 THB，合计4199880.00 THB。24项Gate指标通过22项、未通过2项；G1/G2/G3/G6通过，G4/G5有条件通过，暂停0个。两个未通过项为G4准时履约率93.6低于94目标、G5库存周转10.4周高于10周上限；均无致命失败，但必须执行备用尾程、限量接单、停止补货和捆绑清库。

六、风险方案与执行闭环
风险登记10项，高风险3项、中风险6项、低风险1项，暴露分合计116；风险缓释预算144000.00 THB，与B07风险预备金闭合。高风险为汇率波动、合规文件延误、宋干节物流延误。执行队列12项动作覆盖入驻建档、泰语本地化、检测补正、试销上架、物流压测、广告测试、达人内容、3.3大促、宋干节预案、储备SKU激活、6.6扩量和半年度决策。交付物须保留SKU筛选、定价、预算、月度、Gate、风险和执行证据链；所有计数、金额、预算、GMV和风险预算勾稽差均为0.00。"""

steps=[
 "锁定边界与参数：确认泰国Shopee单一平台、THB币种、2027年1~6月窗口、4.72汇率、15%平台变动费率、20%目标毛利率和全部筛选阈值。",
 "执行SKU三阶段筛选：先按5项合规要件判定Stage1，再按毛利率、价格指数、需求分和竞争分判定Stage2，最后按备货、质量和组合优先级分出首发与储备。",
 "逐SKU复算泰铢价格：折算商品成本、关税、进口VAT、尾程和包装，计算理论底价、9结尾上牌价、平台变动费、单件贡献、贡献毛利率和价格指数。",
 "分配预算并排布月度节奏：将1800000.00 THB拆到7个分项和6个月，核对激活SKU、GMV、订单、投入强度、预算分项与月度合计。",
 "判定Gate并制定风险方案：逐项比较6个Gate的24项指标，按致命失败优先规则输出通过/有条件通过/暂停；对10项风险设置触发器、缓释和应急动作。",
 "编制进入报告并闭合：输出进入结论、SKU明细、定价明细、预算分配、月度节奏、Gate矩阵、风险与执行队列；复核228项评估、24项Gate指标、12项动作和全部勾稽差。",
]

rubrics=[
 ["SKU三阶段筛选完整且结果互斥","24个候选SKU必须完成Stage1/2/3判定；首发8、储备4、Stage2淘汰6、Stage1淘汰6，合计24；不得只做一次性打分或跳过阶段","渠道进入的首要决策是哪些SKU先上、哪些储备、哪些淘汰；阶段逻辑决定资源投放顺序","附件01/02、交付物SKU三阶段筛选/进入结论总览","结果分布8/4/6/6，容差±0；Stage1通过18、Stage2通过12、Stage3首发8","允许调整列顺序，但每个SKU的阶段原因、最终结果和激活月份必须可追溯","只给推荐SKU清单、不说明三阶段规则或让结果类别重叠——筛选失败"],
 ["Stage1合规准入判定正确","Stage1按合规资质、受限标记、泰语标签、安全文档、重量5要件评价24个SKU，共120项；通过103项、未通过17项，18个SKU进入Stage2","合规是硬门槛，食品、健康、受限或标签未齐SKU不能用商业潜力弥补","附件02候选池、交付物SKU三阶段筛选","5项要件通过数为19/20/21/18/24；Stage1淘汰6个为S05/S17/S19/S20/S21/S22，容差±0","允许增加本地法规注释，但不得降低五项硬门槛或改变1/0标记","把洗护、食品、健康类合规缺口当成一般风险、或直接放进首发——合规判定错误"],
 ["泰铢定价公式与价格带计算正确","必须按4.72折算人民币成本，计入国际运费、关税、7%进口VAT、尾程和包装；理论底价=固定成本/(1-15%-20%)，上牌价向上取9结尾；首发均价357.75 THB","跨境定价错误会同时影响毛利、竞争力和Gate扩量决策，必须使用THB逐项复算","附件03、交付物泰铢定价测算","首发价469/309/389/219/349/259/449/419 THB；首发平均毛利率21.372158%、平均价格指数1.034464，金额容差±0.01","允许增加税率敏感性分析，但不得改变基准汇率、15%平台变动费率和9结尾价格带","只用人民币成本换算、不计VAT/尾程/平台费，或手工填价无公式——定价失败"],
 ["Stage2经济筛选与商业证据正确","Stage2对18个合规通过SKU执行4项评价，共72项；通过62项、未通过10项；毛利率、价格指数、需求分、竞争分通过数为18/14/14/16","经济筛选解释为何合规SKU仍可能不适合首发，防止仅凭毛利或需求单指标决策","附件02/03、交付物SKU三阶段筛选/泰铢定价测算","Stage2通过12、淘汰6；淘汰SKU为S08/S11/S13/S15/S23/S24，容差±0","允许列多因素主因，但必须保留四项独立判定和门槛值","把所有合规SKU直接进组合、只看毛利率不看价格指数/需求/竞争——经济筛选错误"],
 ["Stage3组合筛选与首发/储备编排正确","Stage3对12个经济通过SKU执行备货周期、质量分、组合优先级3项评价，共36项；通过32项、未通过4项；首发8、储备4","组合筛选把单SKU经济性转为可执行的首发容量和库存节奏","附件02、交付物SKU三阶段筛选/月度节奏排布","备货/质量/组合优先级通过数为11/12/9；储备SKU为S12/S14/S16/S18，容差±0","允许增加类目宽度说明，但8个首发和4个储备必须互斥且与激活月份一致","把储备当淘汰、让未过Stage2的SKU进入激活，或激活月份与累计SKU不闭合——组合编排错误"],
 ["预算分项分配与双向闭合正确","7个分项合计1800000.00 THB；1~6月为264600.00/298800.00/345600.00/324000.00/315900.00/251100.00；每行占比合计100%，分项与月度交叉闭合","预算分配是渠道进入的资源承诺，分项或月度不闭合会导致执行超支","附件04、交付物预算分项分配","B01~B07为540000/324000/270000/216000/162000/144000/144000 THB；总勾稽差0.00","允许调整呈现顺序，但不得改变7个分项、6个月和预算上限","只给月度总预算不给分项、百分比不足100%或分项与月度总额不一致——预算失败"],
 ["月度节奏、SKU激活与GMV闭合正确","1~6月累计可售SKU为2/4/8/8/10/12；预测GMV合计4199880.00 THB、订单9860笔，月度GMV必须等于SKU预测GMV汇总","月度节奏决定上市波次、活动资源和Gate观察窗口，必须与SKU激活和收入预测一致","附件04、交付物月度节奏排布","月GMV为180000/360000/640000/780000/980000/1259880 THB；平均客单价425.95 THB，容差±0.01","允许补充周粒度计划，但月度总数、激活月份和半年合计不得改变","只列营销日历、不把SKU激活与GMV/订单/预算联动，或半年合计不闭合——节奏失败"],
 ["Gate指标判定与有条件通过逻辑正确","6个Gate×4项共24项指标；通过22、未通过2；G1/G2/G3/G6通过，G4/G5有条件通过，无暂停且无致命失败","Gate是进入方案的止损机制；有条件通过必须保留纠偏动作，不能简单写成全部通过","附件05、交付物Gate判定矩阵","G4准时履约率93.6<94、G5库存周转10.4>10；致命未通过0，容差±0","允许增加更多监控指标，但24项基础指标和通过/有条件/暂停规则必须保留","把有条件通过写成无风险通过、漏掉两项未达或让致命失败仍可扩量——Gate失败"],
 ["风险方案、触发器与执行队列完整","10项风险必须有概率、影响、暴露分、等级、触发器、缓释、应急、责任岗位和联动Gate；高/中/低=3/6/1，缓释预算144000.00 THB","风险方案必须把Gate失败前兆转化为可执行动作，而非泛泛列风险","附件05、交付物风险方案与执行队列","暴露分合计116；风险预算=风险预备金144000.00；执行动作12项、工期合计398天，容差±0","允许补充风险责任人细分，但触发器、应急动作和预算闭合不得缺失","只写风险名称无触发值、无 owner、无应急预算，或执行动作不挂Gate——风险方案失败"],
 ["渠道进入策略洞察与取舍建议（加分项）","提出至少1条基于实算结果的进入取舍，如将G4/G5两项条件作为扩量前置、优先处置3项高风险、用S12/S14/S16/S18做Gate后储备激活，或在价格指数高于1.08时停止跟价","加分项考察把计算结果转化为渠道进入策略和资源排序的能力","交付物进入结论总览、Gate判定矩阵、风险方案与执行队列","建议必须引用具体SKU、Gate、金额、百分比或风险数量，不得为空泛表述","允许其他等价洞察，如预算向3.3/6.6峰值的节奏解释或汇率锁汇建议","只复述结果、无数据支撑，或建议绕过合规/Gate直接上架——不构成加分"],
]

spec={
 "tid":TID,"s2":"渠道战略与拓展工作流","s3":"制定渠道进入方案","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年跨境渠道拓展、东南亚电商平台进入与母婴品类运营经验，主导过泰国Shopee市场进入、SKU准入筛选、泰铢定价、跨境物流与预算节奏设计；熟悉合规硬门槛、价格带测算、首发/储备组合编排、月度Gate管理和风险触发式预案；能够把候选SKU、成本参数、预算与风险台账转化为可审计、可复算、可执行的渠道进入方案。",
 "prompt":prompt,
 "attach_list":"附件01_泰国Shopee进入任务书与决策口径.xlsx；附件02_SKU候选池与合规商业评分.xlsx；附件03_泰铢成本定价与竞品参数.xlsx；附件04_预算分项与月度节奏计划.xlsx；附件05_Gate指标与风险登记.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为渠道进入方案不是单一营销日历。附件01固化市场边界、汇率、费率、筛选阈值和Gate规则；附件02提供24个SKU的合规、需求、竞争、质量、备货和组合评分；附件03提供人民币成本、物流、关税、包装和竞品价，支撑泰铢定价复算；附件04提供7条预算线、月度占比、GMV和节奏计划；附件05提供24项Gate指标、10项风险和闭合口径。缺任一附件，SKU筛选、定价、预算闭合、月度节奏或Gate风险判定均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"泰国Shopee渠道进入方案.xlsx（deliverables/，8个工作表：进入结论总览/泰铢定价测算/SKU三阶段筛选/预算分项分配/月度节奏排布/Gate判定矩阵/风险方案与执行队列/口径与源数据快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出进入建议、核心数字和勾稽结论；泰铢定价测算保留24个SKU的成本、税费、9结尾上牌价、贡献毛利率和价格指数；SKU三阶段筛选保留每项要件、阶段原因、首发/储备/淘汰结果和激活计划；预算表闭合7个分项与6个月；月度表联动激活SKU、GMV、订单和投入强度；Gate表逐项判定24项指标；风险表给出触发器、缓释、应急和执行队列；说明表保存源数据快照。该底稿是市场准入评审和Gate复盘的执行依据，压缩会丢失证据链。",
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

棉朵BloomBaby制定泰国Shopee单一平台2027年1~6月进入方案。任务链路为SKU三阶段筛选→泰铢定价→预算分项分配→月度节奏排布→Gate判定→风险方案与执行队列。币种为THB，平台为Shopee泰国站。

## 与同波其他题区隔

- 本题只做**泰国 Shopee 单一平台**，币种为THB。
- 姊妹题分别为印尼双平台与沙特noon；本题不复制IDR双平台预算，也不复制SAR/阿语/高温物流场景。
- 本题是进入方案制定，不是渠道合作条件评估，也不是审批提交。
- 核心证据是24个SKU、泰铢定价、180万THB预算、6个月节奏、24项Gate指标和10项风险。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：24个；首发{CNT["首发进入"]}、储备{CNT["储备观察"]}、Stage2淘汰{CNT["Stage2淘汰"]}、Stage1淘汰{CNT["Stage1淘汰"]}，合计{sum(CNT.values())}。
- 阶段评估：228项，通过{STAGE_PASS_TOTAL}、未通过{STAGE_FAIL_TOTAL}；Stage1/2/3通过数为{STAGE_PASS_TOTAL and S1_PASS_TOTAL}/{S2_PASS_TOTAL}/{S3_PASS_TOTAL}。
- 定价：首发8SKU均价{LAUNCH_AVG_PRICE:.2f} THB；首发平均毛利率{pct6(LAUNCH_AVG_MARGIN)}；组合加权贡献毛利率{pct6(WEIGHTED_MARGIN)}。
- 经营预测：销量{UNITS_TOTAL}件、GMV {GMV_TOTAL:.2f} THB、订单{sum(ORDERS_MONTH)}笔、客单价{AOV_TOTAL:.2f} THB。
- 预算：{BUDGET_TOTAL:.2f} THB；月度为{'/'.join(f'{x:.2f}' for x in MONTH_BUDGET)} THB；投入强度{pct6(BUDGET_TOTAL/GMV_TOTAL)}。
- Gate：24项指标通过22、未通过2；通过4、有条件通过2、暂停0。
- 风险：10项；高{RISK_LEVEL_CNT["高"]}、中{RISK_LEVEL_CNT["中"]}、低{RISK_LEVEL_CNT["低"]}；缓释预算{RISK_BUDGET_TOTAL:.2f} THB。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，缓存回读最大误差{max_readback_error}；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：{ATTACH_NAMES[0]}、{ATTACH_NAMES[1]}、{ATTACH_NAMES[2]}、{ATTACH_NAMES[3]}、{ATTACH_NAMES[4]}
- `deliverables/`（1）：泰国Shopee渠道进入方案.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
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
| 场景 | 泰国Shopee单一平台进入：泰铢定价、SKU三阶段筛选、月度节奏、Gate风险方案 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：SKU分阶段筛选、泰铢定价计算、预算分项分配、月度节奏排布、Gate与风险方案输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 规划基准日：2026-12-15；进入窗口：2027-01-01至2027-06-30。
- 币种：THB；汇率：1 CNY=4.72 THB；进口VAT 7%；平台变动费率15%。
- SKU：24个候选；Stage1合规、Stage2经济、Stage3组合；首发/储备/淘汰互斥。
- 预算：7个分项合计1800000.00 THB，并与6个月分配双向闭合。
- Gate：6个Gate×4项指标；致命失败优先；4项全过为通过，3项且无致命失败为有条件通过。
- 风险：10项，按概率×影响分级，缓释预算与风险预备金闭合。

## 与同波题目的实质区隔

本题只覆盖泰国Shopee单一平台和THB定价。印尼题是双平台IDR预算与斋月错位；沙特题是noon平台、SAR、阿语本地化、高温物流和认证前置。本题不包含双平台分摊、斋月节奏、SAR币种、阿语SKU精简或高温物流约束。

## 关键数字（stats.json实算）

- 结果：首发{CNT["首发进入"]}、储备{CNT["储备观察"]}、Stage2淘汰{CNT["Stage2淘汰"]}、Stage1淘汰{CNT["Stage1淘汰"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["outcome_count"]}。
- 判例：首发={ids_text["首发进入"]}；储备={ids_text["储备观察"]}；Stage2淘汰={ids_text["Stage2淘汰"]}；Stage1淘汰={ids_text["Stage1淘汰"]}。
- 阶段评估：228项=Stage1 120+Stage2 72+Stage3 36；通过{STAGE_PASS_TOTAL}、未通过{STAGE_FAIL_TOTAL}，通过率{STAGE_PASS_PCT["total"]}。
- 定价：首发均价{LAUNCH_AVG_PRICE:.2f} THB；首发平均毛利率{pct6(LAUNCH_AVG_MARGIN)}；首发平均价格指数{LAUNCH_AVG_INDEX:.6f}。
- 预测：销量{UNITS_TOTAL}件、GMV {GMV_TOTAL:.2f} THB、贡献额{CONTRIBUTION_TOTAL:.2f} THB、加权贡献毛利率{pct6(WEIGHTED_MARGIN)}、订单{sum(ORDERS_MONTH)}笔。
- 预算：{BUDGET_TOTAL:.2f} THB；月度合计差{CLOSURE_DIFFS["budget_month_total"]}；预算投入强度{pct6(BUDGET_TOTAL/GMV_TOTAL)}。
- Gate：指标24项，通过22、未通过2；结论通过4、有条件通过2、暂停0；致命未通过0。
- 风险：高{RISK_LEVEL_CNT["高"]}、中{RISK_LEVEL_CNT["中"]}、低{RISK_LEVEL_CNT["低"]}；暴露分{RISK_EXPOSURE_TOTAL}；缓释预算{RISK_BUDGET_TOTAL:.2f} THB。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读最大误差{max_readback_error}；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：{ATTACH_NAMES[0]}、{ATTACH_NAMES[1]}、{ATTACH_NAMES[2]}、{ATTACH_NAMES[3]}、{ATTACH_NAMES[4]}
- deliverables/：泰国Shopee渠道进入方案.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"plan_date":PLAN_DATE.isoformat(),"launch_start":LAUNCH_START.isoformat(),"plan_end":PLAN_END.isoformat(),
 "market":"泰国","platform":"Shopee","currency":"THB","fx_thb_per_cny":float(FX),"vat_rate":float(VAT_RATE),
 "variable_fee_rate":float(VARIABLE_FEE_RATE),"target_margin":float(TARGET_MARGIN),"min_margin":float(MIN_MARGIN),"max_price_index":float(MAX_PRICE_INDEX),
 "sku_total":len(SKUS),"outcome_counts":{k:CNT[k] for k in OUTCOME_ORDER},"outcome_ids":{k:ids_text[k].split("、") for k in OUTCOME_ORDER},"outcome_pct6":RESULT_PCT,
 "stage1_evaluations":S1_EVAL_TOTAL,"stage1_pass_evaluations":S1_PASS_TOTAL,"stage1_fail_evaluations":S1_FAIL_TOTAL,"stage1_criterion_pass_counts":S1_PASS_EVAL,
 "stage2_entrants":len(S2_ENTRANTS),"stage2_evaluations":S2_EVAL_TOTAL,"stage2_pass_evaluations":S2_PASS_TOTAL,"stage2_fail_evaluations":S2_FAIL_TOTAL,"stage2_criterion_pass_counts":S2_PASS_EVAL,
 "stage3_entrants":len(S3_ENTRANTS),"stage3_evaluations":S3_EVAL_TOTAL,"stage3_pass_evaluations":S3_PASS_TOTAL,"stage3_fail_evaluations":S3_FAIL_TOTAL,"stage3_criterion_pass_counts":S3_PASS_EVAL,
 "stage_evaluations_total":STAGE_EVAL_TOTAL,"stage_pass_total":STAGE_PASS_TOTAL,"stage_fail_total":STAGE_FAIL_TOTAL,"stage_pass_pct6":STAGE_PASS_PCT,
 "units_total":UNITS_TOTAL,"gmv_total":float(GMV_TOTAL),"contribution_total":float(CONTRIBUTION_TOTAL),"weighted_margin":float(WEIGHTED_MARGIN),"weighted_margin_pct6":pct6(WEIGHTED_MARGIN),
 "platform_variable_fees_total":float(FEES_TOTAL),"fixed_cost_total":float(FIXED_COST_TOTAL),"launch_avg_price":float(LAUNCH_AVG_PRICE),"launch_avg_margin":float(LAUNCH_AVG_MARGIN),"launch_avg_margin_pct6":pct6(LAUNCH_AVG_MARGIN),"launch_avg_price_index":float(LAUNCH_AVG_INDEX),
 "activation_counts_by_month":{str(i):ACTIVATION_COUNT[i] for i in range(1,7)},"active_cum_by_month":ACTIVE_CUM,
 "budget_total":float(BUDGET_TOTAL),"budget_lines":{b["id"]:{"name":b["name"],"total":float(b["total"]),"monthly_amounts":[float(x) for x in b["amounts"]]} for b in BUDGET},
 "month_budget":[float(x) for x in MONTH_BUDGET],"month_budget_pct6":[pct6(x) for x in MONTH_PCT],"month_gmv":[float(x) for x in GMV_MONTH],"orders_month":ORDERS_MONTH,"orders_total":sum(ORDERS_MONTH),"aov_total":float(AOV_TOTAL),"budget_intensity":float(BUDGET_TOTAL/GMV_TOTAL),"budget_intensity_pct6":pct6(BUDGET_TOTAL/GMV_TOTAL),
 "gate_metric_total":len(GATES),"gate_metric_pass":sum(g["pass_flag"] for g in GATES),"gate_metric_fail":sum(1 for g in GATES if not g["pass_flag"]),"gate_decision_counts":dict(GATE_DECISION_CNT),"gate_summary":GATE_SUMMARY,
 "risk_total":len(RISKS),"risk_level_counts":dict(RISK_LEVEL_CNT),"risk_exposure_total":RISK_EXPOSURE_TOTAL,"risk_budget_total":float(RISK_BUDGET_TOTAL),
 "action_total":len(ACTIONS),"action_duration_total":sum(a["duration"] for a in ACTIONS),
 "sku_summary":{s["sku"]:{"name":s["name"],"category":s["category"],"list_price":float(s["list_price"]),"margin":float(s["margin"]),"price_index":float(s["price_index"]),"outcome":s["outcome"],"activation_month":s["activation_month"],"units":s["units"],"forecast_gmv":float(s["forecast_gmv"]),"forecast_contribution":float(s["forecast_contribution"])} for s in SKUS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,"formula_readback_max_error":max_readback_error,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"readback_max_error":max_readback_error,"formula_semantics_errors":0,"stats":"tmp/stats.json","outcomes":stats["outcome_counts"],"gmv_total":stats["gmv_total"],"budget_total":stats["budget_total"],"gate_metric_pass":stats["gate_metric_pass"]},ensure_ascii=False))
