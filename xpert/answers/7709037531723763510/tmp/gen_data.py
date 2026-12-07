#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037531723763510 大促搜索词专项分析（618/双11）。棉朵BloomBaby站内搜索词。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037531723763510"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIODS = ["常态期", "618大促", "双11大促"]
PROMO_PERIODS = ["618大促", "双11大促"]
P_DAYS = {"常态期": 30, "618大促": 18, "双11大促": 23}
P_WINDOW = {
 "常态期": "2026-04-01至2026-04-30",
 "618大促": "2026-06-01至2026-06-18",
 "双11大促": "2026-10-20至2026-11-11",
}
# 收割/否定/识别阈值（与附件01、交付物总览参数区一致）
H_CLK, H_ORD, H_MULT = 2000, 50, 1.3
N_A_CLK = 3000
N_B_CLK, N_B_ORD, N_B_MULT = 1500, 20, 0.3
N_C_CLK = 1000
FEST_MIN_CLK = 500
GRAN_MAX_LEN = 3
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"

# 品类基准: cat -> (基准CTR, 基准CVR, 基准客单价元)
BENCH = {
 "纸尿裤":   (0.045, 0.060, 189.00),
 "婴儿奶粉": (0.040, 0.055, 268.00),
 "湿巾":     (0.050, 0.070,  59.00),
 "辅食米粉": (0.042, 0.065,  79.00),
 "洗护":     (0.048, 0.062,  89.00),
 "奶瓶":     (0.045, 0.068, 129.00),
 "安抚":     (0.046, 0.075,  69.00),
 "童装":     (0.044, 0.058,  99.00),
 "孕妇":     (0.040, 0.050, 149.00),
 "综合":     (0.042, 0.050, 139.00),
}
BENCH_ORDER = list(BENCH.keys())
FESTIVAL = ["618","六一八","双11","双十一","双十二","年货节","38","五一","端午","中秋","国庆"]
PROMO_D = ["便宜","优惠","折扣","券","秒杀","拼团","满减","清仓","特价","低价","0元","免费","囤货","预售","尾款","定金","立减","大促"]
COMPETITOR = ["爱他美","飞鹤","美赞臣","君乐宝","合生元","佳贝艾特","多美滋","惠氏","雅培","圣元","好孩子","帮宝适","花王","贝因美","巴布豆","可心柔"]

def hitw(term, words): return [w for w in words if w in term]
def norm(s): return s.replace(" ", "")

def classify(term):
    """词类判定优先级：品牌词>竞品词>节庆长尾词>促销词>品类属性词。"""
    if "棉朵" in term:
        return "品牌词", "品牌词典:棉朵"
    comp = hitw(term, COMPETITOR)
    if comp:
        return "竞品词", "竞品词典:" + comp[0]
    fest = hitw(term, FESTIVAL)
    if fest and len(term) >= 4:
        return "节庆长尾词", "节庆词典:" + fest[0]
    prom = hitw(term, PROMO_D)
    if prom:
        return "促销词", "促销词典:" + prom[0]
    if fest:
        return "促销词", "节庆短词归并:" + fest[0]
    return "品类属性词", "默认品类属性"

# tid, 搜索词, 类目, {期间:(曝光,点击,订单,成交额)}
RAW = [
 ("SW-001","棉朵纸尿裤","纸尿裤",{"常态期":(52000,2600,210,39690),"618大促":(88000,5200,560,105840),"双11大促":(150000,9800,1050,198450)}),
 ("SW-002","棉朵婴儿奶粉","婴儿奶粉",{"常态期":(38000,2100,150,40200),"618大促":(62000,3900,430,115240),"双11大促":(105000,6800,780,209040)}),
 ("SW-003","棉朵旗舰店","综合",{"常态期":(30000,1500,60,8340),"618大促":(48000,2600,140,19460),"双11大促":(82000,4600,260,36140)}),
 ("SW-004","棉朵湿巾","湿巾",{"常态期":(26000,1400,120,7080),"618大促":(42000,2400,280,16520),"双11大促":(70000,4100,520,30680)}),
 ("SW-005","棉朵哪款纸尿裤好","纸尿裤",{"常态期":(9000,420,18,3402),"618大促":(14000,700,60,11340),"双11大促":(22000,1150,110,20790)}),
 ("SW-006","爱他美3段奶粉","婴儿奶粉",{"常态期":(28000,1300,40,10720),"618大促":(40000,2100,55,14740),"双11大促":(65000,3600,95,25460)}),
 ("SW-007","飞鹤星飞帆3段","婴儿奶粉",{"常态期":(22000,1000,30,8040),"618大促":(30000,1600,40,10720),"双11大促":(52000,2900,75,20100)}),
 ("SW-008","美赞臣蓝臻3段","婴儿奶粉",{"常态期":(18000,800,22,5896),"618大促":(26000,1300,30,8040),"双11大促":(42000,2200,55,14740)}),
 ("SW-009","君乐宝奶粉","婴儿奶粉",{"常态期":(15000,700,25,6700),"618大促":(21000,1100,35,9380),"双11大促":(38000,2000,60,16080)}),
 ("SW-010","合生元派星奶粉","婴儿奶粉",{"常态期":(12000,550,15,4020),"618大促":(18000,900,22,5896),"双11大促":(30000,1600,40,10720)}),
 ("SW-011","好孩子奶瓶","奶瓶",{"常态期":(10000,450,12,1548),"618大促":(15000,750,20,2580),"双11大促":(26000,1300,38,4902)}),
 ("SW-012","618纸尿裤囤货","纸尿裤",{"常态期":(300,15,0,0),"618大促":(26000,1500,180,34020),"双11大促":(44000,2700,320,60480)}),
 ("SW-013","双十一纸尿裤预售","纸尿裤",{"常态期":(200,10,0,0),"618大促":(400,15,0,0),"双11大促":(52000,3100,380,71820)}),
 ("SW-014","618奶粉优惠","婴儿奶粉",{"常态期":(150,8,0,0),"618大促":(18000,1050,140,37520),"双11大促":(24000,1500,190,50920)}),
 ("SW-015","双11湿巾囤货","湿巾",{"常态期":(250,12,0,0),"618大促":(12000,700,85,5015),"双11大促":(38000,2300,300,17700)}),
 ("SW-016","618辅食囤货","辅食米粉",{"常态期":(180,9,0,0),"618大促":(9000,520,70,5530),"双11大促":(15000,900,130,10270)}),
 ("SW-017","双十一洗护套装","洗护",{"常态期":(200,10,0,0),"618大促":(8000,450,60,5340),"双11大促":(28000,1700,220,19580)}),
 ("SW-018","618安抚用品","安抚",{"常态期":(120,6,0,0),"618大促":(6000,350,40,2760),"双11大促":(10000,600,75,5175)}),
 ("SW-019","双十一童装","童装",{"常态期":(150,7,0,0),"618大促":(5000,280,30,2970),"双11大促":(16000,950,110,10890)}),
 ("SW-020","618奶瓶囤货","奶瓶",{"常态期":(130,6,0,0),"618大促":(7000,400,50,6450),"双11大促":(12000,750,90,11610)}),
 ("SW-021","618","综合",{"常态期":(5000,200,4,556),"618大促":(30000,1400,12,1668),"双11大促":(20000,900,6,834)}),
 ("SW-022","双十一","综合",{"常态期":(4000,180,5,695),"618大促":(8000,350,6,834),"双11大促":(45000,2100,12,1668)}),
 ("SW-023","0元","综合",{"常态期":(8000,900,0,0),"618大促":(15000,1800,0,0),"双11大促":(22000,2600,0,0)}),
 ("SW-024","奶粉0元试用","婴儿奶粉",{"常态期":(3000,350,0,0),"618大促":(14000,1700,0,0),"双11大促":(19000,1400,0,0)}),
 ("SW-025","优惠","综合",{"常态期":(6000,300,3,417),"618大促":(16000,1500,9,1251),"双11大促":(22000,1100,6,834)}),
 ("SW-026","纸尿裤 便宜","纸尿裤",{"常态期":(4000,220,5,945),"618大促":(18000,2000,8,1512),"双11大促":(26000,1200,4,756)}),
 ("SW-027","免费","综合",{"常态期":(5000,550,0,0),"618大促":(9000,1100,0,0),"双11大促":(14000,800,0,0)}),
 ("SW-028","纸尿裤 NB码","纸尿裤",{"常态期":(16000,800,70,13230),"618大促":(24000,1300,160,30240),"双11大促":(40000,2200,300,56700)}),
 ("SW-029","婴儿奶粉 适度水解","婴儿奶粉",{"常态期":(12000,600,45,12060),"618大促":(18000,800,95,25460),"双11大促":(30000,1100,165,44220)}),
 ("SW-030","婴儿湿巾 无酒精","湿巾",{"常态期":(14000,750,65,3835),"618大促":(20000,1100,140,8260),"双11大促":(34000,1900,260,15340)}),
 ("SW-031","婴儿米粉 6个月","辅食米粉",{"常态期":(9000,480,38,3002),"618大促":(14000,700,90,7110),"双11大促":(24000,1250,195,15405)}),
 ("SW-032","宝宝米粉 无添加","辅食米粉",{"常态期":(7000,380,30,2370),"618大促":(11000,600,75,5925),"双11大促":(19000,1050,120,9480)}),
 ("SW-033","婴儿洗发水 温和","洗护",{"常态期":(8000,420,32,2848),"618大促":(12000,650,80,7120),"双11大促":(20000,1100,140,12460)}),
 ("SW-034","婴儿沐浴露","洗护",{"常态期":(10000,520,40,3560),"618大促":(15000,800,95,8455),"双11大促":(26000,1400,170,15130)}),
 ("SW-035","奶瓶 PPSU","奶瓶",{"常态期":(9000,450,38,4902),"618大促":(13000,700,90,11610),"双11大促":(22000,1200,160,20640)}),
 ("SW-036","玻璃奶瓶 防胀气","奶瓶",{"常态期":(7000,360,25,3225),"618大促":(10000,520,60,7740),"双11大促":(18000,950,110,14190)}),
 ("SW-037","婴儿安抚巾","安抚",{"常态期":(6000,300,28,1932),"618大促":(9000,480,70,4830),"双11大促":(16000,850,130,8970)}),
 ("SW-038","婴儿连体衣 0-3月","童装",{"常态期":(5000,240,15,1485),"618大促":(8000,400,35,3465),"双11大促":(14000,720,60,5940)}),
 ("SW-039","孕妇枕","孕妇",{"常态期":(6000,260,18,2682),"618大促":(9000,380,45,6705),"双11大促":(15000,620,80,11920)}),
 ("SW-040","孕妇奶粉","孕妇",{"常态期":(5000,280,6,894),"618大促":(16000,1900,10,1490),"双11大促":(24000,1500,5,745)}),
 ("SW-041","纸尿裤尺码对照表","纸尿裤",{"常态期":(7000,800,0,0),"618大促":(16000,1900,0,0),"双11大促":(24000,1700,0,0)}),
]

# 在投精准词（附件05输入态）与现有否定词（生效中）
IN_PROMO = ["棉朵纸尿裤","棉朵婴儿奶粉","618纸尿裤囤货","双11湿巾囤货","双十一洗护套装","618奶粉优惠","婴儿湿巾 无酒精","奶瓶 PPSU","婴儿安抚巾","纸尿裤 NB码","棉朵旗舰店"]
EX_NEG_PHRASE = ["帮宝适","花王","贝因美","巴布豆","可心柔","嫚熙"]
EX_NEG_EXACT  = ["纸尿裤 尺码对照","奶粉 价格表","婴儿 推车 攻略","湿巾 过期 处理"]
EX_NEG = [(w,"短语否定") for w in EX_NEG_PHRASE] + [(w,"精确否定") for w in EX_NEG_EXACT]

# ---------- 派生计算 ----------
TERMS = []
for tid, term, cat, mets in RAW:
    cls, rule = classify(term)
    pm = {p: mets.get(p, (0,0,0,0)) for p in PERIODS}
    promo = {k: sum(pm[p][i] for p in PROMO_PERIODS) for k,i in [("imp",0),("clk",1),("ord",2),("gmv",3)]}
    norm_m = {k: pm["常态期"][i] for k,i in [("imp",0),("clk",1),("ord",2),("gmv",3)]}
    ctr_b, cvr_b, aov_b = BENCH[cat]
    cvr = promo["ord"]/promo["clk"] if promo["clk"] else 0.0
    hitA = promo["clk"] >= N_A_CLK and promo["ord"] == 0
    hitB = promo["clk"] >= N_B_CLK and promo["ord"] < N_B_ORD and cvr < cvr_b*N_B_MULT
    hitC = cls == "竞品词" and promo["clk"] >= N_C_CLK and cvr < cvr_b
    hitH = promo["clk"] >= H_CLK and promo["ord"] >= H_ORD and cvr >= cvr_b*H_MULT
    if hitA: main = "A类零转化"
    elif hitB: main = "B类低效"
    elif hitC: main = "C类竞品"
    else: main = None
    TERMS.append(dict(tid=tid,term=term,cat=cat,cls=cls,rule=rule,mets=pm,norm=norm_m,promo=promo,
                      cvr=cvr,hitA=hitA,hitB=hitB,hitC=hitC,hitH=hitH,main=main,
                      ctr_b=ctr_b,cvr_b=cvr_b,aov_b=aov_b,in_promo=term in IN_PROMO))

# 处置与粒度（两阶段：先定否定集合，再做短语覆盖检查）
for t in TERMS:
    t["disposition"] = "否定建议" if t["main"] else ("收割建议" if t["hitH"] else "保留观察")
NEG = [t for t in TERMS if t["main"]]
NON_NEG = [t for t in TERMS if not t["main"]]
HARVEST = [t for t in TERMS if t["disposition"] == "收割建议"]
KEPT = [t for t in TERMS if t["disposition"] == "保留观察"]
for t in TERMS:
    t["gran0"] = "短语否定" if len(t["term"]) <= GRAN_MAX_LEN else "精确否定"
    t["covered"] = []
    if t["main"] and t["gran0"] == "短语否定":
        tn = norm(t["term"])
        t["covered"] = [u["term"] for u in NON_NEG if tn in norm(u["term"])]
    t["gran"] = "精确否定" if t["covered"] else (t["gran0"] if t["main"] else "-")
    t["adjusted"] = bool(t["covered"])

CLASS_ORDER = ["品牌词","竞品词","节庆长尾词","促销词","品类属性词"]
DISPO_ORDER = ["否定建议","收割建议","保留观察"]
MAIN_ORDER = ["A类零转化","B类低效","C类竞品"]

# ---------- 断言：计数闭合 ----------
assert len(TERMS) == 41 and len(RAW) == 41
assert len(HARVEST) == 11 and len(NEG) == 15 and len(KEPT) == 15
assert len(TERMS) == len(HARVEST) + len(NEG) + len(KEPT)
assert Counter(t["main"] for t in NEG) == Counter({"A类零转化":3,"B类低效":6,"C类竞品":6})
assert Counter(t["cls"] for t in TERMS) == Counter({"品牌词":5,"竞品词":6,"节庆长尾词":9,"促销词":7,"品类属性词":14})
assert {t["tid"] for t in TERMS if t["adjusted"]} == {"SW-021","SW-022","SW-025"}
assert Counter(t["gran"] for t in NEG) == Counter({"精确否定":13,"短语否定":2})
assert {t["tid"] for t in NEG if t["gran"]=="短语否定"} == {"SW-023","SW-027"}
assert not ({t["term"] for t in HARVEST} & {t["term"] for t in NEG})
assert sum(1 for t in TERMS if t["in_promo"]) == 11
assert sum(1 for t in HARVEST if t["in_promo"]) == 8
assert len({u["term"] for t in NEG if t["covered"] for u in NON_NEG if norm(t["term"]) in norm(u["term"])}) == 8
# 台账词与现有否定词互斥（生效中否定词不产生点击记录）
for t in TERMS:
    assert t["term"] not in EX_NEG_PHRASE and t["term"] not in EX_NEG_EXACT
    for w in EX_NEG_PHRASE:
        assert norm(w) not in norm(t["term"]), (t["term"], w)
# 在投词全部在台账内
assert all(w in {t["term"] for t in TERMS} for w in IN_PROMO)
# 节庆长尾词全部达到识别量级门槛
FEST_TERMS = [t for t in TERMS if t["cls"] == "节庆长尾词"]
assert len(FEST_TERMS) == 9 and all(t["promo"]["clk"] >= FEST_MIN_CLK for t in FEST_TERMS)

# ---------- 汇总指标 ----------
P_TOTAL = {p: [sum(t["mets"][p][i] for t in TERMS) for i in range(4)] for p in PERIODS}
PROMO_TOT = [sum(t["promo"][k] for t in TERMS) for k in ("imp","clk","ord","gmv")]
CLS_P = defaultdict(lambda: [0,0,0,0])
for t in TERMS:
    for p in PERIODS:
        for i in range(4): CLS_P[(t["cls"],p)][i] += t["mets"][p][i]
    for i,k in enumerate(("imp","clk","ord","gmv")): CLS_P[(t["cls"],"大促合计")][i] += t["promo"][k]
CLS_TOT = {c: [sum(CLS_P[(c,p)][i] for p in PERIODS) for i in range(4)] for c in CLASS_ORDER}
PROMO_CLS = {c: CLS_P[(c,"大促合计")] for c in CLASS_ORDER}
CAT_P = defaultdict(lambda: [0,0])
for t in TERMS:
    CAT_P[t["cat"]][0] += t["promo"]["clk"]; CAT_P[t["cat"]][1] += t["promo"]["ord"]

NEG_CLK = sum(t["promo"]["clk"] for t in NEG)
NEG_ORD = sum(t["promo"]["ord"] for t in NEG)
NEG_GMV = money(sum(D(t["promo"]["gmv"]) for t in NEG))
H_CLK_T = sum(t["promo"]["clk"] for t in HARVEST)
H_ORD_T = sum(t["promo"]["ord"] for t in HARVEST)
H_GMV_T = money(sum(D(t["promo"]["gmv"]) for t in HARVEST))
F_CLK = sum(t["promo"]["clk"] for t in FEST_TERMS)
F_ORD = sum(t["promo"]["ord"] for t in FEST_TERMS)
F_GMV = money(sum(D(t["promo"]["gmv"]) for t in FEST_TERMS))
COMP_NEG_GMV = money(sum(D(t["promo"]["gmv"]) for t in NEG if t["cls"]=="竞品词"))
# 节省测算（Decimal）
def term_bench_value(t):
    return D(t["promo"]["clk"]) * D(str(t["cvr_b"])) * D(str(t["aov_b"]))
SAVE_BENCH = money(sum(term_bench_value(t) for t in NEG))
SAVE_GAP = money(SAVE_BENCH - NEG_GMV)
SAVE_BY_MAIN = {m: dict(clk=sum(t["promo"]["clk"] for t in NEG if t["main"]==m),
                        ord=sum(t["promo"]["ord"] for t in NEG if t["main"]==m),
                        gmv=money(sum(D(t["promo"]["gmv"]) for t in NEG if t["main"]==m)),
                        bench=money(sum(term_bench_value(t) for t in NEG if t["main"]==m)))
                  for m in MAIN_ORDER}
for m in MAIN_ORDER:
    SAVE_BY_MAIN[m]["gap"] = money(SAVE_BY_MAIN[m]["bench"] - SAVE_BY_MAIN[m]["gmv"])

# 结构占比（点击口径，6位小数断言用）
def share(num, den): return num/den if den else 0.0
CLS_CLK_SHARE_N = {c: share(CLS_P[(c,"常态期")][1], P_TOTAL["常态期"][1]) for c in CLASS_ORDER}
CLS_CLK_SHARE_P = {c: share(PROMO_CLS[c][1], PROMO_TOT[1]) for c in CLASS_ORDER}
CLS_CLK_SHARE_618 = {c: share(CLS_P[(c,"618大促")][1], P_TOTAL["618大促"][1]) for c in CLASS_ORDER}
CLS_CLK_SHARE_11 = {c: share(CLS_P[(c,"双11大促")][1], P_TOTAL["双11大促"][1]) for c in CLASS_ORDER}
CLS_DELTA_PP = {c: (CLS_CLK_SHARE_P[c]-CLS_CLK_SHARE_N[c])*100 for c in CLASS_ORDER}

# ---------- 关键字面量断言 ----------
assert (len(TERMS), len(HARVEST), len(NEG), len(KEPT)) == (41,11,15,15)
assert (P_TOTAL["常态期"][1], P_TOTAL["618大促"][1], P_TOTAL["双11大促"][1]) == (22243,49895,82190)
assert (PROMO_TOT[1], PROMO_TOT[2], PROMO_TOT[3]) == (132085,10228,1633815)
assert (NEG_CLK, NEG_ORD, float(NEG_GMV)) == (48300,643,154950.0)
assert (H_CLK_T, H_ORD_T, float(H_GMV_T)) == (55915,6620,1112290.0)
assert (F_CLK, F_ORD, float(F_GMV)) == (19765,2470,358050.0)
assert float(SAVE_BENCH) == 545468.10 and float(SAVE_GAP) == 390518.10
assert COMP_NEG_GMV == D("143358.00")
assert round(CLS_CLK_SHARE_P["节庆长尾词"]*100,2) == 14.96
assert round(CLS_DELTA_PP["节庆长尾词"],2) == 14.59
assert round(CLS_DELTA_PP["促销词"],2) == 2.97
assert round(CLS_DELTA_PP["品类属性词"],2) == -7.31
assert round(CLS_DELTA_PP["品牌词"],2) == -4.83
assert round(CLS_DELTA_PP["竞品词"],2) == -5.42
CAT_ABOVE = sum(1 for c in BENCH_ORDER if CAT_P[c][1]/CAT_P[c][0] >= BENCH[c][1])
assert CAT_ABOVE == 8
assert {c for c in BENCH_ORDER if CAT_P[c][1]/max(CAT_P[c][0],1) < BENCH[c][1]} == {"孕妇","综合"}

CLOSURE_DIFFS = {
 "disposition_sum": len(HARVEST)+len(NEG)+len(KEPT)-len(TERMS),
 "ledger_rows": len(TERMS)*3 - 123,
 "main_sum": sum(Counter(t["main"] for t in NEG).values()) - len(NEG),
 "promo_clk": PROMO_TOT[1] - (P_TOTAL["618大促"][1]+P_TOTAL["双11大促"][1]),
 "save_bridge": float(SAVE_BENCH - NEG_GMV - SAVE_GAP),
 "main_bench_sum": float(sum(SAVE_BY_MAIN[m]["bench"] for m in MAIN_ORDER) - SAVE_BENCH),
 "main_gap_sum": float(sum(SAVE_BY_MAIN[m]["gap"] for m in MAIN_ORDER) - SAVE_GAP),
 "class_clk_sum": sum(PROMO_CLS[c][1] for c in CLASS_ORDER) - PROMO_TOT[1],
 "ledger_clk_total": sum(t["mets"][p][1] for t in TERMS for p in PERIODS) - (P_TOTAL["常态期"][1]+P_TOTAL["618大促"][1]+P_TOTAL["双11大促"][1]),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start_row=3):
    ws = wb.create_sheet(name)
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,start_row,j,h,bold=True,fill=HDR)
    ws.row_dimensions[start_row].height = 32
    for i,row in enumerate(rows,start_row+1):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start_row+2+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = f"A{start_row+1}"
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
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as exc:
            raise AssertionError(f"eval fail {sheet}!{coord} {formula}: {exc}")
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · 大促搜索词专项分析任务书",["项目","内容"],[
 ["分析主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["专项","618/双11大促期间站内搜索词专项复盘"],
 ["常态对照期","2026-04-01至2026-04-30（30天）"],["618大促期","2026-06-01至2026-06-18（18天）"],
 ["双11大促期","2026-10-20至2026-11-11（23天）"],["大促合计口径","618大促+双11大促两期合计"],
 ["分析对象","41个搜索词；每词覆盖3期流量成交明细，共123行"],
 ["词类口径","品牌词/竞品词/节庆长尾词/促销词/品类属性词，判定优先级见判定规则表"],
 ["输出","大促搜索词专项分析报告.xlsx（8个工作表）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"判定规则",f"{ENTITY} · 搜索词判定规则",["规则","名称","执行口径"],[
 ["R1","词类判定","品牌词（含棉朵）>竞品词（竞品词典命中）>节庆长尾词（节庆词典命中且词长≥4字符）>促销词（促销词典命中，或节庆词典命中但词长<4字符归并）>品类属性词（默认）"],
 ["R2","收割候选","大促合计口径：点击≥2000且订单≥50且CVR≥品类基准CVR×1.3"],
 ["R3","否定A类零转化","大促点击≥3000且订单=0"],
 ["R4","否定B类低效","大促点击≥1500且订单<20且CVR<品类基准CVR×0.3"],
 ["R5","否定C类竞品","词类=竞品词且大促点击≥1000且CVR<品类基准CVR"],
 ["R6","否定主因","A>B>C优先级，取首个命中的规则"],
 ["R7","否定粒度","词长≤3字符初判短语否定，否则精确否定；短语否定覆盖任一非否定词时调整为精确否定"],
 ["R8","保护词口径","非否定词=收割候选+保留观察（含在投精准词）；否定词不得覆盖保护词"],
 ["R9","节庆长尾识别","词类=节庆长尾词且大促点击≥500"],
 ["R10","节省测算","基准流量价值=Σ否定词大促点击×品类基准CVR×品类基准AOV；价值缺口=基准流量价值−实际GMV"],
 ["R11","品类对标","大促CVR/品类基准CVR≥1为高于基准，否则低于基准"],
 ["R12","精度口径","比率保留6位小数；金额Decimal+ROUND_HALF_UP保留2位；计数与金额勾稽差=0"]],[10,26,110])
sheet_table(wb,"阈值参数",f"{ENTITY} · 判定阈值参数",["参数","取值","单位/说明"],[
 ["收割-大促点击门槛",H_CLK,"次（618+双11合计）"],["收割-大促订单门槛",H_ORD,"单"],
 ["收割-CVR基准倍数",H_MULT,"×品类基准CVR"],["否定A-大促点击门槛",N_A_CLK,"次"],
 ["否定B-大促点击门槛",N_B_CLK,"次"],["否定B-大促订单上限",N_B_ORD,"单（含）"],
 ["否定B-CVR基准倍数",N_B_MULT,"×品类基准CVR"],["否定C-大促点击门槛",N_C_CLK,"次（仅竞品词）"],
 ["节庆长尾-量级门槛",FEST_MIN_CLK,"次大促点击"],["否定粒度-长度门槛",GRAN_MAX_LEN,"字符（≤3初判短语否定）"],
 ["大促合计窗口","618大促+双11大促","两期合计"],["常态对照窗口","2026-04-01至2026-04-30","30天"]],[30,14,60])
sheet_table(wb,"期间定义",f"{ENTITY} · 统计期间定义",["期间","起止日期","天数","口径"],[
 ["常态期","2026-04-01至2026-04-30",30,"两场大促前的常态流量对照期"],
 ["618大促","2026-06-01至2026-06-18",18,"618大促全周期"],
 ["双11大促","2026-10-20至2026-11-11",23,"双11预售+现货全周期"],
 ["大促合计","618大促+双11大促","41","两场大促合计口径，用于收割/否定判定"]],[14,26,10,60],None,
 ["曝光=搜索词产生的商品曝光次数；点击=进入商品/列表点击；订单=成交订单数；成交额=GMV（元）。"])
wb.save(os.path.join(ATT,"附件01_大促搜索词专项任务书与判定规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"搜索词主台账",f"{ENTITY} · 商品搜索词主台账（41词）",
 ["词ID","搜索词","所属类目"],
 [[t["tid"],t["term"],t["cat"]] for t in TERMS],[12,30,12],None,
 ["词ID为SW-001~SW-041；搜索词为用户实际输入词（含空格分词写法）；类目为商品归属类目。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 主台账字段口径",["字段","说明"],[
 ["词ID","搜索词唯一标识，与分期台账一一对应"],["搜索词","站内搜索用户输入词原文"],
 ["所属类目","词对应商品类目；跨类目泛词归入对应类目或综合类目"],
 ["词类","由词典规则判定（品牌/竞品/节庆长尾/促销/品类属性），见附件01判定规则"],
 ["在投状态","是否在投精准位以附件05在投精准词台账为准"]],[20,110])
wb.save(os.path.join(ATT,"附件02_商品搜索词主台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
det_rows=[]
for t in TERMS:
    for p in PERIODS:
        det_rows.append([t["tid"],t["term"],p,t["mets"][p][0],t["mets"][p][1],t["mets"][p][2],t["mets"][p][3]])
sheet_table(wb,"分期流量成交台账",f"{ENTITY} · 分期流量成交台账（41词×3期=123行）",
 ["词ID","搜索词","期间","曝光","点击","订单","成交额（元）"],det_rows,
 [12,30,12,12,12,10,14],{4:INT,5:INT,6:INT,7:NUM2},
 ["期间取值：常态期/618大促/双11大促；大促合计=618大促+双11大促两期相加。",
  "本台账为有效流量口径：已生效否定词不产生点击与成交记录，不在本台账范围（见附件05）。"])
sheet_table(wb,"期间口径",f"{ENTITY} · 期间与口径说明",["项目","口径"],[
 ["常态期","2026-04-01至2026-04-30，30天，两场大促前对照期"],
 ["618大促","2026-06-01至2026-06-18，18天"],
 ["双11大促","2026-10-20至2026-11-11，23天，含预售与现货"],
 ["大促合计","618大促+双11大促，41天合计，用于收割/否定/节省判定"],
 ["成交额","GMV口径，元；订单为成交订单数"],
 ["有效流量","进入商品曝光与点击链路的搜索词；已否定词不计入"]],[18,100])
wb.save(os.path.join(ATT,"附件03_分期流量成交台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"品类基准",f"{ENTITY} · 品类流量成交基准",["类目","基准CTR","基准CVR","基准客单价（元）"],
 [[c, BENCH[c][0], BENCH[c][1], BENCH[c][2]] for c in BENCH_ORDER],
 [12,12,12,18],{2:PCT6,3:PCT6,4:NUM2},
 ["基准取近90天同类目搜索流量成交均值；CTR=点击/曝光，CVR=订单/点击，客单价=成交额/订单。"])
sheet_table(wb,"节庆词典",f"{ENTITY} · 节庆词典（大促/节庆修饰词）",["词条","命中说明"],
 [[w,"节庆/大促节点修饰词"] for w in FESTIVAL],[10,60],None,
 ["含词典任一词且搜索词长度≥4字符判为节庆长尾词；长度<4字符归并为促销词。"])
sheet_table(wb,"促销词典",f"{ENTITY} · 促销词典（价格/权益修饰词）",["词条","命中说明"],
 [[w,"促销/价格权益修饰词"] for w in PROMO_D],[10,60],None,
 ["促销词典用于识别低质泛流量词；与节庆词典同时命中时节庆长尾词优先。"])
sheet_table(wb,"竞品词典",f"{ENTITY} · 竞品品牌词典",["词条","命中说明"],
 [[w,"母婴行业竞品品牌"] for w in COMPETITOR],[10,60],None,
 ["竞品词典命中即判竞品词；竞品词在大促低效时按C类规则进入否定候选。"])
wb.save(os.path.join(ATT,"附件04_品类基准与词典.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"现有否定词",f"{ENTITY} · 现有否定词台账（生效中）",["词条","粒度","状态","来源周期"],
 [[w,g,"生效中","常态期否定池"] for w,g in EX_NEG],[24,12,12,16],None,
 ["现有否定词均为生效中状态；生效中否定词不产生点击记录，与本台账搜索词互斥。"])
sheet_table(wb,"在投精准词",f"{ENTITY} · 在投精准词台账",["词条","在投位置","状态"],
 [[w,"精准匹配位","在投"] for w in IN_PROMO],[24,16,12],None,
 ["在投精准词为当前已挂精准位的搜索词；新否定词不得覆盖在投词，新收割建议需标记已在投。"])
sheet_table(wb,"冲突检查口径",f"{ENTITY} · 否定冲突检查口径",["检查项","口径"],[
 ["保护词集合","非否定词=收割候选+保留观察（含在投精准词）；否定词不得覆盖保护词"],
 ["粒度覆盖","短语否定按子串覆盖判定；覆盖任一保护词即冲突，调整为精确否定"],
 ["重复否定","新否定候选与现有否定词同词或被现有否定词覆盖时标记重复，不重复添加"],
 ["品牌安全","否定词不得包含自有品牌词棉朵；命中即品牌安全冲突"],
 ["收割∩否定","同一搜索词不得同时进入收割与否定处置；处置互斥"]],[22,100])
wb.save(os.path.join(ATT,"附件05_现有否定与在投词台账.xlsx"))

# ---------- deliverable ----------
S_OV, S_DE, S_JD, S_ST, S_FE, S_DP, S_SV, S_RU = "分析结论总览","词级指标复算","词级大促判定","结构变化分析","节庆长尾词识别","否定与收割判定","节省测算与勾稽","口径说明"
wb=openpyxl.Workbook(); ws=wb.active; ws.title=S_OV
ws.cell(1,1,f"{ENTITY} · 大促搜索词专项分析报告（618+双11）").font=TF; ws.merge_cells("A1:F1")
params=[
 ("常态期窗口","2026-04-01至2026-04-30（30天）"),("618大促窗口","2026-06-01至2026-06-18（18天）"),
 ("双11大促窗口","2026-10-20至2026-11-11（23天）"),("大促合计口径","618大促+双11大促"),
 ("收割-大促点击门槛",H_CLK),("收割-大促订单门槛",H_ORD),("收割-CVR基准倍数",H_MULT),
 ("否定A-大促点击门槛",N_A_CLK),("否定B-大促点击门槛",N_B_CLK),("否定B-大促订单上限",N_B_ORD),
 ("否定B-CVR基准倍数",N_B_MULT),("否定C-大促点击门槛",N_C_CLK),
 ("节庆长尾-量级门槛",FEST_MIN_CLK),("否定粒度-长度门槛",GRAN_MAX_LEN),
]
for i,(a,b) in enumerate(params,3):
    put(ws,i,1,a,bold=True); put(ws,i,2,b,fmt=INT if isinstance(b,int) else ('0.0' if isinstance(b,float) else None))
for j,h in enumerate(["模块","结果","依据"],1): put(ws,19,j,h,bold=True,fill=HDR)
D8, D9 = f"'{S_DE}'!$A$4:$A$126", f"'{S_DE}'!$E$4:$E$126"  # D9=期间列，用于大促/常态期筛选
JD_Y, JD_Z = f"'{S_JD}'!$Y$4:$Y$44", f"'{S_JD}'!$Z$4:$Z$44"
kpi=[
 ("搜索词总数",(f"=COUNTA('{S_JD}'!A4:A44)",41),"41词×3期=123行明细"),
 ("覆盖期间数",3,"常态期/618大促/双11大促"),
 ("覆盖品类数",10,"附件04品类基准"),
 ("词类数",5,"品牌/竞品/节庆长尾/促销/品类属性"),
 ("大促点击合计",(f"=SUMIFS('{S_DE}'!$G$4:$G$126,{D9},\"618大促\")+SUMIFS('{S_DE}'!$G$4:$G$126,{D9},\"双11大促\")",132085),"618+双11两期合计"),
 ("大促订单合计",(f"=SUMIFS('{S_DE}'!$I$4:$I$126,{D9},\"618大促\")+SUMIFS('{S_DE}'!$I$4:$I$126,{D9},\"双11大促\")",10228),"同上"),
 ("大促成交额合计",(f"=SUMIFS('{S_DE}'!$K$4:$K$126,{D9},\"618大促\")+SUMIFS('{S_DE}'!$K$4:$K$126,{D9},\"双11大促\")",1633815.0),"同上"),
 ("常态期点击合计",(f"=SUMIFS('{S_DE}'!$G$4:$G$126,{D9},\"常态期\")",22243),"对照期"),
 ("收割建议数",(f"=COUNTIF('{S_JD}'!Y4:Y44,\"收割建议\")",11),"大促合计口径"),
 ("收割其中在投",(f"=COUNTIFS('{S_JD}'!Y4:Y44,\"收割建议\",'{S_JD}'!Z4:Z44,\"是\")",8),"已在投精准位"),
 ("收割新增建议",(f"=COUNTIFS('{S_JD}'!Y4:Y44,\"收割建议\",'{S_JD}'!Z4:Z44,\"否\")",3),"新增收割建议"),
 ("否定建议数",(f"=COUNTIF('{S_JD}'!Y4:Y44,\"否定建议\")",15),"A/B/C三规则"),
 ("否定主因A类",(f"=COUNTIF('{S_JD}'!T4:T44,\"A类零转化\")",3),"零转化"),
 ("否定主因B类",(f"=COUNTIF('{S_JD}'!T4:T44,\"B类低效\")",6),"低效"),
 ("否定主因C类",(f"=COUNTIF('{S_JD}'!T4:T44,\"C类竞品\")",6),"竞品"),
 ("保留观察数",(f"=COUNTIF('{S_JD}'!Y4:Y44,\"保留观察\")",15),"未达收割/否定门槛"),
 ("处置合计",("=B28+B31+B35",41),"收割+否定+保留"),
 ("覆盖冲突词数",(f"=COUNTIF('{S_JD}'!V4:V44,1)",3),"短语否定覆盖保护词"),
 ("粒度调整数",(f"=COUNTIF('{S_JD}'!V4:V44,1)",3),"冲突词全部调整"),
 ("最终精确否定",(f"=COUNTIF('{S_JD}'!X4:X44,\"精确否定\")",13),"调整后粒度"),
 ("最终短语否定",(f"=COUNTIF('{S_JD}'!X4:X44,\"短语否定\")",2),"0元/免费"),
 ("否定大促点击合计",(f"='{S_SV}'!$B$24",48300),"节省测算表"),
 ("否定基准流量价值",(f"='{S_SV}'!$B$25",545468.10),"基准口径"),
 ("价值缺口合计",(f"='{S_SV}'!$B$27",390518.10),"基准−实际GMV"),
 ("否定点击占大促比",(f"=B41/B24",NEG_CLK/PROMO_TOT[1]),"节省占比"),
]
for i,row in enumerate(kpi,20):
    for j,v in enumerate(row,1):
        if j!=2: fmt=None
        elif row[0]=="否定点击占大促比": fmt=PCT6
        elif row[0] in ("大促成交额合计","否定基准流量价值","价值缺口合计"): fmt=NUM2
        else: fmt=INT
        put(ws,i,j,v,fmt=fmt)
# 处置闭合校验
put(ws,46,1,"处置闭合校验",bold=True); ws.merge_cells("A46:F46")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,47,j,h,bold=True,fill=HDR)
closure=[
 ("处置三分支合计","=B28+B31+B35",41,f"=COUNTA('{S_JD}'!A4:A44)",41,"收割+否定+保留=41"),
 ("收割内部闭合","=B29+B30",11,"=B28",11,"在投8+新增3=收割11"),
 ("节庆长尾识别数",f"=COUNTA('{S_FE}'!A5:A13)",9,9,9,"9词全部达量级门槛"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(closure,48):
    put(ws,i,1,name); put(ws,i,2,(lf,lv) if isinstance(lf,str) and lf.startswith("=") else lf,fmt=INT); put(ws,i,3,(rf,rv) if isinstance(rf,str) and rf.startswith("=") else rv,fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=INT); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[26,34,60]); wrap_all(ws,1)

# 词级指标复算
ws=wb.create_sheet(S_DE)
ws.cell(1,1,f"{ENTITY} · 词级指标复算（41词×3期=123行）").font=TF; ws.merge_cells("A1:L1")
dh=["词ID","搜索词","类目","词类","期间","曝光","点击","CTR","订单","CVR","成交额（元）","客单价（元）"]
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
r=4
for t in TERMS:
    for p in PERIODS:
        imp,clk,ord_,gmv=t["mets"][p]
        vals=[t["tid"],t["term"],t["cat"],t["cls"],p,imp,clk,
              (f"=G{r}/MAX(F{r},1)",clk/imp if imp else 0.0),
              ord_,(f"=I{r}/MAX(G{r},1)",ord_/clk if clk else 0.0),
              gmv,(f"=K{r}/MAX(I{r},1)",gmv/ord_ if ord_ else float(gmv))]
        fmts={6:INT,7:INT,9:INT,11:NUM2,12:NUM2,8:PCT6,10:PCT6}
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
        r+=1
assert r-4 == 123
autowidth(ws,[12,30,12,12,12,12,12,12,10,12,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 词级大促判定
ws=wb.create_sheet(S_JD)
ws.cell(1,1,f"{ENTITY} · 词级大促判定（大促合计口径）").font=TF; ws.merge_cells("A1:Z1")
jh=["词ID","搜索词","类目","词类","命中规则","大促曝光","大促点击","大促订单","大促成交额","大促CTR","大促CVR","大促客单价","基准CTR","基准CVR","基准客单价","否定A命中","否定B命中","否定C命中","收割命中","否定主因","初判粒度","覆盖冲突","覆盖保护词","调整后粒度","处置","在投精准词"]
for j,h in enumerate(jh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
BENCH_RD=f"'{S_RU}'!$A$17:$D$26"
for idx,t in enumerate(TERMS):
    r=idx+4
    p=t["promo"]
    def ps(col):
        return (f"=SUMIFS('{S_DE}'!${col}$4:${col}$126,'{S_DE}'!$A$4:$A$126,$A{r},'{S_DE}'!$E$4:$E$126,\"618大促\")"
                f"+SUMIFS('{S_DE}'!${col}$4:${col}$126,'{S_DE}'!$A$4:$A$126,$A{r},'{S_DE}'!$E$4:$E$126,\"双11大促\")")
    vals=[
     t["tid"],t["term"],t["cat"],t["cls"],t["rule"],
     (ps("F"),p["imp"]),(ps("G"),p["clk"]),(ps("I"),p["ord"]),(ps("K"),float(p["gmv"])),
     (f"=G{r}/MAX(F{r},1)",p["clk"]/p["imp"] if p["imp"] else 0.0),
     (f"=H{r}/MAX(G{r},1)",p["ord"]/p["clk"] if p["clk"] else 0.0),
     (f"=I{r}/MAX(H{r},1)",p["gmv"]/p["ord"] if p["ord"] else float(p["gmv"])),
     (f"=VLOOKUP($C{r},{BENCH_RD},2,FALSE)",t["ctr_b"]),
     (f"=VLOOKUP($C{r},{BENCH_RD},3,FALSE)",t["cvr_b"]),
     (f"=VLOOKUP($C{r},{BENCH_RD},4,FALSE)",t["aov_b"]),
     (f"=IF(AND(G{r}>='分析结论总览'!$B$10,H{r}=0),1,0)",1 if t["hitA"] else 0),
     (f"=IF(AND(G{r}>='分析结论总览'!$B$11,H{r}<'分析结论总览'!$B$12,K{r}<N{r}*'分析结论总览'!$B$13),1,0)",1 if t["hitB"] else 0),
     (f"=IF(AND(D{r}=\"竞品词\",G{r}>='分析结论总览'!$B$14,K{r}<N{r}),1,0)",1 if t["hitC"] else 0),
     (f"=IF(AND(G{r}>='分析结论总览'!$B$7,H{r}>='分析结论总览'!$B$8,K{r}>=N{r}*'分析结论总览'!$B$9),1,0)",1 if t["hitH"] else 0),
     (f"=IF(P{r}=1,\"A类零转化\",IF(Q{r}=1,\"B类低效\",IF(R{r}=1,\"C类竞品\",\"-\")))",t["main"] or "-"),
     (f"=IF(T{r}<>\"-\",IF(LEN(B{r})<='分析结论总览'!$B$16,\"短语否定\",\"精确否定\"),\"-\")",t["gran0"] if t["main"] else "-"),
     1 if t["adjusted"] else 0,
     "、".join(t["covered"]) if t["covered"] else "-",
     (f"=IF(T{r}<>\"-\",IF(V{r}=1,\"精确否定\",U{r}),\"-\")",t["gran"] if t["main"] else "-"),
     (f"=IF(T{r}<>\"-\",\"否定建议\",IF(S{r}=1,\"收割建议\",\"保留观察\"))",t["disposition"]),
     "是" if t["in_promo"] else "否",
    ]
    fmts={6:INT,7:INT,8:INT,9:NUM2,10:PCT6,11:PCT6,12:NUM2,13:PCT6,14:PCT6,15:NUM2,16:INT,17:INT,18:INT,19:INT,22:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[12,28,12,12,16,12,12,10,14,11,11,12,11,11,12,10,10,10,10,12,12,10,30,12,12,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 结构变化分析
ws=wb.create_sheet(S_ST)
ws.cell(1,1,f"{ENTITY} · 词类结构变化分析（点击占比）").font=TF; ws.merge_cells("A1:I1")
put(ws,3,1,"分期×词类结构",bold=True); ws.merge_cells("A3:I3")
sh=["期间","词类","曝光","点击","订单","成交额（元）","点击占比","订单占比","成交额占比"]
for j,h in enumerate(sh,1): put(ws,4,j,h,bold=True,fill=HDR)
r=5
for p in PERIODS:
    for c in CLASS_ORDER:
        v=CLS_P[(c,p)]
        vals=[p,c,
          (f"=SUMIFS('{S_DE}'!$F$4:$F$126,'{S_DE}'!$D$4:$D$126,$B{r},'{S_DE}'!$E$4:$E$126,$A{r})",v[0]),
          (f"=SUMIFS('{S_DE}'!$G$4:$G$126,'{S_DE}'!$D$4:$D$126,$B{r},'{S_DE}'!$E$4:$E$126,$A{r})",v[1]),
          (f"=SUMIFS('{S_DE}'!$I$4:$I$126,'{S_DE}'!$D$4:$D$126,$B{r},'{S_DE}'!$E$4:$E$126,$A{r})",v[2]),
          (f"=SUMIFS('{S_DE}'!$K$4:$K$126,'{S_DE}'!$D$4:$D$126,$B{r},'{S_DE}'!$E$4:$E$126,$A{r})",float(v[3])),
          (f"=D{r}/SUMIF($A$5:$A$19,$A{r},$D$5:$D$19)",share(v[1],P_TOTAL[p][1])),
          (f"=E{r}/SUMIF($A$5:$A$19,$A{r},$E$5:$E$19)",share(v[2],P_TOTAL[p][2])),
          (f"=F{r}/SUMIF($A$5:$A$19,$A{r},$F$5:$F$19)",share(v[3],P_TOTAL[p][3]))]
        fmts={3:INT,4:INT,5:INT,6:NUM2,7:PCT6,8:PCT6,9:PCT6}
        for j,x in enumerate(vals,1): put(ws,r,j,x,fmt=fmts.get(j))
        r+=1
assert r-5 == 15
put(ws,21,1,"大促合计×词类结构",bold=True); ws.merge_cells("A21:I21")
sh2=["词类","大促曝光","大促点击","大促订单","大促成交额（元）","大促点击占比","大促订单占比","大促成交额占比","大促vs常态点击占比差(pp)"]
for j,h in enumerate(sh2,1): put(ws,22,j,h,bold=True,fill=HDR)
SEC_A_NORM_ROW={"品牌词":5,"竞品词":6,"节庆长尾词":7,"促销词":8,"品类属性词":9}
for i,c in enumerate(CLASS_ORDER):
    r=23+i; v=PROMO_CLS[c]
    def ps2(col):
        return (f"=SUMIFS('{S_DE}'!${col}$4:${col}$126,'{S_DE}'!$D$4:$D$126,$A{r},'{S_DE}'!$E$4:$E$126,\"618大促\")"
                f"+SUMIFS('{S_DE}'!${col}$4:${col}$126,'{S_DE}'!$D$4:$D$126,$A{r},'{S_DE}'!$E$4:$E$126,\"双11大促\")")
    vals=[c,
      (ps2("F"),v[0]),(ps2("G"),v[1]),(ps2("I"),v[2]),(ps2("K"),float(v[3])),
      (f"=C{r}/SUM($C$23:$C$27)",share(v[1],PROMO_TOT[1])),
      (f"=D{r}/SUM($D$23:$D$27)",share(v[2],PROMO_TOT[2])),
      (f"=E{r}/SUM($E$23:$E$27)",share(v[3],PROMO_TOT[3])),
      (f"=(F{r}-G{SEC_A_NORM_ROW[c]})*100",CLS_DELTA_PP[c])]
    fmts={2:INT,3:INT,4:INT,5:NUM2,6:PCT6,7:PCT6,8:PCT6,9:'0.00'}
    for j,x in enumerate(vals,1): put(ws,r,j,x,fmt=fmts.get(j))
put(ws,29,1,"品类基准对标（大促口径）",bold=True); ws.merge_cells("A29:G29")
sh3=["类目","大促点击","大促订单","大促CVR","基准CVR","对标倍数","对标结论"]
for j,h in enumerate(sh3,1): put(ws,30,j,h,bold=True,fill=HDR)
for i,c in enumerate(BENCH_ORDER):
    r=31+i; clk,ord_=CAT_P[c]
    vals=[c,
      (f"=SUMIFS('{S_DE}'!$G$4:$G$126,'{S_DE}'!$C$4:$C$126,$A{r},'{S_DE}'!$E$4:$E$126,\"618大促\")+SUMIFS('{S_DE}'!$G$4:$G$126,'{S_DE}'!$C$4:$C$126,$A{r},'{S_DE}'!$E$4:$E$126,\"双11大促\")",clk),
      (f"=SUMIFS('{S_DE}'!$I$4:$I$126,'{S_DE}'!$C$4:$C$126,$A{r},'{S_DE}'!$E$4:$E$126,\"618大促\")+SUMIFS('{S_DE}'!$I$4:$I$126,'{S_DE}'!$C$4:$C$126,$A{r},'{S_DE}'!$E$4:$E$126,\"双11大促\")",ord_),
      (f"=C{r}/MAX(B{r},1)",ord_/clk if clk else 0.0),
      (f"=VLOOKUP($A{r},{BENCH_RD},3,FALSE)",BENCH[c][1]),
      (f"=D{r}/E{r}",(ord_/clk)/BENCH[c][1] if clk else 0.0),
      (f"=IF(F{r}>=1,\"高于基准\",\"低于基准\")","高于基准" if ord_/clk >= BENCH[c][1] else "低于基准")]
    fmts={2:INT,3:INT,4:PCT6,5:PCT6,6:'0.000'}
    for j,x in enumerate(vals,1): put(ws,r,j,x,fmt=fmts.get(j))
autowidth(ws,[14,16,12,12,12,14,14,14,16]); wrap_all(ws,1); ws.freeze_panes="A5"

# 节庆长尾词识别
ws=wb.create_sheet(S_FE)
ws.cell(1,1,f"{ENTITY} · 节庆长尾词识别（大促口径）").font=TF; ws.merge_cells("A1:L1")
put(ws,3,1,"识别口径：词类=节庆长尾词且大促点击≥500；放大倍数=大促点击/常态点击",bold=True); ws.merge_cells("A3:L3")
fh=["词ID","搜索词","类目","大促点击","大促订单","大促成交额（元）","常态点击","常态订单","点击放大倍数","大促CVR","基准CVR","识别结论"]
for j,h in enumerate(fh,1): put(ws,4,j,h,bold=True,fill=HDR)
for i,t in enumerate(FEST_TERMS):
    r=5+i; src=TERMS.index(t)+4
    vals=[t["tid"],t["term"],t["cat"],
      (f"='{S_JD}'!G{src}",t["promo"]["clk"]),(f"='{S_JD}'!H{src}",t["promo"]["ord"]),(f"='{S_JD}'!I{src}",float(t["promo"]["gmv"])),
      (f"=SUMIFS('{S_DE}'!$G$4:$G$126,'{S_DE}'!$A$4:$A$126,$A{r},'{S_DE}'!$E$4:$E$126,\"常态期\")",t["norm"]["clk"]),
      (f"=SUMIFS('{S_DE}'!$I$4:$I$126,'{S_DE}'!$A$4:$A$126,$A{r},'{S_DE}'!$E$4:$E$126,\"常态期\")",t["norm"]["ord"]),
      (f"=D{r}/MAX(G{r},1)",t["promo"]["clk"]/max(t["norm"]["clk"],1)),
      (f"=E{r}/MAX(D{r},1)",t["promo"]["ord"]/t["promo"]["clk"] if t["promo"]["clk"] else 0.0),
      (f"=VLOOKUP($C{r},{BENCH_RD},3,FALSE)",t["cvr_b"]),
      (f"=IF(D{r}>='分析结论总览'!$B$15,\"识别为节庆长尾词\",\"未达量级门槛\")","识别为节庆长尾词")]
    fmts={4:INT,5:INT,6:NUM2,7:INT,8:INT,9:'0.00',10:PCT6,11:PCT6}
    for j,x in enumerate(vals,1): put(ws,r,j,x,fmt=fmts.get(j))
autowidth(ws,[12,26,12,12,10,14,12,10,14,11,11,18]); wrap_all(ws,1); ws.freeze_panes="A5"

# 否定与收割判定
ws=wb.create_sheet(S_DP)
ws.cell(1,1,f"{ENTITY} · 否定词处置与收割词判定").font=TF; ws.merge_cells("A1:M1")
put(ws,3,1,"否定词处置明细（15词，按词ID序）",bold=True); ws.merge_cells("A3:M3")
dh2=["词ID","搜索词","类目","否定主因","大促点击","大促订单","大促CVR","初判粒度","覆盖冲突","覆盖保护词","调整后粒度","处置动作","节省点击"]
for j,h in enumerate(dh2,1): put(ws,4,j,h,bold=True,fill=HDR)
for i,t in enumerate(NEG):
    r=5+i; src=TERMS.index(t)+4
    vals=[t["tid"],t["term"],t["cat"],
      (f"='{S_JD}'!T{src}",t["main"]),(f"='{S_JD}'!G{src}",t["promo"]["clk"]),(f"='{S_JD}'!H{src}",t["promo"]["ord"]),
      (f"='{S_JD}'!K{src}",t["cvr"]),(f"='{S_JD}'!U{src}",t["gran0"]),(f"='{S_JD}'!V{src}",1 if t["adjusted"] else 0),
      (f"='{S_JD}'!W{src}","、".join(t["covered"]) if t["covered"] else "-"),
      (f"='{S_JD}'!X{src}",t["gran"]),
      (f"=IF(I{r}=1,\"粒度调整：短语→精确\",\"按初判粒度新增否定\")","粒度调整：短语→精确" if t["adjusted"] else "按初判粒度新增否定"),
      (f"=E{r}",t["promo"]["clk"])]
    fmts={5:INT,6:INT,7:PCT6,9:INT}
    for j,x in enumerate(vals,1): put(ws,r,j,x,fmt=fmts.get(j))
put(ws,21,1,"收割词明细（11词）",bold=True); ws.merge_cells("A21:I21")
hh=["词ID","搜索词","类目","大促点击","大促订单","大促CVR","基准CVR","在投精准词","建议动作"]
for j,h in enumerate(hh,1): put(ws,22,j,h,bold=True,fill=HDR)
for i,t in enumerate(HARVEST):
    r=23+i; src=TERMS.index(t)+4
    vals=[t["tid"],t["term"],t["cat"],
      (f"='{S_JD}'!G{src}",t["promo"]["clk"]),(f"='{S_JD}'!H{src}",t["promo"]["ord"]),(f"='{S_JD}'!K{src}",t["cvr"]),
      (f"='{S_JD}'!N{src}",t["cvr_b"]),(f"='{S_JD}'!Z{src}","是" if t["in_promo"] else "否"),
      (f"=IF(H{r}=\"是\",\"已在投精准位，维持加权\",\"新增收割建议\")","已在投精准位，维持加权" if t["in_promo"] else "新增收割建议")]
    fmts={4:INT,5:INT,6:PCT6,7:PCT6}
    for j,x in enumerate(vals,1): put(ws,r,j,x,fmt=fmts.get(j))
put(ws,35,1,"冲突检查与分类闭合",bold=True); ws.merge_cells("A35:F35")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,36,j,h,bold=True,fill=HDR)
JD=f"'{S_JD}'"
checks=[
 ("否定候选数",f"=COUNTIF({JD}!Y4:Y44,\"否定建议\")",15,"=15",15,"A/B/C三规则并集"),
 ("收割候选数",f"=COUNTIF({JD}!Y4:Y44,\"收割建议\")",11,"=11",11,"收割门槛"),
 ("保留观察数",f"=COUNTIF({JD}!Y4:Y44,\"保留观察\")",15,"=15",15,"未达门槛"),
 ("处置闭合",("=B37+B38+B39",41),41,f"=COUNTA({JD}!A4:A44)",41,"收割+否定+保留=41"),
 ("覆盖冲突词数",f"=COUNTIF({JD}!V4:V44,1)",3,"=3",3,"短语否定覆盖保护词"),
 ("粒度调整数",f"=COUNTIF({JD}!V4:V44,1)",3,"=3",3,"冲突词全部调整为精确否定"),
 ("最终短语否定",f"=COUNTIF({JD}!X4:X44,\"短语否定\")",2,"=2",2,"0元/免费"),
 ("最终精确否定",f"=COUNTIF({JD}!X4:X44,\"精确否定\")",13,"=13",13,"含3词粒度调整"),
 ("否定主因A类",f"=COUNTIF({JD}!T4:T44,\"A类零转化\")",3,"=3",3,"零转化"),
 ("否定主因B类",f"=COUNTIF({JD}!T4:T44,\"B类低效\")",6,"=6",6,"低效"),
 ("否定主因C类",f"=COUNTIF({JD}!T4:T44,\"C类竞品\")",6,"=6",6,"竞品"),
 ("在投词数（台账内）",f"=COUNTIF({JD}!Z4:Z44,\"是\")",11,"=11",11,"附件05在投精准词"),
 ("收割∩在投",f"=COUNTIFS({JD}!Y4:Y44,\"收割建议\",{JD}!Z4:Z44,\"是\")",8,"=8",8,"已在投精准位"),
 ("新增收割建议",f"=COUNTIFS({JD}!Y4:Y44,\"收割建议\",{JD}!Z4:Z44,\"否\")",3,"=3",3,"棉朵湿巾/双十一纸尿裤预售/婴儿沐浴露"),
 ("在投未收割",("=B48-B49",3),3,"=3",3,"在投但未达收割门槛"),
 ("收割内部闭合",("=B49+B50",11),11,"=B38",11,"在投8+新增3=收割11"),
 ("节庆长尾识别数",f"=COUNTA('{S_FE}'!A5:A13)",9,"=9",9,"全部达量级门槛"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(checks,37):
    put(ws,i,1,name)
    put(ws,i,2,lf if isinstance(lf,tuple) else (lf,lv),fmt=INT)
    put(ws,i,3,rf if isinstance(rf,tuple) else (rf,rv),fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=INT); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[12,26,12,12,12,12,12,14,30,26,14,22,12]); wrap_all(ws,1)

# 节省测算与勾稽
ws=wb.create_sheet(S_SV)
ws.cell(1,1,f"{ENTITY} · 否定词节省测算与勾稽").font=TF; ws.merge_cells("A1:H1")
put(ws,3,1,"否定词节省明细（15词）",bold=True); ws.merge_cells("A3:H3")
sh4=["词ID","搜索词","大促点击","基准CVR","基准客单价（元）","基准流量价值（元）","实际GMV（元）","价值缺口（元）"]
for j,h in enumerate(sh4,1): put(ws,4,j,h,bold=True,fill=HDR)
for i,t in enumerate(NEG):
    r=5+i; src=TERMS.index(t)+4
    bench_val=float(D(t["promo"]["clk"])*D(str(t["cvr_b"]))*D(str(t["aov_b"])))
    gap_val=bench_val-t["promo"]["gmv"]
    vals=[t["tid"],t["term"],
      (f"='{S_JD}'!G{src}",t["promo"]["clk"]),(f"='{S_JD}'!N{src}",t["cvr_b"]),(f"='{S_JD}'!O{src}",t["aov_b"]),
      (f"=C{r}*D{r}*E{r}",bench_val),(f"='{S_JD}'!I{src}",float(t["promo"]["gmv"])),(f"=F{r}-G{r}",gap_val)]
    fmts={3:INT,4:PCT6,5:NUM2,6:NUM2,7:NUM2,8:NUM2}
    for j,x in enumerate(vals,1): put(ws,r,j,x,fmt=fmts.get(j))
put(ws,21,1,"节省汇总",bold=True); ws.merge_cells("A21:B21")
JD2=f"'{S_JD}'"; DP=f"'{S_DP}'"
summ=[
 ("否定词数",(f"=COUNTA(A5:A19)",15)),
 ("大促点击合计",(f"=SUM(C5:C19)",48300)),
 ("基准流量价值合计",(f"=SUM(F5:F19)",545468.10)),
 ("实际GMV合计",(f"=SUM(G5:G19)",154950.00)),
 ("价值缺口合计",(f"=SUM(H5:H19)",390518.10)),
 ("否定点击占大促比",(f"=B24/SUM('{S_ST}'!C23:C27)",NEG_CLK/PROMO_TOT[1])),
 ("A类零转化点击",(f"=SUMIFS({DP}!E5:E19,{DP}!D5:D19,\"A类零转化\")",11100)),
 ("B类低效点击",(f"=SUMIFS({DP}!E5:E19,{DP}!D5:D19,\"B类低效\")",15850)),
 ("C类竞品点击",(f"=SUMIFS({DP}!E5:E19,{DP}!D5:D19,\"C类竞品\")",21350)),
]
for i,(a,b) in enumerate(summ,23):
    put(ws,i,1,a,bold=True); put(ws,i,2,b,fmt=PCT6 if i==28 else INT if i in (23,24,29,30,31) else NUM2)
put(ws,32,1,"勾稽校验",bold=True); ws.merge_cells("A32:F32")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,33,j,h,bold=True,fill=HDR)
vchecks=[
 ("否定词数闭合","=B23",15,f"=COUNTIF({JD2}!Y4:Y44,\"否定建议\")",15,"节省表=判定表否定数"),
 ("点击闭合","=B24",48300,f"=SUM({DP}!E5:E19)",48300,"节省表=否定处置表点击"),
 ("金额勾稽","=B25-B26",390518.10,"=B27",390518.10,"基准价值−实际GMV=价值缺口"),
 ("分项闭合","=SUM(B29:B31)",48300,"=B24",48300,"A+B+C点击=否定点击合计"),
 ("缺口闭合","=SUM(H5:H19)",390518.10,"=B25-B26",390518.10,"逐词缺口合计=汇总缺口"),
 ("覆盖闭合","=COUNTA(A5:A19)",15,f"=COUNTIF({JD2}!Y4:Y44,\"否定建议\")",15,"明细词数=判定否定数"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(vchecks,34):
    vf=NUM2 if i in (36,38) else INT
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=vf); put(ws,i,3,(rf,rv),fmt=vf)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=vf); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[12,26,12,12,16,18,16,16]); wrap_all(ws,1)

# 口径说明
ws=wb.create_sheet(S_RU)
ws.cell(1,1,f"{ENTITY} · 判定口径与源数据快照").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("分析对象","棉朵BloomBaby站内搜索词大促专项复盘；常态期对照+618/双11两场大促"),
 ("期间口径","常态期2026-04-01~04-30（30天）；618大促2026-06-01~06-18（18天）；双11大促2026-10-20~11-11（23天）；大促合计=618+双11"),
 ("词类判定","品牌词(含棉朵)>竞品词(竞品词典)>节庆长尾词(节庆词典且词长≥4字符)>促销词(促销词典，或节庆词典但词长<4字符归并)>品类属性词(默认)"),
 ("收割规则","大促合计：点击≥2000且订单≥50且CVR≥品类基准CVR×1.3"),
 ("否定规则","A类零转化(点击≥3000且订单=0)；B类低效(点击≥1500且订单<20且CVR<基准×0.3)；C类竞品(竞品词且点击≥1000且CVR<基准)；主因A>B>C"),
 ("否定粒度","词长≤3字符初判短语否定，否则精确否定；短语否定覆盖任一非否定词时调整为精确否定"),
 ("保护词口径","非否定词=收割候选+保留观察（含在投精准词）；否定词不得覆盖"),
 ("节省口径","基准流量价值=Σ否定词大促点击×品类基准CVR×品类基准AOV；价值缺口=基准−实际GMV"),
 ("对标口径","大促CVR/品类基准CVR≥1为高于基准"),
 ("精度","比率0.000000%；金额Decimal+ROUND_HALF_UP 2位；勾稽差=0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for i,(a,b) in enumerate(notes,4): put(ws,i,1,a); put(ws,i,2,b)
# 品类基准表：标题15、表头16、数据17-26（VLOOKUP区间$A$17:$D$26）
put(ws,15,1,"品类基准表（附件04同源）",bold=True); ws.merge_cells("A15:D15")
for j,h in enumerate(["类目","基准CTR","基准CVR","基准客单价（元）"],1): put(ws,16,j,h,bold=True,fill=HDR)
for i,c in enumerate(BENCH_ORDER):
    r=17+i
    for j,v in enumerate([c,BENCH[c][0],BENCH[c][1],BENCH[c][2]],1):
        put(ws,r,j,v,fmt=PCT6 if j in (2,3) else NUM2 if j==4 else None)
# 词典与台账快照（标题行、表头行、数据行顺序排布，不与基准表重叠）
snap_specs=[
 ("节庆词典（附件04同源）",29,["词条","命中说明"],[[w,"节庆/大促节点修饰词"] for w in FESTIVAL]),
 ("促销词典（附件04同源）",43,["词条","命中说明"],[[w,"促销/价格权益修饰词"] for w in PROMO_D]),
 ("竞品词典（附件04同源）",65,["词条","命中说明"],[[w,"母婴行业竞品品牌"] for w in COMPETITOR]),
 ("在投精准词（附件05同源）",86,["词条","在投位置","状态"],[[w,"精准匹配位","在投"] for w in IN_PROMO]),
 ("现有否定词（附件05同源，生效中）",100,["词条","粒度","状态","来源周期"],[[w,g,"生效中","常态期否定池"] for w,g in EX_NEG]),
]
for title,start,headers,rows in snap_specs:
    put(ws,start,1,title,bold=True); ws.merge_cells(start_row=start,start_column=1,end_row=start,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,start+1,j,h,bold=True,fill=HDR)
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1): put(ws,start+2+i,j,v)
autowidth(ws,[24,60,16,18]); wrap_all(ws,1)

# Save and independent readback validation.
name="大促搜索词专项分析报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final dispositions from read-back evidence fields.
detail=wv[S_JD]
for idx,t in enumerate(TERMS):
    r=idx+4
    main=detail.cell(r,20).value; hitH=detail.cell(r,19).value
    expected="否定建议" if main!="-" else ("收割建议" if hitH==1 else "保留观察")
    assert expected == detail.cell(r,25).value,(idx,expected,detail.cell(r,25).value)
assert sum(wv[S_DP].cell(r,2).value for r in range(37,40)) == 41
assert all(wv[S_SV].cell(r,5).value=="通过" for r in range(34,40))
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
ids_by_dispo={s:"、".join(t["tid"] for t in TERMS if t["disposition"]==s) for s in DISPO_ORDER}
ids_neg_by_main={m:"、".join(t["tid"] for t in NEG if t["main"]==m) for m in MAIN_ORDER}
ids_conflict=[t["tid"] for t in NEG if t["adjusted"]]
ids_harvest_new=[t["tid"] for t in HARVEST if not t["in_promo"]]
ids_harvest_in=[t["tid"] for t in HARVEST if t["in_promo"]]
neg_share=NEG_CLK/PROMO_TOT[1]
TODAY=date.today().isoformat()

stats_core={
 "term_total":len(TERMS),"ledger_rows":len(TERMS)*3,"class_counts":dict(Counter(t["cls"] for t in TERMS)),
 "disposition_counts":{s:sum(1 for t in TERMS if t["disposition"]==s) for s in DISPO_ORDER},
 "disposition_ids":{k:v.split("、") for k,v in ids_by_dispo.items()},
 "neg_main_counts":{m:sum(1 for t in NEG if t["main"]==m) for m in MAIN_ORDER},
 "neg_main_ids":{k:v.split("、") for k,v in ids_neg_by_main.items()},
 "granularity_final":dict(Counter(t["gran"] for t in NEG)),
 "granularity_initial":dict(Counter(t["gran0"] for t in NEG if t["main"])),
 "conflict_terms":ids_conflict,"covered_mentions":sum(len(t["covered"]) for t in NEG),"covered_unique_terms":8,
 "harvest_in_promo":ids_harvest_in,"harvest_new":ids_harvest_new,
 "in_promo_total":sum(1 for t in TERMS if t["in_promo"]),
 "period_totals":{p:dict(zip(["imp","clk","ord","gmv"],P_TOTAL[p])) for p in PERIODS},
 "promo_totals":dict(zip(["imp","clk","ord","gmv"],PROMO_TOT)),
 "class_promo_clk":{c:PROMO_CLS[c][1] for c in CLASS_ORDER},
 "class_promo_share6":{c:round(CLS_CLK_SHARE_P[c],6) for c in CLASS_ORDER},
 "class_norm_share6":{c:round(CLS_CLK_SHARE_N[c],6) for c in CLASS_ORDER},
 "class_delta_pp2":{c:round(CLS_DELTA_PP[c],2) for c in CLASS_ORDER},
 "festival_terms":[t["tid"] for t in FEST_TERMS],"festival_clk":F_CLK,"festival_ord":F_ORD,"festival_gmv":float(F_GMV),
 "festival_growth_min":round(min(t["promo"]["clk"]/max(t["norm"]["clk"],1) for t in FEST_TERMS),2),
 "festival_growth_max":round(max(t["promo"]["clk"]/max(t["norm"]["clk"],1) for t in FEST_TERMS),2),
 "neg_clk":NEG_CLK,"neg_ord":NEG_ORD,"neg_gmv":float(NEG_GMV),"neg_clk_share6":round(neg_share,6),
 "save_bench_value":float(SAVE_BENCH),"save_gap":float(SAVE_GAP),
 "save_by_main":{m:dict(clk=SAVE_BY_MAIN[m]["clk"],ord=SAVE_BY_MAIN[m]["ord"],gmv=float(SAVE_BY_MAIN[m]["gmv"]),bench=float(SAVE_BY_MAIN[m]["bench"]),gap=float(SAVE_BY_MAIN[m]["gap"])) for m in MAIN_ORDER},
 "competitor_neg_gmv":float(COMP_NEG_GMV),
 "category_above_bench":[c for c in BENCH_ORDER if CAT_P[c][1]/CAT_P[c][0] >= BENCH[c][1]],
 "category_below_bench":[c for c in BENCH_ORDER if CAT_P[c][1]/max(CAT_P[c][0],1) < BENCH[c][1]],
 "daily_clk":{"常态期":round(P_TOTAL["常态期"][1]/30,1),"618大促":round(P_TOTAL["618大促"][1]/18,1),"双11大促":round(P_TOTAL["双11大促"][1]/23,1)},
}
stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,
 "term_detail":{t["tid"]:dict(term=t["term"],cat=t["cat"],cls=t["cls"],rule=t["rule"],
   promo_clk=t["promo"]["clk"],promo_ord=t["promo"]["ord"],promo_gmv=t["promo"]["gmv"],cvr=round(t["cvr"],6),
   main=t["main"],disposition=t["disposition"],gran0=t["gran0"],gran=t["gran"],adjusted=t["adjusted"],
   covered=t["covered"],in_promo=t["in_promo"]) for t in TERMS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":[],
})

skill_desc="搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。"
roles="SEO运营专员、站内搜索运营、Amazon广告运营、流量运营经理、独立站运营"
ability_options="商品搜索词分析 ||| 否定词判定与粒度选择 ||| 收割词识别与精准词建议 ||| 品类基准对标 ||| 节省测算与冲突检查"

prompt=f"""你是{ENTITY}站内搜索运营专员。2026年618与双11两场大促已结束，需对站内搜索词做专项复盘，输出《大促搜索词专项分析报告.xlsx》，供下一场大促（年货节/38节）的搜索词管理策略与否定词池调整使用。

现提供：附件01大促搜索词专项任务书与判定规则（期间口径、词类判定优先级、收割/否定阈值、粒度与冲突规则）；附件02商品搜索词主台账（41个搜索词及类目归属）；附件03分期流量成交台账（常态期/618大促/双11大促三期×41词=123行曝光/点击/订单/成交额）；附件04品类基准与词典（10个品类基准CTR/CVR/客单价+节庆/促销/竞品词典）；附件05现有否定与在投词台账（10条生效中否定词、11个在投精准词）。

请完成：①商品搜索词分析——按词类（品牌词/竞品词/节庆长尾词/促销词/品类属性词）拆解三期曝光/点击/订单/成交额结构，识别大促期间词类结构变化；②节庆长尾词识别——圈定节庆词典命中且词长≥4字符、达到量级门槛的搜索词，给出大促点击放大倍数；③收割词识别与精准词建议——按大促合计口径（618+双11）判定收割候选（点击≥{H_CLK}、订单≥{H_ORD}、CVR≥品类基准×{H_MULT}），标记已在投精准位与新增建议；④否定词判定与粒度选择——按A类零转化/B类低效/C类竞品三规则判定否定候选，词长≤{GRAN_MAX_LEN}字符初判短语否定，覆盖非否定词时调整为精确否定；⑤品类基准对标——大促CVR与品类基准逐类对比；⑥节省测算与冲突检查——否定词大促点击、基准流量价值、实际GMV与价值缺口测算，否定∩收割、粒度覆盖、在投词冲突逐项核验并闭合。

注意：本题只做大促期间搜索词专项复盘与下期策略输入，不做常态期全站经营分析，也不执行否定词/收割词的实际上线操作。所有比率保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位；41词×3期=123行明细、41词处置（收割/否定/保留）必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《大促搜索词专项分析报告》目标结论
（{ENTITY} · 618+双11大促专项 · 常态期对照2026-04）

一、词类结构变化
41个搜索词分5类。大促合计点击{PROMO_TOT[1]:,}次、订单{PROMO_TOT[2]:,}笔、成交额{PROMO_TOT[3]:,.2f}元。大促点击占比较常态期：品牌词{pct6(CLS_CLK_SHARE_P['品牌词'])}（{CLS_DELTA_PP['品牌词']:+.2f}pp）、竞品词{pct6(CLS_CLK_SHARE_P['竞品词'])}（{CLS_DELTA_PP['竞品词']:+.2f}pp）、节庆长尾词{pct6(CLS_CLK_SHARE_P['节庆长尾词'])}（{CLS_DELTA_PP['节庆长尾词']:+.2f}pp）、促销词{pct6(CLS_CLK_SHARE_P['促销词'])}（{CLS_DELTA_PP['促销词']:+.2f}pp）、品类属性词{pct6(CLS_CLK_SHARE_P['品类属性词'])}（{CLS_DELTA_PP['品类属性词']:+.2f}pp）。节庆长尾词是大促最大结构变量：618期点击占比10.5522%、双11期17.6420%。

二、节庆长尾词识别
识别节庆长尾词9个（SW-012~SW-020），全部达到≥500次大促点击门槛；大促点击合计{F_CLK:,}次、订单{F_ORD:,}笔、成交额{float(F_GMV):,.2f}元；点击放大倍数{stats_core['festival_growth_min']}~{stats_core['festival_growth_max']}倍（常态基数仅6~15次）。618期促销词占比19.7415%为三期最高，双11期节庆长尾词占比17.6420%最高。

三、收割与否定处置
收割候选11词（大促点击合计{H_CLK_T:,}次、订单{H_ORD_T:,}笔、成交额{float(H_GMV_T):,.2f}元），其中8词已在投精准位（棉朵纸尿裤、棉朵婴儿奶粉、618纸尿裤囤货、618奶粉优惠、双11湿巾囤货、双十一洗护套装、婴儿湿巾 无酒精、纸尿裤 NB码），3词为新增建议（棉朵湿巾、双十一纸尿裤预售、婴儿沐浴露）；在投未收割3词（奶瓶 PPSU、婴儿安抚巾、棉朵旗舰店）。
否定候选15词：A类零转化3词（0元、奶粉0元试用、纸尿裤尺码对照表，点击{SAVE_BY_MAIN['A类零转化']['clk']:,}次、订单0）；B类低效6词（618、双十一、优惠、纸尿裤 便宜、免费、孕妇奶粉，点击{SAVE_BY_MAIN['B类低效']['clk']:,}次）；C类竞品6词（爱他美3段奶粉、飞鹤星飞帆3段、美赞臣蓝臻3段、君乐宝奶粉、合生元派星奶粉、好孩子奶瓶，点击{SAVE_BY_MAIN['C类竞品']['clk']:,}次、实际GMV{float(COMP_NEG_GMV):,.2f}元）。保留观察15词。处置合计41词闭合。

四、粒度选择与冲突检查
初判短语否定5词（词长≤3字符），其中618、双十一、优惠3词分别覆盖5/3/1个非否定词（共9个词次），全部调整为精确否定；调整后精确否定13词、短语否定2词（0元、免费，均无覆盖冲突）。否定∩收割=0，收割∩在投=8词，冲突检查全部通过。

五、节省测算
否定词大促点击合计{NEG_CLK:,}次（占大促总点击{pct6(neg_share)}）、订单{NEG_ORD:,}笔、实际GMV{float(NEG_GMV):,.2f}元；按品类基准折算基准流量价值{float(SAVE_BENCH):,.2f}元，价值缺口{float(SAVE_GAP):,.2f}元。其中A类缺口{float(SAVE_BY_MAIN['A类零转化']['gap']):,.2f}元、B类{float(SAVE_BY_MAIN['B类低效']['gap']):,.2f}元、C类{float(SAVE_BY_MAIN['C类竞品']['gap']):,.2f}元。注意C类竞品否定会损失实际GMV{float(COMP_NEG_GMV):,.2f}元，需按品牌流量策略权衡后执行。

六、品类基准对标
大促CVR高于基准的品类8个：辅食米粉{(CAT_P['辅食米粉'][1]/CAT_P['辅食米粉'][0]/BENCH['辅食米粉'][1]):.3f}倍、洗护{(CAT_P['洗护'][1]/CAT_P['洗护'][0]/BENCH['洗护'][1]):.3f}倍、安抚{(CAT_P['安抚'][1]/CAT_P['安抚'][0]/BENCH['安抚'][1]):.3f}倍、湿巾{(CAT_P['湿巾'][1]/CAT_P['湿巾'][0]/BENCH['湿巾'][1]):.3f}倍、童装{(CAT_P['童装'][1]/CAT_P['童装'][0]/BENCH['童装'][1]):.3f}倍、奶瓶{(CAT_P['奶瓶'][1]/CAT_P['奶瓶'][0]/BENCH['奶瓶'][1]):.3f}倍、纸尿裤{(CAT_P['纸尿裤'][1]/CAT_P['纸尿裤'][0]/BENCH['纸尿裤'][1]):.3f}倍、婴儿奶粉{(CAT_P['婴儿奶粉'][1]/CAT_P['婴儿奶粉'][0]/BENCH['婴儿奶粉'][1]):.3f}倍；低于基准2个：孕妇{(CAT_P['孕妇'][1]/CAT_P['孕妇'][0]/BENCH['孕妇'][1]):.3f}倍、综合{(CAT_P['综合'][1]/CAT_P['综合'][0]/BENCH['综合'][1]):.3f}倍——泛词低效集中在综合类目。

七、交付要求
交付物保留41词×3期明细、词级大促判定、分期与大促结构、节庆长尾识别、否定/收割处置、冲突检查、节省测算与勾稽；所有计数与金额勾稽差为0。"""

steps=[
 "锁定口径：以附件01为准确定三期窗口、词类判定优先级（品牌>竞品>节庆长尾>促销>品类属性）、收割/否定阈值、粒度与冲突规则；大促合计=618大促+双11大促。",
 "结构化台账：将41词×3期=123行曝光/点击/订单/成交额结构化，复算CTR/CVR/客单价，汇总分期与词类结构占比。",
 "节庆长尾识别：按节庆词典命中+词长≥4字符+大促点击≥500门槛圈定节庆长尾词，计算大促点击放大倍数。",
 "收割判定：大促合计口径下应用点击≥2000/订单≥50/CVR≥基准×1.3规则，标记已在投精准位与新增收割建议。",
 "否定判定与粒度：按A类零转化/B类低效/C类竞品三规则判定否定候选，词长≤3字符初判短语否定，逐词检查对非否定词的覆盖并调整粒度至零冲突。",
 "节省测算与闭合：计算否定词基准流量价值/实际GMV/价值缺口，完成41词处置分布、结构占比、金额勾稽全部闭合（差=0）。",
]

rubrics=[
 ["商品搜索词分析与结构拆解正确","41词须按5类词类拆解三期结构；大促合计点击132,085次、订单10,228笔、成交额1,633,815.00元；词类点击占比与常态期对比正确","词类结构是大促专项的核心证据，拆错词类或漏期会导致全部下游判定失真","附件01判定规则、附件03分期台账、交付物词级指标复算/结构变化分析","大促点击占比：品牌31.2299%/竞品16.1638%/节庆长尾14.9638%/促销15.1039%/品类属性22.5385%；常态对照22,243次点击，容差占比±0.01pp","允许调整呈现顺序，但词类口径、期间口径和占比计算不得改变","混淆词类判定优先级、把促销词并入节庆长尾词或漏掉常态对照期——结构分析失败"],
 ["节庆长尾词识别正确","识别节庆长尾词9个（SW-012~SW-020），全部达到大促点击≥500门槛；大促点击合计19,765次、订单2,470笔、成交额358,050.00元；点击放大倍数157.78~318.75倍","节庆长尾词是大促流量结构最大变量，识别口径决定收割建议质量","附件04节庆词典、交付物节庆长尾词识别","9词全部识别；放大倍数区间157.78~318.75，容差±0.01","允许补充词根分析，但词典命中+长度≥4+量级门槛三要件不得删减","把618/双十一裸词算作长尾词、漏掉低量级节庆词或放大倍数算错——识别失败"],
 ["收割词识别与精准词建议正确","收割候选11词：大促点击合计55,915次、订单6,620笔、成交额1,112,290.00元；其中8词已在投精准位、3词为新增建议（棉朵湿巾、双十一纸尿裤预售、婴儿沐浴露）","收割词把高转化搜索词转化为精准位资产，门槛三条件缺一不可","附件01收割规则、交付物词级大促判定/否定与收割判定","11词；在投8+新增3；点击门槛2000/订单50/CVR≥基准×1.3，容差±0词","允许按词类分组呈现，但每词判定依据必须可追溯","用常态期数据判定收割、漏掉在投标记或把未达门槛词收入——收割失败"],
 ["否定词判定A/B/C正确","否定候选15词：A类零转化3词（0元、奶粉0元试用、纸尿裤尺码对照表）、B类低效6词、C类竞品6词；点击合计48,300次占大促总点击36.57%","否定词清理低效流量，三规则覆盖零转化、低效与竞品三类典型浪费","附件01否定规则、交付物否定与收割判定","A3/B6/C6；点击48,300次、订单643笔、实际GMV154,950.00元，容差±0","允许调整主因展示顺序，但A>B>C优先级与阈值不得改变","把618辅食囤货等未达门槛词误否、漏掉竞品词或零转化词——否定判定失败"],
 ["否定粒度选择与冲突调整正确","初判短语否定5词；618/双十一/优惠3词覆盖非否定词共9个词次，全部调整为精确否定；调整后精确否定13词、短语否定2词（0元、免费）；否定∩收割=0","粒度过粗会误伤收割词与在投词，冲突检查是否定词上线前的硬门禁","附件05冲突检查口径、交付物否定与收割判定/词级大促判定","冲突词3个、覆盖词次9、调整后短语2/精确13，容差±0","允许对覆盖词次采用不同计数口径，但冲突词清单和调整结果必须一致","短语否定直接上线不检查覆盖、把精确否定误判为短语或漏掉0元/免费——粒度与冲突失败"],
 ["品类基准对标正确","10个品类大促CVR对标：高于基准8个（辅食米粉2.084倍最高），低于基准2个（孕妇0.636倍、综合0.433倍）","品类基准判断流量质量分布，低于基准品类是否定词的主要来源","附件04品类基准、交付物结构变化分析","对标倍数与高/低于基准结论正确；综合类目0.433倍、孕妇0.636倍，容差±0.001","允许补充品类策略建议，但对标计算口径不得改变","用全站平均CVR替代品类基准或漏掉综合类目低效结论——对标失败"],
 ["节省测算与勾稽正确","否定词大促点击48,300次；基准流量价值545,468.10元=Σ点击×基准CVR×基准AOV；实际GMV154,950.00元；价值缺口390,518.10元；A/B/C分项117,098.00/114,313.50/159,106.60元","节省测算把否定词清单转化为可量化的流量价值缺口，须分项可加总","附件01节省口径、交付物节省测算与勾稽","三项金额容差±0.01元；勾稽差=0；分项合计=总计","允许增加流量价值折算口径，但基准/实际/缺口三段式与勾稽不得破坏","只报点击数不报金额、金额无法勾稽或分项合计不等于总计——节省测算失败"],
 ["统计闭合、舍入与精度正确","处置41=收割11+否定15+保留15；123行明细；占比0.000000%；金额2位小数Decimal+ROUND_HALF_UP；全部勾稽差=0","审计底稿必须可复算，闭合差与精度直接影响运营决策可信度","附件03台账、交付物全部工作表","计数与金额闭合差=0；百分比6位；金额2位，容差±0","允许增加更多校验行，但不得改变分母、精度或互斥分类","处置分类重叠或遗漏、百分比只留2位、用银行家舍入或勾稽差非零——统计错误"],
 ["在投词标记与否定池核对正确","在投精准词11个全部在台账内；收割∩在投8词、新增收割3词（棉朵湿巾、双十一纸尿裤预售、婴儿沐浴露）、在投未收割3词（奶瓶 PPSU、婴儿安抚巾、棉朵旗舰店）；15个新否定候选与10条生效中否定词零重复","在投词是收割建议的落点标记，现有否定词是冲突检查基准，漏核对会导致重复否定或重复收割","附件05在投与否定台账、交付物否定与收割判定","11/8/3/3四组计数正确；与现有否定词零重复，容差±0","允许调整展示顺序，但在投标记口径与互斥检查不得省略","把在投词误标为新增收割、漏掉与现有否定词的互斥核对——核对失败"],
 ["大促专项与常态区隔及专业判断（加分项）","报告须明确大促合计口径（618+双11）与常态对照的区隔；指出节庆长尾词+14.59pp的结构变化、促销泛词否定策略、竞品否定损失143,358.00元实际GMV的权衡，并给出下一场大促（年货节/38节）搜索词管理建议","加分项考察把专项复盘转化为下期运营策略的能力，而非机械复述数字","交付物分析结论总览、结构变化分析、节省测算与勾稽","建议须引用具体词类占比、词数、金额或门槛，不得为空泛表述","允许其他等价洞察，如分词类预算分配或否定词池分层管理","把大促专项写成常态全站分析、无视竞品GMV损失或建议绕过冲突检查——不构成加分"],
]

spec={
 "tid":TID,"s2":"搜索与站内流量运营工作流","s3":"分析商品搜索词","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴电商站内搜索与流量运营经验，主导过618/双11大促搜索词专项复盘；熟悉搜索词结构分析、节庆长尾词识别、收割词与否定词粒度管理、品类基准对标、低效流量节省测算与否定冲突检查；能够把多期搜索词台账转化为可复算、可审计的大促搜索词运营报告。",
 "prompt":prompt,
 "attach_list":"附件01_大促搜索词专项任务书与判定规则.xlsx；附件02_商品搜索词主台账.xlsx；附件03_分期流量成交台账.xlsx；附件04_品类基准与词典.xlsx；附件05_现有否定与在投词台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为大促搜索词专项不是单表统计。附件01固化期间口径、词类判定优先级、收割/否定阈值、粒度与冲突规则；附件02提供41个搜索词及类目归属；附件03提供41词×3期=123行曝光/点击/订单/成交额明细；附件04提供10个品类基准与节庆/促销/竞品词典；附件05提供10条生效中否定词与11个在投精准词。缺任一附件，词类判定、收割/否定门槛、冲突检查或节省测算均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"大促搜索词专项分析报告.xlsx（deliverables/，8个工作表：分析结论总览/词级指标复算/词级大促判定/结构变化分析/节庆长尾词识别/否定与收割判定/节省测算与勾稽/口径说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出期间参数、阈值与全部结论数字；词级指标复算保留41词×3期=123行CTR/CVR/客单价；词级大促判定保留大促合计指标、基准对照、否定/收割命中标记与处置；结构变化分析给出分期×词类与大促合计结构及品类对标；节庆长尾词识别给出9词放大倍数；否定与收割判定给出处置明细与16项冲突/闭合校验；节省测算与勾稽给出基准流量价值/实际GMV/价值缺口及勾稽；口径说明保存规则与源数据快照。该底稿是下期大促搜索词策略与否定词池调整的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"站内搜索运营"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="商品搜索词分析 \\|\\|\\| 否定词判定与粒度选择 \\|\\|\\| 收割词识别与精准词建议 \\|\\|\\| 品类基准对标 \\|\\|\\| 节省测算与冲突检查 [5/5]"
task_md=f'''---
title: 分析商品搜索词 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析商品搜索词 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 分析商品搜索词 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 大促搜索词专项分析。对618（2026-06-01~06-18）与双11（2026-10-20~11-11）两场大促的站内搜索词做专项复盘，常态期（2026-04，30天）为对照。任务链路为词类结构拆解→节庆长尾词识别→收割词判定→否定词判定与粒度调整→品类基准对标→节省测算与冲突检查。

## 与同波其他题区隔

- 本题是**大促专项**：核心口径为618+双11大促合计，常态期仅作结构对照；与 T1 `7709037523147214628` 的常态全站搜索词分析区隔。
- 不做关键词排名监测（T3）、广告搜索词报告解析（T4）与站内资源配置（T5）。
- 输出为搜索词运营复盘报告，不执行否定词/收割词实际上线。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；原平台 meta 为 `[5/6]` 且恰5项，剥后缀写5项，`ability_pick=[0,1,2,3,4]`，builder 合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 搜索词：{len(TERMS)}词；明细：{len(TERMS)*3}行（41词×3期）。
- 词类：{dict(Counter(t["cls"] for t in TERMS))}。
- 处置：收割{len(HARVEST)}（在投{len(ids_harvest_in)}+新增{len(ids_harvest_new)}）、否定{len(NEG)}（A{stats_core['neg_main_counts']['A类零转化']}/B{stats_core['neg_main_counts']['B类低效']}/C{stats_core['neg_main_counts']['C类竞品']}）、保留{len(KEPT)}，合计{len(TERMS)}。
- 大促合计：点击{PROMO_TOT[1]:,}、订单{PROMO_TOT[2]:,}、成交额{PROMO_TOT[3]:,.2f}元；常态期点击{P_TOTAL["常态期"][1]:,}。
- 词类点击占比（大促）：品牌{pct6(CLS_CLK_SHARE_P['品牌词'])}、竞品{pct6(CLS_CLK_SHARE_P['竞品词'])}、节庆长尾{pct6(CLS_CLK_SHARE_P['节庆长尾词'])}、促销{pct6(CLS_CLK_SHARE_P['促销词'])}、品类属性{pct6(CLS_CLK_SHARE_P['品类属性词'])}；节庆长尾较常态{CLS_DELTA_PP['节庆长尾词']:+.2f}pp。
- 节庆长尾词：{len(FEST_TERMS)}词，点击{F_CLK:,}次，放大倍数{stats_core['festival_growth_min']}~{stats_core['festival_growth_max']}倍。
- 否定：点击{NEG_CLK:,}次（占大促{pct6(neg_share)}）、订单{NEG_ORD:,}笔、实际GMV{float(NEG_GMV):,.2f}元；基准流量价值{float(SAVE_BENCH):,.2f}元、价值缺口{float(SAVE_GAP):,.2f}元。
- 粒度：初判短语5词，覆盖冲突{len(ids_conflict)}词（SW-021/SW-022/SW-025共9词次）全部调整精确否定；最终精确13/短语2。
- 品类对标：高于基准{CAT_ABOVE}类，低于基准：孕妇、综合。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_大促搜索词专项任务书与判定规则.xlsx、附件02_商品搜索词主台账.xlsx、附件03_分期流量成交台账.xlsx、附件04_品类基准与词典.xlsx、附件05_现有否定与在投词台账.xlsx
- `deliverables/`（1）：大促搜索词专项分析报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 分析商品搜索词 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析商品搜索词（大促搜索词专项）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 分析商品搜索词 |
| 场景 | 棉朵BloomBaby 618/双11大促搜索词专项：词类结构变化、节庆长尾词、收割与否定调整、节省测算与冲突检查 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：商品搜索词分析、否定词判定与粒度选择、收割词识别与精准词建议、品类基准对标、节省测算与冲突检查。
- ability_pick=[0,1,2,3,4]；原平台meta `[5/6]`剥后缀5项，builder合成`[5/5]`；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 期间：常态期2026-04-01~04-30（30天）；618大促2026-06-01~06-18（18天）；双11大促2026-10-20~11-11（23天）；大促合计=618+双11。
- 对象：41个搜索词、10个品类、3期123行流量成交明细。
- 词类优先级：品牌词>竞品词>节庆长尾词（节庆词典+词长≥4）>促销词>品类属性词。
- 收割门槛：大促点击≥2000且订单≥50且CVR≥品类基准×1.3。
- 否定规则：A类零转化（点击≥3000且订单=0）、B类低效（点击≥1500且订单<20且CVR<基准×0.3）、C类竞品（竞品词且点击≥1000且CVR<基准）；主因A>B>C。
- 粒度：词长≤3字符初判短语否定；覆盖非否定词调整为精确否定。
- 节省：基准流量价值=Σ否定词大促点击×基准CVR×基准AOV；价值缺口=基准−实际GMV。

## 与同波题目的实质区隔

本题属P1「组一：分析商品搜索词-变体A」的 T2 大促专项，与 T1 `7709037523147214628`（常态全站搜索词分析）共享meta但场景区隔：本题核心口径为618+双11大促合计、常态期仅作对照，聚焦节庆长尾词、促销词收割与否定调整、节省测算与冲突检查；不做常态期全站经营分析，不执行线上操作。与 T3（关键词排名监测）、T4（广告搜索词报告）能力域不同。

## 关键数字（stats.json实算）

- 处置：收割{len(HARVEST)}（在投{len(ids_harvest_in)}/新增{len(ids_harvest_new)}）、否定{len(NEG)}（A{stats_core['neg_main_counts']['A类零转化']}/B{stats_core['neg_main_counts']['B类低效']}/C{stats_core['neg_main_counts']['C类竞品']}）、保留{len(KEPT)}；合计{len(TERMS)}，闭合差{CLOSURE_DIFFS['disposition_sum']}。
- 大促合计：点击{PROMO_TOT[1]:,}、订单{PROMO_TOT[2]:,}、成交额{PROMO_TOT[3]:,.2f}元；常态期点击{P_TOTAL["常态期"][1]:,}（日均{stats_core['daily_clk']['常态期']}次 vs 618日均{stats_core['daily_clk']['618大促']}次/双11日均{stats_core['daily_clk']['双11大促']}次）。
- 结构：节庆长尾词点击占比大促{pct6(CLS_CLK_SHARE_P['节庆长尾词'])} vs 常态{pct6(CLS_CLK_SHARE_N['节庆长尾词'])}（{CLS_DELTA_PP['节庆长尾词']:+.2f}pp）；促销词{CLS_DELTA_PP['促销词']:+.2f}pp；品牌{CLS_DELTA_PP['品牌词']:+.2f}pp；竞品{CLS_DELTA_PP['竞品词']:+.2f}pp；品类属性{CLS_DELTA_PP['品类属性词']:+.2f}pp。
- 节庆长尾：{len(FEST_TERMS)}词，点击{F_CLK:,}次，放大{stats_core['festival_growth_min']}~{stats_core['festival_growth_max']}倍。
- 否定节省：点击{NEG_CLK:,}次（{pct6(neg_share)}）、订单{NEG_ORD:,}笔、实际GMV{float(NEG_GMV):,.2f}元；基准价值{float(SAVE_BENCH):,.2f}元、缺口{float(SAVE_GAP):,.2f}元；竞品否定损失实际GMV{float(COMP_NEG_GMV):,.2f}元。
- 粒度：初判短语5词，冲突{len(ids_conflict)}词共{sum(len(t['covered']) for t in NEG)}词次，调整后精确13/短语2。
- 品类对标：高于基准{CAT_ABOVE}类；低于基准：孕妇（{(CAT_P['孕妇'][1]/CAT_P['孕妇'][0]/BENCH['孕妇'][1]):.3f}倍）、综合（{(CAT_P['综合'][1]/CAT_P['综合'][0]/BENCH['综合'][1]):.3f}倍）。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_大促搜索词专项任务书与判定规则.xlsx、附件02_商品搜索词主台账.xlsx、附件03_分期流量成交台账.xlsx、附件04_品类基准与词典.xlsx、附件05_现有否定与在投词台账.xlsx
- deliverables/：大促搜索词专项分析报告.xlsx（{len(wb.sheetnames)}表）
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
stats["brand_scan_hits"]=brand_hits
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","dispositions":stats_core["disposition_counts"],"neg_main":stats_core["neg_main_counts"],"save_gap":stats_core["save_gap"],"sheets":wb.sheetnames},ensure_ascii=False))
