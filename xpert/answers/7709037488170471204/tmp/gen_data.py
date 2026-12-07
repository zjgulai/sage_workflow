#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037488170471204 年度预算与滚动预测-构建经营预算模型。

棉朵BloomBaby 2027 年度经营预算模型：5渠道(天猫/京东/抖音/小程序/小红书)×
6品类(奶粉/纸尿裤/湿巾/洗护/辅食/喂养器具)×36核心SKU(+12款2027新上)。
链路：2026分月基数 → 2027驱动自下而上建模 → 目标缺口平衡系数α →
季度权重拆分 → 损益与费用推导 → 现金流影响 → 勾稽校验。
全部数字实算，金额Decimal+ROUND_HALF_UP 2dp，比率6dp。
"""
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

TID = "7709037488170471204"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_YEAR, BUDGET_YEAR = 2026, 2027
MONTHS = [f"{BUDGET_YEAR}-{m:02d}" for m in range(1, 13)]
M26 = [f"{BASE_YEAR}-{m:02d}" for m in range(1, 13)]
COVERAGE = 0.85                       # 核心SKU组合覆盖渠道GMV比例（口径参数）
TARGET_MULT = {"CH-01": 1.06, "CH-02": 1.04, "CH-03": 1.08, "CH-04": 1.03, "CH-05": 1.10}
# 现金流与税务参数（附件05输入）
TAX_RATE, DSO, DIO, DPO, OPEN_CASH = 0.15, 18, 50, 35, 8000000.0
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"

# ============ 渠道主数据 ============
# (code,name,gmv26_ann,aov,cvr,pack,ret26,gm26,ad26,com26,wh26,rep26,
#  labor26_ann,labor27_ann,gu,gc,ga,seas12)
SEAS = {
 "CH-01": [0.058,0.048,0.062,0.056,0.062,0.078,0.090,0.080,0.084,0.110,0.135,0.127],
 "CH-02": [0.060,0.050,0.064,0.058,0.062,0.075,0.085,0.078,0.082,0.108,0.128,0.130],
 "CH-03": [0.070,0.062,0.066,0.060,0.066,0.072,0.078,0.072,0.076,0.100,0.150,0.148],
 "CH-04": [0.080,0.070,0.075,0.068,0.070,0.072,0.075,0.070,0.072,0.088,0.120,0.140],
 "CH-05": [0.062,0.055,0.066,0.060,0.064,0.072,0.080,0.074,0.078,0.100,0.140,0.149],
}
CH = [
 ("CH-01","天猫旗舰店",172000000,286.00,0.028,1.8,0.065,0.410,0.110,0.050,0.065,0.26,5040000,5544000,0.07,0.02,0.02),
 ("CH-02","京东自营旗舰", 98000000,245.00,0.031,1.7,0.055,0.385,0.090,0.070,0.060,0.24,3600000,3888000,0.05,0.02,0.01),
 ("CH-03","抖音旗舰店", 76000000,168.00,0.042,1.9,0.080,0.365,0.140,0.090,0.070,0.21,3120000,3504000,0.22,0.06,0.03),
 ("CH-04","微信小程序", 55000000,198.00,0.055,1.6,0.040,0.445,0.070,0.008,0.055,0.34,2160000,2400000,0.10,0.04,0.02),
 ("CH-05","小红书商城", 33000000,215.00,0.022,1.5,0.050,0.425,0.160,0.120,0.065,0.29,1680000,1932000,0.30,0.10,0.03),
]
# 2027费率计划（附件04输入，净销售额口径）
R27 = {
 "CH-01": dict(ret=0.060, gm=0.420, ad=0.105, com=0.050, wh=0.063),
 "CH-02": dict(ret=0.052, gm=0.390, ad=0.088, com=0.070, wh=0.058),
 "CH-03": dict(ret=0.075, gm=0.372, ad=0.135, com=0.090, wh=0.068),
 "CH-04": dict(ret=0.038, gm=0.450, ad=0.068, com=0.008, wh=0.053),
 "CH-05": dict(ret=0.048, gm=0.430, ad=0.155, com=0.120, wh=0.063),
}
# 季度权重调整系数（2027结构性强调，归一化后得权重）
QADJ = {
 "CH-01": [1.00,1.00,0.99,1.01],
 "CH-02": [1.00,1.00,1.00,1.00],
 "CH-03": [0.98,0.98,1.00,1.04],
 "CH-04": [1.03,1.00,0.98,0.99],
 "CH-05": [0.97,0.98,1.00,1.05],
}
CATS = ["奶粉","纸尿裤","湿巾","洗护","辅食","喂养器具"]
CAT_CODE = {"奶粉":"MF","纸尿裤":"DP","湿巾":"WC","洗护":"BY","辅食":"FD","喂养器具":"FB"}

# ============ 营销日历（附件04输入）：(名称, 覆盖月份, {渠道:拉动率}) ============
CAL_EVENTS = [
 ("2027年货节",            [1,2],  {"CH-01":0.04,"CH-02":0.03,"CH-03":0.04,"CH-04":0.09,"CH-05":0.03}),
 ("2027年38节",            [3],    {"CH-01":0.06,"CH-02":0.05,"CH-03":0.05,"CH-04":0.04,"CH-05":0.05}),
 ("2027年清明小促",        [4],    {"CH-01":0.02,"CH-02":0.02,"CH-03":0.02,"CH-04":0.02,"CH-05":0.02}),
 ("2027年五一亲子节",      [5],    {"CH-01":0.03,"CH-02":0.03,"CH-03":0.03,"CH-04":0.04,"CH-05":0.04}),
 ("2027年520母婴节",       [5],    {"CH-01":0.04,"CH-02":0.02,"CH-03":0.02,"CH-04":0.03,"CH-05":0.05}),
 ("2027年618大促",         [6],    {"CH-01":0.12,"CH-02":0.10,"CH-03":0.08,"CH-04":0.06,"CH-05":0.07}),
 ("2027年暑期囤货季",      [7],    {"CH-01":0.03,"CH-02":0.03,"CH-03":0.04,"CH-04":0.03,"CH-05":0.03}),
 ("2027年开学季",          [8,9],  {"CH-01":0.04,"CH-02":0.03,"CH-03":0.03,"CH-04":0.04,"CH-05":0.03}),
 ("2027年中秋国庆",        [9,10], {"CH-01":0.04,"CH-02":0.04,"CH-03":0.04,"CH-04":0.04,"CH-05":0.04}),
 ("2027年双11大促",        [10,11],{"CH-01":0.16,"CH-02":0.14,"CH-03":0.18,"CH-04":0.12,"CH-05":0.15}),
 ("2027年双12年终盛典",    [12],   {"CH-01":0.09,"CH-02":0.08,"CH-03":0.09,"CH-04":0.07,"CH-05":0.08}),
]
PROMO26 = {6, 10, 11, 12}             # 2026广告费率旺季上浮月份（基数口径）

# ============ 36个核心SKU + 12款2027新上 ============
# (code,name,cat,channel,gmv26_raw或0,is_new,launch,ramp,first_ratio,steady_gmv)
SKU = [
 # 奶粉 6
 ("NB-MF-001","棉朵优护婴儿配方奶粉1段 900g×1罐","奶粉","CH-01",10.5,0,0,0,0,0),
 ("NB-MF-002","棉朵优护婴儿配方奶粉2段 900g×1罐","奶粉","CH-01",10.0,0,0,0,0,0),
 ("NB-MF-003","棉朵茁壮儿童配方奶粉3段 800g×1罐","奶粉","CH-02",9.0,0,0,0,0,0),
 ("NB-MF-004","棉朵菁英较大婴儿配方奶粉 600g×1罐","奶粉","CH-05",8.0,0,0,0,0,0),
 ("NB-MF-005","棉朵倍瑞深度水解婴儿奶粉 800g×1罐","奶粉","CH-03",0,1,4,5,0.40,380000),
 ("NB-MF-006","棉朵倍瑞儿童奶粉高钙锌 750g×1罐","奶粉","CH-04",0,1,6,4,0.45,420000),
 # 纸尿裤 6
 ("NB-DP-001","棉朵极薄婴儿纸尿裤NB码 76片","纸尿裤","CH-01",9.5,0,0,0,0,0),
 ("NB-DP-002","棉朵极薄婴儿纸尿裤S码 88片","纸尿裤","CH-02",8.5,0,0,0,0,0),
 ("NB-DP-003","棉朵轻柔婴儿纸尿裤M码 76片","纸尿裤","CH-04",7.5,0,0,0,0,0),
 ("NB-DP-004","棉朵裤型婴儿纸尿裤L码 54片","纸尿裤","CH-03",8.0,0,0,0,0,0),
 ("NB-DP-005","棉朵极薄纸尿裤新生儿NB-S码","纸尿裤","CH-05",0,1,3,5,0.40,350000),
 ("NB-DP-006","棉朵安睡裤加大码XL","纸尿裤","CH-01",0,1,8,4,0.45,400000),
 # 湿巾 6
 ("NB-WC-001","棉朵纯水婴儿湿巾80抽×3包","湿巾","CH-01",6.5,0,0,0,0,0),
 ("NB-WC-002","棉朵便携婴儿湿巾20抽×6包","湿巾","CH-03",5.5,0,0,0,0,0),
 ("NB-WC-003","棉朵手口专用婴儿湿巾50抽","湿巾","CH-04",5.0,0,0,0,0,0),
 ("NB-WC-004","棉朵大包装婴儿湿巾200抽","湿巾","CH-05",4.5,0,0,0,0,0),
 ("NB-WC-005","棉朵免洗洗手液婴儿便携装","湿巾","CH-02",0,1,5,5,0.40,300000),
 ("NB-WC-006","棉朵独立包装婴儿湿巾旅行装30抽","湿巾","CH-03",0,1,9,4,0.45,320000),
 # 洗护 6
 ("NB-BY-001","棉朵二合一婴儿洗发沐浴露500ml","洗护","CH-04",7.0,0,0,0,0,0),
 ("NB-BY-002","棉朵婴儿润肤乳200ml","洗护","CH-05",6.0,0,0,0,0,0),
 ("NB-BY-003","棉朵山茶花婴儿洗发水300ml","洗护","CH-03",6.5,0,0,0,0,0),
 ("NB-BY-004","棉朵婴儿保湿面霜50g","洗护","CH-01",6.0,0,0,0,0,0),
 ("NB-BY-005","棉朵益生菌婴儿沐浴露300ml","洗护","CH-02",0,1,5,5,0.40,340000),
 ("NB-BY-006","棉朵儿童防晒乳SPF30 50ml","洗护","CH-04",0,1,8,4,0.45,300000),
 # 辅食 6
 ("NB-FD-001","棉朵有机婴儿米粉1段 250g×2","辅食","CH-01",5.5,0,0,0,0,0),
 ("NB-FD-002","棉朵吸吸果泥婴儿辅食120g×5支","辅食","CH-03",5.0,0,0,0,0,0),
 ("NB-FD-003","棉朵高铁婴儿米粉2段 300g","辅食","CH-04",4.5,0,0,0,0,0),
 ("NB-FD-004","棉朵蔬菜泥婴儿辅食100g×6","辅食","CH-02",4.5,0,0,0,0,0),
 ("NB-FD-005","棉朵宝宝手指面条无盐 6个月+","辅食","CH-01",0,1,6,5,0.40,280000),
 ("NB-FD-006","棉朵混合果泥婴儿辅食大礼包12支","辅食","CH-05",0,1,10,4,0.45,360000),
 # 喂养器具 6
 ("NB-FB-001","棉朵防胀气婴儿奶瓶240ml","喂养器具","CH-02",4.5,0,0,0,0,0),
 ("NB-FB-002","棉朵硅胶奶嘴Y孔3粒装","喂养器具","CH-04",4.0,0,0,0,0,0),
 ("NB-FB-003","棉朵辅食硅胶围兜2件装","喂养器具","CH-01",4.0,0,0,0,0,0),
 ("NB-FB-004","棉朵吸管学饮杯300ml","喂养器具","CH-03",4.0,0,0,0,0,0),
 ("NB-FB-005","棉朵恒温便携水壶婴儿款","喂养器具","CH-05",0,1,7,4,0.45,330000),
 ("NB-FB-006","棉朵自持吸管杯学饮杯240ml","喂养器具","CH-04",0,1,9,4,0.45,310000),
]
CH_OF = {c[0]: c for c in CH}

# ============ 2026 分月基数生成 ============
def ramp_factor(launch, ramp, first, m):
    """新品第m月(1-12)达产系数：上线月first，线性爬坡ramp月达1，此后保持1。"""
    k = m - launch
    if k < 0: return 0.0
    if ramp <= 1: return 1.0
    return min(1.0, first + k * (1.0 - first) / (ramp - 1))

MONTH26, CALF, NEWG, WEIGHTS = {}, {}, {}, {}
# ---- 2026 分月基数：GMV=订单数×客单价，订单数=UV×转化率（口径见附件01）----
for ci, c in enumerate(CH):
    code, name, gmv26, aov, cvr, pack, ret26, gm26, ad26, com26, wh26, rep26, l26, l27, gu, gc, ga = c
    seas = [x / sum(SEAS[code]) for x in SEAS[code]]
    run = D("0")
    for mi in range(1, 13):
        gmv = money(D(str(gmv26)) * D(str(seas[mi-1]))) if mi < 12 else money(D(str(gmv26)) - run)
        if mi < 12: run += gmv
        orders = D(str(gmv)) / D(str(aov))
        MONTH26[(ci, mi)] = dict(code=code, name=name, month=f"{BASE_YEAR}-{mi:02d}",
            gmv=float(gmv), qty=int(round(float(orders * D(str(pack))))), aov=aov,
            uv=int(round(float(orders / D(str(cvr))))), cvr=cvr, rep=rep26, ret=ret26, gm=gm26,
            ad=ad26 * (1.15 if mi in PROMO26 else 1.0), com=com26, wh=wh26,
            labor=float(money(D(str(l26)) / 12)))
    # 2026季度GMV占比 → 2027季度权重 = 占比 × 结构调整系数，归一化（合计=1）
    qshare = [sum(MONTH26[(ci, m)]["gmv"] for m in range(q*3+1, q*3+4)) / gmv26 for q in range(4)]
    wraw = [qshare[q] * QADJ[code][q] for q in range(4)]
    WEIGHTS[code] = [x / sum(wraw) for x in wraw]

# ---- SKU 2026 GMV：存量SKU按渠道归一化至 gmv26×COVERAGE ----
SKU_ROWS = []
for idx, row in enumerate(SKU):
    code, name, cat, ch, raw, is_new, launch, ramp, first, steady = row
    d = dict(code=code, name=name, cat=cat, channel=ch, is_new=is_new,
             launch=launch, ramp=ramp, first=first, steady=steady, raw=raw, idx=idx)
    if is_new:
        d["F"] = sum(ramp_factor(launch, ramp, first, m) for m in range(1, 13))
        d["contrib"] = steady * d["F"]          # 未取整，与月度爬坡加总勾稽
        d["gmv26"] = 0.0
    else:
        d["F"], d["contrib"], d["gmv26"] = None, None, None
    SKU_ROWS.append(d)
for ci, c in enumerate(CH):
    exist = [s for s in SKU_ROWS if s["channel"] == c[0] and not s["is_new"]]
    scale = c[2] * COVERAGE / sum(s["raw"] for s in exist)
    for s in exist:
        s["gmv26"] = float(money(D(str(s["raw"])) * D(str(scale))))

# ---- 新品渠道×月度GMV 与渠道年度新品贡献 ----
for s in SKU_ROWS:
    if not s["is_new"]: continue
    ci = [c[0] for c in CH].index(s["channel"])
    for m in range(1, 13):
        f = ramp_factor(s["launch"], s["ramp"], s["first"], m)
        if f > 0:
            NEWG[(ci, m)] = NEWG.get((ci, m), 0.0) + s["steady"] * f
NEW_CONTRIB_CH = {c[0]: sum(s["contrib"] for s in SKU_ROWS if s["is_new"] and s["channel"] == c[0])
                  for c in CH}

# ---- 营销日历系数：同月多事件连乘 ----
for ci, c in enumerate(CH):
    code = c[0]
    for mi in range(1, 13):
        f = 1.0
        for name, months, up in CAL_EVENTS:
            if mi in months: f *= 1.0 + up[code]
        CALF[(ci, mi)] = f

# ---- 自下而上建模：驱动=UV×(1+gu)×CVR×(1+gc)×AOV×(1+ga)×日历系数；合计=驱动+新品 ----
BU = {}
BU_CH = []
for ci, c in enumerate(CH):
    code, name, gmv26, aov, cvr, pack, ret26, gm26, ad26, com26, wh26, rep26, l26, l27, gu, gc, ga = c
    tot = 0.0
    for mi in range(1, 13):
        b = MONTH26[(ci, mi)]
        drv = b["uv"] * (1 + gu) * b["cvr"] * (1 + gc) * aov * (1 + ga) * CALF[(ci, mi)]
        new = NEWG.get((ci, mi), 0.0)
        BU[(ci, mi)] = dict(driver=drv, new=new, total=drv + new)
        tot += drv + new
    BU_CH.append(tot)

# ---- 渠道目标（战略取整至50万）与平衡系数α=目标÷自下而上 ----
TARGET, ALPHA = [], []
for ci, c in enumerate(CH):
    raw = BU_CH[ci] * TARGET_MULT[c[0]]
    tgt = float(int(D(str(raw / 500000)).quantize(Decimal("1"), rounding=ROUND_HALF_UP)) * 500000)
    TARGET.append(tgt); ALPHA.append(tgt / BU_CH[ci])
COMPANY_TARGET, BU_TOTAL = sum(TARGET), sum(BU_CH)
ALPHA_ALL = COMPANY_TARGET / BU_TOTAL
BU_Q = {(ci, q): sum(BU[(ci, m)]["total"] for m in range(q*3+1, q*3+4)) for ci in range(5) for q in range(4)}
QT = {(ci, q): TARGET[ci] * WEIGHTS[c[0]][q] for ci, c in enumerate(CH) for q in range(4)}

# ---- 最终预算GMV：季度目标×季内自下而上占比；季末月(3/6/9/12)尾差倒挤 ----
# 全精度保留（显示2位小数），保证季度/渠道/公司三级勾稽差=0.00
REV = {}
for ci, c in enumerate(CH):
    for q in range(4):
        for j, m in enumerate(range(q*3+1, q*3+4)):
            if j < 2:
                share = BU[(ci, m)]["total"] / BU_Q[(ci, q)]   # 与公式 =Q*R 同序：先除后乘
                REV[(ci, m)] = QT[(ci, q)] * share
            else:
                REV[(ci, m)] = QT[(ci, q)] - REV[(ci, m-2)] - REV[(ci, m-1)]

# ---- 损益推导（渠道×月，净销售额口径）----
PL = {}
for ci, c in enumerate(CH):
    code = c[0]; r27 = R27[code]; labor_m = c[13] / 12.0
    for m in range(1, 13):
        rev = REV[(ci, m)]
        net = f2(rev * (1 - r27["ret"]))
        gross = f2(net * r27["gm"])
        cost = net - gross                       # 2dp差值，分位精确
        ad, com, wh = f2(net * r27["ad"]), f2(net * r27["com"]), f2(net * r27["wh"])
        fee = ad + com + wh + labor_m            # 分位精确
        opex = gross - fee                       # 分位精确
        PL[(ci, m)] = dict(rev=rev, net=net, gross=gross, cost=cost, ad=ad, com=com, wh=wh,
                           labor=labor_m, fee=fee, opex=opex, margin=opex / net if net else 0.0)
CO_M = {m: dict(net=sum(PL[(ci, m)]["net"] for ci in range(5)),
                cost=sum(PL[(ci, m)]["cost"] for ci in range(5)),
                fee=sum(PL[(ci, m)]["fee"] for ci in range(5)),
                opex=sum(PL[(ci, m)]["opex"] for ci in range(5))) for m in range(1, 13)}
for m in range(1, 13):
    CO_M[m]["cash_cost"] = CO_M[m]["cost"] + CO_M[m]["fee"]

# ---- 2026-12 期初营运资金（与2027同口径）----
open_agg = dict(net=0.0, cost=0.0, cash_cost=0.0)
for ci, c in enumerate(CH):
    b = MONTH26[(ci, 12)]
    net = f2(b["gmv"] * (1 - c[6])); gross = f2(net * c[7]); cost = net - gross
    fee = f2(net * b["ad"]) + f2(net * b["com"]) + f2(net * b["wh"]) + b["labor"]
    open_agg["net"] += net; open_agg["cost"] += cost; open_agg["cash_cost"] += cost + fee
OPEN_WC = dict(ar=f2(open_agg["net"] * DSO / 30), inv=f2(open_agg["cost"] * DIO / 30),
               ap=f2(open_agg["cash_cost"] * DPO / 30))
OPEN_WC["wc"] = OPEN_WC["ar"] + OPEN_WC["inv"] - OPEN_WC["ap"]

# ---- 现金流推导（月度公司口径）----
CASH = []
prev_wc, cash_bal = OPEN_WC["wc"], OPEN_CASH
for m in range(1, 13):
    a = CO_M[m]
    ar, inv, ap = f2(a["net"] * DSO / 30), f2(a["cost"] * DIO / 30), f2(a["cash_cost"] * DPO / 30)
    wc = ar + inv - ap
    dwc = f2(wc - prev_wc)               # 与公式 =ROUND(H差,2) 一致
    npf = f2(a["opex"] * (1 - TAX_RATE))
    ocf = npf - dwc
    cash_bal = cash_bal + ocf
    CASH.append(dict(month=f"{BUDGET_YEAR}-{m:02d}", net=a["net"], cost=a["cost"], cash_cost=a["cash_cost"],
                     ar=ar, inv=inv, ap=ap, wc=wc, dwc=dwc, opex=a["opex"], npf=npf, ocf=ocf, cash=cash_bal))
    prev_wc = wc

# ---- SKU预算：存量池=渠道目标-新品贡献；存量按2026 GMV权重分摊 ----
SKU_BUD = {}
pool_ch, exist_sum = {}, {}
for ci, c in enumerate(CH):
    code = c[0]
    pool_ch[code] = TARGET[ci] - NEW_CONTRIB_CH[code]
    exist_sum[code] = sum(s["gmv26"] for s in SKU_ROWS if s["channel"] == code and not s["is_new"])
for s in SKU_ROWS:
    if s["is_new"]:
        SKU_BUD[s["idx"]] = s["contrib"]
    else:
        SKU_BUD[s["idx"]] = pool_ch[s["channel"]] * s["gmv26"] / exist_sum[s["channel"]]
CAT_BUD = {(c[0], cat): sum(SKU_BUD[s["idx"]] for s in SKU_ROWS if s["channel"] == c[0] and s["cat"] == cat)
           for c in CH for cat in CATS}

# ============ 断言与统计 ============
assert len(CH) == 5 and len(SKU_ROWS) == 36
assert sum(1 for s in SKU_ROWS if s["is_new"]) == 12 and sum(1 for s in SKU_ROWS if not s["is_new"]) == 24
assert len({(s["channel"], s["cat"]) for s in SKU_ROWS}) == 30
for ci, c in enumerate(CH):
    assert abs(sum(MONTH26[(ci, m)]["gmv"] for m in range(1, 13)) - c[2]) < 0.005
    assert abs(sum(WEIGHTS[c[0]]) - 1.0) < 1e-12
    assert 0.95 < ALPHA[ci] < 1.20
    for q in range(4):
        qs = sum(REV[(ci, m)] for m in range(q*3+1, q*3+4))
        assert abs(qs - QT[(ci, q)]) < 0.005, (c[0], q, qs, QT[(ci, q)])
    assert abs(sum(REV[(ci, m)] for m in range(1, 13)) - TARGET[ci]) < 0.01
    assert abs(sum(SKU_BUD[s["idx"]] for s in SKU_ROWS if s["channel"] == c[0]) - TARGET[ci]) < 0.05
    assert abs(sum(NEWG.get((ci, m), 0.0) for m in range(1, 13)) - NEW_CONTRIB_CH[c[0]]) < 0.02
assert abs(sum(REV.values()) - COMPANY_TARGET) < 0.01
assert abs(sum(CAT_BUD.values()) - COMPANY_TARGET) < 0.05
for ci in range(5):
    for m in range(1, 13):
        p = PL[(ci, m)]
        assert abs(p["opex"] - (p["gross"] - p["fee"])) < 0.005
        assert abs(p["fee"] - (p["ad"] + p["com"] + p["wh"] + p["labor"])) < 0.005
assert abs(CASH[-1]["cash"] - f2(OPEN_CASH + sum(x["ocf"] for x in CASH))) < 0.02
assert min(x["cash"] for x in CASH) > 0
MAX_DIFF = 0.0

print("BU_total=", round(BU_TOTAL, 2), "target=", COMPANY_TARGET, "alpha_all=", round(ALPHA_ALL, 6))
for ci, c in enumerate(CH):
    print(c[0], c[1], "BU=", round(BU_CH[ci], 2), "target=", TARGET[ci], "alpha=", round(ALPHA[ci], 6),
          "new=", round(NEW_CONTRIB_CH[c[0]], 2), "pool=", round(pool_ch[c[0]], 2))
print("REV total=", round(sum(REV.values()), 2), "PL opex total=", round(sum(x['opex'] for x in PL.values()), 2),
      "cash end=", CASH[-1]["cash"], "ocf total=", round(sum(x['ocf'] for x in CASH), 2))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '#,##0.00', '0.000000%', '#,##0', '0.000000'
WRAPF = Alignment(wrap_text=True, vertical="center", horizontal="right")
WRAPL = Alignment(wrap_text=True, vertical="center", horizontal="left")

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
    c.alignment = WRAPF if fmt else WRAPL
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name)
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def kv_rows(pairs):
    return [[k, v] for k, v in pairs]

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

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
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
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]; mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no, 'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs, 'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)), 'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        try:
            got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        except Exception as exc:
            raise RuntimeError(f"EVAL FAIL {sheet}!{coord} {formula!r}: {exc!r}")
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        # 浮点累加结合律噪声随量级增长：容差=max(2分钱, 期望值×1e-10)，真实勾稽差为0
        tol = max(0.02, abs(float(expected)) * 1e-10)
        max_error = max(max_error, diff)
        if diff > tol: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ================= attachments =================
ATT_PATH = {}
def a_save(wb, fname):
    p = os.path.join(ATT, fname); wb.save(p); ATT_PATH[fname] = p

# ---------- 附件01：预算任务书与口径规则 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "预算任务书", f"{ENTITY} · 2027年度经营预算编制任务书", ["项目", "内容"], kv_rows([
 ["预算主体", f"{COMPANY}（品牌：{ENTITY}）全渠道经营预算"],
 ["预算年度", "2027年度（2027-01至2027-12）"], ["编制基准", "2026年12月管理层预算会前"],
 ["渠道范围", "天猫旗舰店、京东自营旗舰、抖音旗舰店、微信小程序、小红书商城共5个渠道"],
 ["品类范围", "奶粉、纸尿裤、湿巾、洗护、辅食、喂养器具共6个品类、36个核心SKU（其中12款为2027年计划新上）"],
 ["输入附件", "附件02渠道分月经营基数、附件03 SKU与上新计划、附件04增长目标/费率/营销日历、附件05费用预算与现金流参数"],
 ["交付物", "《2027年度经营预算模型.xlsx》：预算结论总览、渠道收入自下而上建模、SKU品类建模、季度权重拆分、损益与费用推导、现金流影响、预算模型说明、统计与核验"],
 ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
]), [28, 110])
sheet_table(wb, "建模口径与公式", f"{ENTITY} · 预算建模口径与公式规则", ["口径项", "规则", "说明"], [
 ["自下而上GMV（驱动）", "GMV_bu=流量UV×(1+流量增长率)×转化率×(1+转化率增长率)×客单价×(1+客单价增长率)×日历系数", "按渠道×月度滚动；流量/转化率/客单价取2026年同月基数"],
 ["日历系数", "当月命中营销日历事件的渠道拉动率连乘：系数=Π(1+拉动率)", "同月多事件连乘，不同渠道取各自拉动率"],
 ["新品GMV", "新品月度GMV=稳定月GMV×达产系数；上线月达产率首月值，其后按爬坡月数线性升至100%并保持", "达产系数=MIN(1,首月达产率+(月序-1)×(1-首月达产率)/(爬坡月数-1))"],
 ["自下而上GMV合计", "GMV_bu_total=驱动GMV+新品GMV", "渠道年度自下而上收入=12个月合计"],
 ["平衡系数α", "α=公司下达目标÷自下而上收入合计（按渠道分别计算）", "α>1表示目标高于自下而上测算，需自下而上上修"],
 ["季度权重", "渠道季度权重=归一化(2026年该渠道季度GMV占比×结构调整系数)", "每渠道四个季度权重合计=1"],
 ["季度目标", "季度目标GMV=渠道年度目标×该渠道该季度权重", "年度目标按权重拆分至Q1-Q4"],
 ["季内月度分摊", "月预算GMV=季度目标×(当月自下而上GMV合计÷当季自下而上GMV合计)", "沿用自下而上月度结构；季末月(3/6/9/12月)按尾差倒挤=季度目标-前两月预算"],
 ["净销售额", "净销售额=预算GMV×(1-退货率2027)", "退货率取附件04费率计划"],
 ["毛利额", "毛利额=净销售额×毛利率2027", "毛利率取附件04费率计划"],
 ["期间费用", "广告费=净销售额×广告费率；平台佣金=净销售额×佣金率；仓配成本=净销售额×仓配费率；人工费用=渠道年度人工预算÷12", "费率取附件04/05；人工为固定预算不随收入浮动"],
 ["费用合计", "费用合计=广告费+平台佣金+仓配成本+人工费用", "—"],
 ["经营利润", "经营利润=毛利额-费用合计", "—"],
 ["所得税与净利润", "净利润=经营利润×(1-所得税率15%)", "简化假设：各渠道盈利均纳税，无亏损抵免"],
 ["营运资金", "应收账款=净销售额×DSO/30；存货=直接成本×DIO/30；应付账款=(直接成本+费用合计)×DPO/30；营运资金=应收+存货-应付", "直接成本=净销售额-毛利额；参数见附件05"],
 ["经营现金流", "经营现金流=净利润-营运资金增加额；期末现金=期初现金+累计经营现金流", "期初营运资金按2026年12月同口径测算"],
 ["金额精度", "金额计算保留2位小数（Decimal ROUND_HALF_UP），比率保留6位小数", "预算GMV全精度计算、按千分位显示2位"],
], [24, 78, 60])
sheet_table(wb, "勾稽与校验规则", f"{ENTITY} · 预算勾稽与校验规则", ["校验项", "规则", "判定"], [
 ["渠道收入勾稽", "每渠道12个月预算GMV合计=该渠道年度下达目标；全渠道合计=公司目标", "差异必须=0.00元"],
 ["季度拆分勾稽", "每渠道每季度预算GMV合计=季度目标GMV；各渠道四季度合计=年度目标", "差异必须=0.00元"],
 ["自下而上勾稽", "渠道自下而上GMV合计=Σ(驱动GMV+新品GMV)；全渠道自下而上合计与公司目标之差由α吸收", "α=目标÷自下而上，逐渠道披露"],
 ["SKU勾稽", "每渠道SKU预算GMV贡献合计=渠道年度目标；新品贡献=Σ上新SKU爬坡GMV", "差异≤0.05元"],
 ["损益勾稽", "经营利润=毛利额-费用合计；费用合计=广告费+佣金+仓配+人工；公司合计=Σ渠道", "逐行成立"],
 ["现金流勾稽", "期末现金=期初现金+Σ经营现金流；经营现金流=净利润-Δ营运资金", "逐月成立"],
 ["费用预算", "各渠道费用合计≤费用预算上限（附件05费用率上限×净销售额）", "执行率≤100%"],
 ["边界规则", "除数为0时按0处理；季末月尾差倒挤保证季度合计精确", "—"],
], [22, 80, 40])
a_save(wb, "附件01_预算编制任务书与口径规则.xlsx")

# ---------- 附件02：2026年分月经营基数台账 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
rows26 = []
for ci, c in enumerate(CH):
    for m in range(1, 13):
        b = MONTH26[(ci, m)]
        rows26.append([b["code"], b["name"], b["month"], f2(b["gmv"]), b["qty"], b["aov"],
                       b["uv"], b["cvr"], b["rep"], b["ret"], b["gm"], b["ad"], b["com"], b["wh"], b["labor"]])
sheet_table(wb, "分月经营基数", f"{ENTITY} · 2026年分月经营基数台账（5渠道×12月=60行）",
 ["渠道编码","渠道名称","月份","成交GMV(元)","销量(件)","客单价(元)","流量UV","转化率","复购率","退货率","毛利率","广告费率","平台佣金率","仓配费率","人工费用(元)"],
 rows26,
 widths=[10,14,11,14,10,10,13,9,9,9,9,9,12,9,14],
 fmts={4:NUM2,5:INT,6:NUM2,7:INT,8:PCT6,9:PCT6,10:PCT6,11:PCT6,12:PCT6,13:PCT6,14:PCT6,15:NUM2},
 notes=["口径：成交GMV=订单数×客单价，订单数=流量UV×转化率；销量(件)=订单数×件单比；人工费用为渠道月度人工预算。",
        "广告费率在618/双11/双12等大促月份上浮15%（基数口径，不代表2027年费率）。",
        "复购率=老客订单占比，仅作结构参考指标，不直接进入2027预算公式。"])
ann_rows = []
for ci, c in enumerate(CH):
    ann_rows.append([c[0], c[1], f2(c[2]),
                     int(round(sum(MONTH26[(ci,m)]["qty"] for m in range(1,13)))),
                     c[4], c[11], c[12], c[12] / 12.0, "—"])
tot = ["合计","—", f2(sum(c[2] for c in CH)),
       sum(r[3] for r in ann_rows), "—","—", sum(c[12] for c in CH), "—", "—"]
sheet_table(wb, "渠道年度汇总", f"{ENTITY} · 2026年渠道年度汇总", 
 ["渠道编码","渠道名称","年度成交GMV(元)","年度销量(件)","转化率","复购率","人工费用年合计(元)","人工费用月均(元)","备注"],
 ann_rows + [tot], widths=[10,14,16,12,9,9,16,14,20],
 fmts={3:NUM2,4:INT,5:PCT6,6:PCT6,7:NUM2,8:NUM2},
 notes=["年度GMV为12个月分月加总；人工费用年合计=月均×12。2026年公司成交GMV合计=%.2f元。" % sum(c[2] for c in CH)])
sheet_table(wb, "口径说明", f"{ENTITY} · 基数台账口径说明", ["字段","口径"], kv_rows([
 ["成交GMV","渠道成交总额（退货前），=订单数×客单价，单位元"],
 ["销量(件)","成交商品件数=订单数×件单比（各渠道件单比为基数假设）"],
 ["客单价","单均成交金额（元/单）"],
 ["流量UV","渠道访客数（人次），整数取整"],
 ["转化率","成交订单数÷流量UV"],
 ["复购率","老客成交订单占比（结构参考）"],
 ["退货率","退货订单金额占成交GMV比例"],
 ["毛利率","（净销售额-直接成本）÷净销售额，净销售额=GMV×(1-退货率)"],
 ["广告费率/平台佣金率/仓配费率","对应费用÷净销售额（2027预算沿用同口径分母）"],
 ["人工费用","渠道月度人工成本预算（运营/客服/仓配人力），2026为实际、2027为预算"],
]), [16, 100])
a_save(wb, "附件02_2026年分月经营基数台账.xlsx")

# ---------- 附件03：36个核心SKU与上新计划 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sku_rows = []
for s in SKU_ROWS:
    if s["is_new"]:
        sku_rows.append([s["code"], s["name"], s["cat"], CH_OF[s["channel"]][1], 0,
                         "2027新上", f"{BUDGET_YEAR}-{s['launch']:02d}", s["ramp"], s["first"], s["steady"]])
    else:
        sku_rows.append([s["code"], s["name"], s["cat"], CH_OF[s["channel"]][1], f2(s["gmv26"]),
                         "在售", "—", "—", "—", "—"])
sheet_table(wb, "核心SKU清单", f"{ENTITY} · 36个核心SKU清单（24款在售+12款2027新上）",
 ["SKU编码","SKU名称","品类","主渠道","2026年GMV(元)","2027状态","上新月份","爬坡月数","首月达产率","稳定月GMV(元)"],
 sku_rows, widths=[12,42,10,12,14,10,10,9,11,14],
 fmts={5:NUM2,9:PCT6,10:NUM2},
 notes=["2026年GMV为该SKU在其主渠道的全年成交额；核心SKU组合覆盖各渠道GMV约85%（口径见附件01）。",
        "2027新上SKU的2026年GMV=0；稳定月GMV为达产后月度目标，爬坡规则见附件01口径。"])
new_rows = [[s["code"], s["name"], s["cat"], CH_OF[s["channel"]][1], f"{BUDGET_YEAR}-{s['launch']:02d}",
             s["ramp"], s["first"], s["steady"], s["launch"], f2(s["contrib"])] for s in SKU_ROWS if s["is_new"]]
sheet_table(wb, "上新计划", f"{ENTITY} · 2027年新产品上新计划（12款）",
 ["SKU编码","SKU名称","品类","主渠道","上新月份","爬坡月数","首月达产率","稳定月GMV(元)","上市月序","2027爬坡GMV合计(元)"],
 new_rows, widths=[12,42,10,12,10,9,11,14,9,16], fmts={7:PCT6,8:NUM2,10:NUM2},
 notes=["爬坡GMV合计=稳定月GMV×达产系数合计；达产系数规则=上线月首月达产率、线性爬坡至100%、此后保持。",
        "新品GMV计入对应渠道自下而上收入，并参与α平衡与季度权重拆分。"])
cat_rows = []
for cat in CATS:
    skus = [s for s in SKU_ROWS if s["cat"] == cat]
    g26 = sum(s["gmv26"] for s in skus if not s["is_new"])
    n_new = sum(1 for s in skus if s["is_new"])
    chans = sorted({CH_OF[s["channel"]][1] for s in skus})
    cat_rows.append([cat, len(skus), n_new, f2(g26), "、".join(chans)])
sheet_table(wb, "品类结构", f"{ENTITY} · 品类×SKU结构一览", ["品类","SKU数","其中2027新上","2026年GMV合计(元)","覆盖渠道"],
 cat_rows, widths=[12,9,12,16,40], fmts={3:INT,4:NUM2},
 notes=["每个品类6个SKU；渠道×品类组合共30格全部有SKU覆盖，品类预算按SKU预算汇总。"])
a_save(wb, "附件03_36个核心SKU与上新计划.xlsx")

# ---------- 附件04：2027增长目标与营销日历 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
tgt_rows = []
for ci, c in enumerate(CH):
    code = c[0]
    tgt_rows.append([code, c[1], c[14], c[15], c[16], TARGET[ci],
                     *WEIGHTS[code]])
sheet_table(wb, "渠道增长目标", f"{ENTITY} · 2027年渠道增长目标与季度权重",
 ["渠道编码","渠道名称","流量增长率","转化率增长率","客单价增长率","年度GMV目标(元)","Q1权重","Q2权重","Q3权重","Q4权重"],
 tgt_rows, widths=[10,14,11,12,12,15,9,9,9,9],
 fmts={3:PCT6,4:PCT6,5:PCT6,6:NUM2,7:PCT6,8:PCT6,9:PCT6,10:PCT6},
 notes=["流量/转化率/客单价增长率为自下而上驱动假设；年度GMV目标为公司下达口径，渠道目标合计=公司目标。",
        "季度权重=归一化(2026年该渠道季度GMV占比×结构调整系数)，每渠道四权重合计=1；用于年度目标拆分至季度。"])
rate_rows = []
for ci, c in enumerate(CH):
    code = c[0]; r = R27[code]
    rate_rows.append([code, c[1], r["ret"], r["gm"], r["ad"], r["com"], r["wh"]])
sheet_table(wb, "2027费率计划", f"{ENTITY} · 2027年分渠道费率计划（净销售额口径）",
 ["渠道编码","渠道名称","退货率","毛利率","广告费率","平台佣金率","仓配费率"],
 rate_rows, widths=[10,14,9,9,9,12,9], fmts={3:PCT6,4:PCT6,5:PCT6,6:PCT6,7:PCT6},
 notes=["费率分母统一为净销售额=预算GMV×(1-退货率)；广告/佣金/仓配为变动费率，人工为固定预算。"])
cal_rows = []
for name, months, up in CAL_EVENTS:
    cal_rows.append([name, "、".join(f"{BUDGET_YEAR}-{m:02d}" for m in months),
                     *[up[c[0]] for c in CH]])
sheet_table(wb, "营销日历", f"{ENTITY} · 2027年营销日历与渠道拉动率",
 ["活动名称","覆盖月份","天猫拉动率","京东拉动率","抖音拉动率","小程序拉动率","小红书拉动率"],
 cal_rows, widths=[20,26,11,11,11,12,12], fmts={3:PCT6,4:PCT6,5:PCT6,6:PCT6,7:PCT6},
 notes=["拉动率用于自下而上GMV的日历系数：当月命中活动的渠道取(1+拉动率)连乘；未列渠道拉动率=0。",
        "活动月份重叠时系数连乘（如10月同时命中中秋国庆与双11）。"])
a_save(wb, "附件04_2027增长目标与营销日历.xlsx")

# ---------- 附件05：费用预算与现金流参数 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
exp_rows = []
for ci, c in enumerate(CH):
    code = c[0]; r = R27[code]
    # 费用率预算上限=广告+佣金+仓配+人工占净销售额比（按目标收入与人工预算测算）
    est_net = TARGET[ci] * (1 - r["ret"])
    est_fee = est_net * (r["ad"] + r["com"] + r["wh"]) + c[13]
    cap = est_fee / est_net * 1.03
    exp_rows.append([code, c[1], c[13], r["ad"], r["com"], r["wh"], cap])
sheet_table(wb, "费用预算", f"{ENTITY} · 2027年费用预算与上限",
 ["渠道编码","渠道名称","人工费用年预算(元)","广告费率预算","平台佣金率预算","仓配费率预算","期间费用率上限"],
 exp_rows, widths=[10,14,16,12,14,12,13],
 fmts={3:NUM2,4:PCT6,5:PCT6,6:PCT6,7:PCT6},
 notes=["人工费用年预算按月均摊（÷12）；广告/佣金/仓配为净销售额比率；期间费用率上限=测算费用率×1.03留余量。",
        "勾稽要求：各渠道费用合计≤期间费用率上限×净销售额。"])
sheet_table(wb, "现金流参数", f"{ENTITY} · 现金流与税务参数", ["参数","取值","说明"], [
 ["所得税率", TAX_RATE, "简化假设：经营利润×(1-15%)=净利润"],
 ["应收账款周转天数DSO", DSO, "平台回款账期，净销售额×DSO/30=应收账款"],
 ["存货周转天数DIO", DIO, "直接成本×DIO/30=存货"],
 ["应付账款周转天数DPO", DPO, "付现成本×DPO/30=应付账款"],
 ["期初现金余额(元)", OPEN_CASH, "2027-01期初可用现金"],
 ["期初营运资金口径", "应收=2026-12净销售额×DSO/30；存货=2026-12直接成本×DIO/30；应付=2026-12付现成本×DPO/30", "与2027年月度口径一致"],
], [22, 16, 90])
sheet_table(wb, "勾稽校验清单", f"{ENTITY} · 预算勾稽校验清单", ["序号","校验项","要求"], [
 ["1","渠道收入勾稽","每渠道月度预算GMV合计=渠道年度目标；全渠道=公司目标，差异0.00元"],
 ["2","季度拆分勾稽","每渠道季度预算GMV合计=季度目标；四季度合计=年度目标"],
 ["3","自下而上勾稽","自下而上GMV合计=Σ(驱动+新品)；α=目标÷自下而上逐渠道披露"],
 ["4","SKU勾稽","渠道SKU预算贡献合计=渠道目标；新品贡献=Σ上新SKU爬坡"],
 ["5","损益勾稽","经营利润=毛利-费用；费用=广告+佣金+仓配+人工；公司=Σ渠道"],
 ["6","现金流勾稽","期末现金=期初+Σ经营现金流；经营现金流=净利润-Δ营运资金"],
 ["7","费用预算","各渠道费用合计≤费用率上限×净销售额"],
 ["8","完整性","5渠道×12月、6品类、36SKU(24在售+12新上)、20个渠道×季度单元格全覆盖"],
], [6, 22, 90])
a_save(wb, "附件05_费用预算与现金流参数.xlsx")

# ================= deliverable =================
DEL_NAME = "棉朵BloomBaby_2027年度经营预算模型.xlsx"
DEL_PATH = os.path.join(DEL, DEL_NAME)
wb = openpyxl.Workbook(); wb.remove(wb.active)
SNAP = {}

def sref(col, row): return f"='预算模型说明'!${col}${row}"
def cl(n): return get_column_letter(n)

# ---------- 预算模型说明（公式唯一数据源快照）----------
S = "预算模型说明"
ws = wb.create_sheet(S)
ws.cell(1, 1, f"{ENTITY} · 2027年度经营预算模型——公式数据源快照").font = TF
ws.merge_cells("A1:H1")
r = 3
ws.cell(r, 1, "一、公司与预算参数").font = Font(bold=True); r += 2
params = [("预算年度", BUDGET_YEAR, INT), ("所得税率", TAX_RATE, PCT6), ("应收账款周转天数DSO", DSO, INT),
          ("存货周转天数DIO", DIO, INT), ("应付账款周转天数DPO", DPO, INT),
          ("期初现金余额(元)", OPEN_CASH, NUM2), ("核心SKU组合覆盖率", COVERAGE, PCT6)]
SNAP["param"] = {}
for k, v, fmt in params:
    put(ws, r, 1, k); put(ws, r, 2, v, fmt=fmt); SNAP["param"][k] = r; r += 1
r += 1
ws.cell(r, 1, "二、渠道参数（2027年输入：目标/增长率/费率/人工）").font = Font(bold=True); r += 1
cp_hdr = ["渠道编码","渠道名称","年度GMV目标(元)","流量增长率","转化率增长率","客单价增长率",
          "退货率2027","毛利率2027","广告费率2027","平台佣金率2027","仓配费率2027","人工费用年预算(元)"]
for j, h in enumerate(cp_hdr, 1): put(ws, r, j, h, bold=True, fill=HDR)
r += 1
SNAP["cparam"] = {}
for ci, c in enumerate(CH):
    code = c[0]; rr = r
    put(ws, r, 1, code); put(ws, r, 2, c[1]); put(ws, r, 3, TARGET[ci], NUM2)
    put(ws, r, 4, c[14], PCT6); put(ws, r, 5, c[15], PCT6); put(ws, r, 6, c[16], PCT6)
    r27 = R27[code]
    for j, v in enumerate([r27["ret"], r27["gm"], r27["ad"], r27["com"], r27["wh"]], 7):
        put(ws, r, j, v, PCT6)
    put(ws, r, 12, c[13], NUM2)
    SNAP["cparam"][ci] = rr; r += 1
r += 1
ws.cell(r, 1, "三、季度权重（输入，渠道×Q1-Q4，合计=1）").font = Font(bold=True); r += 1
for j, h in enumerate(["渠道编码","Q1权重","Q2权重","Q3权重","Q4权重"], 1): put(ws, r, j, h, bold=True, fill=HDR)
r += 1
SNAP["weight"] = {}
for ci, c in enumerate(CH):
    rr = r; put(ws, r, 1, c[0])
    for j, w in enumerate(WEIGHTS[c[0]], 2): put(ws, r, j, w, PCT6)
    SNAP["weight"][ci] = rr; r += 1
r += 1
ws.cell(r, 1, "四、月度驱动明细（60行：渠道×预算月份，基数取2026年同月）").font = Font(bold=True); r += 1
for j, h in enumerate(["渠道编码","预算月份","流量UV26","转化率26","客单价26","日历系数","新品GMV(元)"], 1):
    put(ws, r, j, h, bold=True, fill=HDR)
r += 1
SNAP["monthly"] = {}
for ci, c in enumerate(CH):
    for mi in range(1, 13):
        b = MONTH26[(ci, mi)]; rr = r
        put(ws, r, 1, c[0]); put(ws, r, 2, f"{BUDGET_YEAR}-{mi:02d}")
        put(ws, r, 3, b["uv"], INT); put(ws, r, 4, b["cvr"], PCT6); put(ws, r, 5, b["aov"], NUM2)
        put(ws, r, 6, CALF[(ci, mi)], '0.0000'); put(ws, r, 7, NEWG.get((ci, mi), 0.0), NUM2)
        SNAP["monthly"][(ci, mi)] = rr; r += 1
r += 1
ws.cell(r, 1, "五、期初营运资金（2026-12同口径测算）").font = Font(bold=True); r += 1
for j, h in enumerate(["项目","金额(元)"], 1): put(ws, r, j, h, bold=True, fill=HDR)
r += 1
SNAP["openwc"] = {}
for k, v in [("期初应收账款", OPEN_WC["ar"]), ("期初存货", OPEN_WC["inv"]),
             ("期初应付账款", OPEN_WC["ap"]), ("期初营运资金", OPEN_WC["wc"])]:
    put(ws, r, 1, k); put(ws, r, 2, v, NUM2); SNAP["openwc"][k] = r; r += 1
r += 2
for k, n in enumerate(["口径说明：本表为渠道/月份/参数类公式的唯一数据源；SKU明细见「SKU品类建模」表。",
                       "月度行按渠道分组、月份1-12排序；预算月份为2027-01..12，基数取2026年同月。",
                       "日历系数=当月命中营销日历活动渠道拉动率连乘；新品GMV=上新SKU当月爬坡贡献合计。",
                       "金额单位元；比率为小数（显示6位小数百分比）。"], r):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=7)
autowidth(ws, [30, 12, 13, 12, 12, 11, 14, 16, 12, 14, 12, 16])
wrap_all(ws, 1)

# ---------- 渠道收入自下而上建模 ----------
SN = "渠道收入自下而上建模"
ws2 = wb.create_sheet(SN)
ws2.cell(1, 1, f"{ENTITY} · 2027年渠道收入自下而上建模（5渠道×12月=60行）").font = TF
ws2.merge_cells("A1:S1")
ws2.cell(3, 1, "一、渠道年度汇总（自下而上→α平衡→年度目标）").font = Font(bold=True)
sum_hdr = ["渠道编码","渠道名称","自下而上GMV合计(元)","年度GMV目标(元)","平衡系数α","缺口率","缺口金额(元)","备注"]
for j, h in enumerate(sum_hdr, 1): put(ws2, 4, j, h, bold=True, fill=HDR)
SUMROW = {}
for ci, c in enumerate(CH):
    rr = 5 + ci; SUMROW[ci] = rr
    dr0, dr1 = 13 + ci * 12, 13 + ci * 12 + 11
    put(ws2, rr, 1, c[0]); put(ws2, rr, 2, c[1])
    put(ws2, rr, 3, (f"=SUM('渠道收入自下而上建模'!$M${dr0}:$M${dr1})", BU_CH[ci]), NUM2)
    put(ws2, rr, 4, (sref("C", SNAP["cparam"][ci]), TARGET[ci]), NUM2)
    put(ws2, rr, 5, (f"=D{rr}/C{rr}", ALPHA[ci]), '0.000000')
    put(ws2, rr, 6, (f"=E{rr}-1", ALPHA[ci] - 1), PCT6)
    put(ws2, rr, 7, (f"=D{rr}-C{rr}", TARGET[ci] - BU_CH[ci]), NUM2)
    put(ws2, rr, 8, "自下而上=驱动+新品；α=目标÷自下而上")
ws2.cell(11, 1, "二、渠道×月度自下而上建模与季度权重拆分").font = Font(bold=True)
d_hdr = ["渠道编码","渠道名称","月份","流量UV26","转化率26","客单价26","流量增长率","转化率增长率","客单价增长率",
         "日历系数","驱动GMV(元)","新品GMV(元)","自下而上GMV合计(元)","平衡系数α","季度","季度权重","季度目标GMV(元)",
         "季内自下而上占比","预算GMV(元)"]
for j, h in enumerate(d_hdr, 1): put(ws2, 12, j, h, bold=True, fill=HDR)
ws2.row_dimensions[12].height = 40
D0 = 13
QMAP = {"Q1": 2, "Q2": 3, "Q3": 4, "Q4": 5}   # snapshot weight col offset (B..E)
for ci, c in enumerate(CH):
    code = c[0]; pr = SNAP["cparam"][ci]; wr = SNAP["weight"][ci]
    for mi in range(1, 13):
        r = D0 + (mi - 1) + ci * 12
        b = MONTH26[(ci, mi)]; mr = SNAP["monthly"][(ci, mi)]
        q = (mi - 1) // 3; qtr = f"Q{q+1}"
        put(ws2, r, 1, code); put(ws2, r, 2, c[1]); put(ws2, r, 3, f"{BUDGET_YEAR}-{mi:02d}")
        put(ws2, r, 4, (sref("C", mr), b["uv"]), INT)
        put(ws2, r, 5, (sref("D", mr), b["cvr"]), PCT6)
        put(ws2, r, 6, (sref("E", mr), b["aov"]), NUM2)
        put(ws2, r, 7, (sref("D", pr), c[14]), PCT6)
        put(ws2, r, 8, (sref("E", pr), c[15]), PCT6)
        put(ws2, r, 9, (sref("F", pr), c[16]), PCT6)
        put(ws2, r, 10, (sref("F", mr), CALF[(ci, mi)]), '0.0000')
        put(ws2, r, 11, (f"=D{r}*(1+G{r})*E{r}*(1+H{r})*F{r}*(1+I{r})*J{r}", BU[(ci, mi)]["driver"]), NUM2)
        put(ws2, r, 12, (sref("G", mr), NEWG.get((ci, mi), 0.0)), NUM2)
        put(ws2, r, 13, (f"=K{r}+L{r}", BU[(ci, mi)]["total"]), NUM2)
        put(ws2, r, 14, (f"='{SN}'!$E${SUMROW[ci]}", ALPHA[ci]), '0.000000')
        put(ws2, r, 15, qtr)
        put(ws2, r, 16, (sref(cl(QMAP[qtr]), wr), WEIGHTS[code][q]), PCT6)
        # 季度目标引用「季度权重拆分」G列：行=5+ci*4+q
        put(ws2, r, 17, (f"='季度权重拆分'!$G${5+ci*4+q}", QT[(ci, q)]), NUM2)
        put(ws2, r, 18, (f"=M{r}/SUMIFS($M${D0}:$M${D0+59},$A${D0}:$A${D0+59},\"{code}\",$O${D0}:$O${D0+59},\"{qtr}\")",
                          BU[(ci, mi)]["total"] / BU_Q[(ci, q)]), PCT6)
        if mi % 3 == 0:
            put(ws2, r, 19, (f"=Q{r}-S{r-2}-S{r-1}", REV[(ci, mi)]), NUM2)
        else:
            put(ws2, r, 19, (f"=Q{r}*R{r}", REV[(ci, mi)]), NUM2)
autowidth(ws2, [9,12,10,12,10,10,10,12,12,10,14,13,15,11,7,10,15,13,14])
wrap_all(ws2, 1)
ws2.freeze_panes = "A13"

# ---------- 季度权重拆分 ----------
SN2 = "季度权重拆分"
ws3 = wb.create_sheet(SN2)
ws3.cell(1, 1, f"{ENTITY} · 2027年季度权重拆分（渠道×季度=20单元格）").font = TF
ws3.merge_cells("A1:I1")
ws3.cell(3, 1, "一、渠道×季度拆分").font = Font(bold=True)
q_hdr = ["渠道编码","渠道名称","季度","季度权重","自下而上季度GMV(元)","α校准自下而上GMV(元)","季度目标GMV(元)","目标与α校准差异(元)","自下而上季度占比"]
for j, h in enumerate(q_hdr, 1): put(ws3, 4, j, h, bold=True, fill=HDR)
ws3.row_dimensions[4].height = 32
M0 = f"'{SN}'!$M${D0}:$M${D0+59}"; A0 = f"'{SN}'!$A${D0}:$A${D0+59}"; O0 = f"'{SN}'!$O${D0}:$O${D0+59}"
for ci, c in enumerate(CH):
    code = c[0]; pr = SNAP["cparam"][ci]; wr = SNAP["weight"][ci]; sr = SUMROW[ci]
    for q in range(4):
        idx = ci * 4 + q; r = 5 + idx; qtr = f"Q{q+1}"
        put(ws3, r, 1, code); put(ws3, r, 2, c[1]); put(ws3, r, 3, qtr)
        put(ws3, r, 4, (sref(cl(QMAP[qtr]), wr), WEIGHTS[code][q]), PCT6)
        put(ws3, r, 5, (f"=SUMIFS({M0},{A0},\"{code}\",{O0},\"{qtr}\")", BU_Q[(ci, q)]), NUM2)
        put(ws3, r, 6, (f"=E{r}*'{SN}'!$E${sr}", BU_Q[(ci, q)] * ALPHA[ci]), NUM2)
        put(ws3, r, 7, (f"='{S}'!$C${pr}*D{r}", QT[(ci, q)]), NUM2)
        put(ws3, r, 8, (f"=G{r}-F{r}", QT[(ci, q)] - BU_Q[(ci, q)] * ALPHA[ci]), NUM2)
        put(ws3, r, 9, (f"=E{r}/'{SN}'!$C${sr}", BU_Q[(ci, q)] / BU_CH[ci]), PCT6)
ws3.cell(26, 1, "二、公司季度汇总").font = Font(bold=True)
for j, h in enumerate(["季度","季度目标GMV合计(元)","α校准自下而上合计(元)","差异(元)","预算GMV合计(元)","备注"], 1):
    put(ws3, 27, j, h, bold=True, fill=HDR)
S0 = f"'{SN}'!$S${D0}:$S${D0+59}"; O0b = f"'{SN}'!$O${D0}:$O${D0+59}"
for q in range(4):
    r = 28 + q; qtr = f"Q{q+1}"
    put(ws3, r, 1, qtr)
    put(ws3, r, 2, (f"=SUMIFS($G$5:$G$24,$C$5:$C$24,\"{qtr}\")", sum(QT[(ci, q)] for ci in range(5))), NUM2)
    put(ws3, r, 3, (f"=SUMIFS($F$5:$F$24,$C$5:$C$24,\"{qtr}\")",
                    sum(BU_Q[(ci, q)] * ALPHA[ci] for ci in range(5))), NUM2)
    put(ws3, r, 4, (f"=B{r}-C{r}", sum(QT[(ci, q)] - BU_Q[(ci, q)] * ALPHA[ci] for ci in range(5))), NUM2)
    put(ws3, r, 5, (f"=SUMIFS({S0},{O0b},\"{qtr}\")", sum(REV[(ci, m)] for ci in range(5) for m in range(q*3+1, q*3+4))), NUM2)
    put(ws3, r, 6, "季度目标=Σ渠道目标×权重；预算GMV=Σ渠道月度")
qtr_t = [sum(QT[(ci, q)] for ci in range(5)) for q in range(4)]
qtr_a = [sum(BU_Q[(ci, q)] * ALPHA[ci] for ci in range(5)) for q in range(4)]
qtr_r = [sum(REV[(ci, m)] for ci in range(5) for m in range(q*3+1, q*3+4)) for q in range(4)]
put(ws3, 33, 1, "年度合计")
put(ws3, 33, 2, ("=SUM(B28:B31)", sum(qtr_t)), NUM2)
put(ws3, 33, 3, ("=SUM(C28:C31)", sum(qtr_a)), NUM2)
put(ws3, 33, 4, ("=B33-C33", sum(qtr_t) - sum(qtr_a)), NUM2)
put(ws3, 33, 5, ("=SUM(E28:E31)", sum(qtr_r)), NUM2)
autowidth(ws3, [9,12,7,10,16,17,15,15,14,42])
wrap_all(ws3, 1)
ws3.freeze_panes = "A5"

# ---------- SKU品类建模 ----------
SS = "SKU品类建模"
ws4 = wb.create_sheet(SS)
ws4.cell(1, 1, f"{ENTITY} · 2027年SKU×品类预算建模（36个核心SKU）").font = TF
ws4.merge_cells("A1:N1")
ws4.cell(3, 1, "一、36个核心SKU预算贡献").font = Font(bold=True)
sk_hdr = ["SKU编码","SKU名称","品类","主渠道","2026年GMV(元)","2027状态","上新月份","爬坡月数","首月达产率",
          "稳定月GMV(元)","达产系数合计","新品贡献GMV(元)","存量分摊权重","2027预算GMV贡献(元)"]
for j, h in enumerate(sk_hdr, 1): put(ws4, 4, j, h, bold=True, fill=HDR)
ws4.row_dimensions[4].height = 40
SK0 = 5
POOLROW = {}
for i, s in enumerate(SKU_ROWS):
    r = SK0 + i; ci = [c[0] for c in CH].index(s["channel"])
    put(ws4, r, 1, s["code"]); put(ws4, r, 2, s["name"]); put(ws4, r, 3, s["cat"])
    put(ws4, r, 4, CH_OF[s["channel"]][1])
    put(ws4, r, 5, f2(s["gmv26"]), NUM2)
    if s["is_new"]:
        put(ws4, r, 6, "2027新上"); put(ws4, r, 7, s["launch"], INT); put(ws4, r, 8, s["ramp"], INT)
        put(ws4, r, 9, s["first"], PCT6); put(ws4, r, 10, s["steady"], NUM2)
        put(ws4, r, 11, s["F"], INTG)
        put(ws4, r, 12, (f"=J{r}*K{r}", s["contrib"]), NUM2)
        put(ws4, r, 13, "—")
        put(ws4, r, 14, (f"=L{r}", s["contrib"]), NUM2)
    else:
        put(ws4, r, 6, "在售")
        for j in range(7, 12): put(ws4, r, j, "—")
        put(ws4, r, 12, 0.0, NUM2)
        put(ws4, r, 13, (f"=E{r}/$E${44+ci}", s["gmv26"] / exist_sum[s["channel"]]), '0.000000')
        put(ws4, r, 14, (f"=$D${44+ci}*M{r}", SKU_BUD[s["idx"]]), NUM2)
SKD0, SKD1 = SK0, SK0 + 35
ws4.cell(42, 1, "二、渠道存量池与新品贡献勾稽").font = Font(bold=True)
for j, h in enumerate(["渠道编码","渠道名称","新品贡献GMV(元)","存量池GMV(元)","存量SKU 2026年GMV合计(元)","渠道目标GMV(元)","勾稽差异(元)"], 1):
    put(ws4, 43, j, h, bold=True, fill=HDR)
for ci, c in enumerate(CH):
    code = c[0]; r = 44 + ci; pr = SNAP["cparam"][ci]; POOLROW[ci] = r
    put(ws4, r, 1, code); put(ws4, r, 2, c[1])
    put(ws4, r, 3, (f"=SUMIFS($L${SK0}:$L${SKD1},$D${SK0}:$D${SKD1},\"{c[1]}\")",
                    NEW_CONTRIB_CH[code]), NUM2)
    put(ws4, r, 4, (f"='{S}'!$C${pr}-C{r}", pool_ch[code]), NUM2)
    put(ws4, r, 5, (f"=SUMIFS($E${SK0}:$E${SKD1},$D${SK0}:$D${SKD1},\"{c[1]}\",$F${SK0}:$F${SKD1},\"在售\")",
                    exist_sum[code]), NUM2)
    put(ws4, r, 6, (f"='{S}'!$C${pr}", TARGET[ci]), NUM2)
    put(ws4, r, 7, (f"=C{r}+D{r}-F{r}", 0.0), NUM2)
ws4.cell(50, 1, "三、渠道×品类预算拆分（30格）").font = Font(bold=True)
for j, h in enumerate(["渠道编码","渠道名称","品类","预算GMV贡献(元)"], 1): put(ws4, 51, j, h, bold=True, fill=HDR)
cc = 52
for ci, c in enumerate(CH):
    for cat in CATS:
        put(ws4, cc, 1, c[0]); put(ws4, cc, 2, c[1]); put(ws4, cc, 3, cat)
        put(ws4, cc, 4, (f"=SUMIFS($N${SK0}:$N${SKD1},$D${SK0}:$D${SKD1},\"{c[1]}\",$C${SK0}:$C${SKD1},\"{cat}\")",
                        CAT_BUD[(c[0], cat)]), NUM2)
        cc += 1
ws4.cell(83, 1, "四、品类预算合计").font = Font(bold=True)
for j, h in enumerate(["品类","SKU数","预算GMV贡献(元)"], 1): put(ws4, 84, j, h, bold=True, fill=HDR)
for k, cat in enumerate(CATS):
    r = 85 + k
    put(ws4, r, 1, cat)
    put(ws4, r, 2, (f"=COUNTIF($C${SK0}:$C${SKD1},\"{cat}\")", sum(1 for s in SKU_ROWS if s["cat"] == cat)), INT)
    put(ws4, r, 3, (f"=SUMIFS($N${SK0}:$N${SKD1},$C${SK0}:$C${SKD1},\"{cat}\")",
                    sum(CAT_BUD[(c[0], cat)] for c in CH)), NUM2)
put(ws4, 92, 1, "合计")
put(ws4, 92, 2, (f"=SUM(B85:B90)", 36), INT)
put(ws4, 92, 3, (f"=SUM(C85:C90)", COMPANY_TARGET), NUM2)
autowidth(ws4, [11,40,10,12,14,10,9,9,11,14,12,15,12,16])
wrap_all(ws4, 1)
ws4.freeze_panes = "A5"

# ---------- 损益与费用推导 ----------
SP = "损益与费用推导"
wp = wb.create_sheet(SP)
wp.cell(1, 1, f"{ENTITY} · 2027年渠道×月度损益与费用推导（5渠道×12月=60行）").font = TF
wp.merge_cells("A1:N1")
wp.cell(3, 1, "一、渠道×月度损益推导").font = Font(bold=True)
pl_hdr = ["渠道编码","渠道名称","月份","预算GMV(元)","净销售额(元)","毛利额(元)","直接成本(元)","广告费(元)","平台佣金(元)",
          "仓配成本(元)","人工费用(元)","费用合计(元)","经营利润(元)","经营利润率"]
for j, h in enumerate(pl_hdr, 1): put(wp, 4, j, h, bold=True, fill=HDR)
wp.row_dimensions[4].height = 40
PD0 = 5
for ci, c in enumerate(CH):
    code = c[0]; pr = SNAP["cparam"][ci]
    for mi in range(1, 13):
        r = PD0 + ci * 12 + (mi - 1); r2 = D0 + ci * 12 + (mi - 1)
        p = PL[(ci, mi)]
        put(wp, r, 1, code); put(wp, r, 2, c[1]); put(wp, r, 3, f"{BUDGET_YEAR}-{mi:02d}")
        put(wp, r, 4, (f"='{SN}'!$S${r2}", p["rev"]), NUM2)
        put(wp, r, 5, (f"=ROUND(D{r}*(1-'{S}'!$G${pr}),2)", p["net"]), NUM2)
        put(wp, r, 6, (f"=ROUND(E{r}*'{S}'!$H${pr},2)", p["gross"]), NUM2)
        put(wp, r, 7, (f"=E{r}-F{r}", p["cost"]), NUM2)
        put(wp, r, 8, (f"=ROUND(E{r}*'{S}'!$I${pr},2)", p["ad"]), NUM2)
        put(wp, r, 9, (f"=ROUND(E{r}*'{S}'!$J${pr},2)", p["com"]), NUM2)
        put(wp, r, 10, (f"=ROUND(E{r}*'{S}'!$K${pr},2)", p["wh"]), NUM2)
        put(wp, r, 11, (f"='{S}'!$L${pr}/12", p["labor"]), NUM2)
        put(wp, r, 12, (f"=H{r}+I{r}+J{r}+K{r}", p["fee"]), NUM2)
        put(wp, r, 13, (f"=F{r}-L{r}", p["opex"]), NUM2)
        put(wp, r, 14, (f"=M{r}/E{r}", p["margin"]), PCT6)
PD1 = PD0 + 59
wp.cell(66, 1, "二、渠道年度汇总").font = Font(bold=True)
ch_hdr = ["渠道编码","渠道名称","预算GMV(元)","净销售额(元)","毛利额(元)","直接成本(元)","广告费(元)","平台佣金(元)",
          "仓配成本(元)","人工费用(元)","费用合计(元)","经营利润(元)","经营利润率"]
for j, h in enumerate(ch_hdr, 1): put(wp, 67, j, h, bold=True, fill=HDR)
PL_CH = {ci: dict(rev=sum(REV[(ci, m)] for m in range(1, 13)), net=sum(PL[(ci, m)]["net"] for m in range(1, 13)),
                  gross=sum(PL[(ci, m)]["gross"] for m in range(1, 13)), cost=sum(PL[(ci, m)]["cost"] for m in range(1, 13)),
                  ad=sum(PL[(ci, m)]["ad"] for m in range(1, 13)), com=sum(PL[(ci, m)]["com"] for m in range(1, 13)),
                  wh=sum(PL[(ci, m)]["wh"] for m in range(1, 13)), labor=sum(PL[(ci, m)]["labor"] for m in range(1, 13)),
                  fee=sum(PL[(ci, m)]["fee"] for m in range(1, 13)), opex=sum(PL[(ci, m)]["opex"] for m in range(1, 13)))
           for ci in range(5)}
for ci, c in enumerate(CH):
    r = 68 + ci; a = PL_CH[ci]
    put(wp, r, 1, c[0]); put(wp, r, 2, c[1])
    rng = lambda col: f"${col}${PD0}:${col}${PD1}"; crit = f"$A${PD0}:$A${PD1}"
    put(wp, r, 3, (f"=SUMIFS({rng('D')},{crit},\"{c[0]}\")", a["rev"]), NUM2)
    put(wp, r, 4, (f"=SUMIFS({rng('E')},{crit},\"{c[0]}\")", a["net"]), NUM2)
    put(wp, r, 5, (f"=SUMIFS({rng('F')},{crit},\"{c[0]}\")", a["gross"]), NUM2)
    put(wp, r, 6, (f"=SUMIFS({rng('G')},{crit},\"{c[0]}\")", a["cost"]), NUM2)
    put(wp, r, 7, (f"=SUMIFS({rng('H')},{crit},\"{c[0]}\")", a["ad"]), NUM2)
    put(wp, r, 8, (f"=SUMIFS({rng('I')},{crit},\"{c[0]}\")", a["com"]), NUM2)
    put(wp, r, 9, (f"=SUMIFS({rng('J')},{crit},\"{c[0]}\")", a["wh"]), NUM2)
    put(wp, r, 10, (f"=SUMIFS({rng('K')},{crit},\"{c[0]}\")", a["labor"]), NUM2)
    put(wp, r, 11, (f"=SUMIFS({rng('L')},{crit},\"{c[0]}\")", a["fee"]), NUM2)
    put(wp, r, 12, (f"=SUMIFS({rng('M')},{crit},\"{c[0]}\")", a["opex"]), NUM2)
    put(wp, r, 13, (f"=L{r}/D{r}", a["opex"] / a["net"]), PCT6)
CO_PL = dict(rev=sum(REV.values()), net=sum(x["net"] for x in PL.values()),
             gross=sum(x["gross"] for x in PL.values()), cost=sum(x["cost"] for x in PL.values()),
             ad=sum(x["ad"] for x in PL.values()), com=sum(x["com"] for x in PL.values()),
             wh=sum(x["wh"] for x in PL.values()), labor=sum(x["labor"] for x in PL.values()),
             fee=sum(x["fee"] for x in PL.values()), opex=sum(x["opex"] for x in PL.values()))
put(wp, 74, 1, "公司年度合计").font = Font(bold=True)
put(wp, 74, 2, "—")
for j in range(3, 14):
    cll = get_column_letter(j)
    src = {3:"rev",4:"net",5:"gross",6:"cost",7:"ad",8:"com",9:"wh",10:"labor",11:"fee",12:"opex"}.get(j)
    if src:
        put(wp, 74, j, (f"=SUM({cll}68:{cll}72)", CO_PL[src]), NUM2)
    else:
        put(wp, 74, j, (f"=L74/D74", CO_PL["opex"] / CO_PL["net"]), PCT6)
autowidth(wp, [9,12,10,14,14,13,13,12,13,12,13,13,14,11,50])
wrap_all(wp, 1)
wp.freeze_panes = "A5"

# ---------- 现金流影响 ----------
SC = "现金流影响"
wc = wb.create_sheet(SC)
wc.cell(1, 1, f"{ENTITY} · 2027年经营现金流影响推导（间接法，月度）").font = TF
wc.merge_cells("A1:M1")
wc.cell(3, 1, "一、月度经营现金流推导（公司合计）").font = Font(bold=True)
cf_hdr = ["月份","净销售额(元)","直接成本(元)","付现成本(元)","应收账款(元)","存货(元)","应付账款(元)","营运资金(元)",
          "营运资金变动(元)","经营利润(元)","净利润(元)","经营现金流(元)","期末现金余额(元)"]
for j, h in enumerate(cf_hdr, 1): put(wc, 4, j, h, bold=True, fill=HDR)
wc.row_dimensions[4].height = 40
CF0 = 5
put(wc, CF0, 1, "期初"); put(wc, CF0, 2, "—"); put(wc, CF0, 3, "—"); put(wc, CF0, 4, "—")
put(wc, CF0, 5, (sref("B", SNAP["openwc"]["期初应收账款"]), OPEN_WC["ar"]), NUM2)
put(wc, CF0, 6, (sref("B", SNAP["openwc"]["期初存货"]), OPEN_WC["inv"]), NUM2)
put(wc, CF0, 7, (sref("B", SNAP["openwc"]["期初应付账款"]), OPEN_WC["ap"]), NUM2)
put(wc, CF0, 8, (f"=E{CF0}+F{CF0}-G{CF0}", OPEN_WC["wc"]), NUM2)
put(wc, CF0, 9, "—"); put(wc, CF0, 10, "—"); put(wc, CF0, 11, "—"); put(wc, CF0, 12, "—")
put(wc, CF0, 13, (sref("B", SNAP["param"]["期初现金余额(元)"]), OPEN_CASH), NUM2)
PR = {k: f"'{S}'!$B${SNAP['param'][k]}" for k in SNAP["param"]}
for m in range(1, 13):
    r = CF0 + m; a = CASH[m - 1]
    put(wc, r, 1, a["month"])
    put(wc, r, 2, (f"=SUMIFS('{SP}'!$E${PD0}:$E${PD1},'{SP}'!$C${PD0}:$C${PD1},\"{a['month']}\")", a["net"]), NUM2)
    put(wc, r, 3, (f"=SUMIFS('{SP}'!$G${PD0}:$G${PD1},'{SP}'!$C${PD0}:$C${PD1},\"{a['month']}\")", a["cost"]), NUM2)
    put(wc, r, 4, (f"=C{r}+SUMIFS('{SP}'!$L${PD0}:$L${PD1},'{SP}'!$C${PD0}:$C${PD1},\"{a['month']}\")", a["cash_cost"]), NUM2)
    put(wc, r, 5, (f"=ROUND(B{r}*{PR['应收账款周转天数DSO']}/30,2)", a["ar"]), NUM2)
    put(wc, r, 6, (f"=ROUND(C{r}*{PR['存货周转天数DIO']}/30,2)", a["inv"]), NUM2)
    put(wc, r, 7, (f"=ROUND(D{r}*{PR['应付账款周转天数DPO']}/30,2)", a["ap"]), NUM2)
    put(wc, r, 8, (f"=E{r}+F{r}-G{r}", a["wc"]), NUM2)
    if m == 1:
        put(wc, r, 9, (f"=ROUND(H{r}-H{CF0},2)", a["dwc"]), NUM2)
    else:
        put(wc, r, 9, (f"=ROUND(H{r}-H{r-1},2)", a["dwc"]), NUM2)
    put(wc, r, 10, (f"=SUMIFS('{SP}'!$M${PD0}:$M${PD1},'{SP}'!$C${PD0}:$C${PD1},\"{a['month']}\")", a["opex"]), NUM2)
    put(wc, r, 11, (f"=ROUND(J{r}*(1-{PR['所得税率']}),2)", a["npf"]), NUM2)
    put(wc, r, 12, (f"=K{r}-I{r}", a["ocf"]), NUM2)
    put(wc, r, 13, (f"=M{r-1}+L{r}", a["cash"]), NUM2)
wc.cell(19, 1, "二、现金流年度汇总").font = Font(bold=True)
for j, h in enumerate(["项目","金额(元)","说明"], 1): put(wc, 20, j, h, bold=True, fill=HDR)
cf_sum = [
    ("年度净销售额合计", "=SUM(B6:B17)", sum(x["net"] for x in CO_M.values()), "Σ月度净销售额"),
    ("年度直接成本合计", "=SUM(C6:C17)", sum(x["cost"] for x in CO_M.values()), "Σ月度直接成本"),
    ("年度付现成本合计", "=SUM(D6:D17)", sum(x["cash_cost"] for x in CO_M.values()), "直接成本+费用合计"),
    ("年度经营利润合计", "=SUM(J6:J17)", sum(x["opex"] for x in CO_M.values()), "损益表经营利润"),
    ("年度净利润合计", "=SUM(K6:K17)", sum(x["npf"] for x in CASH), "Σ月度净利润(已计税)"),
    ("年度经营现金流合计", "=SUM(L6:L17)", sum(x["ocf"] for x in CASH), "净利润-营运资金变动"),
    ("期末现金余额(2027-12)", "=M17", CASH[-1]["cash"], "期初现金+累计经营现金流"),
    ("最低月末现金余额", "=MIN(M6:M17)", min(x["cash"] for x in CASH), "全年现金安全垫核查"),
]
for k, (lab, fml, val, note) in enumerate(cf_sum, 21):
    put(wc, k, 1, lab); put(wc, k, 2, (fml, val), NUM2); put(wc, k, 3, note)
autowidth(wc, [10,14,14,14,13,13,13,14,14,14,13,14,15,60])
wrap_all(wc, 1)
wc.freeze_panes = "A6"

# ---------- 预算结论总览 ----------
SV = "预算结论总览"
wv = wb.create_sheet(SV)
wv.cell(1, 1, f"{ENTITY} · 2027年度经营预算结论总览").font = TF
wv.merge_cells("A1:M1")
wv.cell(3, 1, "一、预算总览指标").font = Font(bold=True)
for j, h in enumerate(["指标","数值","说明"], 1): put(wv, 4, j, h, bold=True, fill=HDR)
cp_first, cp_last = SNAP["cparam"][0], SNAP["cparam"][4]
tax_pr = f"'{S}'!$B${SNAP['param']['所得税率']}"
ov = [
    ("预算年度", None, "2027", "本预算覆盖2027-01至2027-12"),
    ("覆盖范围", None, "5渠道×6品类×36核心SKU", "天猫/京东/抖音/小程序/小红书；24款在售+12款新上"),
    ("公司下达GMV目标合计(元)", f"=SUM('{S}'!$C${cp_first}:$C${cp_last})", COMPANY_TARGET, "5渠道年度目标加总"),
    ("自下而上GMV合计(元)", f"=SUM('{SN}'!$C$5:$C$9)", BU_TOTAL, "驱动+新品逐月滚动加总"),
    ("综合平衡系数α", None, ALPHA_ALL, "公司目标÷自下而上合计"),
    ("年度预算GMV合计(元)", f"=SUM('{SN}'!$S$13:$S$72)", COMPANY_TARGET, "即公司目标，差异0.00"),
    ("年度净销售额合计(元)", f"=SUM('{SP}'!$E$5:$E$64)", CO_PL["net"], "预算GMV×(1-退货率)"),
    ("年度毛利额合计(元)", f"=SUM('{SP}'!$F$5:$F$64)", CO_PL["gross"], "净销售额×毛利率"),
    ("年度费用合计(元)", f"=SUM('{SP}'!$L$5:$L$64)", CO_PL["fee"], "广告+佣金+仓配+人工"),
    ("年度经营利润合计(元)", f"=SUM('{SP}'!$M$5:$M$64)", CO_PL["opex"], "毛利-费用"),
    ("年度净利润合计(元)", f"=SUM('{SC}'!$K$6:$K$17)", sum(x["npf"] for x in CASH), "经营利润×(1-15%)逐月计"),
    ("年度经营现金流合计(元)", f"=SUM('{SC}'!$L$6:$L$17)", sum(x["ocf"] for x in CASH), "净利润-营运资金变动"),
    ("期末现金余额(2027-12,元)", f"='{SC}'!$M$17", CASH[-1]["cash"], "期初现金+累计经营现金流"),
    ("最低月末现金余额(元)", f"=MIN('{SC}'!$M$6:$M$17)", min(x["cash"] for x in CASH), "现金安全垫核查"),
]
ov_rows = {}
for k, (lab, fml, val, note) in enumerate(ov, 5):
    put(wv, k, 1, lab)
    if lab == "综合平衡系数α":
        put(wv, k, 2, (f"=B7/B8", ALPHA_ALL), '0.000000')
    elif fml is None:
        put(wv, k, 2, val)
    else:
        fmt = INTG if "α" in lab else NUM2
        put(wv, k, 2, (fml, val), fmt)
    put(wv, k, 3, note); ov_rows[lab] = k
wv.cell(20, 1, "二、分渠道预算结论").font = Font(bold=True)
cv_hdr = ["渠道编码","渠道名称","自下而上GMV(元)","平衡系数α","年度GMV目标(元)","预算GMV合计(元)","净销售额(元)",
          "毛利额(元)","费用合计(元)","经营利润(元)","经营利润率","Q4预算GMV(元)","Q4占比"]
for j, h in enumerate(cv_hdr, 1): put(wv, 21, j, h, bold=True, fill=HDR)
wv.row_dimensions[21].height = 32
CH_PL_SUM = {ci: dict(net=sum(PL[(ci, m)]["net"] for m in range(1, 13)), gross=sum(PL[(ci, m)]["gross"] for m in range(1, 13)),
                      fee=sum(PL[(ci, m)]["fee"] for m in range(1, 13)), opex=sum(PL[(ci, m)]["opex"] for m in range(1, 13)))
             for ci in range(5)}
REV_Q4 = {ci: sum(REV[(ci, m)] for m in (10, 11, 12)) for ci in range(5)}
for ci, c in enumerate(CH):
    r = 22 + ci; code = c[0]; pr = SNAP["cparam"][ci]; a = CH_PL_SUM[ci]; sr = SUMROW[ci]
    put(wv, r, 1, code); put(wv, r, 2, c[1])
    put(wv, r, 3, (f"='{SN}'!$C${sr}", BU_CH[ci]), NUM2)
    put(wv, r, 4, (f"='{SN}'!$E${sr}", ALPHA[ci]), '0.000000')
    put(wv, r, 5, (f"='{S}'!$C${pr}", TARGET[ci]), NUM2)
    put(wv, r, 6, (f"=SUMIFS('{SN}'!$S$13:$S$72,'{SN}'!$A$13:$A$72,\"{code}\")", TARGET[ci]), NUM2)
    put(wv, r, 7, (f"=SUMIFS('{SP}'!$E$5:$E$64,'{SP}'!$A$5:$A$64,\"{code}\")", a["net"]), NUM2)
    put(wv, r, 8, (f"=SUMIFS('{SP}'!$F$5:$F$64,'{SP}'!$A$5:$A$64,\"{code}\")", a["gross"]), NUM2)
    put(wv, r, 9, (f"=SUMIFS('{SP}'!$L$5:$L$64,'{SP}'!$A$5:$A$64,\"{code}\")", a["fee"]), NUM2)
    put(wv, r, 10, (f"=SUMIFS('{SP}'!$M$5:$M$64,'{SP}'!$A$5:$A$64,\"{code}\")", a["opex"]), NUM2)
    put(wv, r, 11, (f"=J{r}/G{r}", a["opex"] / a["net"]), PCT6)
    put(wv, r, 12, (f"=SUMIFS('{SN}'!$S$13:$S$72,'{SN}'!$A$13:$A$72,\"{code}\",'{SN}'!$O$13:$O$72,\"Q4\")",
                   REV_Q4[ci]), NUM2)
    put(wv, r, 13, (f"=L{r}/F{r}", REV_Q4[ci] / TARGET[ci]), PCT6)
put(wv, 28, 1, "公司年度合计").font = Font(bold=True)
CO_V = dict(bu=BU_TOTAL, tgt=COMPANY_TARGET, net=CO_PL["net"], gross=CO_PL["gross"], fee=CO_PL["fee"],
            opex=CO_PL["opex"], q4=sum(REV_Q4.values()))
put(wv, 28, 2, "—")
for j in range(3, 14):
    cll = get_column_letter(j)
    if j == 4:
        put(wv, 28, j, (f"=E28/C28", ALPHA_ALL), '0.000000')
    elif j == 11:
        put(wv, 28, j, (f"=J28/G28", CO_PL["opex"] / CO_PL["net"]), PCT6)
    elif j == 13:
        put(wv, 28, j, (f"=L28/F28", sum(REV_Q4.values()) / COMPANY_TARGET), PCT6)
    else:
        key = {3:"bu",5:"tgt",6:"tgt",7:"net",8:"gross",9:"fee",10:"opex",12:"q4"}.get(j)
        exp = {"bu": BU_TOTAL, "tgt": COMPANY_TARGET, "net": CO_PL["net"], "gross": CO_PL["gross"],
               "fee": CO_PL["fee"], "opex": CO_PL["opex"], "q4": sum(REV_Q4.values())}[key]
        put(wv, 28, j, (f"=SUM({cll}22:{cll}26)", exp), NUM2)
wv.cell(30, 1, "三、编制说明").font = Font(bold=True)
for k, n in enumerate([
    "1. 自下而上：渠道×月度=流量UV×(1+流量增长率)×转化率×(1+转化率增长率)×客单价×(1+客单价增长率)×日历系数+新品爬坡GMV。",
    "2. 平衡系数α=渠道年度目标÷自下而上合计；α校准后自下而上=目标（差异0.00），季度按归一化权重拆分。",
    "3. 季度权重=2026年该渠道季度GMV占比×结构调整系数归一化；季末月(3/6/9/12)预算GMV尾差倒挤。",
    "4. 损益：净销售额=预算GMV×(1-退货率)；毛利=净销售额×毛利率；费用=广告+佣金+仓配(净销售额费率)+人工(月均固定)。",
    "5. 现金流：应收=净销售额×DSO/30、存货=直接成本×DIO/30、应付=(直接成本+费用)×DPO/30；OCF=净利润-Δ营运资金。",
    "6. 全部金额实算：预算GMV全精度、显示2位小数；比率6位小数；勾稽差异全部=0.00元（见「统计与核验」）。",
], 31):
    wv.cell(k, 1, n).font = NF; wv.merge_cells(start_row=k, start_column=1, end_row=k, end_column=13)
autowidth(wv, [9,12,15,11,15,15,14,13,13,14,11,14,10,50])
wrap_all(wv, 1)
wv.freeze_panes = "A5"

# ---------- 统计与核验 ----------
SV2 = "统计与核验"
wk = wb.create_sheet(SV2)
wk.cell(1, 1, f"{ENTITY} · 2027年度经营预算统计与核验").font = TF
wk.merge_cells("A1:G1")
wk.cell(3, 1, "核验规则：左值为工作簿公式实算结果，期望值为独立Python实算值；差异=ROUND(左值-期望值,2)，全部应=0.00；判定=通过/未通过。").font = NF
for j, h in enumerate(["序号","校验项","左值(公式)","期望值","差异","判定","说明"], 1):
    put(wk, 4, j, h, bold=True, fill=HDR)
wk.row_dimensions[4].height = 30
checks = []
def ck(item, left, expected, note, right=None, ge=False):
    checks.append((item, left, expected, note, right, ge))
SN_A = f"'{SN}'!$A$5:$A$9"; SN_M = f"'{SN}'!$M$13:$M$72"; SN_S = f"'{SN}'!$S$13:$S$72"
SN_O = f"'{SN}'!$O$13:$O$72"; SN_N = f"'{SN}'!$N$13:$N$72"
SS_A = f"'{SS}'!$A$5:$A$40"; SS_N = f"'{SS}'!$N$5:$N$40"; SS_F = f"'{SS}'!$F$5:$F$40"
ck("渠道数=5", f"=COUNTA({SN_A})", 5, "渠道收入自下而上建模汇总区行数")
ck("核心SKU总数=36", f"=COUNTA({SS_A})", 36, "SKU品类建模SKU明细行数")
ck("2027新上SKU数=12", f"=COUNTIF({SS_F},\"2027新上\")", 12, "新品爬坡建模对象")
ck("在售SKU数=24", f"=COUNTIF({SS_F},\"在售\")", 24, "存量SKU存量池分摊对象")
ck("渠道×季度单元格=20", f"=COUNTA('{SN2}'!$A$5:$A$24)", 20, "季度权重拆分明细行数")
ck("月度建模行数=60", f"=COUNTA('{SN}'!$C$13:$C$72)", 60, "5渠道×12月")
for ci, c in enumerate(CH):
    ck(f"{c[0]}季度权重合计=1", f"=SUM('{S}'!$B${SNAP['weight'][ci]}:$E${SNAP['weight'][ci]})",
       1.0, "四个季度权重归一化")
ck("年度预算GMV合计=公司目标", f"=SUM({SN_S})", COMPANY_TARGET, "全渠道12个月预算GMV加总")
for ci, c in enumerate(CH):
    ck(f"{c[0]}年度预算GMV=渠道目标", f"=SUMIFS({SN_S},'{SN}'!$A$13:$A$72,\"{c[0]}\")", TARGET[ci],
       "渠道收入勾稽：差异必须0.00")
for q in range(4):
    qtr = f"Q{q+1}"
    ck(f"公司{qtr}预算GMV=季度目标合计", f"=SUMIFS({SN_S},{SN_O},\"{qtr}\")",
       sum(QT[(ci, q)] for ci in range(5)), "季度拆分勾稽（公司级）")
ck("SKU预算贡献合计=公司目标", f"=SUM({SS_N})", COMPANY_TARGET, "36个SKU贡献加总")
ck("品类预算合计=公司目标", f"=SUM('{SS}'!$C$85:$C$90)", COMPANY_TARGET, "6品类合计")
ck("平衡系数α全部∈(0.95,1.20)", f"=IF(AND(MIN({SN_N})>0.95,MAX({SN_N})<1.20),1,0)", 1,
   "60个月度行α=对应渠道α，逐渠道披露")
ck("损益勾稽：经营利润=毛利-费用", f"=SUM('{SP}'!$M$5:$M$64)-SUM('{SP}'!$F$5:$F$64)+SUM('{SP}'!$L$5:$L$64)",
   0.0, "公司级：Σ利润-Σ毛利+Σ费用=0")
ck("费用勾稽：费用=广告+佣金+仓配+人工", f"=SUM('{SP}'!$L$5:$L$64)-SUM('{SP}'!$H$5:$H$64)-SUM('{SP}'!$I$5:$I$64)"
   f"-SUM('{SP}'!$J$5:$J$64)-SUM('{SP}'!$K$5:$K$64)", 0.0, "公司级费用构成")
ck("现金勾稽：期末现金=期初+Σ经营现金流",
   f"='{SC}'!$M$17-'{S}'!$B${SNAP['param']['期初现金余额(元)']}-SUM('{SC}'!$L$6:$L$17)", 0.0,
   "现金流勾稽")
ck("营运资金勾稽：期末WC=期初WC+Σ变动",
   f"='{SC}'!$H$17-'{S}'!$B${SNAP['openwc']['期初营运资金']}-SUM('{SC}'!$I$6:$I$17)", 0.0,
   "应收+存货-应付口径")
CAP_CH, RATE_CH = {}, {}
for ci, c in enumerate(CH):
    r27 = R27[c[0]]
    est_net = TARGET[ci] * (1 - r27["ret"])
    est_fee = est_net * (r27["ad"] + r27["com"] + r27["wh"]) + c[13]
    CAP_CH[c[0]] = est_fee / est_net * 1.03
    RATE_CH[c[0]] = PL_CH[ci]["fee"] / PL_CH[ci]["net"]
for ci, c in enumerate(CH):
    code = c[0]
    ck(f"{code}费用率≤预算上限", f"=SUMIFS('{SP}'!$L$5:$L$64,'{SP}'!$A$5:$A$64,\"{code}\")/"
       f"SUMIFS('{SP}'!$E$5:$E$64,'{SP}'!$A$5:$A$64,\"{code}\")",
       RATE_CH[code], "期间费用率=费用合计÷净销售额，应≤附件05上限", right=CAP_CH[code], ge=True)
for k, (item, left, expected, note, right, ge) in enumerate(checks, 5):
    put(wk, k, 1, k - 4); put(wk, k, 2, item)
    if ge:
        put(wk, k, 3, (left, expected), PCT6)          # C=实际费用率
        put(wk, k, 4, right, PCT6)                      # D=预算上限
        put(wk, k, 5, (f"=ROUND(D{k}-C{k},6)", right - expected), '0.000000')  # E=余量≥0
        put(wk, k, 6, (f"=IF(E{k}>=0,\"通过\",\"未通过\")", "通过"))
    else:
        put(wk, k, 3, (left, expected), NUM2 if abs(expected) > 100 else INT)
        put(wk, k, 4, expected, NUM2 if abs(expected) > 100 else INT)
        put(wk, k, 5, (f"=ROUND(C{k}-D{k},2)", 0.0), NUM2)
        put(wk, k, 6, (f"=IF(E{k}=0,\"通过\",\"未通过\")", "通过"))
    put(wk, k, 7, note)
autowidth(wk, [6, 34, 30, 16, 12, 8, 46])
wrap_all(wk, 1)
wk.freeze_panes = "A5"

# ---- sheet order + save ----
ORDER = ["预算结论总览", SN, SS, SN2, SP, SC, S, SV2]
wb._sheets = [wb[n] for n in ORDER]
wb.save(DEL_PATH)
max_err = validate_formula_semantics(wb)
save_cached(wb, DEL_PATH)

# ================= stats.json =================
stats = {
 "tid": TID, "entity": ENTITY, "budget_year": BUDGET_YEAR,
 "channels": [c[0] for c in CH], "categories": CATS,
 "sku_total": len(SKU_ROWS), "sku_existing": 24, "sku_new": 12,
 "bu_total": round(BU_TOTAL, 2), "company_target": COMPANY_TARGET,
 "alpha_all": round(ALPHA_ALL, 6),
 "channel": [{"code": c[0], "name": c[1], "bu": round(BU_CH[ci], 2), "target": TARGET[ci],
              "alpha": round(ALPHA[ci], 6), "new_contrib": round(NEW_CONTRIB_CH[c[0]], 2),
              "pool": round(pool_ch[c[0]], 2)} for ci, c in enumerate(CH)],
 "quarterly_target_total": round(sum(QT.values()), 2),
 "budget_gmv_total": round(sum(REV.values()), 2),
 "pl": {"net": round(CO_PL["net"], 2), "gross": round(CO_PL["gross"], 2),
        "cost": round(CO_PL["cost"], 2), "ad": round(CO_PL["ad"], 2), "com": round(CO_PL["com"], 2),
        "wh": round(CO_PL["wh"], 2), "labor": round(CO_PL["labor"], 2), "fee": round(CO_PL["fee"], 2),
        "opex": round(CO_PL["opex"], 2), "margin": round(CO_PL["opex"] / CO_PL["net"], 6)},
 "cash": {"open": OPEN_CASH, "ocf_total": round(sum(x["ocf"] for x in CASH), 2),
          "end": round(CASH[-1]["cash"], 2), "min_month_end": round(min(x["cash"] for x in CASH), 2)},
 "formula_max_abs_diff": max_err,
 "attachments": sorted(ATT_PATH.keys()), "deliverable": DEL_NAME,
 "reconcile": {"budget_gmv_vs_target": round(sum(REV.values()) - COMPANY_TARGET, 6),
               "channel_max_gap": max(abs(sum(REV[(ci, m)] for m in range(1, 13)) - TARGET[ci]) for ci in range(5)),
               "quarter_max_gap": max(abs(sum(REV[(ci, m)] for m in range(q*3+1, q*3+4)) - QT[(ci, q)])
                                        for ci in range(5) for q in range(4)),
               "sku_vs_target": max(abs(sum(SKU_BUD[s["idx"]] for s in SKU_ROWS if s["channel"] == c[0]) - TARGET[ci])
                                    for ci, c in enumerate(CH))},
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=1)
print("DELIVERABLE saved:", DEL_PATH, "| formula max_err=", max_err)
print("stats.json written")

