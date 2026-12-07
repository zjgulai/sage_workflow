# -*- coding: utf-8 -*-
"""题 7705056830003007267 · 经营损益分析工作流/拆分商品经营损益
场景：2025年1-10月累计（YTD）商品经营损益拆解 + 月度趋势。
生成 attachments(5份xlsx) + tmp/derived.json（含月度趋势）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave90_common as w
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056830003007267"
OUT = f"{BASE}/attachments"; TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True)

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
TOT_FILL = PatternFill("solid", fgColor="FFF2CC")

MONTHS = [f"2025-{m:02d}" for m in range(1, 11)]
N = len(MONTHS)

# ---------- 1-10月 Amazon US 锚定销量（含季节性） ----------
US_QTY = {
    "BB-1000":  (78,80,88,92,98,105,95,100,85,92),
    "BB-1100":  (32,33,36,37,40,43,38,40,34,40),
    "CS-200":   (100,102,108,112,120,128,115,125,108,118),
    "MB-300":   (110,112,118,122,130,138,128,138,120,132),
    "HT-01":    (85,88,92,95,100,105,98,104,92,100),
    "NB-DB01":  (2100,2150,2250,2300,2400,2550,2400,2550,2300,2450),
    "NB-DB02":  (1400,1420,1480,1500,1560,1620,1550,1620,1480,1580),
    "NB-Pull":  (1100,1120,1180,1200,1240,1320,1250,1320,1180,1280),
    "FW-80":    (950,970,1000,1020,1060,1150,1080,1150,1020,1100),
    "BF-150":   (1700,1720,1780,1820,1880,1980,1900,1980,1820,1950),
    "BF-250":   (1250,1260,1300,1320,1380,1440,1380,1440,1300,1420),
    "FM-02":    (190,195,210,225,250,235,215,235,265,275),
    "SC-250":   (600,610,630,640,655,690,640,690,650,660),
    "PT-03":    (140,142,148,152,156,168,158,168,148,160),
    "BS-4P":    (430,435,450,460,475,500,470,500,455,480),
    "CM-90":    (140,142,148,152,156,168,158,168,148,160),
    "MP-60":    (780,790,820,840,860,890,860,890,820,880),
    "NP-01":    (70,72,75,78,82,84,78,84,72,80),
    "SW-01":    (120,110,100,95,90,335,270,335,150,90),
    "BS-300":   (700,710,740,760,790,820,780,820,740,800),
    "CM-50":    (600,610,630,640,660,700,660,700,630,680),
    "TK-100":   (330,335,345,355,370,385,350,385,360,380),
    "SW-60":    (240,245,255,260,265,280,265,280,255,270),
    "TP-02":    (170,172,178,182,188,200,185,200,178,190),
    "BB-Rain":  (60,70,140,180,150,155,185,155,125,40),
    "CM-Winter":(40,60,90,110,140,118,58,118,255,320),
    "TK-Xmas":  (15,20,35,55,80,78,30,78,215,300),
}

# ---------- 广告费基数（站点×类目，9月水平为基准月） ----------
AD_BASE = {
 "Amazon US": {"消耗品":5200,"喂养":3400,"家居":1950,"洗护":1600,"玩具":1400,"出行":1100,"健康":450,"配件":360,"服饰":380},
 "Amazon DE": {"消耗品":2000,"喂养":1320,"家居":780,"洗护":680,"玩具":540,"出行":440,"健康":180,"配件":140,"服饰":190},
 "Amazon UK": {"消耗品":1420,"喂养":920,"家居":570,"洗护":510,"玩具":400,"出行":330,"健康":130,"配件":100,"服饰":140},
 "TikTok Shop US": {"消耗品":2000,"喂养":1350,"家居":850,"洗护":700,"玩具":4100,"健康":350,"配件":110,"服饰":2900},
 "MercadoLibre MX": {"消耗品":1450,"喂养":820,"家居":450,"洗护":360,"玩具":260,"健康":85,"服饰":160},
 "Shopify US": {"消耗品":1080,"喂养":720,"家居":450,"洗护":360,"玩具":280,"健康":100,"出行":400,"配件":55,"服饰":240},
}
# 月度系数（618/双11大促、季节品类）
MONTH_F = [0.88, 0.82, 0.95, 1.00, 1.18, 1.32, 1.02, 1.06, 1.00, 1.35]  # Jan..Oct
# 类目附加系数 {cat: {month_idx: factor}}
CAT_F = {
    "服饰": {0:0.45,1:0.45,2:0.55,3:0.60,4:0.75,5:0.85,6:0.70,7:0.80,8:1.00,9:1.45},
    "玩具": {4:1.30,5:1.55,8:1.10,9:1.30},
    "消耗品": {5:1.15,6:1.10,7:1.10},
    "家居": {8:1.05,9:1.15},
}
AD = {}
for site, cats in AD_BASE.items():
    AD[site] = {}
    for cat, base in cats.items():
        cf = CAT_F.get(cat, {})
        AD[site][cat] = [round(base * MONTH_F[i] * cf.get(i, 1.0)) for i in range(N)]

# ---------- 1-10月 汇率（1外币=USD） ----------
FX = {
    "USD": {"avg": [1.0]*N, "set": [1.0]*N},
    "EUR": {"avg": [1.095,1.098,1.092,1.088,1.085,1.082,1.080,1.079,1.081,1.078],
            "set": [1.091,1.094,1.088,1.084,1.081,1.077,1.076,1.074,1.076,1.073]},
    "GBP": {"avg": [1.322,1.325,1.318,1.312,1.308,1.305,1.302,1.300,1.301,1.298],
            "set": [1.318,1.321,1.313,1.308,1.304,1.300,1.297,1.295,1.296,1.292]},
    "MXN": {"avg": [0.0588,0.0590,0.0585,0.0580,0.0576,0.0572,0.0569,0.0567,0.0568,0.0565],
            "set": [0.0584,0.0586,0.0580,0.0575,0.0570,0.0566,0.0563,0.0560,0.0562,0.0557]},
}
OVERHEAD = {"2025-01":65000,"2025-02":62000,"2025-03":68000,"2025-04":70000,"2025-05":72000,
            "2025-06":74000,"2025-07":70000,"2025-08":70000,"2025-09":72000,"2025-10":78000}

print("running YTD pooled engine (10 months)...")
D = w.run_engine(MONTHS, US_QTY, AD, FX, OVERHEAD)

# ---------- 月度趋势：每月独立跑引擎（公司层面） ----------
print("running 10 monthly engines for trend...")
monthly = []
for i, m in enumerate(MONTHS):
    q1 = {k: (v[i],) for k, v in US_QTY.items()}
    ad1 = {s: {c: [vals[i]] for c, vals in cats.items()} for s, cats in AD.items()}
    fx1 = {c: {"avg": [f["avg"][i]], "set": [f["set"][i]]} for c, f in FX.items()}
    oh1 = {m: OVERHEAD[m]}
    dm = w.run_engine([m], q1, ad1, fx1, oh1)
    monthly.append({"month": m, "net": dm["total_net_revenue"], "profit": dm["total_profit"],
                    "op_rate": dm["total_profit"]/dm["total_net_revenue"],
                    "ad": sum(t["ad"] for t in dm["site_totals"].values()),
                    "fx": dm["fx_total"], "overhead": dm["total_overhead"],
                    "cat_totals": dm["cat_totals"], "site_totals": dm["site_totals"],
                    "sku_totals": dm["sku_totals"]})

print(f"YTD: cells={len(D['cells'])} sales_rows={len(D['sales_rows'])} net={D['total_net_revenue']:,.0f} profit={D['total_profit']:,.0f} op%={D['total_profit']/D['total_net_revenue']*100:.2f}")
print("monthly trend:")
for mm in monthly:
    print(f"  {mm['month']} net={mm['net']:>10,.0f} profit={mm['profit']:>9,.0f} op%={mm['op_rate']*100:5.2f} ad={mm['ad']:>8,.0f} fx={mm['fx']:>7,.0f}")
print("分品类利润:", [(c, round(t['profit'])) for c, t in sorted(D['cat_totals'].items(), key=lambda x:-x[1]['profit'])])
print("分站点利润:", [(s, round(t['profit'])) for s, t in sorted(D['site_totals'].items(), key=lambda x:-x[1]['profit'])])
neg = [(k, t) for k, t in D['sku_totals'].items() if t['profit'] < 0]
print(f"YTD亏损SKU数={len(neg)}:", [(k, round(t['profit'])) for k, t in sorted(neg, key=lambda x:x[1]['profit'])])

# ============ 附件01 1-10月分站点×SKU×月销售明细 ============
wb = Workbook(); ws = wb.active; ws.title = "销售明细"
ws.append(["棉朵BloomBaby · 2025年1-10月商品经营损益项目 · 附件01 分站点×SKU×月度销售明细（2025-01~10）"])
ws.append(["站点", "币种", "SKU编码", "商品名称", "一级类目", "月份", "销量(件)", "销售单价(原币)",
           "销售额(原币)", "退款件数(件)", "退款金额(原币)", "备注"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
notes = {("BB-1100","Amazon US"):"大件高退货观察SKU", ("CM-Winter","Shopify US"):"秋冬上新尺码退货偏高",
         ("TK-Xmas","TikTok Shop US"):"圣诞备货爬坡放量", ("CM-90","MercadoLibre MX"):"床垫大件跨境尾程高",
         ("SW-01","Amazon US"):"防惊跳睡袋夏季(6-8月)峰值", ("BB-Rain","Amazon US"):"雨具4-8月雨季、10月停销"}
for r in D["sales_rows"]:
    ws.append([r["site"], r["ccy"], r["sku"], r["name"], r["cat"], r["month"], r["qty"],
               r["price_local"], r["gross_local"], r["refund_qty"], r["refund_local"],
               notes.get((r["sku"], r["site"]), "")])
ws.append([])
ws.append(["口径说明",
 "1) 金额单位：销售额/退款金额为站点当地币种（币种列）；USD折算须用附件05当月平均汇率。",
 "2) 销售单价为各月实际成交均价（分站点定价+月度活动价结果），与SKU主数据建议零售价的差异属正常定价策略；未特殊标注的SKU按建议零售价成交。",
 "3) 退款件数=round(销量×该SKU站点退款率)，退款金额=退款件数×销售单价；退款率=站点基准率+SKU微调（参数已固化，退款列可直接使用）。",
 "4) 该表为毛销售口径，平台费/履约费/广告费等不在本表，见附件02/03/04。"])
wb.save(f"{OUT}/附件01_1-10月分站点SKU月度销售明细.xlsx")

# ============ 附件02 SKU成本与站点费用参数 ============
wb = Workbook(); ws = wb.active; ws.title = "费用参数"
ws.append(["棉朵BloomBaby · 2025年1-10月商品经营损益项目 · 附件02 SKU成本与站点费用参数（在售组合×27SKU）"])
ws.append(["站点", "SKU编码", "商品名称", "一级类目", "生命周期", "采购成本USD/件", "头程USD/件",
           "尾程履约费USD/件", "平台费率", "退货逆向物流USD/件", "1-10月月均在库件数", "单位月仓储费USD/件",
           "1-10月仓储费USD", "关税率(采购成本)"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for p in D["param_rows"]:
    ws.append([p["site"], p["sku"], p["name"], p["cat"], p["life"], p["cost"], p["head"],
               p["tail"], p["fee_rate"], p["ret_fee"], p["avg_inv"], p["srate"],
               p["q_storage"], p["duty_rate"]])
ws.append([])
ws.append(["口径说明",
 "1) 尾程履约费：Amazon系=FBA履约费；TikTok/Shopify=3PL履约费；MercadoLibre=墨西哥海外仓末端配送费，按件计。",
 "2) 平台费率=佣金+支付综合费率，对净收入(销售额-退款)计提；Amazon各站15%、TikTok 8%、MercadoLibre 14%、Shopify 3%。",
 "3) 1-10月仓储费=月均在库件数×单位月仓储费×10个月；月均在库=该站点1-10月月均销量×库存覆盖月数（覆盖月数按SKU周转分档）。",
 "4) 关税=净销量×采购成本×品类关税率，对所有站点统一适用（简化口径，不区分目的国税则差异）。",
 "5) 采购成本/头程与_shared SKU总表一致；头程为到主要履约仓的国际干线+目的国清关入仓成本。"])
wb.save(f"{OUT}/附件02_SKU成本与站点费用参数.xlsx")

# ============ 附件03 口径规则 ============
wb = Workbook(); ws = wb.active; ws.title = "口径规则"
ws.append(["棉朵BloomBaby · 2025年1-10月商品经营损益项目 · 附件03 费用分摊与损益口径规则（PL-01~PL-10）"])
ws.append(["规则编号", "规则名称", "口径内容"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
rules = [
 ("PL-01","核算周期与币种","核算周期=2025-01-01至2025-10-31（1-10月累计/YTD）。损益报表币种=USD；非美元站点销售额按附件05当月平均汇率折算。"),
 ("PL-02","净收入","净收入USD=（销售额原币-退款金额原币）×当月平均汇率，按月计算后加总。平台费、履约费均不从销售额中预先扣除。"),
 ("PL-03","商品成本","采购成本=净销量×采购成本USD/件；净销量=销量-退款件数。关税=采购成本×品类关税率（附件02）。头程物流=净销量×头程USD/件。"),
 ("PL-04","履约与逆向","尾程履约费=净销量×尾程履约费USD/件（附件02）；退货逆向物流费=退款件数×退货逆向物流USD/件（附件02）。"),
 ("PL-05","平台费","平台费=净收入USD×平台费率（附件02），含佣金与支付处理费，不再单列。"),
 ("PL-06","广告费分摊","广告费按「站点×月×一级类目」发生额池（附件04）分摊至SKU：SKU分摊额=Σ月（池额×该SKU当月该站点销售额USD÷同池SKU销售额USD合计）。无该类目广告的SKU分摊为0。"),
 ("PL-07","公共费用分摊","公共费用1-10月合计=附件04各月发生额合计（701,000USD），按各SKU×站点单元格净收入占全公司净收入比例分摊。"),
 ("PL-08","仓储费","仓储费直接采用附件02「1-10月仓储费USD」列，为SKU×站点周期总额，不再按销量二次折算。"),
 ("PL-09","汇兑损益","汇兑损益=Σ月（（销售额原币-退款金额原币）×（结算汇率-平均汇率）），按SKU×站点×月计算。USD站点恒为0。结算汇率见附件05。"),
 ("PL-10","经营利润","经营利润=净收入-采购成本-关税-头程-尾程-退货逆向-平台费-广告费分摊-仓储费-公共费用分摊+汇兑损益。毛利（商品）=净收入-采购成本-关税；毛利率=毛利÷净收入；经营利润率=经营利润÷净收入。"),
]
for r in rules: ws.append(list(r))
ws.append([])
ws.append(["指标口径",
 "贡献度=该对象经营利润÷全公司经营利润总额；费用率=（平台费+广告+仓储+公共费用+物流各项）÷净收入；ROAS=净收入÷广告费分摊额（分摊口径，仅作结构比较）；月度趋势=各月单独按本规则核算。"])
wb.save(f"{OUT}/附件03_费用分摊与损益口径规则.xlsx")

# ============ 附件04 品类站点映射+广告费+公共费用 ============
wb = Workbook()
ws = wb.active; ws.title = "品类站点映射"
ws.append(["棉朵BloomBaby · 2025年1-10月商品经营损益项目 · 附件04 品类×站点经营映射"])
ws.append(["一级类目", "在售站点", "在售SKU数", "备注"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for c1 in ["出行", "消耗品", "喂养", "家居", "洗护", "玩具", "健康", "配件", "服饰"]:
    sites_live = [s for s in w.SITE_ORDER_BASE if w.CAT_SITES[c1].get(s, 0) > 0]
    n = sum(1 for sku in w.SKU_ORDER if w.SKU_MAP[sku][2] == c1)
    note = {"出行": "大件仅走Amazon与Shopify，TikTok/Mercado因尾程成本不售",
            "配件": "BB-Rain雨罩4-8月雨季、10月停销",
            "服饰": "CM-Winter秋冬装9-10月放量",
            "玩具": "TK-Xmas圣诞积木9-10月备货爬坡"}.get(c1, "")
    ws.append([c1, "、".join(sites_live), n, note])
ws.append([])
ws.append(["口径说明", "在售站点以本表为准；SKU×站点实际销量见附件01，费用参数见附件02。"])

ws2 = wb.create_sheet("广告费发生额")
ws2.append(["棉朵BloomBaby · 2025年1-10月商品经营损益项目 · 附件04 广告费发生额（站点×月×一级类目，USD）"])
ws2.append(["站点", "一级类目"] + MONTHS + ["1-10月合计"])
for c in ws2[2]: c.font = bold; c.fill = hdr_fill
for site in w.SITE_ORDER_BASE:
    for c1, vals in AD[site].items():
        ws2.append([site, c1] + vals + [sum(vals)])
ws2.append([])
ws2.append(["口径说明", "广告费为该站点当月该类目全部广告活动消耗合计（Amazon=SP/SB/SD，TikTok=GMV Max+达人投流，Shopify=Google/Meta）；5-6月618、10月双11预热投放上调；分摊规则见附件03 PL-06。"])

ws3 = wb.create_sheet("公共费用发生额")
ws3.append(["棉朵BloomBaby · 2025年1-10月商品经营损益项目 · 附件04 公共费用发生额（USD）"])
ws3.append(["月份", "公共费用USD", "构成"])
for c in ws3[2]: c.font = bold; c.fill = hdr_fill
comp = "杭州总部运营+品牌营销(非投放)+海外运营+供应链关务"
for m in MONTHS:
    ws3.append([m, OVERHEAD[m], comp])
ws3.append(["1-10月合计", sum(OVERHEAD.values()), "分摊规则见附件03 PL-07"])
wb.save(f"{OUT}/附件04_品类站点映射与费用发生额.xlsx")

# ============ 附件05 汇率 ============
wb = Workbook(); ws = wb.active; ws.title = "汇率参数"
ws.append(["棉朵BloomBaby · 2025年1-10月商品经营损益项目 · 附件05 汇率与结算参数（1单位外币=USD）"])
ws.append(["币种"] + [f"{m}平均" for m in MONTHS] + [f"{m}结算" for m in MONTHS])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for ccy in ["USD", "EUR", "GBP", "MXN"]:
    ws.append([ccy] + FX[ccy]["avg"] + FX[ccy]["set"])
ws.append([])
ws.append(["口径说明",
 "1) 平均汇率用于将当月销售额/退款折算为USD计入净收入（PL-02）；结算汇率为平台回款结算日实际折算汇率。",
 "2) 汇兑损益=净销售额原币×（结算汇率-平均汇率）按月计提（PL-09）；2025年美元指数逐季走强，EUR/GBP/MXN平均汇率逐季下行且结算汇率普遍低于月均，累计形成净汇兑损失。",
 "3) USD站点两列均为1.0；当地零售价定价基准见附件01单价列（按各月初汇率折算）。"])
wb.save(f"{OUT}/附件05_汇率与结算参数.xlsx")

# ============ derived.json ============
derived = {
    "D": {"cells": {f"{s}|{k}": c for (s, k), c in D["cells"].items()},
          "cat_totals": D["cat_totals"], "site_totals": D["site_totals"], "sku_totals": D["sku_totals"],
          "total_net_revenue": D["total_net_revenue"], "total_overhead": D["total_overhead"],
          "fx_total": D["fx_total"], "total_profit": D["total_profit"],
          "sales_rows_count": len(D["sales_rows"]), "cell_count": len(D["cells"])},
    "monthly": [{k: v for k, v in mm.items() if k not in ("cat_totals","site_totals","sku_totals")}
                for mm in monthly],
    "monthly_cat": [{"month": mm["month"], "cat_totals": mm["cat_totals"]} for mm in monthly],
    "monthly_site": [{"month": mm["month"], "site_totals": mm["site_totals"]} for mm in monthly],
    "monthly_sku": [{"month": mm["month"], "sku_totals": mm["sku_totals"]} for mm in monthly],
}
json.dump(derived, open(f"{TMP}/derived.json", "w"), ensure_ascii=False, indent=1, default=str)
print("saved derived.json")
# 季度汇总（公司层面，来自月度独立核算）
for qname, idxs in [("Q1",[0,1,2]),("Q2",[3,4,5]),("Q3",[6,7,8]),("10月",[9])]:
    sn = sum(monthly[i]["net"] for i in idxs); sp = sum(monthly[i]["profit"] for i in idxs)
    print(f"{qname}: net={sn:,.0f} profit={sp:,.0f} op%={sp/sn*100:.2f}")
