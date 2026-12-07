# -*- coding: utf-8 -*-
"""题 7705056376456564543 · 经营损益分析工作流/拆分商品经营损益
场景：2025年10月（国庆黄金周+双11预热）单月商品经营损益拆解，对比9月。
生成 attachments(6份xlsx) + deliverables + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave90_common as w
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056376456564543"
OUT = f"{BASE}/attachments"; DEL = f"{BASE}/deliverables"; TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
TOT_FILL = PatternFill("solid", fgColor="FFF2CC"); NEG = Font(color="C00000")

MONTHS = ["2025-10"]

# ---------- 10月 Amazon US 锚定销量（国庆+双11预热） ----------
US_QTY_OCT = {
    "BB-1000": 92, "BB-1100": 40, "CS-200": 118, "MB-300": 132, "HT-01": 100,
    "NB-DB01": 2450, "NB-DB02": 1580, "NB-Pull": 1280, "FW-80": 1100,
    "BF-150": 1950, "BF-250": 1420, "FM-02": 275, "SC-250": 660, "PT-03": 160,
    "BS-4P": 480, "CM-90": 160, "MP-60": 880, "NP-01": 80, "SW-01": 90,
    "BS-300": 800, "CM-50": 680,
    "TK-100": 380, "SW-60": 270, "TP-02": 190,
    "BB-Rain": 40, "CM-Winter": 320, "TK-Xmas": 300,
}
US_QTY = {k: (v,) for k, v in US_QTY_OCT.items()}

# ---------- 10月 广告费发生额（站点×一级类目，双11预热加大投放） ----------
AD_OCT = {
 "Amazon US": {"消耗品": [6800], "喂养": [4600], "家居": [2700], "洗护": [2100],
               "玩具": [1900], "出行": [1500], "健康": [600], "配件": [480], "服饰": [520]},
 "Amazon DE": {"消耗品": [2700], "喂养": [1800], "家居": [1050], "洗护": [920],
               "玩具": [730], "出行": [600], "健康": [240], "配件": [190], "服饰": [260]},
 "Amazon UK": {"消耗品": [1900], "喂养": [1250], "家居": [770], "洗护": [690],
               "玩具": [540], "出行": [450], "健康": [170], "配件": [140], "服饰": [190]},
 "TikTok Shop US": {"消耗品": [2700], "喂养": [1800], "家居": [1150], "洗护": [950],
                    "玩具": [5500], "健康": [470], "配件": [150], "服饰": [3800]},
 "MercadoLibre MX": {"消耗品": [1950], "喂养": [1100], "家居": [600], "洗护": [480],
                      "玩具": [350], "健康": [115], "服饰": [215]},
 "Shopify US": {"消耗品": [1450], "喂养": [960], "家居": [600], "洗护": [480],
                "玩具": [370], "健康": [135], "出行": [530], "配件": [75], "服饰": [320]},
}
AD = {s: {c: v for c, v in cats.items()} for s, cats in AD_OCT.items()}

# ---------- 10月 汇率（1外币=USD；avg=月均折算，set=结算日） ----------
FX_OCT = {
    "USD": {"avg": [1.0], "set": [1.0]},
    "EUR": {"avg": [1.0780], "set": [1.0730]},
    "GBP": {"avg": [1.2980], "set": [1.2920]},
    "MXN": {"avg": [0.0565], "set": [0.0557]},
}
OVERHEAD_OCT = {"2025-10": 78000}

# ---------- 9月对比期参数（附件05用） ----------
MONTHS_SEP = ["2025-09"]
US_QTY_SEP = {
    "BB-1000": 85, "BB-1100": 34, "CS-200": 108, "MB-300": 120, "HT-01": 92,
    "NB-DB01": 2300, "NB-DB02": 1480, "NB-Pull": 1180, "FW-80": 1020,
    "BF-150": 1820, "BF-250": 1300, "FM-02": 265, "SC-250": 650, "PT-03": 148,
    "BS-4P": 455, "CM-90": 148, "MP-60": 820, "NP-01": 72, "SW-01": 150,
    "BS-300": 740, "CM-50": 630,
    "TK-100": 360, "SW-60": 255, "TP-02": 178,
    "BB-Rain": 125, "CM-Winter": 255, "TK-Xmas": 215,
}
US_QTY_SEP_D = {k: (v,) for k, v in US_QTY_SEP.items()}
AD_SEP = {
 "Amazon US": {"消耗品": [5200], "喂养": [3400], "家居": [1950], "洗护": [1600], "玩具": [1400], "出行": [1100], "健康": [450], "配件": [360], "服饰": [380]},
 "Amazon DE": {"消耗品": [2000], "喂养": [1320], "家居": [780], "洗护": [680], "玩具": [540], "出行": [440], "健康": [180], "配件": [140], "服饰": [190]},
 "Amazon UK": {"消耗品": [1420], "喂养": [920], "家居": [570], "洗护": [510], "玩具": [400], "出行": [330], "健康": [130], "配件": [100], "服饰": [140]},
 "TikTok Shop US": {"消耗品": [2000], "喂养": [1350], "家居": [850], "洗护": [700], "玩具": [4100], "健康": [350], "配件": [110], "服饰": [2900]},
 "MercadoLibre MX": {"消耗品": [1450], "喂养": [820], "家居": [450], "洗护": [360], "玩具": [260], "健康": [85], "服饰": [160]},
 "Shopify US": {"消耗品": [1080], "喂养": [720], "家居": [450], "洗护": [360], "玩具": [280], "健康": [100], "出行": [400], "配件": [55], "服饰": [240]},
}
FX_SEP = {
    "USD": {"avg": [1.0], "set": [1.0]},
    "EUR": {"avg": [1.0810], "set": [1.0760]},
    "GBP": {"avg": [1.3010], "set": [1.2950]},
    "MXN": {"avg": [0.0568], "set": [0.0559]},
}
OVERHEAD_SEP = {"2025-09": 72000}

print("running October engine...")
D = w.run_engine(MONTHS, US_QTY, AD, FX_OCT, OVERHEAD_OCT)
print("running September engine (comparison)...")
D_SEP = w.run_engine(MONTHS_SEP, US_QTY_SEP_D, AD_SEP, FX_SEP, OVERHEAD_SEP)

def fmt(x): return f"{x:,.0f}"
print(f"10月: cells={len(D['cells'])} sales_rows={len(D['sales_rows'])} net={D['total_net_revenue']:,.0f} profit={D['total_profit']:,.0f} op%={D['total_profit']/D['total_net_revenue']*100:.2f}")
print("分品类利润:", [(c, round(t['profit'])) for c, t in sorted(D['cat_totals'].items(), key=lambda x:-x[1]['profit'])])
print("分站点利润:", [(s, round(t['profit'])) for s, t in sorted(D['site_totals'].items(), key=lambda x:-x[1]['profit'])])
neg = [(k, t) for k, t in D['sku_totals'].items() if t['profit'] < 0]
print(f"亏损SKU数={len(neg)}:", [(k, round(t['profit'])) for k, t in sorted(neg, key=lambda x: x[1]['profit'])])

# ============ 附件01 10月分站点×SKU销售明细 ============
wb = Workbook(); ws = wb.active; ws.title = "销售明细"
ws.append(["棉朵BloomBaby · 2025年10月商品经营损益项目 · 附件01 分站点×SKU销售明细（2025-10）"])
ws.append(["站点", "币种", "SKU编码", "商品名称", "一级类目", "月份", "销量(件)", "销售单价(原币)",
           "销售额(原币)", "退款件数(件)", "退款金额(原币)", "备注"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
notes = {("BB-1100","Amazon US"):"大件高退货观察SKU", ("CM-Winter","Shopify US"):"秋冬上新尺码退货偏高",
         ("TK-Xmas","TikTok Shop US"):"圣诞备货爬坡放量", ("CM-90","MercadoLibre MX"):"床垫大件跨境尾程高",
         ("BB-Rain","Amazon US"):"雨具10月基本停销"}
for r in D["sales_rows"]:
    ws.append([r["site"], r["ccy"], r["sku"], r["name"], r["cat"], r["month"], r["qty"],
               r["price_local"], r["gross_local"], r["refund_qty"], r["refund_local"],
               notes.get((r["sku"], r["site"]), "")])
ws.append([])
ws.append(["口径说明",
 "1) 金额单位：销售额/退款金额为站点当地币种（币种列）；USD折算须用附件06当月平均汇率。",
 "2) 销售单价为10月实际成交均价（分站点定价+双11预热活动价结果），与SKU主数据建议零售价的差异属正常定价策略；未特殊标注的SKU按建议零售价成交。",
 "3) 退款件数=round(销量×该SKU站点退款率)，退款金额=退款件数×销售单价；退款率=站点基准率+SKU微调（参数已固化，退款列可直接使用）。",
 "4) 该表为毛销售口径，平台费/履约费/广告费等不在本表，见附件02/03/04。"])
wb.save(f"{OUT}/附件01_10月分站点SKU销售明细.xlsx")

# ============ 附件02 SKU成本与站点费用参数 ============
wb = Workbook(); ws = wb.active; ws.title = "费用参数"
ws.append(["棉朵BloomBaby · 2025年10月商品经营损益项目 · 附件02 SKU成本与站点费用参数（在售组合×27SKU）"])
ws.append(["站点", "SKU编码", "商品名称", "一级类目", "生命周期", "采购成本USD/件", "头程USD/件",
           "尾程履约费USD/件", "平台费率", "退货逆向物流USD/件", "10月月均在库件数", "单位月仓储费USD/件",
           "10月仓储费USD", "关税率(采购成本)"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for p in D["param_rows"]:
    ws.append([p["site"], p["sku"], p["name"], p["cat"], p["life"], p["cost"], p["head"],
               p["tail"], p["fee_rate"], p["ret_fee"], p["avg_inv"], p["srate"],
               p["q_storage"], p["duty_rate"]])
ws.append([])
ws.append(["口径说明",
 "1) 尾程履约费：Amazon系=FBA履约费；TikTok/Shopify=3PL履约费；MercadoLibre=墨西哥海外仓末端配送费，按件计。",
 "2) 平台费率=佣金+支付综合费率，对净收入(销售额-退款)计提；Amazon各站15%、TikTok 8%、MercadoLibre 14%、Shopify 3%。",
 "3) 10月仓储费=月均在库件数×单位月仓储费×1个月；月均在库=该站点10月销量×库存覆盖月数（覆盖月数按SKU周转分档）。",
 "4) 关税=净销量×采购成本×品类关税率，对所有站点统一适用（简化口径，不区分目的国税则差异）。",
 "5) 采购成本/头程与_shared SKU总表一致；头程为到主要履约仓的国际干线+目的国清关入仓成本。"])
wb.save(f"{OUT}/附件02_SKU成本与站点费用参数.xlsx")

# ============ 附件03 口径规则 ============
wb = Workbook(); ws = wb.active; ws.title = "口径规则"
ws.append(["棉朵BloomBaby · 2025年10月商品经营损益项目 · 附件03 费用分摊与损益口径规则（PL-01~PL-10）"])
ws.append(["规则编号", "规则名称", "口径内容"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
rules = [
 ("PL-01","核算周期与币种","核算周期=2025-10-01至2025-10-31（自然月）。损益报表币种=USD；非美元站点销售额按附件06当月平均汇率折算。"),
 ("PL-02","净收入","净收入USD=（销售额原币-退款金额原币）×当月平均汇率，按月计算后加总。平台费、履约费均不从销售额中预先扣除。"),
 ("PL-03","商品成本","采购成本=净销量×采购成本USD/件；净销量=销量-退款件数。关税=采购成本×品类关税率（附件02）。头程物流=净销量×头程USD/件。"),
 ("PL-04","履约与逆向","尾程履约费=净销量×尾程履约费USD/件（附件02）；退货逆向物流费=退款件数×退货逆向物流USD/件（附件02）。"),
 ("PL-05","平台费","平台费=净收入USD×平台费率（附件02），含佣金与支付处理费，不再单列。"),
 ("PL-06","广告费分摊","广告费按「站点×一级类目」发生额池（附件04，10月单月）分摊至SKU：SKU分摊额=池额×该SKU当月该站点销售额USD÷同池SKU销售额USD合计。无该类目广告的SKU分摊为0。"),
 ("PL-07","公共费用分摊","公共费用10月合计=附件04发生额（78,000USD），按各SKU×站点单元格净收入占全公司净收入比例分摊。"),
 ("PL-08","仓储费","仓储费直接采用附件02「10月仓储费USD」列，为SKU×站点当月总额，不再按销量二次折算。"),
 ("PL-09","汇兑损益","汇兑损益=（销售额原币-退款金额原币）×（结算汇率-平均汇率），按SKU×站点计算。USD站点恒为0。结算汇率见附件06。"),
 ("PL-10","经营利润","经营利润=净收入-采购成本-关税-头程-尾程-退货逆向-平台费-广告费分摊-仓储费-公共费用分摊+汇兑损益。毛利（商品）=净收入-采购成本-关税；毛利率=毛利÷净收入；经营利润率=经营利润÷净收入。"),
]
for r in rules: ws.append(list(r))
ws.append([])
ws.append(["指标口径",
 "贡献度=该对象经营利润÷全公司经营利润总额；费用率=（平台费+广告+仓储+公共费用+物流各项）÷净收入；ROAS=净收入÷广告费分摊额（分摊口径，仅作结构比较）；环比=10月相对9月（附件05）同口径指标。"])
wb.save(f"{OUT}/附件03_费用分摊与损益口径规则.xlsx")

# ============ 附件04 品类站点映射+广告费+公共费用 ============
wb = Workbook()
ws = wb.active; ws.title = "品类站点映射"
ws.append(["棉朵BloomBaby · 2025年10月商品经营损益项目 · 附件04 品类×站点经营映射"])
ws.append(["一级类目", "在售站点", "10月在售SKU数", "备注"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for c1 in ["出行", "消耗品", "喂养", "家居", "洗护", "玩具", "健康", "配件", "服饰"]:
    sites_live = [s for s in w.SITE_ORDER_BASE if w.CAT_SITES[c1].get(s, 0) > 0]
    n = sum(1 for sku in w.SKU_ORDER if w.SKU_MAP[sku][2] == c1)
    note = {"出行": "大件仅走Amazon与Shopify，TikTok/Mercado因尾程成本不售",
            "配件": "BB-Rain雨罩10月进入停销尾声",
            "服饰": "CM-Winter秋冬上新进入放量期",
            "玩具": "TK-Xmas圣诞备货爬坡，TikTok占比最高"}.get(c1, "")
    ws.append([c1, "、".join(sites_live), n, note])
ws.append([])
ws.append(["口径说明", "在售站点以本表为准；SKU×站点实际销量见附件01，费用参数见附件02。"])

ws2 = wb.create_sheet("广告费发生额")
ws2.append(["棉朵BloomBaby · 2025年10月商品经营损益项目 · 附件04 广告费发生额（站点×一级类目，USD）"])
ws2.append(["站点", "一级类目", "2025-10", "说明"])
for c in ws2[2]: c.font = bold; c.fill = hdr_fill
ad_note = {"Amazon US": "SP/SB/SD，双11预热期预算上调", "Amazon DE": "SP/SB，欧洲站同步预热",
           "Amazon UK": "SP/SB", "TikTok Shop US": "GMV Max+达人投流，服饰/玩具类大促预热",
           "MercadoLibre MX": "站内推广+关联广告", "Shopify US": "Google/Meta独立站投放"}
for site in w.SITE_ORDER_BASE:
    for c1, vals in AD[site].items():
        ws2.append([site, c1, vals[0], ad_note.get(site, "")])
ws2.append([])
ws2.append(["口径说明", "广告费为该站点10月该类目全部广告活动消耗合计（Amazon=SP/SB/SD，TikTok=GMV Max+达人投流，Shopify=Google/Meta）；分摊规则见附件03 PL-06。"])

ws3 = wb.create_sheet("公共费用发生额")
ws3.append(["棉朵BloomBaby · 2025年10月商品经营损益项目 · 附件04 公共费用发生额（2025-10，USD）"])
ws3.append(["月份", "公共费用USD", "构成"])
for c in ws3[2]: c.font = bold; c.fill = hdr_fill
comp = "杭州总部运营+品牌营销(非投放)+海外运营+供应链关务+双11大促专项"
ws3.append(["2025-10", 78000, comp])
ws3.append(["合计", 78000, "分摊规则见附件03 PL-07"])
wb.save(f"{OUT}/附件04_品类站点映射与费用发生额.xlsx")

# ============ 附件05 9月分品类损益对比 ============
wb = Workbook(); ws = wb.active; ws.title = "9月分品类损益"
ws.append(["棉朵BloomBaby · 2025年9月分品类经营损益（对比基期，2025-09，USD）"])
ws.append(["一级类目", "9月净收入", "9月经营利润", "9月经营利润率", "备注"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
cat_order = ["出行", "消耗品", "喂养", "家居", "洗护", "玩具", "健康", "配件", "服饰"]
sep_note = {"配件": "BB-Rain雨具9月仍有尾量", "服饰": "CM-Winter秋冬上新爬坡", "玩具": "TK-Xmas圣诞备货起步"}
for c1 in cat_order:
    t = D_SEP["cat_totals"][c1]
    ws.append([c1, round(t["net_usd"], 0), round(t["profit"], 0), round(t["op_rate"], 4), sep_note.get(c1, "常规月份")])
ws.append(["合计", round(D_SEP["total_net_revenue"], 0), round(D_SEP["total_profit"], 0),
           round(D_SEP["total_profit"] / D_SEP["total_net_revenue"], 4), "9月单月"])
for c in ws[ws.max_row]: c.font = bold; c.fill = TOT_FILL
ws.append([])
ws.append(["口径说明", "9月为上月实际经营结果（同PL-01~PL-10口径），供10月环比分析；10月实际数须由本次拆解计算，不得直接引用本表10月列（本表无10月列）。"])
wb.save(f"{OUT}/附件05_9月分品类损益对比.xlsx")

# ============ 附件06 汇率 ============
wb = Workbook(); ws = wb.active; ws.title = "汇率参数"
ws.append(["棉朵BloomBaby · 2025年10月商品经营损益项目 · 附件06 汇率与结算参数（1单位外币=USD）"])
ws.append(["币种", "2025-10平均汇率", "2025-10结算汇率"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for ccy in ["USD", "EUR", "GBP", "MXN"]:
    ws.append([ccy, FX_OCT[ccy]["avg"][0], FX_OCT[ccy]["set"][0]])
ws.append([])
ws.append(["口径说明",
 "1) 平均汇率用于将10月销售额/退款折算为USD计入净收入（PL-02）；结算汇率为平台回款结算日实际折算汇率。",
 "2) 汇兑损益=净销售额原币×（结算汇率-平均汇率）（PL-09）；10月美元指数高位震荡，EUR/GBP/MXN结算汇率低于月均汇率，预计形成净汇兑损失。",
 "3) USD站点两列均为1.0；当地零售价定价基准见附件01单价列（按10月初汇率折算）。"])
wb.save(f"{OUT}/附件06_汇率与结算参数.xlsx")

# ============ derived.json ============
derived = {
    "D": {"cells": {f"{s}|{k}": c for (s, k), c in D["cells"].items()},
          "cat_totals": D["cat_totals"], "site_totals": D["site_totals"], "sku_totals": D["sku_totals"],
          "total_net_revenue": D["total_net_revenue"], "total_overhead": D["total_overhead"],
          "fx_total": D["fx_total"], "total_profit": D["total_profit"],
          "sales_rows_count": len(D["sales_rows"]), "cell_count": len(D["cells"])},
    "D_SEP": {"cat_totals": D_SEP["cat_totals"], "total_net_revenue": D_SEP["total_net_revenue"],
              "total_profit": D_SEP["total_profit"], "site_totals": D_SEP["site_totals"],
              "sku_totals": D_SEP["sku_totals"], "fx_total": D_SEP["fx_total"],
              "total_overhead": D_SEP["total_overhead"]},
}
json.dump(derived, open(f"{TMP}/derived.json", "w"), ensure_ascii=False, indent=1, default=str)
print("saved derived.json")
print("9月对比: net=", f"{D_SEP['total_net_revenue']:,.0f}", "profit=", f"{D_SEP['total_profit']:,.0f}")
print("9月分品类利润:", [(c, round(t['profit'])) for c, t in sorted(D_SEP['cat_totals'].items(), key=lambda x:-x[1]['profit'])])
