# -*- coding: utf-8 -*-
"""题 7705057402400247594 · 经营损益分析工作流/拆分渠道经营损益
场景：2025年10月（国庆+双11预热）分渠道经营损益拆解，对比9月。
复用 wave90_common 引擎；生成 derived.json + 附件05(9月分渠道对比)。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave90_common as w
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057402400247594"
OUT = f"{BASE}/attachments"; TMP = f"{BASE}/tmp"
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")

MONTHS = ["2025-10"]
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
AD_OCT = {
 "Amazon US": {"消耗品": [6800], "喂养": [4600], "家居": [2700], "洗护": [2100], "玩具": [1900], "出行": [1500], "健康": [600], "配件": [480], "服饰": [520]},
 "Amazon DE": {"消耗品": [2700], "喂养": [1800], "家居": [1050], "洗护": [920], "玩具": [730], "出行": [600], "健康": [240], "配件": [190], "服饰": [260]},
 "Amazon UK": {"消耗品": [1900], "喂养": [1250], "家居": [770], "洗护": [690], "玩具": [540], "出行": [450], "健康": [170], "配件": [140], "服饰": [190]},
 "TikTok Shop US": {"消耗品": [2700], "喂养": [1800], "家居": [1150], "洗护": [950], "玩具": [5500], "健康": [470], "配件": [150], "服饰": [3800]},
 "MercadoLibre MX": {"消耗品": [1950], "喂养": [1100], "家居": [600], "洗护": [480], "玩具": [350], "健康": [115], "服饰": [215]},
 "Shopify US": {"消耗品": [1450], "喂养": [960], "家居": [600], "洗护": [480], "玩具": [370], "健康": [135], "出行": [530], "配件": [75], "服饰": [320]},
}
AD = {s: {c: v for c, v in cats.items()} for s, cats in AD_OCT.items()}
FX_OCT = {"USD": {"avg": [1.0], "set": [1.0]}, "EUR": {"avg": [1.0780], "set": [1.0730]},
          "GBP": {"avg": [1.2980], "set": [1.2920]}, "MXN": {"avg": [0.0565], "set": [0.0557]}}
OVERHEAD_OCT = {"2025-10": 78000}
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
FX_SEP = {"USD": {"avg": [1.0], "set": [1.0]}, "EUR": {"avg": [1.0810], "set": [1.0760]},
          "GBP": {"avg": [1.3010], "set": [1.2950]}, "MXN": {"avg": [0.0568], "set": [0.0559]}}
OVERHEAD_SEP = {"2025-09": 72000}

D = w.run_engine(MONTHS, US_QTY, AD, FX_OCT, OVERHEAD_OCT)
D_SEP = w.run_engine(MONTHS_SEP, US_QTY_SEP_D, AD_SEP, FX_SEP, OVERHEAD_SEP)
print(f"10月渠道: net={D['total_net_revenue']:,.0f} profit={D['total_profit']:,.0f}")
for s,t in sorted(D['site_totals'].items(), key=lambda x:-x[1]['profit']):
    print(f"  {s}: net={t['net_usd']:,.0f} profit={t['profit']:,.0f} op%={t['op_rate']*100:.1f} ad={t['ad']:,.0f} ad%={t['ad']/t['net_usd']*100:.1f}")

# 渠道级衍生指标
SITE_ORDER = ["Amazon US","Shopify US","Amazon DE","Amazon UK","TikTok Shop US","MercadoLibre MX"]
chan = {}
for s in SITE_ORDER:
    t = D['site_totals'][s]; ts = D_SEP['site_totals'][s]
    roas = t['net_usd']/t['ad'] if t['ad'] else 0
    chan[s] = {k: round(t[k],2) for k in
        ['net_usd','gross_usd','cogs','duty','head','tail','return','platform','ad','storage','overhead','fx','profit','gm_rate','op_rate']}
    chan[s].update({"roas": round(roas,1), "ad_rate": round(t['ad']/t['net_usd']*100,2),
        "sep_net": round(ts['net_usd'],2), "sep_profit": round(ts['profit'],2),
        "mom_net": round((t['net_usd']/ts['net_usd']-1)*100,1), "mom_profit": round((t['profit']/ts['profit']-1)*100,1) if ts['profit'] else None})
def _clean(o):
    if isinstance(o, dict): return {str(k): _clean(v) for k, v in o.items()}
    if isinstance(o, list): return [_clean(v) for v in o]
    if isinstance(o, tuple): return [_clean(v) for v in o]
    if hasattr(o, 'item'): return o.item()
    return o
json.dump({"chan": chan, "site_totals": _clean(D['site_totals']),
           "sep_site_totals": _clean(D_SEP['site_totals']),
           "totals": {k: D.get(k) for k in ['total_net_revenue','total_overhead','fx_total','total_profit','cell_count']},
           "sep_totals": {k: D_SEP.get(k) for k in ['total_net_revenue','total_profit']}},
          open(f"{TMP}/derived.json","w"), ensure_ascii=False, indent=1, default=str)

# ============ 附件05 9月分渠道损益对比（替换品类版） ============
wb = Workbook(); ws = wb.active; ws.title = "9月渠道对比"
ws.append(["棉朵BloomBaby · 2025年10月渠道经营损益项目 · 附件05 9月分渠道损益对比（USD，供环比参考）"])
ws.append(["渠道","净收入USD","采购成本USD","平台费USD","广告费USD","经营利润USD","经营利润率%","备注"])
for c in ws[2]: c.font = bold; c.fill = hdr_fill
for s in SITE_ORDER:
    t = D_SEP['site_totals'][s]
    ws.append([s, round(t['net_usd'],2), round(t['cogs'],2), round(t['platform'],2), round(t['ad'],2),
               round(t['profit'],2), round(t['op_rate']*100,2), ""])
ws.append(["合计", round(D_SEP['total_net_revenue'],2), round(sum(t['cogs'] for t in D_SEP['site_totals'].values()),2),
           round(sum(t['platform'] for t in D_SEP['site_totals'].values()),2), round(sum(t['ad'] for t in D_SEP['site_totals'].values()),2),
           round(D_SEP['total_profit'],2), round(D_SEP['total_profit']/D_SEP['total_net_revenue']*100,2), ""])
ws.append([])
ws.append(["口径说明：与附件01-04、06同一PL口径（附件03 PL-01~10）；9月为环比参照期，用于10月渠道损益的同比/环比分析；广告费按9月发生额池分摊。"])
wb.save(f"{OUT}/附件05_9月分渠道损益对比.xlsx")
print("saved 附件05 channel comparison")
