# -*- coding: utf-8 -*-
"""题 7705057402400247594 · deliverable《2025年10月分渠道经营损益拆解分析》xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
BASE = "/Users/pray/project/xpert/answers/7705057402400247594"
d = json.load(open(f"{BASE}/tmp/derived.json"))
chan = d["chan"]; totals = d["totals"]; sep = d["sep_totals"]
bold = Font(bold=True); hdr = PatternFill("solid", fgColor="D9E1F2"); tot = PatternFill("solid", fgColor="FFF2CC")
SITE_ORDER = ["Amazon US","Shopify US","Amazon DE","Amazon UK","TikTok Shop US","MercadoLibre MX"]
wb = Workbook()

# Sheet1 分渠道损益明细
ws = wb.active; ws.title = "分渠道损益明细"
ws.append(["棉朵BloomBaby · 2025年10月分渠道经营损益拆解分析 — PL口径（USD，附件03 PL-01~10）"])
ws.append([])
cols = ["渠道","净收入USD","采购成本USD","关税USD","头程USD","尾程履约USD","退货逆向USD","平台费USD","广告费USD","仓储费USD","公共费用USD","汇兑损益USD","经营利润USD","经营利润率%"]
ws.append(cols)
for c in ws[3]: c.font = bold; c.fill = hdr
for s in SITE_ORDER:
    t = chan[s]
    ws.append([s, t["net_usd"], t["cogs"], t["duty"], t["head"], t["tail"], t["return"], t["platform"],
               t["ad"], t["storage"], t["overhead"], t["fx"], t["profit"], t["op_rate"]*100])
ws.append(["合计", totals["total_net_revenue"], sum(chan[s]["cogs"] for s in SITE_ORDER), sum(chan[s]["duty"] for s in SITE_ORDER),
           sum(chan[s]["head"] for s in SITE_ORDER), sum(chan[s]["tail"] for s in SITE_ORDER), sum(chan[s]["return"] for s in SITE_ORDER),
           sum(chan[s]["platform"] for s in SITE_ORDER), sum(chan[s]["ad"] for s in SITE_ORDER), sum(chan[s]["storage"] for s in SITE_ORDER),
           sum(chan[s]["overhead"] for s in SITE_ORDER), totals["fx_total"], totals["total_profit"], totals["total_profit"]/totals["total_net_revenue"]*100])
for c in ws[ws.max_row]: c.font = bold; c.fill = tot
for col in "ABCDEFGHIJKLMN": ws.column_dimensions[col].width = 13
ws.column_dimensions["A"].width = 15

# Sheet2 费用结构对比
ws2 = wb.create_sheet("费用结构对比")
ws2.append(["棉朵BloomBaby · 2025年10月分渠道经营损益 — 费用结构对比（占净收入%）"])
ws2.append([])
hdr2 = ["渠道","净收入USD","毛利率%","采购成本率%","关税率%","头程率%","尾程率%","退货率%","平台费率%","广告费率%","仓储率%","公共费用率%","汇兑率%","净利率%"]
ws2.append(hdr2)
for c in ws2[3]: c.font = bold; c.fill = hdr
for s in SITE_ORDER:
    t = chan[s]; n = t["net_usd"]
    ws2.append([s, n, round(t["gm_rate"]*100,1), round(t["cogs"]/n*100,1), round(t["duty"]/n*100,1),
                round(t["head"]/n*100,1), round(t["tail"]/n*100,1), round(t["return"]/n*100,1),
                round(t["platform"]/n*100,1), round(t["ad"]/n*100,1), round(t["storage"]/n*100,1),
                round(t["overhead"]/n*100,1), round(t["fx"]/n*100,1), round(t["op_rate"]*100,1)])
ws2.append(["合计", totals["total_net_revenue"], round(sum(chan[s]["gm_dollar"] if "gm_dollar" in chan[s] else chan[s]["gross_usd"]-chan[s]["cogs"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["cogs"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["duty"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["head"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["tail"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["return"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["platform"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["ad"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["storage"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(sum(chan[s]["overhead"] for s in SITE_ORDER)/totals["total_net_revenue"]*100,1),
            round(totals["fx_total"]/totals["total_net_revenue"]*100,1),
            round(totals["total_profit"]/totals["total_net_revenue"]*100,1)])
for c in ws2[ws2.max_row]: c.font = bold; c.fill = tot
for col in "ABCDEFGHIJKLMN": ws2.column_dimensions[col].width = 12
ws2.column_dimensions["A"].width = 15

# Sheet3 盈亏渠道诊断
ws3 = wb.create_sheet("盈亏渠道诊断")
ws3.append(["棉朵BloomBaby · 2025年10月分渠道经营损益 — 渠道诊断（净收入占比%、ROAS、环比）"])
ws3.append([])
hdr3 = ["渠道","净收入USD","净收入占比%","经营利润USD","净利率%","ROAS(净收入/广告费)","广告费率%","9月净收入USD","9月经营利润USD","净收入环比%","利润环比%","诊断结论"]
ws3.append(hdr3)
for c in ws3[3]: c.font = bold; c.fill = hdr
for s in SITE_ORDER:
    t = chan[s]; n = t["net_usd"]
    diag = ("亏损渠道：大件尾程+关税侵蚀，建议收缩低效SKU" if s=="MercadoLibre MX"
            else "低效渠道：广告费率24.8%远超毛利，ROAS仅4.0，须控投" if s=="TikTok Shop US"
            else "高毛利低广告渠道：净利率18.9%为全渠道最高" if s=="Shopify US"
            else "基本盘渠道：收入规模最大，利润率稳健" if s=="Amazon US"
            else "欧洲站：汇兑折损拖累利润率")
    ws3.append([s, n, round(n/totals["total_net_revenue"]*100,1), t["profit"], t["op_rate"]*100,
                t["roas"], t["ad_rate"], t["sep_net"], t["sep_profit"], t["mom_net"],
                (round((t["profit"]/t["sep_profit"]-1)*100,1) if t["sep_profit"] else ""), diag])
for col in "ABCDEFGHIJKL": ws3.column_dimensions[col].width = 13
ws3.column_dimensions["A"].width = 15; ws3.column_dimensions["L"].width = 46

# Sheet4 改善建议
ws4 = wb.create_sheet("改善建议")
ws4.append(["棉朵BloomBaby · 2025年10月分渠道经营损益 — 渠道改善建议"])
ws4.append([])
ws4.append(["优先级","渠道/对象","问题","建议动作","预期影响"])
for c in ws4[3]: c.font = bold; c.fill = hdr
sugs = [
 ("P0","TikTok Shop US","广告费率24.8%、ROAS仅4.0（净收入口径），服饰广告费率125%（广告$3,800 vs 净收入$3,046）","暂停/降权服饰与配件低效广告计划，预算向Amazon SP倾斜；设ROAS≥6门槛","10月广告费$16,520中约$7,700为低效投放，可回收利润空间显著"),
 ("P0","MercadoLibre MX","唯一亏损渠道（-9.0%净利率），大件尾程+14%平台费+MXN汇兑折损","收缩MB-300/CM-90等重货SKU在MX站投放，保留高毛利小件；评估退出大件跨境","止损$3,570月亏损，避免Q4放大"),
 ("P1","Amazon US","收入占比38.9%但利润率8.8%低于Shopify，尾程履约费$57,388为各站最高","优化FBT备货降低尾程单价；双11期间控制广告增量至+15%","尾程费率20.5%为公司最高费用项"),
 ("P1","Amazon DE/UK","欧洲站利润率6.8-7.2%，EUR/GBP结算汇率低于月均产生汇兑折损","启用远期锁汇覆盖60%欧洲站净收入；提升A+内容降低退货率","汇兑损益合计约-$1,100/月可对冲"),
 ("P2","Shopify US","净利率18.9%最高但收入占比仅12.4%，自然流量增长受限","加大Shopify站点广告与邮件营销投入，承接Amazon溢出需求","高利润率渠道扩量边际利润优于低效广告"),
]
for s_ in sugs: ws4.append(list(s_))
for col in "ABCDE": ws4.column_dimensions[col].width = 16
ws4.column_dimensions["C"].width = 44; ws4.column_dimensions["D"].width = 52; ws4.column_dimensions["E"].width = 40

wb.save(f"{BASE}/deliverables/2025年10月分渠道经营损益拆解分析.xlsx")
print("saved deliverable; net", round(totals["total_net_revenue"],2), "profit", round(totals["total_profit"],2))
