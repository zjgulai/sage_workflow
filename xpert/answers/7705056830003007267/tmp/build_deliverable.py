# -*- coding: utf-8 -*-
"""题 7705056830003007267 · deliverable《2025年1-10月商品经营损益拆解分析》xlsx
数据源 tmp/derived.json（与附件同源）
"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056830003007267"
d = json.load(open(f"{BASE}/tmp/derived.json"))
D = d["D"]; M = d["monthly"]

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
tot_fill = PatternFill("solid", fgColor="FFF2CC"); neg_font = Font(color="C00000")

PNL_COLS = ["净收入USD", "采购成本USD", "关税USD", "头程USD", "尾程履约USD", "退货逆向USD",
            "平台费USD", "广告费USD", "仓储费USD", "公共费用USD", "汇兑损益USD", "经营利润USD"]

def pnl_row(t):
    return [round(t["net_usd"],0), round(t["cogs"],0), round(t["duty"],0), round(t["head"],0),
            round(t["tail"],0), round(t["return"],0), round(t["platform"],0), round(t["ad"],0),
            round(t["storage"],0), round(t["overhead"],0), round(t["fx"],0), round(t["profit"],0)]

def rates(t): return [round(t["gm_rate"]*100,1), round(t["op_rate"]*100,1)]

SKU_INFO = {}
for k, c in D["cells"].items():
    site, sku = k.split("|")
    SKU_INFO.setdefault(sku, (c.get("name",""), c["cat"]))

wb = Workbook()
tot = {k: sum(t[k] for t in D["cat_totals"].values()) for k in
       ["net_usd","cogs","duty","head","tail","return","platform","ad","storage","overhead","fx","profit"]}
tot["gm_dollar"] = tot["net_usd"]-tot["cogs"]-tot["duty"]
tot["gm_rate"] = tot["gm_dollar"]/tot["net_usd"]; tot["op_rate"] = tot["profit"]/tot["net_usd"]

# ============ Sheet1 YTD分品类汇总 ============
ws = wb.active; ws.title = "YTD分品类汇总"
ws.append(["棉朵BloomBaby · 2025年1-10月商品经营损益拆解分析（YTD累计，USD）"])
ws.append(["口径：净收入=（销售额-退款）×当月平均汇率按月加总；经营利润=净收入-采购成本-关税-头程-尾程-退货逆向-平台费-广告费-仓储费-公共费用+汇兑损益（附件03 PL-01~10）"])
ws.append([])
hdr = ["一级类目","净收入USD"] + PNL_COLS[1:] + ["商品毛利率%","经营利润率%","利润贡献度%"]
ws.append(hdr)
for c in ws[4]: c.font = bold; c.fill = hdr_fill
cats = sorted(D["cat_totals"].items(), key=lambda x:-x[1]["profit"])
total_profit = D["total_profit"]
for c1,t in cats:
    contrib = round(t["profit"]/total_profit*100,1) if total_profit else 0
    ws.append([c1] + pnl_row(t) + rates(t) + [contrib])
    if t["profit"] < 0:
        for cell in ws[ws.max_row]:
            if isinstance(cell.value,(int,float)) and cell.value < 0: cell.font = neg_font
ws.append(["合计"] + pnl_row(tot) + rates(tot) + [100.0])
for c in ws[ws.max_row]: c.font = bold; c.fill = tot_fill
for col in "ABCDEFGHIJKLMNOPQ": ws.column_dimensions[col].width = 12
ws.column_dimensions["A"].width = 10

# ============ Sheet2 YTD分站点汇总 ============
ws2 = wb.create_sheet("YTD分站点汇总")
ws2.append(["棉朵BloomBaby · 2025年1-10月商品经营损益拆解分析 — 分站点汇总（USD）"])
ws2.append([])
hdr2 = ["站点","币种","净收入USD"] + PNL_COLS[1:] + ["商品毛利率%","经营利润率%","广告费USD","广告费率%","ROAS(净收入口径)","汇兑损益USD"]
ws2.append(hdr2)
for c in ws2[3]: c.font = bold; c.fill = hdr_fill
ccy = {"Amazon US":"USD","Amazon DE":"EUR","Amazon UK":"GBP","TikTok Shop US":"USD","MercadoLibre MX":"MXN","Shopify US":"USD"}
for s,t in sorted(D["site_totals"].items(), key=lambda x:-x[1]["profit"]):
    ad_rate = round(t["ad"]/t["net_usd"]*100,1) if t["net_usd"] else 0
    roas = round(t["net_usd"]/t["ad"],1) if t["ad"] else None
    ws2.append([s,ccy[s]] + pnl_row(t) + rates(t) + [round(t["ad"],0),ad_rate,roas,round(t["fx"],0)])
ws2.append(["合计","—"] + pnl_row(tot) + rates(tot) + [round(tot["ad"],0),round(tot["ad"]/tot["net_usd"]*100,1),round(tot["net_usd"]/tot["ad"],1),round(tot["fx"],0)])
for c in ws2[ws2.max_row]: c.font = bold; c.fill = tot_fill
for col in "ABCDEFGHIJKLMNOPQ": ws2.column_dimensions[col].width = 12
ws2.column_dimensions["A"].width = 16

# ============ Sheet3 YTD分SKU明细 ============
ws3 = wb.create_sheet("YTD分SKU明细")
ws3.append(["棉朵BloomBaby · 2025年1-10月商品经营损益拆解分析 — 分SKU汇总明细（跨站点加总，USD）"])
ws3.append([])
hdr3 = ["SKU编码","商品名称","一级类目","净收入USD"] + PNL_COLS[1:] + ["商品毛利率%","经营利润率%","状态"]
ws3.append(hdr3)
for c in ws3[3]: c.font = bold; c.fill = hdr_fill
for k,t in sorted(D["sku_totals"].items(), key=lambda x:x[1]["profit"]):
    op = t["op_rate"]*100
    status = "亏损" if t["profit"]<0 else ("微利预警" if op<5 else "盈利")
    nm,ct = SKU_INFO.get(k,("",""))
    ws3.append([k,nm,ct,round(t["net_usd"],0)] + pnl_row(t)[1:] + rates(t) + [status])
    if t["profit"]<0:
        for cell in ws3[ws3.max_row]:
            if isinstance(cell.value,(int,float)) and cell.value<0: cell.font = neg_font
ws3.append(["合计","—","—",round(tot["net_usd"],0)] + pnl_row(tot)[1:] + rates(tot) + ["—"])
for c in ws3[ws3.max_row]: c.font = bold; c.fill = tot_fill
for col in "ABCDEFGHIJKLMNOP": ws3.column_dimensions[col].width = 12
ws3.column_dimensions["A"].width = 10; ws3.column_dimensions["B"].width = 20

# ============ Sheet4 月度趋势 ============
ws4 = wb.create_sheet("月度趋势")
ws4.append(["棉朵BloomBaby · 2025年1-10月商品经营损益拆解分析 — 月度经营趋势（USD）"])
ws4.append(["注：月度数按各月单独核算（当月广告费/公共费用当月分摊）；10个月合计与YTD汇总勾稽一致（公司层面）。"])
ws4.append([])
hdr4 = ["月份","净收入USD","经营利润USD","经营利润率%","广告费USD","广告费率%","汇兑损益USD","公共费用USD","环比净收入%","环比利润%"]
ws4.append(hdr4)
for c in ws4[4]: c.font = bold; c.fill = hdr_fill
prev_n = prev_p = None
for mm in M:
    n_, p_ = mm["net"], mm["profit"]
    ad_rate = round(mm["ad"]/n_*100,1) if n_ else 0
    r_n = round((n_-prev_n)/prev_n*100,1) if prev_n else None
    r_p = round((p_-prev_p)/abs(prev_p)*100,1) if prev_p else None
    ws4.append([mm["month"], round(n_,0), round(p_,0), round(mm["op_rate"]*100,2),
                round(mm["ad"],0), ad_rate, round(mm["fx"],0), round(mm["overhead"],0), r_n, r_p])
    prev_n, prev_p = n_, p_
ws4.append(["1-10月合计", round(sum(m["net"] for m in M),0), round(sum(m["profit"] for m in M),0),
            round(sum(m["profit"] for m in M)/sum(m["net"] for m in M)*100,2),
            round(sum(m["ad"] for m in M),0), round(sum(m["ad"] for m in M)/sum(m["net"] for m in M)*100,1),
            round(sum(m["fx"] for m in M),0), round(sum(m["overhead"] for m in M),0), None, None])
for c in ws4[ws4.max_row]: c.font = bold; c.fill = tot_fill
ws4.append([])
ws4.append(["季度小计（公司层面）"])
ws4.append(["期间","净收入USD","经营利润USD","经营利润率%"])
for c in ws4[ws4.max_row]: c.font = bold; c.fill = hdr_fill
for qname, idxs in [("Q1(1-3月)",[0,1,2]),("Q2(4-6月)",[3,4,5]),("Q3(7-9月)",[6,7,8]),("10月单月",[9])]:
    sn = sum(M[i]["net"] for i in idxs); sp = sum(M[i]["profit"] for i in idxs)
    ws4.append([qname, round(sn,0), round(sp,0), round(sp/sn*100,2)])
for col in "ABCDEFGHIJ": ws4.column_dimensions[col].width = 14

# ============ Sheet5 费用结构 ============
ws5 = wb.create_sheet("费用结构")
ws5.append(["棉朵BloomBaby · 2025年1-10月商品经营损益拆解分析 — 费用结构（USD，占净收入%）"])
ws5.append([])
fee_names = [("cogs","采购成本(COGS)"),("duty","关税"),("head","头程物流"),("tail","尾程履约费"),
             ("return","退货逆向物流"),("platform","平台费"),("ad","广告费"),("storage","仓储费"),
             ("overhead","公共费用分摊"),("fx","汇兑损益(加项)")]
ws5.append(["费用项","1-10月金额USD","占净收入%"])
for c in ws5[3]: c.font = bold; c.fill = hdr_fill
net = tot["net_usd"]
for k,name in fee_names:
    v = tot[k]; pct = round(v/net*100,1) if net else 0
    ws5.append([name, round(v,0), pct])
ws5.append(["净收入", round(net,0), 100.0])
for c in ws5[ws5.max_row]: c.font = bold; c.fill = tot_fill
ws5.append([])
ws5.append(["费用项","分品类金额USD（按类目）"])
fee_hdr = ["一级类目","净收入"] + [n for _,n in fee_names]
ws5.append(fee_hdr)
for c in ws5[ws5.max_row]: c.font = bold; c.fill = hdr_fill
for c1,t in cats:
    ws5.append([c1, round(t["net_usd"],0)] + [round(t[k],0) for k,_ in fee_names])
for col in "ABCDEFGHIJK": ws5.column_dimensions[col].width = 14
ws5.column_dimensions["A"].width = 10

# ============ Sheet6 改善建议 ============
ws6 = wb.create_sheet("改善建议")
ws6.append(["棉朵BloomBaby · 2025年1-10月商品经营损益拆解分析 — 亏损SKU清单与改善建议"])
ws6.append([])
ws6.append(["一、亏损SKU清单（YTD经营利润<0，按亏损额排序）"])
ws6.append(["SKU编码","商品名称","一级类目","净收入USD","经营利润USD","经营利润率%","亏损主因","改善建议"])
for c in ws6[4]: c.font = bold; c.fill = hdr_fill
reasons = {
 "FW-80": ("低价湿巾($4.9)单件履约成本高企，YTD亏损$45,423为全盘最大出血点","提价至$6.5+或改FBM自发货/捆绑销售；若维持FBA低价则分阶段淘汰该站点SKU"),
 "BS-300": ("洗护类目广告费率14.5%吞噬利润，BS-300单件净价约8.9USD尾程约3USD","优化SP关键词与否定词压缩ACoS；评估与CM-50合并套装提升客单"),
 "CM-Winter": ("秋冬装9-10月放量但YTD亏损$11,438，TikTok站广告分摊超其站点净收入","双11前控制服饰类投放，待自然流量验证；Amazon三站盈利部分保留加大"),
 "CM-90": ("护脊床垫$99定价偏低+7.5kg大件尾程$17+/件+库存覆盖5个月","提价至$129+或改预售/定制模式；压缩FBA库存至2个月覆盖"),
 "CM-50": ("护臀膏低客单+高退货观察，广告费率高企","降低广告依赖、加入NB纸尿裤关联推荐；复核定价与退货率"),
 "BB-Rain": ("雨具季节性SKU，4-8月雨季微利、9-10月停销摊薄成本，YTD基本持平(-$8)","雨具品类Q4整体退出评估，清仓不补货"),
}
order = ["FW-80","BS-300","CM-Winter","CM-90","CM-50","BB-Rain"]
for k in order:
    t = D["sku_totals"][k]
    nm,ct = SKU_INFO.get(k,("",""))
    r = reasons.get(k,("",""))
    ws6.append([k,nm,ct,round(t["net_usd"],0),round(t["profit"],0),round(t["op_rate"]*100,1),r[0],r[1]])
    for cell in ws6[ws6.max_row]:
        if isinstance(cell.value,(int,float)) and cell.value<0: cell.font = neg_font
ws6.append([])
ws6.append(["二、微利预警SKU（YTD经营利润率<5%）"])
ws6.append(["SKU编码","商品名称","净收入USD","经营利润USD","经营利润率%","提示"])
for c in ws6[ws6.max_row]: c.font = bold; c.fill = hdr_fill
watch = [("NB-DB01","纸尿裤日用YTD净收入$76.1万居SKU第一但利润仅$9,372(1.2%)，履约+广告+公共费用吞噬，双11须控投保利润"),
         ("BB-1100","双人婴儿车净利率3.7%，库存覆盖6个月周转慢，控量防压货"),
         ("MP-60","隔尿垫净利率2.9%，广告费率偏高，关注复购与定价"),
         ("NB-Pull","拉拉裤净收入$49.2万利润$39,542(8.0%)，跑赢日用NB-DB01，关注规格结构")]
for k,tip in watch:
    t = D["sku_totals"].get(k)
    if t:
        nm,_ = SKU_INFO.get(k,("",""))
        ws6.append([k,nm,round(t["net_usd"],0),round(t["profit"],0),round(t["op_rate"]*100,1),tip])
ws6.append([])
ws6.append(["三、结构性建议"])
for txt in [
 "1) 全年利润结构：YTD经营利润$65.4万、净利率9.0%；H1利润$38.2万 vs H2(7-10月)$27.3万——收入持续增长但利润增速放缓，主因H2广告费上行(618+双11预热)+汇兑损失累计-$13,719。",
 "2) 消耗品类收入$195.5万居首但净利率仅2.0%：广告费$14.4万为各品类之最，NB-DB01微利$9,372、FW-80亏损$45,423，低客单SKU被履约+广告双重挤压，须提价/捆绑/控投组合拳。",
 "3) TikTok Shop US广告费率22.9%、ROAS仅4.4为全站点最差：服饰类广告费率42.0%、配件20.0%、洗护14.5%，建议暂停低效投流、达人投流向Amazon SP高ROI词迁移。",
 "4) MercadoLibre MX为唯一亏损站点(YTD -$22,069,-5.9%)：大件跨境尾程+关税导致CM-90等亏损，建议MX站只保留轻小消耗品/洗护SKU，清退大件。",
 "5) 季节品类去化：BB-Rain雨具YTD持平但Q4停销、SW-01睡袋6-8月峰值已过、CM-Winter秋冬装爬坡期亏损，按库存覆盖月数分层清库。",
 "6) 汇率管理：EUR/GBP/MXN结算汇率普遍低于月均汇率，累计汇兑损失-$13,719，建议对非美站点应收加强月内结算与远期锁汇，Q4回款高峰期压力仍在。",
]:
    ws6.append([txt])
for col in "ABCDEFGH": ws6.column_dimensions[col].width = 16
ws6.column_dimensions["G"].width = 30; ws6.column_dimensions["H"].width = 60

wb.save(f"{BASE}/deliverables/2025年1-10月商品经营损益拆解分析.xlsx")
print("saved deliverable")
print("check cats:", [(c1,round(t['profit'])) for c1,t in cats])
print("check sites:", [(s,round(t['profit'])) for s,t in sorted(D['site_totals'].items(), key=lambda x:-x[1]['profit'])])
