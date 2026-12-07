# -*- coding: utf-8 -*-
"""题 7705056376456564543 · deliverable《2025年10月商品经营损益拆解分析》xlsx
数据源 tmp/derived.json（与附件同源）
"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056376456564543"
d = json.load(open(f"{BASE}/tmp/derived.json"))
D, S = d["D"], d["D_SEP"]

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
tot_fill = PatternFill("solid", fgColor="FFF2CC"); neg_font = Font(color="C00000")

PNL_COLS = ["净收入USD", "采购成本USD", "关税USD", "头程USD", "尾程履约USD", "退货逆向USD",
            "平台费USD", "广告费USD", "仓储费USD", "公共费用USD", "汇兑损益USD", "经营利润USD"]

def pnl_row(t):
    return [round(t["net_usd"], 0), round(t["cogs"], 0), round(t["duty"], 0), round(t["head"], 0),
            round(t["tail"], 0), round(t["return"], 0), round(t["platform"], 0), round(t["ad"], 0),
            round(t["storage"], 0), round(t["overhead"], 0), round(t["fx"], 0), round(t["profit"], 0)]

def rates(t):
    return [round(t["gm_rate"] * 100, 1), round(t["op_rate"] * 100, 1)]

SKU_INFO = {}
for k, c in D["cells"].items():
    site, sku = k.split("|")
    SKU_INFO.setdefault(sku, (c.get("name", ""), c["cat"]))

wb = Workbook()
tot = {k: sum(t[k] for t in D["cat_totals"].values()) for k in
       ["net_usd","cogs","duty","head","tail","return","platform","ad","storage","overhead","fx","profit"]}
tot["gm_dollar"] = tot["net_usd"] - tot["cogs"] - tot["duty"]
tot["gm_rate"] = tot["gm_dollar"] / tot["net_usd"]
tot["op_rate"] = tot["profit"] / tot["net_usd"]

# ============ Sheet1 分品类汇总（含环比9月） ============
ws = wb.active; ws.title = "分品类汇总"
ws.append(["棉朵BloomBaby · 2025年10月商品经营损益拆解分析（2025-10，USD）"])
ws.append(["口径：净收入=（销售额-退款）×当月平均汇率；经营利润=净收入-采购成本-关税-头程-尾程-退货逆向-平台费-广告费-仓储费-公共费用+汇兑损益（附件03 PL-01~10）"])
ws.append([])
hdr = ["一级类目", "净收入USD"] + PNL_COLS[1:] + ["商品毛利率%", "经营利润率%",
       "9月净收入USD", "9月经营利润USD", "净收入环比%", "利润环比%", "利润贡献度%"]
ws.append(hdr)
for c in ws[4]: c.font = bold; c.fill = hdr_fill
def chg_pct(cur, prev):
    """环比%：符号翻转时返回'由正转负'/'由负转正'，否则返回百分比"""
    if prev == 0: return None
    if (cur < 0) != (prev < 0):
        return "由负转正" if cur >= 0 else "由正转负"
    return round((cur - prev) / abs(prev) * 100, 1)

cats = sorted(D["cat_totals"].items(), key=lambda x: -x[1]["profit"])
total_profit = D["total_profit"]
for c1, t in cats:
    s = S["cat_totals"][c1]
    rev_chg = round((t["net_usd"] - s["net_usd"]) / s["net_usd"] * 100, 1) if s["net_usd"] else None
    prof_chg = chg_pct(t["profit"], s["profit"])
    contrib = round(t["profit"] / total_profit * 100, 1) if total_profit else 0
    ws.append([c1] + pnl_row(t) + rates(t) + [round(s["net_usd"],0), round(s["profit"],0), rev_chg, prof_chg, contrib])
    if t["profit"] < 0:
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, (int, float)) and cell.value < 0: cell.font = neg_font
s_tot = S["total_net_revenue"]; s_prof = S["total_profit"]
ws.append(["合计"] + pnl_row(tot) + rates(tot) + [round(s_tot,0), round(s_prof,0),
           round((tot["net_usd"]-s_tot)/s_tot*100,1), round((tot["profit"]-s_prof)/abs(s_prof)*100,1), 100.0])
for c in ws[ws.max_row]: c.font = bold; c.fill = tot_fill
for col in "ABCDEFGHIJKLMNOPQRST": ws.column_dimensions[col].width = 12
ws.column_dimensions["A"].width = 10

# ============ Sheet2 分站点汇总 ============
ws2 = wb.create_sheet("分站点汇总")
ws2.append(["棉朵BloomBaby · 2025年10月商品经营损益拆解分析 — 分站点汇总（USD）"])
ws2.append([])
hdr2 = ["站点", "币种", "净收入USD"] + PNL_COLS[1:] + ["商品毛利率%", "经营利润率%", "广告费USD", "广告费率%", "ROAS(净收入口径)", "汇兑损益USD"]
ws2.append(hdr2)
for c in ws2[3]: c.font = bold; c.fill = hdr_fill
ccy = {"Amazon US":"USD","Amazon DE":"EUR","Amazon UK":"GBP","TikTok Shop US":"USD","MercadoLibre MX":"MXN","Shopify US":"USD"}
for s, t in sorted(D["site_totals"].items(), key=lambda x: -x[1]["profit"]):
    ad_rate = round(t["ad"] / t["net_usd"] * 100, 1) if t["net_usd"] else 0
    roas = round(t["net_usd"] / t["ad"], 1) if t["ad"] else None
    ws2.append([s, ccy[s]] + pnl_row(t) + rates(t) + [round(t["ad"],0), ad_rate, roas, round(t["fx"],0)])
ws2.append(["合计","—"] + pnl_row(tot) + rates(tot) + [round(tot["ad"],0), round(tot["ad"]/tot["net_usd"]*100,1), round(tot["net_usd"]/tot["ad"],1), round(tot["fx"],0)])
for c in ws2[ws2.max_row]: c.font = bold; c.fill = tot_fill
for col in "ABCDEFGHIJKLMNOPQ": ws2.column_dimensions[col].width = 12
ws2.column_dimensions["A"].width = 16

# ============ Sheet3 分SKU明细 ============
ws3 = wb.create_sheet("分SKU明细")
ws3.append(["棉朵BloomBaby · 2025年10月商品经营损益拆解分析 — 分SKU汇总明细（跨站点加总，USD）"])
ws3.append([])
hdr3 = ["SKU编码", "商品名称", "一级类目", "净收入USD"] + PNL_COLS[1:] + ["商品毛利率%", "经营利润率%", "9月经营利润USD", "利润环比%", "状态"]
ws3.append(hdr3)
for c in ws3[3]: c.font = bold; c.fill = hdr_fill
for k, t in sorted(D["sku_totals"].items(), key=lambda x: x[1]["profit"]):
    op = t["op_rate"] * 100
    status = "亏损" if t["profit"] < 0 else ("微利预警" if op < 5 else "盈利")
    nm, ct = SKU_INFO.get(k, ("", ""))
    sp = S["sku_totals"].get(k, {}).get("profit", 0)
    pchg = chg_pct(t["profit"], sp)
    ws3.append([k, nm, ct, round(t["net_usd"],0)] + pnl_row(t)[1:] + rates(t) + [round(sp,0), pchg, status])
    if t["profit"] < 0:
        for cell in ws3[ws3.max_row]:
            if isinstance(cell.value, (int, float)) and cell.value < 0: cell.font = neg_font
ws3.append(["合计","—","—",round(tot["net_usd"],0)] + pnl_row(tot)[1:] + rates(tot) + [round(S["total_profit"],0), round((tot["profit"]-S["total_profit"])/abs(S["total_profit"])*100,1), "—"])
for c in ws3[ws3.max_row]: c.font = bold; c.fill = tot_fill
for col in "ABCDEFGHIJKLMNOPQ": ws3.column_dimensions[col].width = 12
ws3.column_dimensions["A"].width = 10; ws3.column_dimensions["B"].width = 20

# ============ Sheet4 费用结构 ============
ws4 = wb.create_sheet("费用结构")
ws4.append(["棉朵BloomBaby · 2025年10月商品经营损益拆解分析 — 费用结构（USD，占净收入%）"])
ws4.append([])
fee_names = [("cogs","采购成本(COGS)"),("duty","关税"),("head","头程物流"),("tail","尾程履约费"),
             ("return","退货逆向物流"),("platform","平台费"),("ad","广告费"),("storage","仓储费"),
             ("overhead","公共费用分摊"),("fx","汇兑损益(加项)")]
ws4.append(["费用项","10月金额USD","占净收入%","9月金额USD","环比%"])
for c in ws4[3]: c.font = bold; c.fill = hdr_fill
# 9月费用合计
s_agg = {k: sum(t[k] for t in S["cat_totals"].values()) for k in ["cogs","duty","head","tail","return","platform","ad","storage","overhead","fx"]}
net = tot["net_usd"]
for k, name in fee_names:
    v = tot[k]; sv = s_agg.get(k, 0)
    pct = round(v/net*100,1) if net else 0
    chg = round((v-sv)/abs(sv)*100,1) if sv else None
    ws4.append([name, round(v,0), pct, round(sv,0), chg])
ws4.append(["净收入", round(net,0), 100.0, round(S["total_net_revenue"],0),
            round((net-S["total_net_revenue"])/S["total_net_revenue"]*100,1)])
for c in ws4[ws4.max_row]: c.font = bold; c.fill = tot_fill
ws4.append([])
ws4.append(["费用项","分品类金额USD（按类目）"])
fee_hdr = ["一级类目","净收入"] + [n for _,n in fee_names]
ws4.append(fee_hdr)
for c in ws4[ws4.max_row]: c.font = bold; c.fill = hdr_fill
for c1, t in cats:
    ws4.append([c1, round(t["net_usd"],0)] + [round(t[k],0) for k,_ in fee_names])
for col in "ABCDEFGHIJK": ws4.column_dimensions[col].width = 14
ws4.column_dimensions["A"].width = 10

# ============ Sheet5 改善建议 ============
ws5 = wb.create_sheet("改善建议")
ws5.append(["棉朵BloomBaby · 2025年10月商品经营损益拆解分析 — 亏损SKU清单与改善建议"])
ws5.append([])
ws5.append(["一、亏损SKU清单（经营利润<0，按亏损额排序）"])
ws5.append(["SKU编码","商品名称","一级类目","净收入USD","经营利润USD","经营利润率%","9月经营利润USD","亏损主因","改善建议"])
for c in ws5[4]: c.font = bold; c.fill = hdr_fill
reasons = {
 "FW-80": ("低价湿巾($4.9)单件履约成本高企，商品毛利不足以覆盖尾程+平台费+广告；10月广告分摊上行使亏损扩大","提价至$6.5+或改FBM自发货/捆绑销售；若维持FBA低价则考虑淘汰该站点SKU"),
 "BS-300": ("洗护类目广告费率17.6%吞噬利润，BS-300单件净价约8.9USD尾程约3USD","优化SP关键词与否定词压缩ACoS；评估与CM-50合并套装提升客单"),
 "CM-90": ("护脊床垫$99定价偏低+7.5kg大件尾程$17+/件+库存覆盖5个月","提价至$129+或改预售/定制模式；压缩FBA库存至2个月覆盖"),
 "CM-50": ("护臀膏低客单+高退货观察，广告费率高企","降低广告依赖、加入NB纸尿裤关联推荐；复核定价与退货率"),
 "BB-Rain": ("雨具10月进入停销尾声，残余销量摊薄固定履约成本，单月由盈转亏","10月不补货、11月清仓；雨具品类Q4整体退出评估"),
 "NB-DB01": ("纸尿裤日用为收入冠军($7.9万)但10月广告分摊上行使净利率转负-0.6%，双11预热投放过激","双11期间控制SP预算增速，评估部分走量SKU转FBM；提价测试$11.9→$12.9"),
}
order = ["FW-80","BS-300","CM-90","CM-50","BB-Rain","NB-DB01"]
for k in order:
    t = D["sku_totals"][k]; sp = S["sku_totals"].get(k,{}).get("profit",0)
    nm, ct = SKU_INFO.get(k, ("", ""))
    r = reasons.get(k, ("",""))
    ws5.append([k, nm, ct, round(t["net_usd"],0), round(t["profit"],0),
                round(t["op_rate"]*100,1), round(sp,0), r[0], r[1]])
    for cell in ws5[ws5.max_row]:
        if isinstance(cell.value,(int,float)) and cell.value < 0: cell.font = neg_font
ws5.append([])
ws5.append(["二、微利预警SKU（经营利润率<5%）"])
ws5.append(["SKU编码","商品名称","净收入USD","经营利润USD","经营利润率%","提示"])
for c in ws5[ws5.max_row]: c.font = bold; c.fill = hdr_fill
watch = [("CM-Winter","秋冬上新放量但净利率仅0.3%，TikTok站广告分摊$3,800已超其TikTok站净收入$3,046，双11前须控投放"),
         ("MP-60","隔尿垫净利率1.1%，广告费率偏高，关注复购与定价"),
         ("BB-1100","双人婴儿车净利率2.9%，库存覆盖6个月周转慢，控量防压货"),
         ("TK-Xmas","圣诞积木净利率17%但库存覆盖5.2个月，双11备货节奏需匹配")]
for k, tip in watch:
    t = D["sku_totals"].get(k)
    if t:
        nm,_ = SKU_INFO.get(k,("",""))
        ws5.append([k, nm, round(t["net_usd"],0), round(t["profit"],0), round(t["op_rate"]*100,1), tip])
ws5.append([])
ws5.append(["三、结构性建议"])
for txt in [
 "1) 双11预热广告全面加码：10月广告费$6.20万(占净收入7.9%)，较9月增长约34%，但净收入仅增7.7%、经营利润反降10.8%——投放增速显著快于收入转化，双11正式期须设ROI门槛。",
 "2) 消耗品类收入$20.3万居首但利润仅$198(0.1%)：NB-DB01由盈转亏、FW-80亏损扩大，低客单SKU在预热期被广告+履约双重挤压，建议双11对该类目做提价/捆绑/控投三件套。",
 "3) TikTok Shop US广告费率24.8%、ROAS仅4.0为全站点最差：服饰类广告分摊$3,800超其TikTok站净收入$3,046（费率125%）、配件类广告费率81.1%，建议暂停低效计划、达人投流向Amazon SP迁移。",
 "4) MercadoLibre MX连续亏损(-$3,570,-9.0%)：大件跨境尾程+关税侵蚀，建议MX站只保留轻小消耗品/洗护SKU，清退大件。",
 "5) 10月汇兑损益-$1,835：EUR/GBP/MXN结算汇率低于月均汇率，建议对非美站点应收加强月内结算与远期锁汇。",
 "6) 季节切换去化：BB-Rain雨具10月由盈转亏、SW-01睡袋销量环比下滑，Q4清库优先处理雨具/夏季品类。",
]:
    ws5.append([txt])
for col in "ABCDEFGH": ws5.column_dimensions[col].width = 16
ws5.column_dimensions["H"].width = 30; ws5.column_dimensions["I"].width = 60

wb.save(f"{BASE}/deliverables/2025年10月商品经营损益拆解分析.xlsx")
print("saved deliverable")
print("check: 分品类利润", [(c1, round(t['profit'])) for c1,t in cats])
print("check: 分站点利润", [(s, round(t['profit'])) for s,t in sorted(D['site_totals'].items(), key=lambda x:-x[1]['profit'])])
