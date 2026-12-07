#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""题 7705056266263416586 · 效果广告投放工作流/定义广告投放目标（棉朵品牌侧·黑五）
黑五窗口 2025-11-28~12-02（5天）；历史窗口 2025-09-01~10-31（60天）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
预算分配=历史广告归因GMV占比×总预算（取整至美元，尾差入最大campaign）；
ROAS目标=max(保本ROAS×1.30, 历史ROAS×0.90)；KPI由渠道CTR/CVR基准反推。
"""
import json, os, sys, math
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import wave59_ads as A
from xlsx_common import style_header, autowidth, write_title, wrap_all
import openpyxl

BASE = "/Users/pray/project/xpert/answers/7705056266263416586"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

TOTAL_BUDGET = 90000
BF_DAYS = 5
# cid, channel, sku, hist_spend(60d), hist_roas
CAMP = [
    ("C01","Amazon SP","BB-1000", 4200, 5.2),
    ("C02","Amazon SP","CS-200",  3100, 4.8),
    ("C03","Amazon SP","NB-DB01",5500, 4.2),
    ("C04","Amazon SP","BF-150", 2800, 5.0),
    ("C05","Amazon SP","BS-4P",  2400, 4.6),
    ("C06","Amazon SP","FM-02",  2600, 4.4),
    ("C07","TikTok Shop","BB-1000",6800,3.1),
    ("C08","TikTok Shop","NB-DB01",7200,3.4),
    ("C09","TikTok Shop","BF-150", 3900,3.6),
    ("C10","TikTok Shop","TK-100", 4600,2.9),
    ("C11","Google Shop","CS-200", 3300,3.9),
    ("C12","Google Shop","FM-02",  2900,3.7),
    ("C13","Google Shop","MP-60",  2200,4.1),
]
# 补齐历史漏斗：orders=gmv/price, clicks=orders/cvr_ch, impr=clicks/ctr_ch
def sku_info(sku):
    n,c,a,m,l = A.SKU_SUB[sku]
    return dict(name=n,cat=c,aov=a,margin=m,lc=l,role=A.SKU_ROLE[sku])

HIST=[]
for cid,ch,sku,spend,roas in CAMP:
    info=sku_info(sku); gmv=round(spend*roas)
    orders=max(1,round(gmv/info["aov"]))
    cb=A.CHANNEL_BENCH[ch]
    clicks=max(1,round(orders/cb["cvr"]))
    impr=max(1,round(clicks/cb["ctr"]))
    HIST.append(dict(cid=cid,ch=ch,sku=sku,**{k:info[k] for k in ("name","cat","aov","margin","role")},
                     spend=spend,gmv=gmv,orders=orders,clicks=clicks,impr=impr,hist_roas=roas))
tot_hist_gmv=sum(h["gmv"] for h in HIST)
tot_hist_spend=sum(h["spend"] for h in HIST)

# 预算分配：占比×总预算，取整至美元，尾差入GMV占比最高者
raw=[TOTAL_BUDGET*h["gmv"]/tot_hist_gmv for h in HIST]
budgets=[int(math.floor(x)) for x in raw]
resid=TOTAL_BUDGET-sum(budgets)
# 尾差按小数部分从大到小补1美元
order=sorted(range(len(HIST)),key=lambda i:-(raw[i]-budgets[i]))
for i in order[:resid]: budgets[i]+=1
assert sum(budgets)==TOTAL_BUDGET
for h,b in zip(HIST,budgets): h["budget"]=b

# ROAS目标与KPI推导
for h in HIST:
    be=A.be_roas(h["margin"])
    h["be_roas"]=round(be,3)
    h["roas_floor"]=round(be*1.30,3)
    h["hist_roas_x"]=round(h["hist_roas"]*0.90,3)
    h["target_roas"]=round(max(h["roas_floor"],h["hist_roas_x"]),2)
    cb=A.CHANNEL_BENCH[h["ch"]]
    h["gmv_target"]=round(h["budget"]*h["target_roas"],2)
    h["orders_target"]=round(h["gmv_target"]/h["aov"],1)
    h["cpa"]=round(h["budget"]/h["orders_target"],2) if h["orders_target"] else None
    h["clicks_target"]=round(h["orders_target"]/cb["cvr"],1)
    h["impr_target"]=round(h["clicks_target"]/cb["ctr"],0)

tot_budget=sum(h["budget"] for h in HIST)
tot_gmv_t=sum(h["gmv_target"] for h in HIST)
tot_orders_t=sum(h["orders_target"] for h in HIST)
tot_clicks_t=sum(h["clicks_target"] for h in HIST)
tot_impr_t=sum(h["impr_target"] for h in HIST)

# ============================================================
# 附件01 黑五投放任务书与预算
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="黑五任务书"
write_title(ws,"棉朵BloomBaby · 黑五广告投放目标定义任务书（2025-11-01发布）",6)
ws.append(["项目","内容"]); style_header(ws,2,2)
for a,b in [
    ("任务名称","2025黑五（Black Friday）效果广告投放目标定义"),
    ("投放窗口","2025-11-28~12-02，共5天"),
    ("历史参照窗口","2025-09-01~10-31，共60天"),
    ("广告总预算","90,000 USD（5天合计）"),
    ("日均预算","18,000 USD/天"),
    ("投放渠道","Amazon US SP、TikTok Shop US、Google Shopping"),
    ("投放目标类型","拉新获客/复购召回/销量转化（按SKU角色映射，见附件05）"),
    ("核心交付","《黑五广告投放目标定义表》：逐campaign的目标类型/预算/ROAS/CPA/GMV/订单/点击/曝光目标"),
    ("合规要求","母婴类目广告须符合平台广告政策：禁止绝对化用语（最/第一/100%）、禁止医疗功效宣称、价格须为活动到手价"),
]:
    ws.append([a,b])
autowidth(ws,[18,100]); wrap_all(ws,2)
ws2=wb.create_sheet("约束与审批")
ws2.append(["约束编号","约束项","阈值/条件","说明"]); style_header(ws2,2,4)
for r in [
    ("C-01","单campaign预算上限","≤20,000 USD","超出部分不再分配，计入机动金"),
    ("C-02","单campaign预算下限","≥2,000 USD","低于下限的campaign不启用"),
    ("C-03","ROAS目标下限","≥保本ROAS×1.30","保本ROAS=1/毛利率，见附件05 R-02"),
    ("C-04","目标GMV合计","=Σ预算×目标ROAS","用于大促GMV盘子预估"),
    ("C-05","库存约束","目标订单对应库存须可支撑","大件SKU按可售库存天数校验（见SKU表库龄）"),
    ("C-06","审批","广告总监+财务联签","目标定义表经审批后方可下发投放"),
]:
    ws2.append(list(r))
autowidth(ws2,[12,22,30,60]); wrap_all(ws2,3)
wb.save(os.path.join(ATT,"附件01_黑五投放任务书与预算.xlsx")); print("att01")

# ============================================================
# 附件02 历史投放表现（60天）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="历史投放表现"
write_title(ws,"棉朵BloomBaby · 分campaign历史投放表现（2025-09-01~10-31，60天）",11)
ws.append(["campaign ID","渠道","SKU编码","商品名称","类目","目标类型","广告花费(USD)","广告归因GMV(USD)","曝光PV","点击PV","订单数","历史ROAS"])
style_header(ws,2,12)
for h in HIST:
    ws.append([h["cid"],h["ch"],h["sku"],h["name"],h["cat"],h["role"],
               f"{h['spend']:,}",f"{h['gmv']:,}",f"{h['impr']:,}",f"{h['clicks']:,}",f"{h['orders']:,}",f"{h['hist_roas']:.2f}"])
ws.append(["合计","—","—","—","—","—",f"{tot_hist_spend:,}",f"{tot_hist_gmv:,}",
           f"{sum(h['impr'] for h in HIST):,}",f"{sum(h['clicks'] for h in HIST):,}",
           f"{sum(h['orders'] for h in HIST):,}",f"{tot_hist_gmv/tot_hist_spend:.2f}"])
autowidth(ws,[12,12,10,20,14,10,14,17,13,12,10,11]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["字段","口径"]); style_header(ws2,1,2)
for a,b in [
    ("历史窗口","2025-09-01~10-31共60天"),
    ("广告归因GMV","平台归因口径下广告触达产生的成交GMV（USD）"),
    ("历史ROAS","广告归因GMV/广告花费（已列示，供参考）"),
    ("曝光/点击/订单","对应60天窗口合计；CTR=点击/曝光、CVR=订单/点击"),
    ("目标类型","按SKU角色预映射（附件05），仅作分组统计"),
]:
    ws2.append([a,b])
autowidth(ws2,[20,100]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_历史投放表现.xlsx")); print("att02")

# ============================================================
# 附件03 在售SKU与毛利
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="SKU与毛利"
write_title(ws,"棉朵BloomBaby · 黑五投放SKU清单与毛利参数（2025-10-31快照）",9)
ws.append(["SKU编码","商品名称","类目","生命周期","建议零售价(USD·AOV基准)","毛利率目标","保本ROAS(=1/毛利率)","库龄风险","目标类型"])
style_header(ws,2,9)
for h in HIST:
    seen=set()
    if h["sku"] in seen: continue
    seen.add(h["sku"])
for sku in dict.fromkeys(h["sku"] for h in HIST):
    info=sku_info(sku)
    ws.append([sku,info["name"],info["cat"],info["lc"],f"{info['aov']:.1f}",f"{info['margin']:.2f}",
               f"{A.be_roas(info['margin']):.3f}","低",info["role"]])
# 去重后重写
ws.delete_rows(3,ws.max_row); seen=set()
for sku in dict.fromkeys(h["sku"] for h in HIST):
    if sku in seen: continue
    seen.add(sku); info=sku_info(sku)
    ws.append([sku,info["name"],info["cat"],info["lc"],f"{info['aov']:.1f}",f"{info['margin']:.2f}",
               f"{A.be_roas(info['margin']):.3f}","低",info["role"]])
autowidth(ws,[10,20,14,10,22,12,20,10,10]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
    ("AOV基准","建议零售价作为单均价基准（大部分SKU按件销售；耗材按最小售卖单位）"),
    ("保本ROAS","=1/毛利率目标；广告归因GMV×毛利率=广告花费时的临界ROAS"),
    ("毛利率","含采购+头程+平台佣金后的目标毛利率（SKU总表口径）"),
    ("目标类型","SKU角色映射：大件出行→拉新获客；高频耗材→复购召回；中低客单连带品→销量转化"),
]:
    ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件03_在售SKU与毛利.xlsx")); print("att03")

# ============================================================
# 附件04 渠道能力与投放基准
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="渠道能力基准"
write_title(ws,"棉朵BloomBaby · 广告渠道能力基准（2025Q3实测中位数）",6)
ws.append(["渠道","广告产品","CTR基准(点击/曝光)","CVR基准(订单/点击)","适用目标类型","备注"])
style_header(ws,2,6)
for ch,b in A.CHANNEL_BENCH.items():
    ws.append([ch,"搜索/信息流/比价","—", "—", "—", b["note"]])
ws.delete_rows(3,ws.max_row)
for ch,b in A.CHANNEL_BENCH.items():
    ws.append([ch,{"Amazon SP":"Sponsored Products","TikTok Shop":"TikTok Shop Ads","Google Shop":"Google Shopping"}[ch],
               f"{b['ctr']*100:.2f}%",f"{b['cvr']*100:.1f}%","全部","基准=2025Q3该渠道分campaign中位数"])
autowidth(ws,[14,20,20,20,14,44]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
    ("CTR基准","点击PV/曝光PV；Amazon SP 0.35%、TikTok Shop 1.80%、Google Shopping 0.90%"),
    ("CVR基准","订单数/点击PV；Amazon SP 12.0%、TikTok Shop 2.8%、Google Shopping 4.5%"),
    ("用途","用于由预算反推目标点击/曝光（KPI推导），不用于历史复盘"),
    ("基准来源","2025Q3平台分campaign实测中位数，黑五档期竞争加剧时实际值可能下浮"),
]:
    ws2.append([a,b])
autowidth(ws2,[14,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件04_渠道能力与投放基准.xlsx")); print("att04")

# ============================================================
# 附件05 投放目标定义规则
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="目标定义规则"
write_title(ws,"投放目标定义规则 R-01~06（2025-10-20版）",5)
ws.append(["规则编号","规则项","定义/公式","说明"]); style_header(ws,2,4)
for r in [
    ("R-01","预算分配","预算_i=总预算×(campaign_i历史广告归因GMV/Σ历史广告归因GMV)，取整至美元，尾差按小数部分从大到小补至合计=总预算","历史窗口2025-09-01~10-31；单campaign预算须满足C-01/C-02上下限"),
    ("R-02","ROAS目标","目标ROAS_i=max(保本ROAS_i×1.30, 历史ROAS_i×0.90)；保本ROAS=1/毛利率","须≥保本ROAS×1.30以保证大促期利润覆盖"),
    ("R-03","目标GMV","目标GMV_i=预算_i×目标ROAS_i","用于大促GMV盘子预估"),
    ("R-04","目标订单","目标订单_i=目标GMV_i/AOV_i；AOV=建议零售价","单均价基准见附件03"),
    ("R-05","目标CPA","目标CPA_i=预算_i/目标订单_i=AOV_i/目标ROAS_i","点击成本上限参考"),
    ("R-06","目标点击/曝光","目标点击_i=目标订单_i/渠道CVR基准；目标曝光_i=目标点击_i/渠道CTR基准","渠道基准见附件04"),
]:
    ws.append(list(r))
autowidth(ws,[10,14,70,50]); wrap_all(ws,3)
ws2=wb.create_sheet("目标类型与合规")
ws2.append(["目标类型","适用SKU角色","策略要点","合规注意"]); style_header(ws2,1,4)
for t,desc in A.OBJECTIVE_MAP.items():
    ws2.append([t,desc,"—","—"])
ws2.delete_rows(3,ws2.max_row)
for t in ["拉新获客","复购召回","销量转化"]:
    note={"拉新获客":"高客单决策周期长，素材侧重场景教育与信任背书","复购召回":"老客定向+优惠券召回，素材侧重复购利益点","销量转化":"大促冲量，素材侧重价格锚点与限时利益"}[t]
    comp="禁止绝对化用语；价格须为活动到手价；母婴类目禁医疗功效宣称"
    ws2.append([t,A.OBJECTIVE_MAP[t],note,comp])
autowidth(ws2,[12,44,50,50]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件05_投放目标定义规则.xlsx")); print("att05")

# ============================================================
# deliverable 《黑五广告投放目标定义表.xlsx》
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="投放目标定义表"
write_title(ws,"棉朵BloomBaby · 黑五广告投放目标定义表（窗口2025-11-28~12-02，预算90,000 USD）",18)
hdr=["campaign ID","渠道","SKU编码","商品名称","目标类型","预算(USD)","目标ROAS","目标CPA(USD)","目标GMV(USD)","目标订单","目标点击","目标曝光","历史ROAS","历史GMV(60d)","策略要点"]
ws.append(hdr); style_header(ws,2,len(hdr))
STRAT={"拉新获客":"场景教育+信任背书，抢占高客单首单","复购召回":"老客召回+优惠券，大促囤货","销量转化":"价格锚点+限时利益，冲量"}
for h in sorted(HIST,key=lambda x:-x["budget"]):
    ws.append([h["cid"],h["ch"],h["sku"],h["name"],h["role"],f"{h['budget']:,}",
               f"{h['target_roas']:.2f}",f"{h['cpa']:.2f}",f"{h['gmv_target']:,.0f}",
               f"{h['orders_target']:,.0f}",f"{h['clicks_target']:,.0f}",f"{h['impr_target']:,.0f}",
               f"{h['hist_roas']:.2f}",f"{h['gmv']:,}",STRAT[h["role"]]])
ws.append([])
ws.append(["合计","—","—","—","—",f"{tot_budget:,}","加权","—",f"{tot_gmv_t:,.0f}",
           f"{tot_orders_t:,.0f}",f"{tot_clicks_t:,.0f}",f"{tot_impr_t:,.0f}",
           f"{tot_hist_gmv/tot_hist_spend:.2f}",f"{tot_hist_gmv:,}","—"])
for c in ws[ws.max_row]: c.font=openpyxl.styles.Font(bold=True)
autowidth(ws,[11,12,9,18,10,11,10,12,13,10,11,12,10,14,34]); wrap_all(ws,3)

ws2=wb.create_sheet("预算分配与KPI推导")
write_title(ws2,"预算分配与KPI推导说明",6)
ws2.append(["项目","数值/公式","说明"]); style_header(ws2,2,3)
ws2.append(["总预算","90,000 USD","黑五5天合计，日均18,000"])
ws2.append(["分配规则","预算_i=90000×campaign_i历史GMV占比","历史窗口60天；取整至美元，尾差入占比最高campaign"])
ws2.append(["ROAS目标","max(保本ROAS×1.30,历史ROAS×0.90)","保本ROAS=1/毛利率"])
ws2.append(["目标GMV","预算×目标ROAS","合计预估GMV"])
ws2.append(["目标订单","目标GMV/AOV","AOV=建议零售价"])
ws2.append(["目标CPA","预算/目标订单=AOV/目标ROAS","—"])
ws2.append(["目标点击","目标订单/渠道CVR基准","Amazon12%/TikTok2.8%/Google4.5%"])
ws2.append(["目标曝光","目标点击/渠道CTR基准","Amazon0.35%/TikTok1.8%/Google0.9%"])
autowidth(ws2,[14,50,60]); wrap_all(ws2,3)
ws3=wb.create_sheet("目标类型汇总")
write_title(ws3,"按目标类型汇总",6)
ws3.append(["目标类型","campaign数","预算合计(USD)","预算占比","目标GMV合计(USD)","目标订单合计"]); style_header(ws3,2,6)
for t in ["拉新获客","复购召回","销量转化"]:
    mem=[h for h in HIST if h["role"]==t]
    b=sum(h["budget"] for h in mem); g=sum(h["gmv_target"] for h in mem); o=sum(h["orders_target"] for h in mem)
    ws3.append([t,len(mem),f"{b:,}",f"{b/tot_budget*100:.1f}%",f"{g:,.0f}",f"{o:,.0f}"])
ws3.append(["合计",len(HIST),f"{tot_budget:,}","100.0%",f"{tot_gmv_t:,.0f}",f"{tot_orders_t:,.0f}"])
for c in ws3[ws3.max_row]: c.font=openpyxl.styles.Font(bold=True)
autowidth(ws3,[12,10,16,10,20,14]); wrap_all(ws3,3)
ws4=wb.create_sheet("口径说明")
ws4.append(["说明项","内容"]); style_header(ws4,1,2)
for a,b in [
    ("窗口","黑五2025-11-28~12-02共5天；历史2025-09-01~10-31共60天"),
    ("目标类型","按SKU角色映射：大件出行→拉新获客；高频耗材→复购召回；中低客单连带品→销量转化"),
    ("ROAS目标","max(保本ROAS×1.30,历史ROAS×0.90)；保本ROAS=1/毛利率，须保证大促期利润"),
    ("KPI反推","目标点击=目标订单/渠道CVR基准；目标曝光=目标点击/渠道CTR基准；渠道基准为2025Q3中位数"),
    ("合规","母婴类目禁绝对化用语/医疗功效宣称；价格须为活动到手价"),
]:
    ws4.append([a,b])
autowidth(ws4,[14,110]); wrap_all(ws4,2)
wb.save(os.path.join(DEL,"黑五广告投放目标定义表.xlsx")); print("deliverable done")

# derived.json
derived={
 "window":"2025-11-28~12-02","hist_window":"2025-09-01~10-31","total_budget":tot_budget,
 "totals":{"gmv":tot_gmv_t,"orders":tot_orders_t,"clicks":tot_clicks_t,"impr":tot_impr_t,
           "hist_gmv":tot_hist_gmv,"hist_spend":tot_hist_spend,"hist_roas":tot_hist_gmv/tot_hist_spend},
 "campaigns":[{k:h[k] for k in ["cid","ch","sku","name","role","budget","target_roas","be_roas","roas_floor",
     "hist_roas_x","gmv_target","orders_target","cpa","clicks_target","impr_target","hist_roas","gmv","spend","aov","margin"]} for h in HIST],
}
json.dump(derived,open(os.path.join(TMP,"derived.json"),"w"),ensure_ascii=False,indent=1,default=str)
print("derived.json written; campaigns:",len(HIST))
