#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""题 7705056553498545939 · 效果广告投放工作流/定义广告投放目标（棉朵品牌侧·开学季单品）
单品聚焦：FM-02 辅食料理机（开学季/辅食场景）。窗口 2026-02-01~03-15（43天），
分预热/上新/峰值三阶段；3渠道(Amazon SP/TikTok Shop/Google Shop)×3阶段=9个投放单元。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
预算=42,000 USD；渠道预算按历史广告归因GMV占比；阶段权重20%/35%/45%；
ROAS目标=max(保本ROAS×1.30,渠道历史ROAS×0.90)；KPI由渠道CTR/CVR基准反推。
"""
import json, os, sys, math
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import wave59_ads as A
from xlsx_common import style_header, autowidth, write_title, wrap_all
import openpyxl

BASE = "/Users/pray/project/xpert/answers/7705056553498545939"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SKU = "FM-02"
info = A.SKU_SUB[SKU]  # (name,cat,aov,margin,lc)
NAME, CAT, AOV, MARGIN, LC = info
TOTAL_BUDGET = 42000
PHASES = [("P1","预热期","2026-02-01~02-14","20%"),("P2","上新/开售期","2026-02-15~02-28","35%"),("P3","峰值期","2026-03-01~03-15","45%")]
PHASE_RATIO = [0.20,0.35,0.45]
# 渠道历史（90天，单品FM-02）：channel -> (spend, gmv)
CH_HIST = {
    "Amazon SP":   (8500, 34000),
    "TikTok Shop": (6200, 19840),
    "Google Shop": (4800, 17760),
}
# 渠道新客占比基准（开学季新客军团口径）
CH_NEW = {"Amazon SP":0.45,"TikTok Shop":0.65,"Google Shop":0.55}
CH_OBJECTIVE = {"Amazon SP":"销量转化·防御","TikTok Shop":"拉新获客·种草","Google Shop":"比价转化·收割"}

tot_hist_gmv=sum(g for _,g in CH_HIST.values()); tot_hist_spend=sum(s for s,_ in CH_HIST.values())
# 渠道预算：占比×42000，取整至美元，尾差入占比最高
raw={ch:TOTAL_BUDGET*g/tot_hist_gmv for ch,(s,g) in CH_HIST.items()}
bud={ch:int(math.floor(v)) for ch,v in raw.items()}
resid=TOTAL_BUDGET-sum(bud.values())
for ch in sorted(raw,key=lambda c:-raw[c])[:resid]: bud[ch]+=1
assert sum(bud.values())==TOTAL_BUDGET
# 渠道ROAS目标=max(保本×1.30,历史ROAS×0.90)
be=A.be_roas(MARGIN)
CH_ROAS={}
for ch,(s,g) in CH_HIST.items():
    hist_roas=g/s
    CH_ROAS[ch]=round(max(be*1.30,hist_roas*0.90),2)
# 阶段预算：渠道预算×阶段权重，取整，尾差入P3
UNITS=[]
for ch in ["Amazon SP","TikTok Shop","Google Shop"]:
    praw=[bud[ch]*r for r in PHASE_RATIO]
    pb=[int(math.floor(x)) for x in praw]
    r2=bud[ch]-sum(pb); pb[2]+=r2  # 尾差入峰值期
    assert sum(pb)==bud[ch]
    for (pid,pname,pwin,_),pbudget in zip(PHASES,pb):
        cb=A.CHANNEL_BENCH[ch]
        roas=CH_ROAS[ch]
        gmv=pbudget*roas
        orders=gmv/AOV
        new_orders=orders*CH_NEW[ch]
        clicks=orders/cb["cvr"]
        impr=clicks/cb["ctr"]
        cpa=pbudget/orders
        UNITS.append(dict(pid=pid,pname=pname,pwin=pwin,ch=ch,budget=pbudget,roas=roas,
                          gmv=gmv,orders=orders,new_orders=new_orders,cpa=cpa,clicks=clicks,impr=impr,
                          objective=CH_OBJECTIVE[ch]))
TOT={k:sum(u[k] for u in UNITS) for k in ["budget","gmv","orders","new_orders","clicks","impr"]}

# ============================================================
# 附件01 开学季单品投放任务书
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="开学季任务书"
write_title(ws,"棉朵BloomBaby · 开学季单品广告投放目标定义任务书（2026-01-05发布）",6)
ws.append(["项目","内容"]); style_header(ws,2,2)
for a,b in [
    ("任务名称","2026开学季 FM-02辅食料理机 单品广告投放目标定义"),
    ("投放窗口","2026-02-01~03-15，共43天"),
    ("阶段划分","P1预热期02-01~02-14(14天)/P2上新开售期02-15~02-28(14天)/P3峰值期03-01~03-15(15天)"),
    ("广告总预算","42,000 USD（43天合计）"),
    ("投放渠道","Amazon SP US、TikTok Shop US、Google Shopping"),
    ("投放单品","FM-02 辅食料理机（建议零售价69 USD，毛利率50%）"),
    ("核心目标","开学季新客军团获客：以新客订单占比为核心北极星指标，兼顾GMV与ROAS"),
    ("核心交付","《开学季FM-02广告投放目标定义表》：渠道×阶段9个投放单元的预算/ROAS/GMV/订单/新客/点击/曝光目标"),
    ("合规要求","母婴类目广告须符合平台广告政策：禁止绝对化用语、禁止医疗功效宣称（辅食机不得宣称治疗/改善疾病）、价格须为活动到手价"),
]:
    ws.append([a,b])
autowidth(ws,[18,110]); wrap_all(ws,2)
ws2=wb.create_sheet("约束与审批")
ws2.append(["约束编号","约束项","阈值/条件","说明"]); style_header(ws2,2,4)
for r in [
    ("C-01","单渠道预算","按历史归因GMV占比分配后取整至美元","合计=42,000 USD"),
    ("C-02","阶段预算权重","预热20%/上新35%/峰值45%","峰值期权重最高"),
    ("C-03","ROAS目标下限","≥保本ROAS×1.30","保本ROAS=1/毛利率=2.00"),
    ("C-04","新客目标","新客订单=目标订单×渠道新客占比基准","开学季新客军团口径"),
    ("C-05","库存约束","目标订单对应可售库存须可支撑","FM-02成长期，需核对FBA可售天数"),
    ("C-06","审批","广告总监+品牌负责人联签","目标定义表审批后下发"),
]:
    ws2.append(list(r))
autowidth(ws2,[12,22,34,56]); wrap_all(ws2,3)
wb.save(os.path.join(ATT,"附件01_开学季单品投放任务书.xlsx")); print("att01")

# ============================================================
# 附件02 单品历史投放表现（90天）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="单品历史投放"
write_title(ws,"棉朵BloomBaby · FM-02辅食料理机 分渠道历史投放表现（2025-10-03~12-31，90天）",10)
ws.append(["渠道","广告产品","广告花费(USD)","广告归因GMV(USD)","曝光PV","点击PV","订单数","新客订单数","历史ROAS","历史新客占比"])
style_header(ws,2,10)
# 历史漏斗按渠道基准生成
for ch,(s,g) in CH_HIST.items():
    cb=A.CHANNEL_BENCH[ch]
    orders=round(g/AOV); clicks=round(orders/cb["cvr"]); impr=round(clicks/cb["ctr"])
    newo=round(orders*CH_NEW[ch]); hroas=g/s
    ws.append([ch,{"Amazon SP":"Sponsored Products","TikTok Shop":"TikTok Shop Ads","Google Shop":"Google Shopping"}[ch],
               f"{s:,}",f"{g:,}",f"{impr:,}",f"{clicks:,}",f"{orders:,}",f"{newo:,}",f"{hroas:.2f}",f"{CH_NEW[ch]*100:.0f}%"])
ws.append(["合计","—",f"{tot_hist_spend:,}",f"{tot_hist_gmv:,}",
           f"{sum(round(CH_HIST[c][1]/AOV/A.CHANNEL_BENCH[c]['cvr']/A.CHANNEL_BENCH[c]['ctr']) for c in CH_HIST):,}",
           "—","—","—",f"{tot_hist_gmv/tot_hist_spend:.2f}","—"])
autowidth(ws,[13,22,14,17,13,11,10,12,11,14]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["字段","口径"]); style_header(ws2,1,2)
for a,b in [
    ("历史窗口","2025-10-03~12-31共90天"),
    ("广告归因GMV","平台归因口径下FM-02广告触达成交GMV（USD）"),
    ("历史ROAS","广告归因GMV/广告花费"),
    ("新客订单数","近12个月无该SKU成交买家首单；新客占比=新客订单/订单"),
    ("渠道新客占比基准","Amazon45%/TikTok65%/Google55%，开学季新客军团口径（附件05）"),
]:
    ws2.append([a,b])
autowidth(ws2,[20,100]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_单品历史投放表现.xlsx")); print("att02")

# ============================================================
# 附件03 单品与毛利参数
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="单品参数"
write_title(ws,"棉朵BloomBaby · FM-02辅食料理机 单品参数（2025-12-31快照）",7)
ws.append(["SKU编码","商品名称","类目","生命周期","建议零售价(USD·AOV)","毛利率目标","保本ROAS(=1/毛利率)","目标类型"])
style_header(ws,2,8)
ws.append([SKU,NAME,CAT,LC,f"{AOV:.1f}",f"{MARGIN:.2f}",f"{be:.3f}","拉新获客"])
# 补充连带/配套SKU参考（不投放，仅供连带参考）
ws.append([])
ws.append(["配套连带SKU（不单独投放）","商品名称","建议零售价(USD)","毛利率","说明","","",""])
style_header(ws,ws.max_row,8)
for sku,nm,pr,mg,note in [("SC-250","吸管杯250ml",12.9,0.52,"辅食机高频连带"),
                          ("BF-150","防胀气奶瓶150ml",8.9,0.54,"喂养场景连带"),
                          ("MP-60","隔尿床笠60×80",10.9,0.53,"辅食期用品连带")]:
    ws.append([sku,nm,f"{pr:.1f}",f"{mg:.2f}",note,"","",""])
autowidth(ws,[14,22,14,10,22,12,20,12]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
    ("AOV","建议零售价69 USD作为单均价基准（辅食机按件销售，含基础配件）"),
    ("保本ROAS","=1/毛利率=1/0.50=2.00；广告归因GMV×50%=广告花费的临界"),
    ("目标类型","开学季单品以拉新获客为主目标，康复辅助定位"),
    ("连带SKU","SC-250/BF-150/MP-60为高频连带，不单独投放，素材可做连带装"),
]:
    ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件03_单品与毛利参数.xlsx")); print("att03")

# ============================================================
# 附件04 渠道能力与投放基准
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="渠道能力基准"
write_title(ws,"棉朵BloomBaby · 广告渠道能力基准（2025Q3实测中位数）",7)
ws.append(["渠道","广告产品","CTR基准(点击/曝光)","CVR基准(订单/点击)","新客占比基准","渠道角色","备注"])
style_header(ws,2,7)
for ch,b in A.CHANNEL_BENCH.items():
    ws.append([ch,{"Amazon SP":"Sponsored Products","TikTok Shop":"TikTok Shop Ads","Google Shop":"Google Shopping"}[ch],
               f"{b['ctr']*100:.2f}%",f"{b['cvr']*100:.1f}%",f"{CH_NEW[ch]*100:.0f}%",
               CH_OBJECTIVE[ch],b["note"]])
autowidth(ws,[13,22,20,20,16,20,40]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
    ("CTR/CVR基准","2025Q3该渠道分campaign实测中位数；用于KPI漏斗反推"),
    ("新客占比基准","开学季新客军团口径：该渠道广告订单中新客占比基准"),
    ("渠道角色","Amazon=销量转化防御；TikTok=拉新获客种草；Google=比价转化收割"),
]:
    ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件04_渠道能力与投放基准.xlsx")); print("att04")

# ============================================================
# 附件05 投放目标定义规则
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="目标定义规则"
write_title(ws,"开学季单品投放目标定义规则 S-01~07（2026-01-05版）",5)
ws.append(["规则编号","规则项","定义/公式","说明"]); style_header(ws,2,4)
for r in [
    ("S-01","渠道预算","渠道预算_i=总预算×(渠道_i历史广告归因GMV/Σ历史广告归因GMV)，取整至美元，尾差入占比最高渠道","历史窗口90天"),
    ("S-02","阶段预算","阶段预算=渠道预算×阶段权重(预热20%/上新35%/峰值45%)，取整至美元，尾差入峰值期","每渠道独立取整"),
    ("S-03","ROAS目标","渠道目标ROAS=max(保本ROAS×1.30,渠道历史ROAS×0.90)","保本ROAS=1/毛利率=2.00；同渠道三阶段ROAS一致"),
    ("S-04","目标GMV","阶段GMV=阶段预算×渠道目标ROAS","—"),
    ("S-05","目标订单","阶段订单=阶段GMV/AOV(69 USD)","—"),
    ("S-06","目标新客","阶段新客订单=阶段订单×渠道新客占比基准","开学季新客军团核心指标"),
    ("S-07","目标点击/曝光","阶段点击=阶段订单/渠道CVR基准；阶段曝光=阶段点击/渠道CTR基准","渠道基准见附件04"),
    ("S-08","目标CPA","阶段CPA=阶段预算/阶段订单=AOV/渠道目标ROAS","—"),
]:
    ws.append(list(r))
autowidth(ws,[10,16,64,50]); wrap_all(ws,3)
ws2=wb.create_sheet("目标类型与合规")
ws2.append(["项目","内容"]); style_header(ws2,1,2)
for a,b in [
    ("主目标类型","拉新获客（开学季新客军团）"),
    ("渠道新客占比基准","Amazon SP 45%/TikTok Shop 65%/Google Shopping 55%"),
    ("阶段策略","P1预热种草建认知（低预算高曝光）；P2开售冲量；P3峰值收割转化"),
    ("合规红线","禁绝对化用语；禁医疗/功效宣称；价格须为活动到手价；辅食机不得宣称治疗疾病"),
    ("连带策略","素材可搭配SC-250/BF-150/MP-60连带装，提升客单"),
]:
    ws2.append([a,b])
autowidth(ws2,[18,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件05_投放目标定义规则.xlsx")); print("att05")

# ============================================================
# deliverable 《开学季FM-02广告投放目标定义表.xlsx》
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="投放目标定义表"
write_title(ws,"棉朵BloomBaby · 开学季FM-02广告投放目标定义表（2026-02-01~03-15，预算42,000 USD）",20)
hdr=["投放单元","渠道","阶段","阶段窗口","渠道角色","预算(USD)","目标ROAS","目标CPA(USD)","目标GMV(USD)","目标订单","目标新客订单","目标点击","目标曝光","策略要点"]
ws.append(hdr); style_header(ws,2,len(hdr))
STRAT={"P1":"种草建认知，测素材与受众，低预算高曝光","P2":"开售冲量，优惠券+达人内容共振","P3":"峰值收割，retargeting+加购挽回"}
for u in sorted(UNITS,key=lambda x:(["Amazon SP","TikTok Shop","Google Shop"].index(x["ch"]),x["pid"])):
    ws.append([f"{u['ch'][:2]}-{u['pid']}",u["ch"],u["pid"]+u["pname"],u["pwin"],u["objective"],
               f"{u['budget']:,}",f"{u['roas']:.2f}",f"{u['cpa']:.2f}",f"{u['gmv']:,.0f}",
               f"{u['orders']:,.0f}",f"{u['new_orders']:,.0f}",f"{u['clicks']:,.0f}",f"{u['impr']:,.0f}",
               STRAT[u["pid"]]])
ws.append([])
ws.append(["合计","—","—","—","—",f"{TOT['budget']:,.0f}","加权","—",f"{TOT['gmv']:,.0f}",
           f"{TOT['orders']:,.0f}",f"{TOT['new_orders']:,.0f}",f"{TOT['clicks']:,.0f}",f"{TOT['impr']:,.0f}","—"])
for c in ws[ws.max_row]: c.font=openpyxl.styles.Font(bold=True)
autowidth(ws,[11,13,14,20,20,11,10,12,13,10,14,11,12,36]); wrap_all(ws,3)

ws2=wb.create_sheet("渠道汇总")
write_title(ws2,"渠道汇总",12)
ws2.append(["渠道","投放单元数","预算合计(USD)","预算占比","目标GMV(USD)","目标订单","目标新客订单","新客占比","目标ROAS","渠道角色"]); style_header(ws2,2,10)
for ch in ["Amazon SP","TikTok Shop","Google Shop"]:
    mem=[u for u in UNITS if u["ch"]==ch]
    b=sum(u["budget"] for u in mem); g=sum(u["gmv"] for u in mem); o=sum(u["orders"] for u in mem)
    no=sum(u["new_orders"] for u in mem)
    ws2.append([ch,len(mem),f"{b:,}",f"{b/TOT['budget']*100:.1f}%",f"{g:,.0f}",f"{o:,.0f}",
                f"{no:,.0f}",f"{no/o*100:.1f}%",f"{CH_ROAS[ch]:.2f}",CH_OBJECTIVE[ch]])
ws2.append(["合计",len(UNITS),f"{TOT['budget']:,.0f}","100.0%",f"{TOT['gmv']:,.0f}",f"{TOT['orders']:,.0f}",
            f"{TOT['new_orders']:,.0f}",f"{TOT['new_orders']/TOT['orders']*100:.1f}%","加权","—"])
for c in ws2[ws2.max_row]: c.font=openpyxl.styles.Font(bold=True)
autowidth(ws2,[13,12,15,10,14,11,14,10,11,22]); wrap_all(ws2,3)

ws3=wb.create_sheet("阶段汇总")
write_title(ws3,"阶段汇总",10)
ws3.append(["阶段","窗口","天数","预算合计(USD)","预算占比","目标GMV(USD)","目标订单","目标新客订单","阶段策略"]); style_header(ws3,2,9)
PDAYS={"P1":14,"P2":14,"P3":15}
for pid,pname,pwin,_ in PHASES:
    mem=[u for u in UNITS if u["pid"]==pid]
    b=sum(u["budget"] for u in mem); g=sum(u["gmv"] for u in mem); o=sum(u["orders"] for u in mem); no=sum(u["new_orders"] for u in mem)
    ws3.append([pid+pname,pwin,PDAYS[pid],f"{b:,}",f"{b/TOT['budget']*100:.1f}%",f"{g:,.0f}",
                f"{o:,.0f}",f"{no:,.0f}",STRAT[pid]])
ws3.append(["合计","2026-02-01~03-15",43,f"{TOT['budget']:,.0f}","100.0%",f"{TOT['gmv']:,.0f}",
            f"{TOT['orders']:,.0f}",f"{TOT['new_orders']:,.0f}","—"])
for c in ws3[ws3.max_row]: c.font=openpyxl.styles.Font(bold=True)
autowidth(ws3,[16,20,8,15,10,14,11,14,40]); wrap_all(ws3,3)

ws4=wb.create_sheet("口径说明")
ws4.append(["说明项","内容"]); style_header(ws4,1,2)
for a,b in [
    ("窗口","2026-02-01~03-15共43天；阶段P1预热14天/P2上新14天/P3峰值15天"),
    ("预算","总预算42,000 USD；渠道按历史归因GMV占比分配；阶段权重20%/35%/45%"),
    ("ROAS目标","max(保本ROAS×1.30,渠道历史ROAS×0.90)；保本ROAS=2.00；同渠道三阶段一致"),
    ("新客口径","新客订单=目标订单×渠道新客占比基准（Amazon45%/TikTok65%/Google55%）"),
    ("KPI反推","点击=订单/渠道CVR；曝光=点击/渠道CTR；渠道基准为2025Q3中位数"),
    ("合规","母婴类目禁绝对化用语/医疗功效宣称；辅食机不得宣称治疗疾病；价格须为活动到手价"),
]:
    ws4.append([a,b])
autowidth(ws4,[14,110]); wrap_all(ws4,2)
wb.save(os.path.join(DEL,"开学季FM-02广告投放目标定义表.xlsx")); print("deliverable done")

# derived.json
derived={
 "sku":SKU,"name":NAME,"window":"2026-02-01~03-15","total_budget":TOT["budget"],
 "totals":{k:round(TOT[k],1) for k in TOT},
 "channel_budget":bud,"channel_roas":CH_ROAS,"be_roas":be,
 "hist":{"spend":tot_hist_spend,"gmv":tot_hist_gmv,"roas":tot_hist_gmv/tot_hist_spend},
 "units":[{k:(round(u[k],2) if isinstance(u[k],float) else u[k]) for k in
          ["pid","pname","ch","budget","roas","gmv","orders","new_orders","cpa","clicks","impr","objective"]} for u in UNITS],
}
json.dump(derived,open(os.path.join(TMP,"derived.json"),"w"),ensure_ascii=False,indent=1,default=str)
print("derived.json written; units:",len(UNITS))
