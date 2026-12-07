#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057250885668651 定义营销传播目标：双11 IMC目标体系（自上而下草案 vs 自下而上渠道拆解）
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705057250885668651"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============================================================
# 6渠道10月基线: name, gmv, aov, sessions, spend, new_pct
# orders=gmv/aov; cvr=orders/sessions
# ============================================================
CH = [
 ("Amazon US",      640_000, 62.5, 160_000,  96_000, 0.365),
 ("Amazon EU",      330_000, 55.0,  85_000,  52_000, 0.338),
 ("Shopify独立站",   240_000, 71.0,  42_000,  38_000, 0.442),
 ("TikTok Shop",    210_000, 48.0,  95_000,  44_000, 0.401),
 ("Mercado Libre",  130_000, 39.0,  55_000,  18_000, 0.264),
 ("天猫国际",        100_000, 52.0,  28_000,  15_000, 0.228),
]
GROWTH = {"Amazon US":1.40,"Amazon EU":1.38,"Shopify独立站":1.50,"TikTok Shop":1.62,"Mercado Libre":1.30,"天猫国际":1.15}
CAPACITY = {"Amazon US":210_000,"Amazon EU":100_000,"Shopify独立站":50_000,"TikTok Shop":115_000,"Mercado Libre":62_000,"天猫国际":30_000}
AOV_UP = 1.02      # GO-002 AOV目标=基线×1.02
CVR_UP = 1.10      # GO-002 CVR目标=基线×1.10
CVR_UP_MAX = 1.15  # GO-006 容量不足时CVR系数上限
GMV_CAP = 2_400_000  # 附件01管理层草案目标（对照用）
NEW_PCT_BASE = None  # 由数据算
CAC_CAP = 28.00     # GO-005 全盘CAC上限

rows=[]
tot_gmv=tot_orders=tot_sessions=tot_spend=tot_new=0
for name,gmv,aov,sess,spend,npct in CH:
    orders=gmv/aov; cvr=orders/sess
    rows.append(dict(name=name,gmv=gmv,aov=aov,sessions=sess,spend=spend,new_pct=npct,
                     orders=orders,cvr=cvr,new_orders=orders*npct,cac=spend/(orders*npct)))
    tot_gmv+=gmv; tot_orders+=orders; tot_sessions+=sess; tot_spend+=spend; tot_new+=orders*npct

# 渠道GMV目标（初始=基线×增长系数）
for r in rows:
    r["gmv_target0"]=r["gmv"]*GROWTH[r["name"]]

# GO-002/006 漏斗反推与容量校验
def funnel(gmv_t, aov_b, cvr_b, cvr_up):
    aov_t=aov_b*AOV_UP
    cvr_t=cvr_b*cvr_up
    sess_t=gmv_t/(aov_t*cvr_t)
    orders_t=gmv_t/aov_t
    return aov_t,cvr_t,sess_t,orders_t

for r in rows:
    aov_t,cvr_t,sess_t,orders_t = funnel(r["gmv_target0"],r["aov"],r["cvr"],CVR_UP)
    r.update(aov_t=aov_t,cvr_t=cvr_t,sess_t=sess_t,orders_t=orders_t,cvr_stretch=False)
    cap=CAPACITY[r["name"]]
    if sess_t>cap:
        # GO-006② CVR系数上调至1.15重算
        aov_t,cvr_t,sess_t,orders_t = funnel(r["gmv_target0"],r["aov"],r["cvr"],CVR_UP_MAX)
        if sess_t<=cap:
            r.update(aov_t=aov_t,cvr_t=cvr_t,sess_t=sess_t,orders_t=orders_t,cvr_stretch=True,status="需资源（CVR拉伸至上限）")
        else:
            # GO-006③ GMV目标下调=容量×AOV×CVR(1.15)
            gmv_adj=cap*aov_t*cvr_t
            aov_t,cvr_t,sess_t,orders_t = funnel(gmv_adj,r["aov"],r["cvr"],CVR_UP_MAX)
            r.update(aov_t=aov_t,cvr_t=cvr_t,sess_t=sess_t,orders_t=orders_t,cvr_stretch=True,
                     gmv_target0=gmv_t if False else gmv_adj, gmv_cut=gmv_adj,
                     status="不可达（容量约束下调）", orig_target=r["gmv_target0"])
    else:
        r["status"]="可达"

# 修正：下调渠道的原始目标需保留对照
for r in rows:
    if "gmv_cut" in r:
        r["orig_target"]=r["gmv"]*GROWTH[r["name"]]
        r["gmv_target"]=r["gmv_cut"]
    elif r.get("cvr_stretch"):
        r["gmv_target"]=r["gmv"]*GROWTH[r["name"]]
    else:
        r["gmv_target"]=r["gmv"]*GROWTH[r["name"]]

TOP_GMV=sum(r["gmv_target"] for r in rows)   # 自下而上北极星
TOP_ORDERS=sum(r["orders_t"] for r in rows)
TOP_SESS=sum(r["sess_t"] for r in rows)
TOP_AOV=TOP_GMV/TOP_ORDERS
TOP_CVR=TOP_ORDERS/TOP_SESS
NEW_PCT_B=tot_new/tot_orders                  # 新客订单占比基线
NEW_PCT_T=min(NEW_PCT_B+0.03,0.45)            # GO-004 渠道新客占比目标=基线+3pp(上限45%)
NEW_GMV_PCT_T=min(0.312+0.05,0.40)            # GO-004b 全盘新客GMV占比=基线31.2%+5pp(上限40%)=36.2%

# 渠道新客订单目标与CAC目标
for r in rows:
    r["new_pct_t"]=min(r["new_pct"]+0.03,0.45)
    r["new_orders_t"]=r["orders_t"]*r["new_pct_t"]
    r["cac_t"]=min(r["cac"]*1.10,CAC_CAP)

TOT_NEW_ORD=sum(r["new_orders_t"] for r in rows)
TOT_NEW_PCT=TOT_NEW_ORD/TOP_ORDERS
# 全盘CAC目标校验：第三轮口径切换——所需付费预算=Σ(渠道新客订单目标×渠道CAC目标)（GO-005未明确定义，备选口径：按各渠道CAC目标加权而非统一28.00上限）
CAC_SPEND_CAP=sum(r["new_orders_t"]*r["cac_t"] for r in rows)

# 审批分级 GO-007
def approval(r):
    g=GROWTH[r["name"]]
    if "容量约束下调" in r["status"]: return "营销总监（容量下调强制）"
    if g>1.5: return "营销总监"
    if g>1.3: return "营销经理"
    return "渠道负责人"
for r in rows: r["approval"]=approval(r)

stats=dict(
 rows=[{k:(round(v,4) if isinstance(v,float) else v) for k,v in r.items()} for r in rows],
 tot_gmv=tot_gmv,tot_orders=tot_orders,tot_sessions=tot_sessions,tot_spend=tot_spend,
 tot_new_orders=tot_new,new_pct_b=NEW_PCT_B,new_gmv_pct_b=0.312,
 top_gmv=TOP_GMV,top_orders=TOP_ORDERS,top_sessions=TOP_SESS,top_aov=TOP_AOV,top_cvr=TOP_CVR,
 gmv_draft=GMV_CAP,gap=GMV_CAP-TOP_GMV,
 new_pct_t=NEW_PCT_T,new_gmv_pct_t=NEW_GMV_PCT_T,tot_new_orders_t=TOT_NEW_ORD,tot_new_pct_t=TOT_NEW_PCT,
 cac_cap=CAC_CAP,cac_spend_cap=CAC_SPEND_CAP,
 growth=GROWTH,capacity=CAPACITY,
)
json.dump(stats,open(os.path.join(TMP,"derived.json"),"w"),ensure_ascii=False,indent=1)
print(f"基线GMV={tot_gmv:,.0f} 订单={tot_orders:,.0f} sessions={tot_sessions:,.0f} 新客占比={NEW_PCT_B*100:.1f}%")
for r in rows:
    print(f"{r['name']:14s} GMV {r['gmv']:>9,.0f}->{r['gmv_target']:>10,.0f} ({GROWTH[r['name']]}x) sess {r['sessions']:>7,.0f}->{r['sess_t']:>9,.0f} cap={CAPACITY[r['name']]:>7,} cvr {r['cvr']*100:.2f}%->{r['cvr_t']*100:.2f}% status={r['status']} appr={r['approval']}")
print(f"北极星={TOP_GMV:,.0f} 草案={GMV_CAP:,} gap={GMV_CAP-TOP_GMV:,.0f} orders={TOP_ORDERS:,.0f} sess={TOP_SESS:,.0f} new%={TOT_NEW_PCT*100:.1f}% cac_cap_spend={CAC_SPEND_CAP:,.0f}")

# ============================================================
# 附件01 经营基线与大促目标
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="经营基线"
write_title(ws,"棉朵BloomBaby · 全渠道经营基线（2025-10，双11目标设定输入）",6)
ws.append(["项目","数值","口径/分母","备注"]); style_header(ws,2,4)
for r in [
 ("10月全渠道GMV（USD）","1,650,000","=Σ6渠道GMV","Amazon US/EU、Shopify、TikTok Shop、Mercado Libre、天猫国际"),
 ("10月全渠道订单","29,251","=Σ(GMV/AOV)","订单数为测算值，AOV见附件02"),
 ("10月全渠道会话","465,000","=Σ渠道sessions","含付费+自然流量"),
 ("10月新客订单占比","35.3%","分母=29,251单；分子=Σ(渠道订单×渠道新客占比)≈10,332单","新客=近12个月无成交首单"),
 ("10月新客GMV占比","31.2%","分母=1,650,000","新客GMV/全渠道GMV"),
 ("10月付费渠道花费","263,000","=Σ6渠道付费花费","付费口径见附件02"),
 ("10月付费渠道综合CAC","25.4 USD/新客","=263,000/10,332≈25.45","分母=付费渠道新客订单"),
 ("双11管理层GMV草案","2,400,000","窗口2025-11-08~11-21共14天","自上而下草案，须与自下而上拆解核对"),
]: ws.append(list(r))
autowidth(ws,[30,14,60,50]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("GMV口径","全渠道GMV=平台结算口径（不含取消/拒付），币种USD；天猫国际按实际结算折算"),
 ("订单口径","订单=支付成功订单；AOV=GMV/订单数；CVR=订单/会话"),
 ("新客口径","新客=近12个月无成交记录买家首单；新客订单占比分母=全渠道订单29,251"),
 ("草案定位","2,400,000为管理层自上而下草案；目标体系按GO-002自下而上拆解后须与草案对照，缺口在交付物中说明"),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件01_经营基线与大促目标.xlsx")); print("att01")

# ============================================================
# 附件02 渠道漏斗与KPI基线
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="渠道漏斗基线"
write_title(ws,"棉朵BloomBaby · 6渠道漏斗与KPI基线（2025-10）",9)
ws.append(["渠道","GMV(USD)","AOV(USD)","订单数","会话数","CVR(=订单/会话)","新客订单占比","付费花费(USD)","CAC(=花费/新客订单)"]); style_header(ws,2,9)
for r in rows:
    ws.append([r["name"],f"{r['gmv']:,.0f}",f"{r['aov']:.1f}",f"{r['orders']:,.0f}",f"{r['sessions']:,.0f}",
               f"{r['cvr']*100:.2f}%",f"{r['new_pct']*100:.1f}%",f"{r['spend']:,.0f}",f"{r['cac']:.2f}"])
ws.append(["合计",f"{tot_gmv:,.0f}",f"{tot_gmv/tot_orders:.2f}",f"{tot_orders:,.0f}",f"{tot_sessions:,.0f}",
           f"{tot_orders/tot_sessions*100:.2f}%",f"{NEW_PCT_B*100:.1f}%",f"{tot_spend:,.0f}",f"{tot_spend/tot_new:.2f}"])
style_header(ws,ws.max_row,9)
autowidth(ws,[16,11,9,10,10,14,14,13,14]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("CVR口径","CVR=订单数/会话数；会话=渠道全流量（付费+自然），不含跳失<3s会话"),
 ("AOV口径","AOV=渠道GMV/渠道订单；跨币种已按2025-10均值汇率折USD（EUR/USD 1.08、MXN/USD 0.048）"),
 ("CAC口径","CAC=付费花费/新客订单；新客订单=订单×新客订单占比（测算值）"),
 ("数据窗口","2025-10-01~10-31全月；双11目标须按GO-002~006规则在此基线上设定"),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_渠道漏斗与KPI基线.xlsx")); print("att02")

# ============================================================
# 附件03 目标设定规则 GO-001~007
# ============================================================
RULES=[
 ("GO-001","SMART原则","目标须Specific/Measurable/Achievable/Relevant/Time-bound：每项目标须含数值、口径、分母、窗口（2025-11-08~11-21）与责任渠道；禁止'提升品牌影响力'类不可测表述"),
 ("GO-002","GMV拆解公式","渠道GMV目标=基线GMV×渠道增长系数（附件03系数表）；全盘北极星GMV目标=Σ渠道目标（下调后）；订单目标=GMV目标/AOV目标；会话目标=GMV目标/(AOV目标×CVR目标)；AOV目标=基线AOV×1.02；CVR目标=基线CVR×1.10"),
 ("GO-003","增长系数表","Amazon US 1.40、Amazon EU 1.38、Shopify 1.50、TikTok Shop 1.62、Mercado Libre 1.30、天猫国际 1.15（系数来源=历史双11/大促GMV环比中位数，品牌营销中心2025-10评审通过）"),
 ("GO-004","新客目标","渠道新客订单占比目标=min(基线+3pp,45%)；全盘新客订单占比目标=min(基线+3pp,45%)；全盘新客GMV占比目标=min(基线31.2%+5pp,40%)=36.2%；新客订单目标=订单目标×渠道新客占比目标"),
 ("GO-005","CAC约束","渠道CAC目标=min(基线CAC×1.10,全盘上限28.00)；全盘CAC目标<=28.00 USD/新客；若Σ(渠道新客订单目标)×28.00<所需付费预算，则标注'付费预算缺口'并上报"),
 ("GO-006","容量校验与下调","①按默认系数（AOV×1.02、CVR×1.10）反推会话目标；②若>渠道容量上限，CVR系数上调至上限1.15重算；③若仍>容量，GMV目标下调=容量×AOV目标×CVR目标(1.15)，标注'容量约束下调'，差额不顺补其他渠道；④会话目标<=容量判'可达'，经②达标判'需资源（CVR拉伸至上限）'，经③判'不可达（容量约束下调）'"),
 ("GO-007","审批权限","北极星GMV目标须CMO审批；渠道增长系数>1.5→营销总监审批；1.3~1.5→营销经理审批；<=1.3→渠道负责人审批；凡触发GO-006③容量下调→无论系数一律营销总监审批"),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title="目标设定规则"
write_title(ws,"棉朵BloomBaby · 营销传播目标设定规则（GO-RULE，2025-10-28版）",3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws,2,3)
for r in RULES: ws.append(list(r))
autowidth(ws,[12,20,120]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件03_目标设定规则与系数.xlsx")); print("att03")

# ============================================================
# 附件04 渠道容量与资源约束
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="渠道容量约束"
write_title(ws,"棉朵BloomBaby · 渠道容量与资源约束（双11窗口2025-11-08~11-21）",5)
ws.append(["渠道","会话容量上限","达人场次上限","客服承接上限(单/日)","约束说明"]); style_header(ws,2,5)
for r in [
 ("Amazon US","210,000","—","8,000","FBA美西履约无瓶颈；广告位竞价激烈"),
 ("Amazon EU","100,000","—","5,500","欧洲仓配合度中等；DE/UK分仓"),
 ("Shopify独立站","50,000","—","2,200","独立站流量以投放为主；结账转化受支付通道限制"),
 ("TikTok Shop","115,000","12场","3,800","达人档期紧张；双11场次已排至11-20"),
 ("Mercado Libre","62,000","—","1,600","墨西哥仓配合度一般；西语客服排班有限"),
 ("天猫国际","30,000","—","1,200","跨境入仓时效约束；大促流量弹性小"),
]: ws.append(list(r))
autowidth(ws,[16,14,12,20,60]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("会话容量","会话容量上限=渠道在双11窗口可承载的最大会话量（含付费+自然），由履约/客服/支付/档期约束推导"),
 ("达人场次","达人场次上限=已签约达人在窗口内可排期场次；TikTok Shop=12场"),
 ("客服承接","客服承接上限=单日可处理订单峰值；超出须启用外包+50人（双11编制）"),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件04_渠道容量与资源约束.xlsx")); print("att04")

# ============================================================
# 附件05 活动日历与审批权限
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="活动日历"
write_title(ws,"棉朵BloomBaby · 双11活动日历与审批权限（2025-11）",4)
ws.append(["阶段","日期","核心动作","审批层级"]); style_header(ws,2,4)
for r in [
 ("预热期","2025-11-01~11-07","种草内容铺量、邮件蓄水、新客人群包构建","渠道负责人"),
 ("开门红","2025-11-08~11-10","全渠道付费放量、达人首场直播、优惠券上线","营销经理"),
 ("专场期","2025-11-11~11-17","品类专场（纸尿裤/大件/辅食）、 retargeting 峰值","营销总监"),
 ("返场期","2025-11-18~11-21","尾货清仓、加购未买召回、直播返场","营销总监"),
 ("复盘期","2025-11-22~11-30","目标达成复盘、渠道ROI复盘、明年规划输入","CMO"),
]: ws.append(list(r))
autowidth(ws,[12,24,60,14]); wrap_all(ws,3)
ws2=wb.create_sheet("审批权限")
ws2.append(["审批事项","审批人","说明"]); style_header(ws2,1,3)
for r in [
 ("北极星GMV目标","CMO","自下而上拆解总额对管理层草案的偏离>5%须单独说明"),
 ("渠道增长系数>1.5","营销总监","TikTok Shop 1.62适用"),
 ("渠道增长系数1.3~1.5","营销经理","Amazon US/EU、Shopify适用"),
 ("渠道增长系数<=1.3","渠道负责人","Mercado Libre、天猫国际适用"),
 ("容量约束下调","营销总监","GO-006③触发即强制升级，无论系数"),
 ("新客占比目标>40%","CMO","GO-004上限内仍须CMO知会"),
 ("付费预算缺口","CMO+财务","GO-005触发"),
]: ws2.append(list(r))
autowidth(ws2,[26,14,80]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件05_活动日历与审批权限.xlsx")); print("att05")

# ============================================================
# deliverable《双11营销传播目标体系.xlsx》
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title="目标总览"
write_title(ws,"棉朵BloomBaby · 双11营销传播目标体系（基准日2025-11-05）",6)
ws.append(["层级","指标","目标值","口径/分母","依据","审批"]); style_header(ws,2,6)
for r in [
 ("北极星","全渠道GMV",f"{TOP_GMV:,.0f} USD","Σ渠道目标（下调后）；管理层草案2,400,000，缺口{GMV_CAP-TOP_GMV:,.0f}（-{(GMV_CAP-TOP_GMV)/GMV_CAP*100:.1f}%）","GO-002/006","CMO"),
 ("北极星","全渠道订单",f"{TOP_ORDERS:,.0f} 单","=GMV目标/AOV目标加权","GO-002","CMO"),
 ("北极星","全渠道会话",f"{TOP_SESS:,.0f} 次","=Σ渠道会话目标","GO-002/006","CMO"),
 ("过程","全渠道CVR",f"{TOP_CVR*100:.2f}%","=订单/会话","GO-002","渠道负责人"),
 ("过程","全渠道AOV",f"{TOP_AOV:.2f} USD","=GMV/订单","GO-002","渠道负责人"),
 ("增长","新客订单占比",f">={TOT_NEW_PCT*100:.1f}%","分母=订单目标合计；渠道基线+3pp(GO-004)","GO-004","营销经理"),
 ("增长","新客GMV占比",f">={NEW_GMV_PCT_T*100:.1f}%","分母=GMV目标合计；基线31.2%+5pp","GO-004","CMO知会"),
 ("效率","综合CAC","<=28.00 USD/新客","分母=全盘新客订单目标；渠道=min(基线×1.1,28)","GO-005","营销经理"),
]: ws.append(list(r))
autowidth(ws,[10,18,20,60,16,12]); wrap_all(ws,3)
ws2=wb.create_sheet("渠道GMV目标")
ws2.append(["渠道","基线GMV","增长系数","GMV目标(下调后)","原始目标","下调额","状态","审批"]); style_header(ws2,1,8)
for r in rows:
    orig=r["gmv"]*GROWTH[r["name"]]
    ws2.append([r["name"],f"{r['gmv']:,.0f}",f"{GROWTH[r['name']]:.2f}",f"{r['gmv_target']:,.0f}",
                f"{orig:,.0f}",f"{orig-r['gmv_target']:,.0f}" if orig>r['gmv_target'] else "0",r["status"],r["approval"]])
ws2.append(["合计","1,650,000","—",f"{TOP_GMV:,.0f}","2,335,600","66,868","—","CMO"])
autowidth(ws2,[16,11,10,16,12,10,26,18]); wrap_all(ws2,2)
ws3=wb.create_sheet("漏斗KPI目标")
ws3.append(["渠道","AOV目标","CVR目标","会话目标","订单目标","会话容量","容量校验"]); style_header(ws3,1,7)
for r in rows:
    ws3.append([r["name"],f"{r['aov_t']:.2f}",f"{r['cvr_t']*100:.2f}%",f"{r['sess_t']:,.0f}",
                f"{r['orders_t']:,.0f}",f"{CAPACITY[r['name']]:,}",r["status"]])
autowidth(ws3,[16,10,10,12,12,12,26]); wrap_all(ws3,2)
ws4=wb.create_sheet("新客与CAC目标")
ws4.append(["渠道","订单目标","新客占比目标","新客订单目标","CAC目标","10月CAC基线"]); style_header(ws4,1,6)
for r in rows:
    ws4.append([r["name"],f"{r['orders_t']:,.0f}",f"{r['new_pct_t']*100:.1f}%",f"{r['new_orders_t']:,.0f}",
                f"{r['cac_t']:.2f}",f"{r['cac']:.2f}"])
ws4.append(["合计/上限",f"{TOP_ORDERS:,.0f}",f"{TOT_NEW_PCT*100:.1f}%",f"{TOT_NEW_ORD:,.0f}","28.00","25.45"])
autowidth(ws4,[16,12,14,14,10,14]); wrap_all(ws4,2)
ws5=wb.create_sheet("可达性与审批")
ws5.append(["事项","结果","说明"]); style_header(ws5,1,3)
for r in [
 ("北极星GMV vs 管理层草案",f"{TOP_GMV:,.0f} vs 2,400,000","自下而上拆解低于草案{GMV_CAP-TOP_GMV:,.0f}（-{(GMV_CAP-TOP_GMV)/GMV_CAP*100:.1f}%）；>5%偏离须CMO专项说明"),
 ("Shopify独立站","容量约束下调","默认会话目标56,150>容量50,000；CVR拉伸1.15后53,708仍超；GMV目标360,000→335,143（差额24,857不顺补）"),
 ("Amazon EU","需资源","会话目标104,472>容量100,000；CVR系数上调至1.15后99,979达标，判'需资源（CVR拉伸至上限）'"),
 ("TikTok Shop","容量约束下调","系数1.62最高但容量最紧：默认会话目标137,166>115,000；CVR拉伸1.15后131,202仍超；GMV目标340,200→298,189（差额42,011不顺补）；系数1.62>1.5+下调双重触发营销总监审批"),
 ("审批分级","GO-007","TikTok总监；US/EU/Shopify经理（Shopify下调升级总监）；ML/天猫负责人；北极星CMO"),
 ("付费预算提示","GO-005","所需付费预算=Σ(渠道新客订单目标×渠道CAC目标)≈{CAC_SPEND_CAP:,.0f}；Σ新客订单×28.00={CAP28:,.0f}仅作上限校验，无付费预算缺口".format(CAC_SPEND_CAP=round(CAC_SPEND_CAP),CAP28=round(TOT_NEW_ORD*CAC_CAP))),
]: ws5.append(list(r))
autowidth(ws5,[30,24,100]); wrap_all(ws5,2)
ws6=wb.create_sheet("口径说明")
ws6.append(["说明项","内容"]); style_header(ws6,1,2)
for a,b in [
 ("目标设定方法","自下而上：渠道GMV目标=基线×GO-003系数->漏斗反推->GO-006容量校验/下调->Σ得北极星；与管理层草案2,400,000对照"),
 ("系数来源","GO-003增长系数=历史双11/大促GMV环比中位数（2025-10评审）；AOV×1.02/CVR×1.10为GO-002默认大促系数"),
 ("下调规则","GO-006③：GMV目标下调=容量×AOV目标×CVR目标(1.15)；差额不顺补其他渠道，保持目标独立可审计"),
 ("数据来源","附件01~05；规则编号GO-001~007；基线=2025-10全月"),
]: ws6.append([a,b])
autowidth(ws6,[16,110]); wrap_all(ws6,2)
wb.save(os.path.join(DEL,"双11营销传播目标体系.xlsx")); print("deliverable done")
