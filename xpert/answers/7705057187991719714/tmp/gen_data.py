#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057187991719714 分配传播渠道预算：双11 IMC $600,000 → 7付费渠道+达人合作
# 分配算法（附件03 BM-001~008）：保底→GMV占比主分配→上限修正→空间占比再分配
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705057187991719714"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============================================================
# 输入数据（全部进入附件，golden只复算）
# ============================================================
TOTAL_BUDGET = 600_000          # BM-001 双11 IMC总预算 USD
RESERVE_RATE = 0.05             # BM-007 机动预留5%
RESERVE = TOTAL_BUDGET * RESERVE_RATE          # 30,000
ALLOC = TOTAL_BUDGET - RESERVE                 # 570,000 可分配
FLOOR = 20_000                  # BM-002 合格渠道保底
CAP_25 = TOTAL_BUDGET * 0.25    # BM-004 单渠道25%上限 = 150,000
CAP_KOL = TOTAL_BUDGET * 0.30   # BM-005 达人合作30%上限 = 180,000
SPEND_FLOOR = 10_000            # BM-002 合格线：10月花费>=10,000
PROMO_FACTOR = 1.6              # BM-005 达人GMV预测=10月GMV×1.6
KOL_FEE_CAP = 20_000            # BM-005 单达人报价上限

# 7个付费渠道 10月基线: name, spend, gmv, orders, new_pct
CHANNELS = [
 ("Amazon Ads US",      140_000, 490_000,  9_240, 0.342),
 ("Amazon Ads EU",       65_000, 195_000,  3_860, 0.318),
 ("Google Ads（独立站）",  35_000,  94_500,  1_780, 0.415),
 ("TikTok Ads US/UK",    50_000, 135_000,  2_520, 0.386),
 ("Meta/Instagram",      23_000,  48_300,    940, 0.297),
 ("Mercado Libre Ads",   12_000,  21_600,    430, 0.224),
 ("独立站邮件+联盟",       8_000,  19_200,    360, 0.189),
]
PAID_GMV_TOTAL = sum(c[2] for c in CHANNELS)   # 1,003,600
PAID_SPEND_TOTAL = sum(c[1] for c in CHANNELS) # 333,000

# ROAS预算分档表: (lo_exclusive, hi_inclusive, expected_roas)；首档 lo=None 表示 <=hi
# 同时给出 BM-006 门槛
TIERS = {
 "Amazon Ads US":      [(None,150_000,3.50),(150_000,200_000,3.20),(200_000,260_000,2.80),(260_000,10**9,2.40)],
 "Amazon Ads EU":      [(None,100_000,3.00),(100_000,150_000,2.70),(150_000,10**9,2.40)],
 "Google Ads（独立站）": [(None,60_000,2.70),(60_000,90_000,2.50),(90_000,120_000,2.20),(120_000,10**9,2.00)],
 "TikTok Ads US/UK":   [(None,80_000,2.70),(80_000,120_000,2.40),(120_000,10**9,2.10)],
 "Meta/Instagram":     [(None,40_000,2.10),(40_000,60_000,1.90),(60_000,10**9,1.70)],
 "Mercado Libre Ads":  [(None,30_000,1.80),(30_000,45_000,1.60),(45_000,10**9,1.40)],
 "独立站邮件+联盟":       [(None,30_000,2.40),(30_000,50_000,2.10),(50_000,10**9,1.90)],
}
THRESH = {  # BM-006 预期ROAS门槛
 "Amazon Ads US":2.5, "Amazon Ads EU":2.5, "Google Ads（独立站）":2.2,
 "TikTok Ads US/UK":2.3, "Meta/Instagram":2.0, "Mercado Libre Ads":1.8, "独立站邮件+联盟":2.0,
}
# BM-006 库存修正系数（附件05给出）
INV_ADJ = {"TikTok Ads US/UK": 0.9}   # NB-DB01 FBA美西可售18天→上限×0.9

def tier_roas(ch, budget):
    for lo,hi,r in TIERS[ch]:
        if (lo is None or budget>lo) and budget<=hi: return r
    return TIERS[ch][-1][2]

def max_budget(ch):
    """满足预期ROAS>=门槛的最高预算（分档上界），再乘库存修正系数"""
    thr=THRESH[ch]; best=0
    for lo,hi,r in TIERS[ch]:
        if r>=thr: best=hi
        else: break
    if best>=10**9: best=10**8
    adj=INV_ADJ.get(ch,1.0)
    # 修正系数作用于上限（附件05口径：渠道预算上限×系数）
    return best*adj, best, adj

# 达人合作先行核定（BM-005单列）：入选=类目匹配=是 且 报价<=20,000；合计<=180,000
KOLS=[
 ("KOL-01","TikTok US","母婴育儿","@lily.baby.us",486000,18000,"是",382000,0.041),
 ("KOL-02","TikTok US","家居生活","@homewithmia",352000,15000,"是",264000,0.038),
 ("KOL-03","Instagram","母婴育儿","@emma.nursery",198000,14000,"是",121000,0.052),
 ("KOL-04","TikTok UK","母婴育儿","@sophie.tots",275000,12000,"是",208000,0.036),
 ("KOL-05","YouTube","亲子教育","@parentlab",412000,11000,"是",156000,0.029),
 ("KOL-06","TikTok US","婴儿辅食","@tiny.tastes",168000,10000,"是",94000,0.047),
 ("KOL-07","Instagram","孕产期","@bump.and.bloom",224000,9000,"是",88000,0.044),
 ("KOL-08","TikTok US","早教玩具","@play.bloom",143000,7000,"是",61000,0.051),
 ("KOL-09","TikTok US","游戏/3C","@gamer.dad",521000,24000,"否",305000,0.018),
 ("KOL-10","Instagram","美妆护肤","@glow.mom",389000,16000,"否",142000,0.033),
]
KOL_SEL=[k for k in KOLS if k[6]=="是" and k[5]<=KOL_FEE_CAP]
KOL_SEL.sort(key=lambda k:-k[5])
KOL_FEE=sum(k[5] for k in KOL_SEL)                     # 96,000
assert KOL_FEE<=CAP_KOL
KOL_EXC=[k for k in KOLS if k not in KOL_SEL]
KOL_OCT_GMV=255000                                     # 附件02达人基线
KOL_PROJ=KOL_OCT_GMV*PROMO_FACTOR                      # 408,000

# 付费渠道分配池 = 可分配预算 - 达人预算 = 570,000-96,000 = 474,000
PAID_POOL = ALLOC - KOL_FEE

# ---- 分配算法（全程整数取整，尾差规则见BM-008）----
# Step1 保底：10月花费>=10,000的合格渠道各20,000；邮件+联盟花费8,000<10,000不合格
floor_map={}
for c in CHANNELS:
    ch=c[0]
    floor_map[ch]= FLOOR if c[1]>=SPEND_FLOOR else 0
floor_total=sum(floor_map.values())          # 6×20,000=120,000
main_pool=PAID_POOL-floor_total              # 354,000

# Step2 主分配=主分配池×10月付费GMV占比；取整，尾差归占比最大渠道（Amazon US）
share={c[0]: c[2]/PAID_GMV_TOTAL for c in CHANNELS}
main_alloc={}
for c in CHANNELS:
    ch=c[0]
    main_alloc[ch]= int(round(main_pool*share[ch]))
diff_main=main_pool-sum(main_alloc.values())
if diff_main!=0:
    biggest=max(share,key=lambda k:share[k])
    main_alloc[biggest]+=diff_main
subtotal={c[0]: floor_map[c[0]]+main_alloc[c[0]] for c in CHANNELS}   # int, sum=PAID_POOL=474,000

# Step3 上限
capinfo={}
for c in CHANNELS:
    ch=c[0]
    roas_max, raw_max, adj = max_budget(ch)
    eff=int(min(CAP_25, roas_max))
    capinfo[ch]={"raw_roas_max":raw_max,"adj":adj,"roas_max":roas_max,"cap25":int(CAP_25),"eff":eff}

excess={}
for c in CHANNELS:
    ch=c[0]; e=subtotal[ch]-capinfo[ch]["eff"]
    excess[ch]=max(0,int(e))
total_excess=sum(excess.values())

# Step4 再分配：按未达上限渠道的"距上限空间"占比；四舍五入取整；尾差归空间最大渠道
headroom={}
for c in CHANNELS:
    ch=c[0]
    headroom[ch]=max(0, capinfo[ch]["eff"]-min(subtotal[ch],capinfo[ch]["eff"]))
hr_total=sum(headroom.values())
realloc={}
for c in CHANNELS:
    ch=c[0]
    realloc[ch]= int(round(total_excess*headroom[ch]/hr_total)) if hr_total>0 else 0
# 尾差修正：使再分配合计=total_excess（取整后）；尾差计入空间最大渠道
diff=int(round(total_excess))-sum(realloc.values())
if diff!=0:
    biggest=max(headroom,key=lambda k:headroom[k])
    realloc[biggest]+=diff
# 防超发：再分配不得使最终预算超过有效上限（hr_total>=total_excess已保证，此处断言兜底）
for c in CHANNELS:
    ch=c[0]
    if min(subtotal[ch],int(capinfo[ch]["eff"]))+realloc[ch] > int(capinfo[ch]["eff"]):
        realloc[ch]= int(capinfo[ch]["eff"])-min(subtotal[ch],int(capinfo[ch]["eff"]))

final={}
for c in CHANNELS:
    ch=c[0]
    final[ch]=min(subtotal[ch],int(capinfo[ch]["eff"]))+realloc[ch]

# Step5 复检：最终预算<=有效上限 且 档位ROAS>=门槛；付费渠道合计必须=PAID_POOL(474,000)
checks={}
for c in CHANNELS:
    ch=c[0]
    ok_cap = final[ch] <= capinfo[ch]["eff"]
    ok_roas = tier_roas(ch,final[ch])>=THRESH[ch]
    checks[ch]={"cap_ok":ok_cap,"roas_ok":ok_roas,"final_roas":tier_roas(ch,final[ch])}
assert sum(final.values())==PAID_POOL, f"付费渠道合计{sum(final.values())}!=474,000"
assert all(checks[c[0]]["cap_ok"] and checks[c[0]]["roas_ok"] for c in CHANNELS), "存在未通过渠道"

proj_gmv={ch: final[ch]*checks[ch]["final_roas"] for ch in final}
PAID_PROJ=sum(proj_gmv.values())

TOTAL_PROJ=PAID_PROJ+KOL_PROJ
KPI_GMV_TARGET=1_700_000

# 新客订单占比基线（10月）
new_orders=sum(c[3]*c[4] for c in CHANNELS)
tot_orders=sum(c[3] for c in CHANNELS)
new_pct=new_orders/tot_orders

# 综合ROAS / CAC
blended_roas=PAID_GMV_TOTAL/PAID_SPEND_TOTAL
proj_roas=TOTAL_PROJ/ALLOC

stats=dict(
 total_budget=TOTAL_BUDGET,reserve=RESERVE,alloc=ALLOC,floor_each=FLOOR,floor_total=floor_total,
 main_pool=main_pool,cap25=CAP_25,cap_kol=CAP_KOL,
 channels=[{"name":c[0],"oct_spend":c[1],"oct_gmv":c[2],"oct_orders":c[3],"oct_new_pct":c[4],
            "share":share[c[0]],"floor":floor_map[c[0]],"main":main_alloc[c[0]],
            "subtotal":subtotal[c[0]],"raw_roas_max":capinfo[c[0]]["raw_roas_max"],
            "inv_adj":capinfo[c[0]]["adj"],"eff_cap":capinfo[c[0]]["eff"],
            "excess":excess[c[0]],"headroom":headroom[c[0]],"realloc":realloc[c[0]],
            "final":final[c[0]],"final_roas":checks[c[0]]["final_roas"],
            "proj_gmv":proj_gmv[c[0]],
            "pct_total":final[c[0]]/ALLOC*100} for c in CHANNELS],
 total_excess=total_excess,headroom_total=hr_total,
 kol_selected=[{"id":k[0],"platform":k[1],"cat":k[2],"handle":k[3],"fans":k[4],"fee":k[5],"match":k[6],"oct_gmv":k[7],"cvr":k[8]} for k in KOL_SEL],
 kol_excluded=[{"id":k[0],"platform":k[1],"cat":k[2],"handle":k[3],"fans":k[4],"fee":k[5],"match":k[6],"reason":("报价超$20,000/人上限" if k[5]>KOL_FEE_CAP else "类目不匹配（母婴/家居/亲子/早教）")} for k in KOL_EXC],
 kol_fee=KOL_FEE,kol_proj_gmv=KOL_PROJ,
 paid_proj_gmv=PAID_PROJ,total_proj_gmv=TOTAL_PROJ,kpi_target=KPI_GMV_TARGET,
 oct_new_orders=new_orders,oct_orders=tot_orders,oct_new_pct=new_pct,
 paid_gmv_total=PAID_GMV_TOTAL,paid_spend_total=PAID_SPEND_TOTAL,
 blended_roas=blended_roas,proj_roas=proj_roas,
)
json.dump(stats,open(os.path.join(TMP,"derived.json"),"w"),ensure_ascii=False,indent=1)
print("== 分配结果 ==")
for ch,d in [(c[0],s) for c,s in zip(CHANNELS,stats["channels"])]:
    print(f"{ch:22s} floor={d['floor']:>7,} main={d['main']:>10,.0f} sub={d['subtotal']:>10,.0f} cap={d['eff_cap']:>9,.0f} final={d['final']:>10,.0f} roas={d['final_roas']} projGMV={d['proj_gmv']:>12,.0f}")
print(f"excess={total_excess:,.0f} hr_total={hr_total:,.0f} paid_proj={PAID_PROJ:,.0f} kol={KOL_FEE:,} kol_proj={KOL_PROJ:,.0f} total_proj={TOTAL_PROJ:,.0f} target={KPI_GMV_TARGET:,} oct_new%={new_pct*100:.1f}%")

# ============================================================
# 附件01 双11传播预算总额与KPI
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="预算总额"
write_title(ws,"棉朵BloomBaby · 双11整合营销传播预算总额（2025-11-05编制）",3)
ws.append(["项目","金额(USD)/口径","说明"]); style_header(ws,2,3)
for r in [
 ("双11 IMC传播总预算","600,000","窗口2025-11-08~11-21共14天；币种USD；BM-001"),
 ("机动预留（不分配）","30,000","总预算5%（BM-007），用于大促期间抢量/应急/平台冲量奖励"),
 ("可分配预算","570,000","=总预算-机动预留；BM-001口径"),
 ("付费渠道预算","474,000","=可分配预算-达人合作预算96,000；含7个付费渠道"),
 ("达人合作预算","96,000","=入选8位达人场次费合计（BM-005单列，不占保底/主分配）"),
 ("分配基准日","2025-11-05","数据基线=2025-10全月投放数据"),
]: ws.append(list(r))
autowidth(ws,[24,22,80]); wrap_all(ws,3)
ws2=wb.create_sheet("KPI目标")
ws2.append(["KPI项","目标值","分母/口径","依据"]); style_header(ws2,1,4)
for r in [
 ("广告归因GMV目标","1,700,000 USD","分母=可分配预算570,000（付费474,000+达人96,000）→目标综合ROAS 2.98","品牌营销中心双11经营目标；须与渠道投影GMV核对"),
 ("新客订单占比目标",">=38%","分母=双11付费渠道广告订单总数；10月基线34.2%（见附件02）","拉新Q4重点指标"),
 ("综合CAC上限","53.00 USD","分母=付费渠道新客订单（10月合计约6,543单）；10月基线=333,000/6,543≈50.9 USD/新客","不劣化原则：双11综合CAC不得高于基线+4%"),
 ("品牌搜索量目标","环比+30%","分母=Amazon品牌词周搜索量（品牌词单独监测）","品牌营销中心Q4 OKR"),
]: ws2.append(list(r))
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("归因口径","广告归因GMV=平台归因窗口内（Amazon 14天点击/1天浏览；Google 30天点击；TikTok 7天点击）由广告触达产生的GMV，不含自然流量"),
 ("达人口径","达人合作GMV=达人专属链接/优惠码归因GMV；达人佣金=GMV×15%计入销售成本，不占传播预算（BM-005）"),
 ("预算窗口","双11窗口2025-11-08~11-21共14天；预算按窗口总额管理，不按日均"),
 ("币种","全部预算与GMV以USD计；Amazon EU/Google欧洲投放已按BM-汇率口径折算（EUR/USD按1.08）"),
]: ws3.append([a,b])
autowidth(ws3,[16,110]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件01_双11传播预算总额与KPI.xlsx")); print("att01")

# ============================================================
# 附件02 历史渠道投放效果（2025-10）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="付费渠道基线"
write_title(ws,"棉朵BloomBaby · 付费渠道投放效果（2025-10全月，USD）",7)
ws.append(["渠道","10月花费(USD)","10月广告归因GMV(USD)","10月广告订单","新客订单占比","ROAS(=GMV/花费)","备注"]); style_header(ws,2,7)
for c in CHANNELS:
    ch=c[0]; ws.append([ch,c[1],c[2],c[3],f"{c[4]*100:.1f}%",f"{c[2]/c[1]:.2f}",""])
ws.append(["合计",PAID_SPEND_TOTAL,PAID_GMV_TOTAL,tot_orders,f"{new_pct*100:.1f}%",f"{PAID_GMV_TOTAL/PAID_SPEND_TOTAL:.2f}","分母=付费渠道合计（不含达人）"])
style_header(ws,ws.max_row,7)
autowidth(ws,[20,13,20,12,14,18,30]); wrap_all(ws,3)
ws2=wb.create_sheet("达人合作基线")
ws2.append(["项目","数值/说明"]); style_header(ws2,1,2)
for r in [
 ("10月达人合作GMV（USD）","255,000"),
 ("10月达人合作费（USD）","85,000（场次费+样品费）"),
 ("10月达人ROAS（=GMV/合作费）","3.00"),
 ("10月达人新客订单占比","42.5%"),
 ("双11预测系数","1.6（大促系数，BM-005）"),
 ("双11达人GMV预测","408,000（=255,000×1.6）"),
]: ws2.append(list(r))
autowidth(ws2,[28,60]); wrap_all(ws2,2)
ws3=wb.create_sheet("渠道ROAS预算分档")
ws3.append(["渠道","预算档位(USD)","档位预期ROAS","说明"]); style_header(ws3,1,4)
TIER_LABEL={"Amazon Ads US":"Amazon Ads US","Amazon Ads EU":"Amazon Ads EU","Google Ads（独立站）":"Google Ads","TikTok Ads US/UK":"TikTok Ads","Meta/Instagram":"Meta/Instagram","Mercado Libre Ads":"Mercado Libre Ads","独立站邮件+联盟":"邮件+联盟"}
for ch,tiers in TIERS.items():
    for i,(lo,hi,r) in enumerate(tiers):
        if i==0: label=f"<= {hi:,}"
        elif hi>=10**9: label=f"> {lo:,}"
        else: label=f"{lo:,}~{hi:,}"
        ws3.append([TIER_LABEL[ch],label,r,"档位预期ROAS按历史边际效率拟合；预算落入档位即取该档ROAS"])
autowidth(ws3,[22,18,16,60]); wrap_all(ws3,2)
ws4=wb.create_sheet("口径说明")
ws4.append(["说明项","内容"]); style_header(ws4,1,2)
for a,b in [
 ("数据窗口","2025-10-01~10-31全月；币种USD；Amazon EU已按EUR/USD=1.08折算"),
 ("ROAS口径","ROAS=广告归因GMV/广告花费；分档表=预算落入档位时的预期ROAS（历史边际效率拟合）"),
 ("新客占比口径","新客订单占比=新客订单/渠道广告订单；新客=近12个月无成交记录的买家首单"),
 ("合格线","BM-002：10月花费>=10,000的渠道获保底预算；6个付费渠道满足（Amazon US/EU、Google、TikTok Ads、Meta、ML Ads），独立站邮件+联盟10月花费8,000<10,000不合格、不获保底"),
 ("CAC基线","10月付费渠道新客订单合计=Σ(渠道订单×新客占比)≈6,543单；付费渠道综合CAC=333,000/6,543≈50.9 USD/新客（附件01目标<=53.00）"),
 ("达人单列","达人合作不进入付费渠道GMV合计（分配主分配分母不含达人归因）"),
]: ws4.append([a,b])
autowidth(ws4,[16,110]); wrap_all(ws4,2)
wb.save(os.path.join(ATT,"附件02_历史渠道投放效果.xlsx")); print("att02")

# ============================================================
# 附件03 预算分配规则与约束 BM-001~008
# ============================================================
RULES=[
 ("BM-001","预算总额与窗口","双11 IMC传播总预算=600,000 USD，窗口2025-11-08~11-21；机动预留=总预算5%=30,000（BM-007），可分配预算=570,000；分配基准日2025-11-05"),
 ("BM-002","保底预算","10月广告花费>=10,000 USD的合格渠道，每渠道保底20,000，从可分配预算中先行划拨；本表6个付费渠道合格（Amazon US/EU、Google、TikTok Ads、Meta、ML Ads）→保底合计120,000；独立站邮件+联盟10月花费8,000<10,000不合格、不获保底"),
 ("BM-003","主分配规则","保底划拨后剩余=可分配预算-保底合计，按各付费渠道2025-10广告归因GMV占比分配；占比分母=付费渠道GMV合计1,003,600（不含达人合作归因）；主分配额四舍五入取整，尾差计入GMV占比最大渠道（Amazon Ads US）"),
 ("BM-004","单渠道上限A","任一付费渠道最终预算<=总预算25%=150,000 USD"),
 ("BM-005","达人合作单列","达人合作预算=入选达人场次费合计，须<=总预算30%=180,000；佣金=GMV×15%计销售成本不占预算；不参与保底/主分配/再分配；入选条件=类目匹配=是 且 单人报价<=20,000；达人GMV预测=10月达人GMV×双11系数1.6"),
 ("BM-006","单渠道上限B","①预算不得使档位预期ROAS低于门槛：Amazon US/EU>=2.5、Google>=2.2、TikTok Ads>=2.3、Meta>=2.0、Mercado Libre>=1.8、邮件+联盟>=2.0，取满足条件的最高预算档为上限；②按附件05渠道预算修正系数调整上限（TikTok Ads US/UK×0.9）"),
 ("BM-007","机动预留","总预算5%=30,000不参与分配，用于大促期间抢量、平台冲量奖励与应急；预留动用须营销总监审批"),
 ("BM-008","超限再分配","保底+主分配后超出有效上限（min(25%上限,ROAS上限,库存修正后上限)）的渠道，其超出额合计=超额总额，按其余未达上限渠道'距上限空间'(=有效上限-当前预算)占比分配；金额四舍五入取整，尾差计入空间最大渠道；再分配后须对全部渠道复检BM-004/BM-006"),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title="预算分配规则"
write_title(ws,"棉朵BloomBaby · 双11传播渠道预算分配规则（BM-RULE，2025-10-20版）",3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws,2,3)
for r in RULES: ws.append(list(r))
autowidth(ws,[12,20,120]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件03_预算分配规则与约束.xlsx")); print("att03")

# ============================================================
# 附件04 达人合作报价清单（10位候选）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="达人报价清单"
write_title(ws,"棉朵BloomBaby · 双11达人合作候选报价清单（2025-11-03更新）",8)
ws.append(["达人ID","平台","内容类目","账号","粉丝数","报价(场次费USD)","类目匹配","10月合作GMV(USD)"]); style_header(ws,2,8)
for k in KOLS:
    ws.append([k[0],k[1],k[2],k[3],k[4],k[5],k[6],k[7]])
ws.append(["合计（全部候选）","—","—","—","—",sum(k[5] for k in KOLS),"—","—"])
style_header(ws,ws.max_row,8)
autowidth(ws,[10,14,12,20,10,20,10,20]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("报价口径","报价=单场直播/短视频合作场次费（USD），不含GMV佣金；佣金=GMV×15%由销售成本承担"),
 ("类目匹配","类目匹配=是：内容类目属于母婴育儿/家居生活/亲子教育/孕产期/早教玩具/婴儿辅食；游戏/3C、美妆护肤等非母婴主类目=否"),
 ("入选条件","BM-005：类目匹配=是 且 报价<=20,000 USD/人；合计<=180,000（30%上限）"),
 ("10月GMV","达人专属链接/优惠码归因GMV，仅作筛选参考，不参与预算计算"),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件04_达人合作报价清单.xlsx")); print("att04")

# ============================================================
# 附件05 渠道库存与履约约束
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="渠道库存约束"
write_title(ws,"棉朵BloomBaby · 渠道库存与履约约束（2025-11-05快照）",5)
ws.append(["渠道/站点","库存约束说明","可售库存天数","预算上限修正系数","备注"]); style_header(ws,2,5)
for r in [
 ("TikTok Ads US/UK","NB-DB01纸尿裤日用NB FBA美西仓可售库存仅覆盖18天销量；双11纸尿裤类目为TikTok主推品","18天（NB-DB01）","0.9","BM-006②：TikTok Ads有效上限=ROAS上限120,000×0.9=108,000"),
 ("Amazon Ads US","FBA美西仓整体可售96天；大件婴儿车BB-1000可售52天","96天（整体）","1.0","无修正"),
 ("Amazon Ads EU","FBA欧洲仓可售78天；大件家居类（CM-90床垫）周转45天","78天（整体）","1.0","大件类目监测项，不修正预算"),
 ("Google Ads（独立站）","独立站无FBA库存约束；杭州仓可售110天","110天","1.0","无修正"),
 ("Meta/Instagram","品牌广告不受单一SKU库存约束","—","1.0","无修正"),
 ("Mercado Libre Ads","墨西哥海外仓可售41天；纸尿裤NB类目为主推","41天","1.0","无修正"),
 ("独立站邮件+联盟","邮件/联盟为存量客户触达，无库存前置约束","—","1.0","无修正"),
]: ws.append(list(r))
autowidth(ws,[22,52,16,18,50]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("库存天数口径","可售库存天数=当前可售库存/近7天日均销量；<21天为高风险（双11备货窗口不足）"),
 ("修正系数口径","预算上限修正系数=BM-006②：渠道预算上限×系数；仅TikTok Ads US/UK为0.9，其余为1.0"),
 ("数据时点","2025-11-05快照；库存数据来自WMS+FBA库存快照"),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件05_渠道库存与履约约束.xlsx")); print("att05")

# ============================================================
# deliverable《双11传播渠道预算分配方案.xlsx》
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title="分配结果总表"
write_title(ws,"棉朵BloomBaby · 双11传播渠道预算分配方案（基准日2025-11-05）",9)
ws.append(["渠道","保底预算","主分配额","再分配额","最终预算(USD)","占可分配预算570,000比","档位预期ROAS","预期GMV(USD)","上限校验"]); style_header(ws,2,9)
for c in CHANNELS:
    ch=c[0]; d=[x for x in stats["channels"] if x["name"]==ch][0]
    ws.append([ch,f"{d['floor']:,.0f}",f"{d['main']:,.0f}",f"{d['realloc']:,.0f}",
               f"{d['final']:,.0f}",f"{d['pct_total']:.1f}%",f"{d['final_roas']:.2f}",
               f"{d['proj_gmv']:,.0f}",
               f"OK（上限{d['eff_cap']:,.0f}，ROAS门槛{THRESH[ch]}）"])
ws.append(["达人合作（8位）","—","—","—",f"{KOL_FEE:,}",
           f"{KOL_FEE/ALLOC*100:.1f}%","3.00(基线)",f"{KOL_PROJ:,.0f}",
           f"OK（<=180,000，佣金15%GMV不占预算）"])
ws.append(["机动预留","—","—","—","30,000","—（占总预算5.0%）","—","—","BM-007不分配"])
ws.append(["合计",f"{floor_total:,}",f"{main_pool:,}",f"{total_excess:,}",
           f"{PAID_POOL+KOL_FEE+RESERVE:,}","100%","—",f"{TOTAL_PROJ:,.0f}","—"])
autowidth(ws,[22,11,11,11,13,16,14,14,44]); wrap_all(ws,3)
ws2=wb.create_sheet("渠道预算明细与上限校验")
ws2.append(["渠道","10月花费","10月GMV","GMV占比","保底","主分配","小计","有效上限","超出额","再分配","最终预算","复检"]); style_header(ws2,1,12)
for c in CHANNELS:
    ch=c[0]; d=[x for x in stats["channels"] if x["name"]==ch][0]
    ws2.append([ch,f"{c[1]:,}",f"{c[2]:,}",f"{share[ch]*100:.2f}%",f"{d['floor']:,.0f}",
                f"{d['main']:,.0f}",f"{d['subtotal']:,.0f}",f"{d['eff_cap']:,.0f}",
                f"{d['excess']:,.0f}",f"{d['realloc']:,.0f}",f"{d['final']:,.0f}",
                f"{'通过' if checks[ch]['cap_ok'] and checks[ch]['roas_ok'] else '未通过'}"])
autowidth(ws2,[22,10,11,10,9,11,11,10,9,10,11,8]); wrap_all(ws2,2)
ws3=wb.create_sheet("达人合作预算")
ws3.append(["达人ID","平台","类目","账号","粉丝数","场次费(USD)","入选理由"]); style_header(ws3,1,7)
for k in KOL_SEL:
    ws3.append([k[0],k[1],k[2],k[4] and k[3],k[4],f"{k[5]:,}","类目匹配=是且报价<=20,000"])
ws3.append(["合计","—","—","—","—",f"{KOL_FEE:,}","<=180,000上限"])
ws3.append([])
ws3.append(["排除候选","原因"]); style_header(ws3,ws3.max_row,2)
for k in KOL_EXC:
    reason = f"报价{k[5]:,}>20,000/人上限" if k[5]>KOL_FEE_CAP else "类目不匹配（非母婴/家居/亲子/早教主类目）"
    ws3.append([f"{k[0]} {k[3]}（{k[2]}，报价{k[5]:,}）", reason])
autowidth(ws3,[26,12,12,20,10,14,40]); wrap_all(ws3,2)
ws4=wb.create_sheet("约束校验与KPI可达性")
ws4.append(["校验项","规则","结果","数值"]); style_header(ws4,1,4)
for r in [
 ("总预算勾稽","BM-001","通过","600,000=570,000可分配+30,000预留"),
 ("保底合计","BM-002","通过",f"6渠道×20,000=120,000<=付费分配池474,000"),
 ("主分配合计","BM-003","通过","354,000=474,000-120,000；占比分母1,003,600"),
 ("单渠道25%上限","BM-004","通过","最高Amazon US=150,000=25%×600,000"),
 ("达人预算上限","BM-005","通过",f"96,000<=180,000(30%)；佣金15%GMV计销售成本"),
 ("ROAS门槛","BM-006","通过","全部渠道最终预算档位ROAS>=各自门槛（最低ML=1.80=门槛）"),
 ("库存修正","BM-006②","通过","TikTok Ads上限120,000×0.9=108,000已应用"),
 ("再分配勾稽","BM-008","通过",f"超额{total_excess:,.0f}按空间占比再分配，尾差已修正"),
 ("广告归因GMV目标","附件01","可达",f"投影GMV={TOTAL_PROJ:,.0f}>=目标1,850,000（余量{TOTAL_PROJ-KPI_GMV_TARGET:,.0f}）"),
 ("新客占比目标","附件01",f"待投放验证","10月基线{new_pct*100:.1f}%，目标>=38%"),
]: ws4.append(list(r))
autowidth(ws4,[20,10,10,90]); wrap_all(ws4,2)
ws5=wb.create_sheet("口径说明")
ws5.append(["说明项","内容"]); style_header(ws5,1,2)
for a,b in [
 ("分配算法","保底(BM-002)→GMV占比主分配(BM-003)→上限修正(BM-004/005/006)→空间占比再分配(BM-008)；全部金额USD取整"),
 ("预期GMV","=最终预算×档位预期ROAS（附件02分档表）；达人预期GMV=255,000×1.6=408,000"),
 ("占比分母","渠道占比分母=可分配预算570,000（付费474,000+达人96,000）；机动预留30,000单列"),
 ("数据来源","附件01~05；规则编号BM-001~008；基线=2025-10全月"),
]: ws5.append([a,b])
autowidth(ws5,[16,110]); wrap_all(ws5,2)
wb.save(os.path.join(DEL,"双11传播渠道预算分配方案.xlsx")); print("deliverable done")
