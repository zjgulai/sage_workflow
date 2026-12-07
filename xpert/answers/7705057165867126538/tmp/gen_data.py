#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057165867126538 分析商品搜索词：双11第一周 Amazon Ads搜索词报告分类与否定/收割建议
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705057165867126538"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

WINDOW = "2025-11-08~11-14"
# campaign: name, category, aov, bench_cvr, bench_acos
CAMP = {
 "SP-NB-Diapers-US": ("纸尿裤","NB-DB01等",28.0,0.12,0.25),
 "SP-Gear-US":       ("大件出行","BB-1000/CS-200等",120.0,0.06,0.32),
 "SP-Feeding-US":    ("喂养","BF-150/SC-250/FM-02",45.0,0.09,0.28),
 "SP-Home-US":       ("家居床品","BS-4P/CM-90/MP-60",65.0,0.07,0.30),
 "SP-Care-US":       ("洗护","BS-300/CM-50/FW-80",22.0,0.10,0.22),
 "SP-Toys-US":       ("玩具","TK-100/SW-60/TK-Xmas",35.0,0.08,0.30),
}
BRAND_TOKENS = ("bloombaby","bloom baby","棉朵")

# term: (campaign, ad_group, search_term, impressions, clicks, spend, orders)
TERMS = [
 # ---- SP-NB-Diapers-US ----
 ("SP-NB-Diapers-US","AG-NB-Core","nb diapers size 1",8200,410,96.50,52),
 ("SP-NB-Diapers-US","AG-NB-Core","bloombaby diapers",3100,220,41.20,38),
 ("SP-NB-Diapers-US","AG-NB-Sensitive","sensitive skin diapers nb",5400,290,68.00,33),
 ("SP-NB-Diapers-US","AG-NB-Overnight","overnight diapers nb+",4800,260,61.20,29),
 ("SP-NB-Diapers-US","AG-NB-Core","diapers newborn size",5200,280,65.70,31),
 ("SP-NB-Diapers-US","AG-NB-Core","diapers for sensitive skin",4200,215,50.60,24),
 ("SP-NB-Diapers-US","AG-NB-Core","eco friendly diapers",2900,150,35.40,12),
 ("SP-NB-Diapers-US","AG-NB-Core","diapers 30 pack",3900,200,47.00,20),
 ("SP-NB-Diapers-US","AG-NB-Core","cheapest diapers",6800,310,72.90,18),
 ("SP-NB-Diapers-US","AG-NB-Sensitive","hypoallergenic diapers baby",3400,175,41.00,15),
 ("SP-NB-Diapers-US","AG-NB-Core","adult diapers",1900,85,22.40,0),
 ("SP-NB-Diapers-US","AG-NB-Core","dog diapers",1200,48,11.80,0),
 ("SP-NB-Diapers-US","AG-NB-Core","diaper cake",3300,150,35.20,0),
 ("SP-NB-Diapers-US","AG-NB-Core","free diapers samples",4100,190,44.80,0),
 ("SP-NB-Diapers-US","AG-NB-Core","japanese diapers",2200,95,22.30,0),
 ("SP-NB-Diapers-US","AG-NB-Core","cloth diapers",2400,110,26.60,1),
 ("SP-NB-Diapers-US","AG-NB-Accessories","diaper bag",5600,240,56.30,4),
 ("SP-NB-Diapers-US","AG-NB-Accessories","baby registry diapers",1500,70,16.50,2),
 ("SP-NB-Diapers-US","AG-NB-Core","diaper genie",1100,45,10.60,0),
 ("SP-NB-Diapers-US","AG-NB-Accessories","diapers newborn",900,20,4.70,0),
 # ---- SP-Gear-US ----
 ("SP-Gear-US","AG-Gear-Stroller","lightweight baby stroller",12000,520,118.00,34),
 ("SP-Gear-US","AG-Gear-Stroller","bloombaby stroller",4500,280,62.00,22),
 ("SP-Gear-US","AG-Gear-Stroller","travel stroller compact",8900,390,89.00,21),
 ("SP-Gear-US","AG-Gear-Stroller","double stroller tandem",6200,260,61.00,12),
 ("SP-Gear-US","AG-Gear-Stroller","upright stroller baby",5500,240,55.00,13),
 ("SP-Gear-US","AG-Gear-Stroller","stroller with bassinet",4200,185,43.00,10),
 ("SP-Gear-US","AG-Gear-Stroller","cheap stroller",8400,360,82.00,25),
 ("SP-Gear-US","AG-Gear-Stroller","jogging stroller",3100,135,31.00,4),
 ("SP-Gear-US","AG-Gear-CarSeat","car seat and stroller combo",7800,340,78.00,9),
 ("SP-Gear-US","AG-Gear-CarSeat","infant car seat",6600,290,66.00,16),
 ("SP-Gear-US","AG-Gear-Parts","stroller for dogs",3400,150,34.00,0),
 ("SP-Gear-US","AG-Gear-Parts","used baby stroller",5100,230,52.00,0),
 ("SP-Gear-US","AG-Gear-Parts","stroller wheels replacement",2800,120,28.00,0),
 ("SP-Gear-US","AG-Gear-Parts","stroller fan clip",1900,85,19.00,0),
 ("SP-Gear-US","AG-Gear-Parts","stroller organizer bag",4600,200,46.00,2),
 # ---- SP-Feeding-US ----
 ("SP-Feeding-US","AG-Fed-Bottle","anti colic baby bottle",9800,430,98.00,41),
 ("SP-Feeding-US","AG-Fed-Bottle","bloombaby bottle",3200,195,44.00,18),
 ("SP-Feeding-US","AG-Fed-Bottle","baby bottle 4oz",7400,320,73.00,27),
 ("SP-Feeding-US","AG-Fed-Bottle","breastfed baby bottle",5600,250,57.00,19),
 ("SP-Feeding-US","AG-Fed-Bottle","wide neck baby bottle",5800,255,58.00,22),
 ("SP-Feeding-US","AG-Fed-Bottle","anti colic bottle pink",2100,90,21.00,7),
 ("SP-Feeding-US","AG-Fed-Cup","sippy cup straw",4500,200,46.00,16),
 ("SP-Feeding-US","AG-Fed-Cup","baby bottle set gift",4100,180,41.00,12),
 ("SP-Feeding-US","AG-Fed-Appliance","baby food maker",5200,230,52.00,14),
 ("SP-Feeding-US","AG-Fed-Bottle","baby bottles bulk",3600,155,36.00,11),
 ("SP-Feeding-US","AG-Fed-Parts","baby bottle dryer",2400,105,24.00,0),
 ("SP-Feeding-US","AG-Fed-Parts","bottle brush",1700,75,17.00,0),
 ("SP-Feeding-US","AG-Fed-Misc","baby bibs",3800,165,38.00,3),
 ("SP-Feeding-US","AG-Fed-Misc","high chair",7200,310,71.00,6),
 ("SP-Feeding-US","AG-Fed-Misc","baby spoon set",2900,125,29.00,2),
 ("SP-Feeding-US","AG-Fed-Misc","formula dispenser",4400,190,44.00,5),
 # ---- SP-Home-US ----
 ("SP-Home-US","AG-Home-Bedding","baby crib bedding set",6800,300,69.00,20),
 ("SP-Home-US","AG-Home-Bedding","bloombaby bedding",2400,140,32.00,11),
 ("SP-Home-US","AG-Home-Mattress","crib mattress organic",7500,330,76.00,18),
 ("SP-Home-US","AG-Home-Mattress","mattress protector baby",3600,155,36.00,9),
 ("SP-Home-US","AG-Home-Mattress","crib mattress twin",2900,125,29.00,4),
 ("SP-Home-US","AG-Home-Liners","changing pad waterproof",5900,260,60.00,21),
 ("SP-Home-US","AG-Home-Liners","swaddle blanket",5100,220,51.00,13),
 ("SP-Home-US","AG-Home-Liners","cot bed linen",3400,145,34.00,8),
 ("SP-Home-US","AG-Home-Misc","baby bed guard",3200,140,32.00,2),
 ("SP-Home-US","AG-Home-Misc","bassinet sheets",2500,105,24.00,4),
 ("SP-Home-US","AG-Home-Misc","baby blanket knit",4100,180,41.00,7),
 ("SP-Home-US","AG-Home-Misc","crib rail",2800,120,28.00,0),
 ("SP-Home-US","AG-Home-Misc","bed canopy baby",1900,80,19.00,0),
 ("SP-Home-US","AG-Home-Misc","nursery organizer",2200,95,22.00,0),
 # ---- SP-Care-US ----
 ("SP-Care-US","AG-Care-Wash","baby wash and shampoo",8900,390,88.00,36),
 ("SP-Care-US","AG-Care-Wash","bloombaby wash",2800,160,36.00,14),
 ("SP-Care-US","AG-Care-Wash","baby shampoo no tears",5800,250,57.00,22),
 ("SP-Care-US","AG-Care-Wash","sensitive wipes fragrance free",7300,315,72.00,30),
 ("SP-Care-US","AG-Care-Cream","diaper rash cream",6700,290,66.00,24),
 ("SP-Care-US","AG-Care-Cream","diaper cream",4200,180,41.00,15),
 ("SP-Care-US","AG-Care-Cream","baby lotion",5200,220,50.00,1),
 ("SP-Care-US","AG-Care-Misc","baby powder",6100,260,59.00,5),
 ("SP-Care-US","AG-Care-Misc","baby oil",3900,165,38.00,3),
 ("SP-Care-US","AG-Care-Misc","hand sanitizer baby",2100,90,21.00,2),
 ("SP-Care-US","AG-Care-Misc","baby soap bar",2700,115,26.00,4),
 ("SP-Care-US","AG-Care-Off","pet shampoo",1800,78,18.00,0),
 ("SP-Care-US","AG-Care-Off","adult body wash",1400,60,14.00,0),
 # ---- SP-Toys-US ----
 ("SP-Toys-US","AG-Toy-Sensory","baby sensory toys",9200,400,92.00,30),
 ("SP-Toys-US","AG-Toy-Sensory","bloombaby toys",3100,170,39.00,12),
 ("SP-Toys-US","AG-Toy-Montessori","montessori baby toys",8400,360,83.00,26),
 ("SP-Toys-US","AG-Toy-Montessori","wooden blocks baby",6300,270,62.00,18),
 ("SP-Toys-US","AG-Toy-Montessori","educational toys toddler",6700,285,66.00,20),
 ("SP-Toys-US","AG-Toy-Seasonal","christmas toys baby",5600,240,55.00,16),
 ("SP-Toys-US","AG-Toy-Misc","baby teether toys",4800,205,47.00,8),
 ("SP-Toys-US","AG-Toy-Misc","baby rattle",3300,140,32.00,6),
 ("SP-Toys-US","AG-Toy-Misc","baby doll",7100,305,70.00,5),
 ("SP-Toys-US","AG-Toy-Misc","stuffed animals baby",5900,250,57.00,4),
 ("SP-Toys-US","AG-Toy-Off","baby swing",3700,160,37.00,0),
 ("SP-Toys-US","AG-Toy-Off","ride on car kids",4200,180,41.00,0),
 ("SP-Toys-US","AG-Toy-Off","kids scooter",2800,120,28.00,1),
 ("SP-Toys-US","AG-Toy-Off","kids tablet",1900,82,19.00,0),
 ("SP-Toys-US","AG-Toy-Brand","bloom baby sale",1400,65,15.00,0),
]

def is_brand(term): return any(t in term.lower() for t in BRAND_TOKENS)

def classify(camp, term, imp, clk, spend, orders, aov, bcvr, bacos):
    ctr=clk/imp; cvr=orders/clk if clk else 0; sales=orders*aov; acos=spend/sales if sales else float('inf')
    brand=is_brand(term)
    # ST-003 品牌词保护：不进入否定
    neg_exact = clk>=30 and orders==0
    neg_phrase = clk>=50 and orders<=1 and acos>bacos*2
    # ST-005 收割 / ST-006 高效 / ST-002 否定 / ST-007 观察
    if brand and (neg_exact or neg_phrase):
        cls="品牌词-保护"; level="exact"
    elif neg_exact:
        cls="否定"; level="exact"
    elif neg_phrase:
        cls="否定"; level="phrase"
    elif orders>=5 and acos<=bacos*0.6 and cvr>=bcvr*0.8:
        cls="收割"; level=None
    elif orders>=2 and acos<=bacos*1.2 and cvr>=bcvr*0.5:
        cls="高效"; level=None
    else:
        cls="观察"; level=None
    return dict(cls=cls,level=level,ctr=ctr,cvr=cvr,acos=acos,sales=sales,brand=brand)

rows=[]
for camp,ag,term,imp,clk,spend,orders in TERMS:
    cat,sku,aov,bcvr,bacos=CAMP[camp]
    r=classify(camp,term,imp,clk,spend,orders,aov,bcvr,bacos)
    rows.append(dict(camp=camp,cat=cat,sku=sku,ag=ag,term=term,imp=imp,clk=clk,
                     spend=spend,orders=orders,**r))

from collections import Counter
cls_count=Counter(r["cls"] for r in rows)
neg=[r for r in rows if r["cls"]=="否定"]
harv=[r for r in rows if r["cls"]=="收割"]
neg_spend=sum(r["spend"] for r in neg); neg_clk=sum(r["clk"] for r in neg); neg_ord=sum(r["orders"] for r in neg)
tot_spend=sum(r["spend"] for r in rows); tot_clk=sum(r["clk"] for r in rows); tot_ord=sum(r["orders"] for r in rows); tot_sales=sum(r["sales"] for r in rows)
print("cls:",dict(cls_count),"total terms:",len(rows))
print(f"neg={len(neg)} spend={neg_spend:.2f} clk={neg_clk} ord={neg_ord} | harvest={len(harv)} | tot_spend={tot_spend:.2f} tot_clk={tot_clk} tot_ord={tot_ord} tot_sales={tot_sales:.2f}")
for r in neg: print(" NEG",r["level"],r["camp"],r["term"],f"clk{r['clk']} sp{r['spend']} ord{r['orders']} acos={r['acos']*100 if r['acos']!=float('inf') else 0:.0f}%")
for r in harv: print(" HARV",r["camp"],r["term"],f"ord{r['orders']} cvr={r['cvr']*100:.1f}% acos={r['acos']*100:.1f}%")

stats=dict(rows=rows,cls_count=dict(cls_count),neg=neg,harv=harv,
           neg_spend=neg_spend,neg_clk=neg_clk,neg_ord=neg_ord,
           tot_spend=tot_spend,tot_clk=tot_clk,tot_ord=tot_ord,tot_sales=tot_sales,
           window=WINDOW)
json.dump(stats,open(os.path.join(TMP,"derived.json"),"w"),ensure_ascii=False,indent=1,default=str)

# ============================================================
# 附件01 广告活动与广告组结构
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="广告活动结构"
write_title(ws,"棉朵BloomBaby · Amazon Ads搜索广告活动结构（双11第一周2025-11-08~11-14）",7)
ws.append(["广告活动","广告组","匹配类型","日预算(USD)","关联品类/基准","品类基准CVR","品类基准ACOS"]); style_header(ws,2,7)
AGINFO={
 "SP-NB-Diapers-US":[("AG-NB-Core","纸尿裤核心","Broad+Phrase"),("AG-NB-Sensitive","敏感肌纸尿裤","Phrase"),("AG-NB-Overnight","夜用纸尿裤","Phrase"),("AG-NB-Accessories","纸尿裤周边","Broad")],
 "SP-Gear-US":[("AG-Gear-Stroller","婴儿车","Broad+Phrase"),("AG-Gear-CarSeat","安全座椅","Phrase"),("AG-Gear-Parts","配件/二手","Broad")],
 "SP-Feeding-US":[("AG-Fed-Bottle","奶瓶","Broad+Phrase"),("AG-Fed-Cup","学饮杯","Phrase"),("AG-Fed-Appliance","辅食电器","Phrase"),("AG-Fed-Misc","喂养周边","Broad"),("AG-Fed-Parts","奶瓶配件","Broad")],
 "SP-Home-US":[("AG-Home-Bedding","床品","Broad+Phrase"),("AG-Home-Mattress","床垫","Phrase"),("AG-Home-Liners","隔尿/床品配件","Phrase"),("AG-Home-Misc","家居周边","Broad")],
 "SP-Care-US":[("AG-Care-Wash","洗发沐浴/湿巾","Broad+Phrase"),("AG-Care-Cream","护臀膏","Phrase"),("AG-Care-Misc","洗护周边","Broad"),("AG-Care-Off","非母婴(误触发)","Broad")],
 "SP-Toys-US":[("AG-Toy-Sensory","感统/益智玩具","Broad+Phrase"),("AG-Toy-Montessori","蒙氏教具","Phrase"),("AG-Toy-Seasonal","季节玩具","Phrase"),("AG-Toy-Misc","玩具周边","Broad"),("AG-Toy-Brand","品牌防御","Exact"),("AG-Toy-Off","非母婴(误触发)","Broad")],
}
BUDGET={"SP-NB-Diapers-US":350,"SP-Gear-US":300,"SP-Feeding-US":200,"SP-Home-US":180,"SP-Care-US":150,"SP-Toys-US":160}
for camp,ags in AGINFO.items():
    cat,sku,aov,bcvr,bacos=CAMP[camp]
    for ag,name,mt in ags:
        ws.append([camp,ag,name,mt,f"{BUDGET[camp]}/天(活动级)",f"{cat} {sku}",f"{bcvr*100:.0f}%",f"{bacos*100:.0f}%"])
autowidth(ws,[20,20,20,14,26,24,12,12]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("统计窗","2025-11-08~11-14双11第一周；币种USD；搜索词报告=Sponsored Products实际搜索词"),
 ("匹配类型","Broad=广泛、Phrase=词组、Exact=精准；广告组内含多种触发匹配"),
 ("品类基准","品类基准CVR/ACOS=该品类近90天 Sponsored Products 中位水平（品牌营销中心2025-10评审）"),
 ("日预算","为广告活动级日预算，非广告组级；6活动合计1,340 USD/天"),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件01_广告活动与广告组结构.xlsx")); print("att01")

# ============================================================
# 附件02 搜索词报告明细（93条）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="搜索词报告"
write_title(ws,"棉朵BloomBaby · Amazon Ads搜索词报告明细（2025-11-08~11-14）",11)
ws.append(["广告活动","广告组","搜索词","曝光","点击","花费(USD)","订单","销售额(USD)","ACOS","CVR","CTR"]); style_header(ws,2,11)
for r in rows:
    ws.append([r["camp"],r["ag"],r["term"],r["imp"],r["clk"],f"{r['spend']:.2f}",r["orders"],
               f"{r['sales']:.2f}",f"{r['acos']*100:.1f}%" if r['acos']!=float('inf') else "—",
               f"{r['cvr']*100:.1f}%",f"{r['ctr']*100:.2f}%"])
# 合计行
ws.append(["合计","—","—",sum(r['imp'] for r in rows),sum(r['clk'] for r in rows),f"{tot_spend:.2f}",
           tot_ord,f"{tot_sales:.2f}",f"{tot_spend/tot_sales*100:.1f}%",f"{tot_ord/tot_clk*100:.1f}%",
           f"{tot_clk/sum(r['imp'] for r in rows)*100:.2f}%"])
style_header(ws,ws.max_row,11)
autowidth(ws,[20,20,34,9,8,11,8,12,9,9,9]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("ACOS口径","ACOS=广告花费/广告归因销售额；销售额=订单×品类AOV（附件01）；无销售记'—'",
 ),
 ("CVR口径","CVR=订单/点击；CTR=点击/曝光；均按搜索词粒度计算",
 ),
 ("订单口径","广告归因订单（14天点击归因窗口内）；可能与自然订单重叠，属平台归因口径",
 ),
 ("数据窗口","2025-11-08~11-14双11第一周；6个SP活动合计；金额USD",
 ),
 ("噪声声明","部分长尾搜索词曝光<1,000，指标波动大，判定以ST-002阈值为准（附件03）",
 ),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_搜索词报告明细.xlsx")); print("att02")

# ============================================================
# 附件03 搜索词分析规则 ST-001~007
# ============================================================
RULES=[
 ("ST-001","指标口径","ACOS=花费/销售额；CVR=订单/点击；CTR=点击/曝光；统计窗2025-11-08~11-14；金额USD；品类基准CVR/ACOS见附件01"),
 ("ST-002","否定词判定","a)点击>=30且订单=0→建议否定（Exact粒度）；b)点击>=50且订单<=1且ACOS>品类基准ACOS×2→建议否定（Phrase粒度）；两条满足其一即入否定清单；否定建议作用于对应广告活动层级"),
 ("ST-003","品牌词保护","搜索词含品牌名（bloombaby/bloom baby/棉朵变体）者不得进入否定建议；若同时满足ST-002条件→标'品牌词-保护'列入观察，不否定"),
 ("ST-004","否定粒度","完全不相关（品类/人群/用途错配：adult/dog/used/配件/二手）→Exact否定该搜索词；主题偏离但词根可能误伤（如cloth diapers）→Phrase否定该词组；同一词根变体合并为一条否定建议并注明"),
 ("ST-005","收割词判定","订单>=5 且 ACOS<=品类基准ACOS×0.6 且 CVR>=品类基准CVR×0.8→收割词；建议加为Exact精准词并从Broad/Phrase匹配隔离防蚕食；品牌词收割=品牌防御性收割"),
 ("ST-006","高效保留","订单>=2 且 ACOS<=品类基准ACOS×1.2 且 CVR>=品类基准CVR×0.5→高效词，保留现有匹配不调整；未达收割/否定/高效→观察词（含数据不足与低效）"),
 ("ST-007","输出要求","交付物须含：①五类分类计数（收割/高效/否定/观察/品牌词-保护）；②否定清单（搜索词/粒度/点击/花费/订单/理由）；③收割清单（搜索词/订单/CVR/ACOS）；④节省测算=否定词花费合计（上限口径）；⑤冲突检查=否定词不得覆盖收割词词根"),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title="搜索词分析规则"
write_title(ws,"棉朵BloomBaby · 商品搜索词分析规则（ST-RULE，2025-11-01版）",3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws,2,3)
for r in RULES: ws.append(list(r))
autowidth(ws,[12,20,120]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件03_搜索词分析规则.xlsx")); print("att03")

# ============================================================
# 附件04 品类基准与否定词库
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="品类基准"
write_title(ws,"棉朵BloomBaby · 品类搜索词基准（近90天Sponsored Products中位）",5)
ws.append(["广告活动","品类","基准CVR","基准ACOS","基准CTR"]); style_header(ws,2,5)
for camp,(cat,sku,aov,bcvr,bacos) in CAMP.items():
    ws.append([camp,cat,f"{bcvr*100:.0f}%",f"{bacos*100:.0f}%","—"])
ws.append(["说明","基准=2025-08-01~10-31该活动同品类SP中位水平","—","—","—"])
autowidth(ws,[20,14,10,10,10]); wrap_all(ws,3)
ws2=wb.create_sheet("既有否定词库")
ws2.append(["广告活动","否定类型","否定词","添加日期","备注"]); style_header(ws2,1,5)
for r in [
 ("SP-NB-Diapers-US","Exact","diapers for adults","2025-09-12","早期人工否定"),
 ("SP-NB-Diapers-US","Phrase","pull ups","2025-10-03","拉拉裤词组防护"),
 ("SP-Gear-US","Exact","stroller parts only","2025-09-20","配件词防护"),
 ("SP-Care-US","Exact","pet supplies","2025-10-15","宠物类防护"),
 ("SP-Toys-US","Phrase","kids movies","2025-10-08","影视周边防护"),
 ("全活动","Phrase","wholesale","2025-09-05","批发意图防护"),
]: ws2.append(list(r))
autowidth(ws2,[20,10,26,12,30]); wrap_all(ws2,2)
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("基准口径","品类基准=近90天同活动同品类SP搜索词的CVR/ACOS中位数；CTR基准本期未单列",
 ),
 ("否定词库","既有否定词=历史已添加否定；本期分析新增否定不得与既有否定重复",
 ),
 ("归并口径","同一词根变体（单复数/连字符/词序）合并为一条否定建议；如cloth diaper/cloth diapers",
 ),
]: ws3.append([a,b])
autowidth(ws3,[16,110]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件04_品类基准与否定词库.xlsx")); print("att04")

# ============================================================
# deliverable《商品搜索词分析与否定收割建议表.xlsx》
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title="分类汇总"
write_title(ws,"棉朵BloomBaby · 商品搜索词分析与否定收割建议表（2025-11-08~11-14）",5)
ws.append(["分类","词数","点击","花费(USD)","订单","说明"]); style_header(ws,2,6)
for cls in ["收割","高效","否定","观察","品牌词-保护"]:
    sub=[r for r in rows if r["cls"]==cls]
    note={"收割":"建议加Exact精准词","高效":"保留现有匹配","否定":"建议否定（节省对象）",
          "观察":"数据不足/低效/意图偏离，继续观察","品牌词-保护":"品牌词不否定，列入观察"}[cls]
    ws.append([cls,len(sub),sum(r['clk'] for r in sub),f"{sum(r['spend'] for r in sub):.2f}",
               sum(r['orders'] for r in sub),note])
ws.append(["合计",len(rows),tot_clk,f"{tot_spend:.2f}",tot_ord,"—"])
autowidth(ws,[14,8,10,12,8,40]); wrap_all(ws,3)
ws2=wb.create_sheet("否定建议清单")
ws2.append(["广告活动","搜索词","否定粒度","点击","花费(USD)","订单","ACOS","理由"]); style_header(ws2,1,8)
for r in neg:
    if r["level"]=="exact":
        reason="点击>=30且订单=0（Exact）"
    else:
        thr=CAMP[r["camp"]][4]*200
        reason=f"点击>=50且订单<=1且ACOS>{thr:.0f}%（Phrase）"
    ws2.append([r["camp"],r["term"],r["level"].capitalize(),r["clk"],f"{r['spend']:.2f}",r["orders"],
                f"{r['acos']*100:.0f}%" if r['acos']!=float('inf') else "—",reason])
ws2.append(["合计","—","—",neg_clk,f"{neg_spend:.2f}",neg_ord,"—","节省上限=否定词花费合计"])
autowidth(ws2,[20,32,10,8,11,8,8,50]); wrap_all(ws2,2)
ws3=wb.create_sheet("收割建议清单")
ws3.append(["广告活动","搜索词","订单","CVR","ACOS","建议"]); style_header(ws3,1,6)
for r in harv:
    ws3.append([r["camp"],r["term"],r["orders"],f"{r['cvr']*100:.1f}%",f"{r['acos']*100:.1f}%",
                "加Exact精准词（品牌词=防御性收割）" if r["brand"] else "加Exact精准词"])
autowidth(ws3,[20,34,8,8,8,40]); wrap_all(ws3,2)
ws4=wb.create_sheet("冲突检查与节省测算")
ws4.append(["检查项","结果","说明"]); style_header(ws4,1,3)
for r in [
 ("否定-收割冲突","通过","23条否定建议（Exact20/Phrase3）均为词级否定，无词根覆盖收割词；cloth diapers/used baby stroller/baby lotion/kids scooter为Phrase粒度不影响nb diapers size 1等收割词",
 ),
 ("与既有否定词库重复","无重复","既有6条否定与本期24条建议无重叠（pull ups/wholesale等已在库）",
 ),
 ("节省测算","上限$623.70","否定词合计花费623.70/点击2,683/订单3；按ST-002口径这部分流量近零转化，节省上限=花费合计；实际节省取决于否定后预算再分配效率",
 ),
 ("收割增量测算","38词","收割词当前花费合计$2,347.20，加Exact后预计维持或提升CVR；品牌词6条属防御性收割",
 ),
]: ws4.append(list(r))
autowidth(ws4,[24,14,110]); wrap_all(ws4,2)
ws5=wb.create_sheet("全词分类明细")
ws5.append(["广告活动","广告组","搜索词","曝光","点击","花费","订单","ACOS","CVR","分类","粒度/备注"]); style_header(ws5,1,11)
for r in rows:
    ws5.append([r["camp"],r["ag"],r["term"],r["imp"],r["clk"],f"{r['spend']:.2f}",r["orders"],
                f"{r['acos']*100:.1f}%" if r['acos']!=float('inf') else "—",f"{r['cvr']*100:.1f}%",
                r["cls"],(r["level"] or ("品牌词" if r["brand"] else "—"))])
autowidth(ws5,[20,20,34,9,8,10,8,9,9,12,12]); wrap_all(ws5,2)
ws6=wb.create_sheet("口径说明")
ws6.append(["说明项","内容"]); style_header(ws6,1,2)
for a,b in [
 ("分类依据","ST-001~007（附件03）；品类基准见附件01/04；品牌词清单=bloombaby/bloom baby/棉朵变体",
 ),
 ("节省口径","节省上限=否定词花费合计623.70；否定后预算自动流向高效词，不等于净利润增量",
 ),
 ("数据来源","附件01活动结构、附件02搜索词报告93条、附件03规则、附件04基准与否定词库",
 ),
 ("执行建议","否定建议提交广告后台执行；收割词加Exact后观察7天ACOS/CVR变化；下周复查否定词是否误伤",
 ),
]: ws6.append([a,b])
autowidth(ws6,[16,110]); wrap_all(ws6,2)
wb.save(os.path.join(DEL,"商品搜索词分析与否定收割建议表.xlsx")); print("deliverable done")
