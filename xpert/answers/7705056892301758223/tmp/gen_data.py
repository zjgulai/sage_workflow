#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705056892301758223 监控关键词排名：双11第二周周度排名监控（40词×4站点）
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705056892301758223"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

MONITOR_DATE = "2025-11-15"          # 周六监测日（双11第二周）
WEEKS = ["W-2(11-01)","W-1(11-08)","W(11-15)"]
ALGO_WIN = ("2025-11-08","2025-11-15")  # KR-004c Google算法更新影响期（监测周，含核心更新11-10~14）
NEW_AGE_DAYS = 56                     # KR-004a 新品豁免窗口

# 关键词数据：kw, site, sku, product, target, rank_w-2, rank_w-1, rank_w, priority, comp
# comp = 竞品名（附件04有对应行）或None；brand/new/algo 由规则判定
KW = [
 # ---- Amazon US (14) ----
 ("baby diapers NB size","Amazon US","NB-DB01","纸尿裤日用NB",10, 8,9,14,"P0",None),
 ("BloomBaby diapers","Amazon US","NB-DB01","纸尿裤日用NB",3, 1,1,1,"P0","BRAND"),
 ("lightweight baby stroller","Amazon US","BB-1000","轻便婴儿车",20, 18,22,35,"P0",None),
 ("baby stroller travel","Amazon US","BB-1000","轻便婴儿车",30, 28,45,78,"P0","Thule"),
 ("anti colic baby bottle","Amazon US","BF-150","防胀气奶瓶150ml",15, 12,15,18,"P1",None),
 ("baby bottle set","Amazon US","BF-250","防胀气奶瓶250ml",25, 24,26,27,"P1",None),
 ("sensory ball baby","Amazon US","SW-60","婴儿感统球60cm",20, 19,20,21,"P2",None),
 ("crib mattress baby","Amazon US","CM-90","护脊婴儿床垫90×190",25, 30,38,52,"P0","SnugNest"),
 ("baby crib bedding set","Amazon US","BS-4P","婴儿床品4件套",30, 33,41,55,"P1",None),
 ("baby food maker","Amazon US","FM-02","辅食料理机",15, 14,16,17,"P1",None),
 ("sippy cup straw","Amazon US","SC-250","吸管杯250ml",20, 18,19,20,"P2",None),
 ("BloomBaby official store","Amazon US","—","品牌官方店",5, 4,4,5,"P0","BRAND"),
 ("baby wipe sensitive","Amazon US","FW-80","婴儿湿巾80抽",10, 9,11,15,"P0",None),
 ("newborn baby carrier","Amazon US","HT-01","婴儿背带",30, 32,35,48,"P1","Ergobaby"),
 # ---- Amazon EU (10) ----
 ("baby windeln size NB","Amazon EU","NB-DB01","纸尿裤日用NB",10, 9,10,12,"P0",None),
 ("leichter kinderwagen","Amazon EU","BB-1000","轻便婴儿车",20, 22,28,44,"P0",None),
 ("foppeflasche anti kolik","Amazon EU","BF-150","防胀气奶瓶150ml",15, 16,19,26,"P1",None),
 ("kinderwagen reisewagen","Amazon EU","BB-1100","双人折叠婴儿车",25, 24,27,33,"P1",None),
 ("wickelaufsatz baby","Amazon EU","MB-300","新生儿提篮",20, 21,24,29,"P2",None),
 ("baby sleeping bag","Amazon EU","SW-01","防惊跳睡袋",15, 14,15,16,"P1",None),
 ("changing mat waterproof","Amazon EU","MP-60","隔尿床笠60×80",20, 19,22,31,"P1",None),
 ("baby bath wash","Amazon EU","BS-300","二类婴儿洗发沐浴",15, 13,14,15,"P1",None),
 ("montessori toys baby","Amazon EU","TK-100","早教积木100pcs",25, 26,30,38,"P1",None),
 ("baby strampler set","Amazon EU","CM-Winter","加厚连体睡衣NB",20, 19,23,34,"P2",None),
 # ---- Google 独立站 (8) ----
 ("BloomBaby","Google 独立站","—","品牌词",1, 1,1,1,"P0","BRAND"),
 ("lightweight baby stroller","Google 独立站","BB-1000","轻便婴儿车",5, 4,5,7,"P0",None),
 ("organic baby wipes","Google 独立站","FW-80","婴儿湿巾80抽",10, 11,14,22,"P1",None),
 ("baby playmat sensory","Google 独立站","SW-60","婴儿感统球60cm",8, 9,12,18,"P2",None),
 ("christmas toys baby","Google 独立站","TK-Xmas","圣诞主题积木",20, 45,38,29,"P2","NEW"),
 ("baby bottle set","Google 独立站","BF-250","防胀气奶瓶250ml",10, 10,14,30,"P1","ALGO"),
 ("baby bedding set","Google 独立站","BS-4P","婴儿床品4件套",10, 10,11,13,"P2",None),
 ("BloomBaby coupon","Google 独立站","—","品牌优惠词",3, 3,9,16,"P1","BRAND"),
 # ---- TikTok Shop (8) ----
 ("baby diaper haul","TikTok Shop","NB-DB01","纸尿裤日用NB",15, 14,16,19,"P1",None),
 ("stroller review","TikTok Shop","BB-1000","轻便婴儿车",20, 18,25,47,"P0","Uppababy"),
 ("baby shower gifts","TikTok Shop","—","品类词",25, 24,30,105,"P1",None),
 ("newborn essentials","TikTok Shop","MB-300","新生儿提篮",20, 22,26,34,"P1",None),
 ("eco baby wipes","TikTok Shop","FW-80","婴儿湿巾80抽",15, 16,18,20,"P2",None),
 ("baby sensory toys","TikTok Shop","SW-60","婴儿感统球60cm",20, 19,21,24,"P2",None),
 ("BloomBaby live","TikTok Shop","—","品牌直播词",5, 5,6,7,"P0","BRAND"),
 ("crib mattress organic","TikTok Shop","CM-90","护脊婴儿床垫90×190",15, 17,21,33,"P1","Avocado"),
]

NEW_LAUNCH = {"TK-Xmas":"2025-10-20"}   # 附件01/04新品上架日
BRAND_KW = {"BloomBaby","BloomBaby diapers","BloomBaby official store","BloomBaby coupon","BloomBaby live"}

# 竞品动态（附件04）：comp, keyword, site, comp_w-1, comp_w, note
COMP = [
 ("Thule","baby stroller travel","Amazon US",12,4,"竞品大促加投同词广告+自然位上升"),
 ("SnugNest","crib mattress baby","Amazon US",20,11,"竞品内容营销发力"),
 ("Ergobaby","newborn baby carrier","Amazon US",8,3,"竞品品牌词外溢"),
 ("Uppababy","stroller review","TikTok Shop",15,6,"竞品达人矩阵投放"),
 ("Avocado","crib mattress organic","TikTok Shop",9,4,"竞品TikTok直播加码"),
 ("Pampers","baby diapers NB size","Amazon US",5,5,"竞品排名稳定，无恶化"),
 ("Joovy","lightweight baby stroller","Amazon US",7,6,"竞品小幅上升未达阈值"),
]

def band(t,w):
    if w>100: return "未上榜"
    if w<=t: return "达标带"
    if w<=t+10: return "预警带"
    return "异常带"

def drop(r2,r1,w): return w-r1          # 正值=下降位数
def trend(r2,r1,w): return r2<r1<w       # 连续2周数字递增=持续下滑

results=[]
for kw,site,sku,prod,t,r2,r1,w,pri,comp in KW:
    b=band(t,w); d=drop(r2,r1,w); tr=trend(r2,r1,w)
    # KR-004 豁免判定
    exempt=None
    if comp=="NEW" or sku in NEW_LAUNCH:
        # 上架日距监测日天数
        from datetime import date
        ld=date.fromisoformat(NEW_LAUNCH.get(sku,"2000-01-01"))
        md=date.fromisoformat(MONITOR_DATE)
        age=(md-ld).days
        if age<NEW_AGE_DAYS: exempt=f"新品爬坡（上架{age}天<56天）"
    if exempt is None and kw in BRAND_KW:
        if b=="异常带" or b=="未上榜": exempt="品牌词（不判异常带）"
    if exempt is None and site=="Google 独立站" and d>15 and ALGO_WIN[0]<=MONITOR_DATE<=ALGO_WIN[1]:
        exempt="算法波动（Google核心更新窗口，跌幅>15位待复测）"
    # KR-005 竞争性恶化
    comp_worse=False; comp_note=""
    if comp and comp not in ("BRAND","NEW","ALGO"):
        for cname,ckw,csite,cr1,cw,note in COMP:
            if cname==comp and ckw==kw:
                comp_rise=cr1-cw   # 竞品rank数字下降=上升
                if comp_rise>=5 and d>=10:
                    comp_worse=True; comp_note=f"竞品{comp}同词上升{comp_rise}位(→{cw})+我方周跌{d}位"
    # KR-006 分级
    if exempt:
        sev="豁免"; action="继续监测，下周复测"
    elif b=="未上榜":
        sev="红色"; action="24h内响应：检查listing可索引性/广告护排名/申诉"
    elif b=="异常带":
        if d>=20: sev="红色"; action="24h内响应：加广告护排名+优化listing关键词+评估价格竞争力"
        elif d>=10 and comp_worse: sev="红色"; action="24h内响应：竞争性恶化，启用广告守位+内容压制+价格匹配评估"
        else: sev="橙色"; action="48h内响应：优化listing关键词密度+评估广告补位"
    elif b=="预警带":
        if d>=10: sev="橙色"; action="48h内响应：预警带重度下滑，排查listing变更与竞品动作"
        else: sev="黄色"; action="周报提示：持续观察，下周复测"
    else:  # 达标带
        sev="黄色" if tr else "绿色"
        action="周报提示：达标带内但连续下滑，关注listing更新" if tr else "正常监测"
    results.append(dict(kw=kw,site=site,sku=sku,prod=prod,t=t,r2=r2,r1=r1,w=w,
                        band=b,drop=d,trend=tr,exempt=exempt,comp_worse=comp_worse,
                        comp_note=comp_note,sev=sev,action=action,pri=pri,comp=comp))

sev_count={}
for r in results: sev_count[r["sev"]]=sev_count.get(r["sev"],0)+1
site_count={}
for r in results: site_count[r["site"]]=site_count.get(r["site"],0)+1
stats=dict(results=results,sev_count=sev_count,site_count=site_count,
           total=len(results),monitor_date=MONITOR_DATE)
json.dump(stats,open(os.path.join(TMP,"derived.json"),"w"),ensure_ascii=False,indent=1,default=str)
print("severity:",sev_count,"sites:",site_count,"total:",len(results))
for r in results:
    if r["sev"] in ("红色","橙色","豁免"):
        print(f"{r['sev']:3s} {r['site']:12s} {r['kw']:32s} T{r['t']} {r['r2']}→{r['r1']}→{r['w']} band={r['band']} drop={r['drop']} trend={r['trend']} exempt={r['exempt']} comp={r['comp_worse']}")

# ============================================================
# 附件01 关键词清单与目标
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="关键词清单"
write_title(ws,"棉朵BloomBaby · 核心关键词清单与目标（监测基准日2025-11-15）",7)
ws.append(["关键词","站点","关联SKU","商品","目标排名","优先级","上架日期"]); style_header(ws,2,7)
for kw,site,sku,prod,t,r2,r1,w,pri,comp in KW:
    ws.append([kw,site,sku,prod,f"<= {t}",pri,NEW_LAUNCH.get(sku,"—")])
style_header(ws,ws.max_row,7)
autowidth(ws,[32,14,12,22,10,8,12]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("监测范围","Amazon US/EU、Google独立站、TikTok Shop四站点核心词共40个；品牌词/品类词/长尾词混合",
 ),
 ("目标排名","目标排名=该词期望进入的自然排名位次（数字越小越靠前）；<=表示达标线",
 ),
 ("优先级","P0=核心成交词（品牌/大词）；P1=重要长尾；P2=观察词",
 ),
 ("上架日期","关联SKU上架日期；TK-Xmas圣诞积木2025-10-20上架（新品豁免判定依据，KR-004a）",
 ),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件01_关键词清单与目标.xlsx")); print("att01")

# ============================================================
# 附件02 排名监测明细（近3周）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="排名监测明细"
write_title(ws,"棉朵BloomBaby · 关键词自然排名监测明细（2025-11-01/08/15三期）",6)
ws.append(["关键词","站点","W-2(11-01)","W-1(11-08)","W(11-15)","目标排名"]); style_header(ws,2,6)
for kw,site,sku,prod,t,r2,r1,w,pri,comp in KW:
    ws.append([kw,site,r2,r1,w,f"<= {t}"])
autowidth(ws,[32,14,12,12,12,10]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("排名口径","自然搜索排名位次（不含广告位/不含Sponsored）；数字越小排名越高",
 ),
 ("未上榜口径","实测排名>100记为未上榜；计算跌幅时按105处理（附件02中>100词记105）",
 ),
 ("监测时点","每周六10:00-12:00（美西时间）各站点同词取最高自然排名；缺测记'—'",
 ),
 ("数据窗口","W-2=2025-11-01、W-1=2025-11-08、W=2025-11-15；双11大促第二周",
 ),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_排名监测明细.xlsx")); print("att02")

# ============================================================
# 附件03 排名监控规则 KR-001~007
# ============================================================
RULES=[
 ("KR-001","目标带判定","本周排名w与目标排名T比较：w<=T→达标带；T<w<=T+10→预警带；T+10<w<=100→异常带；w>100→未上榜（严重异常）；w>100时计算跌幅按105处理"),
 ("KR-002","周跌幅判定","周跌幅=本周rank-上周rank（正值=排名下降位数）：>=20位→重度跌幅；10~19位→中度跌幅；<10位→轻度跌幅；负值=排名上升"),
 ("KR-003","趋势下滑判定","rank(W-2)<rank(W-1)<rank(W)（连续2周排名数字递增）→持续下滑趋势；达标带内亦标注"),
 ("KR-004","豁免规则","a)新品词：关联SKU上架<56天（附件01上架日期）→标'豁免-新品爬坡'，不判异常带；b)品牌词：关键词含品牌名（BloomBaby/棉朵）且落入异常带/未上榜→标'豁免-品牌词'；c)算法波动：Google站点本周监测期（2025-11-08~11-15，含附件04核心算法更新11-10~14）单周跌幅>15位→标'豁免-算法波动待复测'；豁免词不触发KR-001~003告警但继续监测"),
 ("KR-005","竞争性恶化判定","附件04竞品动态表：同词竞品排名上升>=5位（竞品rank数字下降）且我方周跌幅>=10位→竞争性恶化；用于KR-006红色升级"),
 ("KR-006","预警分级","红色=P0：未上榜；或异常带+重度跌幅(>=20)；或异常带+中度跌幅(10~19)+竞争性恶化。橙色=P1：异常带未达红色；或预警带+中度跌幅(>=10)。黄色=P2：预警带；或达标带内KR-003下滑。绿色：达标带且无下滑。处置时限：红24h/橙48h/黄周报提示"),
 ("KR-007","数据口径","排名=自然排名位（广告位不计）；>100记未上榜（计算按105）；每周取周六监测最高排名；缺测'—'；本规则适用于全部40个监测词"),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title="排名监控规则"
write_title(ws,"棉朵BloomBaby · 关键词排名监控规则（KR-RULE，2025-10-20版）",3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws,2,3)
for r in RULES: ws.append(list(r))
autowidth(ws,[12,20,120]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件03_排名监控规则.xlsx")); print("att03")

# ============================================================
# 附件04 竞品动态与外部事件
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="竞品动态"
write_title(ws,"棉朵BloomBaby · 竞品排名动态（2025-11-01~11-15）",7)
ws.append(["关键词","站点","竞品","竞品W-1排名","竞品W排名","竞品变化","备注"]); style_header(ws,2,7)
for cname,ckw,csite,cr1,cw,note in COMP:
    site = "Amazon US" if ckw in [k[0] for k in KW if k[1]=="Amazon US"] else "TikTok Shop"
    # 精确站点：按关键词找
    site = [k[1] for k in KW if k[0]==ckw][0]
    ws.append([ckw,site,cname,cr1,cw,f"{cr1}→{cw}（上升{cr1-cw}位）" if cr1>cw else f"{cr1}→{cw}",note])
ws.append(["说明","—","—","—","—","—","竞品排名=同词自然排名监测；上升=数字变小"])
autowidth(ws,[30,14,14,14,12,20,50]); wrap_all(ws,3)
ws2=wb.create_sheet("外部事件")
ws2.append(["事件","日期/窗口","影响","处置口径"]); style_header(ws2,1,4)
for r in [
 ("Google核心算法更新","核心更新日2025-11-10~11-14，影响期=本监测周2025-11-08~11-15","Google站点自然排名大幅波动；单周跌幅>15位的词建议下周复测","KR-004c：Google站+本周监测期+跌幅>15位三条件成立标'豁免-算法波动待复测'"),
 ("双11大促第二周","2025-11-08~11-14","全站点付费流量竞争加剧，自然排名普遍承压","大促期排名波动属正常竞争环境，分级判定照常执行"),
 ("TK-Xmas圣诞积木上架","2025-10-20","新品爬坡期，上架26天<56天","KR-004a：新品词豁免异常带判定"),
 ("BB-Rain雨罩上架","2025-09-15","上架62天>56天，已出新品豁免窗口","不适用KR-004a"),
]: ws2.append(list(r))
autowidth(ws2,[24,22,60,60]); wrap_all(ws2,2)
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("竞品口径","竞品排名=同一关键词下竞品自然排名（周六同时段监测）；仅列入附件01监测词对应的竞品",
 ),
 ("豁免窗口","算法豁免仅适用Google站点+更新窗口2025-11-10~14+单周跌幅>15位三条件同时成立",
 ),
 ("新品窗口","新品豁免=上架<56天；TK-Xmas上架2025-10-20距监测日26天适用；BB-Rain上架62天不适用",
 ),
]: ws3.append([a,b])
autowidth(ws3,[16,110]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件04_竞品动态与外部事件.xlsx")); print("att04")

# ============================================================
# deliverable《关键词排名监控周报.xlsx》
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title="监控总览"
write_title(ws,"棉朵BloomBaby · 关键词排名监控周报（监测日2025-11-15）",6)
ws.append(["项目","数值","说明"]); style_header(ws,2,3)
for r in [
 ("监测词总数","40","Amazon US 14 / Amazon EU 10 / Google 8 / TikTok 8"),
 ("红色预警",str(sev_count.get("红色",0)),"P0：24h内响应"),
 ("橙色预警",str(sev_count.get("橙色",0)),"P1：48h内响应"),
 ("黄色提示",str(sev_count.get("黄色",0)),"P2：周报提示持续观察"),
 ("绿色正常",str(sev_count.get("绿色",0)),"达标带无下滑"),
 ("豁免",str(sev_count.get("豁免",0)),"新品/品牌词/算法波动，不告警继续监测"),
 ("竞争性恶化",str(sum(1 for r in results if r['comp_worse'])),"KR-005：竞品同词上升>=5位+我方周跌>=10位"),
 ("持续下滑趋势",str(sum(1 for r in results if r['trend'])),"KR-003：连续2周排名数字递增"),
]: ws.append(list(r))
autowidth(ws,[20,10,80]); wrap_all(ws,3)
ws2=wb.create_sheet("预警与异常清单")
ws2.append(["级别","关键词","站点","SKU","目标","W-2→W-1→W","带","周跌幅","趋势","命中规则","处置建议"]); style_header(ws2,1,11)
order={"红色":0,"橙色":1,"黄色":2,"绿色":3,"豁免":4}
for r in sorted(results,key=lambda x:(order[x["sev"]],x["site"],x["kw"])):
    if r["sev"] in ("红色","橙色","豁免"):
        rules=[]
        if r["exempt"]: rules.append(f"KR-004({r['exempt']})")
        else:
            rules.append(f"KR-001({r['band']})")
            if r["drop"]>=10: rules.append(f"KR-002({r['drop']}位)")
            if r["trend"]: rules.append("KR-003")
            if r["comp_worse"]: rules.append("KR-005")
            rules.append("KR-006")
        ws2.append([r["sev"],r["kw"],r["site"],r["sku"],f"<={r['t']}",
                    f"{r['r2']}→{r['r1']}→{r['w']}",r["band"],f"{r['drop']}位" if r["drop"]>0 else f"+{-r['drop']}位(升)",
                    "是" if r["trend"] else "否","+".join(rules),r["action"]])
autowidth(ws2,[8,30,14,12,8,16,10,9,8,40,50]); wrap_all(ws2,2)
ws3=wb.create_sheet("黄色提示清单")
ws3.append(["关键词","站点","目标","W-2→W-1→W","带","周跌幅","趋势","提示"]); style_header(ws3,1,8)
for r in results:
    if r["sev"]=="黄色":
        ws3.append([r["kw"],r["site"],f"<={r['t']}",f"{r['r2']}→{r['r1']}→{r['w']}",r["band"],
                    f"{r['drop']}位" if r["drop"]>0 else f"+{-r['drop']}位(升)","是" if r["trend"] else "否",
                    "预警带持续观察" if r["band"]=="预警带" else "达标带内连续下滑，关注listing更新"])
autowidth(ws3,[30,14,8,16,10,9,8,40]); wrap_all(ws3,2)
ws4=wb.create_sheet("全词判定明细")
ws4.append(["关键词","站点","SKU","目标","W-2","W-1","W","带","周跌幅","趋势","豁免","竞争性","级别"]); style_header(ws4,1,13)
for r in results:
    ws4.append([r["kw"],r["site"],r["sku"],f"<={r['t']}",r["r2"],r["r1"],r["w"],r["band"],
                f"{r['drop']}位" if r["drop"]>0 else f"+{-r['drop']}位(升)","是" if r["trend"] else "否",
                r["exempt"] or "—","是" if r["comp_worse"] else "否",r["sev"]])
autowidth(ws4,[30,14,12,8,7,7,7,10,9,8,30,8,8]); wrap_all(ws4,2)
ws5=wb.create_sheet("竞品动态与外部事件")
ws5.append(["类型","内容","影响","处置"]); style_header(ws5,1,4)
for r in [
 ("竞品动态","Thule/SnugNest/Ergobaby/Uppababy/Avocado五词竞品同词上升5~9位","我方对应词竞争性恶化（KR-005）","红色词24h内启用广告守位+内容压制"),
 ("算法更新","Google核心更新2025-11-10~14（影响期=监测周11-08~15）","Google站1词（baby bottle set）跌幅16位>15位","豁免-算法波动待复测，下周复测"),
 ("新品爬坡","TK-Xmas上架26天<56天","christmas toys baby词预警带但持续上升45→38→29","豁免-新品爬坡，不干预"),
 ("品牌词","BloomBaby coupon词异常带16","品牌词不判异常","豁免-品牌词，监测继续"),
 ("大促环境","双11第二周付费竞争加剧","全站点自然排名普遍承压","分级判定照常，红/橙按时限响应"),
]: ws5.append(list(r))
autowidth(ws5,[14,60,40,50]); wrap_all(ws5,2)
ws6=wb.create_sheet("口径说明")
ws6.append(["说明项","内容"]); style_header(ws6,1,2)
for a,b in [
 ("判定依据","KR-001~007（附件03）；豁免条件与竞品数据见附件04",
 ),
 ("分级口径","红=P0(24h)/橙=P1(48h)/黄=P2(周报)/绿=正常/豁免=不告警；P0词红色须总监知会",
 ),
 ("数据来源","附件01关键词清单、附件02三期排名、附件03规则、附件04竞品与事件",
 ),
 ("下周动作","红色词24h内完成广告守位/内容压制；橙色48h内优化listing；豁免词下周复测；黄色持续观察",
 ),
]: ws6.append([a,b])
autowidth(ws6,[16,110]); wrap_all(ws6,2)
wb.save(os.path.join(DEL,"关键词排名监控周报.xlsx")); print("deliverable done")
