#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056388795371302 · 库存分配与调拨工作流/计算渠道库存需求
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
渠道：Amazon US / Amazon EU(DE) / TikTok Shop US / Mercado Libre MX / 独立站US / 独立站EU / 天猫国际
仓组：美西池(FBA美西) / 欧洲池(FBA欧洲) / 墨西哥池(墨西哥海外仓) / 杭州池(杭州仓·天猫履约+补货中转)
"""
import json, math, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE,'attachments'); DEL = os.path.join(BASE,'deliverables'); TMP = os.path.join(BASE,'tmp')
os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True); os.makedirs(TMP,exist_ok=True)

def ci(x): return int(math.ceil(x-1e-9))

# ============ 1. SKU主数据（与_shared SKU总表一致） ============
# sku,品名,类目,杭州仓,FBA美西,FBA欧洲,墨西哥海外仓,在途合计,库龄>180占比,品牌Q4日均(=渠道日均合计)
SKUS=[
 ('NB-DB01','纸尿裤日用NB 40片装','消耗品',883,365,315,80,97,0.09,101),
 ('NB-Pull','拉拉裤NB 30片装','消耗品',270,391,44,12,144,0.15,273),
 ('FW-80','婴儿湿巾80抽','消耗品',738,511,166,137,4,0.16,75),
 ('BF-150','防胀气奶瓶150ml','喂养',794,404,226,93,23,0.10,225),
 ('FM-02','辅食料理机','喂养',895,151,85,24,201,0.06,211),
 ('SC-250','吸管杯250ml','喂养',424,177,121,130,205,0.01,276),
 ('BS-4P','婴儿床品4件套','家居',780,371,262,132,233,0.09,96),
 ('CM-90','护脊婴儿床垫90×190','家居',385,356,103,100,153,0.15,323),
 ('BS-300','二类婴儿洗发沐浴','洗护',739,142,233,149,157,0.11,391),
 ('TK-100','早教积木100pcs','玩具',224,566,342,97,75,0.10,368),
 ('BB-1000','轻便婴儿车','出行',124,91,100,112,212,0.06,267),
 ('CS-200','提篮式安全座椅','出行',625,138,183,61,238,0.04,82),
 ('MB-300','新生儿提篮','出行',149,81,168,98,214,0.16,147),
 ('HT-01','婴儿背带','出行',258,450,276,120,31,0.04,381),
 ('SW-60','婴儿感统球60cm','玩具',767,142,117,4,225,0.07,180),
]

# ============ 2. 渠道需求（件/日，7渠道合计=品牌Q4日均） ============
# (US,EU,TT,ML,IS_US,IS_EU,TM)
DEM={
 'NB-DB01':(40,22,13,7,9,6,4),
 'NB-Pull':(108,58,33,18,22,15,19),
 'FW-80':(28,16,10,6,7,4,4),
 'BF-150':(90,48,27,15,19,13,13),
 'FM-02':(84,45,26,14,18,12,12),
 'SC-250':(110,59,34,19,23,16,15),
 'BS-4P':(38,21,12,7,8,5,5),
 'CM-90':(122,74,40,24,37,26,0),
 'BS-300':(158,85,48,27,32,22,19),
 'TK-100':(148,79,45,25,30,21,20),
 'BB-1000':(108,62,35,20,25,17,0),
 'CS-200':(33,19,11,6,8,5,0),
 'MB-300':(58,34,19,11,14,11,0),
 'HT-01':(150,86,49,27,32,21,16),
 'SW-60':(72,41,23,13,17,10,4),
}
CHANNELS=[('Amazon US','US','美西池',45,1),('Amazon EU（德国站）','EU','欧洲池',50,1),
          ('TikTok Shop US','TT','美西池',21,2),('Mercado Libre MX','ML','墨西哥池',60,1),
          ('独立站（美国）','IS_US','美西池',30,3),('独立站（欧洲）','IS_EU','欧洲池',30,2),
          ('天猫国际/京东国际','TM','杭州池',30,1)]
CH_IDX={'US':0,'EU':1,'TT':2,'ML':3,'IS_US':4,'IS_EU':5,'TM':6}
NO_TM={'CM-90','BB-1000','CS-200','MB-300'}   # 大件不走保税仓

# ============ 3. 在途明细（目的仓,数量,ETA天） 合计=快照在途 ============
TRANSIT={
 'NB-DB01':[('美西',45,8),('欧洲',30,12),('墨西哥',12,20),('杭州',10,16)],
 'NB-Pull':[('美西',70,10),('欧洲',40,15),('墨西哥',20,22),('杭州',14,18)],
 'FW-80':[('美西',4,6)],
 'BF-150':[('美西',12,9),('欧洲',6,14),('杭州',5,12)],
 'FM-02':[('美西',95,11),('欧洲',60,16),('墨西哥',26,24),('杭州',20,19)],
 'SC-250':[('美西',100,9),('欧洲',62,13),('墨西哥',28,21),('杭州',15,17)],
 'BS-4P':[('美西',110,12),('欧洲',75,18),('墨西哥',30,26),('杭州',18,20)],
 'CM-90':[('美西',70,15),('欧洲',53,25),('墨西哥',30,42)],
 'BS-300':[('美西',75,10),('欧洲',48,15),('墨西哥',24,23),('杭州',10,19)],
 'TK-100':[('美西',35,8),('欧洲',22,14),('墨西哥',10,20),('杭州',8,16)],
 'BB-1000':[('美西',90,12),('欧洲',80,20),('墨西哥',42,45)],
 'CS-200':[('美西',100,10),('欧洲',80,15),('墨西哥',58,35)],
 'MB-300':[('美西',90,14),('欧洲',74,22),('墨西哥',50,38)],
 'HT-01':[('美西',16,7),('欧洲',10,12),('杭州',5,15)],
 'SW-60':[('美西',105,9),('欧洲',70,13),('墨西哥',35,25),('杭州',15,18)],
}
POOL_WHC={'美西':'美西池','欧洲':'欧洲池','墨西哥':'墨西哥池','杭州':'杭州池'}
POOL_STOCK={'美西池':'FBA美西','欧洲池':'FBA欧洲','墨西哥池':'墨西哥海外仓','杭州池':'杭州仓'}
POOL_EXIST={'美西池':4,'欧洲池':5,'墨西哥池':6,'杭州池':3}  # SKUS列索引(0=sku,1=name,2=类目,3=杭州,4=美西,5=欧洲,6=墨西哥)

# ============ 4. 计算引擎 ============
# 渠道目标库存
ch_target={}
for s,_,_,_,_,_,_,_,_,_ in SKUS:
    for cname,ck,pool,days,prio in CHANNELS:
        if ck=='TM' and s in NO_TM: continue
        d=DEM[s][CH_IDX[ck]]
        ch_target[(s,cname)]=ci(d*days)

# 池可用库存（现有+在途ETA≤30）
pool_avail={}; pool_transit_late={}; pool_demand={}; pool_daily={}
for s,_,_,_,_,_,_,_,_,_ in SKUS:
    for pool in ['美西池','欧洲池','墨西哥池','杭州池']:
        exist=SKUS[[r[0] for r in SKUS].index(s)][POOL_EXIST[pool]]
        tr_ok=sum(q for w,q,e in TRANSIT[s] if POOL_WHC[w]==pool and e<=30)
        tr_late=sum(q for w,q,e in TRANSIT[s] if POOL_WHC[w]==pool and e>30)
        pool_avail[(s,pool)]=exist+tr_ok
        pool_transit_late[(s,pool)]=tr_late
# 池日均需求与需求合计
for s,_,_,_,_,_,_,_,_,_ in SKUS:
    for cname,ck,pool,days,prio in CHANNELS:
        if ck=='TM' and s in NO_TM: continue
        d=DEM[s][CH_IDX[ck]]
        pool_daily[(s,pool)]=pool_daily.get((s,pool),0)+d
        pool_demand[(s,pool)]=pool_demand.get((s,pool),0)+ch_target[(s,cname)]

# 池内分配（优先级：美西 US>TT>IS_US；欧洲 EU>IS_EU；单渠道池直接）
alloc={}
for s,_,_,_,_,_,_,_,_,_ in SKUS:
    for pool in ['美西池','欧洲池','墨西哥池','杭州池']:
        chans=sorted([c for c in CHANNELS if c[2]==pool and not (c[1]=='TM' and s in NO_TM)],key=lambda c:c[4])
        rem=pool_avail[(s,pool)]
        for cname,ck,_,days,prio in chans:
            t=ch_target[(s,cname)]
            a=min(t,rem); rem=max(0,rem-a)
            alloc[(s,cname)]=a

# 汇总
rows_ch=[]; rows_pool=[]
for s,name,cat,hz,us,eu,mx,tr,age180,D in SKUS:
    for cname,ck,pool,days,prio in CHANNELS:
        if ck=='TM' and s in NO_TM: continue
        t=ch_target[(s,cname)]; a=alloc[(s,cname)]
        rows_ch.append(dict(sku=s,name=name,cat=cat,ch=cname,ck=ck,pool=pool,days=days,prio=prio,
            daily=DEM[s][CH_IDX[ck]],target=t,avail_pool=pool_avail[(s,pool)],alloc=a,
            gap=t-a,sat=round(a/t*100,1) if t>0 else 100))
    for pool in ['美西池','欧洲池','墨西哥池','杭州池']:
        exist={'美西池':us,'欧洲池':eu,'墨西哥池':mx,'杭州池':hz}[pool]
        pd=pool_daily.get((s,pool),0); pt=pool_demand.get((s,pool),0)
        av=pool_avail[(s,pool)]
        late=pool_transit_late[(s,pool)]
        # 池内分配合计
        pool_alloc=sum(alloc[(s,c[0])] for c in CHANNELS if c[2]==pool and (s,c[0]) in alloc)
        rows_pool.append(dict(sku=s,pool=pool,exist=exist,transit_ok=av-exist,transit_late=late,
            avail=av,daily=pd,target=pt,alloc=pool_alloc,gap=pt-pool_alloc,
            sat=round(pool_alloc/pt*100,1) if pt>0 else None,
            cover_days=round(av/pd,1) if pd>0 else None,
            high_age=age180>=0.15, stockout7=(av < pd*7) if pd>0 else False))

tot_target=sum(r['target'] for r in rows_ch); tot_alloc=sum(r['alloc'] for r in rows_ch)
summary=dict(
    skus=len(SKUS), ch_rows=len(rows_ch),
    target_total=tot_target, alloc_total=tot_alloc,
    sat_overall=round(tot_alloc/tot_target*100,1),
    gap_total=tot_target-tot_alloc,
    pool_rows=len(rows_pool),
    pools_demand=sum(1 for r in rows_pool if r['target']>0),
    pools_stockout7=sum(1 for r in rows_pool if r['stockout7']),
    pools_high_age=sum(1 for r in rows_pool if r['high_age']),
    transit_late_skus=sorted(set(s for s,_,_,_,_,_,_,_,_,_ in SKUS for w,q,e in TRANSIT[s] if e>30)),
    hangzhou_surplus=sum(r['avail']-r['target'] for r in rows_pool if r['pool']=='杭州池'),
)
# 双11开幕周断货风险池清单
summary['stockout7_list']=[(r['sku'],r['pool'],r['cover_days']) for r in rows_pool if r['stockout7']]
# 满足率分布
summary['sat_buckets']={'<50%':sum(1 for r in rows_ch if r['sat']<50),'50-80%':sum(1 for r in rows_ch if 50<=r['sat']<80),'80-100%':sum(1 for r in rows_ch if 80<=r['sat']<100),'100%':sum(1 for r in rows_ch if r['sat']==100)}
json.dump(dict(ch=rows_ch,pool=rows_pool,summary=summary),open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print(json.dumps(summary,ensure_ascii=False,indent=1,default=str))
print()
for r in rows_pool:
    if r['target']>0:
        print(f"{r['sku']:9s} {r['pool']:6s} 现有{r['exist']:5d} 在途OK{r['transit_ok']:4d} 延迟{r['transit_late']:3d} 可用{r['avail']:5d} 日均{r['daily']:4d} 目标{r['target']:6d} 分配{r['alloc']:6d} 满足{r['sat']}% 覆盖{r['cover_days']}天 {'断货7d' if r['stockout7'] else ''}")

# ============ 5. xlsx ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows_data,widths,title,notes=None,start_row=1):
    r=start_row; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and j>2: c.number_format='#,##0'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes=ws.cell(start_row+(2 if notes else 1)+1,1)

# ---------- 附件01 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU与渠道在售'
hdr=['SKU编码','商品名称','类目','品牌Q4日均需求(件/日)','在售渠道','未上架渠道','备注']
data=[]
for s,n,c,hz,us,eu,mx,tr,age,D in SKUS:
    ons=[cname for cname,ck,_,_,_ in CHANNELS if not (ck=='TM' and s in NO_TM)]
    off=[cname for cname,ck,_,_,_ in CHANNELS if ck=='TM' and s in NO_TM]
    note='大件/重货不走保税仓' if off else '全渠道在售'
    data.append([s,n,c,D,'、'.join(ons),'、'.join(off) if off else '—',note])
style_sheet(ws,hdr,data,[12,24,9,16,60,26,20],
 '棉朵BloomBaby · Q4渠道库存需求项目 · 附件01 SKU与渠道在售范围（基准2025-11-01）',
 notes=['口径说明：①品牌Q4日均需求=该SKU全部渠道Q4测算日均合计，分渠道拆分见附件02；②在售渠道以本表为准，未列渠道不计算需求；③天猫国际/京东国际仅承接体积重量可走保税仓的SKU，4个大件（CM-90、BB-1000、CS-200、MB-300）不在列。'])
wb.save(os.path.join(ATT,'附件01_SKU与渠道在售范围.xlsx'))

# ---------- 附件02 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道需求预测'
hdr=['SKU编码','商品名称','渠道','渠道代码','Q4日均需求(件/日)','需求说明']
data=[]
for s,n,c,hz,us,eu,mx,tr,age,D in SKUS:
    for cname,ck,pool,days,prio in CHANNELS:
        if ck=='TM' and s in NO_TM: continue
        d=DEM[s][CH_IDX[ck]]
        note={'US':'亚马逊北美主站','EU':'亚马逊欧洲德国站','TT':'TikTok短视频/直播渠道','ML':'墨西哥站长尾市场','IS_US':'独立站美国区','IS_EU':'独立站欧洲区','TM':'天猫国际/京东国际保税仓'}[ck]
        data.append([s,n,cname,ck,d,note])
style_sheet(ws,hdr,data,[12,24,18,9,16,26],
 '棉朵BloomBaby · 附件02 分渠道Q4需求预测（2025-11-01基准）',
 notes=['口径说明：①Q4日均需求覆盖双11/黑五/圣诞/年货节窗口的测算日均，已含大促与季节性系数；②同一SKU各渠道日均合计=品牌Q4日均需求（附件01）；③渠道代码与附件04渠道参数表一一对应。'])
wb.save(os.path.join(ATT,'附件02_分渠道需求预测.xlsx'))

# ---------- 附件03 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='分仓库存快照'
hdr=['SKU编码','商品名称','杭州仓(件)','FBA美西(件)','FBA欧洲(件)','墨西哥海外仓(件)','在途合计(件)','库龄>180天占比']
data=[[s,n,hz,us,eu,mx,tr,age] for s,n,c,hz,us,eu,mx,tr,age,D in SKUS]
style_sheet(ws,hdr,data,[12,24,11,11,11,14,11,13],
 '棉朵BloomBaby · 附件03 分仓库存快照（2025-10-31）',
 notes=['口径说明：①杭州仓同时承担天猫国际保税履约与FBA补货中转职能；②在途合计=本工作簿"在途订单明细"各目的仓数量之和；③库龄>180天占比用于高库龄标记（阈值见附件04 TR-08）。'])
ws2=wb.create_sheet('在途订单明细')
hdr2=['SKU编码','PO号','目的仓','数量(件)','ETA(天,自2025-11-01)','备注']
data2=[]; po=7700
for s,n,c,hz,us,eu,mx,tr,age,D in SKUS:
    for w,q,e in TRANSIT[s]:
        po+=1
        note='ETA>30天不计入可用库存' if e>30 else ''
        data2.append([s,f'PO-{po}',w,q,e,note])
style_sheet(ws2,hdr2,data2,[12,10,10,10,16,24],
 '棉朵BloomBaby · 在途订单明细（2025-10-31在途）',
 notes=['说明：目的仓取值：美西/FBA欧洲/墨西哥/杭州；ETA=最早预计到货日距2025-11-01天数；每SKU在途合计与库存快照页一致。'])
wb.save(os.path.join(ATT,'附件03_分仓库存与在途.xlsx'))

# ---------- 附件04 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道库存规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('TR-01','渠道目标库存','渠道目标库存(件)=ceil(Q4日均需求×渠道目标覆盖天数)；覆盖天数见本工作簿"渠道参数"表','全部在售SKU×渠道'),
 ('TR-02','仓组映射','Amazon US/TikTok Shop US/独立站(美国)→美西池(FBA美西)；Amazon EU/独立站(欧洲)→欧洲池(FBA欧洲)；Mercado Libre MX→墨西哥池(墨西哥海外仓)；天猫国际/京东国际→杭州池(杭州仓)','全部在售渠道'),
 ('TR-03','池可用库存','仓组可用库存(件)=池内现有可售+在途ETA≤30天(按目的仓)；ETA>30天在途不计入并标注"在途延迟"','全部SKU×仓组'),
 ('TR-04','池内分配优先级','美西池：Amazon US>TikTok Shop US>独立站(美国)；欧洲池：Amazon EU>独立站(欧洲)；墨西哥池与杭州池均为单渠道池无竞争','多渠道仓组'),
 ('TR-05','分配量口径','渠道分配量=min(渠道目标库存,按TR-04优先级顺序的剩余池可用库存)；渠道缺口=渠道目标库存−分配量','全部在售SKU×渠道'),
 ('TR-06','满足率口径','渠道满足率=分配量/渠道目标库存×100%；仓组满足率=Σ渠道分配量/Σ渠道目标库存×100%；均保留1位小数','全部组合'),
 ('TR-07','未上架处理','未在附件01在售渠道列出的SKU×渠道不计算需求、不输出分配行；天猫国际4个大件按此处理','天猫国际大件'),
 ('TR-08','高库龄标记','库龄>180天占比≥15%的SKU在仓组汇总中标注"高库龄"，不改变分配计算','全部SKU'),
 ('TR-09','断货风险口径','仓组可用库存<池日均需求×7时标注"双11开幕周断货风险"（开幕周=2025-11-08~11-14）','全部SKU×仓组'),
]
style_sheet(ws,hdr,[[a,b,c,d] for a,b,c,d in rules],[10,16,86,16],
 '棉朵BloomBaby · 附件04 渠道库存规则（TR-01~TR-09，本次计算唯一判定依据）',
 notes=['说明：以上规则为渠道库存需求计算与分配的唯一判定依据；未定义口径不得自行假设。'])
ws2=wb.create_sheet('渠道参数')
hdr2=['渠道','渠道代码','仓组','目标覆盖天数(天)','池内分配优先级','渠道说明']
data2=[]
for cname,ck,pool,days,prio in CHANNELS:
    data2.append([cname,ck,pool,days,prio,
        {'US':'亚马逊北美主站，FBA履约','EU':'亚马逊欧洲德国站，FBA履约','TT':'TikTok短视频/直播，波动大故覆盖天数短','ML':'墨西哥站长尾市场，头程长故覆盖天数长','IS_US':'独立站美国区，3PL履约','IS_EU':'独立站欧洲区，3PL履约','TM':'天猫国际/京东国际，杭州保税仓发货'}[ck]])
style_sheet(ws2,hdr2,data2,[18,9,10,14,14,34],
 '棉朵BloomBaby · 渠道参数表（覆盖天数与优先级唯一来源）',
 notes=['说明：目标覆盖天数为渠道备货口径（非周转目标）；优先级数字越小越优先，仅同仓组内比较。'])
wb.save(os.path.join(ATT,'附件04_渠道库存规则与参数.xlsx'))

# ---------- 附件05 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='大促日历'
hdr=['事件','时间窗','对渠道需求的影响','备注']
ev=[
 ('双11预售+现货','2025-10-20~11-21','美西/欧洲池Q4日均已含大促系数；开幕周11-08~11-14为现货高峰','现货期库存必须在11-08前到位'),
 ('黑五','2025-11-28~12-02','北美站短促爆发，Amazon US/TikTok US/独立站US需求尖峰','建议黑五前完成欧洲池补给'),
 ('圣诞季','2025-12-15~12-25','玩具/床品/大件礼赠需求；TK-100、BS-4P、BB-1000、CS-200、MB-300为主力','欧洲站圣诞礼赠占比高于美国站'),
 ('年货节','2026-01-10~02-17','纸尿裤/湿巾/洗护囤货；NB-DB01、NB-Pull、FW-80、BS-300需求二次抬升','墨西哥站圣诞-新年连假备货'),
 ('开学季','2026-02~03','SC-250、PT-03、NP-01、FM-02需求','不在本次Q4窗口，列示备查'),
]
style_sheet(ws,hdr,ev,[14,20,52,30],
 '棉朵BloomBaby · 附件05 Q4大促日历与渠道说明',
 notes=['说明：本表为需求背景参考；各渠道Q4日均需求已在附件02一次性测算，本表不再调整数值。'])
ws2=wb.create_sheet('渠道说明')
hdr2=['渠道','履约模式','库存特性','风险提示']
cd=[
 ('Amazon US','FBA美西','周转快、断货即丢排名','开幕周断货将直接损失大促流量'),
 ('Amazon EU（德国站）','FBA欧洲','头程45天，欧洲仓覆盖缓冲更长','圣诞季欧洲需求占比高'),
 ('TikTok Shop US','美西仓共用','达人直播带货波动大','覆盖天数仅21天，需高频补货'),
 ('Mercado Libre MX','墨西哥海外仓','西语长尾市场，动销慢但稳定','覆盖天数60天，头程长需提前锁量'),
 ('独立站（美国/欧洲）','3PL美西/欧洲','自有流量，需求波动受广告投放影响','广告计划变更会直接改变日均需求'),
 ('天猫国际/京东国际','杭州保税仓','跨境入仓备货周期长','大促前锁量，滞销库存沉淀风险高'),
]
style_sheet(ws2,hdr2,cd,[18,14,36,34],'棉朵BloomBaby · 渠道履约与库存说明',notes=None)
wb.save(os.path.join(ATT,'附件05_大促日历与渠道说明.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='渠道库存需求明细'
hdr=['SKU编码','商品名称','渠道','仓组','Q4日均需求(件/日)','覆盖天数(天)','渠道目标库存(件)','池可用库存(件)','分配优先级','分配量(件)','渠道缺口(件)','满足率%']
data=[]
for r in rows_ch:
    data.append([r['sku'],r['name'],r['ch'],r['pool'],r['daily'],r['days'],r['target'],r['avail_pool'],r['prio'],r['alloc'],r['gap'],r['sat']])
style_sheet(ws,hdr,data,[12,22,18,10,14,10,13,12,9,10,11,9],
 '棉朵BloomBaby · 渠道库存需求与分配建议表 · Sheet1 渠道库存需求明细（基准2025-11-01）',
 notes=['口径：渠道目标库存=ceil(Q4日均×覆盖天数)(TR-01)；池可用=现有+在途ETA≤30(TR-03)；分配按TR-04优先级取min(目标,剩余可用)(TR-05)；满足率=分配量/目标×100%(TR-06)；缺口=目标−分配量。'])

ws2=wb.create_sheet('仓组供需汇总')
hdr2=['SKU编码','商品名称','仓组','现有库存(件)','在途ETA≤30(件)','在途延迟ETA>30(件)','池可用(件)','池日均需求(件/日)','池目标合计(件)','池分配合计(件)','池缺口(件)','池满足率%','可用覆盖天数','断货/高库龄标记']
data2=[]
SKMAP={r[0]:r for r in SKUS}
for r in rows_pool:
    nm=SKMAP[r['sku']][1]
    flags=[]
    if r['stockout7']: flags.append('双11开幕周断货风险')
    if r['high_age']: flags.append('高库龄')
    if r['target']==0: flags.append('无渠道需求(补货缓冲)')
    data2.append([r['sku'],nm,r['pool'],r['exist'],r['transit_ok'],r['transit_late'],r['avail'],
        r['daily'],r['target'],r['alloc'],r['gap'],r['sat'] if r['sat'] is not None else '—',
        r['cover_days'] if r['cover_days'] is not None else '—','、'.join(flags)])
style_sheet(ws2,hdr2,data2,[12,22,10,11,13,14,10,13,12,12,10,10,12,22],
 '棉朵BloomBaby · 仓组供需汇总（SKU×仓组=15×4共60行）',
 notes=['口径：池可用=现有+在途ETA≤30；池目标合计=组内渠道目标库存之和；池分配合计=组内渠道分配量之和；可用覆盖天数=池可用÷池日均需求；断货风险=可用<池日均×7(TR-09)；高库龄=库龄>180天占比≥15%(TR-08)。'])

ws3=wb.create_sheet('异常与提示清单')
hdr3=['类别','对象','明细','依据规则','建议']
rows3=[]
for r in rows_pool:
    if r['stockout7']:
        rows3.append(['双11开幕周断货风险',f"{r['sku']}×{r['pool']}",f"池可用{r['avail']}件÷池日均{r['daily']}件/日={r['cover_days']}天<7天",'TR-09','优先安排调拨/空运补位，开幕周前必须覆盖'])
for r in rows_pool:
    if r['transit_late']>0:
        rows3.append(['在途延迟',f"{r['sku']}×{r['pool']}",f"在途{r['transit_late']}件ETA>30天未计入可用",'TR-03','跟催到货或评估替代供应商'])
for r in rows_pool:
    if r['high_age'] and r['target']>0:
        rows3.append(['高库龄',f"{r['sku']}×{r['pool']}",f"库龄>180天占比≥15%，池可用{r['avail']}件",'TR-08','优先出清呆滞批次，避免大促期库龄恶化'])
hz_sur=[r for r in rows_pool if r['pool']=='杭州池']
for r in hz_sur:
    if r['target']==0:
        rows3.append(['非渠道库存提示',f"{r['sku']}×杭州池",f"杭州仓{r['exist']}件无天猫渠道需求，全部为补货缓冲/可调拨源",'TR-02/TR-07','可作为海外池缺口的调拨来源（走调拨审批）'])
    elif r['gap']<0:
        rows3.append(['池内富余',f"{r['sku']}×杭州池",f"池可用{r['avail']}件>池目标{r['target']}件，富余{r['avail']-r['target']}件",'TR-05','富余部分可评估调拨至缺口池'])
style_sheet(ws3,hdr3,rows3,[16,26,56,12,30],
 '棉朵BloomBaby · 异常与提示清单',notes=None)

ws4=wb.create_sheet('汇总')
rows4=[['SKU数',summary['skus'],'附件01全部在售SKU'],
 ['SKU×渠道需求行数',summary['ch_rows'],'天猫国际4个大件未上架不计'],
 ['渠道目标库存合计(件)',f"{tot_target:,}",'Σceil(Q4日均×覆盖天数)'],
 ['渠道分配量合计(件)',f"{tot_alloc:,}",'按TR-04/05优先级分配'],
 ['整体满足率%',summary['sat_overall'],'分配合计/目标合计'],
 ['渠道缺口合计(件)',f"{summary['gap_total']:,}",'目标−分配'],
 ['SKU×仓组行数',summary['pool_rows'],'15SKU×4仓组'],
 ['有渠道需求的仓组数',summary['pools_demand'],'目标>0的组合'],
 ['双11开幕周断货风险池数',summary['pools_stockout7'],'可用<池日均×7'],
 ['在途延迟SKU数',len(summary['transit_late_skus']),'在途ETA>30天'],
 ['高库龄SKU×仓组数',summary['pools_high_age'],'库龄>180天占比≥15%'],
 ['杭州池富余合计(件)',f"{summary['hangzhou_surplus']:,}",'Σ(杭州池可用−目标)，含无需求SKU全部库存']]
style_sheet(ws4,['指标','数值','口径说明'],rows4,[30,16,40],'棉朵BloomBaby · 渠道库存需求汇总指标',notes=None)
wb.save(os.path.join(DEL,'渠道库存需求与分配建议表.xlsx'))
print('DELIVERABLE DONE')
