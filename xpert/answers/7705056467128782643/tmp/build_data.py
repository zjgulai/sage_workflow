#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056467128782643 · 库存分配与调拨工作流/提交库存调拨审批
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
与任务2同一世界观：15 SKU、4仓组、Q4日均需求、分仓库存与在途。
调拨逻辑：目标仓4周覆盖目标 vs 池可用 → 缺口 → 杭州仓可调量 → 箱规取整 → 成本审批。
"""
import json, math, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT=os.path.join(BASE,'attachments'); DEL=os.path.join(BASE,'deliverables'); TMP=os.path.join(BASE,'tmp')
os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True); os.makedirs(TMP,exist_ok=True)
def ci(x): return int(math.ceil(x-1e-9))

# ============ 1. SKU（同任务2口径） ============
# sku,品名,类目,杭州仓,FBA美西,FBA欧洲,墨西哥,在途合计,库龄>180占比,效期(月),状态,箱规(件/箱)
SKUS=[
 ('NB-DB01','纸尿裤日用NB 40片装','消耗品',883,365,315,80,97,0.09,0,'正常',48),
 ('NB-Pull','拉拉裤NB 30片装','消耗品',270,391,44,12,144,0.15,0,'正常',36),
 ('FW-80','婴儿湿巾80抽','消耗品',738,511,166,137,4,0.16,0,'正常',60),
 ('BF-150','防胀气奶瓶150ml','喂养',794,404,226,93,23,0.10,0,'正常',50),
 ('FM-02','辅食料理机','喂养',895,151,85,24,201,0.06,0,'正常',10),
 ('SC-250','吸管杯250ml','喂养',424,177,121,130,205,0.01,0,'正常',60),
 ('BS-4P','婴儿床品4件套','家居',780,371,262,132,233,0.09,0,'正常',20),
 ('CM-90','护脊婴儿床垫90×190','家居',385,356,103,100,153,0.15,0,'正常',4),
 ('BS-300','二类婴儿洗发沐浴','洗护',739,142,233,149,157,0.11,2,'正常',48),
 ('TK-100','早教积木100pcs','玩具',224,566,342,97,75,0.10,0,'正常',24),
 ('BB-1000','轻便婴儿车','出行',124,91,100,112,212,0.06,0,'正常',2),
 ('CS-200','提篮式安全座椅','出行',625,138,183,61,238,0.04,0,'正常',6),
 ('MB-300','新生儿提篮','出行',149,81,168,98,214,0.16,0,'清库中',8),
 ('HT-01','婴儿背带','出行',258,450,276,120,31,0.04,0,'正常',40),
 ('SW-60','婴儿感统球60cm','玩具',767,142,117,4,225,0.07,0,'正常',30),
]
# ============ 2. 渠道需求（件/日，同任务2） ============
DEM={
 'NB-DB01':(40,22,13,7,9,6,4),'NB-Pull':(108,58,33,18,22,15,19),
 'FW-80':(28,16,10,6,7,4,4),'BF-150':(90,48,27,15,19,13,13),
 'FM-02':(84,45,26,14,18,12,12),'SC-250':(110,59,34,19,23,16,15),
 'BS-4P':(38,21,12,7,8,5,5),'CM-90':(122,74,40,24,37,26,0),
 'BS-300':(158,85,48,27,32,22,19),'TK-100':(148,79,45,25,30,21,20),
 'BB-1000':(108,62,35,20,25,17,0),'CS-200':(33,19,11,6,8,5,0),
 'MB-300':(58,34,19,11,14,11,0),'HT-01':(150,86,49,27,32,21,16),
 'SW-60':(72,41,23,13,17,10,4),
}
CH_IDX={'US':0,'EU':1,'TT':2,'ML':3,'IS_US':4,'IS_EU':5,'TM':6}
CHANNELS=[('Amazon US','US'),('Amazon EU（德国站）','EU'),('TikTok Shop US','TT'),
 ('Mercado Libre MX','ML'),('独立站（美国）','IS_US'),('独立站（欧洲）','IS_EU'),('天猫国际/京东国际','TM')]
NO_TM={'CM-90','BB-1000','CS-200','MB-300'}
# ============ 3. 在途明细（同任务2） ============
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
POOL_COL={'美西池':4,'欧洲池':5,'墨西哥池':6,'杭州池':3}   # SKUS列索引
# ============ 4. 调拨线路 ============
LINES={
 'L1':('杭州仓→FBA美西',8,10),
 'L2':('杭州仓→FBA欧洲',12,18),
 'L3':('杭州仓→墨西哥海外仓',15,30),
 'L4':('FBA美西→FBA欧洲',6,12),
}
OPEN_WEEK_END='2025-11-14'

def appr(a): return '仓储经理' if a<=5000 else ('供应链经理' if a<=50000 else '供应链总监')

# ============ 5. 计算引擎 ============
# 池日均/周均/目标(4周)/可用
pool_daily={}; pool_weekly={}; pool_target={}; pool_avail={}
for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS:
    pd={'美西池':0,'欧洲池':0,'墨西哥池':0,'杭州池':0}
    for cname,ck in CHANNELS:
        if ck=='TM' and s in NO_TM: continue
        w={'US':'美西池','TT':'美西池','IS_US':'美西池','EU':'欧洲池','IS_EU':'欧洲池','ML':'墨西哥池','TM':'杭州池'}[ck]
        pd[w]+=DEM[s][CH_IDX[ck]]
    for p in pd:
        pool_daily[(s,p)]=pd[p]; pool_weekly[(s,p)]=pd[p]*7
        pool_target[(s,p)]=ci(pd[p]*7*4)
        exist={'美西池':us,'欧洲池':eu,'墨西哥池':mx,'杭州池':hz}[p]
        tr_ok=sum(q for w,q,e in TRANSIT[s] if POOL_WHC[w]==p and e<=30)
        pool_avail[(s,p)]=exist+tr_ok

# 调出可调量（杭州仓）：现有−自身4周目标；在途→杭州不计入（未到货）
hz_avail={s:{'美西池':us,'欧洲池':eu,'墨西哥池':mx,'杭州池':hz} for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS}
def hz_can_ship(s):
    row=next(r for r in SKUS if r[0]==s)
    hz=row[3]
    own_t=pool_target[(s,'杭州池')]
    return max(0,hz-own_t)

# 状态/效期约束
EXCLUDE_STATUS={'MB-300'}         # 清库中：不补货不调拨
EXP_BLOCK={'BS-300'}              # 剩余效期2月<3月：不得调拨出库

# 生成调拨单：SKU×目标池（美西/欧洲/墨西哥），源=杭州仓L1/L2/L3
# TR-03可调量为同SKU全部目标仓共享的一次性额度：按目标仓顺序
# （FBA美西→FBA欧洲→墨西哥海外仓）依次扣减，前序调拨量从可调量中扣除后再算后序。
lines=[]
for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS:
    if s in EXCLUDE_STATUS: continue
    exp_block = s in EXP_BLOCK
    can_total = hz_can_ship(s)
    can_pool = can_total
    for tgt,pool,lk in [('FBA美西','美西池','L1'),('FBA欧洲','欧洲池','L2'),('墨西哥海外仓','墨西哥池','L3')]:
        avail=pool_avail[(s,pool)]; target=pool_target[(s,pool)]
        gap=max(0,target-avail)
        can=can_pool
        raw=min(gap,can)
        qty=0; note=''
        if exp_block:
            qty=0; note='效期约束:剩余效期%d月<3月不得调拨出库'%exp
        elif gap<=0:
            qty=0; note='无缺口'
        elif can<=0:
            qty=0; note='杭州仓无可调量' if can_total<=0 else '可调量已被先序目标仓调拨单耗尽'
        elif raw<box:
            qty=0; note=f'min(缺口{gap},可调{can})={raw}件<{box}件箱规不调拨'
        else:
            q=ci(raw/box)*box
            if q>can: q=(can//box)*box
            if q<box: q=0; note='取整后不足1箱'
            else: qty=q; note=''
        can_pool -= qty
        remain=max(0,gap-qty)
        lname,price,days=LINES[lk]
        cost=qty*price
        from datetime import date,timedelta
        eta=(date(2025,11,1)+timedelta(days=days)).isoformat()
        ontime='赶上开幕周' if eta<='2025-11-14' else '赶不上开幕周'
        lines.append(dict(sku=s,name=n,pool=pool,tgt=tgt,line=lk,lname=lname,price=price,days=days,
            eta=eta,ontime=ontime,weekly=pool_weekly[(s,pool)],target=target,avail=avail,
            gap=gap,can=can,box=box,qty=qty,cost=round(cost,2),remain=remain,note=note,
            appr=appr(cost) if qty>0 else '—',exp_block=exp_block,st=st))

# L4 FBA美西→FBA欧洲 应急：欧洲池可用<日均×5 且 美西池可用>美西池目标×1.2
l4=[]
for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS:
    if s in EXCLUDE_STATUS or s in EXP_BLOCK: continue
    eu_av=pool_avail[(s,'欧洲池')]; eu_gap=max(0,pool_target[(s,'欧洲池')]-eu_av)
    us_av=pool_avail[(s,'美西池')]; us_t=pool_target[(s,'美西池')]
    us_surplus=us_av-us_t
    cond = pool_daily[(s,'欧洲池')]>0 and (eu_av < pool_daily[(s,'欧洲池')]*5) and us_surplus>0
    if cond:
        raw=min(eu_gap, int(us_surplus*0.5), (us_av - us_t))
        q=ci(raw/box)*box if raw>=box else 0
        l4.append(dict(sku=s,qty=q,cost=q*LINES['L4'][1]))
    else:
        l4.append(dict(sku=s,qty=0,cost=0))

act=[l for l in lines if l['qty']>0]
remain_po=[l for l in lines if l['remain']>0]
summary=dict(
    lines_total=len(lines), active=len(act),
    qty_total=sum(l['qty'] for l in act),
    cost_total=round(sum(l['cost'] for l in act),2),
    remain_total=sum(l['remain'] for l in lines),
    appr_mgr=sum(1 for l in act if l['appr']=='仓储经理'),
    appr_sm=sum(1 for l in act if l['appr']=='供应链经理'),
    appr_dir=sum(1 for l in act if l['appr']=='供应链总监'),
    l4_triggers=sum(1 for x in l4 if x['qty']>0),
    exp_block_skus=sorted(EXP_BLOCK), status_excl=sorted(EXCLUDE_STATUS),
    ontime=sum(1 for l in act if l['ontime']=='赶上开幕周'),
    late=sum(1 for l in act if l['ontime']=='赶不上开幕周'),
)
for k in ['appr_mgr','appr_sm','appr_dir']:
    summary[k+'_amt']=round(sum(l['cost'] for l in act if l['appr']=={'appr_mgr':'仓储经理','appr_sm':'供应链经理','appr_dir':'供应链总监'}[k]),2)
json.dump(dict(lines=lines,l4=l4,summary=summary,pool_target={f'{s}|{p}':pool_target[(s,p)] for s in [r[0] for r in SKUS] for p in ['美西池','欧洲池','墨西哥池','杭州池']},
               pool_avail={f'{s}|{p}':pool_avail[(s,p)] for s in [r[0] for r in SKUS] for p in ['美西池','欧洲池','墨西哥池','杭州池']},
               pool_weekly={f'{s}|{p}':pool_weekly[(s,p)] for s in [r[0] for r in SKUS] for p in ['美西池','欧洲池','墨西哥池','杭州池']}),
              open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print(json.dumps(summary,ensure_ascii=False,indent=1))
for l in lines:
    if l['qty']>0 or l['gap']>0:
        print(f"{l['sku']:9s}→{l['tgt']:6s} 周均{l['weekly']:5d} 目标{l['target']:6d} 可用{l['avail']:5d} 缺口{l['gap']:6d} 可调{l['can']:5d} 下单{l['qty']:6d} {l['lname']} ${l['cost']:>9,.0f} {l['eta']} {l['ontime']} {l['appr']} {l['note']}")

# ============ 6. xlsx ============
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
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU主数据'
hdr=['SKU编码','商品名称','类目','杭州仓(件)','FBA美西(件)','FBA欧洲(件)','墨西哥海外仓(件)','在途合计(件)','库龄>180天占比','剩余效期(月)','状态','箱规(件/箱)']
data=[[s,n,c,hz,us,eu,mx,tr,age,exp,st,box] for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS]
style_sheet(ws,hdr,data,[12,24,9,11,11,11,14,11,13,11,9,11],
 '棉朵BloomBaby · Q4库存调拨项目 · 附件01 SKU主数据与分仓库存（2025-10-31快照）',
 notes=['口径说明：①效期(月)=剩余效期月数，0=无有效期约束；②状态取值：正常/清库中/停采；③箱规=单箱标准件数，调拨量按箱规取整；④在途明细见同工作簿说明，按目的仓拆分见附件03。'])
wb.save(os.path.join(ATT,'附件01_SKU主数据与分仓库存.xlsx'))

# ---------- 附件02 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='仓组需求'
hdr=['SKU编码','商品名称','仓组','池日均需求(件/日)','池周均需求(件/周)','说明']
data=[]
poolname={'美西池':'Amazon US+TikTok US+独立站US','欧洲池':'Amazon EU+独立站EU','墨西哥池':'Mercado Libre MX','杭州池':'天猫国际/京东国际'}
for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS:
    for p in ['美西池','欧洲池','墨西哥池','杭州池']:
        note=poolname[p]+('；该SKU未上架天猫国际' if (p=='杭州池' and s in NO_TM) else '')
        data.append([s,n,p,pool_daily[(s,p)],pool_weekly[(s,p)],note])
style_sheet(ws,hdr,data,[12,24,10,15,15,44],
 '棉朵BloomBaby · 附件02 分仓组需求预测（2025-11-01基准，Q4日均口径）',
 notes=['口径说明：①池日均需求=组内各渠道Q4日均需求合计（与渠道库存需求项目同口径）；②池周均需求=池日均×7；③杭州池仅承接天猫国际/京东国际渠道，4个大件SKU未上架该渠道故日均为0。'])
wb.save(os.path.join(ATT,'附件02_分仓组需求预测.xlsx'))

# ---------- 附件03 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='在途订单明细'
hdr=['SKU编码','PO号','目的仓','数量(件)','ETA(天,自2025-11-01)','备注']
data=[]; po=8800
for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS:
    for w,q,e in TRANSIT[s]:
        po+=1
        data.append([s,f'PO-{po}',w,q,e,'ETA>30天不计入可用库存' if e>30 else ''])
style_sheet(ws,hdr,data,[12,10,10,10,16,24],
 '棉朵BloomBaby · 附件03 在途订单明细（2025-10-31在途）',
 notes=['说明：目的仓取值：美西/FBA欧洲/墨西哥/杭州；ETA=最早预计到货日距2025-11-01天数；每SKU在途合计与附件01一致。'])
wb.save(os.path.join(ATT,'附件03_在途订单明细.xlsx'))

# ---------- 附件04 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='调拨规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('TR-01','调拨触发','目标仓池可用库存(现有+在途ETA≤30)<池周均需求×4周目标库存时，缺口=目标库存−池可用，触发调拨需求测算','FBA美西/FBA欧洲/墨西哥海外仓'),
 ('TR-02','调出源优先级','①杭州总仓（常规补货源）；②FBA美西→FBA欧洲应急调拨（仅当欧洲池可用<欧洲池日均×5天且美西池可用>美西池目标×1.2时触发）','全部目标仓'),
 ('TR-03','调出可调量','杭州仓可调量=max(0,杭州仓现有可售−杭州池自身4周目标库存)；在途→杭州货物未到货不计入可调量','杭州仓调出'),
 ('TR-04','调拨量取整','调拨量=ceil(min(缺口,可调量)/箱规)×箱规；若取整后>可调量则改为floor(可调量/箱规)×箱规；min(缺口,可调量)<1箱时不调拨','全部调拨单'),
 ('TR-05','状态约束','状态="清库中"或"停采"的SKU不生成调拨需求（不补货），其库存仅本地出清；清库SKU也不得作为调拨源','MB-300等'),
 ('TR-06','效期约束','剩余效期<3个月的SKU不得作为调拨源出库，其海外缺口全部转新PO采购','BS-300等'),
 ('TR-07','审批阈值','单笔调拨成本=调拨量×线路单位成本；≤$5,000仓储经理审批，$5,000~$50,000供应链经理审批，>$50,000供应链总监审批','全部调拨单'),
 ('TR-08','时效标注','各线路在途天数：杭州→FBA美西10天、杭州→FBA欧洲18天、杭州→墨西哥30天、FBA美西→FBA欧洲12天；调拨发起日2025-11-01，预计到达日>2025-11-14标注"赶不上开幕周"','全部调拨单'),
 ('TR-09','剩余缺口','调拨量<缺口时，剩余缺口=缺口−调拨量，转新PO采购流程，不在本审批单范围','全部调拨单'),
]
style_sheet(ws,hdr,[[a,b,c,d] for a,b,c,d in rules],[10,16,90,16],
 '棉朵BloomBaby · 附件04 库存调拨规则（TR-01~TR-09，本次审批唯一判定依据）',
 notes=['说明：以上规则为调拨需求测算与审批分级的唯一判定依据；未定义口径不得自行假设。'])
ws2=wb.create_sheet('调拨线路参数')
hdr2=['线路代码','线路','方向','单位成本(USD/件)','在途天数','适用场景']
ldata=[['L1','杭州仓→FBA美西','杭州→美西池',8,10,'常规海外仓补货'],
 ['L2','杭州仓→FBA欧洲','杭州→欧洲池',12,18,'常规海外仓补货'],
 ['L3','杭州仓→墨西哥海外仓','杭州→墨西哥池',15,30,'常规海外仓补货'],
 ['L4','FBA美西→FBA欧洲','美西池→欧洲池',6,12,'欧洲池断货应急(触发条件见TR-02②)']]
style_sheet(ws2,hdr2,ldata,[9,22,14,15,10,30],'棉朵BloomBaby · 调拨线路参数',notes=None)
wb.save(os.path.join(ATT,'附件04_调拨规则与线路参数.xlsx'))

# ---------- 附件05 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='调拨窗口与背景'
hdr=['事项','内容','对本次调拨的影响']
bg=[
 ('调拨发起日','2025-11-01','所有ETA以该日起算'),
 ('双11开幕周','2025-11-08~11-14','现货高峰；到达日晚于11-14的调拨赶不上开幕周'),
 ('黑五','2025-11-28~12-02','北美站爆发；欧洲/墨西哥调拨须在黑五前到位'),
 ('圣诞季','2025-12-15~12-25','大件礼赠需求；BB-1000/CS-200/MB-300为主力但MB-300清库中'),
 ('新PO采购周期','供应商下单到杭州仓约45天','调拨无法覆盖的剩余缺口须走新PO，赶不上双11现货期'),
 ('FBA移仓限制','FBA库存仅可经Removal Order移出','FBA美西→FBA欧洲应急调拨按L4参数测算，实操以亚马逊政策为准'),
]
style_sheet(ws,hdr,bg,[16,44,44],'棉朵BloomBaby · 附件05 调拨窗口与业务背景',notes=None)
wb.save(os.path.join(ATT,'附件05_调拨窗口与业务背景.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='调拨需求测算'
hdr=['SKU编码','商品名称','目标仓','调出源线路','池周均需求(件/周)','目标库存(件)','池可用(件)','缺口(件)','杭州可调量(件)','箱规(件/箱)','调拨量(件)','调拨成本(USD)','剩余缺口转PO(件)','预计到达日','开幕周判定','审批层级','备注']
data=[]
for l in lines:
    data.append([l['sku'],l['name'],l['tgt'],l['lname'],l['weekly'],l['target'],l['avail'],l['gap'],l['can'],l['box'],l['qty'],l['cost'],l['remain'],l['eta'],l['ontime'],l['appr'],l['note']])
style_sheet(ws,hdr,data,[12,22,12,18,14,11,10,10,12,10,10,12,14,11,12,10,26],
 '棉朵BloomBaby · 库存调拨审批单 · Sheet1 调拨需求测算（发起日2025-11-01）',
 notes=['口径：池可用=现有+在途ETA≤30(TR-01)；目标库存=池周均×4周(TR-01)；缺口=目标−可用；调拨量按TR-04箱规取整；成本=调拨量×线路单价；审批层级按TR-07；剩余缺口转新PO(TR-09)。'])

ws2=wb.create_sheet('审批汇总')
hdr2=['审批层级','调拨单数','调拨量合计(件)','成本合计(USD)','涉及SKU数','说明']
data2=[]
for tier in ['仓储经理','供应链经理','供应链总监']:
    ls=[l for l in act if l['appr']==tier]
    skus=sorted(set(l['sku'] for l in ls))
    lim='≤$5,000/单' if tier=='仓储经理' else ('$5,000~$50,000/单' if tier=='供应链经理' else '>$50,000/单')
    data2.append([tier,len(ls),sum(l['qty'] for l in ls),round(sum(l['cost'] for l in ls),2),len(skus),f'阈值{lim}(TR-07)'])
data2.append(['合计',len(act),sum(l['qty'] for l in act),round(sum(l['cost'] for l in act),2),len(set(l['sku'] for l in act)),'—'])
style_sheet(ws2,hdr2,data2,[12,10,14,14,10,26],'棉朵BloomBaby · 审批汇总（按TR-07分级）',notes=None)
# SKU×成本明细
ws3=wb.create_sheet('SKU调拨明细')
hdr3=['SKU编码','商品名称','调拨单数','调拨量合计(件)','成本合计(USD)','最高审批层级','剩余转PO合计(件)']
data3=[]
import collections
bysku=collections.defaultdict(list)
for l in lines: bysku[l['sku']].append(l)
for s in [r[0] for r in SKUS]:
    ls=bysku.get(s,[])
    actls=[l for l in ls if l['qty']>0]
    if not ls: continue
    top='—'
    for t in ['供应链总监','供应链经理','仓储经理']:
        if any(l['appr']==t for l in actls): top=t; break
    data3.append([s,ls[0]['name'],len(actls),sum(l['qty'] for l in actls),round(sum(l['cost'] for l in actls),2),top,sum(l['remain'] for l in ls)])
style_sheet(ws3,hdr3,data3,[12,24,10,14,14,12,14],'棉朵BloomBaby · 分SKU调拨明细',notes=None)

ws4=wb.create_sheet('约束与未触发说明')
hdr4=['类别','对象','明细','依据规则','建议']
rows4=[]
# 效期约束：按SKU汇总（每个受限SKU一行，覆盖其全部目标仓）
for s in sorted(EXP_BLOCK):
    ls=[l for l in lines if l['sku']==s]
    exp_m=next(r[9] for r in SKUS if r[0]==s)
    g=sum(l['gap'] for l in ls)
    rows4.append(['效期约束',s,f'剩余效期{exp_m}月<3月，不得作为调拨源出库；其美西/欧洲/墨西哥三池缺口合计{g:,}件全部转新PO','TR-06','走新PO采购；效期批次优先本地出清'])
# MB-300 status
rows4.append(['状态约束','MB-300','清库中：不生成调拨需求，海外池仅售存量，库龄>180天占比16%','TR-05','清库期结束后评估是否恢复正常补货'])
# L4 no trigger
rows4.append(['应急调拨未触发','FBA美西→FBA欧洲(L4)','全部SKU美西池可用均未超过美西池目标×1.2，无应急调拨条件成立','TR-02②','本次无需FBA间应急调拨；若后续欧洲池断货加剧可重估'])
# 在途延迟
for s,n,c,hz,us,eu,mx,tr,age,exp,st,box in SKUS:
    late=[(w,q,e) for w,q,e in TRANSIT[s] if e>30]
    for w,q,e in late:
        rows4.append(['在途延迟',f'{s}→{w}',f'在途{q}件ETA{e}天>30天未计入池可用，目标仓缺口相应扩大','TR-01','跟催到货；若赶不上黑五评估空运补位'])
# 开幕周
for l in act:
    if l['ontime']=='赶不上开幕周':
        rows4.append(['时效风险',f"{l['sku']}→{l['tgt']}",f"{l['lname']}在途{l['days']}天，预计{l['eta']}到达，晚于开幕周(11-14)",'TR-08','赶不上双11现货期；建议评估空运或接受黑五前到位'])
style_sheet(ws4,hdr4,rows4,[14,26,60,10,30],'棉朵BloomBaby · 约束与未触发说明',notes=None)

ws5=wb.create_sheet('汇总')
rows5=[['调拨单总数(15SKU×3目标仓口径)',summary['lines_total'],'MB-300清库中剔除'],
 ['有效调拨单数(调拨量>0)',summary['active'],'其余为无缺口/受约束/不足1箱'],
 ['调拨量合计(件)',f"{summary['qty_total']:,}",'Σ调拨量'],
 ['调拨成本合计(USD)',f"${summary['cost_total']:,.2f}",'Σ调拨量×线路单价'],
 ['仓储经理审批',f"{summary['appr_mgr']}单/${summary['appr_mgr_amt']:,.0f}",'≤$5,000/单'],
 ['供应链经理审批',f"{summary['appr_sm']}单/${summary['appr_sm_amt']:,.0f}",'$5,000~$50,000/单'],
 ['供应链总监审批',f"{summary['appr_dir']}单/${summary['appr_dir_amt']:,.0f}",'单笔>$50,000'],
 ['赶上开幕周调拨单',summary['ontime'],'ETA≤2025-11-14'],
 ['赶不上开幕周调拨单',summary['late'],'ETA>2025-11-14'],
 ['剩余缺口转PO合计(件)',f"{summary['remain_total']:,}",'TR-09不在本审批范围'],
 ['FBA美西→FBA欧洲应急触发',summary['l4_triggers'],'TR-02②条件判定'],
 ['效期约束SKU', '、'.join(summary['exp_block_skus']),'剩余效期<3月不得调出'],
 ['状态排除SKU','、'.join(summary['status_excl']),'清库中不补货不调拨']]
style_sheet(ws5,['指标','数值','口径说明'],rows5,[32,30,36],'棉朵BloomBaby · 调拨审批汇总指标',notes=None)
wb.save(os.path.join(DEL,'库存调拨审批单.xlsx'))
print('DELIVERABLE DONE')
