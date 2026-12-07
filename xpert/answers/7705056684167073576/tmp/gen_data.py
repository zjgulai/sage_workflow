#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056684167073576 · 商品生命周期管理工作流/制定商品退出方案
Q4商品退出评审（基准日2025-11-01），27 SKU按EX-001~006规则判定处置方式。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
"""
import json, os, random, math
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT=os.path.join(BASE,'attachments'); DEL=os.path.join(BASE,'deliverables'); TMP=os.path.join(BASE,'tmp')
for p in (ATT,DEL,TMP): os.makedirs(p,exist_ok=True)
random.seed(20251101)

# sku,name,cat1,stage,status,cost,price,avail90,age90,age180,wow90,wow4,margin
SKU=[
 ('BB-1000','轻便婴儿车','出行','成长期','正常',86,199,427,0.19,0.06,267,267,0.48),
 ('BB-1100','双人折叠婴儿车','出行','成长期','正常',132,289,1015,0.09,0.07,224,224,0.46),
 ('CS-200','提篮式安全座椅','出行','成长期','正常',58,139,1007,0.13,0.04,82,82,0.51),
 ('MB-300','新生儿提篮','出行','成长期','清库在售',45,119,496,0.34,0.16,147,90,0.49),
 ('NB-DB01','纸尿裤日用NB','消耗品','成熟期','正常',3.2,9.9,1643,0.20,0.09,101,101,0.52),
 ('NB-DB02','纸尿裤夜用NB+','消耗品','成熟期','正常',3.8,11.9,1184,0.20,0.17,221,221,0.51),
 ('NB-Pull','拉拉裤NB','消耗品','成熟期','正常',4.1,12.9,717,0.23,0.15,273,273,0.50),
 ('FW-80','婴儿湿巾80抽','消耗品','成熟期','正常',1.1,4.9,1552,0.18,0.16,75,75,0.55),
 ('BF-150','防胀气奶瓶150ml','喂养','成长期','正常',2.4,8.9,1517,0.07,0.10,225,225,0.54),
 ('BF-250','防胀气奶瓶250ml','喂养','成长期','正常',2.8,9.9,1202,0.19,0.10,278,278,0.53),
 ('FM-02','辅食料理机','喂养','成长期','正常',24,69,1155,0.29,0.06,211,211,0.50),
 ('SC-250','吸管杯250ml','喂养','成长期','正常',3.2,12.9,852,0.06,0.01,276,276,0.52),
 ('BS-4P','婴儿床品4件套','家居','成熟期','正常',11,39.9,1545,0.23,0.09,96,96,0.51),
 ('CM-90','护脊婴儿床垫90×190','家居','成长期','正常',38,99,944,0.15,0.15,323,323,0.47),
 ('MP-60','隔尿床笠60×80','家居','成熟期','正常',2.8,10.9,1652,0.29,0.07,263,263,0.53),
 ('BS-300','二类婴儿洗发沐浴','洗护','衰退期','正常',2.2,8.9,1263,0.31,0.11,391,340,0.52),
 ('CM-50','护臀膏50ml','洗护','成熟期','正常',1.6,7.9,1479,0.27,0.11,136,136,0.54),
 ('TK-100','早教积木100pcs','玩具','成熟期','正常',6.5,24.9,1229,0.12,0.10,368,368,0.50),
 ('SW-60','婴儿感统球60cm','玩具','成熟期','停采在售',4.8,19.9,1030,0.18,0.07,180,175,0.51),
 ('HT-01','婴儿背带','出行','成熟期','正常',9.5,34.9,1104,0.09,0.04,381,381,0.49),
 ('NP-01','婴儿床围护栏','家居','衰退期','正常',12,44.9,1286,0.19,0.10,108,95,0.48),
 ('TP-02','婴儿体温计额温枪','健康','成熟期','正常',7.2,29.9,1434,0.34,0.05,118,118,0.52),
 ('PT-03','恒温水壶1.5L','喂养','成熟期','正常',8.4,32.9,860,0.26,0.06,373,373,0.51),
 ('SW-01','防惊跳睡袋','家居','季节性','正常',7.8,27.9,915,0.21,0.16,366,12,0.50),
 ('BB-Rain','婴儿车雨罩','配件','季节性','停采在售',3.5,14.9,1005,0.34,0.55,167,160,0.52),
 ('CM-Winter','加厚连体睡衣NB','服饰','季节性','正常',5.2,22.9,1113,0.13,0.10,295,95,0.50),
 ('TK-Xmas','圣诞主题积木','玩具','季节性','正常',8.9,34.9,520,0.05,0.02,310,280,0.49),
]
NAME={s[0]:s[1] for s in SKU}

# ============ 近3季度销量（Q1/Q2/Q3 2025，件） ============
Q={}
# 手工设定关键SKU
Q['BS-300']=[5400,4806,4037]   # qoq_q2=-11.0%, qoq_q3=-16.0%
Q['NP-01']=[1500,1320,1135]    # qoq_q2=-12.0%, qoq_q3=-14.0%
Q['MB-300']=[1950,1780,1620]   # 清库在售逐季去化
Q['SW-60']=[2400,2150,1900]    # 停采在售逐季去化
Q['BB-Rain']=[2200,1980,1750]  # 停采在售逐季去化
Q['TK-Xmas']=[0,0,0]           # 2025-10-15上架,Q1-Q3无销售
for s in SKU:
    k=s[0]
    if k in Q: continue
    if k in ('SW-01','CM-Winter'):
        # 季节性: Q3为旺季高点
        base=round(s[10]*13)
        Q[k]=[round(base*0.55),round(base*0.85),base]
    else:
        base=round(s[10]*13*random.uniform(0.96,1.04))
        q3=round(base*random.uniform(0.94,1.06))
        qoq3=random.uniform(-0.07,0.07); qoq2=random.uniform(-0.07,0.07)
        q2=round(q3/(1+qoq3)); q1=round(q2/(1+qoq2))
        Q[k]=[q1,q2,q3]

def qoq(q1,q2,q3):
    r2=(q2-q1)/q1*100 if q1 else None
    r3=(q3-q2)/q2*100 if q2 else None
    return r2,r3

# ============ EX-001 触发判定 ============
# 附件05 下季生产计划（季节性SKU）
NEXT_SEASON={'TK-Xmas':'2026年不再生产','SW-01':'2026春季有计划','CM-Winter':'2026冬季有计划','BB-Rain':'停采无补货'}
SEASON_REMAIN={'TK-Xmas':7.7,'SW-01':13.0,'CM-Winter':8.6,'BB-Rain':21.0}  # 当季剩余销售周(自2025-11-01)

def triggers(s):
    k,stage,status,avail,age90,age180,w90,w4,margin,cost,price=s[0],s[3],s[4],s[7],s[8],s[9],s[10],s[11],s[12],s[5],s[6]
    t=[]
    if status in ('停采在售','清库在售'): t.append('EX-001①')
    r2,r3=qoq(*Q[k])
    if stage=='衰退期' and r2 is not None and r3 is not None and r2<-10 and r3<-10: t.append('EX-001②')
    if margin<0.30 and w4 < w90*0.8: t.append('EX-001③')
    if stage=='季节性' and NEXT_SEASON.get(k,'')=='2026年不再生产' and SEASON_REMAIN.get(k,99)<8: t.append('EX-001④')
    if stage=='季节性' and w90>0 and w4 < w90*0.30: t.append('EX-001⑤')
    return t,(r2,r3)

# ============ EX-002 处置判定 ============
def disposition(s,trig):
    if not trig: return 'E4继续经营',None,None
    k,avail,age180,w4,stage=s[0],s[7],s[9],s[11],s[3]
    if w4==0 or age180>0.50: return 'E2直接下架退出',None,None
    weeks=math.ceil(avail/w4) if w4>0 else 999
    if weeks<=26: return 'E1停采清库退出',weeks,weeks
    return 'E3渠道收缩过渡',weeks,weeks

RESULT=[]
for s in SKU:
    trig,(r2,r3)=triggers(s)
    disp,weeks,rep=disposition(s,trig)
    RESULT.append(dict(sku=s[0],name=s[1],cat1=s[2],stage=s[3],status=s[4],cost=s[5],price=s[6],
        avail=s[7],age90=s[8],age180=s[9],w90=s[10],w4=s[11],margin=s[12],
        q=Q[s[0]],qoq2=r2,qoq3=r3,trig=trig,disp=disp,weeks=weeks))

print('== 退出判定 ==')
for r in RESULT:
    if r['trig']: print(f"{r['sku']:9s} trig={r['trig']} disp={r['disp']} weeks={r['weeks']} avail={r['avail']} w4={r['w4']} age180={r['age180']}")
print('E4 count:',sum(1 for r in RESULT if r['disp']=='E4继续经营'))
print('trigger types:',sorted(set(t for r in RESULT for t in r['trig'])))

# ============ 渠道表现（附件03） ============
CH={}
for s in SKU:
    k=s[0]; w=s[10]
    nch=min(6,2+int(w/90))
    rr=round(1.5+w%6+random.uniform(0,1.5),1)
    adspend=round(w*random.uniform(3.5,7.5))
    acos=round(random.uniform(14,32),1)
    note=''
    if k=='BS-300': rr=9.6; note='近90天退货率9.6%居品类前列,差评集中"包装漏液"'
    if k in ('SW-60','BB-Rain','MB-300'): note='停采/清库SKU,渠道数逐季收缩'
    if k=='TK-Xmas': nch=2; note='2025-10-15上架,仅独立站+TikTok Shop US'
    if k=='SW-01': note='秋冬季末需求塌陷,近4周周均12件'
    CH[k]=dict(nch=nch,ret=rr,adspend=adspend,acos=acos,note=note)

# ============ xlsx ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.0'
            elif isinstance(v,int) and j>1: c.number_format='#,##0'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 附件01 生命周期评估主数据
wb=openpyxl.Workbook(); ws=wb.active; ws.title='生命周期评估'
hdr=['SKU编码','商品名称','一级类目','生命周期阶段','状态','采购成本(USD)','建议零售价(USD)','可售库存(件)','库龄>90天占比','库龄>180天占比','近90天周均(件)','近4周周均(件)','实际毛利率']
data=[[r['sku'],r['name'],r['cat1'],r['stage'],r['status'],r['cost'],r['price'],r['avail'],r['age90'],r['age180'],r['w90'],r['w4'],r['margin']] for r in RESULT]
style_sheet(ws,hdr,data,[10,20,8,10,10,11,12,11,12,13,12,12,10],
 '棉朵BloomBaby · 商品生命周期管理工作流 · 附件01 SKU生命周期评估主数据（基准日2025-11-01）',
 notes=['口径说明：①可售库存=杭州仓+FBA美西+FBA欧洲+墨西哥海外仓四仓合计；②近90天周均=2025-08-01~10-31周均销量；③近4周周均=2025-10-04~10-31周均销量；④库龄占比为SKU级库龄结构（商品中心ERP口径）；⑤生命周期阶段为本次评估结论，BS-300/NP-01由成熟期下调为衰退期；⑥状态取值：正常/清库在售/停采在售。'])
wb.save(os.path.join(ATT,'附件01_SKU生命周期评估主数据.xlsx'))

# 附件02 近3季度销量
wb=openpyxl.Workbook(); ws=wb.active; ws.title='季度销量'
hdr=['SKU编码','商品名称','Q1 2025(件)','Q2 2025(件)','Q3 2025(件)','Q2环比(%)','Q3环比(%)']
data=[]
for r in RESULT:
    q1,q2,q3=r['q']
    r2=round((q2-q1)/q1*100,1) if q1 else None
    r3=round((q3-q2)/q2*100,1) if q2 else None
    data.append([r['sku'],r['name'],q1,q2,q3,r2,r3])
style_sheet(ws,hdr,data,[10,20,11,11,11,10,10],
 '棉朵BloomBaby · 商品生命周期管理工作流 · 附件02 近3季度SKU销量（2025 Q1~Q3，件）',
 notes=['口径说明：①销量为全渠道合计件数；②环比=(当季-上季)/上季×100%，Q1无上季数据留空；③TK-Xmas于2025-10-15上架，Q1-Q3销量为0；④停采/清库在售SKU逐季去化属预期。'])
wb.save(os.path.join(ATT,'附件02_近3季度SKU销量.xlsx'))

# 附件03 渠道表现
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道表现'
hdr=['SKU编码','商品名称','在售渠道数','近90天总销量(件)','退货率(%)','近90天广告费(USD)','广告ACOS(%)','备注']
data=[]
for r in RESULT:
    c=CH[r['sku']]
    data.append([r['sku'],r['name'],c['nch'],round(r['w90']*13),c['ret'],c['adspend'],c['acos'],c['note']])
style_sheet(ws,hdr,data,[10,20,11,14,10,14,11,44],
 '棉朵BloomBaby · 商品生命周期管理工作流 · 附件03 SKU渠道表现（近90天，2025-08~10）',
 notes=['口径说明：①在售渠道数=该SKU当前有库存且在售的渠道数；②退货率=退货订单数÷订单数；③广告ACOS=广告费÷广告归因GMV；④备注列为渠道侧风险提示。'])
wb.save(os.path.join(ATT,'附件03_SKU渠道表现.xlsx'))

# 附件04 退出规则
wb=openpyxl.Workbook(); ws=wb.active; ws.title='退出规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['EX-001','退出触发条件','满足任一即纳入退出评审：①状态=停采在售或清库在售；②生命周期阶段=衰退期且近2季度销量环比均<-10%(Q2环比与Q3环比同时成立)；③实际毛利率<30%且近4周周均销量环比(对近90天周均)下降>20%；④季节性SKU且下季不再生产且当季剩余销售窗口<8周；⑤季节性SKU当季进入尾声且近4周周均销量<近90天周均销量的30%'],
 ['EX-002','处置方式判定','对触发SKU按序判定：近4周周均销量=0或库龄>180天占比>50%→E2直接下架退出；可售库存÷近4周周均销量(去化周期)≤26周→E1停采清库退出；去化周期>26周→E3渠道收缩过渡(收缩至Amazon US+独立站，1季度后复评，仍>26周转E2)；未触发→E4继续经营'],
 ['EX-003','去化测算','去化周期=ceil(可售库存÷近4周周均销量)周；季节性SKU去化周期另以当季剩余销售周数为上限，季后剩余库存转EX-004处置；周均=0时去化周期记为无法测算'],
 ['EX-004','库存处置','库龄>180天占比>50%的SKU：超龄库存部分=可售库存×库龄>180天占比，按采购成本×1.15为清仓底价，低于底价走返厂/捐赠(财务备案)；非超龄部分按折扣清仓；清仓渠道折扣上限：Amazon Outlet≤30%、独立站折扣区≤40%、Mercado Libre≤35%、线下门店≤25%'],
 ['EX-005','审批权限','同批退出SKU≥3个或单SKU采购均价>50USD→商品委员会审批；清仓折扣>30%→营销总监+财务联签；单SKU退出且均价≤50USD→商品经理审批'],
 ['EX-006','交付要素','《商品退出方案》须含：逐SKU处置判定(触发规则/处置方式/去化周期)、库存处置测算、审批层级与审批人、生效日期与复核节点、口径说明'],
]
style_sheet(ws,hdr,rules,[10,16,110],
 '棉朵BloomBaby · 商品生命周期管理工作流 · 附件04 商品退出规则（EX-001~006，2025-11-01版）',
 notes=['说明：EX-001~006为本次退出评审的唯一依据；触发条件为"满足任一"，处置方式按EX-002顺序判定。'])
ws2=wb.create_sheet('参数')
svc=[['参数','取值','说明'],
     ['评审基准日','2025-11-01','Q4退出评审'],
     ['去化周期上限','26周','EX-002/003'],
     ['E2库龄阈值','库龄>180天占比>50%','EX-002'],
     ['衰退期环比阈值','近2季度环比均<-10%','EX-001②'],
     ['季节塌陷阈值','近4周周均<近90天周均30%','EX-001⑤'],
     ['清仓底价','采购成本×1.15','EX-004'],
     ['清仓渠道折扣上限','Amazon Outlet30%/独立站40%/ML35%/线下25%','EX-004']]
style_sheet(ws2,['参数','取值','说明'],svc,[20,56,30],'棉朵BloomBaby · 退出评审参数')
wb.save(os.path.join(ATT,'附件04_商品退出规则.xlsx'))

# 附件05 处置资源与时间表
wb=openpyxl.Workbook(); ws=wb.active; ws.title='处置资源'
hdr=['项目','内容','说明']
data=[
 ['清仓渠道','Amazon Outlet(≤30%)/独立站折扣区(≤40%)/Mercado Libre(≤35%)/线下门店(≤25%)','EX-004折扣上限'],
 ['返厂/捐赠','低于底价(成本×1.15)库存走返厂或捐赠,须财务备案','EX-004'],
 ['季节窗口','圣诞玩具季至2026-12-25(自11-01约7.7周)/冬装至2026-01-31/雨具至2026-03-31','季节性SKU去化上限参考'],
 ['下季生产计划','TK-Xmas:2026不再生产;SW-01:2026春季有计划;CM-Winter:2026冬季有计划;BB-Rain:停采无补','EX-001④判定依据'],
 ['E1清库时间表','生效2025-11-03,每2周复核去化进度,超26周未售罄转E2评估','EX-006'],
 ['E2下架时间表','生效2025-11-07,全渠道下架,库存处置90天内完成','EX-006'],
 ['E3收缩时间表','生效2025-11-10,收缩至Amazon US+独立站,2026-02-01复评','EX-006'],
 ['审批链','商品经理→商品委员会(批量≥3或均价>50USD)→折扣>30%加营销总监+财务联签','EX-005'],
]
style_sheet(ws,hdr,data,[16,90,40],
 '棉朵BloomBaby · 商品生命周期管理工作流 · 附件05 库存处置资源与退出时间表（2025-11-01版）',
 notes=['说明：本表为处置执行的资源约束与时间表，配合EX-004~006使用。'])
wb.save(os.path.join(ATT,'附件05_库存处置资源与时间表.xlsx'))

# ---------- deliverable ----------
wb=openpyxl.Workbook()
# Sheet1 退出判定总表
ws=wb.active; ws.title='退出判定总表'
hdr=['SKU编码','商品名称','生命周期阶段','状态','触发规则','处置方式','去化周期(周)','审批层级','生效日期','复核节点']
data=[]
trig_n=0
for r in RESULT:
    if r['trig']:
        trig_n+=1
        batch='商品委员会(批量≥3个SKU)'
        if r['disp']=='E1停采清库退出': eff='2025-11-03'; rev='每2周复核去化进度'
        elif r['disp']=='E2直接下架退出': eff='2025-11-07'; rev='库存处置90天内完成'
        else: eff='2025-11-10'; rev='2026-02-01复评'
        data.append([r['sku'],r['name'],r['stage'],r['status'],'+'.join(r['trig']),r['disp'],
                     r['weeks'] if r['weeks'] else '—',batch,eff,rev])
    else:
        data.append([r['sku'],r['name'],r['stage'],r['status'],'未触发','E4继续经营','—','—','—','—'])
style_sheet(ws,hdr,data,[10,20,10,10,16,16,12,26,12,26],
 '棉朵BloomBaby · Q4商品退出方案（评审基准日2025-11-01，口径EX-001~006）',
 notes=['口径说明：①触发规则按EX-001①~⑤标注，满足任一即触发；②去化周期=ceil(可售库存÷近4周周均)；③审批按EX-005：本批7个SKU≥3→商品委员会；④生效日期与复核节点按附件05时间表。'])
# Sheet2 触发SKU评审明细
ws2=wb.create_sheet('触发SKU评审明细')
hdr2=['SKU编码','商品名称','触发规则','触发证据','可售库存(件)','近4周周均(件)','去化周期(周)','处置方式','关键依据']
data=[]
for r in RESULT:
    if not r['trig']: continue
    ev=[]
    if 'EX-001①' in r['trig']: ev.append(f"状态={r['status']}")
    if 'EX-001②' in r['trig']: ev.append(f"衰退期,Q2环比{r['qoq2']:+.1f}%/Q3环比{r['qoq3']:+.1f}%")
    if 'EX-001④' in r['trig']: ev.append('季节性+下季不再生产+窗口7.7周<8周')
    if 'EX-001⑤' in r['trig']: ev.append(f"近4周周均{r['w4']}<近90天周均{r['w90']}的30%")
    basis={'E1停采清库退出':'有需求且去化≤26周,清库至售罄','E2直接下架退出':'库龄>180天占比55%>50%,残值处置','E3渠道收缩过渡':'去化77周>26周,收缩渠道1季度复评'}.get(r['disp'],'')
    data.append([r['sku'],r['name'],'+'.join(r['trig']),'；'.join(ev),r['avail'],r['w4'],
                 r['weeks'] if r['weeks'] else '—',r['disp'],basis])
style_sheet(ws2,hdr2,data,[10,20,16,52,13,14,12,16,40],
 '棉朵BloomBaby · 触发SKU评审明细（7个）',
 notes=['说明：每个触发SKU的判定证据可回溯附件01/02/05；E2的BB-Rain库龄>180天占比55%为SKU级库龄结构口径。'])
# Sheet3 库存处置测算
ws3=wb.create_sheet('库存处置测算')
hdr3=['SKU编码','商品名称','处置方式','可售库存(件)','超龄库存部分(件)','非超龄部分(件)','清仓底价(USD)','处置路径']
data=[]
for r in RESULT:
    if r['disp']=='E2直接下架退出':
        aged=round(r['avail']*r['age180'])
        data.append([r['sku'],r['name'],r['disp'],r['avail'],aged,r['avail']-aged,
                     round(r['cost']*1.15,2),'超龄部分返厂/捐赠(财务备案)或底价清仓;非超龄部分折扣清仓至2026-03雨季结束'])
    elif r['disp'] in ('E1停采清库退出','E3渠道收缩过渡'):
        data.append([r['sku'],r['name'],r['disp'],r['avail'],'—','—',
                     round(r['cost']*1.15,2),'清库折扣按渠道上限(Amazon Outlet≤30%等);E3收缩至Amazon US+独立站'])
style_sheet(ws3,hdr3,data,[10,20,16,13,15,14,13,60],
 '棉朵BloomBaby · 库存处置测算（EX-004口径）',
 notes=['口径说明：超龄库存部分=可售库存×库龄>180天占比；清仓底价=采购成本×1.15；返厂/捐赠须财务备案。'])
# Sheet4 审批与时间表
ws4=wb.create_sheet('审批与时间表')
hdr4=['项目','内容']
data=[['评审结论','27个SKU中7个触发退出评审:MB-300/SW-60/BB-Rain/NP-01/TK-Xmas/BS-300(E1/E2)/SW-01(E3);20个继续经营'],
 ['审批层级','商品委员会(批量7个SKU≥3个,EX-005);清仓折扣>30%渠道须营销总监+财务联签'],
 ['生效日期','E1清库2025-11-03;E2下架2025-11-07;E3收缩2025-11-10'],
 ['复核节点','E1每2周复核去化;E2库存处置90天内完成;E3于2026-02-01复评'],
 ['口径说明','触发EX-001①~⑤满足任一;处置EX-002顺序判定;去化EX-003;库存EX-004;审批EX-005;交付EX-006']]
style_sheet(ws4,hdr4,data,[14,100],'棉朵BloomBaby · 审批与时间表汇总')
wb.save(os.path.join(DEL,'Q4商品退出方案.xlsx'))

json.dump(dict(sku=[dict(sku=r['sku'],name=r['name'],cat1=r['cat1'],stage=r['stage'],status=r['status'],
    cost=r['cost'],price=r['price'],avail=r['avail'],age90=r['age90'],age180=r['age180'],
    w90=r['w90'],w4=r['w4'],margin=r['margin'],q=r['q'],qoq2=r['qoq2'],qoq3=r['qoq3'],
    trig=r['trig'],disp=r['disp'],weeks=r['weeks']) for r in RESULT],
    ch=CH,next_season=NEXT_SEASON,season_remain=SEASON_REMAIN),
    open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
