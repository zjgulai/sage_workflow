#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056400229715748 · 智能补货工作流/识别商品补货需求
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 1. SKU 主数据（可售=四仓合计，与 _shared 库存快照一致） ============
RAW = [
 ('BB-1000','轻便婴儿车','出行','婴儿车','成长期',86,199, 427,212,38,0.06,(124,91,100,112)),
 ('BB-1100','双人折叠婴儿车','出行','婴儿车','成长期',132,289,1015,176,22,0.07,(197,350,387,81)),
 ('CS-200','提篮式安全座椅','出行','安全座椅','成长期',58,139,1007,238,30,0.04,(625,138,183,61)),
 ('MB-300','新生儿提篮','出行','提篮','成长期',45,119, 496,214,26,0.16,(149,81,168,98)),
 ('NB-DB01','纸尿裤日用NB','消耗品','纸尿裤','成熟期',3.2,9.9,1643,97,12,0.09,(883,365,315,80)),
 ('NB-DB02','纸尿裤夜用NB+','消耗品','纸尿裤','成熟期',3.8,11.9,1184,46,15,0.17,(560,345,274,5)),
 ('NB-Pull','拉拉裤NB','消耗品','纸尿裤','成熟期',4.1,12.9, 717,144,18,0.15,(270,391,44,12)),
 ('FW-80','婴儿湿巾80抽','消耗品','湿巾','成熟期',1.1,4.9,1552,4,9,0.16,(738,511,166,137)),
 ('BF-150','防胀气奶瓶150ml','喂养','奶瓶','成长期',2.4,8.9,1517,23,14,0.10,(794,404,226,93)),
 ('BF-250','防胀气奶瓶250ml','喂养','奶瓶','成长期',2.8,9.9,1202,197,20,0.10,(421,596,167,18)),
 ('FM-02','辅食料理机','喂养','辅食电器','成长期',24,69,1155,201,24,0.06,(895,151,85,24)),
 ('SC-250','吸管杯250ml','喂养','学饮杯','成长期',3.2,12.9, 852,205,16,0.01,(424,177,121,130)),
 ('BS-4P','婴儿床品4件套','家居','床品','成熟期',11,39.9,1545,233,34,0.09,(780,371,262,132)),
 ('CM-90','护脊婴儿床垫90×190','家居','床垫','成长期',38,99, 944,153,40,0.15,(385,356,103,100)),
 ('MP-60','隔尿床笠60×80','家居','床品','成熟期',2.8,10.9,1652,153,28,0.07,(595,531,382,144)),
 ('BS-300','二类婴儿洗发沐浴','洗护','洗护','成熟期',2.2,8.9,1263,157,11,0.11,(739,142,233,149)),
 ('CM-50','护臀膏50ml','洗护','护肤','成熟期',1.6,7.9,1479,295,13,0.11,(661,515,155,148)),
 ('TK-100','早教积木100pcs','玩具','益智玩具','成熟期',6.5,24.9,1229,75,25,0.10,(224,566,342,97)),
 ('SW-60','婴儿感统球60cm','玩具','感统玩具','成熟期',4.8,19.9,1030,225,19,0.07,(767,142,117,4)),
 ('HT-01','婴儿背带','出行','背带','成熟期',9.5,34.9,1104,31,27,0.04,(258,450,276,120)),
 ('NP-01','婴儿床围护栏','家居','安全护栏','成熟期',12,44.9,1286,160,31,0.10,(382,519,289,96)),
 ('TP-02','婴儿体温计额温枪','健康','监测','成熟期',7.2,29.9,1434,247,21,0.05,(609,392,366,67)),
 ('PT-03','恒温水壶1.5L','喂养','水具','成熟期',8.4,32.9, 860,106,29,0.06,(355,260,172,73)),
 ('SW-01','防惊跳睡袋','家居','睡袋','季节性',7.8,27.9, 915,293,33,0.16,(407,310,167,31)),
 ('BB-Rain','婴儿车雨罩','配件','雨具','季节性',3.5,14.9,1005,21,17,0.01,(454,383,94,74)),
 ('CM-Winter','加厚连体睡衣NB','服饰','服饰','季节性',5.2,22.9,1113,103,35,0.10,(502,292,265,54)),
 ('TK-Xmas','圣诞主题积木','玩具','益智玩具','季节性',8.9,34.9,   0,  0, 0,0.00,(0,0,0,0)),
]
WEEK = {'BB-1000':267,'BB-1100':224,'CS-200':82,'MB-300':147,'NB-DB01':101,'NB-DB02':221,
 'NB-Pull':273,'FW-80':75,'BF-150':225,'BF-250':278,'FM-02':211,'SC-250':276,'BS-4P':96,
 'CM-90':323,'MP-60':263,'BS-300':391,'CM-50':136,'TK-100':368,'SW-60':180,'HT-01':381,
 'NP-01':108,'TP-02':118,'PT-03':373,'SW-01':366,'BB-Rain':167,'CM-Winter':295,'TK-Xmas':28}

# ============ 2. 计划参数 ============
PLAN = {
 'BB-1000': dict(sig=180,L=45,moq=50,mult=10,msa=4300,sup='供应商H-大件',cap=8000,prod=2500,exp=0,st='正常'),
 'BB-1100': dict(sig=150,L=45,moq=40,mult=10,msa=5280,sup='供应商H-大件',cap=6000,prod=2000,exp=0,st='正常'),
 'CS-200':  dict(sig=48, L=40,moq=60,mult=10,msa=3480,sup='供应商I-安全',cap=4000,prod=1500,exp=0,st='正常'),
 'MB-300':  dict(sig=85, L=42,moq=80,mult=10,msa=3600,sup='供应商I-安全',cap=3000,prod=1200,exp=0,st='清库不补'),
 'NB-DB01': dict(sig=60, L=25,moq=3000,mult=500,msa=9600,sup='供应商J-纸尿裤',cap=25000,prod=8000,exp=0,st='正常'),
 'NB-DB02': dict(sig=130,L=25,moq=3000,mult=500,msa=11400,sup='供应商J-纸尿裤',cap=30000,prod=15000,exp=0,st='正常'),
 'NB-Pull': dict(sig=140,L=25,moq=2500,mult=500,msa=10250,sup='供应商J-纸尿裤',cap=22000,prod=9000,exp=0,st='正常'),
 'FW-80':   dict(sig=40, L=22,moq=5000,mult=1000,msa=5500,sup='供应商K-湿巾',cap=35000,prod=12000,exp=0,st='正常'),
 'BF-150':  dict(sig=130,L=30,moq=500,mult=100,msa=1200,sup='供应商L-喂养',cap=9000,prod=3000,exp=0,st='正常'),
 'BF-250':  dict(sig=150,L=30,moq=500,mult=100,msa=1400,sup='供应商L-喂养',cap=9000,prod=4000,exp=0,st='正常'),
 'FM-02':   dict(sig=115,L=32,moq=100,mult=20,msa=2400,sup='供应商L-喂养',cap=1500,prod=600,exp=0,st='正常'),
 'SC-250':  dict(sig=160,L=28,moq=600,mult=100,msa=1920,sup='供应商L-喂养',cap=7000,prod=2500,exp=0,st='正常'),
 'BS-4P':   dict(sig=55, L=40,moq=200,mult=50,msa=2200,sup='供应商M-家居',cap=3500,prod=1400,exp=0,st='正常'),
 'CM-90':   dict(sig=240,L=45,moq=60,mult=10,msa=2280,sup='供应商M-家居',cap=9000,prod=3000,exp=0,st='正常'),
 'MP-60':   dict(sig=140,L=35,moq=800,mult=100,msa=2240,sup='供应商M-家居',cap=9000,prod=3500,exp=0,st='正常'),
 'BS-300':  dict(sig=210,L=20,moq=2000,mult=500,msa=4400,sup='供应商N-洗护',cap=16000,prod=9000,exp=2.0,st='正常'),
 'CM-50':   dict(sig=75, L=20,moq=2000,mult=500,msa=3200,sup='供应商N-洗护',cap=14000,prod=6000,exp=4,st='正常'),
 'TK-100':  dict(sig=190,L=28,moq=200,mult=50,msa=1300,sup='供应商O-玩具',cap=6000,prod=1200,exp=0,st='正常'),
 'SW-60':   dict(sig=100,L=30,moq=150,mult=30,msa=720,sup='供应商O-玩具',cap=2000,prod=800,exp=0,st='停采'),
 'HT-01':   dict(sig=200,L=30,moq=150,mult=30,msa=1425,sup='供应商P-出行',cap=6000,prod=1400,exp=0,st='正常'),
 'NP-01':   dict(sig=60, L=38,moq=150,mult=30,msa=1800,sup='供应商M-家居',cap=1800,prod=700,exp=0,st='正常'),
 'TP-02':   dict(sig=65, L=25,moq=200,mult=50,msa=1440,sup='供应商Q-健康',cap=2200,prod=900,exp=0,st='正常'),
 'PT-03':   dict(sig=190,L=30,moq=150,mult=30,msa=1260,sup='供应商L-喂养',cap=6000,prod=1600,exp=0,st='正常'),
 'SW-01':   dict(sig=185,L=35,moq=200,mult=50,msa=1560,sup='供应商M-家居',cap=8000,prod=1100,exp=0,st='正常'),
 'BB-Rain': dict(sig=90, L=30,moq=300,mult=50,msa=1050,sup='供应商H-大件',cap=2000,prod=600,exp=0,st='停采'),
 'CM-Winter':dict(sig=160,L=32,moq=300,mult=50,msa=1560,sup='供应商R-服饰',cap=4000,prod=2600,exp=0,st='正常'),
 'TK-Xmas': dict(sig=15, L=30,moq=500,mult=100,msa=4450,sup='供应商O-玩具',cap=1500,prod=200,exp=0,st='正常',note2='圣诞新品首单,供应商产能紧张'),
}
DEM = {
 'BB-1000':(238,267,36.5,38,51,'双11大件婴儿车主推款，年货节延续高需求'),
 'BB-1100':(200,224,30.8,32,43,'双人车礼赠场景，Q4送礼季抬升'),
 'CS-200':(74,82,11.2,12,16,'安全座椅换季刚需，双11套装带动'),
 'MB-300':(132,147,20.2,21,26,'新生儿提篮进入清库，需求自然回落'),
 'NB-DB01':(90,101,13.7,14,16,'纸尿裤日用刚需，年货节囤货小幅抬升'),
 'NB-DB02':(198,221,30.1,32,37,'夜用纸尿裤复购稳定，大促套装抬升'),
 'NB-Pull':(244,273,37.1,39,45,'拉拉裤走量款，双11+年货双高峰'),
 'FW-80':(67,75,10.2,11,13,'湿巾随纸尿裤联动，Q4温和增长'),
 'BF-150':(201,225,30.6,32,40,'奶瓶双11礼盒套装带动'),
 'BF-250':(248,278,37.8,40,50,'250ml规格大促主推'),
 'FM-02':(188,211,28.7,30,38,'辅食机开学季（2026-02）备货前置'),
 'SC-250':(246,276,37.5,39,49,'学饮杯开学季+双11叠加'),
 'BS-4P':(86,96,13.1,14,18,'床品圣诞新生儿季需求'),
 'CM-90':(288,323,43.9,46,60,'床垫大件，双11家装婴儿房场景'),
 'MP-60':(235,263,35.7,38,49,'隔尿垫高频消耗，年货节囤货'),
 'BS-300':(349,391,53.2,56,67,'洗护双11美妆个护大促头部款'),
 'CM-50':(121,136,18.5,19,23,'护臀膏随纸尿裤联动'),
 'TK-100':(328,368,50.0,53,85,'早教积木圣诞玩具季爆发'),
 'SW-60':(161,180,24.5,26,31,'感统球供应商停采，本周期不下单'),
 'HT-01':(340,381,51.8,54,73,'婴儿背带出行刚需，双11大促主推'),
 'NP-01':(96,108,14.7,15,20,'床围护栏开学季前置备货'),
 'TP-02':(105,118,16.0,17,19,'体温计冬季流感季需求'),
 'PT-03':(333,373,50.7,53,66,'恒温水壶开学季+双11叠加'),
 'SW-01':(327,366,49.8,52,94,'防惊跳睡袋冬季高峰，Q4为全年最旺'),
 'BB-Rain':(149,167,22.7,24,8,'雨罩入冬淡季且供应商停采'),
 'CM-Winter':(263,295,40.1,42,76,'加厚睡衣冬装换季刚需，年货节爆发'),
 'TK-Xmas':(0,28,0,4,24,'2025-10-15新品，圣诞季首发，Q4为唯一销售窗口'),
}

SAFETY = {'A':1.645,'B':1.282,'C':1.040}
T_COVER = 30
INTRANSIT_WINDOW = 30
OVERSTOCK_DAYS = 100
HIGH_AGE = 0.15
EXP_CAP_MONTHS = 6
EXP_RATIO = 0.6
STOCKOUT_WINDOW = 14

def ci(x): return int(math.ceil(x - 1e-9))

ABC = {}
for s in ['BB-1100','BB-1000','CM-90','MB-300','FM-02']: ABC[s]='A'
for s in ['HT-01','PT-03','CS-200','SW-01','TK-100','CM-Winter','NP-01','BS-4P']: ABC[s]='B'
for s,_,_,_,_,_,_,_,_,_,_,_ in RAW: ABC.setdefault(s,'C')

# ============ 3. 计算引擎 ============
rows=[]
for (sku,name,cat1,cat2,life,cost,price,avail,transit,eta,age180,wh) in RAW:
    p=PLAN[sku]; abc=ABC[sku]
    d12,d4,d9,d0,dq4,note=DEM[sku]; D=dq4
    usable_transit = transit if (transit>0 and eta<=INTRANSIT_WINDOW) else 0
    transit_late = transit if (transit>0 and eta>INTRANSIT_WINDOW) else 0
    IP = avail + usable_transit
    SS = ci(SAFETY[abc]*p['sig']*math.sqrt(p['L']/7))
    ROP = ci(D*p['L']+SS)
    cover = avail/D if D>0 else float('inf')
    target = ci(D*(p['L']+T_COVER)+SS)
    if p['st']!='正常':
        trig='排除'; level='—'
    elif IP<=SS: trig='触发'; level='红色-紧急'
    elif IP<=ROP: trig='触发'; level='黄色-常规'
    else: trig='未触发'; level='绿色-无需补货'
    net = max(0, target-IP) if trig=='触发' else 0
    qty=0; amt=0.0
    if net>0:
        qty = ci(net/p['mult'])*p['mult']
        if qty<p['moq']: qty=p['moq']
        if qty*cost<p['msa']:
            qty = ci(p['msa']/cost/p['mult'])*p['mult']
        amt = qty*cost
    exp_flag=False; exp_raw=qty
    if trig=='触发' and p['exp']>0 and p['exp']<=EXP_CAP_MONTHS and qty>0:
        capq = p['exp']*30*D*EXP_RATIO
        if qty>capq:
            qty = int(capq//p['mult'])*p['mult']   # 效期上限内向下取整
            if qty<p['moq']: qty=0                  # 低于MOQ则本期不生成订货量
            amt=qty*cost; exp_flag=True
    cap_left = max(0, p['cap']-p['prod'])
    cap_flag = (trig=='触发' and qty>0 and qty>cap_left)
    risks=[]
    if trig=='触发' and cover<STOCKOUT_WINDOW: risks.append('双11窗口断货风险')
    if trig=='未触发' and cover>OVERSTOCK_DAYS: risks.append('超储预警')
    if age180>=HIGH_AGE: risks.append('高库龄提示')
    if transit_late>0: risks.append('在途延迟')
    if cap_flag: risks.append('产能受限')
    if exp_flag and qty==0: risks.append('效期约束暂缓')
    if p['st']!='正常': risks.append('状态:'+p['st'])
    rows.append(dict(sku=sku,name=name,cat1=cat1,cat2=cat2,life=life,cost=cost,price=price,
        avail=avail,wh=wh,transit=transit,eta=eta,age180=age180,transit_late=transit_late,
        usable_transit=usable_transit,d12=d12,d4=d4,d9=d9,D0=d0,D=D,SS=SS,ROP=ROP,IP=IP,
        target=target,net=net,qty=qty,amt=round(amt,2),exp_flag=exp_flag,cap_flag=cap_flag,
        cap_left=cap_left,trig=trig,level=level,cover=round(cover,1),risks=risks,note=note,
        abc=abc,sig=p['sig'],L=p['L'],moq=p['moq'],mult=p['mult'],msa=p['msa'],
        sup=p['sup'],cap=p['cap'],prod=p['prod'],exp=p['exp'],st=p['st'],
        note2=p.get('note2','')))

def appr(a):
    return '计划专员' if a<=50000 else ('供应链经理' if a<=200000 else '供应链总监')

summary=dict(
    total=len(rows),
    red=sum(1 for r in rows if r['level']=='红色-紧急'),
    yellow=sum(1 for r in rows if r['level']=='黄色-常规'),
    green=sum(1 for r in rows if r['level']=='绿色-无需补货'),
    excluded=sum(1 for r in rows if r['level']=='—'),
    triggered=sum(1 for r in rows if r['trig']=='触发'),
    qty_total=sum(r['qty'] for r in rows),
    amt_total=round(sum(r['amt'] for r in rows),2),
    exp_trunc=[r['sku'] for r in rows if r['exp_flag']],
    cap_limited=[r['sku'] for r in rows if r['cap_flag']],
    overstock=[r['sku'] for r in rows if '超储预警' in r['risks']],
    stockout_risk=[r['sku'] for r in rows if '双11窗口断货风险' in r['risks']],
    high_age=[r['sku'] for r in rows if '高库龄提示' in r['risks']],
    transit_late=[r['sku'] for r in rows if '在途延迟' in r['risks']],
    excluded_list=[(r['sku'],r['st']) for r in rows if r['level']=='—'],
    approve={}, approve_amt={},
)
for r in rows:
    if r['qty']>0:
        k=appr(r['amt']); summary['approve'][k]=summary['approve'].get(k,0)+1
        summary['approve_amt'][k]=round(summary['approve_amt'].get(k,0)+r['amt'],2)

print(json.dumps(summary,ensure_ascii=False,indent=1))
print()
for r in rows:
    print(f"{r['sku']:9s} {r['abc']} D={r['D']:3d} 可售={r['avail']:5d} 在途={r['transit']:4d}(ETA{r['eta']:2d}) IP={r['IP']:5d} SS={r['SS']:4d} ROP={r['ROP']:5d} 目标={r['target']:5d} 净={r['net']:5d} 下单={r['qty']:5d} ${r['amt']:>10,.0f} {r['level']:8s} 覆盖={r['cover']:6.1f}d 风险={','.join(r['risks']) or '-'}")
json.dump(dict(rows=rows,summary=summary), open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============ 4. xlsx 生成 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None, start_row=1):
    r = start_row
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and j>2: c.number_format='#,##0'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(start_row+ (2 if notes else 1) +1, 1)

R = {r['sku']:r for r in rows}

# ---------- 附件01 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='SKU主数据与库存'
hdr = ['SKU编码','商品名称','品类','二级类目','生命周期','ABC分级','采购成本(USD)','当前可售(件)','在途数量(件)','在途ETA(天,自2025-11-01)','库龄>180天占比','效期(月)','状态']
data=[]
for (sku,name,cat1,cat2,life,cost,price,avail,transit,eta,age180,wh) in RAW:
    p=PLAN[sku]
    data.append([sku,name,cat1,cat2,life,ABC[sku],cost,avail,transit,eta,age180,p['exp'],p['st']])
style_sheet(ws,hdr,data,[12,22,9,10,9,8,11,11,11,14,13,8,10],
 '棉朵BloomBaby · Q4补货需求识别项目 · 附件01 SKU主数据与库存快照（数据截止2025-10-31，识别基准日2025-11-01）',
 notes=['口径说明：①当前可售=杭州仓+FBA美西+FBA欧洲+墨西哥海外仓四仓在库合计，分仓明细见同工作簿"分仓库存明细"页；②在途ETA=在途货物最早预计到货日距2025-11-01的天数；③效期(月)=剩余效期月数，0表示无有效期约束；④状态取值：正常/清库不补/停采。'])
ws2 = wb.create_sheet('分仓库存明细')
hdr2=['SKU编码','商品名称','杭州仓(件)','FBA美西(件)','FBA欧洲(件)','墨西哥海外仓(件)','四仓合计(件)','与主表可售核对']
data2=[]
for (sku,name,cat1,cat2,life,cost,price,avail,transit,eta,age180,wh) in RAW:
    data2.append([sku,name,wh[0],wh[1],wh[2],wh[3],sum(wh),'一致' if sum(wh)==avail else '不一致'])
style_sheet(ws2,hdr2,data2,[12,22,11,11,11,14,11,12],
 '棉朵BloomBaby · 分仓库存明细（2025-10-31）',
 notes=['说明：分仓明细仅供渠道结构参考；本次补货识别按品牌级采购口径，库存统一采用四仓合计。'])
wb.save(os.path.join(ATT,'附件01_SKU主数据与库存快照.xlsx'))

# ---------- 附件02 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='需求预测'
hdr=['SKU编码','商品名称','近12周周均销量(件)','近4周周均销量(件)','2025年9月日均(件)','基准日均需求(件/日)','Q4大促日均需求(件/日)','周需求标准差(件)','需求说明']
data=[]
for (sku,name,cat1,cat2,life,cost,price,avail,transit,eta,age180,wh) in RAW:
    d12,d4,d9,d0,dq4,note=DEM[sku]
    data.append([sku,name,d12,d4,d9,d0,dq4,PLAN[sku]['sig'],note])
style_sheet(ws,hdr,data,[12,22,13,13,13,14,16,13,46],
 '棉朵BloomBaby · Q4补货需求识别项目 · 附件02 历史销量与需求预测',
 notes=['口径说明：①基准日均需求=常规销售期日均；②Q4大促日均需求=覆盖双11/黑五/圣诞/年货节窗口的测算日均，已含大促与季节性系数；③周需求标准差用于安全库存计算；④新品TK-Xmas于2025-10-15上架，近12周周均为0属正常。'])
wb.save(os.path.join(ATT,'附件02_历史销量与需求预测.xlsx'))

# ---------- 附件03 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='补货规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ['RB-001','可用库存口径','可用库存=当前可售+ETA≤30天的在途数量；ETA>30天在途不计入可用库存，相关SKU列入"在途延迟"提示','全部SKU'],
 ['RB-002','需求口径','测算日均需求采用附件02"Q4大促日均需求(件/日)"；"基准日均需求"仅作参考列示，不得用于触发判定','全部SKU'],
 ['RB-003','安全库存','安全库存=ceil(z×周需求标准差×sqrt(采购交期天数/7))，结果向上取整；z值按ABC分级取值','全部SKU'],
 ['RB-004','再订货点与触发','再订货点ROP=ceil(日均需求×采购交期+安全库存)；可用库存≤ROP即触发补货需求','全部SKU'],
 ['RB-005','紧急度分级','可用库存≤安全库存→红色-紧急(断货风险,需加急)；安全库存<可用库存≤ROP→黄色-常规；可用库存>ROP→绿色-无需补货；状态为清库不补/停采→不计算,标记"—"并输出状态结论','全部SKU'],
 ['RB-006','目标库存与订货量','目标库存=ceil(日均需求×(采购交期+30)+安全库存)；净补货需求=max(0,目标库存-可用库存)；订货量=净需求向上取整至订货倍数,不足MOQ按MOQ下单,且订货金额≥最小起订金额；金额=订货量×采购成本(USD)','触发SKU'],
 ['RB-007','效期约束','剩余效期≤6个月的SKU,订货量≤剩余效期月×30×日均需求×0.6；超限时按订货倍数向下取整,若取整结果低于MOQ则本期不生成订货量并标记"效期约束"','有有效期SKU'],
 ['RB-008','产能约束','订货量>供应商月可接产能(=月产能上限-当前在产订单)时不截断订货量,标记"产能受限",建议分批交付或启用备选供应商','触发SKU'],
 ['RB-009','异常识别','①触发SKU且可售÷日均需求<14天→"双11窗口断货风险";②未触发且可售÷日均需求>100天→"超储预警";③库龄>180天占比≥15%→"高库龄提示";④停采SKU属大促品类→提示缺货风险','全部SKU'],
 ['RB-010','审批权限与交付','单SKU订货金额≤5万美元→计划专员审批;5-20万美元→供应链经理;>20万美元→供应链总监；交付《补货需求识别与建议表》+异常清单+审批路径','全部SKU'],
]
style_sheet(ws,hdr,rules,[10,14,80,10],
 '棉朵BloomBaby · Q4补货需求识别项目 · 附件03 补货规则与服务水平',
 notes=['说明：以上规则为本次识别的唯一判定依据；z值与阈值如下表。'])
ws2 = wb.create_sheet('服务水平参数')
hdr2=['参数','取值','说明']
svc=[['ABC分级定义','A=近13周销售额前20%(5个SKU)；B=20%-50%(8个SKU)；C=其余14个SKU','按周均销量×建议零售价计算销售额排名'],
 ['目标服务水平z值','A=1.645(95%)；B=1.282(90%)；C=1.040(85%)','单侧周期服务水平对应标准正态分位'],
 ['补货周期T','30天','目标库存=日均需求×(采购交期+30)+安全库存'],
 ['在途可用窗口','ETA≤30天','超窗在途不计入可用库存(RB-001)'],
 ['双11窗口','2025-11-08至11-21,共14天','断货风险判定窗口(RB-009①)'],
 ['审批权限金额档','≤5万美元/5-20万美元/>20万美元','对应计划专员/供应链经理/供应链总监(RB-010)']]
style_sheet(ws2,hdr2,svc,[16,52,60],
 '棉朵BloomBaby · 服务水平与库存策略参数')
wb.save(os.path.join(ATT,'附件03_补货规则与服务水平.xlsx'))

# ---------- 附件04 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='事件日历'
hdr=['日期/周期','事件','影响品类','需求影响说明']
events=[
 ['2025-10-20','双11预售开启(定金)','全场','预售SKU锁定部分Q4需求'],
 ['2025-10-31','库存快照基准日','—','库存与在途数据截止日'],
 ['2025-11-01','本次补货需求识别基准日','—','可用库存与在途ETA以此为基准'],
 ['2025-11-08至11-21','双11现货售卖(14天窗口)','全场','大促峰值,覆盖窗口第1-14天'],
 ['2025-11-11','双11高潮日','全场','单日需求峰值'],
 ['2025-11-28至12-02','黑五(Amazon US/EU)','全场','北美大促第二高峰'],
 ['2025-12-15至12-25','圣诞季','玩具/床品/服饰/出行','圣诞礼赠与新生儿季,玩具类爆发'],
 ['2026-01-10至02-17','年货节','消耗品/家居/喂养','囤货刚需,纸尿裤湿巾床品高峰'],
 ['2026-02至03','开学季','喂养/家居','辅食机/学饮杯/床围护栏备货期'],
 ['常年','季节性背景','纸尿裤/湿巾夏季峰值,Q4回落;防惊跳睡袋/加厚睡衣冬季高峰;圣诞积木仅Q4窗口','已计入附件02 Q4大促日均需求系数'],
]
style_sheet(ws,hdr,events,[20,30,22,52],
 '棉朵BloomBaby · Q4补货需求识别项目 · 附件04 活动与事件日历',
 notes=['说明：事件日历为需求背景参考；Q4大促日均需求已按品类事件系数预调(见附件02需求说明),识别计算直接采用该口径(RB-002)。'])
wb.save(os.path.join(ATT,'附件04_活动与事件日历.xlsx'))

# ---------- 附件05 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='供应约束'
hdr=['SKU编码','商品名称','供应商','采购交期(天)','最小起订量MOQ(件)','订货倍数(件)','最小起订金额(USD)','供应商月产能上限(件)','当前在产订单(件)','月可接产能(件)','备注']
data=[]
for (sku,name,cat1,cat2,life,cost,price,avail,transit,eta,age180,wh) in RAW:
    p=PLAN[sku]
    note=p.get('note2','')
    if p['st']=='清库不补': note=(note+'；' if note else '')+'清库品,供应商不再接单'
    if p['st']=='停采': note=(note+'；' if note else '')+'供应商停采,本周期不生成补货建议'
    data.append([sku,name,p['sup'],p['L'],p['moq'],p['mult'],p['msa'],p['cap'],p['prod'],max(0,p['cap']-p['prod']),note])
style_sheet(ws,hdr,data,[12,22,13,11,13,10,14,14,13,12,30],
 '棉朵BloomBaby · Q4补货需求识别项目 · 附件05 供应约束与在途订单',
 notes=['口径说明：①月可接产能=供应商月产能上限-当前在产订单；②采购交期自下单至入库天数;③在途订单明细见同工作簿"在途订单明细"页。'])
ws2 = wb.create_sheet('在途订单明细')
hdr2=['PO号','SKU编码','商品名称','在途数量(件)','预计到货日','ETA(天,自2025-11-01)','是否计入可用库存(ETA≤30)','备注']
data2=[]; po_i=1
base=date(2025,11,1)
for (sku,name,cat1,cat2,life,cost,price,avail,transit,eta,age180,wh) in RAW:
    if transit>0:
        arr=(base+timedelta(days=eta)).isoformat()
        data2.append([f'PO-2510-{po_i:03d}',sku,name,transit,arr,eta,'是' if eta<=30 else '否','窗口外到货不计入可用库存' if eta>30 else ''])
        po_i+=1
style_sheet(ws2,hdr2,data2,[13,10,22,12,13,15,15,26],
 '棉朵BloomBaby · 在途订单明细（截至2025-11-01）',
 notes=['说明：每SKU一笔在途PO,数量与附件01在途数量一致;ETA>30天的PO不计入可用库存(RB-001)。'])
wb.save(os.path.join(ATT,'附件05_供应约束与在途订单.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='补货识别总表'
hdr=['SKU编码','商品名称','品类','ABC','日均需求D(件/日)','当前可售(件)','可用在途(件)','可用库存IP(件)','安全库存SS(件)','再订货点ROP(件)','触发判定','紧急度','目标库存(件)','净补货需求(件)','建议订货量(件)','订货金额(USD)','命中规则/说明','风险标记']
data=[]
for r in rows:
    if r['trig']=='触发':
        note='RB-004触发;RB-006取整'
        if r['exp_flag']: note+=';RB-007效期截断'
        if r['cap_flag']: note+=';RB-008产能受限'
        if r['sku']=='TK-Xmas': note+=';新品首单'
    elif r['trig']=='未触发': note='RB-004未触发(IP>ROP)'
    else: note='RB-005状态排除:'+r['st']
    data.append([r['sku'],r['name'],r['cat1'],r['abc'],r['D'],r['avail'],r['usable_transit'],r['IP'],r['SS'],r['ROP'],
                 '触发' if r['trig']=='触发' else ('未触发' if r['trig']=='未触发' else '排除'),
                 r['level'],r['target'],r['net'],r['qty'],r['amt'],note,';'.join(r['risks']) if r['risks'] else '—'])
style_sheet(ws,hdr,data,[11,20,8,6,11,10,10,10,9,10,8,10,10,11,10,12,34,30],
 '棉朵BloomBaby · Q4补货需求识别与建议表（基准日2025-11-01；金额单位:USD）',
 notes=['口径：可用库存IP=当前可售+ETA≤30天在途(RB-001)；测算日均需求=Q4大促日均需求(RB-002)；安全库存/ROP/目标库存按RB-003/004/006；仅触发SKU生成净需求与订货量。'])

ws2 = wb.create_sheet('异常与风险清单')
ws2.cell(1,1,'棉朵BloomBaby · Q4补货需求识别 · 异常与风险清单（基准日2025-11-01）').font=TITLE_FONT
exc=[
 ['类别','SKU','说明与建议','依据'],
 ['双11窗口断货风险','BB-1000、PT-03、SW-01、TK-Xmas','可售÷日均需求<14天,双11现货期(11-08~11-21)存在断货风险;BB-1000/TK-Xmas已列红色紧急,PT-03/SW-01建议与紧急补货合并评估加急发货','RB-009①'],
 ['超储预警','NB-DB01、FW-80','未触发补货且可售覆盖>100天(NB-DB01约103天、FW-80约119天),建议Q4以促销/搭赠去化,暂缓新补货','RB-009②'],
 ['高库龄提示','MB-300、NB-DB02、NB-Pull、FW-80、CM-90、SW-01','库龄>180天占比≥15%;补货SKU(NB-Pull/CM-90/SW-01)建议优先出清呆滞批次,MB-300清库中无需处理','RB-009③'],
 ['在途延迟','BB-1000、BS-4P、CM-90、NP-01、SW-01、CM-Winter','在途ETA>30天未计入可用库存;其中BB-1000/CM-90/SW-01/CM-Winter已触发补货,建议跟催到货或评估空运补位','RB-001'],
 ['效期截断','BS-300','剩余效期2个月,订货量上限=2×30×67×0.6=2412件,原始需求2500件按500件倍数向下取整为2000件,差额500件建议效期后分批','RB-007'],
 ['产能受限','FM-02、CM-Winter、TK-Xmas','订货量超供应商月可接产能:FM-02需1420件/可接900件(缺口520);CM-Winter需4050件/可接1400件(缺口2650);TK-Xmas需1500件/可接1300件(缺口200)。建议分批交付或启用备选供应商','RB-008'],
 ['状态排除','MB-300(清库不补)、SW-60(停采)、BB-Rain(停采)','不生成补货量仅输出状态结论;SW-60感统球停采恰逢圣诞玩具季,若平台在售链接存在缺货风险,建议运营评估替代品或下架;MB-300清库+高库龄,建议加速去化','RB-005'],
 ['审批路径','BB-1000($356,900)、BB-1100($351,120)','两笔订货金额均>20万美元,需供应链总监审批;CM-90($173,280)5-20万美元区间需供应链经理审批;其余12个下单SKU均≤5万美元由计划专员审批','RB-010'],
]
r=1
for row in exc:
    for j,v in enumerate(row,1):
        c=ws2.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        if r==1: c.fill=HDR_FILL; c.font=HDR_FONT
    r+=1
for j,w in enumerate([16,30,90,10],1): ws2.column_dimensions[get_column_letter(j)].width=w

ws3 = wb.create_sheet('汇总')
ws3.cell(1,1,'棉朵BloomBaby · Q4补货需求识别 · 汇总（基准日2025-11-01）').font=TITLE_FONT
appr_total = {k: round(v,0) for k,v in summary['approve_amt'].items()}
srows=[
 ['指标','数值','口径说明'],
 ['识别SKU总数','27','附件01全部在售SKU(含1个新品TK-Xmas)'],
 ['触发补货需求SKU数','15','红色紧急3+黄色常规12;含新品首单1个'],
 ['红色-紧急','3','BB-1000、CM-90、TK-Xmas(可用库存≤安全库存)'],
 ['黄色-常规','12','安全库存<可用库存≤再订货点'],
 ['绿色-无需补货','9','可用库存>再订货点'],
 ['状态排除','3','MB-300清库不补;SW-60、BB-Rain停采'],
 ['建议订货量合计(件)',f"{summary['qty_total']:,}",'仅触发SKU,按RB-006/007取整后'],
 ['订货金额合计(USD)',f"${summary['amt_total']:,.0f}",'订货量×采购成本'],
 ['效期截断SKU','1','BS-300:2500件→2000件'],
 ['产能受限SKU','3','FM-02、CM-Winter、TK-Xmas(订货量未截断,建议分批)'],
 ['双11断货风险SKU','4','BB-1000、PT-03、SW-01、TK-Xmas'],
 ['超储预警SKU','2','NB-DB01、FW-80'],
 ['高库龄提示SKU','6','MB-300、NB-DB02、NB-Pull、FW-80、CM-90、SW-01'],
 ['在途延迟SKU','6','BB-1000、BS-4P、CM-90、NP-01、SW-01、CM-Winter'],
 ['审批分布',f"总监{summary['approve'].get('供应链总监',0)}笔(${appr_total.get('供应链总监',0):,.0f})/经理{summary['approve'].get('供应链经理',0)}笔(${appr_total.get('供应链经理',0):,.0f})/专员{summary['approve'].get('计划专员',0)}笔(${appr_total.get('计划专员',0):,.0f})",'按RB-010金额档'],
]
r=1
for row in srows:
    for j,v in enumerate(row,1):
        c=ws3.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        if r==1: c.fill=HDR_FILL; c.font=HDR_FONT
    r+=1
for j,w in enumerate([24,20,80],1): ws3.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(DEL,'补货需求识别与建议表.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
