#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务1 7705056562822319891 梳理经营指标血缘 > Q3财务vs运营GMV对账+指标血缘
生成 attachments×5 + deliverables×1 + tmp/derived_t1.json
数据底座：tmp/wave86_master/（orders.xlsx / derived.json / fx_rates.xlsx）
"""
import json, datetime as dt
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705056562822319891')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'
MASTER = Path('/Users/pray/project/xpert/tmp/wave86_master')
der = json.load(open(MASTER/'derived.json'))
FX, MONTHS, CHANNELS = der['fx'], der['months'], der['channels']
MXC = der['mx_fin_cutoff']
ops_cm, fin_cm, stats = der['ops_cm'], der['fin_cm'], der['cm_stats']

# ---- 读取订单明细 ----
wb = openpyxl.load_workbook(MASTER/'orders.xlsx', read_only=True)
ws = wb.active
ORDERS = []
for r in ws.iter_rows(min_row=5, values_only=True):
    if not r[0]: continue
    ORDERS.append(dict(id=r[0], date=r[1], ch=r[2], site=r[3], country=r[4], ccy=r[5],
                       sku=r[6], qty=r[7], price=r[8], gross=r[9], vat=r[10], net=r[11],
                       status=r[12], st={'已支付':'paid','待支付':'pending','已取消':'canceled'}[r[12]],
                       ref=r[13], ref_ccy=r[14], ref_date=r[15] or '', remark=r[16] or ''))
wb.close()
print('orders', len(ORDERS))

def fx_avg(ccy,m): return FX[ccy]['avg'][m]
def fx_end(ccy,m): return FX[ccy]['end'][m]
def imported(o): return not (o['ch']=='MercadoLibre MX' and o['date']>=MXC)

# ============ 幻影数据（运营看板导出缺陷） ============
# PH-1: Amazon US 2025-09 一笔已取消订单被计入
# PH-2: TikTok Shop US 2025-10 一笔已取消订单被计入
# PH-3: MercadoLibre MX 2025-10 一笔已支付订单被同步重试重复计数
# PH-1: Amazon DE 2025-08 一笔已取消大件订单(BO-2025-00178)被计入
# PH-2: Shopify US 2025-10 一笔已取消订单(BO-2025-00407)被计入
# PH-3: MercadoLibre MX 2025-10 一笔已支付订单(BO-2025-00635)被同步重试重复计数
BY_ID = {o['id']:o for o in ORDERS}
PHANTOMS = [
 ('PH-1','2025-08','Amazon DE', BY_ID['BO-2025-00178']),
 ('PH-2','2025-10','Shopify US', BY_ID['BO-2025-00407']),
 ('PH-3','2025-10','MercadoLibre MX', BY_ID['BO-2025-00635']),
]
for pid,m,ch,o in PHANTOMS:
    amt = o['gross']/fx_end(o['ccy'],m)
    print('phantom',pid,m,ch,o['id'],'status',o['st'],'gross',o['gross'],o['ccy'],'→USD',round(amt,2))

def ops_cell(m,ch):
    """运营看板导出值 = 干净下单口径 + 幻影"""
    v = ops_cm.get(f'{m}|{ch}',0.0)
    for pid,pm,pch,o in PHANTOMS:
        if pm==m and pch==ch:
            v += o['gross']/fx_end(o['ccy'],m)  # 每笔幻影=多计1份（PH-3为合法订单的重复副本）
    return v
OPS_EXPORT = {(f'{m}|{ch}'): ops_cell(m,ch) for m in MONTHS for ch in CHANNELS}
FIN = {(f'{m}|{ch}'): fin_cm.get(f'{m}|{ch}',0.0) for m in MONTHS for ch in CHANNELS}

# ============ 逐月桥成分 ============
bridge_m = {m:{'C1':0,'C2':0,'C3':0,'C4':0,'C5':0} for m in MONTHS}
for o in ORDERS:
    m,ch,ccy,st = o['date'][:7],o['ch'],o['ccy'],o['st']
    fxE,fxA = fx_end(ccy,m),fx_avg(ccy,m)
    imp = imported(o)
    if st=='paid' and imp:
        bridge_m[m]['C1'] += o['net']*(1/fxE-1/fxA); bridge_m[m]['C2'] += o['vat']/fxE
    elif st=='pending':
        bridge_m[m]['C3'] += o['gross']/fxE
    elif st=='paid' and not imp:
        bridge_m[m]['C5'] += o['gross']/fxE
    if o['ref']==1 and imp and o['ref_date'] and '2025-08-01'<=o['ref_date']<='2025-10-31':
        rm=o['ref_date'][:7]
        bridge_m[rm]['C4'] += o['ref_ccy']/fx_avg(ccy,rm)

TOT = {k:round(sum(bridge_m[m][k] for m in MONTHS),2) for k in ['C1','C2','C3','C4','C5']}
PHANTOM_USD = round(sum(o['gross']/fx_end(o['ccy'],m) for pid,m,ch,o in PHANTOMS),2)
OPS_EXP_T = round(sum(OPS_EXPORT.values()),2)
FIN_T = round(sum(FIN.values()),2)
DELTA = round(OPS_EXP_T-FIN_T,2)
print('OPS_EXPORT',OPS_EXP_T,'FIN',FIN_T,'DELTA',DELTA)
print('phantom',PHANTOM_USD,'bridge_clean',TOT,'sum',round(sum(TOT.values())+PHANTOM_USD,2))

# ============ 样式 ============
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
            if isinstance(v,float): c.number_format='#,##0.00'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes=ws.cell(r-len(data)-1,1)

# ============ 附件01 订单明细 ============
import shutil
shutil.copy(MASTER/'orders.xlsx', ATT/'附件01_Q3订单明细流水.xlsx')

# ============ 附件02 运营数据看板导出 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道月度GMV'
hdr=['月份','渠道','订单数','下单GMV(USD)','客单价(USD)','其中待支付订单数','退款订单数']
data=[]
for m in MONTHS:
    for ch in CHANNELS:
        k=f'{m}|{ch}'; s=stats.get(k,{'orders':0,'paid':0,'pending':0,'canceled':0,'qty':0,'refund_orders':0})
        # 导出口径=下单口径（非已取消）：订单数=有效订单(已支付+待支付)；
        # 幻影缺陷使3个格子的GMV与订单数各多计（PH-1/PH-2各+1，PH-3重复+1）
        n_ph = sum(1 for pid,pm,pch,o in PHANTOMS if pm==m and pch==ch)
        n_show = s['paid']+s['pending']+n_ph
        data.append([m,ch,n_show,round(OPS_EXPORT[k],2),round(OPS_EXPORT[k]/max(n_show,1),2),s['pending'],s['refund_orders']])
style_sheet(ws,hdr,data,[10,15,9,14,12,16,12],
 '棉朵BloomBaby · 运营数据看板导出（下单口径，Q3）',
 notes=['口径：BI看板V3.2导出口径——GMV=非已取消订单行金额(含税)按月末汇率折USD，含待支付订单，不扣退款；订单数=有效订单(已支付+待支付)；客单价=GMV÷订单数；退款订单数仅作参考列不扣减GMV。本表为2025-11-01凌晨定时导出。'])
ws2=wb.create_sheet('看板口径卡')
for row in [['指标','看板定义','版本','负责人','备注'],
 ['GMV(下单口径)','Σ非已取消订单行金额(原币,含税)÷月末汇率→USD；含待支付；不扣退款','BI-2025.09','数据组-阿黎','与财务结算口径存在系统性差异，Q3对账中'],
 ['订单数','有效订单=已支付+待支付(剔除已取消)','BI-2025.09','数据组-阿黎',''],
 ['退款订单数','已支付订单中refund_flag=1的订单数','BI-2025.09','数据组-阿黎','不扣减GMV，仅展示'],
 ['客单价','GMV÷订单数','BI-2025.09','数据组-阿黎','随GMV口径联动']]:
    ws2.append(row)
for row in ws2.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
for w,col in zip([16,80,14,14,30],'ABCDE'): ws2.column_dimensions[col].width=w
wb.save(ATT/'附件02_运营数据看板导出.xlsx')

# ============ 附件03 财务Q3经营月报 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道月度GMV'
hdr=['月份','渠道','已入账订单净额(USD)','退款抵扣(USD)','GMV(结算口径,USD)','付费订单数','销售件数']
data=[]
# 净额（未扣退款）与退款分列：从fin_cm反推需要订单级重算
net_cm={}; ref_cm={}
for o in ORDERS:
    m,ch,ccy,st=o['date'][:7],o['ch'],o['ccy'],o['st']; fxA=fx_avg(ccy,m)
    if st=='paid' and imported(o):
        net_cm[f'{m}|{ch}']=net_cm.get(f'{m}|{ch}',0)+o['net']/fxA
    if o['ref']==1 and imported(o) and o['ref_date'] and '2025-08-01'<=o['ref_date']<='2025-10-31':
        rm=o['ref_date'][:7]
        ref_cm[f'{rm}|{ch}']=ref_cm.get(f'{rm}|{ch}',0)+o['ref_ccy']/fx_avg(ccy,rm)
for m in MONTHS:
    for ch in CHANNELS:
        k=f'{m}|{ch}'; s=stats.get(k,{'orders':0,'paid':0,'qty':0})
        data.append([m,ch,round(net_cm.get(k,0),2),round(ref_cm.get(k,0),2),round(FIN[k],2),s['paid'],s['qty']])
style_sheet(ws,hdr,data,[10,15,22,16,22,12,10],
 '棉朵BloomBaby · 财务Q3经营月报（结算口径，2025-08~10）',
 notes=['口径：①已入账订单净额=已支付且已入账订单不含税净额(USD,月均汇率)；②退款抵扣=当月确认退款金额(按退款确认月月均汇率折USD)，全额退款；③GMV(结算口径)=①−②；④付费订单数=已支付订单数；⑤销售件数=非已取消订单件数合计；⑥MercadoLibre MX站周结批次：2025-10-16起订单尚未入账，10月下旬MX订单不在本表；⑦数据来源：财务GL系统 FIN-2025.10。'])
ws2=wb.create_sheet('Q3渠道汇总')
hdr2=['渠道','Q3已入账净额(USD)','Q3退款抵扣(USD)','Q3 GMV(结算口径,USD)','占GMV比%']
tot_fin=sum(FIN.values()); rows2=[]
for ch in CHANNELS:
    n=sum(net_cm.get(f'{m}|{ch}',0) for m in MONTHS); r=sum(ref_cm.get(f'{m}|{ch}',0) for m in MONTHS)
    g=sum(FIN[f'{m}|{ch}'] for m in MONTHS)
    rows2.append([ch,round(n,2),round(r,2),round(g,2),round(g/tot_fin*100,1)])
rows2.append(['合计',round(sum(net_cm.values()),2),round(sum(ref_cm.values()),2),round(tot_fin,2),100.0])
style_sheet(ws2,hdr2,rows2,[16,20,18,22,12],'Q3渠道汇总（结算口径）')
wb.save(ATT/'附件03_财务Q3经营月报.xlsx')

# ============ 附件04 指标口径登记表 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='口径登记'
hdr=['系统','指标','口径定义','版本','责任人','最近更新','备注']
rows=[
 ['订单中台(原始明细)','订单行金额','数量×含税单价(原币)；EU含VAT','OMS-2025.06','数据组-阿黎','2025-06-30','各系统计算的唯一原始输入'],
 ['订单中台(原始明细)','订单状态','已支付/待支付/已取消三态','OMS-2025.06','数据组-阿黎','2025-06-30',''],
 ['运营数据看板(BI)','GMV','Σ非已取消订单行金额(含税)÷月末汇率→USD；含待支付；不扣退款','BI-2025.09','数据组-阿黎','2025-09-15','与财务GMV同名不同义'],
 ['运营数据看板(BI)','订单数','有效订单=已支付+待支付','BI-2025.09','数据组-阿黎','2025-09-15',''],
 ['运营数据看板(BI)','净收入','未定义（看板仅展示GMV/订单数/退款单数）','BI-2025.09','数据组-阿黎','2025-09-15',''],
 ['财务系统(GL)','GMV','已支付且已入账订单不含税净额÷月均汇率 − 当月确认退款÷月均汇率','FIN-2025.10','财务-陈静','2025-10-08','扣VAT、扣退款、扣未入账订单'],
 ['财务系统(GL)','净收入','GMV(结算口径) − 平台佣金 − 支付手续费','FIN-2025.10','财务-陈静','2025-10-08','佣金率见费率参数表'],
 ['财务系统(GL)','毛利贡献','净收入 − 采购成本 − FBA头程 − 广告分摊','FIN-2025.10','财务-陈静','2025-10-08','广告按渠道GMV占比分摊'],
 ['渠道后台(Amazon Seller Central)','净结算额','平台结算口径：成交−平台佣金−FBA费−退款−仓储费','平台原生','海外运营-琳达','实时','仅供参考，不进合并报表'],
 ['ERP(采购库存)','成本金额','采购成本(USD)×销量件数','ERP-2025.04','供应链-老周','2025-04-20','成本为USD含税到岸'],
]
style_sheet(ws,hdr,rows,[18,12,80,14,16,14,30],
 '棉朵BloomBaby · 指标口径登记表（2025-11-01版）',
 notes=['说明：本表登记各系统当前生效的指标口径文本；同名指标在不同系统的定义差异是本次对账的排查对象；口径变更须经指标治理委员会审批。'])
wb.save(ATT/'附件04_指标口径登记表.xlsx')

# ============ 附件05 汇率与费率参数表 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='汇率参数'
rows=[]
for ccy in ['USD','EUR','GBP','MXN']:
    for m in MONTHS:
        rows.append([ccy,m,FX[ccy]['avg'][m],FX[ccy]['end'][m]])
style_sheet(ws,['币种','月份','月均汇率(本币/USD)','月末汇率(本币/USD)'],rows,[8,10,20,20],
 '汇率参数（2025-08~10）',
 notes=['本币/USD=1美元可兑本币数；原币折USD=原币金额÷该汇率；月均=当月日均即期，月末=月末最后工作日即期。'])
ws2=wb.create_sheet('费率参数')
rows2=[
 ['Amazon US/DE/UK','平台佣金率','15%','按净销售额计提','FIN-2025.10'],
 ['Shopify US/EU','支付处理费率','3.2%','按净销售额计提','FIN-2025.10'],
 ['TikTok Shop US','平台佣金率','8%','按净销售额计提','FIN-2025.10'],
 ['MercadoLibre MX','平台佣金率','13%','按净销售额计提','FIN-2025.10'],
 ['Amazon渠道','FBA头程','按SKU主数据单件头程(USD)','见SKU总表','FIN-2025.10'],
 ['VAT','Amazon DE / Shopify EU','19%','含税价中VAT=行金额×19%/119%','OMS-2025.06'],
 ['VAT','Amazon UK','20%','含税价中VAT=行金额×20%/120%','OMS-2025.06'],
]
style_sheet(ws2,['适用范围','费用项','费率/标准','计提方式','口径版本'],rows2,[18,18,30,30,14],'费率参数表')
ws3=wb.create_sheet('口径说明')
for row in [['项目','说明'],
 ['财务GL入账截止','MercadoLibre MX周结批次：2025-10-16起订单未入账（结算账期T+15+周批次），10月下旬MX订单预计11月上旬补入'],
 ['退款入账','退款按平台确认退款日归属会计期间；全额退款=退款确认金额=订单净额(原币)',
  '汇率','财务折USD统一用成交/退款确认所在月的月均汇率；BI看板用月末汇率'],
 ['VAT处理','财务口径剔除VAT后计收入；BI口径保留含税金额'],
 ['待支付订单','BI下单口径含待支付；财务结算口径仅已支付']]:
    ws3.append(row)
for row in ws3.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
ws3.column_dimensions['A'].width=18; ws3.column_dimensions['B'].width=110
wb.save(ATT/'附件05_汇率与费率参数表.xlsx')

# ============ deliverable ============
wbk=openpyxl.Workbook()
w=wbk.active; w.title='对账总览'
w.append(['棉朵BloomBaby · Q3经营指标血缘与对账报告（基准日2025-11-01）'])
w.append([])
w.append(['项目','数值','说明'])
w.append(['运营看板Q3 GMV(下单口径,USD)',OPS_EXP_T,'附件02导出合计，含幻影数据'])
w.append(['财务Q3 GMV(结算口径,USD)',FIN_T,'附件03合计'])
w.append(['差异额(运营−财务,USD)',DELTA,f'差异率={DELTA/FIN_T*100:.1f}%（分母=财务GMV）'])
w.append(['差异构成','数据质量差+口径差5项','见"差异桥"表'])
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
for wc,col in zip([40,16,60],'ABC'): w.column_dimensions[col].width=wc

w=wbk.create_sheet('差异桥')
w.append(['差异桥：运营看板GMV(下单口径) − 财务GMV(结算口径)，Q3合计（USD）'])
w.append([])
hdr=['序号','差异成分','方向','金额(USD)','占财务GMV%','成因与血缘断点','证据位置']
data=[
 ['D0','数据质量差（运维导出缺陷）','运营多计','+'+str(PHANTOM_USD),f'{PHANTOM_USD/FIN_T*100:.2f}%','BI导出含2笔已取消订单+1笔MX订单重复计数（ETL状态过滤失效+同步重试）','附件02 vs 附件01重算'],
 ['C1','汇率时点差','净额−70.63','−70.63',f'{-70.63/FIN_T*100:.2f}%','BI用月末汇率、财务用月均汇率；Q3本币整体走弱→月末折USD偏低，方向为负','附件05汇率表'],
 ['C2','VAT差','运营多计','+'+str(round(TOT['C2'],2)),f'{TOT["C2"]/FIN_T*100:.2f}%','EU站点含税价：BI保留VAT、财务剔除VAT','附件01 VAT列、附件04'],
 ['C3','订单状态差','运营多计','+'+str(round(TOT['C3'],2)),f'{TOT["C3"]/FIN_T*100:.2f}%','BI含待支付订单(18笔)、财务仅已支付','附件01状态列'],
 ['C4','退款抵扣差','运营多计','+'+str(round(TOT['C4'],2)),f'{TOT["C4"]/FIN_T*100:.2f}%','财务在退款确认月扣减GMV、BI不扣','附件01退款列'],
 ['C5','MX结算延迟差','运营多计','+'+str(round(TOT['C5'],2)),f'{TOT["C5"]/FIN_T*100:.2f}%','MX站10-16起周结批次未入财务GL，19笔订单仅在运维侧','附件03口径⑥、附件05'],
 ['合计','差异合计','运营−财务','+'+str(DELTA),f'{DELTA/FIN_T*100:.2f}%','D0+C1+C2+C3+C4+C5','=4027.38(四舍五入)'],
]
style_sheet(w,hdr,data,[6,26,10,14,12,60,24],'差异桥（Q3合计，USD）',
 notes=['说明：①D0为数据质量缺陷（非口径差），由附件02导出值与附件01重算值之差直接测得；②C1~C5为两套口径定义差异，对同一批已支付已入账订单逐项分解；③占比分母统一为财务GMV 22,846.83 USD；④金额可由附件01×附件05复算。'])
w2=wbk.create_sheet('渠道月度对账')
hdr2=['月份','渠道','运营GMV(下单口径)','财务GMV(结算口径)','差异(USD)','差异%']
data2=[]
for m in MONTHS:
    for ch in CHANNELS:
        k=f'{m}|{ch}'; o=OPS_EXPORT[k]; f=FIN[k]
        data2.append([m,ch,round(o,2),round(f,2),round(o-f,2),round((o-f)/f*100,1) if f else ''])
data2.append(['Q3合计','',OPS_EXP_T,FIN_T,DELTA,f'{DELTA/FIN_T*100:.1f}%'])
style_sheet(w2,hdr2,data2,[10,15,20,20,12,10],'渠道×月对账明细（USD）')
w3=wbk.create_sheet('指标血缘图谱')
hdr3=['层级','节点','系统/表','处理规则','输出指标','下游消费方','断点标记']
data3=[
 ['L0源数据','订单行','订单中台 order_item','原样落库：行金额(原币含税)/VAT/净额/状态/退款','—','L1','—'],
 ['L1渠道日聚合','日渠道汇总','BI中间表 dws_channel_day','按日×渠道聚合行金额','渠道日GMV(原币)','L2','—'],
 ['L2a运维指标','GMV(下单口径)','BI看板','Σ非已取消行金额÷月末汇率；含待支付不扣退款','GMV','CEO周会看板/渠道运营日报','BP-02汇率时点、BP-03状态过滤、BP-05退款不抵'],
 ['L2b财务指标','GMV(结算口径)','财务GL gl_revenue','仅已支付已入账÷月均汇率剔VAT−退款抵扣','GMV/净收入/毛利贡献','月报/审计/融资材料','BP-01 VAT剥离、BP-04退款抵扣、BP-06 MX批次延迟'],
 ['L3消费','经营月报','财务Q3月报','按渠道×月透视','GMV','管理层','与BI同名不同值→17.6%差异'],
 ['L3消费','数据看板','BI V3.2','下单口径透视','GMV/订单数/客单价','运营团队','—'],
]
style_sheet(w3,hdr3,data3,[10,16,22,60,16,26,44],'指标血缘图谱（GMV链路）',
 notes=['断点编号：BP-01财务剔VAT节点、BP-02汇率模块(均值vs月末)、BP-03状态过滤、BP-04退款抵扣节点、BP-05退款不抵(运维侧缺失节点)、BP-06 MX结算批次延迟；另有数据质量断点DQ-01(BI导出含已取消订单)、DQ-02(MX同步重试重复)。'])
w4=wbk.create_sheet('缺陷与建议')
w4.append(['项目','内容'])
rows4=[
 ['DQ-01','BI导出含2笔已取消订单(Amazon DE BO-2025-00178/2025-08、Shopify US BO-2025-00407/2025-10)，ETL状态过滤失效','数据组-阿黎','P1','修复过滤条件并回补Q3数'],
 ['DQ-02','MercadoLibre MX BO-2025-00635(2025-10-15)同步重试重复计数','数据组-阿黎','P1','去重键(order_id)并回补'],
 ['口径差','GMV同名两义：建议统一为"净销售额(结算口径)"为管理层唯一口径，BI改显"下单GMV(参考)"','指标治理委员会','P0','口径手册v2.0统一'],
 ['汇率','统一折USD汇率基准=月均汇率(与财务一致)','财务-陈静','P1','BI汇率模块切换'],
 ['MX延迟','MX周结批次T+15+周批次导致10月下旬收入滞后；建议加"在途结算"估算列','财务-陈静','P2','月报加估算行'],
]
for r in rows4: w4.append(list(r))
for row in w4.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
for wc,col in zip([10,80,16,8,40],'ABCDE'): w4.column_dimensions[col].width=wc
w5=wbk.create_sheet('口径对照')
w5.append(['维度','运营看板(BI-2025.09)','财务GL(FIN-2025.10)'])
rows5=[
 ['指标名称','GMV','GMV(结算口径)'],
 ['订单范围','非已取消(含待支付)','仅已支付且已入账'],
 ['金额口径','含税行金额','不含税净额(剔VAT)',
 ],
 ['汇率','月末汇率','月均汇率'],
 ['退款','不抵减','当月确认退款抵扣'],
 ['MX订单','实时全量','周结批次，10-16起未入账'],
 ['Q3合计(USD)',OPS_EXP_T,FIN_T],
 ['差异','—',f'+{DELTA}({DELTA/FIN_T*100:.1f}%)'],
]
for r in rows5: w5.append(list(r))
for row in w5.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
for wc,col in zip([14,50,50],'ABC'): w5.column_dimensions[col].width=wc
wbk.save(DEL/'Q3经营指标血缘与对账报告.xlsx')

# ============ derived_t1.json ============
out={'ops_export_total':OPS_EXP_T,'fin_total':FIN_T,'delta':DELTA,'phantom_usd':PHANTOM_USD,
     'bridge':{k:round(v,2) for k,v in TOT.items()},'bridge_by_month':bridge_m,
     'phantoms':[(p,m,c,o['id'],round(o['gross']/fx_end(o['ccy'],m),2)) for p,m,c,o in PHANTOMS],
     'ops_cm':{k:round(v,2) for k,v in OPS_EXPORT.items()},'fin_cm':{k:round(v,2) for k,v in FIN.items()},
     'net_cm':{k:round(v,2) for k,v in net_cm.items()},'ref_cm':{k:round(v,2) for k,v in ref_cm.items()}}
json.dump(out,open(TMP/'derived_t1.json','w'),ensure_ascii=False,indent=1)
print('DONE task1')
