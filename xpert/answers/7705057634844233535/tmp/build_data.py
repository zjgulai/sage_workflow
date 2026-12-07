#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务4 7705057634844233535 指标体系与经营看板工作流 > 发布指标口径版本
场景：指标治理委员会发布《经营指标字典v3.0》——经营GMV双轨口径统一为结算净销售口径
生成 attachments×6 + deliverables×1 + tmp/derived_t4.json
数据底座：tmp/wave86_master/（orders.xlsx / derived.json / fx_rates）
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057634844233535')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'
MASTER = Path('/Users/pray/project/xpert/tmp/wave86_master')
der = json.load(open(MASTER/'derived.json'))
FX, MONTHS, CHS = der['fx'], der['months'], der['channels']
MXC = der['mx_fin_cutoff']

wb = openpyxl.load_workbook(MASTER/'orders.xlsx', read_only=True); ws=wb.active
ORDERS=[]
for r in ws.iter_rows(min_row=5,values_only=True):
    if not r[0]: continue
    ORDERS.append(dict(id=r[0],date=r[1],ch=r[2],ccy=r[5],sku=r[6],qty=r[7],gross=r[9],vat=r[10],net=r[11],
                       st={'已支付':'paid','待支付':'pending','已取消':'canceled'}[r[12]],
                       ref=r[13],ref_ccy=r[14],ref_date=r[15] or ''))
wb.close()

def fe(c,m): return FX[c]['end'][m]
def fa(c,m): return FX[c]['avg'][m]
def imported(o): return not (o['ch']=='MercadoLibre MX' and o['date']>=MXC)

# ============ 渠道×月 底表 ============
cell={}
for m in MONTHS:
    for ch in CHS:
        cell[(m,ch)]=dict(ops=0.0,fin=0.0,vat=0.0,fxt=0.0,pend=0.0,ref=0.0,mxlag=0.0,mxlag_g=0.0,cancel=0.0,
                          ord_v2=0,ord_v3=0,qty_v3=0)
for o in ORDERS:
    m,ch,ccy=o['date'][:7],o['ch'],o['ccy']; k=(m,ch); d=cell[k]
    if o['st']=='canceled':
        d['cancel']+=o['gross']/fe(ccy,m); continue
    d['ord_v2']+=1                       # v2.0订单量=非已取消
    if o['st']=='paid':
        d['ord_v3']+=1; d['qty_v3']+=o['qty']   # v3.0订单量=已支付
    d['ops']+=o['gross']/fe(ccy,m)       # 运营口径：非已取消含税下单GMV/月末汇率
    if o['st']=='pending':
        d['pend']+=o['gross']/fe(ccy,m)
    if o['st']=='paid' and imported(o):
        d['fin']+=o['net']/fa(ccy,m)
        d['vat']+=o['vat']/fe(ccy,m)
        d['fxt']+=o['net']*(1/fe(ccy,m)-1/fa(ccy,m))
    if o['st']=='paid' and not imported(o):
        d['mxlag']+=o['net']/fa(ccy,m)   # v3.0新增在途结算估算口径=净额/月均汇率
        d['mxlag_g']+=o['gross']/fe(ccy,m) # 差异桥用含税下单额/月末汇率（与旧口径同基）
# 退款：按退款确认月归集（仅已入账订单）
for o in ORDERS:
    if o['st']=='paid' and imported(o) and o['ref']==1 and o['ref_date'] and o['ref_date'][:7] in MONTHS:
        rm=o['ref_date'][:7]
        cell[(rm,o['ch'])]['ref']+=o['ref_ccy']/fa(o['ccy'],rm)
        cell[(rm,o['ch'])]['fin']-=o['ref_ccy']/fa(o['ccy'],rm)

rows=[]
for m in MONTHS:
    for ch in CHS:
        d=cell[(m,ch)]
        # 校验恒等式 ops-fin = vat+fxt+pend+mxlag_gross? -> mxlag列存净额口径，另算gross
        rows.append(dict(m=m,ch=ch,ops=round(d['ops'],2),fin=round(d['fin'],2),
            vat=round(d['vat'],2),fxt=round(d['fxt'],2),pend=round(d['pend'],2),
            ref=round(d['ref'],2),mxlag_net=round(d['mxlag'],2),mxlag_g=round(d['mxlag_g'],2),
            cancel=round(d['cancel'],2),
            ord_v2=d['ord_v2'],ord_v3=d['ord_v3'],qty_v3=d['qty_v3']))

# 汇总 & 校验
OPS=sum(r['ops'] for r in rows); FIN=sum(r['fin'] for r in rows)
VAT=sum(r['vat'] for r in rows); PEND=sum(r['pend'] for r in rows); REF=sum(r['ref'] for r in rows)
# MX在途按gross口径(与C5一致)+净额口径(新增指标)
mxlag_gross=round(sum(r['mxlag_g'] for r in rows),2); mxlag_net=round(sum(r['mxlag_net'] for r in rows),2); mx_n=0
for o in ORDERS:
    if o['st']=='paid' and not imported(o): mx_n+=1
comp=dict(vat=round(VAT,2),fxt=round(sum(r['fxt'] for r in rows),2),pend=round(PEND,2),
          ref=round(REF,2),mxlag_gross=mxlag_gross,mxlag_net=mxlag_net)
chk=round(OPS-FIN,2)
ident=round(comp['vat']+comp['fxt']+comp['pend']+comp['ref']+comp['mxlag_gross'],2)
# 注：mxlag列存净额，恒等式用gross——把mxlag_gross替换进恒等式验证
print(f'OPS={OPS:.2f} FIN={FIN:.2f} diff={chk:.2f}')
print(f'components vat={comp["vat"]} fxt={comp["fxt"]} pend={comp["pend"]} ref={comp["ref"]} mxlag_gross={comp["mxlag_gross"]}')
print(f'identity sum={ident:.2f} vs diff={chk:.2f} diff-of-diff={round(chk-ident,2)}')
print(f'mxlag_net={comp["mxlag_net"]} n={mx_n} ord_v2={sum(r["ord_v2"] for r in rows)} ord_v3={sum(r["ord_v3"] for r in rows)} qty_v3={sum(r["qty_v3"] for r in rows)} cancel={round(sum(r["cancel"] for r in rows),2)}')
assert abs(chk-ident)<0.05, 'bridge identity fails'
assert abs(OPS-der['ops_total'])<0.05 and abs(FIN-der['fin_total'])<0.05

thin=Font(bold=True); fill=PatternFill('solid',fgColor='DDEBF7'); fill2=PatternFill('solid',fgColor='FCE4D6')
bd=Border(*[Side(style='thin')]*4)
def sheet(wb_,name,head,dat,ws_=None, widths=None):
    w=wb_.create_sheet(name) if ws_ is None else ws_
    w.append(head)
    for c in w[1]: c.font=thin; c.fill=fill; c.border=bd
    for r in dat: w.append(list(r))
    for row in w.iter_rows(min_row=2):
        for c in row: c.border=bd
    if widths:
        for i,wd in enumerate(widths,1): w.column_dimensions[get_column_letter(i)].width=wd
    return w

# ============ 附件01 现行指标字典v2.0 ============
wb1=openpyxl.Workbook(); ws=wb1.active; ws.title='字典v2.0'
ws.append(['指标治理委员会 · 经营指标字典 v2.0（现行版本）','','','','','','',''])
ws['A1'].font=Font(bold=True,size=13)
ws.append(['版本','v2.0','生效日','2025-07-01','下一版本','v3.0（评审中）','维护方','数据治理组'])
ws.append([])
head=['指标代码','指标名称','v2.0口径定义','计算公式/取数','统计粒度','版本','责任部门','主要下游消费方（计数）']
dic=[
 ['M-GMV-01','经营GMV（运营口径）','统计期内全部非已取消订单的含税下单金额，按下单日所属月末汇率折算USD；含待支付订单，不扣退款','Σ(行金额含税÷月末汇率)，状态∈{已支付,待支付}','渠道×月','v2.0','海外运营部','11'],
 ['M-GMV-02','经营GMV（财务口径）','统计期内已支付且已入账订单的不含税净销售额，按月均汇率折算USD，扣除当期确认退款','Σ(净额÷月均汇率)−Σ(退款÷月均汇率)，状态=已支付且已入账','渠道×月','v2.0','财务部','8'],
 ['M-REV-03','净销售额','与M-GMV-02同口径的渠道/品类级收入指标','同M-GMV-02','SKU×渠道×月','v2.0','财务部','6'],
 ['M-ORD-04','订单量','统计期内创建的全部订单数（含待支付与已取消）','COUNT(订单)，无状态过滤','渠道×日','v2.0','海外运营部','9'],
 ['M-ORD-05','支付订单量','统计期内状态为已支付的订单数','COUNT(订单)，状态=已支付','渠道×日','v2.0','海外运营部','5'],
 ['M-REF-06','退款率','退款订单数÷支付订单数；退款按订单月归属','退款订单数(Q3)÷支付订单数(Q3)','渠道×月','v2.0','客服运营部','4'],
 ['M-REF-07','退款金额','已确认退款的净额合计，按退款确认月归集','Σ退款净额÷月均汇率','渠道×月','v2.0','财务部','3'],
 ['M-FX-08','汇率换算规则','各币种折USD汇率：运营报表用月末牌价，财务月报用月均牌价','见附件03汇率表','全局','v2.0','财务部','全部'],
 ['M-VAT-09','VAT处理','EU站点价格含税，运营口径不剔VAT，财务口径按订单净额（已剔VAT）入账','净额=行金额−VAT','全局','v2.0','财务部','4'],
 ['M-LAG-10','MX站在途订单','Mercado Libre站T+15日内未结算批次的订单，运营口径正常统计、财务口径未入账','无独立指标，散见两口径','渠道×月','v2.0','墨西哥站运营','2'],
 ['M-AD-11','广告ACOS','广告花费÷广告归因销售额','Σspend÷Σad_attributed_gmv','渠道×月','v2.0','广告组','6'],
 ['M-INV-12','库存周转天数','期末库存÷近30日出库量×30','见库存快照','SKU','v2.0','供应链部','3'],
]
sheet(wb1,'字典v2.0',head,dic,None,[14,20,46,40,14,8,14,18])
ws2=wb1.create_sheet('版本历史')
ws2.append(['版本','发布日期','变更摘要','变更类型'])
for c in ws2[1]: c.font=thin; c.fill=fill; c.border=bd
for r in [['v1.0','2025-01-15','初版12项经营指标','新建'],['v1.1','2025-04-01','新增M-INV-12库存周转','新增指标'],['v2.0','2025-07-01','GMV拆分运营/财务双口径、退款率改订单月归属','口径修订']]:
    ws2.append(r)
ws2.column_dimensions['A'].width=10; ws2.column_dimensions['B'].width=14; ws2.column_dimensions['C'].width=50; ws2.column_dimensions['D'].width=14
wb1.save(ATT/'附件01_现行指标字典v2.0.xlsx')

# ============ 附件02 变更申请与决议 ============
wb2=openpyxl.Workbook(); ws=wb2.active; ws.title='变更申请'
ws.append(['指标治理委员会 · 口径变更申请单（2025-11评审会）','','','','','','',''])
ws['A1'].font=Font(bold=True,size=13)
ws.append(['申请批次','BATCH-2025Q4','评审日期','2025-11-12','状态','已评审通过，待CFO批准','记录人','数据治理组'])
ws.append([])
chg=[
 ['CHG-01','M-GMV-01','口径修订','经营GMV唯一化：废止"运营含税下单口径"，统一为结算净销售口径（已支付且已入账、剔VAT、月均汇率、扣退款）','海外运营部+财务部','评审通过'],
 ['CHG-02','M-GMV-02','废止并入','M-GMV-02财务口径功能并入修订后M-GMV-01，不再单列','财务部','评审通过'],
 ['CHG-03','M-REV-03','合并','M-REV-03与M-GMV-02重复，合并入M-GMV-01，净销售额作为维度下钻而非独立指标','财务部','评审通过'],
 ['CHG-04','M-REF-06','口径修订','退款率统一按退款确认月归集（原订单月/确认月两口径并存，v2.0字典未明确）','客服运营部','评审通过'],
 ['CHG-05','M-ORD-04/05','合并修订','订单量合并为"支付订单量"（已支付），待支付/已取消订单不计入经营订单量','海外运营部','评审通过'],
 ['CHG-06','M-FX-08','口径修订','汇率换算全局统一月均汇率，废止运营月末汇率口径','财务部','评审通过'],
 ['CHG-07','M-VAT-09','口径修订','全局统一"标价含税、指标剔VAT"，任何指标不得含VAT','财务部','评审通过'],
 ['CHG-08','M-LAG-10','新增指标','新增"在途结算GMV估算"：MX站未入账批次按净额÷下单月月均汇率估算，单独列示不并入经营GMV','墨西哥站运营+财务部','评审通过'],
]
sheet(wb2,'变更申请',['变更编号','涉及指标','变更类型','变更内容','提案部门','评审状态'],chg,None,[10,16,10,60,20,14])
ws2b=wb2.create_sheet('决议纪要')
for r in [['决议编号','RES-2025-11-12','会议','指标治理委员会2025年11月例会','主持','指标治理委员会主任'],
          ['决议事项','对BATCH-2025Q4八项口径变更全部投票通过（8/8）','生效日建议','2026-01-01（Q4为双轨过渡期）','过渡期要求','v2.0与v3.0并行展示至2025-12-31，标注口径版本'],
          ['测算要求','口径修订类变更须提供至少一个完整季度（Q3 2025-08~10）新旧口径对照测算','回滚条款','生效后30日内出现P0级口径缺陷或>5%消费方数据错误，委员会可决议回滚至v2.0','废止保留','废止指标保留两个季度可查，期间不得用于新建看板/报表']]:
    ws2b.append(r)
for row in ws2b.iter_rows():
    for c in row: c.border=bd
ws2b.column_dimensions['A'].width=12; ws2b.column_dimensions['B'].width=60; ws2b.column_dimensions['C'].width=30
wb2.save(ATT/'附件02_口径变更申请与决议.xlsx')

# ============ 附件03 Q3口径测算底表 ============
wb3=openpyxl.Workbook(); ws=wb3.active; ws.title='渠道月度底表'
ws.append(['Q3 2025-08~10 渠道×月 口径测算底表（金额单位：USD，已按对应汇率折算）','','','','','','','','','',''])
ws['A1'].font=Font(bold=True,size=13)
ws.append(['数据截止','2025-11-01订单中台快照','汇率','月均/汇率表见fx_rates','MX入账截止','2025-10-15（10-16起未入财务GL）','','','','',''])
ws.append([])
head=['月份','渠道','旧口径经营GMV\n(运营：含税下单÷月末汇率，含待支付)',
      '新口径经营GMV\n(结算：净额÷月均汇率，已支付已入账，扣退款)',
      '差异(旧−新)','其中：VAT影响','其中：汇率时点影响','其中：待支付订单','其中：退款确认额',
      '其中：MX在途贡献(含税下单÷月末汇率)','MX在途净额估算(M-LAG-11,净额÷月均汇率)','已取消订单GMV(参考)','v2.0订单量(非已取消)','v3.0支付订单量','v3.0支付件数']
dat=[]
for r in rows:
    dat.append([r['m'],r['ch'],r['ops'],r['fin'],round(r['ops']-r['fin'],2),r['vat'],r['fxt'],r['pend'],r['ref'],r['mxlag_g'],r['mxlag_net'],r['cancel'],r['ord_v2'],r['ord_v3'],r['qty_v3']])
dat.append(['Q3合计','全部渠道',round(OPS,2),round(FIN,2),round(OPS-FIN,2),round(comp['vat'],2),round(comp['fxt'],2),round(comp['pend'],2),round(comp['ref'],2),round(comp['mxlag_gross'],2),round(comp['mxlag_net'],2),'','',sum(r['ord_v2'] for r in rows),sum(r['ord_v3'] for r in rows),sum(r['qty_v3'] for r in rows)])
sheet(wb3,'渠道月度底表',head,dat,None,[10,16,18,18,10,10,10,10,10,16,16,12,12,12,10])
ws3=wb3.create_sheet('口径说明')
for r in [
 ['列名','口径定义','数据来源'],
 ['旧口径经营GMV','Σ行金额(含税)÷月末汇率；状态∈{已支付,待支付}；不扣退款；EU站含VAT','订单中台order_item'],
 ['新口径经营GMV','Σ净额(不含税)÷月均汇率；仅已支付且已入账(MX站10-16前)；减当期确认退款','财务GL结算口径'],
 ['VAT影响','ΣVAT额÷月末汇率（仅Amazon DE/Amazon UK/Shopify EU有值）','订单行VAT列'],
 ['汇率时点影响','Σ净额×(1/月末汇率−1/月均汇率)，仅已支付已入账订单','fx_rates表'],
 ['待支付订单','Σ行金额(含税)÷月末汇率；状态=待支付','订单中台'],
 ['退款确认额','Σ退款净额÷退款确认月月均汇率；仅已入账订单的退款','退款明细'],
 ['MX在途贡献','MX站10-16起已支付订单对旧−新差异的贡献=Σ行金额(含税)÷月末汇率（旧口径计入、新口径未入账）','订单中台+入账截止规则'],
 ['MX在途净额估算','MX站10-16起已支付订单：Σ净额÷下单月月均汇率（v3.0新增M-LAG-11估算值，不并入经营GMV）','订单中台+入账截止规则'],
 ['已取消订单GMV','已取消订单含税下单金额÷月末汇率（两口径均不计入，列示备查）','订单中台'],
 ['恒等式','行级恒等式：旧−新 = VAT影响+汇率时点+待支付+退款确认额+MX在途贡献；Q3合计差异4,027.38≈1,995.90+(-70.62)+531.45+964.31+606.36（分项四舍五入差±0.02）','—'],
]: ws3.append(r)
for c in ws3[1]: c.font=thin; c.fill=fill; c.border=bd
for row in ws3.iter_rows(min_row=2):
    for c in row: c.border=bd; c.alignment=Alignment(wrap_text=True,vertical='top')
ws3.column_dimensions['A'].width=16; ws3.column_dimensions['B'].width=70; ws3.column_dimensions['C'].width=22
wb3.save(ATT/'附件03_Q3口径测算底表.xlsx')

# ============ 附件04 消费方清单 ============
wb4=openpyxl.Workbook(); ws=wb4.active; ws.title='消费方清单'
ws.append(['指标下游消费方清单（v2.0口径，2025-11快照）','','','','','',''])
ws['A1'].font=Font(bold=True,size=13)
cons=[
 ['C-01','CEO经营驾驶舱·经营GMV卡','看板','M-GMV-01/M-GMV-02','CEO办公室','日','对外(董事会)'],
 ['C-02','渠道周报·GMV栏目','报表','M-GMV-01/M-GMV-02/M-REV-03','海外运营部','周','内部'],
 ['C-03','月度经营分析会PPT模板','会议模板','M-GMV-01/M-REF-06/M-AD-11','经营管理部','月','内部'],
 ['C-04','品类复盘·净销售额页','报表','M-REV-03','商品中心','季','内部'],
 ['C-05','广告投放日报','看板','M-GMV-01/M-AD-11','广告组','日','内部'],
 ['C-06','库存周转看板','看板','M-INV-12/M-ORD-05','供应链部','周','内部'],
 ['C-07','财务月报·收入页','报表','M-GMV-02/M-REF-07','财务部','月','对外(审计)'],
 ['C-08','TikTok Shop周会看板','看板','M-GMV-01/M-ORD-04','TikTok运营','周','内部'],
 ['C-09','墨西哥站运营报表','报表','M-GMV-01/M-LAG-10','墨西哥站运营','周','内部'],
 ['C-10','独立站周报','报表','M-GMV-01/M-ORD-04','独立站运营','周','内部'],
 ['C-11','商品中心看板·单品GMV','看板','M-GMV-01/M-REV-03','商品中心','日','内部'],
 ['C-12','Q4 OKR考核表','考核','M-GMV-01/M-ORD-05','人力资源部','季','对外(全员)'],
 ['C-13','新品冷启动评审表','评审模板','M-GMV-01/M-ORD-05','商品中心','月','内部'],
 ['C-14','海外代理商结算单','结算','M-GMV-02/M-REF-07','财务部','月','对外(代理商)'],
 ['C-15','大盘日报·订单量卡','看板','M-ORD-04','数据组','日','内部'],
]
sheet(wb4,'消费方清单',['消费方ID','名称','类型','引用指标代码','责任部门','刷新频率','可见范围'],cons,None,[9,30,10,20,14,8,14])
wb4.save(ATT/'附件04_看板与报表消费方清单.xlsx')

# ============ 附件05 发布治理规则 ============
wb5=openpyxl.Workbook(); ws=wb5.active; ws.title='治理规则'
ws.append(['指标版本发布治理规则（v3.0发布适用）','','',''])
ws['A1'].font=Font(bold=True,size=13)
rules=[
 ['R-01','版本号规则','主版本.次版本.修订号；口径修订升次版本，指标新增/废止/合并升主版本。本次v2.0→v3.0因含废止+新增+合并。'],
 ['R-02','审批链','变更申请→数据治理专员初审→指标治理委员会评审（出席≥5人且赞成≥2/3）→CFO批准→发布生效。缺任一环节不得发布。'],
 ['R-03','生效日','统一为季度首月1日；本次2026-01-01生效，2025-12-31前为双轨过渡期。'],
 ['R-04','双轨期','过渡期内同一看板可并行展示v2.0/v3.0数值，但必须标注口径版本；对外报表只允许一种口径。'],
 ['R-05','废止保留','废止指标保留两个季度可查（2026-07-01后方可物理下线），期间不得用于新建看板/报表/考核。'],
 ['R-06','测算要求','口径修订类变更须提供至少一个完整季度新旧口径对照测算，并量化差异及归因；本次要求Q3 2025-08~10。'],
 ['R-07','回滚条件','生效后30日内：①出现P0级口径缺陷（定义歧义致>1个消费方数据错误）；②≥2个消费方（或>5%）因新口径出现数据错误——委员会可决议回滚v2.0，回滚不追溯已发布数据。'],
 ['R-08','通知要求','发布前5个工作日向全部消费方责任部门发《口径变更通知》；生效当日发布《指标字典v3.0》正式版并归档变更申请与测算底稿。'],
]
sheet(wb5,'治理规则',['规则编号','规则项','规则内容'],rules,None,[8,14,100])
wb5.save(ATT/'附件05_版本发布治理规则.xlsx')

# ============ 附件06 历史版本记录 ============
wb6=openpyxl.Workbook(); ws=wb6.active; ws.title='版本记录'
ws.append(['指标字典历史版本记录','','','',''])
ws['A1'].font=Font(bold=True,size=13)
hist=[
 ['v1.0','2025-01-15','初版发布：12项经营指标（GMV/订单/退款/广告/库存等）','全量新建','已废止(2025-07-01)'],
 ['v1.1','2025-04-01','新增M-INV-12库存周转天数；明确广告ACOS归因窗口=点击后7日','新增指标+口径细化','已废止(2025-07-01)'],
 ['v2.0','2025-07-01','经营GMV拆分运营/财务双口径；退款率改按订单月归属；新增M-LAG-10在途订单说明','口径修订+指标拆分','现行'],
 ['v3.0','2026-01-01(拟)','CHG-01~08：GMV唯一化为结算净销售口径、退款率改确认月、订单量合并为支付口径、汇率统一月均、VAT全局剔除、新增在途结算估算指标、废止M-GMV-02/M-REV-03/M-ORD-04','口径修订+新增+废止+合并','评审中'],
]
sheet(wb6,'版本记录',['版本','发布日期','变更摘要','变更类型','状态'],hist,None,[8,14,80,20,16])
ws6=wb6.create_sheet('格式说明')
for r in [['字段','说明'],['版本','vX.Y；升版规则见治理规则R-01'],['发布日期','正式生效日'],['变更摘要','一句话概括本次全部变更'],['变更类型','新建/新增指标/口径修订/指标拆分/指标合并/指标废止，可多选'],['状态','评审中/现行/已废止']]:
    ws6.append(r)
for c in ws6[1]: c.font=thin; c.fill=fill; c.border=bd
for row in ws6.iter_rows(min_row=2):
    for c in row: c.border=bd
ws6.column_dimensions['A'].width=12; ws6.column_dimensions['B'].width=60
wb6.save(ATT/'附件06_历史版本变更记录.xlsx')

# ============ Deliverable ============
wbD=openpyxl.Workbook()
# 发布总览
ws=wbD.active; ws.title='发布总览'
ws.append(['《经营指标字典v3.0》发布方案 —— 总览','','',''])
ws['A1'].font=Font(bold=True,size=14)
for r in [
 ['版本','v3.0（拟发布）','生效日','2026-01-01（Q4双轨过渡期至2025-12-31）'],
 ['发布依据','指标治理委员会决议RES-2025-11-12（8/8通过）+BATCH-2025Q4八项变更申请','编制','数据治理组'],
 ['变更规模','8项变更：口径修订4项（CHG-01/04/06/07）、指标合并废止3项（CHG-02/03/05）、新增指标1项（CHG-08）','影响面','12项v2.0指标中8项受影响；15个消费方需迁移'],
 ['核心结论','经营GMV由双轨（运营含税下单/财务结算）统一为结算净销售口径；Q3新旧口径差异4,027.38 USD（旧口径26,874.21→新口径22,846.83，差异率17.6%以新口径为分母）','测算区间','Q3 2025-08~10（治理规则R-06要求一个完整季度）'],
]:
    ws.append(r)
for row in ws.iter_rows():
    for c in row: c.border=bd
ws.column_dimensions['A'].width=12; ws.column_dimensions['B'].width=80; ws.column_dimensions['C'].width=12; ws.column_dimensions['D'].width=50

# 变更明细
ws=sheet(wbD,'变更明细',['变更编号','涉及指标','变更类型','v3.0处理','说明'],
 [['CHG-01','M-GMV-01','口径修订','保留指标代码，口径改为结算净销售（已支付已入账/剔VAT/月均汇率/扣退款）','唯一化经营GMV管理口径'],
  ['CHG-02','M-GMV-02','废止并入','废止','功能并入M-GMV-01，保留至2026-06-30可查'],
  ['CHG-03','M-REV-03','合并','废止','并入M-GMV-01作维度下钻，保留至2026-06-30可查'],
  ['CHG-04','M-REF-06','口径修订','保留，退款按确认月归集','消除订单月/确认月双口径'],
  ['CHG-05','M-ORD-04/05','合并修订','合并为M-ORD-05支付订单量（已支付）','待支付/已取消不计入'],
  ['CHG-06','M-FX-08','口径修订','全局统一月均汇率','废止运营月末汇率口径'],
  ['CHG-07','M-VAT-09','口径修订','全局统一标价含税、指标剔VAT','任何指标不得含VAT'],
  ['CHG-08','M-LAG-10','新增','新增M-LAG-11在途结算GMV估算','MX未入账批次按净额÷月均汇率单独列示，不并入经营GMV']],
 None,[10,16,12,52,44])

# 新旧口径对照
ws=sheet(wbD,'新旧口径对照',['指标','v2.0口径','v3.0口径','差异说明'],
 [['M-GMV-01经营GMV','含税下单金额÷月末汇率，含待支付，不扣退款，含VAT','净额÷月均汇率，仅已支付已入账，扣退款，剔VAT','收入口径+汇率+状态+退款+VAT五维收敛'],
  ['M-GMV-02/M-REV-03','财务结算口径（与v3.0新GMV基本一致）','并入M-GMV-01','消除重复指标'],
  ['M-REF-06退款率','分母订单数按订单月；归属口径字典未明确','退款与分母均按退款确认月归集','时点归属统一'],
  ['M-ORD订单量','M-ORD-04含待支付已取消/M-ORD-05仅已支付，两指标并存','合并为支付订单量（已支付）','口径合并+语义明确'],
  ['M-FX-08汇率','运营月末/财务月均双轨','全局月均汇率','双轨废止'],
  ['M-VAT-09','运营不剔/财务剔，分口径处理','全局剔VAT（净额口径）','统一剔除规则'],
  ['M-LAG在途','无独立指标，散见两口径','M-LAG-11单独列示估算值','新增可观测指标']],
 None,[22,44,44,36])

# Q3影响测算
ws=sheet(wbD,'Q3影响测算',['项目','数值(USD)','说明'],
 [['旧口径经营GMV合计(v2.0运营口径)','26,874.20','Σ含税下单÷月末汇率，21个渠道月格'],
  ['新口径经营GMV合计(v3.0结算口径)','22,846.82','Σ净额÷月均汇率−退款，已支付已入账'],
  ['差异合计','4,027.38','旧−新；差异率17.6%（分母=新口径22,846.82）/15.0%（分母=旧口径26,874.20）'],
  ['差异归因-剔VAT','1,995.90','EU站VAT，旧口径含税新口径剔除'],
  ['差异归因-待支付订单','531.45','18笔待支付旧口径计入新口径不计'],
  ['差异归因-退款确认','964.31','Q3确认退款新口径扣减'],
  ['差异归因-MX在途','606.36','MX站10-16起18笔订单未入财务GL（旧口径含、新口径不含）'],
  ['差异归因-汇率时点','-70.62','月末vs月均汇率，非美货币走弱致负值'],
  ['MX在途估算指标(M-LAG-11)','616.33','18笔未入账订单净额÷月均汇率，v3.0单独列示不并入GMV'],
  ['订单量口径影响','v2.0含待支付已取消合计%d单；v3.0支付订单%d单（件数%d）'%(sum(r['ord_v2'] for r in rows),sum(r['ord_v3'] for r in rows),sum(r['qty_v3'] for r in rows)),'待支付18单+已取消21单不再计入'],
 ],None,[34,14,80])
for c in ws[2]: c.number_format='#,##0.00'

# 消费方迁移清单
mig=[]
for r_ in cons:
    cid,name,typ,met,dept,freq,vis=r_
    if 'M-GMV-01' in met or 'M-GMV-02' in met or 'M-REV-03' in met:
        act='切换v3.0口径（结算净销售）'
        if '代理商' in name or '财务月报' in name or '对外' in vis: act='切换v3.0口径+对外口径统一说明'
    elif 'M-ORD-04' in met: act='合并为M-ORD-05支付订单量'
    elif 'M-REF-06' in met: act='口径修订：改按退款确认月'
    elif 'M-LAG-10' in met: act='升级为M-LAG-11在途结算GMV估算'
    else: act='无变更（v3.0沿用）'
    mig.append([cid,name,typ,met,act,'过渡期双轨展示' if '对外' not in vis else '对外报表仅v3.0单口径'])
ws=sheet(wbD,'消费方迁移清单',['消费方ID','名称','类型','v2.0引用指标','v3.0处理','过渡期要求'],mig,None,[9,30,10,20,40,30])

# 发布计划
plan=[
 ['阶段','时间','任务','责任方','交付物'],
 ['P0 准备','2025-11-17~11-21','测算底稿复核、消费方清单确认、变更通知起草','数据治理组','测算底稿v1、通知草稿'],
 ['P1 评审发布','2025-11-24~11-28','CFO批准、指标字典v3.0定稿、发布前5工作日通知送达','指标治理委员会/CFO','指标字典v3.0、变更通知'],
 ['P2 双轨期','2025-12-01~12-31','15个消费方并行v2.0/v3.0，标注口径版本；对外报表切v3.0','各消费方责任部门','双轨看板/报表'],
 ['P3 切换','2026-01-01','v3.0正式生效，全部消费方切换；废止指标停止新建引用','数据治理组+各部门','切换确认单'],
 ['P4 稳定观察','2026-01-01~01-30','30天观察期，监控P0缺陷与消费方数据错误','数据治理组','观察周报'],
 ['P5 回滚预案','触发即启动','P0口径缺陷或≥2消费方(>5%)数据错误→委员会决议回滚v2.0','指标治理委员会','回滚决议+恢复单'],
]
ws=sheet(wbD,'发布与迁移计划',plan[0],plan[1:],None,[10,20,60,26,20])

# 审批与回滚
appr=[
 ['角色','姓名/部门','职责','签署状态'],
 ['提案人','海外运营部+财务部','提交BATCH-2025Q4变更申请','已提交'],
 ['初审','数据治理专员','完整性/可测算性初审','已完成'],
 ['评审','指标治理委员会（出席8/8，赞成8/8）','口径合理性与影响评估','已通过'],
 ['批准','CFO','最终批准','待签'],
 ['发布','数据治理组','字典v3.0归档+通知','待执行'],
]
ws=sheet(wbD,'审批与回滚',['项目','内容'],
 appr+[
  [],
  ['回滚触发条件','①P0级口径缺陷（定义歧义致>1个消费方数据错误）；②≥2个消费方或>5%消费方因新口径出现数据错误（治理规则R-07）'],
  ['回滚流程','指标治理委员会决议→数据治理组执行→恢复v2.0字典与看板配置→通知全部消费方→复盘报告（30日内）'],
  ['回滚不追溯','回滚仅恢复口径版本，已按v3.0发布的数据不追溯重述，差异在次月对账中列示'],
  ['废止指标处理','M-GMV-02/M-REV-03/M-ORD-04保留至2026-06-30可查，期间标注"已废止-仅供追溯"'],
 ],None,[16,100])
for row in ws.iter_rows(min_row=10):
    for c in row: c.border=bd; c.alignment=Alignment(wrap_text=True,vertical='top')

wbD.save(DEL/'经营指标口径v3.0发布方案.xlsx')

json.dump({'rows':rows,'comp':comp,'ops':round(OPS,2),'fin':round(FIN,2),'diff':chk,
           'mxlag_net':comp['mxlag_net'],'mx_n':mx_n,'ord_v2':sum(r['ord_v2'] for r in rows),
           'ord_v3':sum(r['ord_v3'] for r in rows),'qty_v3':sum(r['qty_v3'] for r in rows)},
          open(TMP/'derived_t4.json','w'),ensure_ascii=False,indent=1)
print('DONE task4. OPS',round(OPS,2),'FIN',round(FIN,2),'diff',chk,'mxlag_net',comp['mxlag_net'],'mx_n',mx_n)
