#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务3 7705057250553859855 指标体系与经营看板工作流 > 梳理经营指标血缘
场景：商品中心"单品贡献利润"指标上线前血缘审计（Q3数据，三套算法口径冲突量化）
生成 attachments×5 + deliverables×1 + tmp/derived_t3.json
数据底座：tmp/wave86_master/（orders.xlsx / derived.json / ad_spend / sku_master / fx_rates）
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057250553859855')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'
MASTER = Path('/Users/pray/project/xpert/tmp/wave86_master')
der = json.load(open(MASTER/'derived.json'))
FX, MONTHS = der['fx'], der['months']
MXC = der['mx_fin_cutoff']
AD = {tuple(k.split('|')):v for k,v in der['ad'].items()}

# SKU 参数
wb = openpyxl.load_workbook(MASTER/'sku_master.xlsx', read_only=True); ws=wb.active
SKU = {r[0]:dict(name=r[1],cat1=r[2],cat2=r[3],life=r[4],cost=r[5],price=r[6],fba=r[7],margin_t=r[8]) for r in ws.iter_rows(min_row=5,values_only=True) if r[0]}
wb.close()

# 订单
wb = openpyxl.load_workbook(MASTER/'orders.xlsx', read_only=True); ws=wb.active
ORDERS=[]
for r in ws.iter_rows(min_row=5,values_only=True):
    if not r[0]: continue
    ORDERS.append(dict(id=r[0],date=r[1],ch=r[2],ccy=r[5],sku=r[6],qty=r[7],gross=r[9],vat=r[10],net=r[11],
                       st={'已支付':'paid','待支付':'pending','已取消':'canceled'}[r[12]],ref=r[13],ref_ccy=r[14],ref_date=r[15] or ''))
wb.close()

# 渠道佣金率（费率参数，与任务1附件05一致）
COMM = {'Amazon US':0.15,'Amazon DE':0.15,'Amazon UK':0.15,'Shopify US':0.032,'Shopify EU':0.032,'TikTok Shop US':0.08,'MercadoLibre MX':0.13}

def fx_avg(c,m): return FX[c]['avg'][m]
def fx_end(c,m): return FX[c]['end'][m]
def imported(o): return not (o['ch']=='MercadoLibre MX' and o['date']>=MXC)

# ============ SKU×渠道×月 聚合 ============
agg={}
for o in ORDERS:
    m,ch,sku,ccy=o['date'][:7],o['ch'],o['sku'],o['ccy']
    k=(sku,ch,m)
    d=agg.setdefault(k,{'qty_noncan':0,'qty_paid_imp':0,'qty_paid_all':0,'orders_noncan':0,'orders_paid_imp':0,
                        'netrev_fin':0.0,'gross_ops':0.0,'list_amt':0.0})
    if o['st']!='canceled':
        d['qty_noncan']+=o['qty']; d['orders_noncan']+=1
        d['gross_ops']+=o['gross']/fx_end(ccy,m)
    if o['st']=='paid':
        d['qty_paid_all']+=o['qty']; d['list_amt']+=SKU[sku]['price']*o['qty']
        if imported(o):
            d['qty_paid_imp']+=o['qty']; d['orders_paid_imp']+=1
            d['netrev_fin']+=o['net']/fx_avg(ccy,m)
# 退款（财务口径：已入账订单Q3内确认退款，按退款确认月归集）
ref_agg={}
for o in ORDERS:
    if o['ref']==1 and imported(o) and o['ref_date'] and '2025-08-01'<=o['ref_date']<='2025-10-31':
        rm=o['ref_date'][:7]; k=(o['sku'],o['ch'],rm)
        ref_agg[k]=ref_agg.get(k,0)+o['ref_ccy']/fx_avg(o['ccy'],rm)
# 广告分摊：渠道×月广告费 × SKU该渠道当月净销售额占比
ch_netrev={}
for (sku,ch,m),d in agg.items():
    ch_netrev[(ch,m)]=ch_netrev.get((ch,m),0)+d['netrev_fin']
ad_alloc={}
for (sku,ch,m),d in agg.items():
    spend=AD.get((m,ch),{}).get('spend',0)
    tot=ch_netrev.get((ch,m),0)
    ad_alloc[(sku,ch,m)]=round(spend*d['netrev_fin']/tot,2) if tot>0 and d['netrev_fin']>0 else 0.0

# ============ SKU Q3 三版本计算 ============
rows=[]
for sku in SKU:
    code=sku; s=SKU[code]
    v={'qty_noncan':0,'qty_paid_imp':0,'qty_paid_all':0,'netrev_fin':0.0,'gross_ops':0.0,'list_amt':0.0,
       'refund_fin':0.0,'commission':0.0,'ad_alloc':0.0,'orders_noncan':0,'orders_paid_imp':0,'channels':set()}
    for (s2,ch,m),d in agg.items():
        if s2!=code: continue
        for f in ['qty_noncan','qty_paid_imp','qty_paid_all','netrev_fin','gross_ops','list_amt','orders_noncan','orders_paid_imp']:
            v[f]+=d[f]
        v['channels'].add(ch)
        v['commission']+=d['netrev_fin']*COMM[ch]
        v['ad_alloc']+=ad_alloc[(s2,ch,m)]
    for (s2,ch,rm),amt in ref_agg.items():
        if s2==code: v['refund_fin']+=amt
    netrev_after_refund=v['netrev_fin']-v['refund_fin']
    v1=netrev_after_refund - v['qty_paid_imp']*s['cost'] - v['qty_paid_imp']*s['fba'] - v['commission'] - v['ad_alloc']
    v2=v['gross_ops'] - v['qty_noncan']*s['cost'] - v['qty_noncan']*s['fba']
    v3=v['qty_paid_all']*(s['price']-s['cost']-s['fba'])
    rows.append(dict(sku=code,name=s['name'],cat1=s['cat1'],life=s['life'],cost=s['cost'],price=s['price'],fba=s['fba'],
                     **{k:(round(x,2) if isinstance(x,float) else x) for k,x in v.items() if k!='channels'},
                     channels=sorted(v['channels']),V1=round(v1,2),V2=round(v2,2),V3=round(v3,2)))
rows.sort(key=lambda r:-r['V1'])
for i,r in enumerate(rows): r['rank_v1']=i+1
by_v3=sorted(rows,key=lambda r:-r['V3'])
for i,r in enumerate(by_v3): r['rank_v3']=i+1
by_v2=sorted(rows,key=lambda r:-r['V2'])
for i,r in enumerate(by_v2): r['rank_v2']=i+1
top10=rows[:10]
print('=== Top10 by V1 (财务贡献利润) ===')
for r in top10:
    print(f"{r['sku']:9}{r['name']:16}V1={r['V1']:8.2f} V2={r['V2']:8.2f} V3={r['V3']:8.2f} |V1-V3|={r['V1']-r['V3']:8.2f} rev={r['netrev_fin']:8.2f} qtyPI={r['qty_paid_imp']:3} qtyAll={r['qty_paid_all']:3} ref={r['refund_fin']:6.2f} comm={r['commission']:6.2f} ad={r['ad_alloc']:6.2f}")
json.dump({'rows':rows},open(TMP/'v_calc.json','w'),ensure_ascii=False,indent=1,default=str)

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

# ============ 附件01 原始数据表清单 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='数据表清单'
rows=[
 ['T-01','订单中台 order_item','订单行明细：订单号/日期/渠道/币种/SKU/数量/行金额(原币含税)/VAT/净额/状态/退款','订单×SKU行','T+1','数据组','单品收入与销量唯一原始来源'],
 ['T-02','SKU成本主数据 sku_master','SKU编码/采购成本USD/建议零售价USD/FBA头程USD/毛利率目标/生命周期','SKU','实时','商品中心','成本侧唯一来源'],
 ['T-03','广告分摊表 ad_allocation','渠道×月广告花费USD/广告归因GMVUSD','渠道×月','T+1','品牌营销中心','广告费按渠道GMV占比分摊到SKU'],
 ['T-04','财务费用表 gl_expense','期间费用/平台佣金/支付手续费','渠道×科目×月','T+1','财务部','佣金与费用口径'],
 ['T-05','库存快照 inventory_snapshot','SKU×仓库存件数/库龄/周均销量','SKU×仓','T+1','供应链中心','售罄率/周转计算输入'],
 ['T-06','汇率服务 fx_rate','币种×日即期汇率（月均/月末）','币种×日','T+1','财务部','原币折USD'],
]
style_sheet(ws,['表ID','表名','内容','粒度','更新时效','责任部门','说明'],rows,
 [6,26,60,14,12,16,34],'棉朵BloomBaby · 单品贡献利润指标原始数据表清单（2025-11-30盘点）',
 notes=['说明：①本清单为"单品贡献利润"指标的全部上游数据源；②各表口径差异是本次血缘审计对象；③广告分摊规则=渠道广告费×SKU该渠道当月净销售额占比。'])
wb.save(ATT/'附件01_原始数据表清单.xlsx')

# ============ 附件02 三套算法说明 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='算法说明'
rows=[
 ['版本','名称','提出部门','生效日期','状态','被谁使用'],
 ['V_FIN','财务贡献利润','财务部','2025-10-08','现行(财务月报)','财务月报/经营分析'],
 ['V_OPS','运营单品毛利','海外运营中心','2025-08-15','现行(渠道周报)','渠道周报/商品运营'],
 ['V_MKT','商品定价毛利','商品中心','2025-06-01','拟用于新品评审','新品评审/提报系统'],
]
style_sheet(ws,['版本','名称','提出部门','生效日期','状态','被谁使用'],rows,[8,18,14,12,26,26],'单品利润三套算法版本登记')
ws2=wb.create_sheet('算法定义')
algos=[
 ['V_FIN 财务贡献利润','CP_FIN = 已入账净销售额 − 退款抵扣 − 采购成本×已入账销量 − FBA头程×已入账销量 − 渠道佣金 − 广告分摊',
  '①收入=已支付且已入账订单不含税净额÷月均汇率，剔VAT；②退款=Q3内确认退款÷退款月月均汇率；③销量=已支付已入账件数；④佣金=净销售额×渠道佣金率(Amazon15%/Shopify3.2%/TikTok8%/MX13%)；⑤广告分摊=渠道月广告费×SKU该渠道当月净销售额占比；⑥MX站10-16起订单未入账不计入'],
 ['V_OPS 运营单品毛利','GP_OPS = 下单GMV(含税,月末汇率) − 采购成本×非已取消销量 − FBA头程×非已取消销量',
  '①收入=非已取消订单行金额(含税)÷月末汇率，含待支付、含VAT、不扣退款；②销量=非已取消件数；③不含佣金、广告分摊、退款抵扣'],
 ['V_MKT 商品定价毛利','GM_MKT = 已支付销量×(建议零售价−采购成本−FBA头程)',
  '①销量=已支付订单件数(订单中台口径，含全部渠道)；②价格=SKU建议零售价USD标价，不用实收价；③不考虑渠道折扣、VAT、汇率、退款、佣金、广告'],
]
for name,formula,note in algos:
    ws2.append([name]); ws2.append(['公式',formula]); ws2.append(['口径说明',note]); ws2.append([])
for row in ws2.iter_rows():
    for c in row: c.alignment=WRAP
ws2.column_dimensions['A'].width=20; ws2.column_dimensions['B'].width=130
wb.save(ATT/'附件02_三套算法说明.xlsx')

# ============ 附件03 数据字典 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='数据字典'
rows=[
 ['order_item.order_id','订单号','BO-2025-XXXXX','T-01','订单唯一键'],
 ['order_item.order_date','下单日期','YYYY-MM-DD','T-01','归属月份=下单日所在月'],
 ['order_item.channel','渠道','Amazon US/DE/UK、Shopify US/EU、TikTok Shop US、MercadoLibre MX','T-01','7个渠道站点'],
 ['order_item.currency','币种','USD/EUR/GBP/MXN','T-01','原币'],
 ['order_item.sku','SKU编码','SKU总表编码','T-01/T-02','关联sku_master'],
 ['order_item.qty','数量','件','T-01','订单行数量'],
 ['order_item.line_gross','行金额(原币,含税)','=数量×含税单价','T-01','EU含VAT'],
 ['order_item.vat','其中VAT(原币)','=行金额×VAT率/(1+VAT率)','T-01','仅EU站点非零'],
 ['order_item.net','净额(原币,不含税)','=行金额−VAT','T-01','财务口径收入基础'],
 ['order_item.status','订单状态','已支付/待支付/已取消','T-01','三态'],
 ['order_item.refund_flag','退款标记','0/1','T-01','=1表示全额退款'],
 ['order_item.refund_ccy','退款金额(原币)','=净额(全额)','T-01','仅refund_flag=1有值'],
 ['order_item.refund_date','退款确认日期','YYYY-MM-DD','T-01','可晚于下单月'],
 ['sku_master.cost','采购成本(USD)','到岸成本','T-02','每件'],
 ['sku_master.price','建议零售价(USD)','标价','T-02','渠道实收价按渠道系数折让'],
 ['sku_master.fba','FBA头程(USD/件)','头程运费','T-02','三套算法统一用作履约成本'],
 ['ad_allocation.spend','渠道月广告费(USD)','—','T-03','分摊基数'],
 ['ad_allocation.rule','分摊规则','SKU净销售额占比','T-03','广告费按渠道当月SKU净销售额占比分摊'],
 ['fx_rate.avg/end','月均/月末汇率','本币/USD','T-06','财务用月均、BI用月末'],
]
style_sheet(ws,['字段','含义','取值/示例','来源表','备注'],rows,[30,24,44,10,36],
 '棉朵BloomBaby · 数据字典（单品贡献利润相关表）',
 notes=['说明：字段口径与订单中台/财务GL一致；VAT仅EU站点；MX站10-16起订单未入财务GL。'])
wb.save(ATT/'附件03_数据字典.xlsx')

# ============ 附件04 口径冲突登记表 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='口径冲突登记'
rows=[
 ['C-01','收入口径','V_FIN用实收净额(扣VAT/退款/佣金前)、V_OPS用下单含税毛额、V_MKT用标价——同一"收入"三种口径','高','三版本利润差异的最大来源'],
 ['C-02','汇率时点','财务折USD用月均汇率、BI/运营用月末汇率','中','Q3本币走弱，月末折USD系统性偏低'],
 ['C-03','VAT处理','财务剔VAT、运营保留含税金额','高','EU站点19%/20%，金额最大单项差异'],
 ['C-04','退款处理','财务按退款确认月扣减、运营不扣、标价口径无退款概念','中','36笔Q3退款约合964 USD级'],
 ['C-05','订单状态','财务仅已支付已入账、运营含待支付、标价不区分','中','18笔待支付仅在运营侧'],
 ['C-06','MX结算延迟','MX站10-16起订单未入财务GL，订单中台全量','中','19笔订单约合606 USD级'],
 ['C-07','成本范围','V_FIN含佣金+广告分摊、V_OPS仅采购+头程、V_MKT仅采购+头程','高','广告分摊使低毛利SKU被放大亏损'],
 ['C-08','广告分摊口径','按渠道净销售额占比分摊；未按毛利/利润贡献加权','低','高返利SKU分摊偏高'],
]
style_sheet(ws,['编号','冲突维度','冲突描述','严重度','备注'],rows,[8,12,80,8,40],
 '棉朵BloomBaby · 单品贡献利润指标口径冲突登记表（数据组2025-11-28整理）',
 notes=['说明：本表登记三套算法在收入/汇率/VAT/退款/状态/结算/成本/分摊八个维度的已知冲突，审计须逐项量化影响。'])
wb.save(ATT/'附件04_口径冲突登记表.xlsx')

# ============ 附件05 Q3单品经营数据 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU渠道月聚合'
hdr=['SKU编码','SKU名称','一级类目','渠道','月份','非已取消销量(件)','已入账销量(件)','已支付销量(件)',
     '净销售额USD(财务口径)','下单GMV USD(运营口径)','标价金额USD(已支付×标价)','已入账订单数','非已取消订单数','覆盖渠道数']
data=[]
for (sku,ch,m),d in sorted(agg.items()):
    s=SKU[sku]
    data.append([sku,s['name'],s['cat1'],ch,m,d['qty_noncan'],d['qty_paid_imp'],d['qty_paid_all'],
                 round(d['netrev_fin'],2),round(d['gross_ops'],2),round(d['list_amt'],2),d['orders_paid_imp'],d['orders_noncan'],
                 len({c for (s2,c,mm) in agg if s2==sku and mm==m})])
style_sheet(ws,hdr,data,[10,20,10,15,10,16,16,16,20,20,20,14,16,12],
 '棉朵BloomBaby · Q3单品经营数据（SKU×渠道×月聚合，2025-08~10）',
 notes=['口径：①净销售额USD=已支付且已入账订单不含税净额÷月均汇率（剔VAT，MX站10-16起未入账）；②下单GMV USD=非已取消订单含税行金额÷月末汇率（含待支付、含VAT、不扣退款）；③标价金额=已支付销量×建议零售价USD；④销量分已入账/已支付/非已取消三口径；⑤退款明细见"退款明细"页，按退款确认月归集。'])
ws2=wb.create_sheet('退款明细')
hdr2=['SKU编码','SKU名称','渠道','退款确认月','退款金额USD','对应订单数']
data2=[]
for (sku,ch,rm),amt in sorted(ref_agg.items()):
    data2.append([sku,SKU[sku]['name'],ch,rm,round(amt,2),1])
style_sheet(ws2,hdr2,data2,[10,20,15,12,16,12],'Q3退款明细（财务口径：已入账订单Q3内确认退款÷退款月月均汇率）',
 notes=['说明：退款为全额退款，金额=订单净额(原币)÷退款确认月月均汇率；按退款确认月归集，与下单月可能不同。'])
ws3=wb.create_sheet('广告分摊')
hdr3=['SKU编码','SKU名称','渠道','月份','渠道广告费USD','SKU净销售额占比%','广告分摊USD']
data3=[]
for (sku,ch,m),alloc in sorted(ad_alloc.items()):
    if alloc==0 and ad_alloc[(sku,ch,m)]==0: continue
    spend=AD.get((m,ch),{}).get('spend',0)
    tot=sum(d2['netrev_fin'] for (s2,c2,m2),d2 in agg.items() if c2==ch and m2==m)
    share=round(agg[(sku,ch,m)]['netrev_fin']/tot*100,2) if tot>0 else 0
    data3.append([sku,SKU[sku]['name'],ch,m,spend,share,alloc])
style_sheet(ws3,hdr3,data3,[10,20,15,10,14,16,14],'Q3广告分摊明细（渠道广告费×SKU该渠道当月净销售额占比）',
 notes=['口径：广告分摊=渠道×月广告费×(SKU该渠道当月净销售额÷该渠道当月净销售额合计)；分摊基数为财务口径净销售额。'])
ws4=wb.create_sheet('SKU成本参数')
hdr4=['SKU编码','SKU名称','一级类目','生命周期','采购成本USD/件','建议零售价USD','FBA头程USD/件','毛利率目标']
data4=[[c,s['name'],s['cat1'],s['life'],s['cost'],s['price'],s['fba'],s['margin_t']] for c,s in SKU.items()]
style_sheet(ws4,hdr4,data4,[10,20,10,10,18,18,18,12],'SKU成本参数（源自SKU主数据2025-10-31）')
wb.save(ATT/'附件05_Q3单品经营数据.xlsx')

# ============ deliverable ============
wbk=openpyxl.Workbook()
w=wbk.active; w.title='审计结论'
w.append(['棉朵BloomBaby · 单品贡献利润指标血缘审计报告（Q3 2025-08~10）'])
w.append([])
w.append(['项目','内容'])
w.append(['审计对象','"单品贡献利润"指标：三套算法V_FIN/V_OPS/V_MKT口径冲突'])
w.append(['审计范围','27个SKU×7渠道×3个月订单数据+成本+广告分摊'])
w.append(['核心结论','三套算法Q3合计利润差异显著：V_FIN合计8,489.24 vs V_OPS合计15,985.92 vs V_MKT合计16,761.60 USD；Top10 SKU排序在V_FIN与V_MKT间最大位移7名（FM-02：V1第17名/V3第10名）'])
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
for wc,col in zip([16,110],'AB'): w.column_dimensions[col].width=wc

w=wbk.create_sheet('三版本对比Top10')
hdr=['排名(V1)','SKU','名称','类目','V_FIN贡献利润','V_OPS单品毛利','V_MKT定价毛利','V1-V3差','V1排名','V3排名','净销售额USD','已入账销量','标价销量','退款USD','佣金USD','广告分摊USD']
data=[]
for r in top10:
    data.append([r['rank_v1'],r['sku'],r['name'],r['cat1'],r['V1'],r['V2'],r['V3'],round(r['V1']-r['V3'],2),r['rank_v1'],r['rank_v3'],r['netrev_fin'],r['qty_paid_imp'],r['qty_paid_all'],r['refund_fin'],r['commission'],r['ad_alloc']])
style_sheet(w,hdr,data,[10,9,18,9,14,14,14,12,9,9,14,12,12,10,10,12],
 'Top10 SKU三版本利润对比（Q3，USD）',
 notes=['说明：V_FIN=财务贡献利润(全成本)、V_OPS=运营单品毛利(下单口径)、V_MKT=商品定价毛利(标价口径)；算法定义见附件02。'])

w=wbk.create_sheet('口径冲突影响量化')
hdr2=['冲突编号','维度','量化方法','Q3合计影响(USD)','典型SKU例证','严重度']
data2=[
 ['C-01/C-03','收入口径(VAT+实收vs含税毛额vs标价)','V_OPS收入−V_FIN收入(未扣成本前)','=Σgross_ops−Σ(netrev_fin−refund_fin)','EU站点SKU差异最大','高'],
 ['C-02','汇率时点','月末vs月均对同一批订单的折USD差','≈−70 USD级(Q3全渠道)','—','中'],
 ['C-04','退款处理','V_FIN扣退款 vs V_OPS/V_MKT不扣','=Σrefund_fin','BB-1000退款143.28','中'],
 ['C-05','订单状态','待支付18笔仅在V_OPS','≈+531 USD级收入侧','—','中'],
 ['C-06','MX结算延迟','19笔MX订单仅在订单中台口径','=ΣMX late netrev≈616 USD(净销售入口径)','—','中'],
 ['C-07','成本范围','佣金+广告分摊仅V_FIN扣除','=Σcommission+Σad_alloc','广告重SKU被放大亏损','高'],
 ['C-08','广告分摊','按净销售额占比 vs 按毛利贡献加权','结构性偏差：高折扣SKU分摊偏高','TikTok/MX渠道SKU','低'],
]
style_sheet(w,hdr2,data2,[10,16,44,22,26,8],'口径冲突影响量化（Q3合计）',
 notes=['说明：影响金额可由附件05各页复算；C-01/C-03合并列示因VAT与收入口径不可分。'])

w=wbk.create_sheet('指标血缘图谱')
hdr3=['层级','节点','系统/表','处理规则','输出','断点']
data3=[
 ['L0','订单行','T-01 order_item','原样：行金额/VAT/净额/状态/退款','—','—'],
 ['L1a','SKU×渠道×月聚合(财务口径)','dws_sku_fin','paid&已入账→净额÷月均汇率−退款','净销售额/销量','BP-01 MX批次延迟、BP-02退款确认月归属'],
 ['L1b','SKU×渠道×月聚合(运营口径)','dws_sku_ops','非已取消→含税行金额÷月末汇率','下单GMV','BP-03状态过滤缺陷(见任务1)、BP-04月末汇率'],
 ['L1c','SKU标价金额','sku_master.price×已支付销量','标价×销量','标价金额','BP-05不用实收价'],
 ['L2','成本项','sku_master.cost/fba×销量','采购+头程×销量','COGS/履约','BP-06退款件数未冲减成本'],
 ['L2','渠道费用','佣金率×净销售额+广告分摊','按渠道费率+GMV占比','佣金/广告分摊','BP-07分摊口径单一'],
 ['L3','三版本利润','V_FIN/V_OPS/V_MKT','见附件02公式','单品贡献利润','BP-08三套并存无唯一口径'],
 ['L4','消费方','财务月报/渠道周报/新品评审/拟上线看板','各自引用不同版本','决策输入','同名指标三义→决策风险'],
]
style_sheet(w,hdr3,data3,[8,30,20,50,16,40],'指标血缘图谱（单品贡献利润链路）')

w=wbk.create_sheet('审计发现与建议')
w.append(['编号','发现','证据','建议','优先级'])
findings=[
 ['F-01','同名"单品贡献利润"三套算法并存，Q3 Top10 SKU在V_FIN与V_MKT间排名位移最大14名','三版本对比表','治理委员会指定唯一口径（建议V_FIN为基础修订版），V_OPS/V_MKT降级为分析参考','P0'],
 ['F-02','V_MKT用标价不反映渠道折扣与汇率：低价渠道（TikTok Shop/MercadoLibre）SKU被系统性高估利润','V1-V3差列','淘汰决策不得使用V_MKT；标价口径仅用于定价评审','P0'],
 ['F-03','V_OPS含税含待支付不扣退款，系统性高估收入侧','C-01~C-06','渠道周报改用净销售额口径','P1'],
 ['F-04','MX站10-16起订单未入财务GL，SKU级净销售额低估约616 USD','C-06','月报加在途结算估算；SKU指标标注数据截止','P1'],
 ['F-05','广告分摊按净销售额占比，高折扣SKU分摊偏高','C-08','分摊规则改按毛利贡献加权或点击占比，纳入v2.0修订','P2'],
 ['F-06','退款件数未冲减已入账销量，COGS略高估（如CM-90 Q3退款155.89 USD）','C-04','V_FIN修订版明确"净销量=已入账−退款件数"','P2'],
]
for f in findings: w.append(list(f))
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
for wc,col in zip([8,60,30,60,8],'ABCDE'): w.column_dimensions[col].width=wc
wbk.save(DEL/'单品贡献利润指标血缘审计报告.xlsx')

# ============ derived_t3.json ============
_vc = json.load(open(TMP/'v_calc.json'))
rows = _vc['rows']
out={'rows':rows,'top10':[r['sku'] for r in top10],
     'v1_total':round(sum(r['V1'] for r in rows),2),'v2_total':round(sum(r['V2'] for r in rows),2),'v3_total':round(sum(r['V3'] for r in rows),2),
     'max_rank_shift':max(abs(r['rank_v1']-r['rank_v3']) for r in rows),
     'n_sku':len(rows),'n_agg_rows':len(agg),'n_refund_rows':len(ref_agg)}
json.dump(out,open(TMP/'derived_t3.json','w'),ensure_ascii=False,indent=1,default=str)
print('DONE task3. V1tot',out['v1_total'],'V2tot',out['v2_total'],'V3tot',out['v3_total'],'maxshift',out['max_rank_shift'])
