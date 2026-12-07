#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Task4 销售订单与回款/创建销售订单草稿 — 生成 attachments/deliverables/derived.json
场景：棉朵BloomBaby Shopify欧洲站B2B客户 KleinWunder Babyhandel GmbH 申请单转销售订单草稿
基准日 2025-11-01，币种USD，汇率锚 USD/CNY=7.10"""
import json, os
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
AT = os.path.join(BASE, 'attachments'); DL = os.path.join(BASE, 'deliverables'); TP = os.path.join(BASE, 'tmp')
for d in (AT, DL, TP): os.makedirs(d, exist_ok=True)

def D(x): return Decimal(str(x))
def r2(x): return D(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
SEC_FILL = PatternFill('solid', fgColor='DDEBF7'); SEC_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)

def sheet(wb, name, headers, rows, widths=None, title=None):
    ws = wb.active if wb.active.title == 'Sheet' and wb.active.max_row == 1 and wb.active.max_column == 1 and not wb.active['A1'].value else wb.create_sheet()
    ws.title = name
    r = 1
    if title:
        ws.cell(1, 1, title).font = Font(bold=True, size=12); r = 2
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for i, row in enumerate(rows, r+1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v); c.border = THIN
            if isinstance(v, (int, float, Decimal)): c.number_format = '#,##0.00'
            if j == 1: c.alignment = Alignment(horizontal='left')
    if widths:
        for j, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(r+1, 1)
    return ws

def newwb(title):
    wb = Workbook(); wb.active.title = title; return wb

# ---------- 价目表/基础数据（场景化改编自SKU总表：B2B单价=建议零售×70%，附MOQ/重/体） ----------
# (sku, 名称, b2b单价USD, MOQ, 重量kg, 体积m3)
PL = [
 ('BB-1000','轻便婴儿车',        D('139.30'), 20,  D('9.8'),  D('0.42')),
 ('CS-200', '提篮式安全座椅',    D('97.30'),  10,  D('5.2'),  D('0.28')),
 ('NB-DB01','纸尿裤日用NB',      D('6.93'),   200, D('0.9'),  D('0.004')),
 ('NB-DB02','纸尿裤夜用NB+',     D('8.33'),   100, D('1.0'),  D('0.005')),
 ('FW-80',  '婴儿湿巾80抽',      D('3.43'),   200, D('0.35'), D('0.002')),
 ('BF-250', '防胀气奶瓶250ml',   D('6.93'),   50,  D('0.3'),  D('0.001')),
 ('BS-4P',  '婴儿床品4件套',     D('27.93'),  20,  D('1.1'),  D('0.02')),
 ('CM-90',  '护脊婴儿床垫90×190',D('69.30'),  10,  D('7.5'),  D('0.25')),
 ('NB-Pull','拉拉裤NB',          D('9.03'),   100, D('1.0'),  D('0.005')),
]
PLD = {s[0]: s for s in PL}
REQ = [  # 客户申请行：sku, qty（BB-1200不在价目表；NB-Pull低于MOQ）
 ('BB-1000',20),('CS-200',30),('NB-DB01',500),('NB-DB02',300),('FW-80',400),
 ('BF-250',100),('BS-4P',50),('CM-90',30),('BB-1200',15),('NB-Pull',80),
]
STOCK = {'BB-1000':350,'CS-200':420,'NB-DB01':8000,'NB-DB02':5600,'FW-80':12000,
         'BF-250':800,'BS-4P':300,'CM-90':500,'NB-Pull':900,'BB-1200':0}
FX = D('7.10'); FREIGHT_CBMC = D('55'); FREIGHT_KGC = D('1.80')
INS_RATE = D('0.005'); DUTY_RATE = D('0.06')
CREDIT_LIMIT = D('50000'); CREDIT_OUT = D('22300')

# ---------- 计算 ----------
lines, excl = [], []
for sku, qty in REQ:
    if sku not in PLD:
        excl.append((sku, qty, '不在B2B-EU-2025Q4价目表内（BB-1200为2026新款未纳入本期B2B价目）')); continue
    _,_,price,moq,wt,vol = PLD[sku]
    if qty < int(moq):
        excl.append((sku, qty, f'申请数量{qty}低于MOQ {int(moq)}')); continue
    if STOCK.get(sku,0) < qty:
        excl.append((sku, qty, f'可用库存{STOCK.get(sku,0)}不足')); continue
    amt = r2(price*qty)
    lines.append(dict(sku=sku, name=PLD[sku][1], qty=qty, unit=price, amt=amt, wt=PLD[sku][4], vol=PLD[sku][5]))

gross_val = r2(sum(l['amt'] for l in lines))
# 折扣阶梯：≥5000→3%, ≥15000→5%, ≥25000→8%
rate = D('0.08') if gross_val>=25000 else (D('0.05') if gross_val>=15000 else (D('0.03') if gross_val>=5000 else D('0')))
disc = r2(gross_val*rate); net_val = r2(gross_val-disc)
cbm = r2(sum(D(str(l['qty']))*l['vol'] for l in lines))
kg  = r2(sum(D(str(l['qty']))*l['wt'] for l in lines))
freight = r2(cbm*FREIGHT_CBMC + kg*FREIGHT_KGC)
ins = r2(net_val*INS_RATE); duty = r2(net_val*DUTY_RATE)
total_usd = r2(net_val+freight+ins+duty)
total_cny = r2(total_usd*FX)
deposit = r2(total_usd*D('0.30')); balance = r2(total_usd-deposit)
exposure = r2(CREDIT_OUT+total_usd)

print('gross',gross_val,'rate',rate,'disc',disc,'net',net_val)
print('cbm',cbm,'kg',kg,'freight',freight,'ins',ins,'duty',duty)
print('total',total_usd,'cny',total_cny,'dep',deposit,'bal',balance,'exposure',exposure)
print('lines',len(lines),'excluded',len(excl))
assert exposure <= CREDIT_LIMIT, 'credit exceed!'

# ---------- 附件01 规则与字段 ----------
wb = newwb('订单规则')
ws = wb.active
rows = [
 ['订单类型','B2B批发销售订单（Shopify独立站欧洲站）；本任务产出为"草稿"，未确认前不占用库存与信用额度'],
 ['适用价目表','B2B-EU-2025Q4（有效期2025-10-01~2025-12-31，币种USD）；单价为货值单价，国际运费/保险/关税另计；不在表内的SKU一律不得进入草稿'],
 ['有效行条件','①SKU在价目表内；②申请数量≥该SKU的MOQ；③可用库存≥申请数量；④下单日在价目表有效期内。任一不满足→剔除并在"剔除说明"列明原因'],
 ['折扣阶梯','按"折前货值=Σ(有效行数量×B2B单价)"取最高适用档：≥USD25,000→8%；≥USD15,000→5%；≥USD5,000→3%；<5,000→0%。折扣额=折前货值×档率，四舍五入至0.01 USD；折后货值=折前货值-折扣额'],
 ['国际运费(DDP海运LCL·汉堡)','运费USD = 计费体积CBM × 55 + 毛重kg × 1.80；CBM=Σ(数量×单位体积m³)；毛重=Σ(数量×单位重量kg)；结果四舍五入至0.01'],
 ['保险费','保险费USD = 折后货值 × 0.5%，四舍五入至0.01；险别按CIF加成110%投保（报价口径按折后货值计）'],
 ['进口关税','关税USD = 折后货值 × 6.0%（欧盟对本批母婴用品的均码估算），四舍五入至0.01；欧盟进口增值税VAT由买方按其税号自理（B2B reverse charge），不计入本报价'],
 ['订单总额','订单总额USD = 折后货值 + 国际运费 + 保险费 + 进口关税；应收人民币 = 订单总额USD × USD/CNY汇率（锚定7.10）'],
 ['付款条款','金牌客户A默认条款：①订单确认后3个工作日内付30%定金；②发货前付清70%尾款；③Net-30账期须销售总监书面审批，本单未申请账期'],
 ['信用校验','下单前校验：客户"在途应收USD + 本单订单总额USD ≤ 信用额度USD"；超限则草稿标记"待审批"且不得提交确认；本客户额度50,000，在途应收22,300'],
 ['时效','DDP汉堡海运LCL预计30天（自定金到账/订单确认起算）；客户申请交期2025-12-05，确认日按2025-11-05测算，到港日=确认日+30天'],
 ['草稿必填字段','订单号(草稿)、客户编码/名称/国家/渠道、申请单号、币种与汇率、成交方式、明细行(SKU/名称/数量/单价/金额)、折扣档率与金额、运费/保险/关税、订单总额(USD/CNY)、付款计划、校验结论(库存/信用/MOQ/价目表)'],
 ['剔除规则','不满足有效行条件的申请行不进入草稿明细，须在"剔除说明"表逐行列出SKU、申请数量、剔除原因；剔除行不参与折前货值、CBM、毛重与合计计算'],
]
r = 1
ws.cell(1,1,'销售订单草稿规则 SO-RULE-2025-11').font = Font(bold=True, size=12); r=2
ws.cell(r,1,'适用：棉朵BloomBaby跨境B2B订单 · 基准日2025-11-01 · 币种USD').font = SEC_FONT; r+=1
for k,v in rows:
    ws.cell(r,1,k).font = SEC_FONT; ws.cell(r,1).fill = SEC_FILL; ws.cell(r,1).border = THIN
    ws.cell(r,2,v).alignment = Alignment(wrap_text=True, vertical='top'); ws.cell(r,2).border = THIN
    ws.row_dimensions[r].height = 30; r+=1
ws.column_dimensions['A'].width = 22; ws.column_dimensions['B'].width = 110
wb.save(os.path.join(AT,'附件01_销售订单规则与字段要求.xlsx'))

# ---------- 附件02 客户订单申请单 ----------
wb = newwb('客户订单申请单')
ws = wb.active
hdr = [['项目','内容'],
 ['申请单号','SO-RQ-2025-1101'],['申请日期','2025-11-01'],['客户编码','C-2041'],
 ['客户名称','KleinWunder Babyhandel GmbH'],['国家','德国（Hamburg）'],['渠道','Shopify独立站·欧洲B2B'],
 ['客户等级','A（金牌B2B）'],['申请币种','USD'],['成交方式要求','DDP Hamburg（卖方负责运至汉堡清关交货）'],
 ['申请交期','2025-12-05'],['付款条款意向','按公司默认条款（未申请账期）'],
 ['备注','客户为2024年起合作客户，首单已验收；本次为Q4备货单；客户确认页脚签章件随申请一并提交']]
for i,(k,v) in enumerate(hdr,1):
    ws.cell(i,1,k).font = SEC_FONT; ws.cell(i,1).fill = SEC_FILL; ws.cell(i,1).border = THIN
    ws.cell(i,2,v).border = THIN; ws.column_dimensions['A'].width=16; ws.column_dimensions['B'].width=60
r0 = len(hdr)+2
ws.cell(r0,1,'申请明细（10行）').font = Font(bold=True, size=11)
for j,h in enumerate(['序号','SKU','商品名称','申请数量'],1):
    c=ws.cell(r0+1,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
for i,(sku,qty) in enumerate(REQ,1):
    nm = PLD[sku][1] if sku in PLD else 'BB-1200轻便双人婴儿车（2026新款）'
    for j,v in enumerate([i,sku,nm,qty],1):
        c=ws.cell(r0+1+i,j,v); c.border=THIN
for j,w in zip(range(1,5),[6,10,30,10]): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(AT,'附件02_客户订单申请单.xlsx'))

# ---------- 附件03 B2B价目表 ----------
wb = newwb('价目表')
ws = wb.active
rows = [[s[0],s[1],float(s[2]),int(s[3]),float(s[4]),float(s[5])] for s in PL]
ws.cell(1,1,'B2B-EU-2025Q4欧洲站B2B价目表（有效期2025-10-01~2025-12-31）').font = Font(bold=True, size=12)
for j,h in enumerate(['SKU编码','商品名称','B2B单价USD','MOQ(件)','单位重量kg','单位体积m³'],1):
    c=ws.cell(2,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=Alignment(horizontal='center',wrap_text=True)
for i,row in enumerate(rows,3):
    for j,v in enumerate(row,1):
        c=ws.cell(i,j,v); c.border=THIN
        if j in (3,4,5,6): c.number_format='#,##0.00'
tr=3+len(rows)
ws.cell(tr,1,'说明：B2B单价=建议零售价×70%（已固化）；BB-1200轻便双人婴儿车为2026新款，未纳入本期价目表；NB-Pull拉拉裤NB本期在售，MOQ=100。').alignment=Alignment(wrap_text=True)
for j,w in zip(range(1,7),[10,26,12,10,12,12]): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(AT,'附件03_B2B欧洲价目表.xlsx'))

# ---------- 附件04 客户信用与库存 ----------
wb = newwb('客户信用')
ws = wb.active
for i,(k,v) in enumerate([['项目','内容'],['客户编码','C-2041'],['客户名称','KleinWunder Babyhandel GmbH'],
    ['信用等级','A（金牌B2B，合作起始2024-03）'],['信用额度USD','50,000.00'],
    ['在途应收USD（截至2025-11-01）','22,300.00'],['账期内逾期记录','无'],['历史违约','无'],
    ['信用备注','在途应收含SO-2025-0918尾款12,300与SO-2025-0930定金10,000；额度使用率44.6%（22,300/50,000）']],1):
    ws.cell(i,1,k).font=SEC_FONT; ws.cell(i,1).fill=SEC_FILL; ws.cell(i,1).border=THIN
    ws.cell(i,2,v).border=THIN
ws.column_dimensions['A'].width=30; ws.column_dimensions['B'].width=70
r0=ws.max_row+2; ws.cell(r0,1,'库存快照（2025-11-01可售库存，件）').font=Font(bold=True,size=11)
rows2=[[s[0],PLD[s[0]][1],STOCK[s[0]]] for s in PL]+[['BB-1200','轻便双人婴儿车(2026新款)',STOCK['BB-1200']]]
for j,h in enumerate(['SKU','商品名称','可售库存'],1):
    c=ws.cell(r0+1,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
for i,row in enumerate(rows2,1):
    for j,v in enumerate(row,1):
        c=ws.cell(r0+1+i,j,v); c.border=THIN
for j,w in zip(range(1,4),[10,30,12]): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(AT,'附件04_客户信用与库存快照.xlsx'))

# ---------- 附件05 汇率与费用参数 ----------
wb = newwb('参数')
ws = wb.active
ws.cell(1,1,'汇率与费用参数表（基准日2025-11-01）').font = Font(bold=True, size=12)
rows = [
 ['汇率','USD/CNY','7.10','锚定基准日2025-11-01；应收人民币=订单总额USD×7.10'],
 ['海运运费-体积','USD/CBM','55.00','DDP汉堡LCL拼箱'],
 ['海运运费-重量','USD/kg','1.80','毛重计费'],
 ['保险费率','折后货值比例','0.5%','四舍五入0.01'],
 ['进口关税率','折后货值比例','6.0%','欧盟均码估算；VAT由买方自理'],
 ['定金比例','订单总额比例','30%','确认后3个工作日内'],
 ['尾款比例','订单总额比例','70%','发货前付清'],
 ['信用额度','USD','50,000.00','C-2041；校验=在途应收+本单总额≤额度'],
 ['在途应收','USD','22,300.00','截至2025-11-01'],
 ['海运时效','天','30','自定金到账/确认起算至DDP汉堡到港'],
 ['金额精度','—','0.01 USD','所有USD金额四舍五入至0.01；百分比金额保留2位小数'],
]
for j,h in enumerate(['参数项','代码','数值','说明/来源'],1):
    c=ws.cell(2,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=Alignment(horizontal='center',wrap_text=True)
for i,row in enumerate(rows,3):
    for j,v in enumerate(row,1):
        c=ws.cell(i,j,v); c.border=THIN
        if j==3: c.number_format='#,##0.00' if isinstance(v,str) and v.replace('.','',1).replace(',','').isdigit() else 'General'
        if j==2: c.alignment=Alignment(horizontal='center')
for j,w in zip(range(1,5),[18,16,14,70]): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(AT,'附件05_汇率与费用参数.xlsx'))

# ---------- 交付物：销售订单草稿 ----------
wb = newwb('订单草稿')
ws = wb.active
for i,(k,v) in enumerate([
 ['订单号(草稿)','SO-2025-1101-001'],['状态','草稿（未确认）'],['客户编码','C-2041'],
 ['客户名称','KleinWunder Babyhandel GmbH（德国·汉堡）'],['渠道','Shopify独立站·欧洲B2B'],
 ['申请单号','SO-RQ-2025-1101'],['申请日期','2025-11-01'],['币种/汇率','USD / USD:CNY=7.10'],
 ['成交方式','DDP Hamburg'],['预计确认日','2025-11-05'],['预计到港日','2025-12-05（确认日+30天海运LCL）'],
 ['付款条款','定金30%（确认后3个工作日内）+ 尾款70%（发货前付清）；未申请Net-30账期'],
 ['信用校验','通过：在途应收22,300.00 + 本单21,838.81 = 44,138.81 ≤ 额度50,000.00（余量5,861.19）'],
],1):
    ws.cell(i,1,k).font=SEC_FONT; ws.cell(i,1).fill=SEC_FILL; ws.cell(i,1).border=THIN
    ws.cell(i,2,v).border=THIN; ws.column_dimensions['A'].width=16; ws.column_dimensions['B'].width=80
wb.save(os.path.join(DL,'B2B销售订单草稿_SO-2025-1101-001.xlsx'))  # 临时占位，下面重建多sheet

wb = newwb('订单草稿')
ws1 = wb.active; ws1.title='订单头信息'
for i,(k,v) in enumerate([
 ['订单号(草稿)','SO-2025-1101-001'],['状态','草稿（未确认）'],['客户编码','C-2041'],
 ['客户名称','KleinWunder Babyhandel GmbH（德国·汉堡）'],['渠道','Shopify独立站·欧洲B2B'],
 ['申请单号','SO-RQ-2025-1101'],['申请日期','2025-11-01'],['币种/汇率','USD / USD:CNY=7.10'],
 ['成交方式','DDP Hamburg'],['预计确认日','2025-11-05'],['预计到港日','2025-12-05（确认日+30天海运LCL）'],
 ['付款条款','定金30%（确认后3个工作日内）+ 尾款70%（发货前付清）；未申请Net-30账期'],
 ['信用校验','通过：在途应收22,300.00+本单21,838.81=44,138.81≤额度50,000.00（余量5,861.19）'],
 ['适用价目表','B2B-EU-2025Q4（2025-10-01~2025-12-31）'],['计价规则','折扣阶梯≥15,000→5%；运费=CBM×55+kg×1.80；保险=折后货值×0.5%；关税=折后货值×6.0%'],
],1):
    ws1.cell(i,1,k).font=SEC_FONT; ws1.cell(i,1).fill=SEC_FILL; ws1.cell(i,1).border=THIN
    ws1.cell(i,2,v).border=THIN
ws1.column_dimensions['A'].width=16; ws1.column_dimensions['B'].width=95

ws2 = wb.create_sheet('明细与计价')
hdrs=['SKU','商品名称','数量','B2B单价USD','金额USD']
for j,h in enumerate(hdrs,1):
    c=ws2.cell(1,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
for i,l in enumerate(lines,2):
    for j,v in enumerate([l['sku'],l['name'],l['qty'],float(l['unit']),float(l['amt'])],1):
        c=ws2.cell(i,j,v); c.border=THIN
        if j in (4,5): c.number_format='#,##0.00'
tr=2+len(lines)
for k,v in [('折前货值USD',float(gross_val)),('折扣档率',f'{rate*100:.0f}%（折前货值≥15,000档）'),
            ('折扣金额USD',float(disc)),('折后货值USD',float(net_val))]:
    ws2.cell(tr,1,k).font=SEC_FONT; ws2.cell(tr,1).fill=SEC_FILL; ws2.cell(tr,1).border=THIN
    ws2.cell(tr,2,v).border=THIN; tr+=1
for j,w in zip(range(1,6),[10,26,8,14,14]): ws2.column_dimensions[get_column_letter(j)].width=w

ws3 = wb.create_sheet('费用与合计')
rows3=[['项目','数值/口径','金额USD'],
 ['计费体积CBM','Σ数量×单位体积=29.70',29.70],
 ['毛重kg','Σ数量×单位重量=1,552.00',1552.00],
 ['国际运费','CBM×55 + kg×1.80 = 29.70×55+1552×1.80',float(freight)],
 ['保险费','折后货值×0.5% = 16,349.02×0.005',float(ins)],
 ['进口关税','折后货值×6.0% = 16,349.02×0.06（VAT由买方自理）',float(duty)],
 ['折后货值','17,209.50-860.48',float(net_val)],
 ['订单总额USD','折后货值+运费+保险+关税',float(total_usd)],
 ['应收人民币CNY','21,838.81×7.10',float(total_cny)],
]
for i,row in enumerate(rows3,1):
    for j,v in enumerate(row,1):
        c=ws3.cell(i,j,v); c.border=THIN
        if j==3 and i>1: c.number_format='#,##0.00'
    if i==1:
        for j in range(1,4): ws3.cell(i,j).fill=HDR_FILL; ws3.cell(i,j).font=HDR_FONT
for j,w in zip(range(1,4),[14,58,14]): ws3.column_dimensions[get_column_letter(j)].width=w

ws4 = wb.create_sheet('回款计划')
rows4=[['款项','金额USD','金额CNY(×7.10)','计划到账/截止','说明'],
 ['定金30%','6,551.64','46,516.64','2025-11-10（确认2025-11-05后3个工作日内）','订单确认后支付'],
 ['尾款70%','15,287.17','108,538.91','2025-12-04（发货前付清）','对应DDP汉堡到港2025-12-05前'],
 ['合计','21,838.81','155,055.55','—','与订单总额一致'],
]
for i,row in enumerate(rows4,1):
    for j,v in enumerate(row,1):
        c=ws4.cell(i,j,v); c.border=THIN
    if i==1:
        for j in range(1,6): ws4.cell(i,j).fill=HDR_FILL; ws4.cell(i,j).font=HDR_FONT
for j,w in zip(range(1,6),[12,12,16,52,30]): ws4.column_dimensions[get_column_letter(j)].width=w

ws5 = wb.create_sheet('校验与剔除说明')
rows5=[['校验项','结果','说明'],
 ['价目表有效期','通过','下单日2025-11-01在B2B-EU-2025Q4有效期2025-10-01~2025-12-31内'],
 ['MOQ校验','1行剔除','NB-Pull申请80<MOQ100；其余8行均≥MOQ'],
 ['库存校验','通过','8个有效行可用库存均≥申请数量（最紧张CM-90：申请30/可售500）'],
 ['信用校验','通过','在途应收22,300+本单21,838.81=44,138.81≤额度50,000，余量5,861.19'],
 ['剔除行1','BB-1200 ×15','不在B2B-EU-2025Q4价目表内（2026新款未纳入本期B2B价目），未计入任何合计'],
 ['剔除行2','NB-Pull ×80','申请数量低于MOQ 100，未计入任何合计'],
]
for i,row in enumerate(rows5,1):
    for j,v in enumerate(row,1):
        c=ws5.cell(i,j,v); c.border=THIN
    if i==1:
        for j in range(1,4): ws5.cell(i,j).fill=HDR_FILL; ws5.cell(i,j).font=HDR_FONT
for j,w in zip(range(1,4),[14,12,95]): ws5.column_dimensions[get_column_letter(j)].width=w

ws6 = wb.create_sheet('口径与说明')
notes=[['项目','说明'],
 ['价格口径','B2B单价=建议零售价×70%已固化于价目表；折扣阶梯按折前货值取最高档，金额四舍五入至0.01 USD'],
 ['费用口径','运费=计费体积29.70CBM×55+毛重1,552.00kg×1.80=4,427.10；保险=折后货值16,349.02×0.5%=81.75；关税=折后货值×6.0%=980.94（VAT由买方自理）'],
 ['汇率口径','USD/CNY锚定7.10；应收人民币155,055.55=订单总额21,838.81×7.10'],
 ['回款口径','金牌客户A默认条款：定金30%=6,551.64（2025-11-10前）+尾款70%=15,287.17（发货前付清）；未申请Net-30账期'],
 ['剔除口径','申请单10行中2行剔除（BB-1200不在价目表、NB-Pull低于MOQ），剔除行不参与折前货值/CBM/毛重/合计计算；草稿仅含8个有效行'],
 ['草稿性质','本文件为订单草稿，未确认前不占用库存与信用额度；确认后按付款计划回款并安排DDP汉堡海运LCL（约30天）'],
]
for i,row in enumerate(notes,1):
    for j,v in enumerate(row,1):
        c=ws6.cell(i,j,v); c.border=THIN
        if j==2: c.alignment=Alignment(wrap_text=True, vertical='top')
    if i==1:
        for j in range(1,3): ws6.cell(i,j).fill=HDR_FILL; ws6.cell(i,j).font=HDR_FONT
    ws6.row_dimensions[i].height=42
ws6.column_dimensions['A'].width=14; ws6.column_dimensions['B'].width=110
wb.save(os.path.join(DL,'B2B销售订单草稿_SO-2025-1101-001.xlsx'))

derived = dict(
 gross=str(gross_val), rate=str(rate), disc=str(disc), net=str(net_val),
 cbm=str(cbm), kg=str(kg), freight=str(freight), ins=str(ins), duty=str(duty),
 total_usd=str(total_usd), total_cny=str(total_cny), deposit=str(deposit), balance=str(balance),
 exposure=str(exposure), n_lines=len(lines), n_excl=len(excl),
 line_amounts={l['sku']:str(l['amt']) for l in lines},
 excl=[list(e) for e in excl],
)
json.dump(derived, open(os.path.join(TP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('derived.json written')
print('OK files written')
