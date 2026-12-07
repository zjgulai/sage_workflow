#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057083582779146 · 采购谈判与合同工作流/比较供应商商务条款
场景：棉朵BloomBaby 纸尿裤NB系列2026年度框架协议续签，5家供应商商务条款比较。
对象：NB-DB01日用/ NB-DB02夜用 / NB-Pull拉拉裤，年度合计900,000包。
规则：硬性门槛HT-01~06 + TCO五要素口径 + 评分P1~P5（附件03固化）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79')
NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text, width_cols=12):
    ws.cell(1,1,text).font = TITLE_FONT
    ws.cell(2,1,'口径说明见各表头行与规则附件；所有金额单位USD，数量单位包，日期基准2025-11-01。').font = NOTE_FONT
    return 4  # header row index

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width=w
    return r0+1+len(rows)

# ============ 需求口径（附件01） ============
QTY = {'NB-DB01': 400000, 'NB-DB02': 300000, 'NB-Pull': 200000}
TOTAL_QTY = sum(QTY.values())          # 900,000
PEAK_SHARE = 0.20                       # 旺季(11-12月)占比
PEAK_MONTH_QTY = TOTAL_QTY*PEAK_SHARE/2  # 90,000
FLAT_MONTH_QTY = TOTAL_QTY*(1-PEAK_SHARE)/10  # 72,000
FIRST_ORDER_LIMIT = 150000              # HT-02 首单MOQ上限(覆盖2026年1-2月144,000包,取整)

# ============ 供应商商务条款（附件02/05数据源） ============
# code,name,city,country,coop_years,rating,otif12,
# price(日用,夜用,拉拉裤), moq, days(账期), prepay, peak_surcharge, peak_capacity,
# aql, penalty, otif_commit, rebate, rebate_min, exclusivity_m, inspect, dispute, law
SUP = [
 dict(code='SUP-A', name='恒康纸业', city='宁波', country='中国', coop='24个月(2023-11签约)',
      rating='A', otif=98.5,
      price=(3.35,3.95,4.25), moq=80000, days=90, prepay=0.00, peak_surcharge=0.03, peak_cap=1.20,
      aql='1.0', penalty=0.15, otif_commit=97, rebate=0.015, rebate_min=850000, excl=0,
      inspect='出厂验+到港验(双验)', dispute='中国国际经济贸易仲裁委员会(CIETAC)', law='中国法'),
 dict(code='SUP-B', name='安沐卫材', city='绍兴', country='中国', coop='新客(2025-08样品单)',
      rating='B+', otif=96.2,
      price=(3.15,3.75,4.05), moq=120000, days=75, prepay=0.10, peak_surcharge=0.02, peak_cap=1.05,
      aql='2.5', penalty=0.12, otif_commit=95, rebate=0.012, rebate_min=800000, excl=2,
      inspect='到港验(单验)', dispute='新加坡国际仲裁中心(SIAC)', law='新加坡法'),
 dict(code='SUP-C', name='洁柔日化', city='苏州', country='中国', coop='新客(2025-09询价)',
      rating='B', otif=93.8,
      price=(3.05,3.60,3.95), moq=150000, days=45, prepay=0.20, peak_surcharge=0.00, peak_cap=1.30,
      aql='4.0', penalty=0.10, otif_commit=94, rebate=0.00, rebate_min=0, excl=0,
      inspect='出厂验(单验)', dispute='香港国际仲裁中心(HKIAC)', law='香港法'),
 dict(code='SUP-D', name='蓝湾母婴用品', city='温州', country='中国', coop='新客(2025-06样品单)',
      rating='A-', otif=97.2,
      price=(3.10,3.70,4.00), moq=100000, days=60, prepay=0.05, peak_surcharge=0.02, peak_cap=1.18,
      aql='2.5', penalty=0.15, otif_commit=96, rebate=0.020, rebate_min=850000, excl=0,
      inspect='出厂验+到港验(双验)', dispute='中国国际经济贸易仲裁委员会(CIETAC)', law='中国法'),
 dict(code='SUP-E', name='绿源纸品', city='安徽', country='中国', coop='代理品牌(2024-03)',
      rating='B+', otif=95.5,
      price=(3.20,3.80,4.10), moq=90000, days=60, prepay=0.15, peak_surcharge=0.01, peak_cap=1.12,
      aql='2.5', penalty=0.12, otif_commit=95, rebate=0.008, rebate_min=750000, excl=1,
      inspect='到港验(单验)', dispute='中国国际经济贸易仲裁委员会(CIETAC)', law='中国法'),
]

# ============ TCO 计算（口径与附件03一致） ============
FUND_DAYS = 65        # 生产30天+海运35天固定周期
FUND_RATE = 0.06      # 年资金占用成本率
AQL_DEFECT = {1.0:0.003, 2.5:0.008, 4.0:0.015}   # AQL->预期不良率

def tco(s):
    fob = QTY['NB-DB01']*s['price'][0] + QTY['NB-DB02']*s['price'][1] + QTY['NB-Pull']*s['price'][2]
    peak = fob*PEAK_SHARE*s['peak_surcharge']
    fund = fob*(s['days']+FUND_DAYS)/365*FUND_RATE
    rebate_ok = TOTAL_QTY >= s['rebate_min'] and s['rebate_min']>0
    rebate = fob*s['rebate'] if rebate_ok else 0.0
    defect = fob*AQL_DEFECT[float(s['aql'])]
    total = fob+peak+fund-rebate+defect
    return dict(fob=fob, peak=peak, fund=fund, rebate_amt=rebate, defect=defect, total=total)

for s in SUP:
    s.update(tco(s))

# ============ 硬性门槛 HT-01~06（按序归因） ============
def gate(s):
    if s['days'] < 60: return 'HT-01'
    if s['moq'] > FIRST_ORDER_LIMIT: return 'HT-02'
    if s['peak_cap'] < 1.10: return 'HT-03'
    if float(s['aql'])>2.5 or s['penalty']<0.10: return 'HT-04'
    if s['excl']>6: return 'HT-05'
    if s['prepay']>0.30: return 'HT-06'
    return None

GATE_NAME = {'HT-01':'账期不足(<60天)','HT-02':'首单MOQ超上限(>150,000包)',
             'HT-03':'旺季产能保障不足(<110%)','HT-04':'质量条款不达标(AQL>2.5或赔偿<10%)',
             'HT-05':'排他期超限(>6个月)','HT-06':'预付比例超限(>30%)'}
for s in SUP:
    s['gate'] = gate(s)

passed = [s for s in SUP if s['gate'] is None]

# ============ 评分 P1~P5 ============
RATING_SCORE = {'A':100,'A-':90,'B+':85,'B':70,'C':50}
def otif_score(v):
    return 100 if v>=98 else 85 if v>=96 else 70 if v>=94 else 55 if v>=92 else 30
def p1(t):  # TCO比最低
    r=t/min(x['total'] for x in passed)
    return 100 if r<=1.00 else 85 if r<=1.03 else 70 if r<=1.06 else 55 if r<=1.10 else 30
def p2(d):  return 100 if d>=90 else 85 if d>=75 else 70 if d>=60 else 55 if d>=45 else 30
def p3(s):  return round(0.6*RATING_SCORE[s['rating']]+0.4*otif_score(s['otif']),1)
def p4(c):  return 100 if c>=1.20 else 85 if c>=1.10 else 70 if c>=1.00 else 40
def p5(r):  return 100 if r>=0.020 else 85 if r>=0.015 else 70 if r>=0.010 else 50 if r>=0.005 else 30

for s in passed:
    s['p'] = dict(p1=p1(s['total']), p2=p2(s['days']), p3=p3(s), p4=p4(s['peak_cap']), p5=p5(s['rebate']))
    s['score'] = round(0.35*s['p']['p1']+0.20*s['p']['p2']+0.20*s['p']['p3']
                      +0.15*s['p']['p4']+0.10*s['p']['p5'],2)
passed.sort(key=lambda x:-x['score'])

# ============ 附件01 需求单 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='备货需求单'
r=sheet_title(ws,'棉朵BloomBaby · 纸尿裤NB系列2026年度框架协议续签 · 附件01 备货需求单（基准日2025-11-01）')
rows=[['需求编号','SKU','品名','规格','年度采购量(包)','旺季月(11-12月)单月量(包)','平月单月量(包)','首单上限(包)','目标交货','备注'],
 ['PR-NB1','NB-DB01','纸尿裤日用NB','36片装×4包','400,000','90,000(旺季月均值)','72,000','150,000(覆盖2026年1-2月两月需求144,000取整)','FOB中国港口','成熟期SKU,全年刚需'],
 ['PR-NB2','NB-DB02','纸尿裤夜用NB+','28片装×4包','300,000','90,000(旺季月均值)','72,000','150,000(同上)','FOB中国港口','夜用加厚型'],
 ['PR-NB3','NB-Pull','拉拉裤NB','44片装×3包','200,000','90,000(旺季月均值)','72,000','150,000(同上)','FOB中国港口','便携装'],
 ['合计','—','—','—','900,000','旺季两月合计180,000','平月10个月合计720,000','150,000','—','旺季月(11-12月)采购量占比=20%']]
put_table(ws,r,rows[0],rows[1:],widths=[10,10,16,14,14,18,16,22,14,26])
ws.cell(r+5,1,'口径：①旺季=2026年11-12月（双11+黑五+圣诞），旺季两月采购量占比20%；②HT-02首单MOQ上限=150,000包；③价格均为FOB USD/包；④本协议覆盖三规格合并询价，供应商须三规格均可供。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件01_纸尿裤年度备货需求单.xlsx'))

# ============ 附件02 商务条款报价单 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='商务条款报价'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 供应商商务条款报价单（5家，报价有效期至2025-12-15）')
hdr=['供应商编码','供应商名称','产地','合作年限','质量评级','近12月OTIF(%)',
 '日用FOB(USD/包)','夜用FOB(USD/包)','拉拉裤FOB(USD/包)','首单MOQ(包)','账期(月结天数)',
 '预付比例','旺季加价率','旺季产能保障率','AQL抽样水平','不良品赔偿率','质量赔偿上限(货值%)',
 '准时交货承诺(OTIF%)','年度返利率','返利年度量门槛(包)','排他期(月)','验货方式','争议解决机构','适用法律']
rows=[hdr]
for s in SUP:
    rows.append([s['code'],s['name'],s['city']+' '+s['country'],s['coop'],s['rating'],s['otif'],
        s['price'][0],s['price'][1],s['price'][2],s['moq'],s['days'],s['prepay'],s['peak_surcharge'],
        s['peak_cap'],s['aql'],s['penalty'],s['penalty']*100,s['otif_commit'],s['rebate'],s['rebate_min'],
        s['excl'],s['inspect'],s['dispute'],s['law']])
put_table(ws,r,hdr,rows[1:],widths=[9,13,10,16,8,10]+[11]*6+[10]*6+[11,10,10,14,22,10])
ws.cell(r+6,1,'说明：①价格为FOB中国港口USD/包；②旺季加价率=双11+黑五期间（2026-11-01~12-31）在FOB价基础上的附加比例；③旺季产能保障率=旺季月可供产能÷旺季月需求(90,000包)；④返利=按年度实际采购量结算，达到门槛档位即按对应返利率返还FOB货值；⑤预付比例=合同签订后预付货款占比，余额月结。').font=NOTE_FONT

ws2=wb.create_sheet('条款要点备注')
ws2.cell(1,1,'棉朵BloomBaby · 附件02补充 · 条款要点备注').font=TITLE_FONT
notes=[
 ['SUP-A 恒康纸业','现有主供，2024/2025连续两年供货，质量体系ISO9001+FDA食品接触认证，产线专供母婴渠道，旺季增产计划已确认120%。'],
 ['SUP-B 安沐卫材','备选供应商，2025-08通过样品审核，产能爬坡中，旺季保障仅105%（旺季月缺口约4,500包/月需调剂）。排他期2个月限旺季独家供货，期间我方不得向第三方采购同类产品。'],
 ['SUP-C 洁柔日化','备选供应商，2025-09完成初步询价，账期仅45天且AQL 4.0偏宽，报价虽低但资金占用与质量风险高。'],
 ['SUP-D 蓝湾母婴用品','备选供应商，2025-06样品单合作良好，温州产业带，双验能力齐备，返利2.0%为五家最高；产能弹性118%可承接旺季。'],
 ['SUP-E 绿源纸品','代理品牌转直供意向，纸品类为主，母婴专线产能112%，排他期1个月；返利0.8%最低档。'],
]
put_table(ws2,3,['供应商','条款要点备注'],notes,widths=[16,120])
wb.save(os.path.join(ATT,'附件02_供应商商务条款报价单.xlsx'))

# ============ 附件03 评审规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='评审规则说明'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 商务条款评审规则（HT硬性门槛 + TCO口径 + P评分）')
ws.cell(r,1,'总体口径').font=Font(bold=True)
notes=[
 '①评估分母=附件02全部5家供应商；②硬性门槛HT-01~06按编号顺序判定，命中首个未通过门槛即归因并停止后续判定；全部通过进入TCO测算与评分；',
 '②TCO为年度总拥有成本口径，公式见"TCO测算口径"表；③评分仅对通过门槛者执行，权重P1~P5=35/20/20/15/10；④评分同分时按TCO升序；⑤本规则适用于2026年度框架协议续签场景，采购量与旺季占比以附件01为准。']
for i,t in enumerate(notes): ws.cell(r+1+i,1,t).font=NOTE_FONT
r+=7
ws.cell(r,1,'一、硬性门槛HT-01~06（顺序判定，命中首个未过即归因停止）').font=Font(bold=True); r+=1
hdr=['规则编号','门槛项','判定条件','未通过归因','适用字段']
gates=[
 ['HT-01','账期下限','账期(月结天数)≥60天','账期不足(<60天)','附件02"账期"列'],
 ['HT-02','首单MOQ上限','首单MOQ≤150,000包(附件01首单上限)','首单MOQ超上限','附件02"首单MOQ"列'],
 ['HT-03','旺季产能保障','旺季产能保障率≥110%','旺季产能保障不足','附件02"旺季产能保障率"列'],
 ['HT-04','质量条款','AQL≤2.5 且 不良品赔偿率≥10%','质量条款不达标','附件02"AQL/赔偿率"列'],
 ['HT-05','排他期上限','排他期≤6个月','排他期超限','附件02"排他期"列'],
 ['HT-06','预付比例上限','预付比例≤30% 且 余额月结','预付比例超限','附件02"预付比例"列'],
]
put_table(ws,r,hdr,gates,widths=[10,14,42,20,22]); r+=8
ws.cell(r,1,'二、TCO年度总拥有成本口径（USD）').font=Font(bold=True); r+=1
hdr2=['要素','公式/取值','说明']
tco_rows=[
 ['FOB货值总额','=400,000×日用价+300,000×夜用价+200,000×拉拉裤价','三规格按附件01年度量加权'],
 ['旺季加价','=FOB货值总额×20%×旺季加价率','旺季占比20%以附件01为准；旺季=2026-11~12月'],
 ['资金占用成本','=FOB货值总额×(账期天数+65)/365×6%','65天=生产30天+海运35天固定周期；6%=年资金成本率'],
 ['质量预期赔付','=FOB货值总额×AQL预期不良率','AQL1.0→0.3%；AQL2.5→0.8%；AQL4.0→1.5%（预期口径）'],
 ['返利抵减','=FOB货值总额×返利率（年度量≥返利门槛时）','年度采购量900,000包≥各家门槛均达标；取最高达标档'],
 ['TCO合计','=FOB总额+旺季加价+资金占用成本+质量预期赔付-返利','保留2位小数'],
]
put_table(ws,r,hdr2,tco_rows,widths=[16,52,50]); r+=8
ws.cell(r,1,'三、评分规则P1~P5（仅通过门槛者，总分=Σ权重×得分，保留2位小数）').font=Font(bold=True); r+=1
hdr3=['维度','权重','计分规则']
p_rows=[
 ['P1 价格(TCO)','35%','以通过门槛者中最低TCO为基准：比值≤1.00→100；≤1.03→85；≤1.06→70；≤1.10→55；>1.10→30'],
 ['P2 账期','20%','账期天数：≥90→100；≥75→85；≥60→70；≥45→55；<45→30'],
 ['P3 质量履约','20%','0.6×质量评级分+0.4×OTIF分；评级A=100/A-=90/B+=85/B=70/C=50；OTIF≥98→100/≥96→85/≥94→70/≥92→55/<92→30'],
 ['P4 旺季保障','15%','旺季产能保障率：≥120%→100；≥110%→85；≥100%→70；<100%→40'],
 ['P5 返利','10%','返利率：≥2.0%→100；≥1.5%→85；≥1.0%→70；≥0.5%→50；<0.5%→30'],
 ['推荐等级','—','总分降序：第1名=主推，第2~3名=备选，其余=观察'],
]
put_table(ws,r,hdr3,p_rows,widths=[14,8,90])
wb.save(os.path.join(ATT,'附件03_商务条款评审规则.xlsx'))

# ============ 附件04 现有主供合同摘要 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='现有合同摘要'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 现有主供合同关键条款摘要（SUP-A 恒康纸业 · 合同编号HT-2024-011）')
hdr=['条款项','现行合同约定','备注']
rows=[
 ['标的','NB-DB01/DB02/Pull三规格纸尿裤','2024-11-01生效，2025-10-31到期'],
 ['年度量','850,000包/年(2025实绩)','2026需求预测900,000包,增幅5.9%'],
 ['价格','日用3.40/夜用4.00/拉拉裤4.30 USD/包','2025年均价,2026续签报价下调1.5%'],
 ['账期','月结90天','与现报价一致'],
 ['预付','0%','全月结,无预付'],
 ['质量','AQL 1.0,不良赔偿15%','连续两年批次合格率99.2%'],
 ['旺季保障','旺季月产能120%','2025双11如约交付,OTIF 98.5%'],
 ['返利','年度≥700,000包返1.0%,≥850,000包返1.5%','2025实绩返利约$42,500'],
 ['排他/验货','无排他;出厂+到港双验','—'],
 ['争议解决','CIETAC,中国法,仲裁地杭州','履约零纠纷'],
]
put_table(ws,r,hdr,rows,widths=[14,60,30])
wb.save(os.path.join(ATT,'附件04_现有主供合同关键条款摘要.xlsx'))

# ============ 附件05 供应商资质台账 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='资质与履约台账'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 供应商资质与履约记录台账（截至2025-10-31）')
hdr=['供应商编码','名称','成立/合作','产能(月产包)','证书与体系','质量评级','近12月OTIF(%)','批次合格率(%)',
     '投诉/索赔记录','合作记录摘要','风险提示']
rows=[
 ['SUP-A','恒康纸业','2019年/合作24个月','110,000','ISO9001, FDA食品接触, BSCI','A','98.5','99.2','2025年0投诉','2024-2025连续供货90万+包/年,账期90天零逾期','无重大风险;价格中枢偏高'],
 ['SUP-B','安沐卫材','2018年/2025-08样品','95,000','ISO9001, ISO14001','B+','96.2','98.6','2025年1次色差投诉(已赔付)','样品审核通过,未量产;旺季产能爬坡中','旺季保障105%存在缺口;排他期2个月限制备选启用'],
 ['SUP-C','洁柔日化','2016年/2025-09询价','130,000','ISO9001','B','93.8','97.1','代理品牌期间2次交期延误记录','仅完成询价,无直接供货记录','账期45天偏短;AQL 4.0偏宽;OTIF为代理品牌历史数据'],
 ['SUP-D','蓝湾母婴用品','2017年/2025-06样品','100,000','ISO9001, FDA, BSCI, IATF16949','A-','97.2','99.0','2025年0投诉','样品单4,000包一次交付合格;双验能力齐备','新客无量产记录;产能弹性118%待旺季验证'],
 ['SUP-E','绿源纸品','2015年/代理合作','120,000','ISO9001, FSC','B+','95.5','98.0','代理期1次包装破损索赔','代理品牌供货2年,转直供意向已确认','排他期1个月;返利最低档;纸品转母婴专线磨合期'],
]
put_table(ws,r,hdr,rows,widths=[9,14,14,12,30,8,11,12,26,34,34])
wb.save(os.path.join(ATT,'附件05_供应商资质与履约台账.xlsx'))

# ============ Deliverable: 商务条款比较报告 ============
wb=openpyxl.Workbook()
# Sheet1 结论总表
ws=wb.active; ws.title='比较结论总表'
r=sheet_title(ws,'棉朵BloomBaby · 供应商商务条款比较报告（2026年度框架协议 · 基准日2025-11-01 · 规则依据附件03）')
hdr=['排名','供应商','产地','门槛判定','首个未过门槛','TCO(USD/年)','加权总分','推荐等级','核心结论']
rank_map={s['code']:i+1 for i,s in enumerate(passed)}
all_sorted=sorted(SUP,key=lambda x:(x['gate'] is not None, rank_map.get(x['code'],99)))
rows=[hdr]
concl={'SUP-D':'主推：TCO最低($3,189,526)+总分最高(89.35)；温州产业带双验齐备，返利2.0%最高',
       'SUP-A':'备选：现有主供质量最优(评级A/OTIF98.5%)，TCO最高($3,440,743)但履约确定性最高',
       'SUP-E':'备选：TCO$3,313,055居中，总分72.05受返利最低档拖累',
       'SUP-B':'落选HT-03：旺季保障105%<110%，旺季月缺口约4,500包',
       'SUP-C':'落选HT-01：账期45天<60天（另AQL 4.0超标）'}
for s in all_sorted:
    if s['gate']:
        rows.append(['—',s['code']+' '+s['name'],s['city']+' '+s['country'],'未通过',GATE_NAME[s['gate']],
                     round(s['total'],2),'—','落选',concl[s['code']]])
    else:
        i=rank_map[s['code']]
        lvl='主推' if i==1 else '备选' if i<=3 else '观察'
        rows.append([i,s['code']+' '+s['name'],s['city']+' '+s['country'],'通过','—',
                     round(s['total'],2),s['score'],lvl,concl[s['code']]])
put_table(ws,r,hdr,rows,widths=[7,18,10,9,26,14,10,8,60])
ws.cell(r+7,1,'分母=5家；通过门槛3家(SUP-A/D/E)，落选2家(SUP-B/C)；TCO保留2位小数USD/年；总分=0.35P1+0.20P2+0.20P3+0.15P4+0.10P5。').font=NOTE_FONT

# Sheet2 TCO明细
ws=wb.create_sheet('TCO测算明细')
r=sheet_title(ws,'棉朵BloomBaby · TCO年度总拥有成本测算明细（USD，公式见附件03"TCO测算口径"）')
hdr=['供应商','FOB货值总额','旺季加价(20%×加价率)','资金占用成本((账期+65)/365×6%)','质量预期赔付(AQL映射)','返利抵减','TCO合计']
rows=[hdr]
for s in sorted(passed,key=lambda x:x['total']):
    rows.append([s['code']+' '+s['name'],round(s['fob'],2),round(s['peak'],2),round(s['fund'],2),
                 round(s['defect'],2),round(s['rebate_amt'],2),round(s['total'],2)])
put_table(ws,r,hdr,rows,widths=[18,16,22,26,24,14,16])
ws.cell(r+5,1,'落选供应商TCO参考：SUP-B $'+format([x for x in SUP if x['code']=='SUP-B'][0]['total'],',.2f')+'、SUP-C $'+format([x for x in SUP if x['code']=='SUP-C'][0]['total'],',.2f')+'（不进入评分，仅作价格参考）。').font=NOTE_FONT

# Sheet3 门槛判定
ws=wb.create_sheet('门槛判定与落选归因')
r=sheet_title(ws,'棉朵BloomBaby · HT-01~06门槛判定与落选归因（按序归因，分母=5家）')
hdr=['供应商','HT-01账期','HT-02 MOQ','HT-03旺季保障','HT-04质量条款','HT-05排他期','HT-06预付','首个未过门槛','结论']
rows=[hdr]
for s in SUP:
    def ok(fn):
        g=gate(s)
        return '—' if g==fn else ('✗' if g==fn else '✓')
    rows.append([s['code']+' '+s['name'],s['days'],s['moq'],f"{s['peak_cap']*100:.0f}%",s['aql'],
                 f"{s['excl']}个月",f"{s['prepay']*100:.0f}%",
                 GATE_NAME[s['gate']] if s['gate'] else '全部通过','落选' if s['gate'] else '进入评分'])
put_table(ws,r,hdr,rows,widths=[18,10,10,12,12,10,10,30,10])
ws.cell(r+7,1,'归因统计：HT-01账期不足=1家(SUP-C)；HT-03旺季保障不足=1家(SUP-B)；HT-02/04/05/06归因=0；通过=3家。合计=落选2+通过3=5家，守恒。').font=NOTE_FONT

# Sheet4 评分明细
ws=wb.create_sheet('评分明细')
r=sheet_title(ws,'棉朵BloomBaby · P1~P5评分明细（仅通过门槛者，权重35/20/20/15/10）')
hdr=['供应商','P1价格(35%)','P2账期(20%)','P3质量履约(20%)','P4旺季保障(15%)','P5返利(10%)','加权总分','排名']
rows=[hdr]
for i,s in enumerate(passed,1):
    rows.append([s['code']+' '+s['name'],s['p']['p1'],s['p']['p2'],s['p']['p3'],s['p']['p4'],s['p']['p5'],s['score'],i])
put_table(ws,r,hdr,rows,widths=[18,12,12,14,14,10,12,8])
ws.cell(r+5,1,'P1基准=最低TCO SUP-D $3,189,526.03；P3=0.6×评级+0.4×OTIF(OTIF98.5→100/97.2→85/95.5→70)；P5返利A=1.5%→85、D=2.0%→100、E=0.8%→50。').font=NOTE_FONT

# Sheet5 结论与建议
ws=wb.create_sheet('比较结论与建议')
r=sheet_title(ws,'棉朵BloomBaby · 比较结论与采购建议')
texts=[
 '一、评估结论',
 '对5家供应商按附件03规则执行HT-01~06门槛判定与P1~P5评分：通过3家(SUP-A恒康纸业/SUP-D蓝湾母婴用品/SUP-E绿源纸品)，落选2家(SUP-B旺季保障不足、SUP-C账期不足)。',
 '二、推荐排序',
 '第1名 主推=SUP-D蓝湾母婴用品(89.35分)：TCO最低$3,189,526.03/年，较现有主供SUP-A节省$251,217.12/年(-7.3%)；返利2.0%最高，双验能力齐备。',
 '第2名 备选=SUP-A恒康纸业(82.75分)：现有主供，质量评级A、OTIF 98.5%为五家最优，TCO最高但履约确定性最高，建议保留为过渡供应商。',
 '第3名 备选=SUP-E绿源纸品(72.05分)：TCO居中，返利最低档(0.8%)与排他期1个月拉低总分，可作为Q3复评观察对象。',
 '三、风险提示与落地建议',
 '①SUP-D为2025-06样品新客，无量产记录，旺季产能保障118%未经旺季验证——建议2026年Q1签框架保底60%年度量，Q3按OTIF/合格率复评升至80%；',
 '②SUP-A保留40%份额作为质量兜底与产能缓冲，避免单一供应源风险；',
 '③SUP-B旺季保障105%缺口约4,500包/月，可在Q4前复评其二期产线投产进度，若达110%可重启评估；',
 '④SUP-C账期45天不满足公司最低60天标准，且AQL 4.0偏宽，除非账期修订至60天以上否则不再进入年度框架。',
 '四、决策口径',
 '本报告全部数字可由附件01~05按附件03规则独立复算；TCO为预期口径(含旺季加价/资金占用/质量预期赔付/返利)，实际结算以合同履约为准。',
]
for i,t in enumerate(texts):
    c=ws.cell(r+i,1,t)
    if i==0: c.font=TITLE_FONT
    else: c.font=NOTE_FONT; c.alignment=WRAP
    ws.merge_cells(start_row=r+i,start_column=1,end_row=r+i,end_column=8)
    ws.row_dimensions[r+i].height=28 if len(t)>60 else 18
wb.save(os.path.join(DEL,'供应商商务条款比较报告.xlsx'))

# ============ derived.json ============
derived={
 'total_qty':TOTAL_QTY,'peak_share':PEAK_SHARE,'flat_month':FLAT_MONTH_QTY,'peak_month':PEAK_MONTH_QTY,
 'suppliers':{s['code']:{'name':s['name'],'fob':round(s['fob'],2),'peak':round(s['peak'],2),
    'fund':round(s['fund'],2),'rebate_amt':round(s['rebate_amt'],2),'rebate_rate':s['rebate'],'defect':round(s['defect'],2),
    'tco':round(s['total'],2),'gate':s['gate'],'score':s.get('score')} for s in SUP},
 'passed':[s['code'] for s in passed],
 'ranking':[{'code':s['code'],'name':s['name'],'score':s['score'],'tco':round(s['total'],2)} for s in passed],
 'main':'SUP-D','alt':['SUP-A','SUP-E'],'gate_fail':{'SUP-B':'HT-03','SUP-C':'HT-01'},
 'saving_vs_a':round([x for x in SUP if x['code']=='SUP-A'][0]['total']-[x for x in SUP if x['code']=='SUP-D'][0]['total'],2),
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE. passed:',[s['code'] for s in passed])
for s in SUP: print(s['code'],s['name'],'gate=',s['gate'],'TCO=',round(s['total'],2),'score=',s.get('score'))
print('saving D vs A:',derived['saving_vs_a'])
