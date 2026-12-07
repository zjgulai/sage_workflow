#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057359290896162 · 采购谈判与合同工作流/比较供应商商务条款
场景：棉朵BloomBaby FW-80婴儿湿巾 双11+黑五+圣诞促销备货1,200,000包，
3家供应商报价口径不同（中国FOB/越南CIF/墨西哥DDP），统一换算DDP美国仓比较。
规则：硬性门槛HT-01~05 + DDP换算口径 + TCO五要素 + 评分C1~C5。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text):
    ws.cell(1,1,text).font=TITLE_FONT
    ws.cell(2,1,'口径说明见各表头行与规则附件；所有金额单位USD，数量单位包，日期基准2025-11-01。').font=NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

# ============ 备货需求（附件01） ============
QTY=1_200_000; VOL=0.002; TOTAL_CBM=QTY*VOL      # 2,400 m3
PEAK_SHARE=0.60                                    # 旺季月(11-12)占比
MOQ_LIMIT=600_000                                  # HT-02: MOQ≤采购量50%

# ============ 供应商报价（附件02） ============
# code,name,country,terms(Fob/Cif/Ddp),price,days,prepay,surcharge,peak_cap,aql,penalty,
# otif_commit,rebate,rebate_min,moq,lead,rating,otif,inspect,dispute,law
SUP=[
 dict(code='SUP-W1',name='洁柔日化',city='苏州',country='中国',terms='FOB',price=1.02,days=60,prepay=0.10,
      surcharge=0.05,peak_cap=1.20,aql='2.5',penalty=0.12,otif_commit=96,rebate=0.030,rebate_min=1_000_000,
      moq=200_000,lead=45,rating='A',otif=97.8,inspect='出厂验+到港验(双验)',dispute='CIETAC',law='中国法'),
 dict(code='SUP-W2',name='蓝月湿巾',city='海防',country='越南',terms='CIF',price=1.15,days=45,prepay=0.15,
      surcharge=0.03,peak_cap=1.15,aql='4.0',penalty=0.10,otif_commit=95,rebate=0.025,rebate_min=800_000,
      moq=700_000,lead=60,rating='B+',otif=96.0,inspect='到港验(单验)',dispute='SIAC',law='新加坡法'),
 dict(code='SUP-W3',name='蒙特雷纸品',city='蒙特雷',country='墨西哥',terms='DDP',price=1.28,days=30,prepay=0.20,
      surcharge=0.00,peak_cap=1.10,aql='2.5',penalty=0.15,otif_commit=94,rebate=0.020,rebate_min=500_000,
      moq=500_000,lead=75,rating='B',otif=94.5,inspect='出厂验(单验)',dispute='墨西哥城仲裁',law='墨西哥法'),
]

# ============ DDP换算（附件03口径） ============
FREIGHT_PER_CBM=90.0   # 海运$78+燃油$12, 仅FOB/CIF条款适用
MISC_PER_CBM=6.0       # 清关杂费
TARIFF={'中国':0.25,'越南':0.15,'墨西哥':0.00,'印度':0.10}
FUND_DAYS=65; FUND_RATE=0.06
AQL_DEFECT={1.0:0.003,2.5:0.008,4.0:0.015}

def ddp_per(s):
    p=s['price']; vol=VOL; fr=FREIGHT_PER_CBM*vol; misc=MISC_PER_CBM*vol
    if s['terms']=='FOB':
        ins=p*0.012
        return round((p+fr)*(1+TARIFF[s['country']])+ins+misc,5), ins, fr
    if s['terms']=='CIF':
        return round(p*(1+TARIFF[s['country']])+misc,5), 0.0, 0.0
    return round(p,5), 0.0, 0.0

for s in SUP:
    s['ddp_unit'],s['ins_u'],s['fr_u']=ddp_per(s)
    s['ddp_total']=round(s['ddp_unit']*QTY,2)
    s['quote_total']=round(s['price']*QTY,2)   # 报价口径总额(FOB/CIF/DDP原始)
    # TCO要素
    s['peak_add']=round(s['quote_total']*PEAK_SHARE*s['surcharge'],2)
    s['fund']=round(s['quote_total']*(s['days']+FUND_DAYS)/365*FUND_RATE,2)
    rebate_ok = QTY>=s['rebate_min'] and s['rebate_min']>0
    s['rebate']=round(s['quote_total']*s['rebate'],2) if rebate_ok else 0.0
    s['defect']=round(s['ddp_total']*AQL_DEFECT[float(s['aql'])],2)
    s['tco']=round(s['ddp_total']+s['peak_add']+s['fund']+s['defect']-s['rebate'],2)

# ============ 门槛 HT-01~05（按序归因） ============
def gate(s):
    if s['days']<30: return 'HT-01'
    if s['moq']>MOQ_LIMIT: return 'HT-02'
    if s['peak_cap']<1.05: return 'HT-03'
    if float(s['aql'])>4.0 or s['penalty']<0.10: return 'HT-04'
    if s['prepay']>0.30: return 'HT-05'
    return None
GATE_NAME={'HT-01':'账期不足(<30天)','HT-02':'MOQ超上限(>600,000包)','HT-03':'旺季保障不足(<105%)',
           'HT-04':'质量条款不达标(AQL>4.0或赔偿<10%)','HT-05':'预付超限(>30%)'}
for s in SUP: s['gate']=gate(s)
passed=[s for s in SUP if s['gate'] is None]

# ============ 评分 C1~C5 ============
RATING_SCORE={'A':100,'A-':90,'B+':85,'B':70,'C':50}
def otif_score(v): return 100 if v>=98 else 85 if v>=96 else 70 if v>=94 else 55 if v>=92 else 30
def c1(t):
    r=t/min(x['tco'] for x in passed)
    return 100 if r<=1.00 else 85 if r<=1.05 else 70 if r<=1.10 else 55 if r<=1.15 else 30
def c2(d): return 100 if d>=90 else 85 if d>=75 else 70 if d>=60 else 55 if d>=45 else 40 if d>=30 else 20
def c3(s): return round(0.6*RATING_SCORE[s['rating']]+0.4*otif_score(s['otif']),1)
def lead_score(d): return 100 if d<=45 else 80 if d<=60 else 60 if d<=75 else 40
def peak_score(c): return 100 if c>=1.20 else 85 if c>=1.10 else 70 if c>=1.00 else 40
def rebate_score(r): return 100 if r>=0.030 else 85 if r>=0.025 else 70 if r>=0.020 else 50 if r>=0.010 else 30
def surch_score(r): return 100 if r<=0.00 else 85 if r<=0.02 else 70 if r<=0.04 else 40
for s in passed:
    s['c']=dict(c1=c1(s['tco']),c2=c2(s['days']),c3=c3(s),
                c4=round(0.5*lead_score(s['lead'])+0.5*peak_score(s['peak_cap']),1),
                c5=round(0.5*rebate_score(s['rebate']/s['quote_total'] if s['quote_total'] else 0)+0.5*surch_score(s['surcharge']),1))
    s['score']=round(0.30*s['c']['c1']+0.15*s['c']['c2']+0.20*s['c']['c3']
                    +0.20*s['c']['c4']+0.15*s['c']['c5'],2)
passed.sort(key=lambda x:-x['score'])

# ============ 附件01 备货需求单 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='备货需求单'
r=sheet_title(ws,'棉朵BloomBaby · FW-80湿巾Q4促销备货需求单（基准日2025-11-01）')
put_table(ws,r,['需求编号','SKU','品名','备货期','采购量(包)','旺季月(11-12)占比','旺季单月量(包)','平月单月量(包)',
               '首单/单笔上限','MOQ上限(HT-02)','目标渠道','备注'],
 [['PR-FW','FW-80','婴儿湿巾80抽','2025-10~12月(双11+黑五+圣诞)','1,200,000','60%','360,000(两旺季月均值)','160,000','600,000(采购量50%)','600,000包','Amazon US/EU+独立站+TikTok Shop','消耗品旺季备货,现有库存仅覆盖45天']],
 widths=[10,10,16,20,12,12,16,14,18,14,26,30])
ws.cell(r+3,1,'口径：①备货期10-12月，旺季月(11-12月)采购量占比60%；②MOQ上限=采购量50%=600,000包；③本备货覆盖Q4三大促销节点+12月常规需求；④价格口径FOB/CIF/DDP混合报价，统一换算DDP美国仓（见附件03）。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件01_湿巾Q4备货需求单.xlsx'))

# ============ 附件02 报价单 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='商务条款报价'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 供应商商务条款报价单（3家，报价有效期至2025-11-30）')
put_table(ws,r,['供应商编码','名称','产地','报价口径','报价(USD/包)','账期(天)','预付比例','旺季加价率','旺季产能保障率',
                'AQL','不良赔偿率','OTIF承诺','年度返利率','返利门槛(包)','MOQ(包)','标准交期(天)',
                '质量评级','近12月OTIF(%)','验货方式','争议解决','适用法律'],
 [[s['code'],s['name'],s['city']+' '+s['country'],s['terms'],s['price'],s['days'],s['prepay'],
   s['surcharge'],s['peak_cap'],s['aql'],s['penalty'],s['otif_commit'],s['rebate'],s['rebate_min'],
   s['moq'],s['lead'],s['rating'],s['otif'],s['inspect'],s['dispute'],s['law']] for s in SUP],
 widths=[10,12,10,8,10,9,9,10,12,7,10,10,10,12,11,10,8,11,20,12,8])
ws.cell(r+5,1,'说明：①报价口径FOB=离岸价、CIF=到岸价(含运费保险)、DDP=完税后交货价(到美国仓全包)；②旺季加价率=2025-11-01~12-31期间在原始报价基础上的附加比例；③返利=按备货期实际采购量结算；④MOQ=单笔最小起订量。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件02_供应商商务条款报价单.xlsx'))

# ============ 附件03 评审规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='评审规则'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 商务条款评审规则（HT门槛+DDP口径+TCO+评分C1~C5）')
ws.cell(r,1,'总体口径').font=Font(bold=True)
for i,t in enumerate(['①评估分母=附件02全部3家供应商；②门槛HT-01~05按序判定，命中首个未过即归因停止；③DDP换算为统一比较口径，公式见下；④TCO五要素见下；⑤评分仅通过门槛者执行，权重C1~C5=30/15/20/20/15。']):
    ws.cell(r+1+i,1,t).font=NOTE_FONT
r+=6
ws.cell(r,1,'一、硬性门槛HT-01~05').font=Font(bold=True); r+=1
put_table(ws,r,['编号','门槛项','判定条件','归因'],
 [['HT-01','账期下限','账期≥30天','账期不足'],
  ['HT-02','MOQ上限','MOQ≤采购量50%=600,000包','MOQ超上限'],
  ['HT-03','旺季产能保障','旺季保障率≥105%','旺季保障不足'],
  ['HT-04','质量条款','AQL≤4.0 且 不良赔偿率≥10%','质量条款不达标'],
  ['HT-05','预付比例','预付≤30%','预付超限']],
 widths=[8,14,40,16]); r+=7
ws.cell(r,1,'二、DDP美国仓统一换算口径（USD/包）').font=Font(bold=True); r+=1
put_table(ws,r,['报价口径','换算公式','参数'],
 [['FOB','DDP=(FOB+海运$/包)×(1+产地关税率)+FOB×1.2%保险+杂费$/包','海运$90/CBM→$0.18/包；杂费$6/CBM→$0.012/包；保险1.2%；关税：中25%/越15%/墨0%(USMCA)'],
  ['CIF','DDP=CIF×(1+产地关税率)+杂费$/包','CIF已含运费保险；关税基数=CIF价；杂费$0.012/包'],
  ['DDP','DDP=报价价（已含关税杂费运输保险）','直读']],
 widths=[8,60,60]); r+=5
ws.cell(r,1,'三、TCO五要素（USD/年，基数=报价口径总额/到岸DDP总额）').font=Font(bold=True); r+=1
put_table(ws,r,['要素','公式','说明'],
 [['到岸DDP总额','=DDP单价×1,200,000','统一比较口径'],
  ['旺季加价','=报价总额×60%×旺季加价率','旺季占比60%以附件01为准'],
  ['资金占用成本','=报价总额×(账期+65)/365×6%','65天生产+运输周期；6%年资金成本率'],
  ['质量预期赔付','=到岸DDP总额×AQL预期不良率','AQL2.5→0.8%；AQL4.0→1.5%'],
  ['返利抵减','=报价总额×返利率（采购量≥返利门槛）','1,200,000包≥各家门槛均达标'],
  ['TCO合计','=DDP总额+旺季加价+资金成本+质量赔付-返利','保留2位小数']],
 widths=[16,44,60]); r+=8
ws.cell(r,1,'四、评分规则C1~C5').font=Font(bold=True); r+=1
put_table(ws,r,['维度','权重','计分规则'],
 [['C1 到岸成本','30%','TCO比最低：≤1.00→100；≤1.05→85；≤1.10→70；≤1.15→55；>1.15→30'],
  ['C2 账期','15%','≥90→100；≥75→85；≥60→70；≥45→55；≥30→40；<30→20'],
  ['C3 质量履约','20%','0.6×评级分(A=100/A-=90/B+=85/B=70/C=50)+0.4×OTIF分(≥98→100/≥96→85/≥94→70/≥92→55/<92→30)'],
  ['C4 交期与旺季','20%','=0.5×交期分+0.5×旺季分；交期≤45→100/≤60→80/≤75→60/>75→40；旺季≥120→100/≥110→85/≥100→70/<100→40'],
  ['C5 商务灵活性','15%','=0.5×返利分(≥3%→100/≥2.5→85/≥2→70/≥1→50/<1→30)+0.5×旺季附加费分(0%→100/≤2%→85/≤4%→70/>4%→40)'],
  ['推荐等级','—','总分降序：第1名=主推，第2名及以后=备选（本题分母通过者）']],
 widths=[14,8,90])
wb.save(os.path.join(ATT,'附件03_商务条款评审规则.xlsx'))

# ============ 附件04 现有主供与渠道背景 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道与库存背景'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 Q4备货背景（渠道需求与现有库存）')
put_table(ws,r,['项目','数值','说明'],
 [['Q4三渠道FW-80需求','Amazon US 62万包 / Amazon EU 28万包 / 独立站+TikTok 30万包','合计120万包，与附件01一致'],
  ['现有库存','杭州仓18万包+FBA美西12万包+FBA欧洲8万包','合计38万包'],
  ['库存可覆盖','约35天','备货缺口82万包+安全库存30万包=112万→取120万'],
  ['现有供应商','SUP-W1洁柔日化2024-2025年供货','2025年实际采购86万包，账期60天执行良好'],
  ['渠道约束','TikTok Shop需15天内到仓','墨西哥DDP路线需评估跨境段时效']],
 widths=[18,50,60])
wb.save(os.path.join(ATT,'附件04_渠道需求与库存背景.xlsx'))

# ============ 附件05 供应商资质台账 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='资质与履约台账'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 供应商资质与履约记录台账（截至2025-10-31）')
put_table(ws,r,['编码','名称','产能(月产包)','证书体系','质量评级','近12月OTIF(%)','批次合格率(%)','合作记录','风险提示'],
 [[s['code'],s['name'],{'SUP-W1':'150,000','SUP-W2':'180,000','SUP-W3':'140,000'}[s['code']],
   {'SUP-W1':'ISO9001,ISO13485(医护级车间)','SUP-W2':'ISO9001,SEDES','SUP-W3':'ISO9001,FSC'}[s['code']],
   s['rating'],s['otif'],{'SUP-W1':'99.4','SUP-W2':'98.8','SUP-W3':'99.0'}[s['code']],
   {'SUP-W1':'现有主供,2024-2025连续供货','SUP-W2':'2025-03样品单3万包','SUP-W3':'2025-08样品单2万包'}[s['code']],
   {'SUP-W1':'价格高位;旺季加价5%偏高','SUP-W2':'MOQ 70万包超备货量一半;AQL4.0偏宽','SUP-W3':'交期75天偏长;账期仅30天;单验'}[s['code']]] for s in SUP],
 widths=[9,12,12,26,8,11,11,30,34])
wb.save(os.path.join(ATT,'附件05_供应商资质与履约台账.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='比较结论总表'
r=sheet_title(ws,'棉朵BloomBaby · 供应商商务条款比较报告（FW-80 Q4备货 · 基准日2025-11-01 · 规则依据附件03）')
rank_map={s['code']:i+1 for i,s in enumerate(passed)}
all_sorted=sorted(SUP,key=lambda x:(x['gate'] is not None, rank_map.get(x['code'],99)))
concl={'SUP-W3':'主推：DDP口径TCO最低$1,541,554+总分77.25；完税到仓价$1.28看似最高但关税杂费全包后最优',
       'SUP-W1':'备选：现有主供质量最优(评级A)，但中国FOB经25%关税+运费+保险换算DDP后$1.52424/包成本最高',
       'SUP-W2':'落选HT-02：MOQ 700,000包>上限600,000包（备货量50%），AQL4.0偏宽'}
put_table(ws,r,['排名','供应商','产地','报价口径','门槛判定','首个未过门槛','DDP单价(USD/包)','TCO(USD)',
                '加权总分','推荐等级','核心结论'],
 [['—' if s['gate'] else rank_map[s['code']],s['code']+' '+s['name'],s['city']+' '+s['country'],s['terms'],
   '未通过' if s['gate'] else '通过',GATE_NAME[s['gate']] if s['gate'] else '—',s['ddp_unit'],
   round(s['tco'],2),'—' if s['gate'] else s['score'],
   '落选' if s['gate'] else ('主推' if rank_map[s['code']]==1 else '备选'),concl[s['code']]] for s in all_sorted],
 widths=[7,16,9,8,9,22,14,14,10,8,60])
ws.cell(r+5,1,'分母=3家；通过2家(SUP-W1/W3)，落选1家(SUP-W2)；TCO保留2位小数USD/年；总分=0.30C1+0.15C2+0.20C3+0.20C4+0.15C5。').font=NOTE_FONT

ws=wb.create_sheet('DDP换算与TCO明细')
r=sheet_title(ws,'棉朵BloomBaby · DDP换算与TCO测算明细（USD，公式见附件03）')
put_table(ws,r,['供应商','报价口径','原始报价(USD/包)','DDP单价(USD/包)','DDP总额','旺季加价','资金占用','质量赔付','返利','TCO合计'],
 [[s['code']+' '+s['name'],s['terms'],s['price'],s['ddp_unit'],s['ddp_total'],s['peak_add'],
   s['fund'],s['defect'],s['rebate'],s['tco']] for s in sorted(SUP,key=lambda x:x['tco'])],
 widths=[16,8,14,14,14,12,12,12,12,14])
ws.cell(r+5,1,'DDP换算示例：SUP-W1(FOB $1.02)= (1.02+0.18)×1.25+1.02×1.2%+0.012 = $1.52424/包；SUP-W2(CIF $1.15)=1.15×1.15+0.012=$1.3345/包；SUP-W3(DDP $1.28)=直读$1.28/包。').font=NOTE_FONT

ws=wb.create_sheet('门槛判定与归因')
r=sheet_title(ws,'棉朵BloomBaby · HT-01~05门槛判定与落选归因（按序归因，分母=3家）')
put_table(ws,r,['供应商','HT-01账期','HT-02 MOQ','HT-03旺季保障','HT-04质量条款','HT-05预付','首个未过门槛','结论'],
 [[s['code']+' '+s['name'],f"{s['days']}天",f"{s['moq']:,}包",f"{s['peak_cap']*100:.0f}%",s['aql'],
   f"{s['prepay']*100:.0f}%",GATE_NAME[s['gate']] if s['gate'] else '全部通过','落选' if s['gate'] else '进入评分'] for s in SUP],
 widths=[16,10,12,12,10,10,26,10])
ws.cell(r+5,1,'归因统计：HT-02 MOQ超上限=1家(SUP-W2，700,000>600,000)；HT-01/03/04/05归因=0；通过=2家。合计=落选1+通过2=3家，守恒。').font=NOTE_FONT

ws=wb.create_sheet('评分明细')
r=sheet_title(ws,'棉朵BloomBaby · C1~C5评分明细（仅通过门槛者，权重30/15/20/20/15）')
put_table(ws,r,['供应商','C1到岸成本(30%)','C2账期(15%)','C3质量履约(20%)','C4交期与旺季(20%)','C5商务灵活(15%)','加权总分','排名'],
 [[s['code']+' '+s['name'],s['c']['c1'],s['c']['c2'],s['c']['c3'],s['c']['c4'],s['c']['c5'],s['score'],i]
  for i,s in enumerate(passed,1)], widths=[16,16,11,14,16,14,11,8])
ws.cell(r+4,1,'C1基准=最低TCO SUP-W3 $1,541,554.30；C4=W1交期45天→100+旺季120%→100=100，W3交期75天→60+旺季110%→85=72.5；C5=W1返利3%→100+附加5%→40=70，W3返利2%→70+附加0%→100=85。').font=NOTE_FONT

ws=wb.create_sheet('比较结论与建议')
r=sheet_title(ws,'棉朵BloomBaby · 比较结论与采购建议')
texts=[
 '一、评估结论',
 '对3家供应商按附件03规则执行HT-01~05门槛判定与C1~C5评分：通过2家(SUP-W1洁柔日化/SUP-W3蒙特雷纸品)，落选1家(SUP-W2蓝月湿巾，MOQ 700,000包超上限600,000包)。',
 '二、推荐排序',
 '第1名 主推=SUP-W3蒙特雷纸品(77.25分)：DDP到岸单价$1.28看似最高，但换算口径下TCO最低$1,541,554/年；完税到仓价含关税/杂费/运输/保险全包，规避25%对华关税与汇率波动；旺季附加费0%。',
 '第2名 备选=SUP-W1洁柔日化(68.80分)：现有主供质量最优(评级A、双验、批次合格率99.4%)，但FOB经关税运费保险换算DDP $1.52424/包为三家最高，TCO $1,868,871/年；旺季加价5%为三家最高。',
 '三、口径换算关键结论',
 '报价单价排序≠成本排序：FOB $1.02<CIF $1.15<DDP $1.28，但DDP到岸口径W3 $1.28<W2 $1.3345<W1 $1.52424；中国供应商25%关税+运费$0.18/包+保险使FOB优势完全反转——这正是本次比较必须统一DDP口径的原因。',
 '四、风险提示与落地建议',
 '①SUP-W3交期75天偏长、账期仅30天、MOQ 500,000包接近采购量42%——建议首批按MOQ下单500,000包验证75天交期与DDP履约，达标后追加至120万包；',
 '②SUP-W1保留30%份额对冲墨西哥产能与跨境时效风险，同时作为质量兜底；',
 '③SUP-W2 MOQ 700,000包超本次备货量50%上限，若Q1常规订单可合并下单至70万包可重启评估；其AQL 4.0偏宽需收紧至2.5再议；',
 '④TikTok Shop渠道15天到仓要求需在合同中约定分仓直发或中转方案，与75天总交期匹配。',
 '五、决策口径',
 '全部数字可由附件01~05按附件03规则独立复算；TCO为预期口径，实际结算以合同履约为准；旺季加价基数=供应商原始报价总额。',
]
for i,t in enumerate(texts):
    c=ws.cell(r+i,1,t); c.font=TITLE_FONT if i==0 else NOTE_FONT; c.alignment=WRAP
    ws.merge_cells(start_row=r+i,start_column=1,end_row=r+i,end_column=8)
    ws.row_dimensions[r+i].height=28 if len(t)>60 else 18
wb.save(os.path.join(DEL,'供应商商务条款比较报告.xlsx'))

# ============ derived.json ============
derived={
 'total_qty':QTY,'total_cbm':TOTAL_CBM,'peak_share':PEAK_SHARE,'moq_limit':MOQ_LIMIT,
 'suppliers':{s['code']:{'name':s['name'],'terms':s['terms'],'price':s['price'],'ddp_unit':s['ddp_unit'],
    'ddp_total':s['ddp_total'],'quote_total':s['quote_total'],'peak_add':s['peak_add'],'fund':s['fund'],
    'rebate':s['rebate'],'defect':s['defect'],'tco':s['tco'],'gate':s['gate'],'score':s.get('score')} for s in SUP},
 'passed':[s['code'] for s in passed],
 'ranking':[{'code':s['code'],'name':s['name'],'score':s['score'],'tco':s['tco']} for s in passed],
 'main':'SUP-W3','alt':['SUP-W1'],'gate_fail':{'SUP-W2':'HT-02'},
 'tco_w1_vs_w3':round([x for x in SUP if x['code']=='SUP-W1'][0]['tco']-[x for x in SUP if x['code']=='SUP-W3'][0]['tco'],2),
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
for s in SUP:
    print(s['code'],s['name'],s['terms'],'price',s['price'],'ddp',s['ddp_unit'],'tco',s['tco'],'gate',s['gate'],'score',s.get('score'))
print('saving W3 vs W1:',derived['tco_w1_vs_w3'])
