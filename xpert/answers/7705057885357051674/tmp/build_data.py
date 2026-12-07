#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057885357051674 · 业务实验与因果评估工作流/定义业务实验假设
场景：棉朵BloomBaby Q4业务实验池假设定义。10项候选（捆绑/订阅/达人券/会员/
套装/佣金/容量装/以旧换新/本地化/首单折扣），门禁G1~G5+ICE评分+样本量可行性。
产出：attachments 5份 + deliverables 1份 + derived.json
"""
import json, os, math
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
    ws.cell(2,1,'口径说明见各表头行与规则附件；基准日2025-11-01；判定规则见附件01 HB-01~09。').font=NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)) and not isinstance(v,bool): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

Z2=7.84
def n_prop(p1,mde):
    p2=p1*(1+mde); d=p2-p1
    return math.ceil(Z2*(p1*(1-p1)+p2*(1-p2))/(d*d)),p2
def n_cont(sd,delta): return math.ceil(2*sd*sd*Z2/(delta*delta))

# ============ 候选实验 ============
# 字段: id,name,channel,var_count,metric,mtype,base,sd,mde,mid(预期提升中值),window,traf,gmv,cost,I,C,E_basis
CANDS=[
 dict(id='B-01',name='NB-DB01纸尿裤"买2送1"捆绑 vs 单件价',channel='Shopify US',var=1,
      metric='会话→下单转化率',mtype='prop',base=0.042,sd=None,mde=0.12,mid=0.12,window='无季节约束',
      traf=2400,gmv=14500,cost=12,value=4,cost_note='前端改版+捆绑库存联动',guard='退款率/毛利率',
      conf='I=4(预期GMV影响$26,100∈[20k,50k));C=4(类目捆绑先例+机制清晰);E=3(12人天∈[8,14])'),
 dict(id='B-02',name='BF-150奶瓶Subscribe&Save订阅9折 vs 一次性购买',channel='Shopify US',var=1,
      metric='会话→首单转化率',mtype='prop',base=0.046,sd=None,mde=0.10,mid=0.08,window='无季节约束',
      traf=2650,gmv=6100,cost=15,value=5,guard='退款率/续订率',
      conf='预期提升中值8%<MDE10%→G2不过',
      note='订阅制需支付通道改造，成本高'),
 dict(id='B-03',name='TikTok Shop US达人专属券8% vs 无券',channel='TikTok Shop US',var=1,
      metric='直播触达→下单转化率',mtype='prop',base=0.021,sd=None,mde=0.20,mid=0.22,window='无季节约束',
      traf=5600,gmv=4200,cost=5,value=3,guard='退款率/达人履约',
      conf='I=3($12,600∈[8k,20k));C=4(达人券机制成熟,TikTok UK先例);E=4(5人天∈[4,7])'),
 dict(id='B-04',name='会员积分翻倍活动 vs 常规积分',channel='Shopify US',var=1,
      metric='会话→会员注册转化率',mtype='prop',base=0.062,sd=None,mde=0.15,mid=0.18,window='无季节约束',
      traf=1900,gmv=5200,cost=20,value=3,guard='积分负债率/退款率',
      conf='I=3($11,700);C=3(注册机制间接,忠诚度理论);E=2(20人天∈[15,25])'),
 dict(id='B-05',name='FM-02辅食机"开学季套装"(FM-02+SC-250) vs 单品',channel='Amazon EU(DE站)',var=1,
      metric='详情页→购买转化率',mtype='prop',base=0.029,sd=None,mde=0.20,mid=0.22,window='开学季2026-02~03',
      traf=3400,gmv=None,cost=10,value=3,guard='退款率/差评率',
      conf='平台不支持随机分流+开学季窗口(2026-02~03)未到→G4/G5不过'),
 dict(id='B-06',name='BS-4P床品"买床品送隔尿垫"赠品测试',channel='Amazon US',var=1,
      metric='详情页→购买转化率',mtype='prop',base=0.051,sd=None,mde=0.08,mid=0.09,window='无季节约束',
      traf=640,gmv=None,cost=6,value=3,guard='退款率/赠品成本',
      conf='平台不支持随机分流→G5不过;且样本量148天远超21天上限'),
 dict(id='B-07',name='FW-80湿巾大容量500抽装 vs 80抽标准装(同价$12.9)',channel='Shopify US',var=1,
      metric='会话→下单转化率',mtype='prop',base=0.044,sd=None,mde=0.12,mid=0.13,window='无季节约束',
      traf=3200,gmv=7800,cost=6,value=3,guard='退款率/毛利率',
      conf='I=3($14,040);C=4(容量升级机制清晰,类目先例);E=4(6人天∈[4,7])'),
 dict(id='B-08',name='CS-200安全座椅"以旧换新抵扣$20"+回收流程 vs 标准价',channel='Shopify US',var=2,
      metric='会话→下单转化率',mtype='prop',base=0.038,sd=None,mde=0.12,mid=0.10,window='无季节约束',
      traf=1800,gmv=5400,cost=25,value=4,guard='退款率/二手品合规',
      conf='自变量数=2(抵扣力度+回收流程)→G1单变量不过'),
 dict(id='B-09',name='Mercado Libre MX西语本地化详情页 vs 英文页',channel='Mercado Libre MX',var=1,
      metric='商品页→购买转化率',mtype='prop',base=0.016,sd=None,mde=0.25,mid=0.28,window='无季节约束',
      traf=1150,gmv=None,cost=14,value=3,guard='退款率/本地支付成功率',
      conf='平台不支持随机分流→G5不过'),
 dict(id='B-10',name='SC-250吸管杯"首单立减$2" vs 原价',channel='Shopify US',var=1,
      metric='会话→下单转化率',mtype='prop',base=0.052,sd=None,mde=0.12,mid=0.13,window='无季节约束',
      traf=2200,gmv=7200,cost=7,value=3,guard='退款率/毛利率',
      conf='I=3($12,960);C=4(价格折扣机制成熟,类目先例);E=4(7人天∈[4,7])'),
]

# ICE评分分档
def score_I(gmv_impact):
    if gmv_impact is None: return None
    if gmv_impact>=50000: return 5
    if gmv_impact>=20000: return 4
    if gmv_impact>=8000: return 3
    if gmv_impact>=3000: return 2
    return 1
def score_E(cost):
    if cost<=3: return 5
    if cost<=7: return 4
    if cost<=14: return 3
    if cost<=25: return 2
    return 1
# C分从conf文本解析（手工指定）
C_MAP={'B-01':4,'B-03':4,'B-04':3,'B-07':4,'B-10':4}

PLATFORM={'Shopify US':True,'TikTok Shop US':True,'Amazon US':False,'Amazon EU(DE站)':False,'Mercado Libre MX':False}

for e in CANDS:
    e['gmv_impact']=round(e['gmv']*e['mde']*15) if e['gmv'] else None
    e['platform_ok']=PLATFORM[e['channel']]
    # 门禁（先判，门禁不过不参与评分 HB-08）
    gates=[]
    if e['var']!=1: gates.append('G1')
    if e['mid']<e['mde']: gates.append('G2')
    if e['window']!='无季节约束':
        gates.append('G4')  # 季节窗口未到(2026-02~03 vs 基准2025-11-01)
    if not e['platform_ok']: gates.append('G5')
    e['gates']=gates
    # 样本量
    if e['mtype']=='prop':
        n,p2=n_prop(e['base'],e['mde']); e['n_var']=n; e['total_n']=2*n; e['p2']=round(p2,6)
    else:
        n=n_cont(e['sd'],e['mde']); e['n_var']=n; e['total_n']=2*n
    e['days_raw']=math.ceil(e['total_n']/e['traf']); e['days']=max(7,e['days_raw'])
    e['sample_ok']=e['days']<=21
    # ICE评分（仅门禁通过者参与）
    if not gates:
        e['I']=score_I(e['gmv_impact']); e['E']=score_E(e['cost']); e['C']=C_MAP.get(e['id'])
        e['ice']=round(0.4*e['I']+0.4*e['C']+0.2*e['E'],2) if e['C'] is not None else None
    else:
        e['I']=e['C']=e['E']=e['ice']=None
    # 结论
    if gates:
        e['verdict']='不予立项'
        e['verdict_why']='+'.join(gates)+'门禁不过'
    elif not e['sample_ok']:
        e['verdict']='暂缓'
        e['verdict_why']=f'样本量不可行(周期{e["days"]}天>21天)'
    elif e['ice']>=3.5:
        e['verdict']='立项'
        e['verdict_why']=f'ICE={e["ice"]}≥3.5且周期{e["days"]}天可行'
    elif e['ice']>=3.0:
        e['verdict']='暂缓'
        e['verdict_why']=f'ICE={e["ice"]}∈[3.0,3.5)'
    else:
        e['verdict']='不予立项'
        e['verdict_why']=f'ICE={e["ice"]}<3.0'

for e in CANDS: print(e['id'],e['verdict'],e.get('ice'),e['days'],e['gates'])

# ============ 附件01 假设质量标准 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='假设质量标准'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 业务实验假设质量标准与评分规则（HB-01~09，2025-10-31版）')
put_table(ws,r,['规则编号','规则名称','规则内容'],
 [['HB-01','假设陈述三要素','每条假设须含：自变量（唯一可操纵因素）、因变量（可观测业务指标）、作用机制（"因为Z"的因果解释）；缺机制说明的假设不予立项'],
  ['HB-02','主指标定义','主指标须唯一、可量化、给出口径与分母；比例型指标须给基线值与MDE；连续型指标须给均值/标准差/绝对MDE'],
  ['HB-03','护栏指标','每条假设至少1个护栏指标（退款率/毛利率/差评率/退货率/积分负债率），并给出劣化判定阈值'],
  ['HB-04','MDE门槛','主指标MDE=相对提升≥10%（连续型为业务可接受绝对差）；候选预期提升中值低于MDE的，不予立项'],
  ['HB-05','样本量与周期','按两比例z检验公式n=⌈7.84×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉（连续型n=⌈2σ²×7.84/δ²⌉），p2=p1×(1+MDE)；总样本=2n；周期=⌈总样本÷日均合格流量⌉，下限7天上限21天；>21天判样本量不可行'],
  ['HB-06','单变量原则','每个实验只允许改变1个自变量；同时改价格+规格+页面等多变量假设不予立项，应拆分'],
  ['HB-07','ICE评分','三维各1-5分：I影响面=预期GMV影响（≥50k→5、20-50k→4、8-20k→3、3-8k→2、<3k→1，预期GMV影响=日均GMV×MDE×15天）；C置信度=机制证据强度（5=本品牌同指标已验证/4=同渠道类目先例+机制清晰/3=机制合理无直接证据/2=机制不确定/1=纯假设）；E执行成本=人天（≤3→5、4-7→4、8-14→3、15-25→2、>25→1）。综合分=0.4I+0.4C+0.2E，保留2位小数'],
  ['HB-08','前置门禁','五道门禁：G1单变量（HB-06）、G2预期提升中值≥MDE（HB-04）、G3非重复实验（与附件04台账同渠道同页面同自变量即不予立项）、G4窗口匹配（季节性实验须在对应销售窗口前30天内启动验证）、G5平台能力（须支持随机分流，见附件05）；门禁不过者不参与评分直接不予立项'],
  ['HB-09','分档与排序','综合分≥3.50立项、3.00-3.49暂缓、<3.00不予立项；另：门禁不过→不予立项；样本量不可行（周期>21天）→暂缓（待调整MDE/流量）。排序=综合分降序，同分按预期GMV影响降序再按成本人天升序']],
 widths=[10,18,100])
wb.save(os.path.join(ATT,'附件01_实验假设质量标准与评分规则.xlsx'))

# ============ 附件02 候选实验清单 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='候选实验清单'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 Q4候选业务实验清单（10项 · 业务方提交）')
hdr=['实验编号','实验名称','渠道/站点','自变量数','主指标','指标类型','基线值','MDE','预期提升中值','季节窗口','护栏指标','实现成本(人天)','提出部门','备注']
rows=[]
for e in CANDS:
    base_s=f"{e['base']*100:.1f}%" if e['mtype']=='prop' else f"${e['base']}"
    mde_s=f"{e['mde']*100:.0f}%相对" if e['mtype']=='prop' else f"${e['mde']}绝对"
    rows.append([e['id'],e['name'],e['channel'],e['var'],e['metric'],e['mtype'],base_s,mde_s,
                 f"{e['mid']*100:.0f}%",e['window'],e['guard'],e['cost'],
                 {'B-01':'商品中心','B-02':'商品中心','B-03':'品牌营销中心','B-04':'会员运营组',
                  'B-05':'海外运营中心','B-06':'商品中心','B-07':'商品中心','B-08':'商品中心',
                  'B-09':'海外运营中心','B-10':'商品中心'}[e['id']],e.get('note','')])
put_table(ws,r,hdr,rows,widths=[9,38,15,8,20,9,10,11,11,16,18,11,12,30])
ws.cell(r+12,1,'口径：基线值为2025-10实测；MDE为业务方给定最小可检测效应（HB-04）；预期提升中值为业务方预估区间中值；日均合格流量/日均GMV/置信度依据见附件03。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件02_候选实验清单.xlsx'))

# ============ 附件03 流量基线与置信度依据 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='流量与置信度'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 分渠道日均合格流量/GMV与置信度依据（2025-10实测）')
hdr=['实验编号','渠道/站点','目标页面/人群','日均合格流量','日均GMV(USD)','置信度依据','流量口径']
t03=[
 ['B-01','Shopify US','NB-DB01捆绑专属落地页','2,400','14,500','纸尿裤类目捆绑装先例（2025-06 NB-DB01+FW-80组合装测试转化+6%）；机制=单价门槛降低拉动件数','捆绑页日均会话，剔除品牌词与重复访客'],
 ['B-02','Shopify US','BF-150商品页','2,650','6,100','订阅制在母婴品类渗透率低（行业报告<8%），机制依赖持续复购未验证','BF-150 PDP日均会话'],
 ['B-03','TikTok Shop US','达人直播间商品卡','5,600','4,200','TikTok Shop UK达人专属券10%实验（EXP-2025-09-06）显著为负→机制在UK不成立，US需独立验证','挂车达人直播日均触达（去重）'],
 ['B-04','Shopify US','会员注册落地页','1,900','5,200','积分激励对注册转化的拉动缺乏本品牌证据，忠诚度理论间接','会员落地页日均会话'],
 ['B-05','Amazon EU(DE站)','FM-02商品详情页','3,400','—','开学季(2026-02~03)辅食机需求确定性高，但平台不支持随机分流','PDP日均会话(Business Reports)'],
 ['B-06','Amazon US','BS-4P商品详情页','640','—','床品赠品测试先例弱；平台不支持随机分流；PDP流量低','PDP日均会话(Business Reports)'],
 ['B-07','Shopify US','FW-80商品页','3,200','7,800','大容量装在消耗品类目有先例（NB-DB02大包装测试转化+4%）；机制=单位成本下降','FW-80 PDP日均会话'],
 ['B-08','Shopify US','CS-200商品页','1,800','5,400','以旧换新模式在母婴高客单品类未验证；二手品合规风险','CS-200 PDP日均会话'],
 ['B-09','Mercado Libre MX','NB-DB01西语详情页','1,150','—','西语本地化对转化的提升缺乏本品牌证据；平台不支持随机分流','西语页日均商品页访问'],
 ['B-10','Shopify US','SC-250商品页','2,200','7,200','价格折扣机制成熟；类目首单折扣先例（EXP-2025-08-03 BF-150首单9折不显著→折扣力度需足够）','SC-250 PDP日均会话'],
]
put_table(ws,r,hdr,t03,widths=[9,15,24,13,12,64,36])
wb.save(os.path.join(ATT,'附件03_流量基线与置信度依据.xlsx'))

# ============ 附件04 历史实验台账 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史实验台账'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 历史实验台账（2025年已完结6项，G3重复判定依据）')
put_table(ws,r,['实验编号','渠道/站点','实验内容','主指标','结果','备注'],
 [['EXP-2025-05-02','TikTok Shop US','直播间限时红包','直播→下单CVR','显著为正(+12%相对)','达人侧配合度高'],
  ['EXP-2025-06-03','Shopify US','满$80赠收纳盒','客单价AOV','不显著','赠品未拉动AOV'],
  ['EXP-2025-08-03','Shopify US','BF-150奶瓶首单9折','会话→下单CVR','不显著(+3%相对)','折扣力度不足'],
  ['EXP-2025-09-06','TikTok Shop UK','达人专属券10%','直播→下单CVR','显著为负(-8%相对)','券后利润被侵蚀'],
  ['EXP-2025-10-08','Shopify US','消耗品类目免邮门槛$59→$49','会话→支付CVR','统计显著但业务未达标→不放量','AOV显著下降'],
  ['EXP-2025-07-04','Amazon US','NB-DB01价格带观测对照','详情页→购买CVR','观测设计(非随机)','仅作参考']],
 widths=[14,15,34,20,26,26])
ws.cell(r+8,1,'说明：G3重复判定=与本台账"同渠道+同页面+同自变量"即判重复；EXP-2025-07-04为Amazon观测对照非随机实验。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件04_历史实验台账.xlsx'))

# ============ 附件05 平台能力与排期约束 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='平台能力'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 实验平台能力与排期约束（2025-10-31版）')
put_table(ws,r,['渠道/站点','是否支持随机分流','分流粒度','说明'],
 [['Shopify US（独立站）','支持','访客级(cookie+用户ID)','可用Shopify实验app按访客随机分流'],
  ['Shopify EU（独立站）','支持','访客级','同Shopify US'],
  ['TikTok Shop US','支持','用户级','需达人侧配合打实验标记'],
  ['Amazon US','不支持','—','PDP不开放流量随机分流，仅分时段观测'],
  ['Amazon EU(DE站)','不支持','—','同Amazon US'],
  ['Mercado Libre MX','不支持','—','不支持买家侧随机分流']],
 widths=[20,12,16,60])
ws.cell(r+8,1,'二、排期约束').font=Font(bold=True); r+=1
put_table(ws,r,['约束项','内容'],
 [['同渠道并发上限','Shopify US≤2、Shopify EU≤2、TikTok Shop US≤1、Amazon US≤2、Amazon EU≤2、Mercado Libre MX≤1'],
  ['冻结窗口','双11(11-08~11-21)、黑五(11-28~12-02)、圣诞(12-15~25)价格与促销类实验冻结'],
  ['建议测算窗口','2025-11-22~12-06（15天）或2025-12-28~2026-01-10'],
  ['季节窗口','开学季2026-02~03、圣诞2025-12-15~25、年货节2026-01-10~02-17；季节性实验须在对应销售窗口前30天内启动验证']],
 widths=[18,110])
wb.save(os.path.join(ATT,'附件05_实验平台能力与排期约束.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
# Sheet1 假设总览
ws=wb.active; ws.title='假设总览'
r=sheet_title(ws,'棉朵BloomBaby · Q4业务实验假设清单（基准日2025-11-01）')
order=sorted(CANDS,key=lambda e:(-(e['ice'] or 0), -(e['gmv_impact'] or 0), e['cost']))
put_table(ws,r,['排名','实验编号','实验','渠道','综合分','I','C','E','门禁','样本量可行性','周期(天)','结论'],
 [[i+1,e['id'],e['name'],e['channel'],
   (e['ice'] if e['ice'] is not None else '—'),
   (e['I'] if e['I'] is not None else '—'),
   (e['C'] if e['C'] is not None else '—'),
   (e['E'] if e['E'] is not None else '—'),
   ('通过' if not e['gates'] else '+'.join(e['gates'])+'不过'),
   ('可行' if e['sample_ok'] else f'不可行({e["days"]}天)'),
   (e['days'] if e['platform_ok'] else '—'),
   e['verdict']]
  for i,e in enumerate(order)],
 widths=[6,9,40,15,9,6,6,6,16,14,9,10])

# Sheet2 逐候选判定明细
ws=wb.create_sheet('逐候选判定明细')
r=sheet_title(ws,'棉朵BloomBaby · 逐候选判定明细（门禁/评分/样本量/结论）')
lines=[]
GATE_TXT={'G1':'G1单变量(自变量数=2)','G4':'G4季节窗口(2026-02~03)未到','G5':'G5平台不支持随机分流'}
for e in CANDS:
    gt=[]
    for g in e['gates']:
        if g=='G2': gt.append(f"G2预期提升中值{e['mid']*100:.0f}%<MDE{e['mde']*100:.0f}%")
        else: gt.append(GATE_TXT[g])
    gate_txt='；'.join(gt) or '全部通过'
    if e['mtype']=='prop':
        sv=f"p1={e['base']*100:.1f}%,MDE={e['mde']*100:.0f}%→p2={e['p2']*100:.3f}%,n={e['n_var']:,}/变体,总{e['total_n']:,}"
    else:
        sv=f"连续型,n={e['n_var']:,}/变体"
    lines.append([e['id'],e['name'],gate_txt,
                  (f"I={e['I']}/C={e['C']}/E={e['E']}→{e['ice']}" if e['ice'] is not None else '—'),
                  sv,e['traf'],e['days'],e['verdict'],e['verdict_why']])
put_table(ws,r,['实验编号','实验','门禁判定','ICE评分','样本量测算','日均合格流量','周期(天)','结论','判定依据'],lines,
          widths=[9,36,40,20,52,12,9,10,30])

# Sheet3 实验假设书（立项3条）
ws=wb.create_sheet('实验假设书')
r=sheet_title(ws,'棉朵BloomBaby · 实验假设书（立项3条 · 按排序）')
books=[
 ['B-07','FW-80湿巾大容量500抽装 vs 80抽标准装',
  '若FW-80推出500抽大容量装（同价$12.9）则会话→下单转化率提升，因为单位抽数成本下降增强性价比感知',
  '自变量=产品规格（500抽 vs 80抽）；因变量=会话→下单转化率；机制=单位成本下降→性价比感知↑→转化↑',
  '主指标=会话→下单CVR（基线4.4%，MDE=12%相对）；护栏=退款率/毛利率（劣化阈值：退款率相对升幅>20%、毛利率下降>3%）',
  '样本量n=25,005/变体、总50,010；周期=⌈50,010/3,200⌉=16天；ICE=3.60（I3/C4/E4）'],
 ['B-10','SC-250吸管杯"首单立减$2" vs 原价',
  '若SC-250对新客首单立减$2则会话→下单转化率提升，因为价格门槛降低拉动首单决策',
  '自变量=首单价格（$12.9-$2=$10.9 vs $12.9）；因变量=会话→下单转化率；机制=价格弹性→首单转化↑',
  '主指标=会话→下单CVR（基线5.2%，MDE=12%相对）；护栏=退款率/毛利率（退款率升幅>20%、毛利率下降>3%判劣化）',
  '样本量n=20,970/变体、总41,940；周期=⌈41,940/2,200⌉=20天；ICE=3.60（I3/C4/E4）'],
 ['B-03','TikTok Shop US达人专属券8% vs 无券',
  '若TikTok Shop US达人直播挂8%专属券则直播触达→下单转化率提升，因为专属感与即时优惠叠加驱动冲动下单',
  '自变量=是否挂达人专属券（8% vs 无）；因变量=直播触达→下单转化率；机制=专属优惠→紧迫感→转化↑',
  '主指标=直播触达→下单CVR（基线2.1%，MDE=20%相对）；护栏=退款率/达人履约（退款率升幅>20%判劣化）',
  '样本量n=20,056/变体、总40,112；周期=⌈40,112/5,600⌉=8天；ICE=3.60（I3/C4/E4）'],
]
put_table(ws,r,['排名','实验编号','实验假设','假设陈述（若X则Y因为Z）','自变量/因变量/机制','主指标与护栏','样本量与周期/ICE'],books,
          widths=[6,9,26,52,44,56,40])

# Sheet4 排期建议
ws=wb.create_sheet('排期建议')
r=sheet_title(ws,'棉朵BloomBaby · 实验排期建议')
put_table(ws,r,['批次','实验','周期','建议窗口','并发核对','说明'],
 [['第一批','B-07(16天)+B-03(8天)','16天/8天','2025-11-22~12-06或12-28~2026-01-10','Shopify US仅B-07一项、TikTok US仅B-03一项，均未超并发上限','B-07与B-03不同渠道可并行'],
  ['第二批','B-10(20天)','20天','2025-12-28~2026-01-10','Shopify US B-07结束后接续，或与B-07错开（同渠道并发≤2可同时在线）','B-10周期贴近上限，建议排长窗口'],
  ['暂缓池','B-01(22天)','—','待调整MDE至15%→15天或扩流量至2,600/天→21天后重报','—','样本量不可行，给出两条调整路径'],
  ['不予立项','B-02(G2)/B-04(ICE2.80)/B-05(G4+G5)/B-06(G5)/B-08(G1+G2)/B-09(G5)','—','—','—','门禁不过或评分<3.0，理由见逐候选判定明细']],
 widths=[10,44,14,36,40,44])

# Sheet5 口径说明
ws=wb.create_sheet('口径说明')
r=sheet_title(ws,'棉朵BloomBaby · 口径说明')
put_table(ws,r,['口径项','说明'],
 [['假设陈述','三要素：自变量(唯一)/因变量(可观测)/机制(因为Z)（HB-01）'],
  ['主指标','唯一、可量化、给口径与分母；比例型给基线+MDE（HB-02）'],
  ['护栏指标','≥1个，给劣化阈值（退款率升幅>20%/毛利率降幅>3%等）（HB-03）'],
  ['MDE','相对提升≥10%；预期提升中值<MDE不予立项（HB-04）'],
  ['样本量','两比例z公式/连续型t公式；总样本=2n；周期=⌈总样本÷日均合格流量⌉下限7天上限21天（HB-05）'],
  ['门禁','G1单变量/G2中值≥MDE/G3非重复/G4窗口匹配/G5平台能力，不过者不予立项（HB-08）'],
  ['ICE评分','I=预期GMV影响分档、C=机制置信度、E=成本人天；综合=0.4I+0.4C+0.2E（HB-07）'],
  ['分档','≥3.5立项/3.0-3.49暂缓/<3.0不予立项；样本量不可行→暂缓（HB-09）'],
  ['排序','综合分降序→预期GMV影响降序→成本人天升序（HB-09）'],
  ['数据源','附件02候选参数、附件03流量/GMV/置信度、附件04历史台账、附件05平台能力']],
 widths=[16,110])
wb.save(os.path.join(DEL,'Q4业务实验假设清单.xlsx'))

# ============ derived.json ============
derived={'cands':[{k:e[k] for k in ('id','name','channel','var','metric','mtype','base','sd','mde','mid','window','traf','gmv','cost','gmv_impact','I','C','E','ice','n_var','total_n','days','sample_ok','platform_ok','gates','verdict','verdict_why','guard')} for e in CANDS],
        'order':[e['id'] for e in order]}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
for e in CANDS: print(e['id'],e['verdict'],'ice=',e['ice'],'days=',e['days'],'gates=',e['gates'])
print('order:',[e['id'] for e in order])
