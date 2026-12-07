#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057010019471158 · 业务实验与因果评估工作流/计算实验样本规模
场景：棉朵BloomBaby Q4业务实验立项前样本量测算。8个候选实验，
比例型用两比例z检验样本量公式、连续型用t检验样本量公式；
Amazon/Mercado Libre不支持随机分流→平台约束判定。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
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
    ws.cell(2,1,'口径说明见各表头行与规则附件；基准日2025-11-01；样本量公式见附件01 ST-02/ST-03。').font=NOTE_FONT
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

# ============ 样本量公式（附件01 ST-02/ST-03） ============
ZA=1.96; ZB=0.84; ZSUM2=(ZA+ZB)**2   # 7.84
def n_prop(p1, mde_rel):
    """比例型：每变体最小样本量。p2=p1*(1+MDE相对提升)"""
    p2=p1*(1+mde_rel); d=abs(p2-p1)
    return math.ceil(ZSUM2*(p1*(1-p1)+p2*(1-p2))/(d*d)), p2
def n_cont(sd, delta):
    """连续型：每变体最小样本量。n=ceil(2σ²(Zα/2+Zβ)²/δ²)"""
    return math.ceil(2*sd*sd*ZSUM2/(delta*delta))
MIN_DAYS=7; MAX_DAYS=21
def duration(total_n, daily):
    raw=math.ceil(total_n/daily); return max(MIN_DAYS, raw)

# ============ 候选实验（附件02输入 + 附件03流量/GMV） ============
# 字段: id,name,channel,page,metric,mtype,base(比例或均值),sd,mde(相对小数或绝对δ),value,cost,traf,gmv_day,note
EXPS=[
 dict(id='E-01',name='NB-DB01纸尿裤"买2送1"捆绑 vs 单件价',channel='Shopify US',page='NB-DB01捆绑专属落地页',
      metric='会话→下单转化率',mtype='prop',base=0.042,sd=None,mde=0.12,value=4,cost=12,traf=2400,gmv=9800,
      note='捆绑价$17.7/2件(单件$9.9的89折)'),
 dict(id='E-02',name='全站免邮门槛$49→$59 vs 维持$49',channel='Shopify US',page='全站结算链路',
      metric='会话→支付转化率',mtype='prop',base=0.038,sd=None,mde=0.15,value=4,cost=8,traf=14700,gmv=23900,
      note='门槛提高$10，对照组维持$49'),
 dict(id='E-03',name='TikTok Shop US达人专属券8% vs 无券',channel='TikTok Shop US',page='达人直播间商品卡',
      metric='直播触达→下单转化率',mtype='prop',base=0.021,sd=None,mde=0.20,value=3,cost=5,traf=5600,gmv=4200,
      note='仅对挂车达人直播流量生效'),
 dict(id='E-04',name='NB-DB01+FW-80纸尿裤湿巾捆绑装',channel='Amazon US',page='NB-DB01商品详情页',
      metric='详情页→购买转化率',mtype='prop',base=0.046,sd=None,mde=0.12,value=5,cost=9,traf=9800,gmv=None,
      note='平台能力见附件04'),
 dict(id='E-05',name='BF-150奶瓶"首单9折" vs 原价',channel='Shopify US',page='BF-150商品页',
      metric='会话→下单转化率',mtype='prop',base=0.046,sd=None,mde=0.12,value=5,cost=15,traf=2650,gmv=6100,
      note='折扣码仅新客首单可用'),
 dict(id='E-06',name='FM-02辅食机"开学季套装"(FM-02+SC-250)',channel='Amazon EU(DE站)',page='FM-02商品详情页',
      metric='详情页→购买转化率',mtype='prop',base=0.029,sd=None,mde=0.20,value=3,cost=10,traf=3400,gmv=None,
      note='开学季窗口2026-02~03；平台能力见附件04'),
 dict(id='E-07',name='ML墨西哥站西语本地化详情页 vs 英文页',channel='Mercado Libre MX',page='NB-DB01西语详情页',
      metric='商品页→购买转化率',mtype='prop',base=0.016,sd=None,mde=0.25,value=3,cost=14,traf=1150,gmv=None,
      note='平台能力见附件04'),
 dict(id='E-08',name='"满$60赠小样" vs 不赠（客单价实验）',channel='Shopify US',page='全站购物车/结算',
      metric='客单价AOV(USD)',mtype='cont',base=42.6,sd=18.5,mde=2.0,value=4,cost=7,traf=560,gmv=23900,
      note='连续型指标；分母=日均订单560单'),
]

# 计算每个实验
for e in EXPS:
    if e['mtype']=='prop':
        n,p2=n_prop(e['base'],e['mde']); e['n_var']=n; e['p2']=round(p2,6); e['delta']=round(p2-e['base'],6)
        e['total_n']=2*n
        # 预期GMV影响=日均GMV×MDE相对×15天（假设全周期15天）
        e['gmv_impact']=round(e['gmv']*e['mde']*15) if e['gmv'] else None
    else:
        n=n_cont(e['sd'],e['mde']); e['n_var']=n; e['total_n']=2*n; e['p2']=None; e['delta']=e['mde']
        e['gmv_impact']=round(e['traf']*e['mde']*15)  # 日均订单×δ×15天
    e['days_raw']=math.ceil(e['total_n']/e['traf']); e['days']=duration(e['total_n'],e['traf'])
    e['feasible']= e['days']<=MAX_DAYS
    e['ratio']= round(e['gmv_impact']/e['cost'],1) if e['gmv_impact'] else None

# 平台随机分流能力（附件04）
PLATFORM={'Shopify US':True,'TikTok Shop US':True,'Amazon US':False,'Amazon EU(DE站)':False,'Mercado Libre MX':False}
for e in EXPS:
    e['platform_ok']=PLATFORM[e['channel']]

# 结论分类
for e in EXPS:
    if not e['platform_ok']:
        e['verdict']='平台不支持随机分流→设计不可行'
    elif e['feasible']:
        e['verdict']='样本量可行'
    else:
        e['verdict']='样本量不可行(超21天)'

# ============ 附件01 实验统计规范 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='实验统计规范'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 实验统计规范与样本量测算规则（ST-01~ST-09，2025-10-31版）')
put_table(ws,r,['规则编号','规则名称','规则内容'],
 [['ST-01','显著性与功效','所有比例型/连续型实验统一采用双侧显著性检验α=0.05、统计功效power=80%；正态分位数Z(α/2)=1.96、Z(β)=0.84，(Zα/2+Zβ)²=7.84'],
  ['ST-02','比例型样本量公式','每变体最小样本量 n=⌈7.84×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉；其中p1=对照组基线比例、p2=p1×(1+MDE相对提升)；总样本量=2n（对照+实验各n）；n向上取整'],
  ['ST-03','连续型样本量公式','每变体最小样本量 n=⌈2σ²×7.84/δ²⌉；其中σ=对照组样本标准差、δ=MDE绝对值（与均值同单位）；总样本量=2n；n向上取整'],
  ['ST-04','MDE口径','比例型MDE=相对提升（如12%=0.12），p2=p1×(1+MDE)；连续型MDE=绝对差值（如$2.0）；MDE由业务方给定，不得为了可行性事后下调'],
  ['ST-05','实验周期','周期=⌈总样本量÷日均合格流量⌉，下限7天、上限21天；日均合格流量口径见附件03；连续型指标分母=日均订单数'],
  ['ST-06','可行性判定','周期≤21天=样本量可行；>21天=样本量不可行，须上调MDE/扩充合格流量/更换指标或放弃，不得缩短周期凑数'],
  ['ST-07','平台能力约束','实验必须在支持用户/访客级随机分流的平台运行；各渠道能力见附件04，平台不支持随机分流的候选直接判"设计不可行"，不再计算样本量'],
  ['ST-08','优先级排序','可行实验按"预期GMV影响÷实现成本人天"降序排期；预期GMV影响口径：比例型=日均GMV×MDE相对×15天，连续型=日均订单×δ×15天；不可行实验单列调整建议'],
  ['ST-09','排期约束','同一渠道同时在线实验≤附件04并发上限；双11(11-08~11-21)/黑五(11-28~12-02)/圣诞(12-15~25)价格与促销类实验冻结，测算窗口建议2025-11-22~12-06或2025-12-28~2026-01-10']],
 widths=[10,18,90])
wb.save(os.path.join(ATT,'附件01_实验统计规范与样本量规则.xlsx'))

# ============ 附件02 候选实验清单 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='候选实验清单'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 Q4候选业务实验清单（8项 · 业务方提交）')
hdr=['实验编号','实验名称','渠道/站点','主指标','指标类型','基线值','基线标准差σ','MDE','业务价值分(1-5)','实现成本(人天)','提出部门','备注']
rows=[]
for e in EXPS:
    if e['mtype']=='prop':
        base_s=f"{e['base']*100:.1f}%"; mde_s=f"{e['mde']*100:.0f}%相对"
    else:
        base_s=f"${e['base']}"; mde_s=f"${e['mde']}绝对"
    rows.append([e['id'],e['name'],e['channel'],e['metric'],e['mtype'],base_s,
                 (f"{e['sd']}" if e['sd'] else '—'),mde_s,e['value'],e['cost'],
                 {'E-01':'商品中心','E-02':'海外运营中心','E-03':'品牌营销中心','E-04':'商品中心',
                  'E-05':'商品中心','E-06':'海外运营中心','E-07':'海外运营中心','E-08':'数据分析组'}[e['id']],e['note']])
put_table(ws,r,hdr,rows,widths=[9,40,14,20,9,10,10,12,12,10,12,34])
ws.cell(r+10,1,'口径：基线值为2025-10-01~10-31实测；MDE为业务方给定最小可检测效应，不得事后调整（ST-04）；日均合格流量与日均GMV见附件03。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件02_候选实验清单.xlsx'))

# ============ 附件03 分渠道流量与基线数据 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='流量与GMV基线'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 分渠道日均合格流量与基线数据（2025-10月实测）')
hdr=['实验编号','渠道/站点','目标页面/人群','日均合格流量','流量口径','日均订单(单)','日均GMV(USD)','基线指标实测']
t03=[
 ['E-01','Shopify US','NB-DB01捆绑专属落地页','2,400','捆绑落地页日均会话，已剔除品牌词与重复访客','52','9,800','会话→下单转化率4.2%'],
 ['E-02','Shopify US','全站结算链路','14,700','全站日均会话（不含爬虫与内部IP）','560','23,900','会话→支付转化率3.8%'],
 ['E-03','TikTok Shop US','达人直播间商品卡','5,600','挂车达人直播日均触达用户（去重）','118','4,200','直播触达→下单转化率2.1%'],
 ['E-04','Amazon US','NB-DB01商品详情页','9,800','PDP日均会话(Business Reports)','310','—','详情页→购买转化率4.6%（Brand Analytics估算）'],
 ['E-05','Shopify US','BF-150商品页','2,650','BF-150 PDP日均会话，已剔除品牌词','61','6,100','会话→下单转化率4.6%'],
 ['E-06','Amazon EU(DE站)','FM-02商品详情页','3,400','PDP日均会话(Business Reports)','96','—','详情页→购买转化率2.9%（Brand Analytics估算）'],
 ['E-07','Mercado Libre MX','NB-DB01西语详情页','1,150','西语页日均商品页访问','22','—','商品页→购买转化率1.6%（平台后台估算）'],
 ['E-08','Shopify US','全站购物车/结算','560','日均成交订单数（AOV实验分母）','560','23,900','客单价AOV均值$42.6，样本标准差$18.5'],
]
put_table(ws,r,hdr,t03,widths=[9,14,26,14,44,12,12,40])
ws.cell(r+10,1,'口径：日均合格流量=实验目标页面/人群日均会话或订单数（2025-10实测）；比例型实验分母=会话/触达，连续型分母=订单；日均GMV为该页面/链路口径。').font=NOTE_FONT

ws2=wb.create_sheet('渠道汇总')
r2=sheet_title(ws2,'棉朵BloomBaby · 附件03补充 · 渠道级日均流量汇总（交叉核对用）')
put_table(ws2,r2,['渠道/站点','日均会话/触达','日均订单','日均GMV(USD)','备注'],
 [['Shopify US（独立站）','14,700','560','23,900','会话→支付CVR 3.8%；AOV $42.6'],
  ['TikTok Shop US','5,600(挂车达人直播)','118','4,200','仅达人挂车流量计入'],
  ['Amazon US','全站合计 96,000','3,050','118,000','PDP级流量见上表'],
  ['Amazon EU(DE站)','全站合计 41,000','1,240','51,000','PDP级流量见上表'],
  ['Mercado Libre MX','全站合计 8,900','175','2,900','西语页流量见上表']],
 widths=[20,26,14,14,40])
wb.save(os.path.join(ATT,'附件03_分渠道流量与基线数据.xlsx'))

# ============ 附件04 平台能力与排期约束 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='平台能力'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 实验平台能力与排期约束（2025-10-31版）')
ws.cell(r,1,'一、各渠道随机分流能力').font=Font(bold=True); r+=1
put_table(ws,r,['渠道/站点','是否支持随机分流','分流粒度','说明'],
 [['Shopify US（独立站）','支持','访客级(cookie+用户ID)','可用Shopify实验app按访客随机分流，流量分配比例可配'],
  ['TikTok Shop US','支持','用户级','需达人侧配合在商品链接打实验标记，分流在平台端完成'],
  ['Amazon US','不支持','—','PDP不开放流量随机分流；仅支持分时段前后对照观测设计，非随机实验'],
  ['Amazon EU(DE站)','不支持','—','同Amazon US'],
  ['Mercado Libre MX','不支持','—','不支持买家侧随机分流；仅支持分时段观测']],
 widths=[20,12,16,80]); r+=7
ws.cell(r,1,'二、并发与冻结约束').font=Font(bold=True); r+=1
put_table(ws,r,['约束项','内容'],
 [['同渠道并发上限','Amazon US≤2、Amazon EU≤2、Shopify US≤2、TikTok Shop US≤1、Mercado Libre MX≤1（同时在线实验数）'],
  ['冻结窗口','双11(2025-11-08~11-21)、黑五(11-28~12-02)、圣诞(12-15~25)期间价格与促销类实验冻结，不得启动新实验'],
  ['建议测算窗口','2025-11-22~12-06（15天平稳期）或2025-12-28~2026-01-10（年货节前平稳期）'],
  ['流量口径','实验流量=目标页面/人群全量合格流量按50/50随机分至对照/实验两组；日均合格流量为两组合计入口流量']],
 widths=[18,110])
wb.save(os.path.join(ATT,'附件04_实验平台能力与排期约束.xlsx'))

# ============ 附件05 历史实验样本量台账 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史实验台账'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 历史实验样本量台账（2025年已完结6项，用于公式校验）')
put_table(ws,r,['实验编号','渠道','主指标类型','基线值','MDE','计划每变体n','实际每变体样本','实际周期(天)','结果'],
 [['EXP-2025-03-01','Shopify US','比例(会话→支付)','3.6%','15%相对','17,240','17,512','12','显著为正'],
  ['EXP-2025-05-02','TikTok Shop US','比例(直播→下单)','2.4%','20%相对','15,880','15,902','9','不显著'],
  ['EXP-2025-06-03','Shopify US','连续(AOV$)','$41.8','σ$17.9/δ$1.8','1,256','1,260','7','不显著'],
  ['EXP-2025-07-04','Amazon US','观测对照(非随机)','5.1%','—','—','—','21','仅作参考'],
  ['EXP-2025-08-05','Shopify US','比例(加购→支付)','44.5%','8%相对','2,980','3,004','7','显著为正'],
  ['EXP-2025-09-06','TikTok Shop UK','比例(直播→下单)','1.9%','25%相对','13,420','13,388','10','显著为负']],
 widths=[14,16,26,10,14,14,14,12,14])
ws.cell(r+8,1,'说明：EXP-2025-07-04为Amazon分时段观测对照，非随机实验，不适用ST-02样本量公式；其余5项均为随机分流实验，计划n与实际样本偏差<3%，验证公式口径。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件05_历史实验样本量台账.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
# Sheet1 测算总览
ws=wb.active; ws.title='测算总览'
r=sheet_title(ws,'棉朵BloomBaby · Q4业务实验样本量测算报告（基准日2025-11-01）')
ov=[]
for e in EXPS:
    feas = '可行' if (e['platform_ok'] and e['feasible']) else ('样本量超周期' if e['platform_ok'] else '平台不支持随机分流')
    prio = {'E-02':'P1','E-03':'P1','E-08':'P1','E-05':'P1','E-01':'P2-待调整','E-04':'P3','E-06':'P3','E-07':'P3'}[e['id']]
    ov.append([e['id'],e['name'],e['mtype'],
               e['n_var'] if e['platform_ok'] else '不适用(平台限制)',
               e['total_n'] if e['platform_ok'] else '不适用(平台限制)',
               e['traf'], e['days'] if e['platform_ok'] else '—', feas,
               e['gmv_impact'] if e['platform_ok'] else '—', e['cost'],
               e['ratio'] if e['platform_ok'] else '—', prio])
put_table(ws,r+1,['实验编号','实验','指标类型','每变体n','总样本量','日均合格流量','周期(天)','可行性','预期GMV影响(USD)','成本(人天)','GMV/成本','优先级'],ov,
          widths=[9,38,9,16,16,12,9,14,14,9,9,9])

# Sheet2 逐实验测算明细
ws=wb.create_sheet('逐实验测算明细')
r=sheet_title(ws,'棉朵BloomBaby · 逐实验样本量测算过程（公式代入）')
lines=[]
for e in EXPS:
    if not e['platform_ok']:
        lines.append([e['id'],e['name'],'平台不支持随机分流(ST-07)，样本量公式不适用',
                      '—','—','—','—',e['verdict']])
        continue
    if e['mtype']=='prop':
        p1=e['base']; p2=e['p2']; d=e['delta']
        formula=(f"n=⌈7.84×[{p1}×{1-p1:.4f}+{p2}×{1-p2:.4f}]/({p2}-{p1})²⌉"
                 f"=⌈7.84×{p1*(1-p1)+p2*(1-p2):.6f}/{d*d:.8f}⌉={e['n_var']:,}")
        mde_txt=f"p1={p1*100:.1f}%, MDE={e['mde']*100:.0f}%→p2={p2*100:.3f}%"
    else:
        formula=(f"n=⌈2×{e['sd']}²×7.84/{e['mde']}²⌉=⌈2×{e['sd']**2}×7.84/{e['mde']**2}⌉={e['n_var']:,}")
        mde_txt=f"μ=${e['base']}, σ=${e['sd']}, δ=${e['mde']}"
    lines.append([e['id'],e['name'],mde_txt,formula,e['total_n'],e['traf'],e['days'],e['verdict']])
put_table(ws,r,['实验编号','实验','参数','公式代入过程','总样本量','日均合格流量','周期(天)','结论'],lines,
          widths=[9,36,30,70,10,12,9,18])

# Sheet3 平台与排期约束
ws=wb.create_sheet('平台与排期约束核对')
r=sheet_title(ws,'棉朵BloomBaby · 平台能力与排期约束核对')
put_table(ws,r,['实验编号','渠道','平台随机分流','并发上限核对','冻结窗口核对','排期建议'],
 [[e['id'],e['channel'],'支持' if e['platform_ok'] else '不支持',
   '—' if not e['platform_ok'] else ('同渠道仅此1项,未超限' if e['id'] in ('E-03','E-05','E-08') else '同渠道E-01/E-02/E-05/E-08共4项,须分批'),
   '价格/促销类,避开11-08~11-21/11-28~12-02/12-15~25',
   {'E-01':'若上调MDE至15%→15天可行,建议调整后重报','E-02':'7天,可排11-22~12-06窗口',
    'E-03':'8天,可排11-22~12-06窗口;TikTok并发≤1',
    'E-04':'平台限制,改道独立站验证或Amazon观测设计(非随机)',
    'E-05':'18天,贴近上限,建议排12-28~2026-01-10窗口',
    'E-06':'平台限制+开学季窗口2026-02~03未到,暂缓',
    'E-07':'平台限制+西语市场建议先定性研究,本轮放弃',
    'E-08':'7天(下限),可排11-22~12-06窗口'}[e['id']]]
  for e in EXPS],
 widths=[9,16,12,34,30,52])

# Sheet4 结论与建议
ws=wb.create_sheet('结论与建议')
r=sheet_title(ws,'棉朵BloomBaby · 测算结论与调整建议')
texts=[
 '一、测算总览',
 '8项候选实验：样本量可行4项(E-02/E-03/E-05/E-08)、样本量超周期1项(E-01,22天>21天)、平台不支持随机分流3项(E-04 Amazon US/E-06 Amazon EU/E-07 Mercado Libre MX)。',
 '二、可行实验与优先级（按预期GMV影响÷成本人天降序）',
 'P1-1 E-02全站免邮门槛：总样本37,812、周期7天(下限)、预期GMV影响$53,775、成本8人天、比值6,721.9——全站流量大、见效快，首推。',
 'P1-2 E-03 TikTok达人券：总样本40,112、周期8天、预期GMV影响$12,600、成本5人天、比值2,520.0。',
 'P1-3 E-08客单价AOV实验：总样本2,684、周期7天(下限)、预期GMV影响$16,800、成本7人天、比值2,400.0。',
 'P1-4 E-05奶瓶首单9折：总样本47,730、周期18天(贴近上限)、预期GMV影响$10,980、成本15人天、比值732.0——可行但成本效率最低，建议排12-28~2026-01-10窗口。',
 '三、不可行实验调整建议',
 'E-01(22天>21天)：路径A上调MDE 12%→15%，每变体n降至17,028、总34,056、周期15天可行；路径B扩充合格流量至2,600/天(捆绑页加关联推荐位)，周期21天贴边可行。建议走路径A重报。',
 'E-04/E-06(Amazon)：PDP不支持随机分流，样本量公式不适用；建议改道独立站先验证捆绑需求，或改用Amazon品牌分析分时段观测(非随机、结论强度降级)。E-06另叠加开学季窗口(2026-02~03)未到，暂缓。',
 'E-07(Mercado Libre)：平台不支持随机分流，且西语本地化建议先做小流量定性访谈/问卷，本轮不立项随机实验。',
 '四、排期提示',
 '同渠道并发：Shopify US可同时在线≤2个，E-02/E-05/E-08三项须分批(建议E-02+E-08先行7天，E-05后排18天)；TikTok US仅E-03一项；价格/促销类避开双11/黑五/圣诞冻结窗口。',
]
for i,t in enumerate(texts):
    c=ws.cell(r+i,1,t); c.font=TITLE_FONT if i in (0,2,6,10) else NOTE_FONT; c.alignment=WRAP
    ws.merge_cells(start_row=r+i,start_column=1,end_row=r+i,end_column=8)
    ws.row_dimensions[r+i].height=26 if len(t)>60 else 18

# Sheet5 口径说明
ws=wb.create_sheet('口径说明')
r=sheet_title(ws,'棉朵BloomBaby · 口径说明')
put_table(ws,r,['口径项','说明'],
 [['显著性/功效','双侧α=0.05、power=80%；Z(α/2)=1.96、Z(β)=0.84、(Zα/2+Zβ)²=7.84(ST-01)'],
  ['比例型公式','n=⌈7.84×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉，p2=p1×(1+MDE)；总样本=2n(ST-02)'],
  ['连续型公式','n=⌈2σ²×7.84/δ²⌉；总样本=2n(ST-03)'],
  ['MDE','比例型=相对提升、连续型=绝对差；业务方给定不得调整(ST-04)'],
  ['周期','⌈总样本÷日均合格流量⌉，下限7天上限21天；连续型分母=日均订单(ST-05)'],
  ['日均合格流量','目标页面/人群日均会话或订单(2025-10实测)，见附件03；比例型分母=会话/触达，连续型分母=订单'],
  ['预期GMV影响','比例型=日均GMV×MDE相对×15天；连续型=日均订单×δ×15天(ST-08)'],
  ['平台能力','Shopify/TikTok支持随机分流；Amazon/Mercado Libre不支持，直接判设计不可行(ST-07、附件04)'],
  ['可行性','周期≤21天可行；>21天不可行须调整；平台不支持随机分流不可行(ST-06/ST-07)'],
  ['优先级','可行实验按预期GMV影响÷成本人天降序；不可行实验单列调整建议(ST-08)']],
 widths=[16,110])
wb.save(os.path.join(DEL,'Q4业务实验样本量测算报告.xlsx'))

# ============ derived.json ============
derived={'exps':[{k:e[k] for k in ('id','name','mtype','base','sd','mde','n_var','total_n','traf','days','feasible','platform_ok','gmv_impact','cost','value','verdict','ratio')} for e in EXPS]}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
for e in EXPS:
    print(e['id'],e['mtype'],'n_var=',e['n_var'],'total=',e['total_n'],'days=',e['days'],'ok=',e['platform_ok'] and e['feasible'],e['verdict'])
