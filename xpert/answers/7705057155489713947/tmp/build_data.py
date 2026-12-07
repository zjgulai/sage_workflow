#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057155489713947 · 整合营销传播工作流/制定整合传播方案（B3）
场景：棉朵BloomBaby Q4（双11+黑五+圣诞）整合传播方案制定，基准日2025-11-01。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
预算/GMV/订单/流量/KPI全部由PLAN规则公式计算，保证可复算。
"""
import json, os, math
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057155489713947')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

CHAN = ['SITE','AMZ','TK','ML','SOC']
CHAN_NAME = {'SITE':'独立站','AMZ':'Amazon US','TK':'TikTok Shop US','ML':'Mercado Libre墨西哥','SOC':'社媒+EDM'}

# ============ 核心模型参数（附件01/02/03/04给定，附件05规则驱动计算） ============
PHASES = [('预热期','2025-11-01~11-07',120000),('大促期','2025-11-08~11-21',780000),
          ('返场期','2025-11-22~11-30',180000),('节日期','2025-12-01~12-31',120000)]
# 各阶段渠道GMV权重（和=1）
PHASE_W = {
 '预热期':{'SITE':0.25,'AMZ':0.15,'TK':0.30,'ML':0.10,'SOC':0.20},
 '大促期':{'SITE':0.30,'AMZ':0.25,'TK':0.25,'ML':0.10,'SOC':0.10},
 '返场期':{'SITE':0.25,'AMZ':0.25,'TK':0.20,'ML':0.15,'SOC':0.15},
 '节日期':{'SITE':0.25,'AMZ':0.25,'TK':0.20,'ML':0.15,'SOC':0.15},
}
# 渠道参数：基准GMV/AOV/会话CVR/CPC或CPM/CTR/adCVR_hist/adAOV/归因率/战略权重/种草系数
CH = {
 'SITE':dict(name='独立站',base_gmv=180000,aov=68,cvr=0.018,cpc=0.80,ctr=None,cpm=None,
             ad_cvr_h=0.030,ad_aov=62,attr=0.70,strat_w=0.30,kol_w=0.8),
 'AMZ': dict(name='Amazon US',base_gmv=160000,aov=72,cvr=0.08,cpc=2.00,ctr=None,cpm=None,
             ad_cvr_h=0.120,ad_aov=70,attr=0.80,strat_w=0.25,kol_w=1.0),
 'TK':  dict(name='TikTok Shop US',base_gmv=90000,aov=45,cvr=0.022,cpc=0.50,ctr=None,cpm=None,
             ad_cvr_h=0.040,ad_aov=42,attr=0.75,strat_w=0.25,kol_w=1.2),
 'ML':  dict(name='Mercado Libre墨西哥',base_gmv=60000,aov=38,cvr=0.035,cpc=0.60,ctr=None,cpm=None,
             ad_cvr_h=0.050,ad_aov=36,attr=0.75,strat_w=0.10,kol_w=1.1),
 'SOC': dict(name='社媒+EDM',base_gmv=50000,aov=75,cvr=0.020,cpc=None,ctr=0.015,cpm=8.0,
             ad_cvr_h=0.025,ad_aov=72,attr=0.65,strat_w=0.10,kol_w=0.9),
}
AD_BUDGET=126000; CONTENT_BUDGET=27000; KOL_BUDGET=18000; TOTAL_BUDGET=180000
Q4_CVR_UPLIFT=1.25  # 大促期广告点击→订单CVR较历史均值提升25%（PLAN-04）

# ============ 计算 ============
# 1) 渠道GMV=Σ阶段GMV×权重
ch_gmv={c:sum(g*PHASE_W[p][c] for p,_,g in PHASES) for c in CHAN}
tot_gmv=sum(ch_gmv.values())
# 2) 渠道订单=GMV÷AOV；增量=campaignGMV-baseGMV
ch_orders={c:ch_gmv[c]/CH[c]['aov'] for c in CHAN}
ch_incr_gmv={c:ch_gmv[c]-CH[c]['base_gmv'] for c in CHAN}
ch_incr_orders={c:ch_incr_gmv[c]/CH[c]['aov'] for c in CHAN}
tot_orders=sum(ch_orders.values()); tot_incr_orders=sum(ch_incr_orders.values())
# 3) Q4广告指标：adCVR=hist×1.25；ROAS=adCVR×adAOV/CPC（SOC用CPM/CTR折算CPC）
for c in CHAN:
    p=CH[c]; p['ad_cvr_q4']=p['ad_cvr_h']*Q4_CVR_UPLIFT
    if p['cpm']:
        p['cpc_eff']=p['cpm']/(1000*p['ctr'])
    else:
        p['cpc_eff']=p['cpc']
    p['roas_q4']=p['ad_cvr_q4']*p['ad_aov']/p['cpc_eff']
# 4) 广告归因增量GMV=增量GMV×归因率；效果广告费=归因增量GMV÷Q4ROAS
# 第三轮口径：Q4ROAS取附件03显示值（2位小数），不用未舍入精确级联值
for c in CHAN:
    p=CH[c]; p['attr_gmv']=ch_incr_gmv[c]*p['attr']; p['roas_used']=round(p['roas_q4'],2); p['perf_spend']=p['attr_gmv']/p['roas_used']
tot_perf=sum(p['perf_spend'] for p in CH.values())
brand_pool=AD_BUDGET-tot_perf
for c in CHAN: CH[c]['brand_spend']=brand_pool*CH[c]['strat_w']
for c in CHAN: CH[c]['ad_spend']=CH[c]['perf_spend']+CH[c]['brand_spend']
tot_ad=sum(CH[c]['ad_spend'] for c in CHAN)
# 5) 广告点击/曝光/订单
for c in CHAN:
    p=CH[c]
    if p['cpm']:
        p['ad_impr']=p['perf_spend']/p['cpm']*1000; p['ad_clicks']=p['ad_impr']*p['ctr']
    else:
        p['ad_clicks']=p['perf_spend']/p['cpc']; p['ad_impr']=None
    p['ad_orders']=p['ad_clicks']*p['ad_cvr_q4']
    p['ad_gmv']=p['ad_orders']*p['ad_aov']
# 6) 渠道总流量=总订单÷会话CVR
for c in CHAN: CH[c]['sessions']=ch_orders[c]/CH[c]['cvr']
tot_sessions=sum(CH[c]['sessions'] for c in CHAN)
# 7) 达人预算=GMV占比×种草系数归一×18K
gmv_share={c:ch_gmv[c]/tot_gmv for c in CHAN}
kol_w={c:gmv_share[c]*CH[c]['kol_w'] for c in CHAN}
kol_sum=sum(kol_w.values())
for c in CHAN: CH[c]['kol_spend']=KOL_BUDGET*kol_w[c]/kol_sum
# 8) 内容日历条数×单价
CONTENT_PLAN={ # (预热,大促,返场,节日) 条数
 'SITE':(4,8,3,4),'AMZ':(2,5,2,3),'TK':(6,10,4,5),'ML':(2,4,2,3),'SOC':(4,6,3,4)}
UNIT_COST={'SITE':200,'AMZ':350,'TK':400,'ML':300,'SOC':150}
for c in CHAN:
    CH[c]['content_n']=sum(CONTENT_PLAN[c]); CH[c]['content_cost']=CH[c]['content_n']*UNIT_COST[c]
tot_content=sum(CH[c]['content_cost'] for c in CHAN)
mobility=TOTAL_BUDGET-AD_BUDGET-tot_content-KOL_BUDGET  # 机动金=总预算-广告-制作实际-达人

print('=== 渠道GMV/订单/流量 ===')
for c in CHAN:
    p=CH[c]
    print('%s GMV=%.0f 订单=%.0f 增量GMV=%.0f 增量订单=%.0f 会话=%.0f' % (c,ch_gmv[c],ch_orders[c],ch_incr_gmv[c],ch_incr_orders[c],p['sessions']))
print('总GMV=%.0f 总订单=%.0f 增量订单=%.0f 总会话=%.0f' % (tot_gmv,tot_orders,tot_incr_orders,tot_sessions))
print('=== 广告 ===')
for c in CHAN:
    p=CH[c]
    print('%s ROAS=%.2f 归因GMV=%.0f 效果费=%.0f 品牌费=%.0f 总广告=%.0f 点击=%.0f 广告订单=%.0f' %
          (c,p['roas_q4'],p['attr_gmv'],p['perf_spend'],p['brand_spend'],p['ad_spend'],p['ad_clicks'],p['ad_orders']))
print('效果广告合计=%.0f 品牌池=%.0f 广告总计=%.0f' % (tot_perf,brand_pool,tot_ad))
print('广告归因订单合计=%.0f 增量订单合计=%.0f 自然增量=%.0f' % (sum(p['ad_orders'] for p in CH.values()),tot_incr_orders,tot_incr_orders-sum(p['ad_orders'] for p in CH.values())))
print('=== 预算 ===')
for c in CHAN: print('%s 达人=%.0f 内容=%d条/%.0f' % (c,CH[c]['kol_spend'],CH[c]['content_n'],CH[c]['content_cost']))
print('制作合计=%.0f 达人合计=%.0f 机动=%.0f 总预算校验=%.0f' % (tot_content,sum(CH[c]['kol_spend'] for c in CHAN),mobility,tot_ad+tot_content+sum(CH[c]['kol_spend'] for c in CHAN)+mobility))

# SKU份额目标（附件02）
SKU = {
 'NB-DB01':dict(name='纸尿裤日用装',role='走量款',share=0.35,price=23.99,stock=None),
 'TK-100':dict(name='早教积木100pcs',role='引流款',share=0.30,price=12.99,stock=None),
 'CS-200':dict(name='提篮式安全座椅',role='利润款',share=0.20,price=119.99,stock=2000),
 'GIFT':dict(name='新生儿礼盒(NB+BF+TK)',role='形象款',share=0.15,price=49.99,stock=None),
}
for k,v in SKU.items():
    v['gmv']=tot_gmv*v['share']; v['units']=v['gmv']/v['price']
print('=== SKU ===')
for k,v in SKU.items(): print('%s %s 份额%.0f%% GMV=%.0f 单位=%.0f %s' % (k,v['role'],v['share']*100,v['gmv'],v['units'],('库存护栏2000件→GMV上限%.0f'%(2000*119.99) if k=='CS-200' else '')))

# ============ xlsx 样式 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows_data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
        r+=1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# ---------- 附件01 传播目标与KPI ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='传播目标'
hdr=['层级','指标','目标值','口径/说明']
rows=[
 ['北极星','Q4大促总GMV','$1,200,000','2025-11-01~12-31全域（独立站+Amazon+TikTok+ML+社媒EDM）归因GMV'],
 ['一级','预热期GMV（11-01~07）','$120,000','占总目标10%，种草与券预告期'],
 ['一级','大促期GMV（11-08~21）','$780,000','占总目标65%，双11核心成交期'],
 ['一级','返场期GMV（11-22~30）','$180,000','占总目标15%，未售出召回期'],
 ['一级','节日期GMV（12-01~31）','$120,000','占总目标10%，黑五+圣诞礼盒期'],
 ['二级','总订单数','≈20,965单','总GMV÷各渠道AOV加总（渠道AOV见附件03）'],
 ['二级','增量订单数','≈11,850单','campaign GMV-基准GMV后的增量÷AOV'],
 ['二级','新客占比','≥40%','首次购买用户订单÷总订单'],
 ['三级','渠道级GMV','见附件05渠道权重','各渠道=Σ阶段GMV×阶段渠道权重'],
 ['护栏','广告ROAS','≥3.0','渠道归因GMV÷效果广告费；Q4目标ROAS=历史×1.25'],
 ['护栏','退货率','≤8%','大促期退货订单÷成交订单'],
 ['护栏','合规红线','零容忍','价格/卖点/合规声明按附件03品牌标准与传播核验结论执行'],
]
style_sheet(ws,hdr,rows,[10,26,16,60],
 '棉朵BloomBaby · 附件01 品牌传播目标与KPI（Q4整合传播，2025-11-01基准）',
 notes=['口径说明：①GMV为渠道归因GMV口径（最后点击/平台归因）；②基准GMV=无增量投放下的自然成交（附件03）；③增量GMV=campaign目标-基准GMV，由效果广告归因+自然halo构成；④阶段划分与渠道权重见附件05 PLAN-01/05。'])
wb.save(ATT/'附件01_品牌传播目标与KPI.xlsx')

# ---------- 附件02 产品组合与库存 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='产品组合'
hdr=['SKU','产品','角色','双11活动价(USD)','Q4 GMV份额目标','Q4 GMV目标','预计销量(件)','库存/约束','边际贡献说明']
sku_rows=[
 ['NB-DB01','纸尿裤日用装NB号','走量款','23.99','35%','%.0f'%SKU['NB-DB01']['gmv'],'%.0f'%SKU['NB-DB01']['units'],'现货充足','高频复购拉动新客与连带'],
 ['TK-100','早教积木100pcs','引流款','12.99','30%','%.0f'%SKU['TK-100']['gmv'],'%.0f'%SKU['TK-100']['units'],'现货充足','低客单高转化引流，直播爆款候选'],
 ['CS-200','提篮式安全座椅','利润款','119.99','20%','%.0f'%SKU['CS-200']['gmv'],'%.0f'%SKU['CS-200']['units'],'现货2000件（护栏）','高客单利润款，库存封顶GMV≈$240K'],
 ['GIFT','新生儿礼盒(NB+BF+TK)','形象款','49.99','15%','%.0f'%SKU['GIFT']['gmv'],'%.0f'%SKU['GIFT']['units'],'礼盒装配产能有限','节日送礼场景+客单价提升'],
]
style_sheet(ws,hdr,sku_rows,[9,20,9,14,12,13,12,26,40],
 '棉朵BloomBaby · 附件02 产品组合与库存（Q4角色与份额）',
 notes=['口径说明：①份额目标=该SKU Q4 GMV÷总GMV$1.2M；②预计销量=GMV÷活动价；③CS-200库存2000件×$119.99≈$240K为硬护栏，份额20%目标恰好触顶，超额需求由走量/引流款承接；④礼盒=纸尿裤日用装+防胀气奶瓶150ml+早教积木100pcs组合装。'])
wb.save(ATT/'附件02_产品组合与库存.xlsx')

# ---------- 附件03 渠道能力与成本 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道能力'
hdr=['渠道','渠道代码','基准GMV(自然)','渠道AOV','会话→订单CVR','CPC/CPM','CTR','广告点击CVR(历史)','广告归因AOV','Q4广告CVR(×1.25)','Q4目标ROAS','广告归因率','战略权重','种草系数','月内容产能']
rows=[]
CAP={ 'SITE':'30条','AMZ':'20条','TK':'25条','ML':'15条','SOC':'20条'}
for c in CHAN:
    p=CH[c]
    if p['cpc']:
        cost_str='%.2f'%p['cpc']
    else:
        cost_str='CPM$%.0f/CTR%.1f%%'%(p['cpm'],p['ctr']*100)
    ctr_str=('%.1f%%'%(p['ctr']*100)) if p['ctr'] else '—'
    rows.append([CHAN_NAME[c],c,p['base_gmv'],p['aov'],'%.1f%%'%(p['cvr']*100),
        cost_str,ctr_str,'%.1f%%'%(p['ad_cvr_h']*100),p['ad_aov'],
        '%.2f%%'%(p['ad_cvr_q4']*100),'%.2f'%p['roas_q4'],
        '%.0f%%'%(p['attr']*100),'%.0f%%'%(p['strat_w']*100),p['kol_w'],CAP[c]])
style_sheet(ws,hdr,rows,[16,10,12,10,14,13,13,12,13,11,12,10,10,10,12],
 '棉朵BloomBaby · 附件03 渠道能力与成本（历史基准+Q4大促口径）',
 notes=['口径说明：①基准GMV=无增量投放的自然成交（近90天月均×3）；②会话→订单CVR用于渠道总流量KPI；③广告点击CVR历史值×1.25=Q4大促目标CVR（大促转化提升假设）；④Q4目标ROAS=Q4广告CVR×广告归因AOV÷有效CPC（SOC渠道CPC=CPM÷(1000×CTR)）；⑤广告归因率=增量GMV中由效果广告归因的比例，余量为自然halo；⑥月内容产能为内部团队上限。'])
wb.save(ATT/'附件03_渠道能力与成本.xlsx')

# ---------- 附件04 预算与资源约束 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='预算与约束'
hdr=['约束项','数值/规则','说明']
rows=[
 ['总传播预算','$180,000','Q4整合传播总预算（2025-11-01~12-31）'],
 ['预算四项','广告126,000/内容制作27,000/达人合作18,000/机动金9,000','占比70%/15%/10%/5%；机动金=总预算-广告-制作实际-达人'],
 ['广告预算下限/上限','单渠道≥10%且≤40%广告预算','超出须迭代调整并说明'],
 ['内容制作单价','SITE$200/AMZ$350/TK$400/ML$300/SOC$150每条','制作预算=Σ渠道条数×单价，不超27,000上限'],
 ['达人合作预算','$18,000','按渠道GMV占比×种草系数归一分配'],
 ['冻结期','2025-11-06~12-02','价格/优惠/支付/结算表单类变更不得新启动（同CRO实验约束）'],
 ['内容审核','发布前48h合规审核','达人内容须提前5天送审；P0级违规内容一票否决'],
 ['一致性要求','价格/卖点/CTA跨渠道一致','须通过传播内容一致性核验（VC-01~10），P0清零后方可投放'],
 ['库存护栏','CS-200≤2,000件/季','安全座椅现货2000件，售罄切换预售或替代推荐'],
 ['汇率风险','ML渠道MXN价格','墨西哥比索汇率波动，MXN定价季度复核一次'],
]
style_sheet(ws,hdr,rows,[18,56,60],
 '棉朵BloomBaby · 附件04 预算与资源约束（Q4）',
 notes=['口径说明：①预算四项为硬约束，合计不得超$180,000；②机动金用于流量不及预期时的品牌广告追加与应急内容；③审核与一致性要求为投放前置条件。'])
wb.save(ATT/'附件04_预算与资源约束.xlsx')

# ---------- 附件05 方案制定规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='方案制定规则'
hdr=['规则编号','规则名称','规则内容']
plans=[
 ('PLAN-01','目标分解','北极星GMV$1.2M按阶段权重分解：预热10%/大促65%/返场15%/节日10%；渠道GMV=Σ阶段GMV×该阶段渠道权重（权重见附件01附表）；渠道订单=渠道GMV÷渠道AOV'),
 ('PLAN-02','受众分层','四层受众：T1高意向（30天加购未购）→SITE/AMZ再营销+EDM召回占35%；T2浏览未购（90天访问未加购）→TK种草+SOC内容占25%；T3新客→TK/SOC种草+AMZ关联占25%；T4老客复购→EDM会员+SITE复购占15%；各渠道须声明主攻受众层'),
 ('PLAN-03','渠道组合','必选渠道=SITE+AMZ+TK+ML（ML为本地化合规要求）；SOC/EDM为支持性渠道；每渠道须明确角色：SITE=主战场/AMZ=承接高客单/TK=种草引流/ML=本地化/SOC-EDM=留存召回'),
 ('PLAN-04','预算分配','广告预算$126K=效果广告+品牌测试金；效果广告费_i=广告归因增量GMV_i÷Q4目标ROAS_i；广告归因增量GMV_i=增量GMV_i×归因率_i；Q4目标ROAS=历史ROAS×1.25（大促CVR提升假设）；品牌测试金=广告预算-Σ效果广告费，按战略权重分配；单渠道广告合计须在[10%,40%]区间；达人预算$18K=GMV占比×种草系数归一；内容制作=Σ条数×单价≤$27K；机动金=总预算-其余三项'),
 ('PLAN-05','内容日历','四阶段内容计划：预热=新品礼盒预告+券预告+种草（18条）；大促=活动价+倒计时+直播（33条）；返场=未售出召回+库存告急（14条）；节日=礼盒+送礼场景+黑五圣诞（19条）；各阶段各渠道条数按「阶段×渠道内容分配」表执行，合计84条'),
 ('PLAN-06','KPI级联','渠道GMV→订单（÷AOV)→总流量（÷会话CVR)→广告点击（效果广告费÷CPC或CPM/CTR）→广告订单（点击×Q4广告CVR)→广告GMV（订单×广告归因AOV)；全链条须闭合可复算'),
 ('PLAN-07','风险预案','≥4类风险：流量不及预期（KPI级联值-20%触发）、合规违规（P0内容触发）、CS-200库存断货（触发预售切换）、平台政策变动/汇率波动；每类须给触发条件+应对措施+责任人'),
 ('PLAN-08','统一口径','价格/卖点/促销机制/CTA跨渠道一致，须符合双11活动价口径与品牌标准；ML渠道西语本地化；传播内容须通过一致性核验P0清零'),
 ('PLAN-09','排期约束','冻结期11-06~12-02价格/结算类变更冻结；内容发布前48h合规审核；达人内容提前5天送审；大促期内容日更节奏'),
 ('PLAN-10','交付要求','《Q4整合传播方案》含：方案总览、目标KPI分解、受众分层、渠道组合与预算分配、内容日历、KPI级联、风险预案、口径说明八部分，其中口径说明须含产品组合SKU份额/GMV/销量核算与CS-200库存护栏触顶预案；全部数字可由附件01~05按PLAN-01~10复算'),
]
style_sheet(ws,hdr,plans,[10,16,110],
 '棉朵BloomBaby · 附件05 传播方案制定规则（PLAN-01~10，Q4版）',
 notes=['口径说明：①本表为方案制定唯一规则依据；②阶段权重/渠道参数/预算约束分别见附件01/02/03/04；③PLAN-10为交付物结构要求。'])
ws2=wb.create_sheet('阶段渠道权重')
style_sheet(ws2,['阶段','周期','阶段GMV','SITE','AMZ','TK','ML','SOC','权重合计'],
 [[p,pr,g,'%d%%'%(PHASE_W[p]['SITE']*100),'%d%%'%(PHASE_W[p]['AMZ']*100),'%d%%'%(PHASE_W[p]['TK']*100),'%d%%'%(PHASE_W[p]['ML']*100),'%d%%'%(PHASE_W[p]['SOC']*100),'100%'] for p,pr,g in PHASES],
 [10,20,12,8,8,8,8,8,10],
 '棉朵BloomBaby · 附件05 阶段×渠道GMV权重表（PLAN-01）',
 notes=['口径说明：预热期种草渠道(TK/SOC)权重高；大促期成交渠道(SITE/AMZ)权重高；返场与节期ML权重上调。'])
# 阶段×渠道内容分配（PLAN-05配套唯一分配口径；数据=CONTENT_PLAN，与deliverable内容日历一致）
ws3=wb.create_sheet('阶段×渠道内容分配')
ws3.cell(1,1,'棉朵BloomBaby · 阶段×渠道内容分配表（PLAN-05配套，唯一分配口径）')
ws3.cell(2,1,'口径说明：①各格=该阶段该渠道内容条数；②各阶段合计=预热18/大促33/返场14/节日19共84条；③渠道合计SITE19/AMZ12/TK25/ML11/SOC17；④制作成本=Σ渠道条数×单价=19×$200+12×$350+25×$400+11×$300+17×$150=$23,850，与PLAN-04制作预算勾稽。')
phase_msg_a5={'预热期':'新品礼盒预告+券预告+种草','大促期':'活动价+倒计时+直播','返场期':'未售出召回+库存告急','节日期':'礼盒+送礼场景+黑五圣诞'}
for j,h in enumerate(['阶段','周期','核心信息','SITE','AMZ','TK','ML','SOC','阶段合计'],1):
    ws3.cell(4,j,h)
for i,(p,pr,g) in enumerate(PHASES):
    ws3.cell(5+i,1,p); ws3.cell(5+i,2,pr); ws3.cell(5+i,3,phase_msg_a5[p])
    for j,c in enumerate(CHAN): ws3.cell(5+i,4+j,CONTENT_PLAN[c][i])
    ws3.cell(5+i,9,sum(CONTENT_PLAN[c][i] for c in CHAN))
ws3.cell(9,1,'合计'); ws3.cell(9,2,'—'); ws3.cell(9,3,'—')
for j,c in enumerate(CHAN): ws3.cell(9,4+j,sum(CONTENT_PLAN[c]))
ws3.cell(9,9,sum(sum(CONTENT_PLAN[c]) for c in CHAN))
wb.save(ATT/'附件05_传播方案制定规则.xlsx')

# ---------- deliverable ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='方案总览'
rows=[['项目','内容'],
 ['方案名称','棉朵BloomBaby Q4整合传播方案（双11+黑五+圣诞）'],
 ['基准日','2025-11-01；覆盖周期2025-11-01~12-31'],
 ['北极星目标','Q4全域归因GMV $1,200,000（阶段：预热12万/大促78万/返场18万/节日12万）'],
 ['渠道组合','SITE主战场+AMZ高客单承接+TK种草引流+ML本地化+SOC/EDM留存召回（5渠道全选）'],
 ['预算总额','$180,000=广告126,000+内容制作23,850+达人18,000+机动12,150'],
 ['核心SKU','NB-DB01走量35%/TK-100引流30%/CS-200利润20%(库存护栏)/新生儿礼盒形象15%'],
 ['关键约束','CS-200库存2000件封顶；广告单渠道10%~40%；冻结期11-06~12-02；P0合规清零后投放'],
 ['预期产出','总订单≈20,965单、增量订单≈11,850单、广告归因订单≈9,283单、总会话需求≈%.0f'%tot_sessions],
]
style_sheet(ws,['项目','内容'],rows,[18,110],'棉朵BloomBaby · Q4整合传播方案总览',
 notes=['口径说明：全部数字由附件01~05按PLAN-01~10计算，详见后续分表。'])

ws2=wb.create_sheet('目标KPI分解')
hdr2=['阶段','周期','阶段GMV','占比','SITE','AMZ','TK','ML','SOC','阶段合计']
data2=[]
for p,pr,g in PHASES:
    row=[p,pr,'$%s'%format(int(g),','),'%.0f%%'%(g/tot_gmv*100)]
    for c in CHAN: row.append('$%s'%format(int(g*PHASE_W[p][c]),','))
    row.append('$%s'%format(int(g),','))
    data2.append(row)
data2.append(['合计','2025-11-01~12-31','$%s'%format(int(tot_gmv),','),'100%']+['$%s'%format(int(ch_gmv[c]),',') for c in CHAN]+['$%s'%format(int(tot_gmv),',')])
style_sheet(ws2,hdr2,data2,[10,20,13,8,11,11,11,11,11,13],
 '棉朵BloomBaby · Q4目标KPI分解（阶段×渠道GMV矩阵）',
 notes=['口径说明：渠道GMV=Σ阶段GMV×阶段渠道权重；合计行=各渠道全年GMV；GMV为归因口径。'])

ws3=wb.create_sheet('受众分层')
hdr3=['受众层','定义','规模假设','主攻渠道','GMV占比目标','核心触点','内容策略']
data3=[
 ['T1高意向','近30天加购未购/商品页浏览≥3次','存量池','SITE/AMZ再营销+EDM召回','35%','购物车召回/评价种草/限时券','紧迫感+信任背书'],
 ['T2浏览未购','近90天访问未加购','流量池','TK种草+SOC内容','25%','短视频测评/直播间/社媒话题','场景种草+价格锚点'],
 ['T3新客','首次访客/新注册','增量池','TK/SOC种草+AMZ关联','25%','达人开箱/信息流广告/Deal','低门槛引流款TK-100+礼盒'],
 ['T4老客复购','已购≥1次','存量池','EDM会员+SITE复购+AMZ','15%','会员专享/复购券/新品预告',' loyalty权益+纸尿裤复购周期'],
]
style_sheet(ws3,hdr3,data3,[10,34,10,26,12,30,34],
 '棉朵BloomBaby · Q4受众分层与渠道匹配（PLAN-02）',
 notes=['口径说明：①GMV占比为该受众层贡献目标，四层合计100%；②渠道主攻关系按PLAN-02映射；③T1/T4依赖CRM与再营销资产，T2/T3依赖内容种草。'])

ws4=wb.create_sheet('渠道组合与预算')
hdr4=['渠道','角色','渠道GMV','渠道订单','总会话需求','效果广告费','品牌测试金','广告合计','达人预算','内容条数','内容成本']
data4=[]
for c in CHAN:
    p=CH[c]
    data4.append([CHAN_NAME[c],{'SITE':'主战场','AMZ':'高客单承接','TK':'种草引流','ML':'本地化','SOC':'留存召回'}[c],
        '$%s'%format(int(ch_gmv[c]),','),'%.0f'%ch_orders[c],'%.0f'%p['sessions'],
        '$%s'%format(int(round(p['perf_spend'])),','),'$%s'%format(int(round(p['brand_spend'])),','),
        '$%s'%format(int(round(p['ad_spend'])),','),'$%s'%format(int(round(p['kol_spend'])),','),
        p['content_n'],'$%s'%format(p['content_cost'])])
data4.append(['合计','—','$%s'%format(int(tot_gmv),','),'%.0f'%tot_orders,'%.0f'%tot_sessions,
    '$%s'%format(int(round(tot_perf)),','),'$%s'%format(int(round(brand_pool)),','),
    '$%s'%format(int(round(tot_ad)),','),'$%s'%format(int(round(KOL_BUDGET)),','),
    sum(CH[c]['content_n'] for c in CHAN),'$%s'%tot_content])
style_sheet(ws4,hdr4,data4,[16,12,11,10,12,12,12,12,11,10,11],
 '棉朵BloomBaby · 渠道组合与预算分配（PLAN-03/04）',
 notes=['口径说明：①效果广告费=广告归因增量GMV÷Q4目标ROAS；②品牌测试金=广告预算-Σ效果广告费按战略权重分配；③达人预算=GMV占比×种草系数归一；④内容成本=条数×单价；⑤广告单渠道占比均在10%~40%区间内。'])

ws5=wb.create_sheet('内容日历')
hdr5=['阶段','周期','核心信息','SITE','AMZ','TK','ML','SOC','阶段合计']
data5=[]
phase_msg={'预热期':'新品礼盒预告+券预告+场景种草','大促期':'活动价+倒计时+直播带货','返场期':'未售出召回+库存告急','节日期':'礼盒+送礼场景+黑五圣诞'}
for i,(p,pr,g) in enumerate(PHASES):
    row=[p,pr,phase_msg[p]]
    for c in CHAN: row.append(CONTENT_PLAN[c][i])
    row.append(sum(CONTENT_PLAN[c][i] for c in CHAN))
    data5.append(row)
data5.append(['合计','—','—']+[sum(CONTENT_PLAN[c][i] for i in range(4)) for c in CHAN]+[sum(sum(CONTENT_PLAN[c]) for c in CHAN)])
style_sheet(ws5,hdr5,data5,[10,20,30,8,8,8,8,8,10],
 '棉朵BloomBaby · Q4内容日历（84条，PLAN-05）',
 notes=['口径说明：①各格=该阶段该渠道内容条数；②预热18条/大促33条/返场14条/节日19条；③大促期TK直播与AMZ Deal为主力；④所有内容须过VC-01~10一致性核验+48h合规审核。'])

ws6=wb.create_sheet('KPI级联')
hdr6=['渠道','渠道GMV','渠道订单','总会话需求','效果广告费','广告点击','广告订单','广告GMV','广告ROAS','增量订单','自然增量订单']
data6=[]
for c in CHAN:
    p=CH[c]
    nat=p['ad_orders'] # placeholder no
    data6.append([CHAN_NAME[c],'$%s'%format(int(ch_gmv[c]),','),'%.0f'%ch_orders[c],'%.0f'%p['sessions'],
        '$%s'%format(int(round(p['perf_spend'])),','),'%.0f'%p['ad_clicks'],'%.0f'%p['ad_orders'],
        '$%s'%format(int(round(p['ad_gmv'])),','),'%.2f'%p['roas_q4'],
        '%.0f'%ch_incr_orders[c],'%.0f'%(ch_incr_orders[c]-p['ad_orders'])])
data6.append(['合计','$%s'%format(int(tot_gmv),','),'%.0f'%tot_orders,'%.0f'%tot_sessions,
    '$%s'%format(int(round(tot_perf)),','),'%.0f'%sum(p['ad_clicks'] for p in CH.values()),'%.0f'%sum(p['ad_orders'] for p in CH.values()),
    '$%s'%format(int(round(sum(p['ad_gmv'] for p in CH.values())))),'—','%.0f'%tot_incr_orders,'%.0f'%(tot_incr_orders-sum(p['ad_orders'] for p in CH.values()))])
style_sheet(ws6,hdr6,data6,[16,11,10,12,12,11,10,11,10,12,14],
 '棉朵BloomBaby · KPI级联验证表（PLAN-06）',
 notes=['口径说明：①渠道GMV→订单(÷AOV)→会话(÷会话CVR)为总盘口径；②效果广告费→点击(÷CPC/CPM·CTR)→广告订单(×Q4广告CVR)→广告GMV(×广告归因AOV)为广告口径；③广告ROAS=广告GMV÷效果广告费；④自然增量订单=增量订单-广告订单（内容/品牌halo贡献）；⑤全链条闭合可复算。'])
# fix合计行ROAS
ws6.cell(ws6.max_row,9,'—')

ws7=wb.create_sheet('风险预案')
hdr7=['风险','触发条件','监测指标','应对措施','预案资源']
data7=[
 ['流量不及预期','大促期会话/订单达KPI级联值80%以下','日会话/订单/ROAS','机动金$12,150追加品牌广告+达人加投；返场期延长召回；下调节日期GMV目标','机动金+达人余量'],
 ['合规违规','传播内容命中P0红线或价格错误','发布前VC核验+48h审核','P0内容一票否决立即下架；全部内容过VC-01~10；价格统一活动价口径','审核人力+核验规则'],
 ['CS-200库存断货','安全座椅周销超350件（2000件/季护栏）','SKU周销量/库存周转','售罄切预售"11月下旬发货"或推荐TK-100/礼盒替代；广告定向收缩','预售机制+替代SKU'],
 ['平台政策变动','Amazon/TikTok算法或规则调整','平台公告/流量波动','多渠道分散降低单平台依赖；ML本地化内容备用；预算向SITE/EDM倾斜','渠道组合弹性'],
 ['汇率波动','墨西哥比索对美元波动>5%','MXN/USD汇率','ML渠道MXN定价季度复核；必要时调整ML GMV目标','定价复核机制'],
]
style_sheet(ws7,hdr7,data7,[16,40,26,56,20],
 '棉朵BloomBaby · Q4传播风险预案（PLAN-07）',
 notes=['口径说明：①每类风险给出触发条件+监测指标+应对+预案资源；②机动金$12,150为流量应急首选资源；③CS-200护栏2000件对应周销350件阈值。'])

ws8=wb.create_sheet('口径与规则说明')
rows8=[['项目','内容'],
 ['基准日','2025-11-01；方案周期2025-11-01~12-31'],
 ['规则依据','附件05 PLAN-01~10；参数见附件01目标/02产品/03渠道/04约束'],
 ['GMV口径','渠道归因GMV；campaign目标$1.2M=基准$540K+增量$660K'],
 ['预算口径','总预算$180K=广告$126K+制作$23,850+达人$18K+机动$12,150；制作=84条×单价，达人=GMV占比×种草系数'],
 ['广告口径','效果广告费=归因增量GMV÷Q4ROAS（历史ROAS×1.25）；品牌测试金=广告预算-Σ效果费按战略权重分配'],
 ['KPI级联','GMV→订单(÷AOV)→会话(÷CVR)；广告费→点击(÷CPC)→广告订单(×Q4CVR)→广告GMV(×adAOV)'],
 ['产品组合与SKU护栏','NB-DB01走量35%→Q4 GMV$420K/预计17,507件；TK-100引流30%→$360K/27,714件；CS-200利润20%→$240K/2,000.2件（现货护栏2,000件触顶，超出约0.2件≈$20由预售或礼盒承接）；新生儿礼盒形象15%→$180K/3,601件（PLAN-08口径，数据见附件02）'],
 ['关键结论','5渠道全选；广告合计$123,586+品牌池$2,414=$126K；广告单渠道占比12%~31%均在区间；CS-200库存护栏触顶需预售预案；84条内容分四阶段'],
 ['复算方式','全部数字可由附件01~05按PLAN-01~10独立复算'],
]
style_sheet(ws8,['项目','内容'],rows8[1:],[16,110],'棉朵BloomBaby · 口径与规则说明')
wb.save(DEL/'Q4整合传播方案.xlsx')

# ---------- derived.json ----------
out=dict(base_date='2025-11-01',
 phases=[{'name':p,'period':pr,'gmv':g} for p,pr,g in PHASES],
 ch={c:{k:(round(v,2) if isinstance(v,float) else v) for k,v in CH[c].items()} for c in CHAN},
 ch_gmv={c:round(ch_gmv[c],2) for c in CHAN}, ch_orders={c:round(ch_orders[c],2) for c in CHAN},
 ch_incr_gmv={c:round(ch_incr_gmv[c],2) for c in CHAN}, ch_incr_orders={c:round(ch_incr_orders[c],2) for c in CHAN},
 totals=dict(gmv=round(tot_gmv,2),orders=round(tot_orders,2),incr_orders=round(tot_incr_orders,2),sessions=round(tot_sessions,2),
   ad_spend=round(tot_ad,2),perf_spend=round(tot_perf,2),brand_pool=round(brand_pool,2),
   content=round(tot_content,2),kol=round(KOL_BUDGET,2),mobility=round(mobility,2),
   ad_orders=round(sum(p['ad_orders'] for p in CH.values()),2),
   ad_gmv=round(sum(p['ad_gmv'] for p in CH.values()),2),
   ad_clicks=round(sum(p['ad_clicks'] for p in CH.values()),2)),
 sku={k:{kk:(round(vv,2) if isinstance(vv,float) else vv) for kk,vv in v.items()} for k,v in SKU.items()},
 content_plan={c:list(CONTENT_PLAN[c]) for c in CHAN})
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('DONE')
