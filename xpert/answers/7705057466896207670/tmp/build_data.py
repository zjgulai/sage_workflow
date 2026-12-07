#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057466896207670 · 会员体系与权益工作流/配置会员升级条件（B3）
场景：棉朵BloomBaby会员体系，基准日2025-12-15（2026年度评估前）。
2026年度会员升级条件拟调整，需完成新旧规则双跑测算并输出配置方案。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
random.seed(20251215)

N_MEM = 80
ORDER_TIERS = ['普通','银卡','金卡','黑卡']

# ============ 会员近12月经营汇总（附件05原料） ============
# 会员画像三类：高消费低频(大件)/高频低客单(耗材)/中间
members=[]
for i in range(N_MEM):
    mid='M-%04d'%(i+1)
    prof=random.choices(['big','freq','mid'],[0.22,0.45,0.33])[0]
    if prof=='big':      # 大件买家：实付高、订单少
        spend=round(random.uniform(500,2400),2); n_ord=random.randint(3,14)
    elif prof=='freq':   # 耗材高频：实付中低、订单多
        spend=round(random.uniform(180,900),2); n_ord=random.randint(12,42)
    else:
        spend=round(random.uniform(250,1400),2); n_ord=random.randint(6,26)
    # 活跃达标月数(登录≥10天)与订单数弱相关
    act_m=random.randint(0,12)
    ch=random.choices(['Shopify独立站','小程序','天猫国际','Amazon US'],[0.4,0.25,0.2,0.15])[0]
    members.append(dict(id=mid,spend=spend,n_ord=n_ord,act_m=act_m,ch=ch))
# 边界案例：成长值贴近门槛的会员
members[0].update(spend=300.0,n_ord=10,act_m=8)    # old GV=3000+200+400=3500 银卡内
members[1].update(spend=280.0,n_ord=16,act_m=10)   # old GV=2800+320+500=3620
members[2].update(spend=1500.0,n_ord=20,act_m=11)  # 高成长值
members[3].update(spend=90.0,n_ord=4,act_m=2)      # 低成长值普通

# ============ 规则定义 ============
# 现行规则 GV-OLD（附件03）
OLD=dict(coef_spend=10, coef_ord=20, coef_act=50,   # 成长值系数
         thr={'银卡':3000,'金卡':8000,'黑卡':20000},
         name='现行规则(2025年度)')
# 新方案 UP-NEW（附件04）
NEW=dict(coef_spend=8, coef_ord=45, coef_act=70,
         thr={'银卡':2500,'金卡':7000,'黑卡':18000},
         name='2026拟调整方案')

def gv(m,rule):
    return m['spend']*rule['coef_spend'] + m['n_ord']*rule['coef_ord'] + m['act_m']*rule['coef_act']

def level(g,rule):
    if g>=rule['thr']['黑卡']: return '黑卡'
    if g>=rule['thr']['金卡']: return '金卡'
    if g>=rule['thr']['银卡']: return '银卡'
    return '普通'

for m in members:
    m['gv_old']=gv(m,OLD); m['lv_old']=level(m['gv_old'],OLD)
    m['gv_new']=gv(m,NEW); m['lv_new']=level(m['gv_new'],NEW)

# 迁移矩阵
MIG={}
for m in members:
    o,n=m['lv_old'],m['lv_new']
    oi,ni=ORDER_TIERS.index(o),ORDER_TIERS.index(n)
    cat='升级' if ni>oi else ('降级' if ni<oi else '不变')
    m['migrate']=cat
    MIG.setdefault((o,n),[]).append(m['id'])

n_up=sum(1 for m in members if m['migrate']=='升级')
n_down=sum(1 for m in members if m['migrate']=='降级')
n_same=sum(1 for m in members if m['migrate']=='不变')
lv_old_dist={t:sum(1 for m in members if m['lv_old']==t) for t in ORDER_TIERS}
lv_new_dist={t:sum(1 for m in members if m['lv_new']==t) for t in ORDER_TIERS}
print('旧分布',lv_old_dist,'新分布',lv_new_dist)
print('升级%d 降级%d 不变%d'%(n_up,n_down,n_same))
# 降级保护：首次评估降级者90天宽限（UP-06）
down_ids=[m['id'] for m in members if m['migrate']=='降级']
# 成长值贴线（距门槛±5%）
near=[m['id'] for m in members if min(abs(m['gv_new']-NEW['thr'][t]) for t in NEW['thr'])/NEW['thr']['银卡']<0.08 or min(abs(m['gv_old']-OLD['thr'][t]) for t in OLD['thr'])/OLD['thr']['银卡']<0.08]
print('降级:',down_ids)
for m in members:
    if m['migrate']=='降级': print('  ',m['id'],m['lv_old'],'->',m['lv_new'],'gv_old=%d gv_new=%d'%(m['gv_old'],m['gv_new']))

# ============ 权益成本（附件01/04） ============
# 月度权益成本(USD/会员/月)：普通0.5 银3.0 金8.0 黑18.0（券+积分+专属服务）
BENEFIT_COST={'普通':0.5,'银卡':3.0,'金卡':8.0,'黑卡':18.0}
cost_old=sum(BENEFIT_COST[m['lv_old']] for m in members)
cost_new=sum(BENEFIT_COST[m['lv_new']] for m in members)
print('月权益成本 旧$%.0f 新$%.0f 差$%+.0f'%(cost_old,cost_new,cost_new-cost_old))

# ============ 附件01 现行会员等级体系与权益 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='现行等级体系'
hdr=['等级','成长值门槛','月度权益成本(USD/会员/月)','核心权益','说明']
data=[
 ['普通','成长值<3,000','$0.50','会员价9折、生日券、积分1倍','默认等级'],
 ['银卡','成长值≥3,000','$3.00','会员价8折、等级月度积分100分、优先客服','入门付费等级'],
 ['金卡','成长值≥8,000','$8.00','会员价7.5折、等级月度积分300分、免邮券月2张','中高价值等级'],
 ['黑卡','成长值≥20,000','$18.00','会员价7折、等级月度积分500分、专属客服/新品优先','最高等级'],
]
style_sheet(ws,hdr,data,[8,18,22,52,18],
 '棉朵BloomBaby · 附件01 现行会员等级体系与权益（2025年度，基准日2025-12-15）',
 notes=['口径说明：①成长值门槛按近12个月滚动成长值判定；②月度权益成本=券+积分+服务折算的单位成本，用于双跑成本测算；③等级序：普通<银卡<金卡<黑卡。'])
wb.save(os.path.join(ATT,'附件01_现行会员等级体系与权益.xlsx'))

# ============ 附件02 会员主数据与等级快照 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='会员主数据'
hdr=['会员ID','注册渠道','注册日期','当前等级(2025评估)','近12月实付(USD)','近12月订单数','近12月活跃达标月数','状态']
data=[]
for m in members:
    data.append([m['id'],m['ch'],'202%d-%02d-%02d'%(random.randint(3,5),random.randint(1,12),random.randint(1,28)),
        m['lv_old'],'%.2f'%m['spend'],'%d'%m['n_ord'],'%d月'%m['act_m'],'正常'])
style_sheet(ws,hdr,data,[10,13,12,16,14,12,16,8],
 '棉朵BloomBaby · 附件02 会员主数据与等级快照（80名会员，2025-12-15）',
 notes=['口径说明：①当前等级=2025年度评估结果(现行规则)；②近12月=2024-12~2025-11滚动12个月；③活跃达标月数=当月登录≥10天的月数；④注册渠道含独立站/小程序/天猫国际/Amazon US品牌会员。'])
wb.save(os.path.join(ATT,'附件02_会员主数据与等级快照.xlsx'))

# ============ 附件03 成长值规则与口径（现行） ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='成长值规则'
hdr=['规则编号','规则项','规则内容','阈值/口径','备注']
rules=[
 ['GV-01','消费成长值','近12月订单实付金额(USD)×10成长值/美元','实付=订单成交金额(已扣促销)；退货按净额冲减','主成长值来源'],
 ['GV-02','订单成长值','近12月订单笔数×20成长值/笔','按订单创建计；同一订单多SKU合并计1笔','鼓励购买频次'],
 ['GV-03','活跃成长值','近12月登录≥10天的月份数×50成长值/月','按自然月判定，当月登录天数以埋点快照为准','防刷：仅计达标月'],
 ['GV-04','成长值有效期','成长值按近12个月滚动计算，每月1日重算；超12个月订单/登录不计','评估基准日=2025-12-31数据快照','年度评估日1月1日执行'],
 ['GV-05','等级门槛','成长值≥3,000→银卡；≥8,000→金卡；≥20,000→黑卡；低于3,000→普通','门槛按成长值绝对值','—'],
 ['GV-06','降级规则','每年1月1日按上年12月成长值统一评估；低于当前等级门槛降一级；黑卡会员保底12个月不降级','降级一次降一档；连续两年不达标降至普通','—'],
 ['GV-07','成长值查询口径','会员成长值=GV-01+GV-02+GV-03合计；查询以会员中心"成长值"页为准','三类成长值可在会员详情分别查看','—'],
]
style_sheet(ws,hdr,rules,[10,14,64,44,20],
 '棉朵BloomBaby · 附件03 成长值规则与口径（GV-01~07，现行规则）',
 notes=['口径说明：①成长值=消费成长值+订单成长值+活跃成长值；②活跃达标月=当月登录≥10天；③成长值按自然年滚动，评估日2026-01-01执行2025年度判定。'])
wb.save(os.path.join(ATT,'附件03_成长值规则与口径.xlsx'))

# ============ 附件04 拟调整方案 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='拟调整方案'
hdr=['规则编号','调整项','现行值','拟调整值','调整理由','生效日']
rules=[
 ['UP-01','等级门槛','银3,000/金8,000/黑20,000','银2,500/金7,000/黑18,000','下调门槛扩大付费会员盘，匹配2026东南亚站前增长目标','2026-01-01'],
 ['UP-02','消费成长值系数','实付×10成长值/美元','实付×8成长值/美元','下调消费权重，抑制大额低频单一依赖，平滑等级结构','2026-01-01'],
 ['UP-03','订单成长值系数','订单数×20成长值/笔','订单数×45成长值/笔','大幅上调订单权重(+125%)，鼓励高频复购（耗材类）','2026-01-01'],
 ['UP-04','活跃成长值系数','达标月×50成长值/月','达标月×70成长值/月','上调活跃权重(+40%)，强化登录行为激励','2026-01-01'],
 ['UP-05','并行期','—','2026-01-01新规则直接生效，无并行','年度评估一次切换，避免双轨复杂度','2026-01-01'],
 ['UP-06','降级保护','黑卡保底12个月','首次评估降级者给予90天宽限期，宽限期内权益不变','降低存量会员降级冲击，保护NPS','2026-01-01起90天'],
 ['UP-07','权益成本联动','月度权益成本见附件01','等级权益成本不变；新增"成长值加速卡"付费道具(暂不计入本次测算)','权益成本按新等级分布重算','2026-01-01'],
 ['UP-08','评估口径','按自然年12月数据','按2025-12-31成长值快照一次性评估','与现行GV-04滚动口径衔接','2026-01-01执行'],
]
style_sheet(ws,hdr,rules,[10,16,32,44,52,14],
 '棉朵BloomBaby · 附件04 2026年度会员升级条件拟调整方案（UP-01~08）',
 notes=['口径说明：①成长值新公式=实付×8+订单数×45+活跃达标月×70；②新门槛=银2,500/金7,000/黑18,000；③降级保护UP-06：2026-01-01评估中首次降级的会员享90天宽限(至2026-03-31)，宽限期内按原等级权益；④权益成本不变故成本测算=新等级分布×月度权益成本。'])
wb.save(os.path.join(ATT,'附件04_拟调整方案.xlsx'))

# ============ 附件05 会员近12月经营汇总 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='经营汇总'
hdr=['会员ID','注册渠道','近12月实付(USD)','近12月订单数','近12月活跃达标月数','活跃达标月明细(登录≥10天)','现行等级(2025)']
data=[]
for m in members:
    # 活跃月明细：给出达标月份列表(可复算用)
    months=random.sample(range(1,13),m['act_m']) if m['act_m']>0 else []
    months=sorted(months)
    data.append([m['id'],m['ch'],'%.2f'%m['spend'],'%d'%m['n_ord'],'%d月'%m['act_m'],
        '、'.join('%d月'%x for x in months) if months else '无','%s'%m['lv_old']])
style_sheet(ws,hdr,data,[10,13,14,12,16,44,14],
 '棉朵BloomBaby · 附件05 会员近12月经营汇总（80名会员，2024-12~2025-11）',
 notes=['口径说明：①近12月=2024-12~2025-11滚动12个月；②实付=订单成交金额(已扣促销)；③订单数=订单笔数(同单多SKU合并)；④活跃达标月数=当月登录≥10天的月数，明细列给出具体月份；⑤现行等级=2025年度评估结果，供新旧对比基线。'])
wb.save(os.path.join(ATT,'附件05_会员近12月经营汇总.xlsx'))

# ============ deliverable 配置方案 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='规则配置对比'
hdr=['配置项','现行规则(GV-01~07)','2026拟调整(UP-01~08)','变化方向','测算影响']
data=[
 ['消费成长值系数','实付×10','实付×8','↓20%','高消费低频会员成长值下降'],
 ['订单成长值系数','订单数×20','订单数×45','↑125%','高频会员成长值上升'],
 ['活跃成长值系数','达标月×50','达标月×70','↑40%','高活跃会员成长值上升'],
 ['银卡门槛','3,000','2,500','↓16.7%','更多会员达银卡'],
 ['金卡门槛','8,000','7,000','↓12.5%','更多会员达金卡'],
 ['黑卡门槛','20,000','18,000','↓10%','黑卡门槛略降'],
 ['降级规则','黑卡保底12月+逐年降级','首次降级90天宽限','新增保护','首降会员权益延续90天'],
 ['生效日','—','2026-01-01年度评估','—','按2025-12-31快照切换'],
]
style_sheet(ws,hdr,data,[18,30,30,14,44],
 '棉朵BloomBaby · 会员升级条件配置方案（基准日2025-12-15）· 规则配置对比',
 notes=['口径说明：①成长值=实付×系数+订单数×系数+活跃达标月×系数；②新旧规则共用同一会员经营数据仅系数/门槛不同；③权益成本不变，成本影响=新等级分布×月度权益成本。'])
ws2=wb.create_sheet('双跑测算总览')
hdr2=['等级','现行人数','新规则人数','净变化','占比(÷80)新','说明']
data2=[]
for t in ORDER_TIERS:
    data2.append([t,'%d名'%lv_old_dist[t],'%d名'%lv_new_dist[t],
        '%+d'%(lv_new_dist[t]-lv_old_dist[t]),'%.1f%%'%(lv_new_dist[t]/N_MEM*100),
        {'普通':'默认等级','银卡':'入门付费','金卡':'中高价值','黑卡':'最高等级'}[t]])
data2.append(['合计','80名','80名','0','100.0%','—'])
data2.append([])
data2.append(['迁移统计','人数','占比(÷80)','说明'])
data2.append(['升级','%d名'%n_up,'%.1f%%'%(n_up/N_MEM*100),'新等级高于现行等级'])
data2.append(['降级','%d名'%n_down,'%.1f%%'%(n_down/N_MEM*100),'新等级低于现行等级(含90天宽限)'])
data2.append(['不变','%d名'%n_same,'%.1f%%'%(n_same/N_MEM*100),'等级不变'])
data2.append(['月度权益成本(旧)','$%.0f/月'%cost_old,'—','=Σ现行等级×月度权益成本'])
data2.append(['月度权益成本(新)','$%.0f/月'%cost_new,'—','=Σ新等级×月度权益成本'])
data2.append(['月度成本差','%+.0f USD/月'%(cost_new-cost_old),'—','正=成本增加'])
style_sheet(ws2,hdr2,data2,[14,10,12,10,13,20],
 '棉朵BloomBaby · 双跑测算总览（新旧规则对比）',
 notes=['口径说明：①双跑=同一80会员按现行GV系数/门槛与新UP系数/门槛分别计算成长值与等级；②占比分母=会员总数80；③权益成本=Σ等级人数×月度权益成本(普通0.5/银3/金8/黑18 USD)；④降级含90天宽限期会员。'])
ws3=wb.create_sheet('迁移矩阵')
hdr3=['现行等级\\新等级','普通','银卡','金卡','黑卡','合计']
data3=[]
for o in ORDER_TIERS:
    row=[o]
    tot=0
    for n in ORDER_TIERS:
        c=len(MIG.get((o,n),[])); tot+=c
        row.append('%d名'%c if c else '—')
    row.append('%d名'%tot)
    data3.append(row)
style_sheet(ws3,hdr3,data3,[16,10,10,10,10,10],
 '棉朵BloomBaby · 会员等级迁移矩阵（行=现行等级，列=新规则等级）',
 notes=['口径说明：①矩阵对角线=等级不变；②上三角=升级、下三角=降级；③合计=现行等级人数；④黑卡→金卡等降级在UP-06下享90天宽限。'])
ws4=wb.create_sheet('会员迁移明细')
hdr4=['会员ID','注册渠道','近12月实付','订单数','活跃月','成长值(旧)','等级(旧)','成长值(新)','等级(新)','迁移','宽限标记']
data4=[]
for m in sorted(members,key=lambda x:(x['migrate']!='降级',x['migrate']!='升级',x['id'])):
    grace='90天宽限' if m['migrate']=='降级' else '—'
    data4.append([m['id'],m['ch'],'%.2f'%m['spend'],'%d'%m['n_ord'],'%d月'%m['act_m'],
        '%.0f'%m['gv_old'],m['lv_old'],'%.0f'%m['gv_new'],m['lv_new'],m['migrate'],grace])
style_sheet(ws4,hdr4,data4,[10,13,12,9,8,11,9,11,9,8,10],
 '棉朵BloomBaby · 会员迁移明细（80名，降级/升级/不变排序）',
 notes=['口径说明：①成长值(旧)=实付×10+订单数×20+活跃月×50；②成长值(新)=实付×8+订单数×45+活跃月×70；③迁移=新等级vs现行等级；④降级会员标记90天宽限(UP-06)。'])
ws5=wb.create_sheet('权益成本影响')
hdr5=['项目','数值','口径说明']
data5=[
 ['现行等级分布','普通%d/银卡%d/金卡%d/黑卡%d'%(lv_old_dist['普通'],lv_old_dist['银卡'],lv_old_dist['金卡'],lv_old_dist['黑卡']),'80名会员'],
 ['新规则等级分布','普通%d/银卡%d/金卡%d/黑卡%d'%(lv_new_dist['普通'],lv_new_dist['银卡'],lv_new_dist['金卡'],lv_new_dist['黑卡']),'双跑结果'],
 ['月度权益成本(旧)','$%.0f/月'%cost_old,'Σ等级×月度权益成本(0.5/3/8/18)'],
 ['月度权益成本(新)','$%.0f/月'%cost_new,'同上口径'],
 ['月度成本差','%+.0f USD/月'%(cost_new-cost_old),'正=成本增加，负=成本节省'],
 ['年度成本差','%+.0f USD/年'%((cost_new-cost_old)*12),'×12个月'],
 ['升级会员数','%d名(%.1f%%)'%(n_up,n_up/N_MEM*100),'等级上调，权益成本上升'],
 ['降级会员数','%d名(%.1f%%)'%(n_down,n_down/N_MEM*100),'等级下调，90天宽限后成本下降'],
 ['降级宽限成本','约$%.0f/月（90天）'%(sum(BENEFIT_COST[m['lv_old']]-BENEFIT_COST[m['lv_new']] for m in members if m['migrate']=='降级')),'宽限期内按原等级计成本'],
 ['建议','新规则净效果=门槛下调扩大付费盘+结构向高频耗材倾斜；若成本差>预算上限可上调黑卡门槛至19,000回拉','供决策委员会参考'],
]
style_sheet(ws5,hdr5,data5,[24,60,60],
 '棉朵BloomBaby · 权益成本影响测算',
 notes=['口径说明：①月度权益成本=Σ各等级人数×月度权益成本(普通$0.5/银$3/金$8/黑$18)；②降级宽限=UP-06的90天内按原等级成本计；③年度成本差=月度差×12。'])
wb.save(os.path.join(DEL,'会员升级条件配置方案.xlsx'))

# ============ derived.json ============
derived=dict(
 old=OLD,new=NEW,N=N_MEM,
 lv_old_dist=lv_old_dist,lv_new_dist=lv_new_dist,
 n_up=n_up,n_down=n_down,n_same=n_same,
 cost_old=cost_old,cost_new=cost_new,cost_diff=cost_new-cost_old,
 annual_diff=(cost_new-cost_old)*12,
 migrate_matrix={f'{o}->{n}':len(v) for (o,n),v in MIG.items()},
 down_ids=down_ids,
 members=[{k:(round(v,2) if isinstance(v,float) else v) for k,v in m.items()} for m in members],
 benefit_cost=BENEFIT_COST,
)
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('OK files:',len(os.listdir(ATT)),'att /',len(os.listdir(DEL)),'del')
