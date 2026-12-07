#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037547015474998 规划店铺货品结构（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2026Q2新品引入+末位汰换机制。
import json
import math
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

D = lambda x: Decimal(str(x))
D0 = Decimal('0')
CENT = Decimal('0.01')
TENTH = Decimal('0.1')

def qh(x, unit=TENTH):
    return D(x).quantize(unit, rounding=ROUND_HALF_UP)

def money(x):
    return qh(x, CENT)

def moneyf(x):
    return float(money(x))

def fmoney(x):
    return f'{money(x):,.2f}'

def pc(x):
    return f'{qh(D(x) * 100)}%'

def ceil_divmul(n, m):
    return int(math.ceil(n / m) * m)

def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))

CATS = ['纸尿裤', '奶粉', '辅食', '洗护', '玩具', '出行装备']
CAT_MARGIN_FLOOR = {'纸尿裤': D('0.20'), '奶粉': D('0.24'), '辅食': D('0.30'), '洗护': D('0.32'), '玩具': D('0.28'), '出行装备': D('0.25')}
CAT_CAP = {'纸尿裤': 7, '奶粉': 6, '辅食': 7, '洗护': 7, '玩具': 6, '出行装备': 7}
NEW_CAT_QUOTA = {'纸尿裤': 2, '奶粉': 1, '辅食': 2, '洗护': 2, '玩具': 2, '出行装备': 2}
GLOBAL_TRIAL_SEATS = 10
PROCUREMENT_CAP = D('200000')
MARKETING_CAP = D('35000')
MKT_RATE = {'引流': D('0.10'), '利润': D('0.07'), '形象': D('0.12')}
ROLE_MARGIN_FLOOR = {'引流': D('0.18'), '利润': D('0.28'), '形象': D('0.24')}

# 候选字段：sku,品名,类目,角色,售价,成本,预测日销,需求,复购,契合,毛利评分,供应,合规,MOQ,评分证据
CANDIDATE_SRC = [
('NP-D01','超薄透气纸尿裤M码','纸尿裤','引流',99,67,14,92,88,90,85,92,95,100,'纸尿裤高搜索需求；便携装适合作为拉新入口'),
('NP-D02','夜用防漏拉拉裤XL码','纸尿裤','利润',129,82,8,86,90,84,88,88,94,80,'夜间场景复购强，毛利高于类目底线'),
('NP-D03','敏感肌护臀纸尿裤L码','纸尿裤','利润',139,92,9,80,86,82,82,78,92,60,'敏感肌细分市场，供应评分偏低但过线'),
('NP-D04','婴儿游泳纸尿裤','纸尿裤','引流',69,50,12,78,70,76,68,82,90,60,'夏季场景明显，复购潜力一般'),
('NP-F01','A2蛋白幼儿奶粉3段','奶粉','形象',328,230,4,84,82,90,78,84,96,24,'高客单形象款，注册资料齐全'),
('NP-F02','儿童成长配方奶粉4段','奶粉','利润',228,165,7,79,84,76,75,77,82,24,'奶粉注册补充材料未齐，合规硬门槛未过'),
('NP-S01','有机高铁婴幼儿米粉','辅食','引流',55,31,18,90,92,88,90,89,95,120,'刚需高频，适合拉新与复购'),
('NP-S02','冻干水果溶豆','辅食','利润',49,28,10,84,86,82,86,83,94,60,'高毛利零食辅食，口味测试反馈好'),
('NP-S03','婴标肉泥组合装','辅食','利润',79,50,8,76,82,78,79,73,91,60,'冷链供应稳定性73分，低于75分硬线'),
('NP-H01','氨基酸婴儿洗发沐浴露','洗护','引流',69,38,15,88,85,86,88,90,95,100,'洗护高复购，温和配方具备引流潜力'),
('NP-H02','湿疹舒缓润肤乳','洗护','利润',99,57,9,85,88,84,87,82,94,60,'敏感肌护理需求明确，毛利充足'),
('NP-H03','儿童物理防晒乳SPF30','洗护','形象',109,68,10,82,78,86,84,79,93,60,'季节形象款，综合分接近但未达82'),
('NP-T01','蒙氏感官安抚礼盒','玩具','形象',159,96,7,87,80,90,85,88,95,40,'礼盒化形象款，内容物安全资料齐全'),
('NP-T02','食品级硅胶咬咬乐','玩具','引流',39,21,16,89,82,84,89,91,96,80,'低价高频，食品级硅胶证据完整'),
('NP-T03','声光早教学习桌','玩具','形象',269,190,5,74,72,70,70,76,90,20,'需求与角色契合偏弱，综合分低于74'),
('NP-B01','超轻折叠口袋婴儿车','出行装备','形象',799,540,2,86,76,88,82,84,94,12,'高客单形象款，折叠便携差异化明确'),
('NP-B02','模块化妈咪包','出行装备','利润',219,126,6,83,79,82,86,87,93,20,'功能分区清晰，达到准入线但受全球席位约束'),
('NP-B03','儿童防晒遮阳篷','出行装备','引流',59,37,8,80,74,78,81,81,92,20,'季节补充款，综合分低于准入线'),
]

# 正常在售字段：sku,品名,类目,角色,售价,成本,90天销量,期末库存,退货量,评分
ACTIVE_SRC = [
('NB-D01','棉柔纸尿裤NB码','纸尿裤','引流',89,64,2100,600,40,4.7),('NB-D02','棉柔纸尿裤S码','纸尿裤','利润',109,68,1600,360,25,4.8),
('NB-D03','柔薄拉拉裤L码','纸尿裤','利润',119,75,1450,420,30,4.7),('NB-D04','柔薄纸尿裤M码','纸尿裤','引流',99,72,1300,390,28,4.6),
('NB-D05','夜用拉拉裤XXL码','纸尿裤','形象',139,95,900,330,20,4.8),('NB-D06','婴儿游泳纸尿裤','纸尿裤','利润',79,58,180,260,12,4.3),
('MF-101','婴幼儿奶粉1段','奶粉','引流',268,198,620,150,12,4.8),('MF-102','婴幼儿奶粉2段','奶粉','利润',288,205,540,130,10,4.8),
('MF-103','幼儿奶粉3段','奶粉','利润',278,198,510,140,11,4.7),('MF-104','配方羊奶粉','奶粉','形象',358,260,210,95,8,4.6),
('MF-105','儿童成长奶粉4段','奶粉','利润',238,175,130,120,7,4.4),('MF-106','高钙学生奶粉','奶粉','引流',198,156,95,80,5,4.5),
('SF-201','原味婴幼儿米粉','辅食','引流',49,30,980,260,15,4.8),('SF-202','混合果泥6袋装','辅食','利润',69,39,760,210,18,4.7),
('SF-203','婴标肉泥套餐','辅食','利润',89,52,560,150,12,4.7),('SF-204','婴幼儿泡芙','辅食','引流',39,26,520,180,14,4.6),
('SF-205','儿童意面组合','辅食','形象',59,40,160,170,9,4.4),('SF-206','草莓味溶豆','辅食','利润',45,31,150,100,4,4.6),
('HC-301','婴儿洗发沐浴二合一','洗护','引流',59,35,840,210,13,4.8),('HC-302','婴儿润肤乳','洗护','利润',79,46,700,180,12,4.7),
('HC-303','婴儿护臀膏','洗护','利润',69,38,650,160,9,4.8),('HC-304','婴儿洗衣液','洗护','引流',49,31,560,150,8,4.7),
('HC-305','儿童防晒乳','洗护','形象',99,64,240,130,8,4.6),('HC-306','婴儿指甲护理套装','洗护','利润',89,59,110,130,6,4.5),
('TY-401','安抚摇铃套装','玩具','引流',39,24,920,200,10,4.7),('TY-402','早教布书套装','玩具','利润',69,38,760,170,9,4.8),
('TY-403','积木叠叠乐','玩具','利润',99,57,610,160,8,4.7),('TY-404','音乐健身架','玩具','形象',169,105,380,120,7,4.8),
('TY-405','声光学习桌','玩具','形象',259,190,120,110,7,4.4),('TY-406','洗澡戏水玩具','玩具','引流',29,20,180,160,5,4.6),
('TR-501','轻便折叠婴儿车','出行装备','形象',899,620,95,30,2,4.8),('TR-502','儿童安全座椅','出行装备','形象',1299,900,70,22,1,4.8),
('TR-503','大容量妈咪包','出行装备','利润',199,118,310,90,6,4.7),('TR-504','人体工学婴儿背带','出行装备','利润',299,180,220,75,5,4.7),
('TR-505','儿童保温杯','出行装备','引流',89,55,260,80,6,4.6),('TR-506','车载遮阳帘','出行装备','引流',49,38,55,85,4,4.3),
]
CLEARANCE_SRC = [
('CL-901','圣诞音乐礼盒','玩具','清仓',159,98,70,110,2,4.6,'既存清仓；节日礼盒尾货'),
('CL-902','冬季便携车罩','出行装备','清仓',129,82,90,180,3,4.5,'既存清仓；季节尾货'),
('CL-903','旧款儿童保温杯','出行装备','清仓',69,42,120,80,3,4.5,'既存清仓；旧款迭代'),
('CL-904','婴儿指甲剪旧款套装','洗护','清仓',39,24,60,90,2,4.4,'既存清仓；包装迭代'),
]

# ============ 新品准入计算 ============
candidates = []
for sku,name,cat,role,price,cost,fc,demand,rep,fit,ms,supply,comp,moq,note in CANDIDATE_SRC:
    gm = (D(price)-D(cost))/D(price)
    raw = D(demand)*D('0.30')+D(rep)*D('0.20')+D(fit)*D('0.20')+D(ms)*D('0.15')+D(supply)*D('0.15')
    score = qh(raw)
    hard = []
    if comp < 85: hard.append('合规准备<85')
    if supply < 75: hard.append('供应稳定<75')
    if gm < CAT_MARGIN_FLOOR[cat]: hard.append('毛利率低于类目底线')
    candidates.append(dict(sku=sku,name=name,cat=cat,role=role,price=D(price),cost=D(cost),forecast=fc,demand=demand,repurchase=rep,fit=fit,margin_score=ms,supply=supply,compliance=comp,moq=moq,note=note,gm=gm,score=score,hard=hard))

qualified = sorted([c for c in candidates if not c['hard'] and c['score'] >= D('82')], key=lambda x: (-x['score'], x['sku']))
admitted, seat_reserve, used_cat = [], [], defaultdict(int)
for rank, c in enumerate(qualified, 1):
    c['rank'] = rank
    if len(admitted) >= GLOBAL_TRIAL_SEATS:
        c.update(decision='席位候补', reason='达到82分准入线，但Q2全球试销席位10个已满；第1顺位接续' if not seat_reserve else '全球试销席位已满')
        seat_reserve.append(c)
    elif used_cat[c['cat']] >= NEW_CAT_QUOTA[c['cat']]:
        c.update(decision='席位候补', reason=f"{c['cat']}新品席位上限{NEW_CAT_QUOTA[c['cat']]}个已满")
        seat_reserve.append(c)
    else:
        c.update(decision='准入试销', reason='通过硬门槛且在全球10个试销席位内')
        admitted.append(c); used_cat[c['cat']] += 1
for c in candidates:
    if 'decision' in c: continue
    if c['hard']:
        c.update(decision='拒绝', reason='；'.join(c['hard'])+'，硬门槛优先于综合分')
    elif c['score'] >= D('74'):
        c.update(decision='评分候补', reason='硬门槛通过但综合分74~81.9，低于82分准入线；下一周期补证据复审')
    else:
        c.update(decision='拒绝', reason='综合分<74，需求/契合不足')
score_reserve = sorted([c for c in candidates if c['decision']=='评分候补'], key=lambda x: (-x['score'], x['sku']))
rejected = [c for c in candidates if c['decision']=='拒绝']
assert [c['sku'] for c in admitted] == ['NP-S01','NP-D01','NP-H01','NP-D02','NP-T02','NP-T01','NP-H02','NP-S02','NP-F01','NP-B01']
assert [c['sku'] for c in seat_reserve] == ['NP-B02']
assert [c['sku'] for c in score_reserve] == ['NP-H03','NP-D03','NP-B03','NP-D04']
assert [c['sku'] for c in rejected] == ['NP-F02','NP-S03','NP-T03']

# ============ 试销配额与预算 ============
for c in admitted:
    coef = D('1.00') if c['score'] >= D('88') else (D('0.90') if c['score'] >= D('85') else D('0.80'))
    base = int((D(c['forecast'])*28*coef).to_integral_value(rounding=ROUND_CEILING))
    quota = ceil_divmul(base, c['moq'])
    c.update(coef=coef, base=base, quota=quota, buy_cost=D(quota)*c['cost'], retail_value=D(quota)*c['price'], marketing=money(D(quota)*c['price']*MKT_RATE[c['role']]))
    c['d14_units'] = (quota*35+99)//100; c['replenish_units'] = (quota*45+99)//100; c['d28_units'] = (quota*7+9)//10
    c['d28_gmv'] = D(c['d28_units'])*c['price']; c['d28_cogs'] = D(c['d28_units'])*c['cost']; c['d28_gp'] = c['d28_gmv']-c['d28_cogs']
TRIAL_UNITS = sum(c['quota'] for c in admitted)
BUY_COST = sum((c['buy_cost'] for c in admitted), D0)
RETAIL_VALUE = sum((c['retail_value'] for c in admitted), D0)
MKT_COST = sum((c['marketing'] for c in admitted), D0)
D14_UNITS = sum(c['d14_units'] for c in admitted)
REPLENISH_UNITS = sum(c['replenish_units'] for c in admitted)
D28_UNITS = sum(c['d28_units'] for c in admitted)
D28_GMV = sum((c['d28_gmv'] for c in admitted), D0)
D28_COGS = sum((c['d28_cogs'] for c in admitted), D0)
D28_GP = sum((c['d28_gp'] for c in admitted), D0)
NET_CONTRIBUTION = money(D28_GP-MKT_COST)
REMAIN_INV_COST = BUY_COST-D28_COGS
FULL_GP = sum((D(c['quota'])*(c['price']-c['cost']) for c in admitted), D0)
FULL_NET = money(FULL_GP-MKT_COST)
ROI = D28_GP/MKT_COST
assert (TRIAL_UNITS,BUY_COST,RETAIL_VALUE,MKT_COST)==(2944,D('177960'),D('287040'),D('28742.40'))
assert (D14_UNITS,REPLENISH_UNITS,D28_UNITS,D28_GMV,D28_COGS,D28_GP)==(1031,1326,2062,D('201510'),D('124972'),D('76538'))
assert (NET_CONTRIBUTION,REMAIN_INV_COST,FULL_GP,FULL_NET)==(D('47795.60'),D('52988'),D('109080'),D('80337.60'))

# ============ 在售绩效与末位汰换 ============
active = []
for sku,name,cat,role,price,cost,units,inv,ret,rating in ACTIVE_SRC:
    rev = D(units)*D(price); gm=(D(price)-D(cost))/D(price); st=D(units)/D(units+inv); invdays=D(inv)*90/D(units); rr=D(ret)/D(units)
    triggers=[]
    if gm < ROLE_MARGIN_FLOOR[role]: triggers.append('毛利率低于角色底线')
    if st < D('0.55'): triggers.append('售罄率<55%')
    if invdays > D('75'): triggers.append('库存周转>75天')
    if rr > D('0.04'): triggers.append('退货率>4%')
    if D(rating) < D('4.50'): triggers.append('评分<4.50')
    active.append(dict(sku=sku,name=name,cat=cat,role=role,price=D(price),cost=D(cost),units=units,inv=inv,ret=ret,rating=D(rating),revenue=rev,gm=gm,st=st,invdays=invdays,rr=rr,triggers=triggers,bottom=False))
by_cat = defaultdict(list)
for r in active: by_cat[r['cat']].append(r)
for cat in CATS:
    selected = sorted(by_cat[cat], key=lambda x: (x['revenue'], x['sku']))[:math.ceil(len(by_cat[cat])*0.2)]
    for r in selected: r['bottom'] = True
for r in active:
    r['decision'] = '立即汰换' if r['bottom'] and len(r['triggers']) >= 2 else ('观察30天' if r['bottom'] or len(r['triggers']) >= 2 else '保留')
immediate = [r for r in active if r['decision']=='立即汰换']
observed = [r for r in active if r['decision']=='观察30天']
retained = [r for r in active if r['decision']=='保留']
assert [r['sku'] for r in immediate] == ['NB-D06','MF-105','MF-106','SF-205','HC-306','TY-405','TY-406','TR-506']
assert [r['sku'] for r in observed] == ['NB-D05','SF-206','HC-305','TR-505']
assert len(retained) == 24
clearance = [dict(zip(['sku','name','cat','role','price','cost','units','inv','ret','rating','note'], x)) for x in CLEARANCE_SRC]
for r in clearance:
    r.update(price=D(r['price']),cost=D(r['cost']),rating=D(r['rating']),revenue=D(r['units'])*D(r['price']),inv_cost=D(r['inv'])*D(r['cost']))
NORMAL_GMV = sum((r['revenue'] for r in active), D0)
CLEAR_GMV = sum((r['revenue'] for r in clearance), D0)
TOTAL_GMV = NORMAL_GMV+CLEAR_GMV
role_rev, role_cnt = defaultdict(lambda: D0), defaultdict(int)
for r in active+clearance:
    role_rev[r['role']] += r['revenue']; role_cnt[r['role']] += 1
assert (NORMAL_GMV,CLEAR_GMV,TOTAL_GMV)==(D('2366600'),D('33360'),D('2399960'))
assert (role_rev['引流'],role_rev['利润'],role_rev['形象'],role_rev['清仓'])==(D('712805'),D('1148680'),D('505115'),D('33360'))
IMM_REV = sum((r['revenue'] for r in immediate), D0); IMM_UNITS=sum(r['inv'] for r in immediate); IMM_COST=sum((D(r['inv'])*r['cost'] for r in immediate),D0)
OBS_UNITS=sum(r['inv'] for r in observed); OBS_COST=sum((D(r['inv'])*r['cost'] for r in observed),D0)
CLR_UNITS=sum(r['inv'] for r in clearance); CLR_COST=sum((r['inv_cost'] for r in clearance),D0)
EXIT_GOVERN_UNITS=IMM_UNITS+CLR_UNITS; EXIT_GOVERN_COST=IMM_COST+CLR_COST
assert (IMM_REV,IMM_UNITS,IMM_COST,OBS_UNITS,OBS_COST,CLR_UNITS,CLR_COST)==(D('122195'),1115,D('90360'),640,D('47170'),460,D('31060'))
post_cat = {cat: len(by_cat[cat])-sum(1 for r in immediate if r['cat']==cat)+used_cat[cat] for cat in CATS}
assert post_cat == {'纸尿裤':7,'奶粉':5,'辅食':7,'洗护':7,'玩具':6,'出行装备':6}
POST_SLOTS = 36-len(immediate)+len(admitted)
assert POST_SLOTS == 38

# ============ 附件 ============
def build_a1():
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='规则总览'
    rows=[
('SC-01','基准口径','基准日2026-03-27；近90天=2025-12-27~2026-03-26','所有绩效、排名与库存快照统一使用该窗口'),
('SC-02','机制边界','本题只管理准入、试销、转正、观察、汰换；不重做品类角色矩阵或宽度深度','与货品结构静态规划任务区分'),
('NR-01','新品硬门槛','合规准备≥85；供应稳定≥75；毛利率≥类目底线','硬门槛优先于综合分'),
('NR-02','综合评分','市场需求30%+复购潜力20%+角色契合20%+毛利竞争力15%+供应稳定15%','82分及以上才进入席位竞争'),
('NR-03','席位约束','类目席位上限合计11个；Q2全球试销席位10个','先按综合分排序，再受两类席位约束'),
('NR-04','试销配额','基础量=ceil(预测日销×28×信心系数)；再按MOQ向上取整','信心系数≥88为1.00，85~87.9为0.90，82~84.9为0.80'),
('ER-01','末位对象','每类目按GMV升序取ceil(类目正常SKU数×20%)','本题每类6个，因此每类2个'),
('ER-02','汰换触发','毛利率低于角色底线/售罄率<55%/库存周转>75天/退货率>4%/评分<4.50','末位且触发≥2条立即汰换'),
('ER-03','观察规则','末位但触发<2条进入30天观察；非末位触发≥2条也观察','观察期不得追加补货'),
('EX-01','退出执行','立即汰换SKU自2026-04-01停止补货并冻结新增营销','库存执行两轮降价和批量处置'),
]
    write_table(ws,'附件01-1 货品进出机制规则总览',['编号','规则主题','权威口径','使用边界'],rows,[10,18,76,48])
    ws=wb.create_sheet('准入评分权重')
    rows=[('市场需求','30%','搜索/类目需求/场景规模','候选池评分原始输入'),('复购潜力','20%','消耗频次/订阅可能/连带购买','候选池评分原始输入'),('角色契合','20%','与拟任引流/利润/形象角色匹配度','候选池评分原始输入'),('毛利竞争力','15%','毛利空间与促销承受力','候选池评分原始输入'),('供应稳定','15%','交期/产能/质量稳定','同时作为硬门槛'),('准入线','82分','达到82分才进入席位竞争','74~81.9为评分候补，<74拒绝')]
    write_table(ws,'附件01-2 新品准入评分权重',['指标','权重/阈值','含义','使用说明'],rows,[22,18,60,48])
    ws=wb.create_sheet('试销门禁')
    rows=[('D0','2026-04-06','首波上架','资质、详情页、批次与库存100% ready'),('D+7','2026-04-13','数据充分性检查','曝光不足时只做流量纠偏，不调整配额'),('D+14','2026-04-20','继续试销线','累计售罄率≥35%；退货率≤3%；评分≥4.60；无合规异常'),('D+14补货','2026-04-20','补货触发','累计售罄率≥45%且库存覆盖≤10天，二者同时满足才允许补货'),('D+28','2026-05-04','转正终审','售罄率≥70%；毛利率≥类目底线；退货率≤3%；评分≥4.60；无合规异常'),('D+28延展','2026-05-04','延长规则','55%~69.9%且无硬违规最多延长14天；不追加试销配额；<55%或硬违规退出'),('D+42','2026-05-18','延长期终验','仍按原试销配额70%判定，不重新放水')]
    write_table(ws,'附件01-3 新品试销门禁与补货触发线',['节点','日期','门禁','权威阈值/动作'],rows,[14,18,24,90])
    ws=wb.create_sheet('末位触发线')
    rows=[('T0','末位对象','类目内正常在售SKU按近90天GMV升序取ceil(20%)','每类6个→每类2个'),('T1','毛利','毛利率低于角色底线：引流18%/利润28%/形象24%','按售价与单位成本计算'),('T2','售罄','售罄率<55%','90天销量/(90天销量+期末库存)'),('T3','库存','库存周转天数>75天','期末库存/(90天销量/90)'),('T4','退货','退货率>4%','退货量/90天销量'),('T5','评分','商品评分<4.50','平台近90天有效评分'),('D1','决策','末位且触发≥2条立即汰换；末位但触发<2条观察30天；其余保留','观察失败转入汰换')]
    write_table(ws,'附件01-4 末位汰换触发线与决策矩阵',['编号','触发线','权威阈值','计算/决策口径'],rows,[10,18,66,58])
    ws=wb.create_sheet('执行日历')
    rows=[('2026-03-27','基准日','锁定候选池、绩效和库存快照'),('2026-03-31','方案提交','商品中心审批进出清单与预算'),('2026-04-01','汰换启动','立即汰换SKU停止补货并冻结新增营销；观察期开始'),('2026-04-06','新品上架','10个准入SKU首波试销上架'),('2026-04-08','清仓第一轮','立即汰换SKU第一轮降价'),('2026-04-20','D+14检查','试销继续/补货闸门；观察SKU中检'),('2026-04-22','清仓第二轮','未清库存第二轮降价'),('2026-04-30','观察复核','观察SKU未脱离末位或触发≥2条则转汰换'),('2026-05-04','D+28终审','新品转正/延长/退出'),('2026-05-15','批量处置','未完成清退库存转outlet/分销批量处置'),('2026-05-18','D+42终验','延长试销SKU终验'),('2026-05-31','退出复盘','完成汰换库存复盘与席位释放确认')]
    write_table(ws,'附件01-5 2026Q2货品进出执行日历',['日期','节点','动作'],rows,[18,24,96])
    save_wb(wb,os.path.join(ATT,'附件01_货品进出机制与阈值规则.xlsx'))

def build_a2():
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='候选池主数据'
    rows=[]
    for c in candidates:
        rows.append((c['sku'],c['name'],c['cat'],c['role'],float(c['price']),float(c['cost']),c['forecast'],c['demand'],c['repurchase'],c['fit'],c['margin_score'],c['supply'],c['compliance'],c['moq'],c['note']))
    write_table(ws,'附件02-1 新品候选池原始输入（18个SKU）',['候选SKU','品名','类目','拟任角色','零售价(元)','单位成本(元)','预测日销(件)','市场需求','复购潜力','角色契合','毛利竞争力','供应稳定','合规准备','MOQ(件)','评分证据'],rows,[13,32,14,12,13,13,15,11,11,11,13,11,11,11,56])
    ws=wb.create_sheet('类目毛利底线')
    rows=[(cat,pc(CAT_MARGIN_FLOOR[cat]),'候选SKU毛利率=(零售价-单位成本)/零售价；低于底线即硬拒绝') for cat in CATS]
    write_table(ws,'附件02-2 类目毛利率硬底线',['类目','毛利率底线','口径'],rows,[18,16,88])
    ws=wb.create_sheet('合规供应说明')
    rows=[(c['sku'],c['compliance'],c['supply'],c['note'],'合规<85或供应<75即硬拒绝') for c in candidates]
    write_table(ws,'附件02-3 合规与供应证据摘要',['候选SKU','合规准备','供应稳定','证据摘要','门槛提示'],rows,[14,12,12,76,42])
    ws=wb.create_sheet('数据字典')
    rows=[('预测日销','件/天','新品上市后28天稳态需求预测，不等于既有销量'),('五项评分','0~100','商品中心/类目运营/供应链联合评分'),('毛利竞争力','0~100','相对类目价格带与促销空间的综合评分；实际毛利率硬门槛另行计算'),('MOQ','件','供应商最小起订量；配额须向上取整'),('合规准备','0~100','注册、检测、标签、详情页、批次资料完备度'),('供应稳定','0~100','产能、交期、质量波动和备选供应能力')]
    write_table(ws,'附件02-4 字段口径字典',['字段','单位/范围','定义'],rows,[20,18,90])
    save_wb(wb,os.path.join(ATT,'附件02_新品候选池与准入评分.xlsx'))

def build_a3():
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='正常在售绩效'
    rows=[(r['sku'],r['name'],r['cat'],r['role'],float(r['price']),float(r['cost']),r['units'],r['inv'],r['ret'],float(r['rating']),'2025-12-27~2026-03-26') for r in active]
    write_table(ws,'附件03-1 正常在售SKU近90天原始绩效（36个）',['SKU','品名','类目','角色','售价(元)','单位成本(元)','90天销量(件)','期末库存(件)','退货量(件)','评分','数据窗口'],rows,[13,30,14,10,12,14,15,15,13,10,28])
    ws=wb.create_sheet('既存清仓管道')
    rows=[(r['sku'],r['name'],r['cat'],r['role'],float(r['price']),float(r['cost']),r['units'],r['inv'],r['ret'],float(r['rating']),r['note']) for r in clearance]
    write_table(ws,'附件03-2 既存清仓SKU近90天绩效（4个）',['SKU','品名','类目','角色','售价(元)','单位成本(元)','90天销量(件)','期末库存(件)','退货量(件)','评分','清仓原因'],rows,[13,30,14,10,12,14,15,15,13,10,42])
    ws=wb.create_sheet('数据口径')
    rows=[('正常在售','36个常规SKU，参与末位20%筛选与角色贡献勾稽'),('既存清仓','4个SKU已在退出管道，不参与末位筛选，不占常规槽位，但计入清仓角色贡献'),('销量口径','90天确认收货销量；退货量单独列示，不从销量中预扣'),('库存口径','2026-03-26 24:00可售期末库存；不含在途'),('评分口径','平台近90天有效商品评分')]
    write_table(ws,'附件03-3 在售绩效数据口径',['主题','口径'],rows,[22,110])
    save_wb(wb,os.path.join(ATT,'附件03_在售SKU近90天绩效.xlsx'))

def build_a4():
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='类目容量席位'
    rows=[]
    for cat in CATS:
        rows.append((cat,len(by_cat[cat]),CAT_CAP[cat],NEW_CAT_QUOTA[cat],'常规SKU容量；既存清仓不占槽','新品席位是上限，不是必须填满'))
    rows.append(('合计',36,40,sum(NEW_CAT_QUOTA.values()),'常规SKU总容量40个','全球试销席位另限10个'))
    write_table(ws,'附件04-1 类目容量与新品席位',['类目','当前正常SKU数','常规容量上限','Q2新品席位上限','容量口径','使用说明'],rows,[16,17,17,18,52,50])
    ws=wb.create_sheet('角色目标区间')
    rows=[('引流','25%~35%','承担拉新和高频入口；不等于低毛利'),('利润','45%~55%','承担毛利贡献；需控制退货与库存'),('形象','15%~25%','承担品牌与高客单形象；周转可较低但需门禁'),('清仓','≤3%','退出管道占比应受控；不参与末位筛选')]
    write_table(ws,'附件04-2 角色贡献目标区间',['角色','近90天GMV目标区间','治理含义'],rows,[16,24,86])
    ws=wb.create_sheet('容量口径')
    rows=[('常规槽位','只计正常在售SKU；新品准入后计入；立即汰换自停补后释放'),('既存清仓','不占常规槽位；单独跟踪库存和清退死线'),('容量缓冲','常规槽位上限40个；方案后应保留至少2个缓冲'),('类目容量','分类目上限不得突破；全球试销席位是运营带宽约束')]
    write_table(ws,'附件04-3 SKU容量口径',['主题','口径'],rows,[20,108])
    save_wb(wb,os.path.join(ATT,'附件04_类目配额与角色贡献基线.xlsx'))

def build_a5():
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='预算参数'
    rows=[('试销采购预算',float(PROCUREMENT_CAP),'元','10个准入SKU采购成本合计不得超预算'),('试销营销预算',float(MARKETING_CAP),'元','按角色费率从配额货值计提'),('预算基准日','2026-03-27','-','Q2首波试销资源包'),('采购成本口径','试销配额×单位成本','元','未售部分保留为期末库存成本'),('D+28达标口径','逐SKU ceil(试销配额×70%)','件','先逐SKU上取整再汇总')]
    write_table(ws,'附件05-1 试销预算与核算参数',['参数','数值','单位','使用口径'],rows,[24,18,12,82])
    ws=wb.create_sheet('营销费率')
    rows=[(r,pc(MKT_RATE[r]),'营销资源=试销配额×零售价×费率；用于预算上限，不代表实际花费') for r in ['引流','利润','形象']]
    write_table(ws,'附件05-2 试销营销费率',['角色','费率','口径'],rows,[16,14,92])
    ws=wb.create_sheet('清仓执行资源')
    rows=[('2026-04-01','停止补货/冻结新增营销','立即汰换SKU'),('2026-04-08','第一轮降价15%','优先处理库存周转>75天SKU'),('2026-04-22','第二轮降价30%','仍滞销SKU进入深清'),('2026-05-15','outlet/分销批量处置','剩余库存批量转出'),('2026-05-31','退出复盘','确认库存释放、损失与槽位')]
    write_table(ws,'附件05-3 汰换清仓执行节奏',['日期','动作','适用范围'],rows,[18,42,70])
    ws=wb.create_sheet('库存成本口径')
    rows=[('立即汰换库存成本','期末库存×单位成本','用于衡量退出治理占用，不等于最终减值损失'),('观察库存成本','期末库存×单位成本','观察期不得追加补货'),('既存清仓库存成本','期末库存×单位成本','既存退出管道单独跟踪'),('库存周转天数','期末库存/(90天销量/90)','末位触发线T3'),('售罄率','90天销量/(90天销量+期末库存)','末位触发线T2')]
    write_table(ws,'附件05-4 库存与周转核算口径',['指标','公式/口径','使用说明'],rows,[26,58,66])
    save_wb(wb,os.path.join(ATT,'附件05_试销预算库存与执行资源.xlsx'))

# ============ 交付物 ============
def build_deliverable():
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='决策总表'
    rows=[
('候选决策','准入试销',len(admitted),'NP-S01/NP-D01/NP-H01/NP-D02/NP-T02/NP-T01/NP-H02/NP-S02/NP-F01/NP-B01'),
('候选决策','席位候补',len(seat_reserve),'NP-B02；达82分但全球10个试销席位已满'),
('候选决策','评分候补',len(score_reserve),'NP-H03/NP-D03/NP-B03/NP-D04；低于82分，不自动补位'),
('候选决策','拒绝',len(rejected),'NP-F02合规82；NP-S03供应73；NP-T03综合72.5'),
('试销资源','试销配额',TRIAL_UNITS,'件；28天首波'),
('试销资源','采购成本/预算',f'{fmoney(BUY_COST)}/{fmoney(PROCUREMENT_CAP)}元',f'利用率{qh(BUY_COST/PROCUREMENT_CAP*100,CENT)}%'),
('试销资源','营销资源/预算',f'{fmoney(MKT_COST)}/{fmoney(MARKETING_CAP)}元',f'利用率{qh(MKT_COST/MARKETING_CAP*100,CENT)}%'),
('D+28达标','销量/GMV/毛利',f'{D28_UNITS}件/{fmoney(D28_GMV)}元/{fmoney(D28_GP)}元',f'净贡献{fmoney(NET_CONTRIBUTION)}元；ROI={qh(ROI,Decimal("0.01"))}'),
('汰换决策','立即汰换',len(immediate),'NB-D06/MF-105/MF-106/SF-205/HC-306/TY-405/TY-406/TR-506'),
('汰换决策','观察30天',len(observed),'NB-D05/SF-206/HC-305/TR-505'),
('汰换决策','保留',len(retained),'其余正常在售SKU'),
('槽位闭合','36-8+10',f'{POST_SLOTS}/40','保留2个常规槽位缓冲'),
('库存治理','退出治理库存',f'{EXIT_GOVERN_UNITS}件/{fmoney(EXIT_GOVERN_COST)}元','立即汰换+既存清仓；观察库存另列'),
]
    write_table(ws,'决策总表｜2026Q2新品引入与末位汰换',['主题','指标','结果','说明'],rows,[18,24,42,88])
    ws=wb.create_sheet('新品准入评分')
    rows=[]
    for c in sorted(candidates,key=lambda x:(x.get('rank',99),-x['score'],x['sku'])):
        rows.append((c['sku'],c['name'],c['cat'],c['role'],pc(c['gm']),c['compliance'],c['supply'],float(c['score']),c.get('rank','-'),c['decision'],c['reason']))
    write_table(ws,'新品准入评分｜硬门槛+综合分+席位决策',['候选SKU','品名','类目','拟任角色','毛利率','合规','供应','综合分','准入排序','决策','原因'],rows,[13,30,13,12,11,9,9,11,11,13,66])
    ws=wb.create_sheet('试销配额与预算')
    rows=[]
    for c in admitted:
        rows.append((c['sku'],c['cat'],c['role'],float(c['score']),float(c['coef']),c['forecast'],c['base'],c['moq'],c['quota'],moneyf(c['buy_cost']),moneyf(c['retail_value']),moneyf(c['marketing']),c['d14_units'],c['replenish_units'],c['d28_units'],moneyf(c['d28_gmv']),moneyf(c['d28_gp'])))
    rows.append(('合计','','','', '', '', '', '',TRIAL_UNITS,moneyf(BUY_COST),moneyf(RETAIL_VALUE),moneyf(MKT_COST),D14_UNITS,REPLENISH_UNITS,D28_UNITS,moneyf(D28_GMV),moneyf(D28_GP)))
    write_table(ws,'试销配额与预算｜MOQ上取整+D+28倒推',['SKU','类目','角色','综合分','信心系数','预测日销','基础量','MOQ','试销配额','采购成本','配额货值','营销资源','D+14 35%量','补货45%量','D+28 70%量','D+28 GMV','D+28毛利'],rows,[13,12,10,10,11,11,10,9,11,13,13,13,13,13,13,13,13])
    ws=wb.create_sheet('试销门禁日历')
    rows=[('2026-04-06','D0上架','10个准入SKU','资质/详情页/批次/库存100% ready'),('2026-04-20','D+14继续线','逐SKU售罄率≥35%','全cohort参考量1,031件；按SKU判定不是按合计判定'),('2026-04-20','D+14补货线','售罄率≥45%且库存覆盖≤10天','全cohort参考量1,326件；双条件同时满足'),('2026-05-04','D+28转正线','售罄率≥70%+毛利率≥类目底线+退货率≤3%+评分≥4.60+无合规异常','全cohort参考量2,062件；逐SKU上取整'),('2026-05-04','D+28延展线','55%~69.9%且无硬违规','最多延长14天；不追加试销配额'),('2026-05-18','D+42终验','仍按原配额70%判定','不重新放水')]
    write_table(ws,'试销门禁日历｜D+14/D+28/D+42',['日期','节点','阈值','执行口径'],rows,[18,20,58,88])
    ws=wb.create_sheet('末位汰换触发')
    rows=[]
    for r in active:
        rows.append((r['sku'],r['name'],r['cat'],r['role'],moneyf(r['revenue']),'是' if r['bottom'] else '否',pc(r['gm']),pc(r['st']),float(qh(r['invdays'])),pc(r['rr']),float(r['rating']),'；'.join(r['triggers']) or '无',len(r['triggers']),r['decision'],r['inv'],moneyf(D(r['inv'])*r['cost'])))
    write_table(ws,'末位汰换触发｜36个正常在售SKU',['SKU','品名','类目','角色','近90天GMV','末位对象','毛利率','售罄率','库存周转天数','退货率','评分','触发线明细','触发数','决策','期末库存','库存成本'],rows,[13,28,13,10,14,11,10,10,15,10,9,58,9,12,12,13])
    ws=wb.create_sheet('进出槽位闭合')
    rows=[]
    for cat in CATS:
        rows.append((cat,len(by_cat[cat]),sum(1 for r in immediate if r['cat']==cat),used_cat[cat],post_cat[cat],CAT_CAP[cat],'达标' if post_cat[cat]<=CAT_CAP[cat] else '超容量'))
    rows += [('合计',36,len(immediate),len(admitted),POST_SLOTS,40,'达标；缓冲2个'),('库存闭合','立即汰换',IMM_UNITS,moneyf(IMM_COST),'','','期末库存×单位成本'),('库存闭合','观察30天',OBS_UNITS,moneyf(OBS_COST),'','','观察期不得追加补货'),('库存闭合','既存清仓',CLR_UNITS,moneyf(CLR_COST),'','','不占常规槽位'),('库存闭合','退出治理合计',EXIT_GOVERN_UNITS,moneyf(EXIT_GOVERN_COST),'','','立即汰换+既存清仓')]
    write_table(ws,'进出槽位闭合｜常规SKU容量=40',['类目/指标','当前SKU/对象','汰换SKU/库存件数','准入SKU/库存成本','期末SKU/治理合计','容量上限','校验/说明'],rows,[16,18,20,20,20,12,48])
    ws=wb.create_sheet('角色贡献勾稽')
    rows=[]
    for role in ['引流','利润','形象','清仓']:
        rows.append(('角色',role,role_cnt[role],moneyf(role_rev[role]),f'{qh(role_rev[role]/TOTAL_GMV*100)}%','角色GMV合计=近90天总GMV'))
    for cat in CATS:
        rev=sum((r['revenue'] for r in active if r['cat']==cat),D0)
        rows.append(('类目',cat,6,moneyf(rev),f'{qh(rev/NORMAL_GMV*100)}%','仅占正常在售SKU；清仓另计'))
    rows.append(('合计','全部角色',40,moneyf(TOTAL_GMV),'100.0%','36个正常在售+4个既存清仓'))
    write_table(ws,'角色贡献勾稽｜近90天GMV闭合',['维度','对象','SKU数','近90天GMV(元)','占比','勾稽说明'],rows,[12,16,10,18,12,66])
    ws=wb.create_sheet('口径与边界')
    rows=[('机制边界','本方案管理准入、试销、转正、观察、退出；不重新规划品类角色矩阵或宽度深度'),('时间口径','基准日2026-03-27；近90天=2025-12-27~2026-03-26'),('容量口径','常规SKU容量只计正常在售；4个既存清仓SKU不占常规槽位'),('准入边界','NP-B02达到82分但受全球10席限制；评分候补不自动补位'),('试销边界','试销配额是首波采购量，不保证全部销售；D+28按逐SKU 70%上取整'),('汰换边界','末位是类目内GMV相对排名；立即汰换须同时满足末位+触发≥2条'),('库存边界','库存成本为期末库存×单位成本，用于占用测算，不等于最终减值损失'),('接续边界','观察SKU失败后优先释放席位给NP-B02；评分候补须下一周期补证据复审')]
    write_table(ws,'口径与边界',['主题','声明'],rows,[22,112])
    save_wb(wb,os.path.join(DEL,'棉朵BloomBaby2026Q2新品引入与末位汰换机制.xlsx'))

for fn in [build_a1,build_a2,build_a3,build_a4,build_a5,build_deliverable]:
    fn()

stats={
 'meta':{'tid':'7709037547015474998','baseline_date':'2026-03-27','window':'2025-12-27~2026-03-26','mechanism':'新品引入+末位汰换生命周期进出机制'},
 'role_contribution':{'total_gmv':float(TOTAL_GMV),'normal_gmv':float(NORMAL_GMV),'clearance_gmv':float(CLEAR_GMV),'roles':{r:{'sku_count':role_cnt[r],'gmv':float(role_rev[r]),'share_pct':float(qh(role_rev[r]/TOTAL_GMV*100))} for r in ['引流','利润','形象','清仓']}},
 'candidate_decisions':{'admitted':[c['sku'] for c in admitted],'seat_reserve':[c['sku'] for c in seat_reserve],'score_reserve':[c['sku'] for c in score_reserve],'rejected':[c['sku'] for c in rejected],'qualified_order':[(c['sku'],float(c['score'])) for c in qualified]},
 'trial':{'units':TRIAL_UNITS,'purchase_cost':float(BUY_COST),'retail_value':float(RETAIL_VALUE),'marketing_cost':float(MKT_COST),'purchase_budget_utilization_pct':float(qh(BUY_COST/PROCUREMENT_CAP*100,CENT)),'marketing_budget_utilization_pct':float(qh(MKT_COST/MARKETING_CAP*100,CENT)),'d14_units':D14_UNITS,'replenish_units':REPLENISH_UNITS,'d28_units':D28_UNITS,'d28_gmv':float(D28_GMV),'d28_cogs':float(D28_COGS),'d28_gross_profit':float(D28_GP),'net_contribution':float(NET_CONTRIBUTION),'roi':float(qh(ROI,Decimal('0.01'))),'remaining_inventory_cost':float(REMAIN_INV_COST),'full_quota_gross_profit':float(FULL_GP),'full_quota_net_contribution':float(FULL_NET),'quota_rows':[{ 'sku':c['sku'],'score':float(c['score']),'coef':float(c['coef']),'base':c['base'],'moq':c['moq'],'quota':c['quota'],'purchase_cost':float(c['buy_cost'])} for c in admitted]},
 'elimination':{'bottom_count':sum(1 for r in active if r['bottom']),'immediate':[r['sku'] for r in immediate],'observed':[r['sku'] for r in observed],'retained_count':len(retained),'immediate_gmv':float(IMM_REV),'immediate_inventory_units':IMM_UNITS,'immediate_inventory_cost':float(IMM_COST),'observed_inventory_units':OBS_UNITS,'observed_inventory_cost':float(OBS_COST),'trigger_counts':{r['sku']:len(r['triggers']) for r in immediate}},
 'slot_closure':{'formula':'36-8+10=38<=40','current_regular':36,'immediate_exit':len(immediate),'admitted':len(admitted),'post_slots':POST_SLOTS,'capacity':40,'post_by_category':post_cat},
 'inventory':{'clearance_units':CLR_UNITS,'clearance_cost':float(CLR_COST),'exit_governance_units':EXIT_GOVERN_UNITS,'exit_governance_cost':float(EXIT_GOVERN_COST),'observed_units':OBS_UNITS,'observed_cost':float(OBS_COST)}
}
with open(os.path.join(HERE,'stats.json'),'w',encoding='utf-8') as f:
    json.dump(stats,f,ensure_ascii=False,indent=2)
print('write stats.json',os.path.getsize(os.path.join(HERE,'stats.json')))
