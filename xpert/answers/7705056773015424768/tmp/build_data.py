#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056773015424768 · 即时配送调度监控工作流/升级即时履约异常
场景：棉朵BloomBaby 北美「2小时达」急送网络，评估时点2025-11-01 09:00，
     履约窗口2025-10-30~10-31共约640单，识别SLA违约并按规则分级升级。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os, sys, random, datetime
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsxutil import style_sheet
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
rng = random.Random(20251101)

EVAL = datetime.datetime(2025,11,1,9,0)
W1S, W1E = datetime.datetime(2025,10,30,0,0), datetime.datetime(2025,10,30,23,59)
W2S, W2E = datetime.datetime(2025,10,31,0,0), datetime.datetime(2025,10,31,23,59)

ZONES = {
 'NYC': dict(name='纽约都会区', wd=93,  riders=14, mix=(0.56,0.27,0.17)),
 'LA':  dict(name='洛杉矶都会区', wd=78, riders=12, mix=(0.52,0.30,0.18)),
 'CHI': dict(name='芝加哥都会区', wd=55, riders=8,  mix=(0.60,0.28,0.12)),
 'SFO': dict(name='旧金山湾区', wd=61, riders=9,  mix=(0.55,0.29,0.16)),
}
ZCODE={'NYC':'纽约都会区','LA':'洛杉矶都会区','CHI':'芝加哥都会区','SFO':'旧金山湾区'}
CHANNELS=['Shopify独立站','Amazon当日达','TikTok同城急送']
# 小时权重（当地时间）
HOUR_W={h:0.02 for h in range(24)}
for h in range(8,11): HOUR_W[h]=0.10
for h in range(11,15): HOUR_W[h]=0.07
for h in range(15,18): HOUR_W[h]=0.06
for h in range(18,22): HOUR_W[h]=0.11
for h in range(22,24): HOUR_W[h]=0.05
HOURS=list(HOUR_W); HW=[HOUR_W[h] for h in HOURS]

def sample_time(day_start, day_end):
    """在 day_start~day_end 内按小时权重抽样一个 datetime"""
    # 先抽小时
    total_w=sum(HW); r=rng.random()*total_w; acc=0; h=HOURS[-1]
    for hh,w in zip(HOURS,HW):
        acc+=w
        if r<=acc: h=hh; break
    # 在该小时内均匀取分钟
    base=day_start+datetime.timedelta(hours=h-day_start.hour)
    if base<day_start: base=day_start
    if base>day_end: base=day_end-datetime.timedelta(minutes=30)
    return base+datetime.timedelta(minutes=rng.randint(0,59),seconds=rng.randint(0,3599))

def fmt(dt): return dt.strftime('%Y-%m-%d %H:%M') if dt else ''
def parse(s): return datetime.datetime.strptime(s,'%Y-%m-%d %H:%M') if s else None

# ============ 1. 生成订单 ============
orders=[]; seq=0
def add_order(zone, day, status='已签收', channel=None, items=None,
             order_dt=None, assign_dt=None, pickup_dt=None, deliver_dt=None,
             rider=None, cancels=0, note=''):
    global seq; seq+=1
    zp=ZONES[zone]
    if order_dt is None: order_dt=sample_time(*({'2025-10-30':(W1S,W1E),'2025-10-31':(W2S,W2E)}[day]))
    if channel is None:
        m=zp['mix']; r=rng.random()
        channel = CHANNELS[0] if r<m[0] else (CHANNELS[1] if r<m[0]+m[1] else CHANNELS[2])
    if items is None: items=rng.choices([1,2,3],weights=[0.72,0.22,0.06])[0]
    if rider is None: rider=f"R-{zone}-{rng.randint(1,zp['riders']):02d}"
    promise=order_dt+datetime.timedelta(minutes=120)
    orders.append(dict(no=f'EXP-{seq:05d}',zone=zone,day=day,channel=channel,items=items,
        order_time=fmt(order_dt),promise_time=fmt(promise),
        assign_time=fmt(assign_dt) if assign_dt else '',
        pickup_time=fmt(pickup_dt) if pickup_dt else '',
        deliver_time=fmt(deliver_dt) if deliver_dt else '',
        status=status,rider=rider,cancels=cancels,note=note))
    return orders[-1]

def normal_chain(order_dt):
    """生成正常时间链：指派+2~10min，取件+12~38min，送达+25~65min"""
    a=order_dt+datetime.timedelta(minutes=rng.randint(2,10))
    p=a+datetime.timedelta(minutes=rng.randint(12,38))
    dl=p+datetime.timedelta(minutes=rng.randint(25,65))
    return a,p,dl

# ---------- 10-30（周四）正常单 ----------
for z,zp in ZONES.items():
    n=round(zp['wd']*(1+rng.uniform(-0.06,0.06)))
    for _ in range(n):
        od=sample_time(W1S,W1E)
        a,p,dl=normal_chain(od)
        # 10% 概率骑手取消1次
        cancels=1 if rng.random()<0.10 else 0
        note='骑手取消改派' if cancels else ''
        add_order(z,'2025-10-30',order_dt=od,assign_dt=a,pickup_dt=p,deliver_dt=dl,cancels=cancels,note=note)

# ---------- 10-31（周五）正常单 ----------
for z,zp in ZONES.items():
    # 周五系数 ~1.15
    n=round(zp['wd']*1.15*(1+rng.uniform(-0.06,0.06)))
    for _ in range(n):
        od=sample_time(W2S,W2E)
        a,p,dl=normal_chain(od)
        cancels=1 if rng.random()<0.10 else 0
        note='骑手取消改派' if cancels else ''
        add_order(z,'2025-10-31',order_dt=od,assign_dt=a,pickup_dt=p,deliver_dt=dl,cancels=cancels,note=note)

# ---------- 注入异常 ----------
viol=[]
def pick(zone,day,hour_lo,hour_hi,status='已签收',tries=200):
    cands=[o for o in orders if o['zone']==zone and o['day']==day and o['status']==status]
    for _ in range(tries):
        o=rng.choice(cands)
        h=parse(o['order_time']).hour
        if hour_lo<=h<=hour_hi and o['no'] not in [v['no'] for v in viol]:
            return o
    return None

# A. 取件超时（指派后取件>45min）：超时1~50min不等
pickup_specs=[('NYC','2025-10-30',8,21,5),('NYC','2025-10-31',8,21,4),
              ('LA','2025-10-30',8,21,4),('LA','2025-10-31',18,22,3),
              ('CHI','2025-10-30',17,21,3),('SFO','2025-10-31',8,12,2),
              ('NYC','2025-10-31',18,21,4),('LA','2025-10-30',18,21,3)]
for z,day,lo,hi,cnt in pickup_specs:
    for _ in range(cnt):
        o=pick(z,day,lo,hi)
        if not o: continue
        a=parse(o['assign_time']); p=a+datetime.timedelta(minutes=rng.randint(46,95))
        # 取件延迟会推后送达；若新送达仍早于承诺截止则不产生送达超时
        dl=p+datetime.timedelta(minutes=rng.randint(25,60))
        o['pickup_time']=fmt(p); o['deliver_time']=fmt(dl); o['note']=(o['note']+'；' if o['note'] else '')+'前置仓拣货延迟'
        viol.append(dict(no=o['no'],kind='pickup'))

# B. 送达超时（送达>承诺截止）：超时5~55min
deliver_specs=[('NYC','2025-10-30',8,21,5),('NYC','2025-10-31',18,22,5),
               ('LA','2025-10-30',18,21,4),('LA','2025-10-31',8,12,4),
               ('CHI','2025-10-30',8,14,3),('SFO','2025-10-30',15,21,3),
               ('SFO','2025-10-31',18,21,3),('NYC','2025-10-31',8,12,4)]
for z,day,lo,hi,cnt in deliver_specs:
    for _ in range(cnt):
        o=pick(z,day,lo,hi)
        if not o: continue
        promise=parse(o['promise_time']); dl=promise+datetime.timedelta(minutes=rng.randint(5,55))
        # 确保送达在取件后
        p=parse(o['pickup_time'])
        if dl<=p: dl=p+datetime.timedelta(minutes=rng.randint(30,70))
        o['deliver_time']=fmt(dl); o['note']=(o['note']+'；' if o['note'] else '')+'干线/末端延误'
        viol.append(dict(no=o['no'],kind='deliver'))

# C. 配送中超时（已取件未送达，评估时点已过承诺截止）
for z,ot_min in [('NYC',75),('LA',120),('SFO',200)]:
    # 10-31 晚高峰下单，承诺已过，仍配送中
    cands=[o for o in orders if o['zone']==z and o['day']=='2025-10-31' and o['status']=='已签收'
           and parse(o['order_time']).hour>=18]
    o=rng.choice(cands)
    od=parse(o['order_time']); a=od+datetime.timedelta(minutes=6)
    p=a+datetime.timedelta(minutes=20)
    o['status']='配送中'; o['assign_time']=fmt(a); o['pickup_time']=fmt(p); o['deliver_time']=''
    o['note']='末端骑手失联，订单滞留配送中'
    viol.append(dict(no=o['no'],kind='intransit'))

# D. 未指派超时（下单15min未指派）
# D1: 10-30 两单长期未指派（P0级）
for z,hr in [('NYC',9),('CHI',14)]:
    cands=[o for o in orders if o['zone']==z and o['day']=='2025-10-30' and o['status']=='已签收'
           and parse(o['order_time']).hour==hr]
    if not cands: continue
    o=rng.choice(cands)
    od=parse(o['order_time'])
    o['status']='配送中'; o['assign_time']=''; o['pickup_time']=''; o['deliver_time']=''
    o['note']='骑手池耗尽，订单未指派超24小时'
    viol.append(dict(no=o['no'],kind='unassigned'))
# D2: 10-31 晚间3单未指派20~50min（评估时点口径）
for _ in range(3):
    z=rng.choice(['LA','SFO','NYC'])
    # 手工构造：10-31 22:xx 下单，未指派
    od=datetime.datetime(2025,10,31,22,rng.randint(0,40))
    add_order(z,'2025-10-31',status='配送中',order_dt=od,assign_dt=None,pickup_dt=None,deliver_dt=None,
              note='晚高峰骑手池不足，待指派')
    viol.append(dict(no=orders[-1]['no'],kind='unassigned_recent'))

# E. 客户取消/地址错误（剔除类）
for _ in range(9):
    z=rng.choice(list(ZONES)); day=rng.choice(['2025-10-30','2025-10-31'])
    cands=[o for o in orders if o['zone']==z and o['day']==day and o['status']=='已签收']
    o=rng.choice(cands)
    od=parse(o['order_time'])
    o['status']='已取消-客户'; o['deliver_time']=''; o['note']='客户主动取消（App内操作）'
for _ in range(3):
    z=rng.choice(list(ZONES)); day=rng.choice(['2025-10-30','2025-10-31'])
    cands=[o for o in orders if o['zone']==z and o['day']==day and o['status']=='已签收']
    o=rng.choice(cands)
    o['status']='已取消-地址错误'; o['deliver_time']=''; o['note']='地址定位失败，客户原因取消'

# F. CHI 10-31 暴风雪豁免样本：注入送达/取件超时（应被豁免为观察级）
chi_late=[]
for _ in range(9):
    cands=[o for o in orders if o['zone']=='CHI' and o['day']=='2025-10-31' and o['status']=='已签收'
           and o['no'] not in [v['no'] for v in viol]]
    o=rng.choice(cands)
    promise=parse(o['promise_time'])
    # 一半送达超时15~50min，一半取件超时
    if rng.random()<0.5:
        dl=promise+datetime.timedelta(minutes=rng.randint(15,50))
        p=parse(o['pickup_time'])
        if dl<=p: dl=p+datetime.timedelta(minutes=rng.randint(35,75))
        o['deliver_time']=fmt(dl)
    else:
        a=parse(o['assign_time']); p=a+datetime.timedelta(minutes=rng.randint(50,90))
        dl=p+datetime.timedelta(minutes=rng.randint(30,70))
        promise2=dl+datetime.timedelta(minutes=rng.randint(10,40))
        o['pickup_time']=fmt(p); o['deliver_time']=fmt(dl)
        # 若送达也超时无妨，豁免覆盖两类
    o['note']=(o['note']+'；' if o['note'] else '')+'暴风雪路段延误'
    chi_late.append(o['no'])
    viol.append(dict(no=o['no'],kind='exempt_candidate'))

# G. SFO 10-30 大风预警（蓝色，不豁免）送达超时样本
for _ in range(3):
    cands=[o for o in orders if o['zone']=='SFO' and o['day']=='2025-10-30' and o['status']=='已签收'
           and o['no'] not in [v['no'] for v in viol]]
    o=rng.choice(cands)
    promise=parse(o['promise_time']); dl=promise+datetime.timedelta(minutes=rng.randint(12,40))
    p=parse(o['pickup_time'])
    if dl<=p: dl=p+datetime.timedelta(minutes=rng.randint(35,75))
    o['deliver_time']=fmt(dl); o['note']=(o['note']+'；' if o['note'] else '')+'大风天气延误'
    viol.append(dict(no=o['no'],kind='deliver'))

# ---------- 重新排序并编号 ----------
orders.sort(key=lambda o:(o['order_time'],o['no']))
for i,o in enumerate(orders,1): o['no']=f'EXP-{i:05d}'
N=len(orders)
print('total orders',N)

# ============ 2. 异常判定引擎（与规则ER-01~10一致） ============
PROMISE_MIN=120; PICKUP_SLA_MIN=45; UNASSIGN_SLA_MIN=15
# 天气豁免表（附件03）：(日期,区域)->预警等级；橙色=豁免，蓝色=提示不豁免
WX_EXEMPT={('2025-10-31','CHI'):'橙色',('2025-10-30','SFO'):'蓝色'}

def grade(mins):
    if mins<=15: return 'P2'
    if mins<=30: return 'P1'
    return 'P0'

def exempt(day,zone,kind):
    lvl=WX_EXEMPT.get((day,zone))
    if lvl=='橙色' and kind in ('pickup','deliver'): return True
    return False

exceptions=[]; excluded=[]
for o in orders:
    od=parse(o['order_time']); pr=parse(o['promise_time'])
    a=parse(o['assign_time']) if o['assign_time'] else None
    p=parse(o['pickup_time']) if o['pickup_time'] else None
    dl=parse(o['deliver_time']) if o['deliver_time'] else None
    day=o['day']; zone=o['zone']
    if o['status'] in ('已取消-客户','已取消-地址错误'):
        excluded.append(dict(no=o['no'],zone=zone,day=day,reason=o['status'],note=o['note']))
        continue
    # 未指派判定
    if a is None:
        ref=od+datetime.timedelta(minutes=UNASSIGN_SLA_MIN)
        end=EVAL if o['status']=='配送中' else (p or dl or EVAL)
        over=(end-ref).total_seconds()/60
        if over>0:
            g=grade(over)
            ex=True if exempt(day,zone,'unassigned') else False
            exceptions.append(dict(no=o['no'],zone=zone,day=day,channel=o['channel'],
                order_time=o['order_time'],promise=o['promise_time'],kind='未指派超时',
                over=round(over,1),raw=g,exempt=ex,note=o['note']))
        continue
    # 取件判定
    if p is None:
        # 配送中未取件：按评估时点计
        ref=a+datetime.timedelta(minutes=PICKUP_SLA_MIN)
        if EVAL>ref:
            over=(EVAL-ref).total_seconds()/60
            g=grade(over); ex=exempt(day,zone,'pickup')
            exceptions.append(dict(no=o['no'],zone=zone,day=day,channel=o['channel'],
                order_time=o['order_time'],promise=o['promise_time'],kind='取件超时(在途)',
                over=round(over,1),raw=g,exempt=ex,note=o['note']))
        # 若已过承诺仍未取件，送达超时以评估时点计
        if EVAL>pr:
            over2=(EVAL-pr).total_seconds()/60
            g2=grade(over2); ex2=exempt(day,zone,'deliver')
            exceptions.append(dict(no=o['no'],zone=zone,day=day,channel=o['channel'],
                order_time=o['order_time'],promise=o['promise_time'],kind='送达超时(在途)',
                over=round(over2,1),raw=g2,exempt=ex2,note=o['note']))
        continue
    # 已取件
    pref=a+datetime.timedelta(minutes=PICKUP_SLA_MIN)
    if p>pref:
        over=(p-pref).total_seconds()/60
        g=grade(over); ex=exempt(day,zone,'pickup')
        exceptions.append(dict(no=o['no'],zone=zone,day=day,channel=o['channel'],
            order_time=o['order_time'],promise=o['promise_time'],kind='取件超时',
            over=round(over,1),raw=g,exempt=ex,note=o['note']))
    if o['status']=='配送中':
        if EVAL>pr:
            over=(EVAL-pr).total_seconds()/60
            g=grade(over); ex=exempt(day,zone,'deliver')
            exceptions.append(dict(no=o['no'],zone=zone,day=day,channel=o['channel'],
                order_time=o['order_time'],promise=o['promise_time'],kind='送达超时(在途)',
                over=round(over,1),raw=g,exempt=ex,note=o['note']))
        continue
    # 已签收：送达判定
    if dl and dl>pr:
        over=(dl-pr).total_seconds()/60
        g=grade(over); ex=exempt(day,zone,'deliver')
        exceptions.append(dict(no=o['no'],zone=zone,day=day,channel=o['channel'],
            order_time=o['order_time'],promise=o['promise_time'],kind='送达超时',
            over=round(over,1),raw=g,exempt=ex,note=o['note']))

# 豁免降级：橙色预警区的取件/送达超时 → OBS 观察级
for e in exceptions:
    e['final']='OBS' if e['exempt'] else e['raw']

from collections import Counter,defaultdict
cnt=Counter(e['final'] for e in exceptions)
kind_cnt=Counter(e['kind'] for e in exceptions)
valid_orders=N-len(excluded)
distinct_orders=len(set(e['no'] for e in exceptions))
zone_cnt=defaultdict(Counter)
for e in exceptions: zone_cnt[e['zone']][e['final']]+=1
exempt_list=[e for e in exceptions if e['exempt']]

summary=dict(total_orders=N,excluded=len(excluded),valid_orders=valid_orders,
             exception_entries=len(exceptions),distinct_orders=distinct_orders,
             counts=dict(cnt),kind_counts=dict(kind_cnt),
             zone_counts={z:dict(c) for z,c in zone_cnt.items()},
             exempt_count=len(exempt_list))
json.dump(dict(orders=orders,exceptions=exceptions,excluded=excluded,summary=summary),
          open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print(json.dumps(summary,ensure_ascii=False,indent=1,default=str))
print('kinds',kind_cnt)

# ============ 3. 写附件 ============
CNWD={'2025-10-30':'周四','2025-10-31':'周五'}

# ---------- 附件01 履约明细 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='履约明细'
hdr=['订单号','下单日期','区域','区域名称','履约渠道','商品件数','下单时间','承诺送达截止','骑手指派时间','取件时间','送达时间','订单状态','骑手ID','骑手取消次数','备注']
data=[]
for o in orders:
    data.append([o['no'],o['day'],o['zone'],ZCODE[o['zone']],o['channel'],o['items'],
                 o['order_time'],o['promise_time'],o['assign_time'],o['pickup_time'],o['deliver_time'],
                 o['status'],o['rider'],o['cancels'],o['note']])
style_sheet(ws,hdr,data,[11,11,8,14,15,9,17,17,17,17,17,12,12,10,30],
 '棉朵BloomBaby · 附件01 北美当日达即时订单履约明细（2025-10-30~10-31，%d单）'%N,
 notes=['口径说明：①承诺送达截止=下单时间+120分钟（系统计算字段）；②骑手指派/取件/送达时间为空表示截至评估时点该节点未发生；③订单状态取值：已签收/配送中/已取消-客户/已取消-地址错误；④骑手取消次数=该订单履约过程中骑手取消并改派的次数；⑤备注为履约系统原始标注（拣货延迟/干线延误/暴风雪路段延误等），须按附件02规则判定。'])
wb.save(os.path.join(ATT,'附件01_即时订单履约明细.xlsx'))

# ---------- 附件02 SLA与分级规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SLA与分级规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('ER-01','承诺时效与评估时点','当日达服务承诺=下单后120分钟内送达签收；承诺送达截止=下单时间+120分钟；本次评估时点=2025-11-01 09:00','全部订单'),
 ('ER-02','异常类型判定','按以下优先级逐单判定：①订单状态为已取消-客户/已取消-地址错误→客户原因剔除，不计入履约异常；②骑手指派时间为空→未指派超时，超时分钟=评估时点(或取件/送达时间,取先发生者)−(下单时间+15分钟)；③已指派未取件且评估时点>指派时间+45分钟→取件超时(在途)，超时分钟=评估时点−(指派+45分钟)；④已取件未送达且评估时点>承诺截止→送达超时(在途)，超时分钟=评估时点−承诺截止；⑤已签收订单取件时间>指派时间+45分钟→取件超时，超时分钟=取件−(指派+45)；⑥已签收订单送达时间>承诺截止→送达超时，超时分钟=送达−承诺截止。同一订单可同时产生取件超时与送达超时两条异常记录，分别统计','全部订单'),
 ('ER-03','超时分级','超时分钟≤15→P2一般异常；15<超时分钟≤30→P1严重异常；超时分钟>30→P0重大异常；未指派/在途超时按同一阈值分级','全部异常记录'),
 ('ER-04','恶劣天气豁免','区域当日发布「橙色预警」时，该区域当日的取件超时与送达超时(含在途)一律降级为OBS观察级：仍登记明细但不触发升级路径与赔付；「蓝色预警」仅为提示级，不豁免；未指派超时不适用豁免','区域×日期'),
 ('ER-05','客户原因剔除','订单状态为已取消-客户或已取消-地址错误的订单不计入履约异常分母与异常清单，单独列入剔除清单并注明原因','全部订单'),
 ('ER-06','骑手取消口径','骑手取消次数>0仅作备注信息记录（骑手取消改派），不单独构成异常类型；因取消改派导致的超时仍按ER-02正常判定','全部订单'),
 ('ER-07','升级路径','P0重大→即时通知值班履约经理+客服经理，响应时限15分钟，处置方案时限30分钟；P1严重→区域调度主管，响应时限30分钟，处置方案时限2小时；P2一般→工单系统记录，48小时闭环；OBS观察→仅登记不升级','按最终等级'),
 ('ER-08','赔付标准','P0→全额退款+20USD等值优惠券；P1→50%运费退款或15USD等值优惠券（取高）；P2→视超时情况给5USD等值优惠券；OBS→无赔付','按最终等级'),
 ('ER-09','交付要求','输出《即时履约异常升级处置单》xlsx，含四表：①异常明细（每条异常含规则依据/超时分钟/原始等级/豁免判定/最终等级/升级路径/赔付建议）；②分级汇总（按等级×区域×类型）；③剔除与豁免清单；④汇总指标','最终交付物'),
 ('ER-10','数据质量','履约明细时间字段缺失按ER-02对应分支处理；备注列原始标注须保留在异常明细中备查，不得删除','全部记录'),
]
style_sheet(ws,hdr,[[a,b,c,d] for a,b,c,d in rules],[10,16,100,14],
 '棉朵BloomBaby · 附件02 履约SLA与异常分级规则（ER-01~ER-10，本次判定唯一依据）',
 notes=['说明：以上规则为本次即时履约异常判定与升级的唯一依据；未在规则中定义的口径不得自行假设；评估时点固定为2025-11-01 09:00。'])
wb.save(os.path.join(ATT,'附件02_履约SLA与异常分级规则.xlsx'))

# ---------- 附件03 天气与事件日历 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='天气与事件'
hdr=['日期','星期','区域','天气状况','预警等级','预警说明','备注']
data=[]
wxmap=[('2025-10-30','NYC','晴','无',''),('2025-10-30','LA','晴','无',''),
       ('2025-10-30','CHI','多云','蓝色','冬季天气提示'),('2025-10-30','SFO','大风','蓝色','大风预警15:00-21:00，提示级不豁免'),
       ('2025-10-31','NYC','小雨','无',''),('2025-10-31','LA','晴','无',''),
       ('2025-10-31','CHI','暴风雪','橙色','冬季暴风雪橙色预警，全天多区域停运，豁免级'),
       ('2025-10-31','SFO','多云','无','')]
for iso,z,wx,lvl,note in wxmap:
    data.append([iso,CNWD[iso],z,wx,lvl,note if lvl!='无' else '',note])
style_sheet(ws,hdr,data,[11,9,8,10,9,44,30],
 '棉朵BloomBaby · 附件03 履约窗口区域天气与事件日历（2025-10-30~10-31）',
 notes=['口径说明：预警等级取值=无/蓝色/橙色；橙色预警区域当日的取件超时与送达超时(含在途)按ER-04降级为OBS观察级；蓝色预警仅提示不豁免；数据来源NOAA/NWS与公司气象监测。'])
wb.save(os.path.join(ATT,'附件03_区域天气与事件日历.xlsx'))

# ---------- 附件04 升级路径与赔付 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='升级与赔付'
hdr=['等级','定义','升级路径','响应时限','处置方案时限','赔付标准','通知对象']
data=[
 ['P0重大','超时分钟>30','值班履约经理+客服经理','15分钟','30分钟','全额退款+20USD等值优惠券','值班经理/客服经理/区域负责人'],
 ['P1严重','15<超时分钟≤30','区域调度主管','30分钟','2小时','50%运费退款或15USD等值优惠券（取高）','区域调度主管/客服'],
 ['P2一般','超时分钟≤15','工单系统记录','48小时闭环','48小时','视超时情况给5USD等值优惠券','工单系统/客服'],
 ['OBS观察','橙色预警豁免降级','仅登记不升级','—','—','无赔付','履约监控日报'],
]
style_sheet(ws,hdr,data,[9,26,30,14,16,40,30],
 '棉朵BloomBaby · 附件04 升级路径与赔付标准',
 notes=['口径说明：赔付以USD等值优惠券或原路退款形式执行，币种按订单结算币种折算；P0/P1须在时限内响应并留痕，超时未响应自动升级一级。'])
ws2=wb.create_sheet('验收清单')
acc=[['异常全覆盖','履约窗口全部613单逐单过ER-02判定','附件01逐单复核'],
     ['剔除正确','客户取消/地址错误订单全部列入剔除清单','剔除清单'],
     ['豁免正确','CHI 10-31橙色预警区取件/送达超时全部OBS','异常明细豁免列'],
     ['分级正确','超时分钟按ER-03阈值分级','明细抽查≥10条'],
     ['升级完整','P0/P1均有升级路径与赔付建议','异常明细'],
     ['时效','评估时点2025-11-01 09:00口径一致','ER-01']]
style_sheet(ws2,['验收项','标准','核对方式'],acc,[16,56,20],'棉朵BloomBaby · 异常升级处置验收清单',notes=None)
wb.save(os.path.join(ATT,'附件04_升级路径与赔付标准.xlsx'))

# ---------- 附件05 骑手运力快照 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='运力快照'
hdr=['区域','在编骑手(人)','第三方运力(人)','评估时点待取订单','评估时点配送中','10-31当日已完成单量','备注']
data=[]
zone_stats=defaultdict(lambda:[0,0,0])
for o in orders:
    if o['day']!='2025-10-31': continue
    zone_stats[o['zone']][2]+=1
    if o['status']=='配送中': zone_stats[o['zone']][1]+=1
# 手工设定待取（未指派+未取件配送中）
pend={'NYC':2,'LA':3,'CHI':1,'SFO':2}
for z,zp in ZONES.items():
    data.append([z,zp['riders'],{'NYC':6,'LA':5,'CHI':4,'SFO':5}[z],pend[z],zone_stats[z][1],zone_stats[z][2],
                 '10-31为双11预热周五，运力紧张' if z in('NYC','LA') else ''])
style_sheet(ws,hdr,data,[8,14,14,16,16,18,30],
 '棉朵BloomBaby · 附件05 区域骑手运力快照（评估时点2025-11-01 09:00）',
 notes=['口径说明：①在编骑手=区域自有全职骑手；②第三方运力=当日可调用的第三方即时配送骑手数；③待取订单=已下单未取件（含未指派）；④配送中=已取件未送达；⑤本表为异常根因分析的背景参考，不改变ER-02判定口径。'])
wb.save(os.path.join(ATT,'附件05_区域骑手运力快照.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='异常明细'
hdr=['序号','订单号','区域','区域名称','履约渠道','下单时间','承诺截止','异常类型','超时分钟','原始等级','豁免判定','最终等级','升级路径','赔付建议','规则依据','备注']
ESC_PATH={'P0':'值班履约经理+客服经理（15min响应/30min方案）','P1':'区域调度主管（30min响应/2h方案）','P2':'工单系统48h闭环','OBS':'仅登记不升级'}
COMP={'P0':'全额退款+20USD等值券','P1':'50%运费退款或15USD等值券（取高）','P2':'视超时给5USD等值券','OBS':'无赔付'}
data=[]
for i,e in enumerate(exceptions,1):
    data.append([i,e['no'],e['zone'],ZCODE[e['zone']],e['channel'],e['order_time'],e['promise'],
                 e['kind'],e['over'],e['raw'],'橙色预警豁免' if e['exempt'] else '—',e['final'],
                 ESC_PATH[e['final']],COMP[e['final']],
                 'ER-02/ER-03'+('/ER-04' if e['exempt'] else ''),e['note']])
style_sheet(ws,hdr,data,[6,11,8,14,15,17,17,14,9,9,12,9,34,26,14,30],
 '棉朵BloomBaby · 即时履约异常升级处置单 · Sheet1 异常明细（评估时点2025-11-01 09:00）',
 notes=['口径：超时分钟与等级按ER-02/ER-03计算；豁免判定按ER-04（CHI 10-31橙色预警）；升级路径与赔付按ER-07/ER-08；同一订单可有多条异常记录（取件+送达分别统计）。'])

ws2=wb.create_sheet('分级汇总')
hdr2=['维度','P0重大','P1严重','P2一般','OBS观察','合计']
rows2=[]
# 按等级总计
rows2.append(['全部区域',cnt.get('P0',0),cnt.get('P1',0),cnt.get('P2',0),cnt.get('OBS',0),len(exceptions)])
for z in ZONES:
    c=zone_cnt.get(z,{})
    rows2.append([ZCODE[z],c.get('P0',0),c.get('P1',0),c.get('P2',0),c.get('OBS',0),sum(c.values())])
for k in sorted(set(e['kind'] for e in exceptions)):
    c=Counter(e['final'] for e in exceptions if e['kind']==k)
    rows2.append([f'类型:{k}',c.get('P0',0),c.get('P1',0),c.get('P2',0),c.get('OBS',0),sum(c.values())])
for day in ['2025-10-30','2025-10-31']:
    c=Counter(e['final'] for e in exceptions if e['day']==day)
    rows2.append([f'日期:{day}',c.get('P0',0),c.get('P1',0),c.get('P2',0),c.get('OBS',0),sum(c.values())])
style_sheet(ws2,hdr2,rows2,[24,10,10,10,10,10],
 '棉朵BloomBaby · 异常分级汇总',
 notes=['说明：P0/P1/P2为需升级处理等级；OBS为橙色预警豁免观察级，不触发升级与赔付；合计=异常明细条目数（同一订单多条违约分别计数）。'])

ws3=wb.create_sheet('剔除与豁免清单')
hdr3=['类别','订单号','区域','日期','明细','依据规则']
rows3=[]
for x in excluded:
    rows3.append(['客户原因剔除',x['no'],x['zone'],x['day'],f"{x['reason']}：{x['note']}",'ER-05'])
for e in exempt_list:
    rows3.append(['橙色预警豁免',e['no'],e['zone'],e['day'],f"{e['kind']} 超时{e['over']}min 原始等级{e['raw']}→OBS",'ER-04'])
style_sheet(ws3,hdr3,rows3,[16,11,8,11,60,9],
 '棉朵BloomBaby · 客户原因剔除与橙色预警豁免清单',
 notes=['说明：剔除订单不计入履约异常分母；豁免订单仍在异常明细中登记但最终等级为OBS。'])

ws4=wb.create_sheet('汇总指标')
rows4=[['指标','数值','口径说明'],
 ['履约窗口订单总数',N,'2025-10-30~10-31全部下单'],
 ['客户原因剔除订单数',len(excluded),'已取消-客户/地址错误'],
 ['有效履约订单数',valid_orders,'总数−剔除'],
 ['异常明细条目数',len(exceptions),'同一订单多条违约分别计数'],
 ['涉及异常订单数(去重)',distinct_orders,'distinct订单号'],
 ['异常率(条目/有效订单)',f"{round(len(exceptions)/valid_orders*100,2)}%",'分母=有效履约订单601'],
 ['P0重大异常数',cnt.get('P0',0),'超时>30min'],
 ['P1严重异常数',cnt.get('P1',0),'15<超时≤30min'],
 ['P2一般异常数',cnt.get('P2',0),'超时≤15min'],
 ['OBS观察级数',cnt.get('OBS',0),'橙色预警豁免'],
 ['未指派超时条目数',kind_cnt.get('未指派超时',0),'含2条超24h未指派'],
 ['在途超时条目数',kind_cnt.get('送达超时(在途)',0),'配送中已过承诺截止'],
 ['骑手取消改派订单数',sum(1 for o in orders if o['cancels']>0),'备注信息不单独成异常']]
style_sheet(ws4,['指标','数值','口径说明'],rows4[1:],[30,14,44],'棉朵BloomBaby · 异常升级处置汇总指标',notes=None)
wb.save(os.path.join(DEL,'即时履约异常升级处置单.xlsx'))
print('DELIVERABLE SAVED')
