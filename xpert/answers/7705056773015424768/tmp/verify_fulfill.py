#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# T6 阶段1盲答：613单即时履约异常判定（ER-01~10）
import openpyxl, json
from datetime import datetime, timedelta
from collections import Counter, defaultdict

BASE = '/Users/pray/project/xpert/answers/7705056773015424768'
EVAL = datetime(2025,11,1,9,0)
ORANGE = {('CHI','2025-10-31')}  # 附件03橙色预警区域×日期

def pt(s):
    s = (s or '').strip()
    if not s: return None
    for f in ('%Y-%m-%d %H:%M','%Y-%m-%d'):
        try: return datetime.strptime(s,f)
        except ValueError: pass
    return None

def grade(ot):
    if ot <= 15: return 'P2'
    if ot <= 30: return 'P1'
    return 'P0'

ESC = {'P0':'值班履约经理+客服经理（响应15min/处置30min）',
       'P1':'区域调度主管（响应30min/处置2h）',
       'P2':'工单系统记录（48h闭环）',
       'OBS':'仅登记不升级'}
COMP = {'P0':'全额退款+20USD等值优惠券','P1':'50%运费退款或15USD等值优惠券（取高）',
        'P2':'视超时情况给5USD等值优惠券','OBS':'无赔付'}

wb = openpyxl.load_workbook(f'{BASE}/attachments/附件01_即时订单履约明细.xlsx', data_only=True)
ws = wb['履约明细']
rows = list(ws.iter_rows(values_only=True))
hdr_i = next(i for i,r in enumerate(rows) if r and r[0]=='订单号')
hdr = rows[hdr_i]
orders = []
for r in rows[hdr_i+1:]:
    if not r or not r[0]: continue
    d = dict(zip(hdr, r))
    orders.append(d)
print('orders:', len(orders))
print('status:', Counter(o['订单状态'] for o in orders))
print('regions:', Counter(o['区域'] for o in orders))
print('dates:', Counter(o['下单日期'] for o in orders))

anoms = []   # 每条异常记录
excluded = []
for o in orders:
    oid = o['订单号']; status = o['订单状态']; region = o['区域']; odate = o['下单日期']
    ot_ = pt(o['下单时间']); dl = pt(o['承诺送达截止'])
    asg = pt(o['骑手指派时间']); pic = pt(o['取件时间']); delv = pt(o['送达时间'])
    if status in ('已取消-客户','已取消-地址错误'):
        excluded.append((oid,status,o.get('备注','')))
        continue
    recs = []
    if asg is None:
        # ②未指派超时：end=评估时点或取件/送达先发生者
        cands = [EVAL]
        if pic: cands.append(pic)
        if delv: cands.append(delv)
        end = min(cands)
        ot_min = (end - (ot_ + timedelta(minutes=15))).total_seconds()/60
        if ot_min > 0:
            recs.append(('未指派超时', ot_min))
    else:
        if pic is None:
            # ③已指派未取件（在途）
            if EVAL > asg + timedelta(minutes=45):
                ot_min = (EVAL - (asg + timedelta(minutes=45))).total_seconds()/60
                recs.append(('取件超时(在途)', ot_min))
        else:
            if delv is None:
                # ④已取件未送达（在途）
                if EVAL > dl:
                    ot_min = (EVAL - dl).total_seconds()/60
                    recs.append(('送达超时(在途)', ot_min))
            else:
                # ⑤⑥已签收
                if pic > asg + timedelta(minutes=45):
                    ot_min = (pic - (asg + timedelta(minutes=45))).total_seconds()/60
                    recs.append(('取件超时', ot_min))
                if delv > dl:
                    ot_min = (delv - dl).total_seconds()/60
                    recs.append(('送达超时', ot_min))
    for typ, ot_min in recs:
        raw = grade(ot_min)
        # ER-04豁免：橙色预警区域当日取件/送达超时(含在途)→OBS；未指派不豁免
        exempt = False
        if (region, str(odate)) in ORANGE and typ != '未指派超时':
            exempt = True
        final = 'OBS' if exempt else raw
        anoms.append(dict(oid=oid, region=region, odate=str(odate), typ=typ,
                          ot_min=round(ot_min,1), raw=raw, exempt=exempt, final=final,
                          esc=ESC[final], comp=COMP[final],
                          note=o.get('备注','') or '', cancel=o['骑手取消次数'],
                          status=status, channel=o['履约渠道']))

print('excluded:', len(excluded), Counter(s for _,s,_ in excluded))
print('anomaly records:', len(anoms))
print('by type:', Counter(a['typ'] for a in anoms))
print('by final:', Counter(a['final'] for a in anoms))
print('by raw:', Counter(a['raw'] for a in anoms))
print('exempt(OBS):', sum(1 for a in anoms if a['exempt']))
valid = len(orders) - len(excluded)
anom_orders = len(set(a['oid'] for a in anoms))
print(f'valid orders={valid}, anomaly orders={anom_orders}, records={len(anoms)}')
print('anom rate(orders/valid)=%.2f%%, (records/valid)=%.2f%%' % (anom_orders/valid*100, len(anoms)/valid*100))
print('\nBy region×final:')
for k,v in sorted(Counter((a['region'],a['final']) for a in anoms).items()): print(' ',k,v)
print('\nBy type×final:')
for k,v in sorted(Counter((a['typ'],a['final']) for a in anoms).items()): print(' ',k,v)
print('\nSample P0:')
for a in anoms:
    if a['final']=='P0': print(' ',a['oid'],a['region'],a['odate'],a['typ'],a['ot_min'],a['note'])
json.dump({'anoms':anoms,'excluded':excluded,'valid':valid}, open('/tmp/t6_result.json','w'), ensure_ascii=False, indent=1)
