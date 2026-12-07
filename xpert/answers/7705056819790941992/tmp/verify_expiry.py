#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# T7 阶段1盲答：41批次临期风险识别（LX-01~08）
import openpyxl, json
from collections import Counter, defaultdict
from datetime import date

BASE = '/Users/pray/project/xpert/answers/7705056819790941992'
BASE_DATE = date(2025,11,1)

# 周均销量（附件01台账/附件03一致）
VEL = {'BS-300':391,'CM-50':136,'FW-80':75,'NB-DB01':101,'NB-DB02':221,'NB-Pull':273}

def grade(d):
    if d < 0: return '过期'
    if d <= 90: return '高危临期'
    if d <= 180: return '临期'
    if d <= 365: return '关注'
    return '正常'

wb = openpyxl.load_workbook(f'{BASE}/attachments/附件02_批次未售在库明细.xlsx', data_only=True)
ws = wb['批次未售在库']
rows = list(ws.iter_rows(values_only=True))
hdr_i = next(i for i,r in enumerate(rows) if r and r[0]=='批次号')
hdr = rows[hdr_i]
batches = []
for r in rows[hdr_i+1:]:
    if not r or not r[0] or str(r[1]) not in VEL: continue
    d = dict(zip(hdr, r))
    batches.append(d)
print('batches:', len(batches))

def num(v):
    try: return float(v)
    except: return 0.0

res = []
for b in batches:
    bid = b['批次号']; sku = b['SKU编码']
    hz = num(b['杭州仓在库']); fma = num(b['FBA美西在库']); fme = num(b['FBA欧洲在库']); mx = num(b['墨西哥仓在库']); tr = num(b['在途'])
    unsold = num(b['未售合计']); days = num(b['距到期(天)'])
    four = hz+fma+fme+mx  # 四仓在库（不含在途）
    vel = VEL[sku]
    sell_days = four/vel*7 if vel else 0
    g = grade(days)
    cannot_sellout = sell_days > days if days > 0 else False  # 仅对未过期有意义；过期批次直接报废
    # 预计到期剩余量 = 四仓在库 − 距到期天数/7×周均销量（下限0）
    remain = max(0, four - days/7*vel) if days > 0 else four
    res.append(dict(bid=bid, sku=sku, name=b['商品名称'], prod=str(b['生产日期']), exp=str(b['到期日期']),
                    days=int(days), g=g, hz=hz, fma=fma, fme=fme, mx=mx, tr=tr, unsold=unsold,
                    four=four, vel=vel, sell_days=round(sell_days,2), cannot=cannot_sellout,
                    remain=round(remain,1)))

cnt = Counter(r['g'] for r in res)
qty = defaultdict(float)
for r in res: qty[r['g']] += r['unsold']
print('分级批次数:', dict(cnt), '合计', sum(cnt.values()))
print('分级未售量:', {k:round(v,1) for k,v in qty.items()}, '合计', round(sum(qty.values()),1))
print('\n到期前无法售完批次:')
for r in res:
    if r['cannot']: print(' ', r['bid'], r['sku'], r['g'], '距到期',r['days'],'可售天数',r['sell_days'],'四仓',r['four'],'预计剩余',r['remain'])
# 校验与附件02 SKU汇总一致
sku_sum = defaultdict(lambda: defaultdict(float))
for r in res: sku_sum[r['sku']][r['g']] += r['unsold']
for sku in VEL:
    print(sku, {k:round(v) for k,v in sku_sum[sku].items()}, 'total', round(sum(sku_sum[sku].values())))
# 高危+临期明细
print('\n高危/临期批次:')
for r in res:
    if r['g'] in ('高危临期','临期'): print(' ', r['bid'], r['g'], 'days',r['days'],'unsold',r['unsold'],'four',r['four'],'sell_days',r['sell_days'],'remain',r['remain'])
json.dump(res, open('/tmp/t7_result.json','w'), ensure_ascii=False, indent=1)
