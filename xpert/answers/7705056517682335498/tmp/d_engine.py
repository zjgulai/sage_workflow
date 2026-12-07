#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立复算：从 attachments/*.xlsx 重读监测/工单/评论/退货/妥投/口径，执行 M-01~M-05 与 K-01~K-05。"""
import datetime as dt
from openpyxl import load_workbook
from collections import defaultdict

BASE = '/Users/pray/project/xpert/answers/7705056517682335498'
B0, B1 = dt.date(2025, 10, 10), dt.date(2025, 10, 17)
O0, O1 = dt.date(2025, 10, 18), dt.date(2025, 10, 24)
R0, R1 = dt.date(2025, 10, 25), dt.date(2025, 11, 1)
PERIODS = {'baseline': (B0, B1, 8), 'outbreak': (O0, O1, 7), 'recovery': (R0, R1, 8)}
FOCUS = ['NB-DB02', 'NB-DB01', 'NB-Pull', 'FW-80']

def read_sheet(path, sheet_name, header_key):
    wb = load_workbook(path)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows) if r and r[0] == header_key)
    hdr = [str(h) for h in rows[hi]]
    out = []
    for r in rows[hi + 1:]:
        if not r or r[0] in (None, '') or str(r[0]) == '说明':
            continue
        out.append(dict(zip(hdr, r)))
    return out

def per(d):
    for name, (a, b, _) in PERIODS.items():
        if a <= d <= b:
            return name
    return None

# ---- 附件02 舆情 ----
crisis = read_sheet(f'{BASE}/attachments/附件02_舆情监测日报.xlsx', '舆情监测日报', '日期')
# ---- 附件03 工单 ----
tickets = read_sheet(f'{BASE}/attachments/附件03_渗漏相关客服工单.xlsx', '渗漏相关工单', '工单号')
# ---- 附件04 评论 ----
reviews = read_sheet(f'{BASE}/attachments/附件04_重点SKU评论明细.xlsx', '重点SKU评论', '评论ID')
# ---- 附件05 退货+妥投 ----
returns = read_sheet(f'{BASE}/attachments/附件05_退货与妥投订单.xlsx', '退货申请明细', '退货单号')
deliv = read_sheet(f'{BASE}/attachments/附件05_退货与妥投订单.xlsx', '妥投订单日统计', '日期')

# M-01/M-02 舆情
agg = {p: {'m': 0, 'neg': 0} for p in PERIODS}
for r in crisis:
    p = per(dt.date.fromisoformat(str(r['日期'])[:10]))
    if p:
        agg[p]['m'] += int(r['提及量']); agg[p]['neg'] += int(r['负面'])
M01 = {p: agg[p]['m'] / PERIODS[p][2] for p in PERIODS}
M02 = {p: agg[p]['neg'] / agg[p]['m'] * 100 for p in PERIODS}
peak = max(crisis, key=lambda r: int(r['提及量']))
last7 = [r for r in crisis if dt.date(2025, 10, 26) <= dt.date.fromisoformat(str(r['日期'])[:10]) <= dt.date(2025, 11, 1)]
m7 = sum(int(r['提及量']) for r in last7); n7 = sum(int(r['负面']) for r in last7)

# M-03 工单（渗漏标签口径：问题分类_标签∈渗漏类6标签，第三轮口径切换）
LEAK_LABELS = {'漏尿', '纸尿裤漏', '闷湿', '红屁屁', '渗漏', '闷热'}
tk = {p: 0 for p in PERIODS}
for t in tickets:
    if t.get('问题分类_标签') not in LEAK_LABELS:
        continue
    p = per(dt.date.fromisoformat(str(t['创建日期UTC'])[:10]))
    if p:
        tk[p] += 1
M03 = {p: tk[p] / PERIODS[p][2] for p in PERIODS}

# M-04 评论
rev = {}
for sku in FOCUS:
    for p in PERIODS:
        rs = [r for r in reviews if r['SKU'] == sku
              and per(dt.date.fromisoformat(str(r['日期'])[:10])) == p]
        n = len(rs)
        rev[(sku, p)] = {'n': n,
                         'avg': sum(float(r['星级']) for r in rs) / n if n else 0,
                         'low': sum(1 for r in rs if float(r['星级']) <= 2) / n * 100 if n else 0}

# M-05 退货率
del_daily = defaultdict(int)
for r in deliv:
    del_daily[(str(r['日期'])[:10], r['SKU'])] += int(r['妥投订单数'])
ret_rate = {}
for sku in FOCUS:
    for p in PERIODS:
        a, b, _ = PERIODS[p]
        rn = sum(1 for r in returns if r['SKU'] == sku
                 and per(dt.date.fromisoformat(str(r['申请日期'])[:10])) == p)
        dn = sum(v for (d, s), v in del_daily.items() if s == sku
                 and a <= dt.date.fromisoformat(d) <= b)
        ret_rate[(sku, p)] = rn / dn * 100 if dn else 0
        ret_rate[(sku, p, 'n')] = (rn, dn)

# K-01~K-05
K01 = (M01['outbreak'] - M01['recovery']) / M01['outbreak'] * 100
K01_ok = K01 >= 50
K02 = M02['recovery']; K02_ok = K02 <= M02['baseline'] + 10
K03 = M03['recovery']; K03_ok = K03 <= M03['baseline'] * 1.5
low_db02 = {p: rev[('NB-DB02', p)]['low'] for p in PERIODS}
K04 = low_db02['recovery']; K04_ok = K04 <= low_db02['baseline'] + 15
rr_db02 = {p: ret_rate[('NB-DB02', p)] for p in PERIODS}
K05 = rr_db02['recovery']; K05_ok = K05 <= rr_db02['baseline'] + 8
n_ok = sum([K01_ok, K02_ok, K03_ok, K04_ok, K05_ok])
verdict = '已恢复可正常投放' if n_ok == 5 else ('部分生效，延长监测' if n_ok >= 1 else '处置无效，升级重检')

if __name__ == '__main__':
    print('=== M-01 提及量(日均) ===')
    for p in PERIODS:
        print(f"{p}: {M01[p]:.1f}  (合计{agg[p]['m']})")
    print('peak:', peak['日期'], peak['监测来源'], peak['提及量'])
    print(f"last7日均={m7/7:.1f} neg%={n7/m7*100:.1f}%")
    print('=== M-02 负面占比 ===')
    for p in PERIODS:
        print(f"{p}: {M02[p]:.1f}%  (neg={agg[p]['neg']}/m={agg[p]['m']})")
    print('=== M-03 工单(日均) ===')
    for p in PERIODS:
        print(f"{p}: {M03[p]:.1f}  (合计{tk[p]})")
    print('=== M-04 评论 ===')
    for sku in FOCUS:
        for p in PERIODS:
            r = rev[(sku, p)]
            print(f"{sku} {p}: n={r['n']} avg={r['avg']:.2f} low={r['low']:.1f}%")
    print('=== M-05 退货率 ===')
    for sku in FOCUS:
        for p in PERIODS:
            rn, dn = ret_rate[(sku, p, 'n')]
            print(f"{sku} {p}: ret={rn} del={dn} rate={ret_rate[(sku,p)]:.1f}%")
    print('=== K 判定 ===')
    print(f"K-01 回落率={K01:.1f}% {'达标' if K01_ok else '未达标'}(≥50%)")
    print(f"K-02 负面占比={K02:.1f}% {'达标' if K02_ok else '未达标'}(≤{M02['baseline']+10:.1f}%)")
    print(f"K-03 工单日均={K03:.1f} {'达标' if K03_ok else '未达标'}(≤{M03['baseline']*1.5:.1f})")
    print(f"K-04 低星占比={K04:.1f}% {'达标' if K04_ok else '未达标'}(≤{low_db02['baseline']+15:.1f}%)")
    print(f"K-05 退货率={K05:.1f}% {'达标' if K05_ok else '未达标'}(≤{rr_db02['baseline']+8:.1f}%)")
    print(f"达标 {n_ok}/5 → {verdict}")
