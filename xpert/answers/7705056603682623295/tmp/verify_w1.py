#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立验证：仅从 attachments/*.xlsx 复算双11监控周指标，逐项比对 deliverables。
口径按附件06 K-001~K-017 独立重实现（不调用 wave45_common 指标函数）。"""
import datetime as dt
from collections import defaultdict
from openpyxl import load_workbook

BASE = '/Users/pray/project/xpert/answers/7705056603682623295'
WIN = (dt.date(2025, 11, 8), dt.date(2025, 11, 14))
PREV = (dt.date(2025, 11, 1), dt.date(2025, 11, 7))
SLA = {'Amazon US': 12, 'Amazon DE': 12, 'Amazon UK': 12, 'TikTok Shop US': 8,
       'TikTok Shop UK': 8, 'MercadoLibre MX': 24, 'Shopify US': 12, 'Shopify EU': 12}
LEAK = {'漏尿', '渗漏', '闷湿', '纸尿裤漏', '红屁屁', '闷热'}
ONT = {'物流时效', '配送延迟', '配送太慢', '物流问题-时效', '妥投延迟', '配送时效咨询', '多久发货'}
REF = {'退货进度', '退款进度', '退货流程', '退款慢', '退货到哪了'}
FXC = {'USD': 1.0, 'EUR': 0.91, 'GBP': 1 / 1.27, 'MXN': 17.32, 'CNY': 7.10}

fails = []
def check(name, got, exp, tol=0.0):
    ok = abs(got - exp) <= tol if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    if not ok:
        print('FAIL', name, 'got=', got, 'exp=', exp)
        fails.append(name)

def pt(s):
    if not s:
        return None
    for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
        try:
            return dt.datetime.strptime(str(s).strip()[:19], fmt)
        except ValueError:
            continue
    return None

def in_win(d, t0, t1):
    return d is not None and t0 <= d.date() <= t1

def local_to_utc(ch, s):
    d = pt(s)
    return d + dt.timedelta(hours=6) if ch == 'MercadoLibre MX' and d else d

def mean(xs): return sum(xs) / len(xs) if xs else None
def med(xs):
    if not xs: return None
    n = len(xs); xs = sorted(xs)
    return xs[n // 2] if n % 2 else (xs[n // 2 - 1] + xs[n // 2]) / 2
def pctile(xs, p):
    if not xs: return None
    xs = sorted(xs)
    return xs[min(len(xs) - 1, max(0, int(round(p / 100 * (len(xs) - 1)))))]

def ticket_metrics(rows, t0, t1):
    valid = []
    for r in rows:
        if r['是否测试单'] == '是' or r['是否垃圾邮件'] == '是':
            continue
        created = local_to_utc(r['渠道'], r['创建时间'])
        if not in_win(created, t0, t1):
            continue
        valid.append({'ch': r['渠道'], 'created': created,
                      'first': local_to_utc(r['渠道'], r['首次响应时间']),
                      'res': local_to_utc(r['渠道'], r['解决时间']),
                      'status': r['状态']})
    frt = []; hit = 0
    for v in valid:
        if v['first'] is None: continue
        h = (v['first'] - v['created']).total_seconds() / 3600
        if h <= 0: continue
        frt.append(h)
        if h <= SLA.get(v['ch'], 999): hit += 1
    rl = []; nres = 0
    for v in valid:
        if v['status'] == '已解决':
            nres += 1
            if v['res'] is not None:
                h = (v['res'] - v['created']).total_seconds() / 3600
                if h > 0: rl.append(h)
    return {'valid_n': len(valid), 'frt_n': len(frt), 'frt_mean': mean(frt),
            'frt_med': med(frt), 'frt_p90': pctile(frt, 90),
            'sla_rate': hit / len(frt) if frt else None,
            'res_n': len(rl), 'res_mean': mean(rl), 'res_med': med(rl),
            'resolve_rate': nres / len(valid) if valid else None}

def nps_value(rows, t0, t1):
    seen = {}
    for r in rows:
        d = pt(r['日期'])
        if not in_win(d, t0, t1): continue
        try: sc = int(str(r['评分']).strip())
        except (ValueError, TypeError): continue
        if not (0 <= sc <= 10): continue
        cid = r['客户ID']
        if cid not in seen or d < seen[cid][0]:
            seen[cid] = (d, sc)
    vals = [v[1] for v in seen.values()]
    if not vals: return {'n': 0}
    P = sum(1 for s in vals if s >= 9); D_ = sum(1 for s in vals if s <= 6)
    return {'n': len(vals), 'P': P, 'D': D_, 'nps': round((P - D_) / len(vals) * 100)}

def csat_stats(rows, t0, t1):
    best = {}
    for r in rows:
        d = pt(r['日期'])
        if not in_win(d, t0, t1): continue
        try: sc = int(str(r['评分']).strip())
        except (ValueError, TypeError): continue
        if not (1 <= sc <= 5): continue
        key = (r['来源'], r['关联单号'])
        cur = (d, str(r['评价ID']), sc)
        if key not in best or cur[:2] > best[key][:2]:
            best[key] = cur
    by = defaultdict(list)
    for (src, _), (d, eid, sc) in best.items():
        by[src].append(sc)
    return {s: {'n': len(xs), 'mean': sum(xs) / len(xs),
                'sat': sum(1 for x in xs if x >= 4) / len(xs)} for s, xs in by.items()}

def order_metrics(rows, t0, t1):
    sel = [r for r in rows if in_win(pt(r['下单时间']), t0, t1)]
    nd = nl = na = nt = nc = 0; late = []
    for r in sel:
        st = r['履约状态']
        if st == '已妥投':
            nd += 1
            v = r['实际时效_值']; u = r['实际时效_单位']
            if v in (None, ''): continue
            ah = float(v) * (24 if u == '天' else 1)
            pv = float(r['承诺时效_值'] or 0); pu = r['承诺时效_单位'] or '小时'
            ph = pv * (24 if pu == '天' else 1)
            if ah <= ph: nl += 1
            else: late.append(ah - ph)
        elif st == '签收异常': na += 1
        elif st == '运输中': nt += 1
        elif st == '已取消': nc += 1
    return {'n_orders': len(sel), 'n_delivered': nd, 'n_ontime': nl,
            'ontime_rate': nl / nd if nd else None,
            'n_abn': na, 'abn_rate': na / (nd + na) if nd + na else None,
            'late_mean': mean(late), 'n_transit': nt, 'n_cancel': nc}

def return_metrics(rows, t0, t1, n_orders):
    ret = set(); sw = set(); rf = set(); cny = 0.0; nr = 0
    for r in rows:
        d = pt(r['申请日期'])
        if not in_win(d, t0, t1): continue
        nr += 1
        typ, st, oid = r['类型'], r['状态'], r['订单号']
        if typ == '退货退款' and st != '已拒绝': ret.add(oid)
        if typ == '换货' and st != '已拒绝': sw.add(oid)
        if typ == '仅退款': rf.add(oid)
        if st == '已完成':
            try: amt = float(r['实际退款金额'] or 0)
            except (TypeError, ValueError): amt = 0.0
            cny += amt / FXC.get(r['币种'], 1.0) * 7.10
    return {'n_rows': nr, 'ret': len(ret), 'ret_rate': len(ret) / n_orders if n_orders else None,
            'swap': len(sw), 'swap_rate': len(sw) / n_orders if n_orders else None,
            'rf': len(rf), 'cny': round(cny)}

# ---------- 读附件 ----------
def rows_of(path):
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    hdr = list(rows[1])
    return [dict(zip(hdr, r)) for r in rows[2:] if r and r[0] and len(r) == len(hdr)]

tk = rows_of(f'{BASE}/attachments/附件01_客服工单系统导出_双11监控周.xlsx')
nps = rows_of(f'{BASE}/attachments/附件02_NPS调查原始数据_2025年11月上半月.xlsx')
csat = rows_of(f'{BASE}/attachments/附件03_CSAT评价记录_双11监控周.xlsx')
od = rows_of(f'{BASE}/attachments/附件04_订单履约数据_双11监控周.xlsx')
rt = rows_of(f'{BASE}/attachments/附件05_退货退款记录_双11监控周.xlsx')
print('rows:', len(tk), len(nps), len(csat), len(od), len(rt))

# ---------- 复算 ----------
tm_w = ticket_metrics(tk, *WIN); tm_p = ticket_metrics(tk, *PREV)
nw = nps_value(nps, *WIN); np_ = nps_value(nps, *PREV)
cw = csat_stats(csat, *WIN); cp = csat_stats(csat, *PREV)
om_w = order_metrics(od, *WIN); om_p = order_metrics(od, *PREV)
rm_w = return_metrics(rt, *WIN, om_w['n_orders'])
rm_p = return_metrics(rt, *PREV, om_p['n_orders'])
# 专项
def special(t0, t1, labels):
    n = 0; daily = defaultdict(int)
    for r in tk:
        if r['是否测试单'] == 'Yes' or r['是否测试单'] == '是' or r['是否垃圾邮件'] == 'Yes' or r['是否垃圾邮件'] == '是':
            continue
        if str(r['问题分类_标签']).strip() not in labels: continue
        d = local_to_utc(r['渠道'], r['创建时间'])
        if in_win(d, t0, t1):
            n += 1; daily[d.date().isoformat()] += 1
    return n, dict(daily)
sp = {}
for g, labels in [('leak', LEAK), ('ontime_issue', ONT), ('refund_progress', REF)]:
    sp[g] = {'win': special(*WIN, labels), 'prev': special(*PREV, labels)}
# 日度
daily = {}
d0 = WIN[0]
for i in range(7):
    d = d0 + dt.timedelta(days=i)
    tmd = ticket_metrics(tk, d, d)
    daily[d.isoformat()] = {'tickets': tmd['valid_n'], 'frt_mean': tmd['frt_mean'],
                            'sla_rate': tmd['sla_rate'],
                            'orders': order_metrics(od, d, d)['n_orders'],
                            'delivered': sum(1 for r in od if r['妥投时间'] and pt(r['妥投时间']).date() == d),
                            'leak': sp['leak']['win'][1].get(d.isoformat(), 0)}
# 分渠道
ch_t = {ch: ticket_metrics([r for r in tk if r['渠道'] == ch], *WIN) for ch in SLA}
ch_o = {ch: order_metrics([r for r in od if r['渠道'] == ch], *WIN) for ch in SLA}
ch_r = {}
for ch in SLA:
    n_ord = sum(1 for r in od if r['渠道'] == ch and in_win(pt(r['下单时间']), *WIN))
    ch_r[ch] = return_metrics([r for r in rt if r['渠道'] == ch], *WIN, n_ord)
# 分品类
cats = sorted({r['品类'] for r in od} | {r['品类'] for r in rt})
cat_stats = {}
for cat in cats:
    sub_od = [r for r in od if r['品类'] == cat]
    n_ord = sum(1 for r in sub_od if in_win(pt(r['下单时间']), *WIN))
    sub_rt = [r for r in rt if r['品类'] == cat]
    cat_stats[cat] = {'n_orders': n_ord, **return_metrics(sub_rt, *WIN, n_ord)}

# ---------- 比对交付物 ----------
wb = load_workbook(f'{BASE}/deliverables/2025年11月8-14日双11第一周客户体验监控周报.xlsx')
ws = wb['指标总览']
rows = list(ws.iter_rows(values_only=True))
def cell(r, name):
    for row in rows:
        if row and row[0] == name:
            return row
    return None
EXPECT = {
    '有效工单量': (tm_w['valid_n'], tm_p['valid_n']),
    'FRT均值': (round(tm_w['frt_mean'], 2), round(tm_p['frt_mean'], 2)),
    'FRT中位数': (round(tm_w['frt_med'], 2), round(tm_p['frt_med'], 2)),
    'FRT P90': (round(tm_w['frt_p90'], 2), round(tm_p['frt_p90'], 2)),
    '工单解决率': (round(tm_w['resolve_rate'] * 100, 1), round(tm_p['resolve_rate'] * 100, 1)),
    '解决时长均值': (round(tm_w['res_mean'], 2), round(tm_p['res_mean'], 2)),
    'NPS': (nw['nps'], np_['nps']),
    '订单量(下单)': (om_w['n_orders'], om_p['n_orders']),
    '已妥投订单': (om_w['n_delivered'], om_p['n_delivered']),
    '退货率': (round(rm_w['ret_rate'] * 100, 1), round(rm_p['ret_rate'] * 100, 1)),
    '换货率': (round(rm_w['swap_rate'] * 100, 1), round(rm_p['swap_rate'] * 100, 1)),
    '仅退款订单': (rm_w['rf'], rm_p['rf']),
    '退款金额(CNY)': (rm_w['cny'], rm_p['cny']),
}
for name, (ew, ep) in EXPECT.items():
    r = cell(None, name)
    if r is None:
        fails.append(f'指标总览缺行 {name}'); continue
    got_w = r[1]; got_p = r[2]
    if isinstance(ew, str):
        check(f'{name} win', str(got_w).replace(',', ''), ew.replace(',', ''))
    else:
        try: check(f'{name} win', float(str(got_w).replace('%', '').replace('h', '').replace('单/月', '').replace(',', '')), ew, 0.06)
        except Exception: check(f'{name} win raw', got_w, ew)
    try: check(f'{name} prev', float(str(got_p).replace('%', '').replace('h', '').replace('单/月', '').replace(',', '')), ep, 0.06)
    except Exception: check(f'{name} prev raw', got_p, ep)
# 率值单元格含%号，数值列直接比
r = cell(None, '首次响应达标率')
check('SLA win', round(float(str(r[1]).replace('%', '')), 1), round(tm_w['sla_rate'] * 100, 1), 0.15)
check('SLA prev', round(float(str(r[2]).replace('%', '')), 1), round(tm_p['sla_rate'] * 100, 1), 0.15)
r = cell(None, '准时妥投率')
check('ontime win', round(float(str(r[1]).replace('%', '')), 2), round(om_w['ontime_rate'] * 100, 2), 0.06)
r = cell(None, '妥投异常率')
check('abn win', round(float(str(r[1]).replace('%', '')), 2), round(om_w['abn_rate'] * 100, 2), 0.06)
r = cell(None, 'CSAT(工单结案回访)')
check('csat tk win', float(r[1]), round(cw['工单结案回访']['mean'], 3), 0.001)
r = cell(None, 'CSAT(妥投回访)')
check('csat dl win', float(r[1]), round(cw['妥投回访']['mean'], 3), 0.001)

# 日度趋势
ws = wb['日度趋势']
for i, r in enumerate(list(ws.iter_rows(values_only=True))[1:8], 0):
    day = sorted(daily)[i]
    check(f'daily {day} tickets', r[1], daily[day]['tickets'])
    check(f'daily {day} orders', r[4], daily[day]['orders'])
    check(f'daily {day} delivered', r[5], daily[day]['delivered'])
    check(f'daily {day} leak', r[6], daily[day]['leak'])

# 分渠道
ws = wb['分渠道明细']
for r in list(ws.iter_rows(values_only=True))[1:9]:
    ch = r[0]
    check(f'ch {ch} tickets', r[1], ch_t[ch]['valid_n'])
    check(f'ch {ch} ontime', round(float(r[7]), 1), round(ch_o[ch]['ontime_rate'] * 100, 1), 0.15)
    check(f'ch {ch} ret', round(float(r[9]), 2), round(ch_r[ch]['ret_rate'] * 100, 2), 0.02)

# 分品类
ws = wb['分品类明细']
for r in list(ws.iter_rows(values_only=True))[1:]:
    if not r or r[0] in ('合计', '品类') or r[0] is None:
        continue
    cat = r[0]
    if cat not in cat_stats: continue
    check(f'cat {cat} orders', r[1], cat_stats[cat]['n_orders'])
    check(f'cat {cat} ret_rate', round(float(r[3]), 2), round(cat_stats[cat]['ret_rate'] * 100, 2), 0.02)

# 异常预警专项
ws = wb['异常预警']
rows = list(ws.iter_rows(values_only=True))
sp_rows = [r for r in rows if r and r[0] in ('渗漏漏尿', '妥投时效', '退货退款进度')]
check('special rows', len(sp_rows), 3)
for r in sp_rows:
    g = {'渗漏漏尿': 'leak', '妥投时效': 'ontime_issue', '退货退款进度': 'refund_progress'}[r[0]]
    check(f'special {g} win', r[1], sp[g]['win'][0])
    check(f'special {g} prev', r[2], sp[g]['prev'][0])

print()
print('RESULT:', 'ALL VERIFIED' if not fails else f'{len(fails)} FAILURES: {fails[:15]}')
