#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037511327256374 · 客户生命周期运营工作流/监控客户阶段转化
T3：沉睡客户唤醒回流监控（90天沉睡→触达→唤醒→复购全链）。
生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json + tmp/derived.json。
所有 golden 数字由本脚本从原始记录实际计算，保证可复算。

世界观：棉朵BloomBaby（跨境母婴电商）。
沉睡池锁定基准日 2025-10-01；唤醒活动 2025-11-01~11-30 三波触达
（W1 邮件/App push 11-03~05，W2 短信/企微 11-10~12，W3 全渠道 11-20~22）；
中期监控快照 2025-11-15，期末观察截止 2025-11-30，报告基准日 2025-12-01。
"""
import json, os, random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

POOL_DATE = date(2025, 10, 1)      # 沉睡池锁定基准日
MID_DATE  = date(2025, 11, 15)     # 中期快照
END_DATE  = date(2025, 11, 30)     # 期末观察截止
REPORT_DATE = date(2025, 12, 1)    # 报告基准日
D = date.fromisoformat

REG_CH = ['Amazon US', '独立站', 'TikTok Shop', '天猫国际', 'Amazon DE',
          '京东国际', 'Mercado Libre', 'Amazon UK', 'TikTok Shop UK', '线下门店']
SITE = {'Amazon US': 'US', '独立站': 'US/EU', 'TikTok Shop': 'US', '天猫国际': 'CN-跨境',
        'Amazon DE': 'EU', '京东国际': 'CN-跨境', 'Mercado Libre': 'MX', 'Amazon UK': 'UK',
        'TikTok Shop UK': 'UK', '线下门店': 'CN'}

rng = random.Random(20251201)

# ============ 1. 沉睡客户结局方案（90人） ============
# seg: untouched(未触达)/organic(未触达自然回流)/tcold(已触达未唤醒)/
#      awoken(已唤醒未复购)/repurch(复购回流)
# wave: 首次送达成功所在波次 W1(11-03~05)/W2(11-10~12)/W3(11-20~22)
# resp: 响应日期(None=无响应)；order: 复购新订单日期；coupon: 是否核销唤醒券
PLAN = []
def add(seg, ch, wave, n, resp=None, order=None, coupon=False):
    PLAN.append(dict(seg=seg, ch=ch, wave=wave, n=n, resp=resp, order=order, coupon=coupon))

# ---- 邮件 30 (CU-001~030)，主波次 W1 ----
add('untouched', '邮件', 'W1', 3)                       # CU-001~003 送达全失败
add('tcold',     '邮件', 'W1', 17)                      # CU-004~020 W1成功+W3提醒,无响应; CU-004最近下单=2025-07-02边界
add('awoken',    '邮件', 'W1', 3, resp='early')         # CU-021~023 W1后响应≤11-15
add('repurch',   '邮件', 'W1', 2, resp='early', order='early', coupon=True)   # CU-024~025 订单≤11-15,核销券
add('tcold',     '邮件', 'W3', 2)                       # CU-026~027 W1失败→W3成功
add('awoken',    '邮件', 'W3', 2, resp='late')          # CU-028~029 W3后响应
add('repurch',   '邮件', 'W3', 1, resp='late', order='late')                  # CU-030 W3成功,响应11-22,下单11-26,未用券
# ---- 短信 25 (CU-031~055)，主波次 W2 ----
add('organic',   '短信', 'W2', 1, order='organic')      # CU-031 触达全失败,11-25自然下单
add('untouched', '短信', 'W2', 2)                       # CU-032~033 送达全失败
add('tcold',     '短信', 'W2', 15)                      # CU-034~048
add('awoken',    '短信', 'W2', 2, resp='early')         # CU-049~050
add('repurch',   '短信', 'W2', 1, resp='early', order='early', coupon=True)   # CU-051
add('tcold',     '短信', 'W3', 3)                       # CU-052~054
add('awoken',    '短信', 'W3', 1, resp='late')          # CU-055
# ---- 企微 20 (CU-056~075)，主波次 W2 ----
add('organic',   '企微', 'W2', 1, order='organic')      # CU-056 触达全失败,11-27自然下单
add('tcold',     '企微', 'W2', 10)                      # CU-057~066
add('awoken',    '企微', 'W2', 3, resp='early')         # CU-067~069
add('repurch',   '企微', 'W2', 3, resp='early', order='mid', coupon=True)     # CU-070~072 订单11-17/22/28
add('repurch',   '企微', 'W2', 1, resp='late', order='late')                  # CU-073 响应11-18,下单11-24
add('tcold',     '企微', 'W3', 1)                       # CU-074
add('awoken',    '企微', 'W3', 1, resp='late')          # CU-075
# ---- App push 15 (CU-076~090)，主波次 W1 ----
add('untouched', 'push', 'W1', 1)                       # CU-076 推送未送达
add('tcold',     'push', 'W1', 8)                       # CU-077~084
add('awoken',    'push', 'W1', 4, resp='mid')           # CU-085~088 响应11-16~19
add('repurch',   'push', 'W1', 1, resp='mid', order='late', coupon=True)      # CU-089 响应11-17,下单11-25
add('tcold',     'push', 'W3', 1)                       # CU-090

assert sum(p['n'] for p in PLAN) == 90

# 会员等级：铂金4/金卡9/银卡22/普通55；复购9人=普通4+银卡2+金卡2+铂金1
LEVEL = {}
for cid in ['CU-030', 'CU-008', 'CU-060', 'CU-080']: LEVEL[cid] = '铂金'
for cid in ['CU-025', 'CU-073', 'CU-010', 'CU-035', 'CU-062', 'CU-067', 'CU-078', 'CU-088', 'CU-005']:
    LEVEL[cid] = '金卡'
SILVER = ['CU-051', 'CU-089', 'CU-006', 'CU-013', 'CU-019', 'CU-022', 'CU-028',
          'CU-034', 'CU-041', 'CU-047', 'CU-054', 'CU-058', 'CU-064', 'CU-069',
          'CU-071', 'CU-077', 'CU-083', 'CU-086', 'CU-042', 'CU-015', 'CU-070']
for cid in SILVER: LEVEL[cid] = '银卡'

# ============ 2. 展开客户表 ============
def wave_date(wave, i):
    """确定性波次内日期"""
    if wave == 'W1': return date(2025, 11, 3) + timedelta(days=i % 3)   # 11-03~05
    if wave == 'W2': return date(2025, 11, 10) + timedelta(days=i % 3)  # 11-10~12
    return date(2025, 11, 20) + timedelta(days=i % 3)                   # 11-20~22

RESP_KIND = ['打开', '点击', '加购', '浏览']
FAIL_REASON = {'邮件': '邮件退信(地址无效)', '短信': '短信停机/拒收',
               '企微': '企微好友已删除', 'push': '推送未送达(通知关闭)'}
CH_EN = {'邮件': '邮件', '短信': '短信', '企微': '企微', 'push': 'App push'}

customers = []   # dict
touches = []     # dict rows
orders = []      # dict rows
i = 0
for p in PLAN:
    for _ in range(p['n']):
        i += 1
        cid = f'CU-{i:03d}'
        reg = REG_CH[(i * 3 + 1) % 10]
        level = LEVEL.get(cid, '普通')
        c = dict(cid=cid, reg=reg, site=SITE[reg], level=level, seg=p['seg'],
                 ch=p['ch'], wave=p['wave'], resp_kind=p['resp'], order_kind=p['order'],
                 coupon=p['coupon'])
        customers.append(c)

# ---- 2a. 历史订单（沉睡客户：全部 ≤2025-07-02） ----
def gen_hist(c, k):
    """生成k笔历史订单，末笔≤2025-07-02；CU-004末笔恰=2025-07-02"""
    if c['cid'] == 'CU-004':
        last = date(2025, 7, 2)
    else:
        last = date(2025, 5, 10) + timedelta(days=rng.randint(0, 53))  # ≤2025-07-02
    ds = [last]
    for _ in range(k - 1):
        ds.append(ds[-1] - timedelta(days=rng.randint(25, 60)))
    ds = [d for d in ds if d >= date(2025, 1, 20)]
    ds.sort()
    for d in ds:
        amt = round(rng.uniform(18, 210), 1)
        orders.append(dict(cid=c['cid'], d=d, amt=amt, qty=rng.randint(1, 4),
                           ch=c['reg'], coupon='否'))
    return ds[-1]

hist_n = {'untouched': (1, 2), 'organic': (1, 2), 'tcold': (1, 3),
          'awoken': (2, 3), 'repurch': (2, 4)}
for c in customers:
    lo, hi = hist_n[c['seg']]
    c['last_hist'] = gen_hist(c, rng.randint(lo, hi))

# ---- 2b. 触达与响应明细 ----
early_order_dates = ['2025-11-10', '2025-11-13', '2025-11-14']   # repurch order≤11-15
mid_order_dates   = ['2025-11-17', '2025-11-22', '2025-11-28']   # repurch 企微早响应
tid_cnt = 0
early_resp_pool = [3, 1, 2, 0]      # 响应距首次送达1~4天
for c in customers:
    seg, ch, wave = c['seg'], c['ch'], c['wave']
    first_wave = wave if wave in ('W1', 'W2') else 'W1'  # placeholder
    # 主波次：邮件/push=W1，短信/企微=W2；W3-first客户先有一次主波次失败
    primary = 'W1' if ch in ('邮件', 'push') else 'W2'
    def put(d, w, status, fail='', resp='', rd=''):
        global tid_cnt
        tid_cnt += 1
        touches.append(dict(no=f'TC-{tid_cnt:04d}', cid=c['cid'], d=d, wave=w,
                            ch=CH_EN[ch], status=status, fail=fail, resp=resp, rd=rd))
    if wave == 'W3':
        put(wave_date(primary, i2 := tid_cnt), primary, '失败', FAIL_REASON[ch])
        fs = wave_date('W3', tid_cnt)
    else:
        fs = wave_date(primary, tid_cnt)
    if seg in ('untouched', 'organic'):
        if wave != 'W3':  # 主波次失败
            put(wave_date(primary, tid_cnt), primary, '失败', FAIL_REASON[ch])
        put(wave_date('W3', tid_cnt), 'W3', '失败', FAIL_REASON[ch])
        c['first_success'] = None
        c['resp'] = '无响应'; c['resp_date'] = None
        if seg == 'organic':  # 未触达自然回流：观察窗内自然下单，不算复购回流
            od = date(2025, 11, 25) + timedelta(days=tid_cnt % 3)
            amt = round(rng.uniform(40, 120), 1)
            orders.append(dict(cid=c['cid'], d=od, amt=amt, qty=rng.randint(1, 2),
                               ch=c['reg'], coupon='否'))
            c['order_date'] = od; c['order_amt'] = amt
    else:
        if wave != 'W3':
            put(fs, primary, '成功')
            c['first_success'] = fs
        else:
            c['first_success'] = fs
            put(fs, 'W3', '成功')
        # 响应
        rk = c['resp_kind']
        if rk:
            c['resp'] = RESP_KIND[(tid_cnt + len(c['cid'])) % 4]
            lag = 1 + (tid_cnt % 4)  # 1~4天
            if rk == 'early':
                rd = fs + timedelta(days=lag)
                if rd > MID_DATE: rd = MID_DATE
            elif rk == 'mid':
                rd = date(2025, 11, 16) + timedelta(days=tid_cnt % 4)   # 11-16~19
            else:  # late
                rd = fs + timedelta(days=1 + tid_cnt % 2)               # W3成功次日起
                if rd <= MID_DATE: rd = date(2025, 11, 21)
            c['resp_date'] = rd
            touches[-1]['resp'] = c['resp']; touches[-1]['rd'] = str(rd)
        else:
            c['resp'] = '无响应'; c['resp_date'] = None
            if seg == 'tcold' and wave != 'W3':
                put(wave_date('W3', tid_cnt), 'W3', '成功')  # W3提醒(仍无响应)
        # 复购订单
        ok = c['order_kind']
        if seg == 'repurch':
            if ok == 'early':
                od = D(early_order_dates.pop(0))
            elif ok == 'mid':
                od = D(mid_order_dates.pop(0))
            else:
                od = fs + timedelta(days=4)
                if od < date(2025, 11, 24): od = date(2025, 11, 24) + timedelta(days=tid_cnt % 4)
            assert c['first_success'] and od >= c['first_success'], c['cid']
            amt = round(rng.uniform(38, 160), 1)
            orders.append(dict(cid=c['cid'], d=od, amt=amt, qty=rng.randint(1, 3),
                               ch=c['reg'], coupon='是' if c['coupon'] else '否'))
            c['order_date'] = od; c['order_amt'] = amt
        else:
            c['order_date'] = None

# ---- 2c. 非沉睡客户 20人（CU-091~110） ----
active = []
for j in range(20):
    cid = f'CU-{91 + j:03d}'
    reg = REG_CH[(j * 7 + 3) % 10]
    level = ['普通'] * 12 + ['银卡'] * 5 + ['金卡'] * 2 + ['铂金']
    a = dict(cid=cid, reg=reg, site=SITE[reg], level=level[j])
    if cid == 'CU-091':
        # 边界：最近下单恰为2025-07-03(=基准日-90天),不属沉睡;11月仍下单
        a['orders'] = [(date(2025, 4, 12), 88.5), (date(2025, 7, 3), 45.9),
                       (date(2025, 11, 8), 52.4)]
    elif cid in ('CU-109', 'CU-110'):
        a['orders'] = []   # 注册未下单（2025-09/10新注册），不属沉睡池
    else:
        n = rng.randint(2, 4)
        last = date(2025, 8, 5) + timedelta(days=rng.randint(0, 107))  # 8月~11月
        ds = sorted([last] + [last - timedelta(days=rng.randint(30, 90) * k) for k in range(1, n)])
        ds = [d for d in ds if d >= date(2025, 2, 1)]
        if ds[-1] != last: ds.append(last)
        a['orders'] = [(d, round(rng.uniform(20, 200), 1)) for d in ds]
    for d, amt in a['orders']:
        orders.append(dict(cid=cid, d=d, amt=amt, qty=rng.randint(1, 4),
                           ch=reg, coupon='否'))
    active.append(a)

orders.sort(key=lambda o: (o['cid'], o['d']))
for k, o in enumerate(orders, 1):
    o['no'] = f'SO-{k:04d}'

# ============ 3. 漏斗计算引擎（WK-001~007） ============
def pool_of(asof=POOL_DATE):
    """沉睡池：截至asof订单≥1 且 最近下单距asof>90天"""
    pool = set()
    seen = {}
    for o in orders:
        if o['d'] <= asof:
            seen.setdefault(o['cid'], []).append(o['d'])
    for cid, ds in seen.items():
        if (asof - max(ds)).days > 90:
            pool.add(cid)
    return pool

def funnel_at(asof):
    """asof时点漏斗：仅统计该时点前行为。返回 dict"""
    pool = pool_of()
    out = {}
    for c in customers:
        cid = c['cid']
        if cid not in pool: continue
        succ = [t for t in touches if t['cid'] == cid and t['status'] == '成功' and t['d'] <= asof]
        if not succ:
            n_ord = sum(1 for o in orders if o['cid'] == cid and o['d'] > POOL_DATE and o['d'] <= asof)
            out[cid] = '未触达自然回流' if n_ord else '未触达未回流'
            continue
        fs = min(t['d'] for t in succ)
        resp = any(t['resp'] and t['rd'] and D(t['rd']) <= asof for t in succ)
        n_ord = sum(1 for o in orders if o['cid'] == cid and o['d'] >= fs and o['d'] <= asof)
        if n_ord: out[cid] = '复购回流'
        elif resp: out[cid] = '已唤醒未复购'
        else: out[cid] = '已触达未唤醒'
    return out

STAGE_L = ['未触达未回流', '未触达自然回流', '已触达未唤醒', '已唤醒未复购', '复购回流']
mid_f = funnel_at(MID_DATE)
end_f = funnel_at(END_DATE)
pool = pool_of()
assert len(pool) == 90, len(pool)
def cnt(f): return {s: sum(1 for v in f.values() if v == s) for s in STAGE_L}
cm, ce = cnt(mid_f), cnt(end_f)
print('MID:', cm); print('END:', ce)
assert (cm['未触达未回流'] + cm['未触达自然回流']) == 20
assert ce['已触达未唤醒'] + ce['已唤醒未复购'] + ce['复购回流'] == 82
assert ce['已唤醒未复购'] + ce['复购回流'] == 25
assert ce['复购回流'] == 9 and ce['未触达自然回流'] == 2
assert cm['已触达未唤醒'] + cm['已唤醒未复购'] + cm['复购回流'] == 70
assert cm['已唤醒未复购'] + cm['复购回流'] == 14 and cm['复购回流'] == 3

touched_end = ce['已触达未唤醒'] + ce['已唤醒未复购'] + ce['复购回流']
awoken_end = ce['已唤醒未复购'] + ce['复购回流']
rep_end = ce['复购回流']
P = lambda a, b: round(a / b * 100, 1)
r_touch, r_awake, r_rep, r_pool = P(touched_end, 90), P(awoken_end, touched_end), P(rep_end, awoken_end), P(rep_end, 90)
# 中期口径
touched_mid = 70; awoken_mid = 14; rep_mid = 3
mr = dict(touch=P(touched_mid, 90), awake=P(awoken_mid, touched_mid),
          rep=P(rep_mid, awoken_mid), pool=P(rep_mid, 90))

# 预警 T1~T4
def judge(v, lo_y, lo_r, high=True):
    """high=True: 高好(低于黄区下限红);返回 正常/黄色关注/红色预警"""
    pass
t1 = '正常' if r_touch >= 95 else ('黄色关注' if r_touch >= 85 else '红色预警')
t2 = '正常' if r_awake >= 30 else ('黄色关注' if r_awake >= 20 else '红色预警')
t3 = '正常' if r_rep >= 40 else ('黄色关注' if r_rep >= 30 else '红色预警')
t4 = '正常' if r_pool >= 12 else ('黄色关注' if r_pool >= 8 else '红色预警')
alerts = [t for t, v in [('T1', t1), ('T2', t2), ('T3', t3), ('T4', t4)] if v != '正常']

# 渠道×漏斗（按主触达渠道）
ch_tab = {}
for c in customers:
    ch_tab.setdefault(c['ch'], {s: 0 for s in STAGE_L})
    ch_tab[c['ch']][end_f[c['cid']]] += 1
# 会员等级×回流
lv_tab = {}
for c in customers:
    lv_tab.setdefault(c['level'], dict(pool=0, rep=0, touch=0, awake=0))
    lv_tab[c['level']]['pool'] += 1
    st = end_f[c['cid']]
    if st != '未触达未回流' and st != '未触达自然回流': lv_tab[c['level']]['touch'] += 1
    if st in ('已唤醒未复购', '复购回流'): lv_tab[c['level']]['awake'] += 1
    if st == '复购回流': lv_tab[c['level']]['rep'] += 1
coupon_n = sum(1 for c in customers if c.get('order_kind') and c['seg'] == 'repurch' and c['coupon'])
rep_gmv = round(sum(o['amt'] for o in orders if o['cid'] in {c['cid'] for c in customers if c['seg'] == 'repurch'} and o['d'] > POOL_DATE), 1)
hist2 = sum(1 for c in customers if sum(1 for o in orders if o['cid'] == c['cid'] and o['d'] <= POOL_DATE) >= 2)

stats = dict(
    total_customers=110, pool=90, non_pool=20,
    mid=dict(touched=touched_mid, awoken=awoken_mid, rep=rep_mid, organic=0,
             r=mr),
    end=dict(touched=touched_end, awoken=awoken_end, rep=rep_end,
             tcold=ce['已触达未唤醒'], awake_nr=ce['已唤醒未复购'],
             untouched=ce['未触达未回流'], organic=ce['未触达自然回流'],
             r_touch=r_touch, r_awake=r_awake, r_rep=r_rep, r_pool=r_pool),
    alerts=dict(T1=t1, T2=t2, T3=t3, T4=t4, yellow=len(alerts), red=0),
    ch_tab=ch_tab, lv_tab=lv_tab, coupon_n=coupon_n, rep_gmv=rep_gmv,
    hist2=hist2, n_orders=len(orders), n_touches=len(touches),
)
print(json.dumps(stats, ensure_ascii=False, indent=1, default=str))
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)
json.dump(dict(customers=[dict(cid=c['cid'], reg=c['reg'], level=c['level'], seg=c['seg'],
                             stage_mid=mid_f[c['cid']], stage_end=end_f[c['cid']],
                             last_hist=str(c['last_hist']),
                             fs=str(c.get('first_success')), resp=c.get('resp'),
                             rd=str(c.get('resp_date')), od=str(c.get('order_date'))) for c in customers],
               touches=[{k: str(v) for k, v in t.items()} for t in touches],
               orders=[{k: str(v) for k, v in o.items()} for o in orders]),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 4. xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')

def sheet(ws, headers, rows_data, widths, title, notes=None, ncol=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT
            r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.0'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---------- 附件01 客户主数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
reg_date = {}
k = 0
for c in customers:
    reg_date[c['cid']] = str(date(2023, 3, 1) + timedelta(days=rng.randint(0, 800)))
for a in active:
    reg_date[a['cid']] = str(date(2025, 9, 15) if a['cid'] == 'CU-109' else
                             (date(2025, 10, 5) if a['cid'] == 'CU-110' else
                              date(2024, 1, 1) + timedelta(days=rng.randint(0, 600))))
rows = [[c['cid'], c['reg'], c['site'], c['level'], reg_date[c['cid']]] for c in customers]
rows += [[a['cid'], a['reg'], a['site'], a['level'], reg_date[a['cid']]] for a in active]
sheet(ws, ['客户ID', '注册渠道', '国家/站点', '会员等级', '注册日期'], rows, [10, 16, 10, 10, 12],
      '棉朵BloomBaby · 客户生命周期运营 · 附件01 客户主数据（共110名客户）',
      notes=['口径说明：①会员等级为2025-11-01时点等级（普通/银卡/金卡/铂金）；②沉睡客户池锁定基准日为2025-10-01，判定规则见附件04 WK-001；③客户订单明细见附件02；④唤醒活动触达与响应明细见附件03；⑤2025-11-15中期监控快照见附件05。'])
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx'))

# ---------- 附件02 客户订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
rows = [[o['no'], o['cid'], str(o['d']), o['ch'], o['amt'], o['qty'], o['coupon']] for o in orders]
sheet(ws, ['订单号', '客户ID', '下单日期', '下单渠道', '金额(USD)', '商品件数', '唤醒券核销'], rows,
      [11, 10, 12, 16, 10, 10, 10],
      '棉朵BloomBaby · 客户生命周期运营 · 附件02 客户订单明细（2025-01-20~2025-11-30）',
      notes=['口径说明：①金额为USD口径，跨境订单已按2025-10均值汇率折算；②唤醒券为本次沉睡唤醒活动发放（满$79减$15），仅随成功触达下发，"是"=该订单核销唤醒券；③沉睡池判定仅使用≤2025-10-01的订单，10月以后新订单不改变池资格（WK-001）；④无订单客户在订单明细中不出现。'])
wb.save(os.path.join(ATT, '附件02_客户订单明细.xlsx'))

# ---------- 附件03 唤醒活动触达与响应明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '触达与响应'
rows = [[t['no'], t['cid'], str(t['d']), t['wave'], t['ch'], t['status'],
         t['fail'] or '—', t['resp'] or '—', t['rd'] or '—'] for t in touches]
sheet(ws, ['记录ID', '客户ID', '触达日期', '触达波次', '触达渠道', '送达状态', '失败原因', '响应行为', '响应日期'],
      rows, [10, 10, 12, 10, 10, 10, 20, 10, 12],
      '棉朵BloomBaby · 沉睡客户唤醒专项 · 附件03 触达与响应明细（2025-11-01~11-30，三波触达）',
      notes=['口径说明：①触达波次 W1=11-03~05（邮件/App push）、W2=11-10~12（短信/企微）、W3=11-20~22（全渠道补触达与提醒）；②送达状态"成功"才计为已触达（WK-002）；③响应行为为触达后客户产生的最强行为（打开<浏览<点击<加购<下单），响应日期须不早于该次触达日期；④未触达客户无成功记录。'])
wb.save(os.path.join(ATT, '附件03_唤醒活动触达与响应明细.xlsx'))

# ---------- 附件04 阶段定义与监控口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控口径'
rules = [
    ['WK-001', '沉睡客户池锁定', '以2025-10-01为锁定基准日：历史订单数≥1 且 最近下单日期距基准日>90天（即最近下单≤2025-07-02）的客户进入沉睡池；2025-10-01之后的新订单不改变池资格；无订单客户不入池'],
    ['WK-002', '触达判定', '活动期2025-11-01~11-30内，沉睡池客户有≥1次触达送达状态为"成功"即计为已触达；全部触达失败或无任何触达记录=未触达'],
    ['WK-003', '唤醒判定', '已触达客户在首次送达成功之后产生任一响应行为（打开/浏览/点击/加购）即计为已唤醒；仅送达成功但无响应=已触达未唤醒'],
    ['WK-004', '复购回流判定', '已触达客户在首次送达成功之后至2025-11-30产生≥1笔新订单即计为复购回流（下单视为最强响应，复购客户同时计入已唤醒）'],
    ['WK-005', '自然回流单列', '未触达客户在观察窗内的新订单记为自然回流，不计入复购回流分子与已唤醒，单列呈现'],
    ['WK-006', '阶段优先级', '按 复购回流>已唤醒未复购>已触达未唤醒>未触达 顺序归属，每客户仅归属最深一个阶段'],
    ['WK-007', '监控时点', '中期快照2025-11-15（仅统计11-15前达标行为，见附件05）、期末快照2025-11-30、报告基准日2025-12-01；环比=期末-中期'],
    ['WK-008', '预警阈值T1（触达率）', '已触达/沉睡池 ≥95%正常；85%~95%黄色关注；<85%红色预警'],
    ['WK-009', '预警阈值T2/T3（漏斗转化）', '触达→唤醒率（已唤醒/已触达）≥30%正常、20%~30%黄色、<20%红色；唤醒→复购率（复购回流/已唤醒）≥40%正常、30%~40%黄色、<30%红色'],
    ['WK-010', '预警阈值T4（池回流率）', '复购回流/沉睡池 ≥12%正常；8%~12%黄色关注；<8%红色预警；所有占比分母须标注（池90/触达82/唤醒25）'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 24, 110],
      '棉朵BloomBaby · 沉睡客户唤醒回流监控口径（2025-11版）',
      notes=['说明：①触达/响应事实以附件03为准，订单事实以附件02为准，金额统一USD口径；②中期快照适用同一套规则，仅统计2025-11-15前达标行为；③自然回流（WK-005）不计入漏斗各级分子，仅单列。'])
wb.save(os.path.join(ATT, '附件04_沉睡唤醒阶段定义与监控口径.xlsx'))

# ---------- 附件05 中期监控快照 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '中期快照'
rows = [
    ['沉睡客户池（WK-001）', 90, '—', '截至2025-10-01锁定，不随时间变化'],
    ['已触达', touched_mid, f'{mr["touch"]}%', f'{touched_mid}/90，首次送达成功≤2025-11-15'],
    ['已唤醒', awoken_mid, f'{mr["awake"]}%', f'{awoken_mid}/{touched_mid}，响应日期≤2025-11-15'],
    ['复购回流', rep_mid, f'{mr["rep"]}%', f'{rep_mid}/{awoken_mid}，首次送达后新订单≤2025-11-15'],
    ['未触达自然回流', 0, '0.0%', '单列项，不计入漏斗分子'],
    ['沉睡池回流率（T4口径）', rep_mid, f'{mr["pool"]}%', f'{rep_mid}/90'],
]
sheet(ws, ['漏斗阶段', '客户数(2025-11-15)', '转化率', '口径/分母'], rows, [26, 18, 10, 50],
      '棉朵BloomBaby · 附件05 2025-11-15 沉睡唤醒中期监控快照（CRM系统导出）',
      notes=['口径说明：①本快照由CRM系统按附件04同一套规则在2025-11-15时点生成，仅统计11-15前达标行为；②W3波次（11-20~22）尚未开始，中期触达率偏低属预期；③期末对比基准为2025-11-30观察截止值。'])
wb.save(os.path.join(ATT, '附件05_2025-11-15中期监控快照.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 唤醒漏斗与环比
ws = wb.active; ws.title = '唤醒漏斗与环比'
rows = [
    ['沉睡客户池', 90, 90, 0, '—', 'WK-001，池锁定不随时间变化'],
    ['已触达', touched_mid, touched_end, touched_end - touched_mid, f'{r_touch}%', f'触达率=已触达/沉睡池={touched_end}/90'],
    ['已唤醒', awoken_mid, awoken_end, awoken_end - awoken_mid, f'{r_awake}%', f'触达→唤醒率=已唤醒/已触达={awoken_end}/{touched_end}'],
    ['复购回流', rep_mid, rep_end, rep_end - rep_mid, f'{r_rep}%', f'唤醒→复购率=复购回流/已唤醒={rep_end}/{awoken_end}'],
    ['未触达自然回流', 0, ce['未触达自然回流'], ce['未触达自然回流'], '—', '单列项（WK-005），不计入漏斗分子'],
    ['沉睡池回流率（T4口径）', rep_mid, rep_end, rep_end - rep_mid, f'{r_pool}%', f'复购回流/沉睡池={rep_end}/90'],
]
sheet(ws, ['漏斗阶段', '客户数(11-15)', '客户数(11-30)', '环比变动', '期末转化率', '口径/分母'], rows,
      [22, 14, 14, 12, 12, 52],
      '棉朵BloomBaby · 2025年11月沉睡客户唤醒回流监控报告（观察期2025-11-01~11-30，报告基准日2025-12-01）',
      notes=['口径说明：①两期均按附件04规则WK-001~007计算，中期仅统计11-15前达标行为；②环比=期末-中期；③沉睡池90人于2025-10-01锁定，期末漏斗=触达82→唤醒25→复购9。'])
# Sheet2 触达渠道×漏斗
ws2 = wb.create_sheet('触达渠道×漏斗')
rows = []
for ch in ['邮件', '短信', '企微', 'push']:
    d = ch_tab[ch]
    pool_n = sum(d.values())
    t_n = d['已触达未唤醒'] + d['已唤醒未复购'] + d['复购回流']
    a_n = d['已唤醒未复购'] + d['复购回流']
    rows.append([CH_EN[ch], pool_n, d['未触达未回流'] + d['未触达自然回流'], t_n,
                 f'{P(t_n, pool_n)}%', a_n, f'{P(a_n, t_n)}%',
                 d['复购回流'], f'{P(d["复购回流"], a_n)}%', d['未触达自然回流']])
rows.append(['合计', 90, 8, touched_end, f'{r_touch}%', awoken_end, f'{r_awake}%', rep_end, f'{r_rep}%', ce['未触达自然回流']])
sheet(ws2, ['触达渠道', '沉睡池客户数', '未触达', '已触达', '触达率', '已唤醒', '触达→唤醒率', '复购回流', '唤醒→复购率', '自然回流'],
      rows, [10, 13, 9, 9, 10, 9, 13, 10, 13, 10],
      '棉朵BloomBaby · 主触达渠道×唤醒漏斗（期末2025-11-30）',
      notes=['口径说明：①主触达渠道=该客户首次送达成功所在渠道（未触达客户按其活动分配渠道）；②企微触达→唤醒率42.1%（8/19）为最优，短信18.2%（4/22）最弱；③自然回流2人（短信1/企微1）均为未触达客户，不计入漏斗。'])
# Sheet3 会员等级×回流与券核销
ws3 = wb.create_sheet('维度洞察')
rows = []
for lv in ['普通', '银卡', '金卡', '铂金']:
    d = lv_tab[lv]
    rows.append([lv, d['pool'], d['touch'], d['awake'], d['rep'], f'{P(d["rep"], d["pool"])}%'])
rows.append(['合计', 90, touched_end, awoken_end, rep_end, f'{r_pool}%'])
rows.append(['——唤醒券核销——', '', '', '', '', ''])
rows.append(['复购回流订单中核销唤醒券', rep_end, '', coupon_n, '', f'{coupon_n}/{rep_end}'])
rows.append(['自然回流（未触达自购）', '', '', ce['未触达自然回流'], '', '未收到券'])
lv_note = '；'.join(f'{lv}{P(lv_tab[lv]["rep"], lv_tab[lv]["pool"])}%' for lv in ['铂金', '金卡', '银卡', '普通'])
sheet(ws3, ['会员等级/指标', '沉睡池客户数', '已触达', '已唤醒/券核销', '复购回流', '回流率/占比'],
      rows, [20, 14, 9, 14, 10, 12],
      '棉朵BloomBaby · 会员等级×沉睡回流 与 唤醒券核销（期末2025-11-30）',
      notes=[f'口径说明：①回流率=复购回流/该等级沉睡池客户数；②高等级客户回流显著更高（{lv_note}）；③复购9单中{coupon_n}单核销唤醒券（满$79减$15），复购GMV合计${rep_gmv:,.1f}。'])
# Sheet4 客户明细
ws4 = wb.create_sheet('客户明细')
rows = []
for c in customers:
    cid = c['cid']
    n_hist = sum(1 for o in orders if o['cid'] == cid and o['d'] <= POOL_DATE)
    fs = c.get('first_success')
    rows.append([cid, c['reg'], c['level'], n_hist, str(c['last_hist']),
                 '沉睡', CH_EN[c['ch']],
                 str(fs) if fs else '—', c.get('resp') or '—',
                 str(c['resp_date']) if c.get('resp_date') else '—',
                 str(c['order_date']) if c.get('order_date') else '—',
                 '是' if c.get('coupon') and c['seg'] == 'repurch' else '否',
                 mid_f[cid], end_f[cid]])
sheet(ws4, ['客户ID', '注册渠道', '会员等级', '历史订单数', '最近下单(≤10-01)', '沉睡判定',
            '主触达渠道', '首次送达成功', '响应行为', '响应日期', '复购订单日', '唤醒券核销', '阶段(11-15)', '阶段(11-30)'],
      rows, [10, 15, 9, 11, 15, 9, 11, 13, 10, 12, 12, 10, 14, 14],
      '棉朵BloomBaby · 沉睡客户级判定明细（沉睡池90人，池锁定2025-10-01）',
      notes=['口径说明：①阶段按WK-006优先级归属最深阶段；②"首次送达成功"为首次触达成功日期，未触达为"—"；③复购订单日须≥首次送达成功日（WK-004）；④未触达自然回流客户的订单不计入复购回流（WK-005）。'])
# Sheet5 预警与建议
ws5 = wb.create_sheet('预警与建议')
rows = [
    ['T1', '触达率（已触达/沉睡池）', '≥95%正常/85-95%黄/<85%红(WK-008)', f'{r_touch}% ({touched_end}/90)', t1,
     '黄色关注：8名客户全渠道送达失败（邮件退信3/短信停机3/企微删好友1/push未送达1），建议转人工外呼或剔除无效联系方式后进入12月圣诞波次补触达'],
    ['T2', '触达→唤醒率（已唤醒/已触达）', '≥30%正常/20-30%黄/<20%红(WK-009)', f'{r_awake}% ({awoken_end}/{touched_end})', t2,
     '正常：中期曾处20.0%(14/70)黄色下沿，W3波次后回升至30.5%；短信渠道18.2%明显低于企微42.1%，建议短信文案加入券面额前置'],
    ['T3', '唤醒→复购率（复购回流/已唤醒）', '≥40%正常/30-40%黄/<30%红(WK-009)', f'{r_rep}% ({rep_end}/{awoken_end})', t3,
     '黄色关注：16名已唤醒客户未下单，其中浏览/打开级响应占多数；建议对加购未购人群48小时内二次推送限时券加码'],
    ['T4', '沉睡池回流率（复购回流/沉睡池）', '≥12%正常/8-12%黄/<8%红(WK-010)', f'{r_pool}% ({rep_end}/90)', t4,
     f'黄色关注：距12%正常线差2人；高等级客户回流显著更高（铂金{P(lv_tab["铂金"]["rep"],4)}%/金卡{P(lv_tab["金卡"]["rep"],9)}% vs 银卡{P(lv_tab["银卡"]["rep"],21)}%/普通{P(lv_tab["普通"]["rep"],56)}%），建议12月圣诞波次资源向高等级沉睡客户倾斜'],
]
sheet(ws5, ['预警编号', '监控指标', '阈值规则', '实际值', '判定', '建议动作'], rows,
      [8, 26, 34, 20, 10, 70],
      '棉朵BloomBaby · 沉睡唤醒监控预警判定与建议（阈值见附件04 WK-008~010）',
      notes=['说明：①判定=正常/黄色关注/红色预警；②本期触发黄色关注3项(T1/T3/T4)、红色0项；③自然回流2人为单列项，不进入T1~T4分子。'])
wb.save(os.path.join(DEL, '2025年11月沉睡客户唤醒回流监控报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
print(' del:', os.listdir(DEL))
