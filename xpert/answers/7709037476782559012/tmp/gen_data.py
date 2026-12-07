#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037476782559012 客户分层与画像工作流 > 监控客户层级迁移（P1，meta_hit=true）
场景：棉朵BloomBaby 月度常规层级迁移监控（《2025年10月客户层级迁移监控月报》）。
  快照日 T1=2025-09-30（上月末）、T2=2025-10-31（本月末），监控运行日 2025-11-03；
  90天滚动窗口：T1窗=2025-07-03~09-30，T2窗=2025-08-03~10-31；金额CNY口径。
  与同 s3 姊妹题差异：参考题 7705056684168056616=USD/跨境渠道/隔月快照(09-01 vs 11-01)；
  T6(7709037547016212278)=双11后专项监控（大促拉新首月留存+活动驱动归因）；
  本题=CNY/国内全渠道/月度例行(09-30 vs 10-31)+降级归因四分类
  （R1退货率升高/R2活跃度衰减/R3消费下降/R4权益未使用）+渠道降级集中度预警P6。
输入：附件01客户主数据（120名）、附件02客户订单明细（2024-11~2025-10，CNY）、
  附件03层级定义与迁移监控口径LM-001~014、附件04 2025-09-30客户层级快照（CRM导出）、
  附件05会员权益发放与核销记录（2025-10）。
产出：attachments 5份xlsx + deliverables 1份xlsx（5表）+ tmp/stats.json。
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date, timedelta
from collections import Counter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037476782559012")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMPD = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMPD):
    os.makedirs(d, exist_ok=True)


def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


# ============ 监控口径常量 ============
T1 = date(2025, 9, 30)
T2 = date(2025, 10, 31)
RUN = date(2025, 11, 3)
W1 = (T1 - timedelta(days=89), T1)   # 2025-07-03 ~ 09-30
W2 = (T2 - timedelta(days=89), T2)   # 2025-08-03 ~ 10-31
HIST_START = date(2024, 11, 1)

ORDER = ['钻石', '黄金', '白银', '新客', '普通', '沉睡']
RANK = {t: i for i, t in enumerate(ORDER)}
HV = ('钻石', '黄金')

def _d(s):
    return date.fromisoformat(s) if isinstance(s, str) else s


def tier_of(oc, snap):
    """LM-004~010：返回 (层级, n90, gmv90)。窗口=[snap-89d,snap]含首尾；
    n90/gmv90 仅计状态≠已退款订单；首单日期含退款单。"""
    if not oc:
        return '沉睡', 0, 0.0
    w0, w1 = snap - timedelta(days=89), snap
    in_w = [o for o in oc if w0 <= _d(o['date']) <= w1]
    valid = [o for o in in_w if o['status'] != '已退款']
    n90 = len(valid)
    gmv90 = round(sum(o['amt'] for o in valid), 2)
    first = min(_d(o['date']) for o in oc)
    if n90 >= 4 and gmv90 >= 3000:
        return '钻石', n90, gmv90
    if n90 >= 3 and gmv90 >= 1200:
        return '黄金', n90, gmv90
    if gmv90 >= 400:
        return '白银', n90, gmv90
    if w0 <= first <= w1:
        return '新客', n90, gmv90
    if n90 >= 1:
        return '普通', n90, gmv90
    return '沉睡', n90, gmv90


def win_refunds(oc, snap):
    """快照窗口内退款单数（状态=已退款）。"""
    w0, w1 = snap - timedelta(days=89), snap
    return sum(1 for o in oc if o['status'] == '已退款' and w0 <= _d(o['date']) <= w1)


# ============ 客户宇宙（120人，六渠道） ============
rng = random.Random(20251103)
customers = {}
orders = []
benefits = []
_seq = [0]

def new_cid():
    _seq[0] += 1
    return f'CU-{_seq[0]:03d}'

def mk_cust(cid, ch, reg_date):
    customers[cid] = dict(cid=cid, reg_ch=ch, reg_date=reg_date.isoformat(),
                          member_id=f'MBR-{int(cid[3:]):03d}',
                          contact=f'u{int(cid[3:]):03d}@example.com' if int(cid[3:]) % 2 == 0 else '')

def add(cid, y, m, d, amt, ch=None, status='已完成'):
    orders.append(dict(cid=cid, date=date(y, m, d).isoformat(),
                       ch=ch or customers[cid]['reg_ch'], amt=round(float(amt), 2),
                       qty=rng.randint(1, 4), status=status))

def J(y, m, d, j=0):
    """日期抖动±j天（防同质化）。"""
    return date(y, m, d) + timedelta(days=rng.randint(-j, j) if j else 0)

CHS = dict(tm='天猫旗舰店', jd='京东自营', dy='抖音小店', sw='私域小程序', ls='线下门店', cb='跨境站点')
CATS = ['纸尿裤', '奶粉', '辅食', '洗护', '玩具', '出行装备', '寝居']

# ---- 订单生成器（按原型） ----
def orders_A_dia(cid, ch):
    for dt in [J(2025, 3, 12, 4), J(2025, 4, 18, 4), J(2025, 5, 22, 4), J(2025, 6, 25, 3)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(600, 900))
    for dt in [J(2025, 7, 10, 3), J(2025, 7, 28, 2), J(2025, 8, 15, 4),
               J(2025, 9, 2, 3), J(2025, 9, 20, 4), J(2025, 10, 8, 3), J(2025, 10, 24, 4)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(650, 950))

def orders_A_gold(cid, ch):
    for dt in [J(2025, 2, 10, 5), J(2025, 4, 5, 5), J(2025, 6, 10, 4)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(300, 500))
    for dt in [J(2025, 7, 15, 3), J(2025, 8, 20, 4), J(2025, 9, 15, 4),
               J(2025, 10, 10, 3), J(2025, 10, 28, 2)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(430, 620))

def orders_Bh_dor(cid, ch):
    """高价值集中夏末→T1钻石、T2沉睡/白银（08-02 vs 08-03边界）。"""
    for dt in [J(2025, 6, 22, 3), J(2025, 7, 6, 2), J(2025, 7, 18, 3),
               J(2025, 7, 29, 2), J(2025, 8, 2, 1)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(760, 980))

def orders_Bh_reg(cid, ch):
    """高价值集中夏末+残单→T1钻石、T2普通。"""
    for dt in [J(2025, 6, 25, 3), J(2025, 7, 8, 2), J(2025, 7, 20, 3), J(2025, 8, 1, 1)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(760, 980))
    dt = J(2025, 9, 6, 4)
    add(cid, dt.year, dt.month, dt.day, rng.uniform(130, 260))

def orders_Bm_dor(cid, ch):
    """中值夏末→T1白银、T2沉睡。"""
    for dt in [J(2025, 7, 10, 3), J(2025, 7, 28, 3)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(230, 360))

def orders_Bm_reg(cid, ch):
    """中值夏末+残单→T1白银、T2普通。"""
    for dt in [J(2025, 7, 12, 3), J(2025, 7, 30, 3)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(230, 350))
    dt = J(2025, 9, 14, 5)
    add(cid, dt.year, dt.month, dt.day, rng.uniform(120, 200))

def orders_C_silver(cid, ch):
    """10月新晋→白银。"""
    d1 = J(2025, 10, 6, 3); d2 = J(2025, 10, 19, 4)
    if d2 <= d1:
        d2 = d1 + timedelta(days=8)
    add(cid, d1.year, d1.month, d1.day, rng.uniform(250, 350))
    add(cid, d2.year, d2.month, d2.day, rng.uniform(220, 300))

def orders_C_new(cid, ch):
    """10月新晋→新客（低值首单）。"""
    dt = J(2025, 10, 14, 9)
    add(cid, dt.year, dt.month, dt.day, rng.uniform(120, 360))

def orders_D_silver(cid, ch):
    """稳定中值→两期白银。"""
    for dt in [J(2025, 5, 12, 5), J(2025, 7, 8, 4), J(2025, 8, 25, 4),
               J(2025, 9, 18, 4), J(2025, 10, 15, 5)]:
        add(cid, dt.year, dt.month, dt.day, rng.uniform(170, 330))

def orders_D_reg(cid, ch):
    """低值活跃老客→两期普通（首单在窗外）。"""
    d0 = J(2025, 6, 12, 5); d1 = J(2025, 8, 10, 4); d2 = J(2025, 10, 12, 5)
    add(cid, d0.year, d0.month, d0.day, rng.uniform(120, 180))
    add(cid, d1.year, d1.month, d1.day, rng.uniform(120, 190))
    add(cid, d2.year, d2.month, d2.day, rng.uniform(120, 190))

def orders_D_up(cid, ch):
    """新客→白银升级（10月大额复购）。"""
    dt = J(2025, 7, 15, 4)
    add(cid, dt.year, dt.month, dt.day, rng.uniform(110, 150))
    add(cid, 2025, 10, 10, 450)
    add(cid, 2025, 10, 26, 380)

def orders_E_down(cid, ch):
    """低值新客→新客→沉睡；部分带10月退款单(R1)。"""
    dt = J(2025, 7, 14, 10)
    if dt > date(2025, 8, 2):
        dt = date(2025, 8, 2)
    add(cid, dt.year, dt.month, dt.day, rng.uniform(150, 380))
    if rng.random() < 0.3:
        add(cid, 2025, 10, rng.randint(5, 20), rng.uniform(200, 320), status='已退款')

def orders_E_sa(cid, ch):
    """低值新客→新客→普通（R4权益未使用池）。"""
    a1 = rng.uniform(160, 260)
    d1 = J(2025, 7, 25, 6); d2 = J(2025, 10, 15, 8)
    add(cid, d1.year, d1.month, d1.day, a1)
    add(cid, d2.year, d2.month, d2.day, a1 * rng.uniform(0.7, 1.0))

def orders_E_sb(cid, ch):
    """低值老客→两期普通（首单在窗外）。"""
    d0 = J(2025, 6, 8, 4); d1 = J(2025, 7, 25, 6); d2 = J(2025, 10, 15, 8)
    add(cid, d0.year, d0.month, d0.day, rng.uniform(150, 260))
    add(cid, d1.year, d1.month, d1.day, rng.uniform(150, 260))
    add(cid, d2.year, d2.month, d2.day, rng.uniform(150, 260))

def orders_F(cid, ch):
    """沉睡老客：全部订单≤2025-06-20。"""
    d1 = J(2025, 3, 10, 20); d2 = J(2025, 5, 10, 25)
    add(cid, d1.year, d1.month, d1.day, rng.uniform(220, 500))
    add(cid, d2.year, d2.month, min(d2.day, 20), rng.uniform(200, 460))


# ---- G 专项（手工规格：边界+归因四类+沉睡回归） ----
G_SPECS = {
    'G01': ('jd', '2025-01-15', [(2025, 7, 15, 620), (2025, 8, 10, 450), (2025, 9, 5, 330),
                                 (2025, 10, 8, 420, '已退款')]),
    'G02': ('tm', '2025-02-20', [(2025, 7, 20, 500), (2025, 8, 15, 400), (2025, 9, 10, 300),
                                 (2025, 10, 5, 350, '已退款')]),
    'G03': ('cb', '2025-03-10', [(2025, 7, 10, 300), (2025, 8, 10, 300),
                                 (2025, 10, 12, 280, '已退款')]),
    'G04': ('tm', '2025-01-08', [(2025, 7, 10, 700), (2025, 8, 10, 400),
                                 (2025, 9, 5, 400), (2025, 10, 15, 80)]),
    'G05': ('jd', '2025-02-14', [(2025, 7, 5, 700), (2025, 8, 20, 500),
                                 (2025, 9, 10, 400), (2025, 10, 20, 50)]),
    'G06': ('sw', '2025-07-20', [(2025, 7, 25, 220), (2025, 10, 8, 180)]),
    'G07': ('sw', '2025-07-15', [(2025, 7, 20, 260), (2025, 10, 15, 170)]),
    'G08': ('sw', '2025-04-02', [(2025, 7, 5, 300), (2025, 8, 10, 500),
                                 (2025, 9, 10, 500), (2025, 10, 8, 150)]),
    'G09': ('ls', '2024-12-05', [(2025, 4, 12, 350), (2025, 5, 20, 300), (2025, 10, 18, 500)]),
    'G10': ('cb', '2024-11-20', [(2025, 3, 15, 400), (2025, 5, 8, 280), (2025, 10, 22, 600)]),
}

# ---- 造册计划（arch, ch_code, sub）→ 客户槽位 ----
PLAN = []
def P(arch, ch, sub, n):
    PLAN.extend([(arch, ch, sub)] * n)

# 天猫旗舰店 33
P('A', 'tm', 'dia', 5); P('A', 'tm', 'gold', 3)
P('Bh', 'tm', 'dor', 1); P('Bm', 'tm', 'dor', 1); P('Bm', 'tm', 'reg', 2)
P('D', 'tm', 'silver', 7); P('D', 'tm', 'reg', 1); P('D', 'tm', 'up', 2)
P('E', 'tm', 'down', 2); P('E', 'tm', 'sa', 2); P('E', 'tm', 'sb', 1)
P('F', 'tm', 'dor', 4)
P('G', 'tm', 'G02', 1); P('G', 'tm', 'G04', 1)
# 京东自营 22
P('A', 'jd', 'dia', 3); P('A', 'jd', 'gold', 2)
P('Bh', 'jd', 'reg', 1); P('Bm', 'jd', 'dor', 1); P('Bm', 'jd', 'reg', 1)
P('D', 'jd', 'silver', 4); P('D', 'jd', 'reg', 1); P('D', 'jd', 'up', 1)
P('E', 'jd', 'down', 1); P('E', 'jd', 'sa', 1); P('E', 'jd', 'sb', 1)
P('F', 'jd', 'dor', 3)
P('G', 'jd', 'G01', 1); P('G', 'jd', 'G05', 1)
# 抖音小店 19
P('Bh', 'dy', 'dor', 4); P('Bh', 'dy', 'reg', 2)
P('Bm', 'dy', 'dor', 3); P('Bm', 'dy', 'reg', 2)
P('C', 'dy', 'silver', 1); P('C', 'dy', 'new', 1)
P('D', 'dy', 'silver', 3)
P('E', 'dy', 'down', 3)
# 私域小程序 18
P('A', 'sw', 'dia', 1); P('A', 'sw', 'gold', 3)
P('C', 'sw', 'silver', 3); P('C', 'sw', 'new', 3)
P('D', 'sw', 'silver', 5)
P('G', 'sw', 'G06', 1); P('G', 'sw', 'G07', 1); P('G', 'sw', 'G08', 1)
# 线下门店 15
P('A', 'ls', 'dia', 1); P('A', 'ls', 'gold', 2)
P('D', 'ls', 'silver', 4); P('D', 'ls', 'reg', 1)
P('E', 'ls', 'down', 1); P('E', 'ls', 'sa', 1); P('E', 'ls', 'sb', 1)
P('F', 'ls', 'dor', 3)
P('G', 'ls', 'G09', 1)
# 跨境站点 13
P('C', 'cb', 'silver', 2); P('C', 'cb', 'new', 2)
P('D', 'cb', 'silver', 3)
P('E', 'cb', 'sa', 2); P('E', 'cb', 'sb', 2)
P('G', 'cb', 'G03', 1); P('G', 'cb', 'G10', 1)

assert len(PLAN) == 120, len(PLAN)

GEN = {('A', 'dia'): orders_A_dia, ('A', 'gold'): orders_A_gold,
       ('Bh', 'dor'): orders_Bh_dor, ('Bh', 'reg'): orders_Bh_reg,
       ('Bm', 'dor'): orders_Bm_dor, ('Bm', 'reg'): orders_Bm_reg,
       ('C', 'silver'): orders_C_silver, ('C', 'new'): orders_C_new,
       ('D', 'silver'): orders_D_silver, ('D', 'reg'): orders_D_reg, ('D', 'up'): orders_D_up,
       ('E', 'down'): orders_E_down, ('E', 'sa'): orders_E_sa, ('E', 'sb'): orders_E_sb,
       ('F', 'dor'): orders_F}

arch_of = {}
for arch, ch, sub in PLAN:
    cid = new_cid()
    arch_of[cid] = (arch, sub)
    reg = date(2025, 1, 5) + timedelta(days=rng.randint(0, 150))
    if arch in ('F',):
        reg = date(2024, 11, 10) + timedelta(days=rng.randint(0, 90))
    if arch in ('C',):
        reg = date(2025, 9, 25) + timedelta(days=rng.randint(0, 15))
    if arch == 'G':
        ch = CHS[ch]
        ch_key = [k for k, v in CHS.items() if v == ch][0]
        spec = G_SPECS[sub]
        ch = CHS[spec[0]]
        reg = _d(spec[1])
        mk_cust(cid, ch, reg)
        for it in spec[2]:
            y, m, dd, amt = it[:4]
            st = it[4] if len(it) > 4 else '已完成'
            add(cid, y, m, dd, amt, status=st)
    else:
        mk_cust(cid, CHS[ch], reg)
        GEN[(arch, sub)](cid, CHS[ch])

for cid, c in customers.items():
    c['cat'] = CATS[int(cid[3:]) % len(CATS)]

# 兜底：每人至少一单（reg_date ≤ 首单）
have = {o['cid'] for o in orders}
for cid, c in customers.items():
    if cid not in have:
        rd = _d(c['reg_date'])
        add(cid, rd.year, rd.month, min(rd.day + 2, 28), 150)
orders.sort(key=lambda o: (o['date'], o['cid'], o['amt']))
for i, o in enumerate(orders, 1):
    o['oid'] = f'BB-{i:04d}'
# reg_date 不晚于首单
first_of = {}
for o in orders:
    c = o['cid']
    if c not in first_of or o['date'] < first_of[c]:
        first_of[c] = o['date']
for cid, c in customers.items():
    if c['reg_date'] > first_of[cid]:
        c['reg_date'] = first_of[cid]

# ============ 双期判定 ============
def in_base(cid, snap):
    return first_of[cid] <= snap.isoformat()

oc_of = {cid: [o for o in orders if o['cid'] == cid] for cid in customers}
base1 = {cid for cid in customers if in_base(cid, T1)}
base2 = {cid for cid in customers if in_base(cid, T2)}
common = base1 & base2
new2 = sorted(base2 - base1)

t1 = {cid: tier_of(oc_of[cid], T1) for cid in common}
t2 = {cid: tier_of(oc_of[cid], T2) for cid in common}
t2new = {cid: tier_of(oc_of[cid], T2) for cid in new2}
dist1 = Counter(t1[c][0] for c in common)
dist2 = Counter(t2[c][0] for c in common)
for cid, tt in t2new.items():
    dist2[tt[0]] += 1

matrix = {(a, b): [] for a in ORDER for b in ORDER}
for cid in common:
    matrix[(t1[cid][0], t2[cid][0])].append(cid)
mcnt = {k: len(v) for k, v in matrix.items()}
movers = [c for c in common if t1[c][0] != t2[c][0]]
stay = [c for c in common if t1[c][0] == t2[c][0]]
upg = [c for c in movers if RANK[t2[c][0]] < RANK[t1[c][0]]]
dng = [c for c in movers if RANK[t2[c][0]] > RANK[t1[c][0]]]

# ============ 权益发放与核销（2025-10，LM-014 R4输入） ============
t1_all = {cid: tier_of(oc_of[cid], T1)[0] for cid in base1}
oct_orders = {cid: [o for o in oc_of[cid] if _d(o['date']) >= date(2025, 10, 1)] for cid in customers}
bseq = [0]

def issue(cid, btype, name, issue_d, valid_to, need_amt, redeem_cond):
    bseq[0] += 1
    redeemed, rdate = False, ''
    cands = [o for o in oct_orders[cid] if o['status'] != '已退款' and o['amt'] >= need_amt]
    if redeem_cond == 'amt' and cands:
        redeemed, rdate = True, min(o['date'] for o in cands)
    benefits.append(dict(bid=f'WF-{bseq[0]:03d}', cid=cid, btype=btype, name=name,
                         issue=issue_d.isoformat(), valid_to=valid_to.isoformat(),
                         status='已核销' if redeemed else '未核销', rdate=rdate))

for cid in sorted(base1):
    issue(cid, '会员日券', '满299减40会员日券', date(2025, 10, 12), date(2025, 10, 31), 299, 'amt')
for cid in sorted(base1):
    if t1_all[cid] in ('新客', '普通'):
        issue(cid, '复购唤醒券', '满199减30复购唤醒券', date(2025, 10, 8), date(2025, 10, 31), 199, 'amt')
for cid in sorted(base1):
    if t1_all[cid] in HV:
        issue(cid, '高价值专属券', '满599减80高价值专属券', date(2025, 10, 5), date(2025, 10, 31), 599, 'amt')
for cid in sorted(base1):
    if t1_all[cid] == '白银':
        issue(cid, '品类复购券', '满99减15品类复购券', date(2025, 10, 12), date(2025, 10, 31), 99, 'amt')
for cid in sorted(base1):
    if int(cid[3:]) % 9 == 0:
        issue(cid, '生日礼遇券', '满299减50生日礼遇券', date(2025, 10, 1), date(2025, 10, 31), 299, 'amt')
for cid in new2:
    d1 = first_of[cid]
    issue(cid, '新客礼包券', '满99减20新客礼包券', _d(d1), _d(d1) + timedelta(days=30), 0, 'none')
# 新客礼包核销口径：10月≥2笔有效订单→已核销
for b in benefits:
    if b['btype'] == '新客礼包券':
        n = len([o for o in oct_orders[b['cid']] if o['status'] != '已退款'])
        if n >= 2:
            b['status'] = '已核销'
            b['rdate'] = sorted(o['date'] for o in oct_orders[b['cid']] if o['status'] != '已退款')[1]

ben_of = {}
for b in benefits:
    ben_of.setdefault(b['cid'], []).append(b)
def ben_stat(cid):
    bb = ben_of.get(cid, [])
    n = len(bb)
    r = sum(1 for b in bb if b['status'] == '已核销')
    return n, r

# ============ 预警 P1~P6 ============
p1 = sorted(c for c in common if t1[c][0] in HV and t2[c][0] in ('普通', '沉睡'))
p2 = sorted(c for c in common if t1[c][0] in HV and t2[c][0] in ('白银', '新客'))
p3 = sorted(c for c in common if t1[c][0] == '沉睡' and t2[c][0] in ('白银', '黄金', '钻石'))
new2_high = [c for c in new2 if t2new[c][0] in ('白银', '黄金', '钻石')]
p4_rate = round(len(new2_high) / len(new2) * 100, 1) if new2 else 0
p5 = sorted(c for c in common if t1[c][0] in HV and RANK[t2[c][0]] - RANK[t1[c][0]] >= 2)
dng_ch = Counter(customers[c]['reg_ch'] for c in dng)
p6_ch = dng_ch.most_common(1)[0][0]
p6_rate = round(dng_ch[p6_ch] / len(dng) * 100, 1) if dng else 0

# ============ 降级归因（LM-014，优先级R1→R2→R3→R4→综合） ============
ATTR = {}
for cid in dng:
    r1 = win_refunds(oc_of[cid], T2) > win_refunds(oc_of[cid], T1)
    n_dec = t2[cid][1] < t1[cid][1]
    g_drop = (t1[cid][2] - t2[cid][2]) / t1[cid][2] if t1[cid][2] else 0
    n_b, n_r = ben_stat(cid)
    r4 = (n_b >= 2) and (n_r * 2 <= n_b)   # 核销率≤50%
    if r1:
        ATTR[cid] = 'R1退货率升高'
    elif n_dec:
        ATTR[cid] = 'R2活跃度衰减'
    elif g_drop >= 0.40:
        ATTR[cid] = 'R3消费下降'
    elif r4:
        ATTR[cid] = 'R4权益未使用'
    else:
        ATTR[cid] = '综合因素'
attr_cnt = Counter(ATTR.values())

# ============ 渠道交叉 ============
ch_tier2 = {}
for cid in base2:
    ch = customers[cid]['reg_ch']
    tier = t2new[cid][0] if cid in t2new else t2[cid][0]
    ch_tier2.setdefault(ch, Counter())[tier] += 1
ch_tot = {ch: sum(d.values()) for ch, d in ch_tier2.items()}
ch_dng = {ch: sum(1 for c in dng if customers[c]['reg_ch'] == ch) for ch in ch_tier2}
ch_common = {ch: sum(1 for c in common if customers[c]['reg_ch'] == ch) for ch in ch_tier2}

summary = dict(
    N=len(customers), orders=len(orders),
    w1=[str(W1[0]), str(W1[1])], w2=[str(W2[0]), str(W2[1])],
    base1=len(base1), base2=len(base2), common=len(common), new2=len(new2),
    dist1={t: dist1.get(t, 0) for t in ORDER},
    dist2={t: dist2.get(t, 0) for t in ORDER},
    pct1={t: round(dist1.get(t, 0) / len(base1) * 100, 1) for t in ORDER},
    pct2={t: round(dist2.get(t, 0) / len(base2) * 100, 1) for t in ORDER},
    stay=len(stay), movers=len(movers), upg=len(upg), dng=len(dng),
    upg_list=sorted(upg), dng_list=sorted(dng),
    matrix={f'{a}->{b}': mcnt[(a, b)] for a in ORDER for b in ORDER},
    p1=p1, p2=p2, p3=p3, p4=dict(high=len(new2_high), total=len(new2), rate=p4_rate,
                                high_list=sorted(new2_high)),
    p5=p5, p6=dict(ch=p6_ch, n=dng_ch[p6_ch], total=len(dng), rate=p6_rate),
    attr=dict(ATTR), attr_cnt=dict(attr_cnt),
    new2_tiers={t: sum(1 for c in new2 if t2new[c][0] == t) for t in ORDER},
    ch_tier2={ch: dict(ch_tier2[ch]) for ch in ch_tier2}, ch_tot=ch_tot,
    ch_dng=ch_dng, ch_common=ch_common,
    benefits=dict(rows=len(benefits), redeemed=sum(1 for b in benefits if b['status'] == '已核销')),
)
print(json.dumps({k: v for k, v in summary.items() if k != 'attr'}, ensure_ascii=False, indent=1))
print('ATTR:', json.dumps(attr_cnt, ensure_ascii=False), json.dumps(ATTR, ensure_ascii=False))

# ============ 附件 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
sheet(ws, ['客户ID', '注册渠道', '注册日期', '会员ID', '联系方式(脱敏)', '常购品类'],
      [[cid, c['reg_ch'], c['reg_date'], c['member_id'], c['contact'], c['cat']]
       for cid, c in sorted(customers.items())],
      [10, 14, 12, 12, 22, 10],
      '棉朵BloomBaby · 客户层级迁移监控月报 · 附件01 客户主数据（基准快照2025-10-31，120名）',
      notes=['口径说明：①注册渠道=客户首次接触品牌的渠道（天猫旗舰店/京东自营/抖音小店/私域小程序/线下门店/跨境站点）；②联系方式已脱敏；③客户订单明细见附件02，权益发放核销见附件05。'])
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
sheet(ws, ['订单号', '客户ID', '下单日期', '下单渠道', '金额(元)', '商品件数', '订单状态'],
      [[o['oid'], o['cid'], o['date'], o['ch'], o['amt'], o['qty'], o['status']] for o in orders],
      [10, 10, 12, 12, 10, 10, 10],
      f'棉朵BloomBaby · 客户层级迁移监控月报 · 附件02 客户订单明细（2024-11-01~2025-10-31，共{len(orders)}笔）',
      notes=['口径说明：①金额为人民币(CNY)口径；②订单状态=已退款的订单不计入窗口订单数n90与窗口有效GMV，但计入首单日期判定（附件03 LM-003）；③下单渠道可与注册渠道不同；④覆盖全部120名客户全量历史。'])
wb.save(os.path.join(ATT, '附件02_客户订单明细.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级定义与口径'
rules = [
    ['LM-001', '数据范围', '全部120名注册客户；订单历史2024-11-01~2025-10-31；对比快照日T1=2025-09-30（上月末）、T2=2025-10-31（本月末）；监控运行日2025-11-03；金额CNY口径'],
    ['LM-002', '统计窗口', '各快照日前90个自然日（含快照日）=[快照日-89天, 快照日]；T1窗口=2025-07-03~09-30，T2窗口=2025-08-03~10-31；窗口边界含当日：2025-08-02订单在T2窗口外、2025-08-03在窗口内'],
    ['LM-003', '有效订单/有效GMV/首单', '窗口订单数n90与窗口有效GMV(gmv90)仅计订单状态≠已退款的订单；首单日期=客户首次下单日期（含退款单，因下单行为真实发生）'],
    ['LM-004', '层级判定优先级', '按LM-005→006→007→008→009→010顺序判定，命中即止；每客户每期仅归属一个层级'],
    ['LM-005', '钻石 Diamond', 'n90≥4 且 gmv90≥¥3,000'],
    ['LM-006', '黄金 Gold', 'n90≥3 且 gmv90≥¥1,200'],
    ['LM-007', '白银 Silver', 'gmv90≥¥400（n90≥1由gmv90>0隐含成立）'],
    ['LM-008', '新客 New', '首单日期∈统计窗口 且 未命中LM-005~007'],
    ['LM-009', '普通 Regular', 'n90≥1 且 未命中LM-005~008（即首单早于窗口的低值活跃客户）'],
    ['LM-010', '沉睡 Dormant', 'n90=0（窗口内无有效订单的历史客户）'],
    ['LM-011', '在册客户口径', '快照日在册客户=首单日期≤该快照日的客户；迁移矩阵仅对两期共同在册客户计算，T2新增客户单列报告'],
    ['LM-012', '迁移方向', '层级序=钻石>黄金>白银>新客>普通>沉睡；T2层级序高于T1=升级，低于T1=降级，相同=持平'],
    ['LM-013', '预警规则', 'P1红色-高价值流失：T1钻石/黄金且T2普通/沉睡，≥4人触发；P2黄色-高价值降级：T1钻石/黄金且T2白银/新客，≥4人触发；P3正向-沉睡回归：T1沉睡且T2白银以上，≥2人为正向信号；P4新客质量：T2新增客户中白银+占比≥40%为优；P5数据复核-高价值跨级降级：T1钻石/黄金且层级序下降≥2级，≥3人需复核；P6渠道集中度：单渠道降级人数占全量降级比例≥30%触发渠道专项预警'],
    ['LM-014', '降级归因分类', '对每名降级客户按优先级命中即止：R1退货率升高=T2窗口退款单数>T1窗口退款单数；R2活跃度衰减=T2窗口n90<T1窗口n90（含窗口滑动结构性减少）；R3消费下降=n90未减少且gmv90降幅≥40%；R4权益未使用=前三条均不命中且10月发放权益≥2项且核销率≤50%；均不命中记"综合因素"'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 22, 118],
      '棉朵BloomBaby · 客户层级定义与迁移监控口径（LM-001~014，2025-10-01版）',
      notes=['说明：①层级按"窗口消费金额价值"分层（有效GMV口径），与CLV利润口径不同维度；②占比分母各期分别为当期在册客户数；③归因分类仅适用于降级客户，R1→R4按优先级命中即止。'])
wb.save(os.path.join(ATT, '附件03_客户层级定义与迁移监控口径.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级快照'
sheet(ws, ['层级', '客户数(2025-09-30)', '占比(%)'],
      [[t, dist1.get(t, 0), summary['pct1'][t]] for t in ORDER] +
      [['合计', len(base1), 100.0]],
      [12, 20, 10],
      '棉朵BloomBaby · 客户层级迁移监控月报 · 附件04 2025-09-30客户层级分布快照（CRM系统导出）',
      notes=['口径说明：①本快照由CRM系统按附件03同一套规则在2025-09-30基准日生成；②占比分母=当期在册客户数（首单≤2025-09-30）；③与2025-10-31自算结果对比可验证口径一致性。'])
wb.save(os.path.join(ATT, '附件04_2025-09-30客户层级快照.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '权益发放核销'
sheet(ws, ['权益ID', '客户ID', '权益类型', '权益名称', '发放日期', '有效期至', '核销状态', '核销日期'],
      [[b['bid'], b['cid'], b['btype'], b['name'], b['issue'], b['valid_to'], b['status'], b['rdate']]
       for b in benefits],
      [10, 10, 14, 22, 12, 12, 10, 12],
      f'棉朵BloomBaby · 客户层级迁移监控月报 · 附件05 会员权益发放与核销记录（2025-10，共{len(benefits)}条）',
      notes=['口径说明：①发放对象按T1(2025-09-30)层级圈选：会员日券=全部在册客户，高价值专属券=钻石/黄金，品类复购券=白银，复购唤醒券=新客/普通，新客礼包券=10月新增客户，生日礼遇券=10月生日客户；②核销状态=有效期内订单满足权益门槛（满减券按订单金额≥门槛、新客礼包券按10月≥2笔有效订单）记已核销；③R4权益未使用归因=降级客户中10月发放权益≥2项且核销率≤50%（LM-014）。'])
wb.save(os.path.join(ATT, '附件05_会员权益发放与核销记录.xlsx'))

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级分布对比'
sheet(ws, ['层级', '2025-09-30客户数', '2025-09-30占比(%)', '2025-10-31客户数', '2025-10-31占比(%)', '客户数环比'],
      [[t, dist1.get(t, 0), summary['pct1'][t], dist2.get(t, 0), summary['pct2'][t],
        dist2.get(t, 0) - dist1.get(t, 0)] for t in ORDER] +
      [['合计', len(base1), 100.0, len(base2), 100.0, len(base2) - len(base1)]],
      [10, 18, 15, 18, 15, 12],
      '棉朵BloomBaby · 客户层级分布对比（T1=2025-09-30 / T2=2025-10-31）',
      notes=['口径说明：①两期占比分母不同：T1在册{0}人、T2在册{1}人（{2}名新客首单在10月）；②环比=10-31客户数-09-30客户数，含窗口迁移与新增进入的净效果；③层级规则见附件03 LM-005~010。'.format(len(base1), len(base2), len(new2))])

ws2 = wb.create_sheet('迁移矩阵')
sheet(ws2, ['T1\\T2'] + ORDER + ['合计'],
      [[a] + [mcnt[(a, b)] for b in ORDER] + [sum(mcnt[(a, b)] for b in ORDER)] for a in ORDER] +
      [['合计'] + [sum(mcnt[(a, b)] for a in ORDER) for b in ORDER] + [len(common)]],
      [10, 8, 8, 8, 8, 8, 8, 8],
      f'棉朵BloomBaby · 客户层级迁移矩阵（共同在册{len(common)}人，行=T1层级 列=T2层级）',
      notes=['口径说明：①矩阵仅含两期共同在册客户，行列合计与共同在册数勾稽；②对角线=层级持平人数；③T2新增{0}名客户不在矩阵内，见分布对比页。'.format(len(new2))])

ws3 = wb.create_sheet('迁移客户明细')
det = []
for cid in sorted(movers, key=lambda c: (RANK[t1[c][0]], RANK[t2[c][0]], c)):
    direction = '升级' if RANK[t2[cid][0]] < RANK[t1[cid][0]] else '降级'
    nb, nr = ben_stat(cid)
    det.append([cid, customers[cid]['reg_ch'], t1[cid][0], t2[cid][0], direction,
                f"{t1[cid][1]}/{t1[cid][2]:.0f}", f"{t2[cid][1]}/{t2[cid][2]:.0f}",
                f"{win_refunds(oc_of[cid], T1)}→{win_refunds(oc_of[cid], T2)}",
                f"{nr}/{nb}",
                ATTR.get(cid, '—')])
sheet(ws3, ['客户ID', '注册渠道', 'T1层级', 'T2层级', '迁移方向', 'T1窗口n90/gmv90(元)', 'T2窗口n90/gmv90(元)',
            '窗口退款单(T1→T2)', '10月权益核销/发放', '归因分类'],
      det, [10, 14, 9, 9, 9, 18, 18, 15, 16, 14],
      f'棉朵BloomBaby · 层级迁移客户明细（{len(movers)}人：升级{len(upg)}/降级{len(dng)}，T1=2025-09-30→T2=2025-10-31）',
      notes=['口径说明：①仅列层级发生变化的共同在册客户；②归因分类按LM-014优先级判定（仅降级客户适用，升级客户记"—"）；③权益核销/发放=附件05中10月发放权益的核销数/发放数。'])

ws4 = wb.create_sheet('渠道层级分布')
chrows = []
for ch in sorted(ch_tier2, key=lambda c: -ch_tot[c]):
    d = ch_tier2[ch]
    hv = d.get('钻石', 0) + d.get('黄金', 0)
    chrows.append([ch, ch_tot[ch], d.get('钻石', 0), d.get('黄金', 0), d.get('白银', 0),
                   d.get('新客', 0), d.get('普通', 0), d.get('沉睡', 0),
                   round(hv / ch_tot[ch] * 100, 1), ch_dng.get(ch, 0),
                   round(ch_dng.get(ch, 0) / len(dng) * 100, 1)])
chrows.append(['合计', len(base2), dist2['钻石'], dist2['黄金'], dist2['白银'], dist2['新客'],
               dist2['普通'], dist2['沉睡'], round((dist2['钻石'] + dist2['黄金']) / len(base2) * 100, 1),
               len(dng), 100.0])
sheet(ws4, ['注册渠道', '在册客户数', '钻石', '黄金', '白银', '新客', '普通', '沉睡',
            '高价值占比(%)', '降级人数', '降级集中度(%)'],
      chrows, [16, 10, 8, 8, 8, 8, 8, 8, 14, 10, 14],
      f'棉朵BloomBaby · 注册渠道×客户层级分布（T2=2025-10-31在册{len(base2)}人）',
      notes=['口径说明：①按注册渠道统计T2层级；②高价值占比=(钻石+黄金)÷该渠道在册客户数；③降级集中度=该渠道降级人数÷全量降级{0}人（共同在册口径）；④{1}降级集中度{2:.1f}%≥30%触发P6渠道专项预警。'.format(len(dng), p6_ch, p6_rate)])

ws5 = wb.create_sheet('预警判定与建议')
def jn(lst, k=8):
    return ', '.join(lst[:k]) + ('等' if len(lst) > k else '') if lst else '—'
p4_state = '优质' if p4_rate >= 40 else ('正常' if p4_rate >= 30 else '预警')
arows = [
    ['P1', '高价值流失（钻石/黄金→普通/沉睡）', '≥4人触发红色预警(LM-013)',
     f"{len(p1)}人：{', '.join(p1)}", '红色预警' if len(p1) >= 4 else '黄色关注',
     ', '.join(p1), '优先触达高价值流失客户，48h内专属客服回访+召回权益；逐人复核是否真实流失'],
    ['P2', '高价值降级（钻石/黄金→白银/新客）', '≥4人触发黄色关注(LM-013)',
     f"{len(p2)}人：{jn(p2)}", '黄色关注' if len(p2) >= 4 else '正常',
     jn(p2), '多为窗口滑动的结构性降级，跟踪下期是否继续降级；结合归因分类定向干预'],
    ['P3', '沉睡客户回归（沉睡→白银以上）', '≥2人为正向信号(LM-013)',
     f"{len(p3)}人：{', '.join(p3)}", '正向信号' if len(p3) >= 2 else '关注（无回归）',
     ', '.join(p3), '回归客户纳入二次复购培育，评估唤醒动作归因'],
    ['P4', 'T2新增客户质量（白银+占比）', '≥40%为优(LM-013)',
     f"{len(new2_high)}/{len(new2)}={p4_rate}%", p4_state,
     jn(sorted(new2_high)), '10月新增客户中白银+占比达标；新客层级客户需在首单后30天内完成第二单转化'],
    ['P5', '高价值跨级降级（钻石/黄金降≥2级）', '≥3人需复核数据质量(LM-013)',
     f"{len(p5)}人：{jn(p5)}", '黄色关注' if len(p5) >= 3 else '正常',
     jn(p5), '跨级降级客户复核是否存在订单同步延迟或真实流失；CRM导出日志留痕'],
    ['P6', '渠道降级集中度', '单渠道降级占比≥30%触发渠道专项预警(LM-013)',
     f"{p6_ch} {dng_ch[p6_ch]}/{len(dng)}={p6_rate}%",
     '渠道专项预警' if p6_rate >= 30 else '正常',
     p6_ch, '降级集中于抖音小店渠道，排查直播间流量质量与价格竞争；天猫次之需同步关注'],
]
sheet(ws5, ['预警编号', '监控指标', '阈值规则', '实际值', '判定', '涉及客户', '建议动作'],
      arows, [8, 34, 30, 40, 12, 44, 50],
      '棉朵BloomBaby · 层级迁移预警判定与建议（规则见附件03 LM-013）',
      notes=['说明：①判定=红色预警/黄色关注/正向信号/优质/正常/渠道专项预警；②归因分类汇总：' +
             '，'.join(f'{k}{v}人' for k, v in sorted(attr_cnt.items())) + '。'])
wb.save(os.path.join(DEL, '2025年10月客户层级迁移监控月报.xlsx'))

summary.update(dict(
    t1_detail={c: list(t1[c]) for c in common},
    t2_detail={c: list(t2[c]) for c in common},
    new2_detail={c: list(t2new[c]) for c in new2},
))
json.dump(summary, open(os.path.join(TMPD, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)):
    print(' att:', f)
for f in sorted(os.listdir(DEL)):
    print(' del:', f)
