#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509586652970 销售订单与回款工作流 > 跟踪客户应收款项（P1，meta_hit=true）
场景：棉朵BloomBaby 财务共享中心 2026 年 3 月月度应收账款跟踪（基准日 2026-03-31，
  台账覆盖 2025-11-15~2026-03-31 开票；B端批发/KA经销/门店进货/跨境分销/预付直销
  五类共 11 家客户；CNY 主口径 + USD/JPY/EUR 折算；规则 AR-01~08）。
  与参考题（双11大促启动日 B2B 应收跟踪，USD 口径）差异：本题为月度月结常规跟踪、
  CNY 主口径、四类经营客户+预付客户、催收评分含历史信用维度、8 条规则。
输入：附件01客户主数据与账期档案、附件02应收账款台账、附件03回款流水、
  附件04应收账款账龄与催收规则AR-01~08、附件05汇率与期间口径。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本按规则实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date, timedelta
from collections import defaultdict, Counter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE_DIR = os.path.join(ROOT, "answers", "7709037509586652970")
ATT = os.path.join(BASE_DIR, "attachments"); DEL = os.path.join(BASE_DIR, "deliverables"); TMP = os.path.join(BASE_DIR, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

BASE_DATE = date(2026, 3, 31)                 # 月结基准日
ISSUE_LO = date(2025, 11, 15)                # 台账最早开票日
DSO_LO = date(2025, 12, 31)                  # 近90天赊销窗口起点（2025-12-31~2026-03-31=90天）
RATES = {'CNY': 1.0, 'USD': 7.20, 'JPY': 0.048, 'EUR': 7.85}   # 折CNY汇率（附件05，2026-03-31中间价）
BUCKETS = ['未到期', '1-30天', '31-60天', '61-90天', '90天以上']
OVERDUE_BUCKETS = BUCKETS[1:]

# ============ 附件01 客户主数据与账期档案（11家，五类） ============
CUSTOMERS = [
    # ---- B端批发（3家） ----
    dict(id='C01', name='华婴联批', ctype='B端批发', level='A', terms=30, cur='CNY', n=8,
         lo=40000, hi=180000, over=1, pr=95, note='华东纸尿裤/奶粉批发大客户'),
    dict(id='C02', name='蜀香优选', ctype='B端批发', level='A', terms=30, cur='CNY', n=7,
         lo=50000, hi=200000, over=0, pr=98, note='西南连锁商超采购客户'),
    dict(id='C03', name='北仓优选', ctype='B端批发', level='B', terms=45, cur='CNY', n=6,
         lo=30000, hi=120000, over=3, pr=82, note='华北社区团购批发客户'),
    # ---- KA经销（3家） ----
    dict(id='C04', name='沪宁商贸', ctype='KA经销', level='A', terms=60, cur='CNY', n=7,
         lo=60000, hi=250000, over=1, pr=93, note='华东KA经销客户'),
    dict(id='C05', name='中原优品', ctype='KA经销', level='B', terms=45, cur='CNY', n=6,
         lo=40000, hi=160000, over=2, pr=88, note='华中KA经销客户'),
    dict(id='C06', name='巴蜀优选', ctype='KA经销', level='C', terms=30, cur='CNY', n=5,
         lo=30000, hi=100000, over=5, pr=71, note='西南KA经销客户，2026-02起信用冻结'),
    # ---- 门店进货（2家，内部结算） ----
    dict(id='C07', name='棉朵上海店', ctype='门店进货', level='A', terms=15, cur='CNY', n=4,
         lo=8000, hi=30000, over=0, pr=100, note='上海静安旗舰店月度进货结算'),
    dict(id='C08', name='棉朵成都店', ctype='门店进货', level='B', terms=15, cur='CNY', n=4,
         lo=6000, hi=25000, over=1, pr=90, note='成都春熙体验店月度进货结算'),
    # ---- 跨境分销（2家） ----
    dict(id='C09', name='MekongBaby', ctype='跨境分销', level='B', terms=45, cur='FX', n=6,
         lo=15000, hi=60000, over=2, pr=85, note='东南亚跨境分销，USD/JPY结算'),
    dict(id='C10', name='EuroMom', ctype='跨境分销', level='A', terms=60, cur='EUR', n=5,
         lo=12000, hi=80000, over=0, pr=97, note='欧洲跨境分销，EUR结算'),
    # ---- 预付直销（1家，不纳入赊销） ----
    dict(id='C11', name='现款直销', ctype='预付直销', level='A', terms=0, cur='CNY', n=3,
         lo=20000, hi=80000, over=0, pr=100, note='全款预付客户，不纳入赊销与账龄跟踪'),
]
CMAP = {c['id']: c for c in CUSTOMERS}

# ============ 生成发票与回款（种子固定，可复算） ============
rng = random.Random(777)   # 固定种子：附件/交付物/stats.json 全部由本脚本可复算
INV = []          # 发票 dict
PAY = []          # 回款流水 dict
inv_seq = defaultdict(int)
pay_seq = defaultdict(int)

def to_cny(amount, cur):
    return round(amount * RATES[cur], 2)

def rand_issue():
    span = (BASE_DATE - ISSUE_LO).days
    return ISSUE_LO + timedelta(days=rng.randrange(span + 1))

def pick_amount(cust):
    if cust['cur'] == 'CNY':
        return 'CNY', round(rng.uniform(cust['lo'], cust['hi']), 2)
    if cust['cur'] == 'EUR':
        return 'EUR', round(rng.uniform(cust['lo'], cust['hi']), 2)
    # FX：东南亚客户 USD 70% / JPY 30%
    if rng.random() < 0.7:
        return 'USD', round(rng.uniform(15000, 60000), 2)
    return 'JPY', round(rng.uniform(2000000, 8000000), 0)

def pay_dates(issue, due, cust):
    """回款日期区间：开票后3天 ~ min(到期日+宽限, 基准日)。"""
    earliest = issue + timedelta(days=rng.randint(3, 10))
    latest = min(due + timedelta(days=rng.choice([0, 0, 5, 10, 15])), BASE_DATE)
    if cust['ctype'] == '预付直销':
        earliest = latest = issue + timedelta(days=1)
    if earliest > latest:
        latest = BASE_DATE
        earliest = min(issue + timedelta(days=1), latest)
    span = max(0, (latest - earliest).days)
    return earliest + timedelta(days=rng.randint(0, span))

def add_payment(inv, d, amt):
    inv['payments'].append((d, round(amt, 2)))

def plan_invoice(cust, issue, cur, amt):
    """生成一张发票及其回款计划，返回 invoice dict。"""
    due = issue + timedelta(days=cust['terms'])
    inv = dict(id='', cust=cust['id'], cname=cust['name'], ctype=cust['ctype'],
               issue=issue, due=due, cur=cur, amt=amt, payments=[],
               dispute='', promise='', note='')
    if cust['ctype'] == '预付直销':
        add_payment(inv, pay_dates(issue, due, cust), amt)
        return inv
    r = rng.random()
    if r < 0.50:                                   # 全额结清（70%单笔/30%两笔）
        if rng.random() < 0.7:
            add_payment(inv, pay_dates(issue, due, cust), amt)
        else:
            p1 = round(amt * rng.uniform(0.4, 0.6), 2)
            add_payment(inv, pay_dates(issue, due, cust), p1)
            add_payment(inv, pay_dates(issue, due, cust), amt - p1)
    elif r < 0.62:                                 # 部分回款 30%~70%
        ratio = round(rng.uniform(0.3, 0.7), 2)
        add_payment(inv, pay_dates(issue, due, cust), amt * ratio)
    # else：无回款
    return inv

# 逐客户生成发票
for cust in CUSTOMERS:
    for _ in range(cust['n']):
        issue = rand_issue()
        cur, amt = pick_amount(cust)
        inv = plan_invoice(cust, issue, cur, amt)
        inv_seq[issue.year] += 1
        inv['id'] = f"INV-{issue.year}-{inv_seq[issue.year]:04d}"
        INV.append(inv)
INV.sort(key=lambda x: (x['issue'], x['id']))

# ============ 边界案例注入（确定性覆盖） ============
def find_open(cust_id, prefer_oldest=True):
    cands = [i for i in INV if i['cust'] == cust_id and i['open'] > 0.005]
    if not cands:
        return None
    return min(cands, key=lambda x: x['due']) if prefer_oldest else cands[0]

# 先计算 open 供挑选（暂以 amt-payments 估算）
for inv in INV:
    inv['paid'] = round(sum(a for _, a in inv['payments']), 2)
    inv['open'] = round(inv['amt'] - inv['paid'], 2)

# 1) 争议冻结：EuroMom 一张逾期发票挂质量异议（跨境+EUR折算演示）
t = find_open('C10')
if t:
    t['dispute'] = '质量异议'
    t['note'] = '客户对货物批次提出质量异议，暂停付款待检验判定'

# 2) 部分回款+承诺回款：中原优品一张发票约定 2026-04-08 补齐
for inv in INV:
    if inv['cust'] == 'C05' and inv['open'] > 0.005 and not inv['payments']:
        ratio = 0.55
        pay_d = max(inv['issue'] + timedelta(days=5),
                    min(inv['due'], BASE_DATE) - timedelta(days=6))
        pay_d = min(pay_d, BASE_DATE)
        inv['payments'] = [(pay_d, round(inv['amt'] * ratio, 2))]
        inv['paid'] = round(sum(a for _, a in inv['payments']), 2)
        inv['open'] = round(inv['amt'] - inv['paid'], 2)
        inv['promise'] = '2026-04-08'
        inv['note'] = '客户承诺2026-04-08前补齐剩余货款'
        break

# 3) >90天逾期保证：若无，给巴蜀优选补一张 2025-11-18 开票 Net30 发票（到期2025-12-18，逾期103天）
def bucket_of(inv):
    if inv['open'] <= 0.005:
        return '已结清'
    if inv.get('dispute'):
        return '争议冻结'
    od = (BASE_DATE - inv['due']).days
    if od <= 0: return '未到期'
    if od <= 30: return '1-30天'
    if od <= 60: return '31-60天'
    if od <= 90: return '61-90天'
    return '90天以上'

for inv in INV:
    inv['bucket'] = bucket_of(inv)

if not any(i['bucket'] == '90天以上' for i in INV):
    cust = CMAP['C06']
    issue = date(2025, 11, 18)
    inv_seq[issue.year] += 1
    inv = plan_invoice(cust, issue, 'CNY', round(rng.uniform(50000, 90000), 2))
    inv['payments'] = []                       # 强制无回款
    inv['id'] = f"INV-{issue.year}-{inv_seq[issue.year]:04d}"
    inv['note'] = '账期内未回款，纳入高龄逾期跟踪'
    INV.append(inv)
    INV.sort(key=lambda x: (x['issue'], x['id']))
    for i in INV:
        i['paid'] = round(sum(a for _, a in i['payments']), 2)
        i['open'] = round(i['amt'] - i['paid'], 2)
        i['bucket'] = bucket_of(i)

# ============ 回款流水落表（PAY 由发票 payments 展开） ============
CHANNELS = ['银行转账', '银行转账', '承兑汇票', '跨境电汇', '微信支付', '支付宝']
for inv in INV:
    for d, amt in inv['payments']:
        pay_seq[d.year] += 1
        ch = '预付全款' if inv['ctype'] == '预付直销' else CHANNELS[rng.randrange(len(CHANNELS))]
        if inv['cur'] in ('USD', 'JPY', 'EUR') and ch != '预付全款':
            ch = '跨境电汇'
        PAY.append(dict(id=f"PAY-{d.year}-{pay_seq[d.year]:04d}", inv=inv['id'],
                        cust=inv['cust'], d=d, cur=inv['cur'], amt=amt, ch=ch))
PAY.sort(key=lambda x: (x['d'], x['id']))

# ============ 派生指标（AR-01~08 规则引擎） ============
def overdue_days(inv):
    return (BASE_DATE - inv['due']).days

OPEN = [i for i in INV if i['open'] > 0.005]
TOTAL_OPEN_CNY = round(sum(to_cny(i['open'], i['cur']) for i in OPEN), 2)
OVERDUE_CNY = round(sum(to_cny(i['open'], i['cur']) for i in OPEN
                        if i['bucket'] in OVERDUE_BUCKETS), 2)
DISPUTE_CNY = round(sum(to_cny(i['open'], i['cur']) for i in OPEN
                        if i['bucket'] == '争议冻结'), 2)

# 分桶汇总（金额CNY + 张数）
BUCKET_SUM = {b: [0.0, 0] for b in BUCKETS + ['争议冻结', '已结清']}
for i in INV:
    cny = to_cny(i['open'], i['cur']) if i['open'] > 0.005 else 0.0
    BUCKET_SUM[i['bucket']][0] += cny
    BUCKET_SUM[i['bucket']][1] += 1 if i['open'] > 0.005 or i['bucket'] == '已结清' else 0
BUCKET_SUM = {k: [round(v[0], 2), v[1]] for k, v in BUCKET_SUM.items()}

# DSO（AR-05）：近90天赊销=非预付客户 2025-12-31~2026-03-31 开票金额CNY（不论是否回款）
DSO_SALES = round(sum(to_cny(i['amt'], i['cur']) for i in INV
                      if CMAP[i['cust']]['ctype'] != '预付直销'
                      and DSO_LO <= i['issue'] <= BASE_DATE), 2)
DSO = round(TOTAL_OPEN_CNY / (DSO_SALES / 90), 1)
OVERDUE_RATE = round(OVERDUE_CNY / TOTAL_OPEN_CNY * 100, 1)

# 客户级账龄汇总
def cust_agg(cid):
    rows = [i for i in OPEN if i['cust'] == cid]
    agg = dict(bucket=defaultdict(float), cnt=defaultdict(int),
               odays=[], odays_cnt=0, odays_max=0)
    for i in rows:
        cny = to_cny(i['open'], i['cur'])
        agg['bucket'][i['bucket']] += cny
        if i['bucket'] in OVERDUE_BUCKETS:
            agg['cnt'][i['bucket']] += 1
            agg['odays'].append(overdue_days(i))
            agg['odays_max'] = max(agg['odays_max'], overdue_days(i))
    agg['total'] = round(sum(agg['bucket'].values()), 2)
    agg['overdue'] = round(sum(agg['bucket'][b] for b in OVERDUE_BUCKETS), 2)
    agg['odays_cnt'] = sum(agg['cnt'].values())
    return agg

CUST_AGG = {c['id']: cust_agg(c['id']) for c in CUSTOMERS}

# 催收评分（AR-07）：天数分+金额档分+等级分+历史信用分
def credit_score(c):
    if c['pr'] >= 95 and c['over'] <= 1: return 20
    if c['pr'] >= 85: return 15
    if c['pr'] >= 75: return 10
    return 5

def amt_score(cny):
    if cny < 50000: return 5
    if cny < 200000: return 15
    if cny < 1000000: return 25
    return 35

def level_score(lv):
    return {'A': 15, 'B': 10, 'C': 5}[lv]

SCORES = {}
for c in CUSTOMERS:
    a = CUST_AGG[c['id']]
    if a['overdue'] <= 0:
        continue
    ds = round(min(a['odays_max'] / 90, 1) * 30, 1)
    am = amt_score(a['overdue'])
    ls = level_score(c['level'])
    cs = credit_score(c)
    total = round(ds + am + ls + cs, 1)
    grade = '高' if total >= 60 else ('中' if total >= 40 else '低')
    SCORES[c['id']] = dict(days=ds, amt=am, lvl=ls, cred=cs, total=total,
                           grade=grade, odays_max=a['odays_max'], overdue=a['overdue'])
GRADE_CNT = Counter(s['grade'] for s in SCORES.values())

# ============ 打印汇总（供 spec/golden 引用） ============
print('=== 发票/回款 ===', len(INV), '张发票,', len(PAY), '笔回款')
print('状态:', Counter(i['bucket'] for i in INV))
print('未结清发票:', len(OPEN), '张; 期末应收未清CNY', TOTAL_OPEN_CNY)
print('分桶CNY:', {k: v for k, v in BUCKET_SUM.items()})
print('逾期CNY', OVERDUE_CNY, '占比', OVERDUE_RATE, '%; 争议CNY', DISPUTE_CNY)
print('DSO赊销', DSO_SALES, 'DSO', DSO, '天')
print('=== 客户账龄 ===')
for c in CUSTOMERS:
    a = CUST_AGG[c['id']]
    sc = SCORES.get(c['id'])
    print(f"  {c['id']} {c['name']:<8} {c['ctype']:<6} 未清{a['total']:>12,.2f} "
          f"逾期{a['overdue']:>11,.2f} 笔{a['odays_cnt']} 最老{a['odays_max']:>3}d "
          f"评分{sc['total'] if sc else '-':>5} {sc['grade'] if sc else '-'}")
print('分级:', dict(GRADE_CNT))

# ============ 写附件 ============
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
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

def d(s):
    return s.isoformat() if isinstance(s, date) else s

# ---- 附件01 客户主数据与账期档案 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
data = [[c['id'], c['name'], c['ctype'], c['level'], f"Net{c['terms']}" if c['terms'] else '预付现结',
         c['cur'] if c['cur'] != 'FX' else 'USD/JPY', c['over'], f"{c['pr']}%", c['note'],
         '信用冻结' if c['id'] == 'C06' else ('预付客户' if c['ctype'] == '预付直销' else '正常')]
        for c in CUSTOMERS]
sheet(ws, ['客户ID', '客户名称', '客户类型', '客户等级', '账期条款', '结算币种',
           '近12月逾期次数', '承诺履约率', '客户备注', '信用状态'], data,
      [9, 14, 11, 9, 12, 11, 12, 12, 44, 10],
      f'棉朵BloomBaby · 销售订单与回款工作流 · 附件01 客户主数据与账期档案（月结基准日{BASE_DATE.isoformat()}，共{len(CUSTOMERS)}家）',
      notes=['口径说明：①客户类型=棉朵BloomBaby B端客户分类：B端批发/KA经销/门店进货（内部门店月度进货结算）/跨境分销/预付直销；②客户等级=A/B/C三级，等级分用于AR-07催收评分；③账期条款=开票日至到期日天数，预付直销为现结不纳入赊销；④结算币种=客户惯用开票币种，跨境客户C09按票据分USD/JPY；⑤近12月逾期次数与承诺履约率为历史信用数据，供AR-07信用分计算；⑥信用状态：C06巴蜀优选2026-02起因连续逾期信用冻结，冻结期间新单转预付，其存量应收仍纳入账龄跟踪；⑦预付直销客户C11全款预付，不产生赊销应收。'])
wb.save(os.path.join(ATT, '附件01_客户主数据与账期档案.xlsx'))

# ---- 附件02 应收账款台账 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '应收账款台账'
data = [[i['id'], i['cust'], i['cname'], i['ctype'], d(i['issue']), i['cur'], i['amt'],
         i['paid'], i['open'], to_cny(i['open'], i['cur']) if i['open'] > 0.005 else 0,
         d(i['due']), overdue_days(i) if (i['open'] > 0.005 and not i['dispute']
                                        and overdue_days(i) > 0) else '',
         i['bucket'], i['dispute'] or '—', i['promise'] or '—', i['note'] or '—']
        for i in INV]
sheet(ws, ['发票号', '客户ID', '客户名称', '客户类型', '开票日期', '币种', '发票金额(原币)',
           '已回款(原币)', '未结清(原币)', '未结清(CNY)', '到期日', '逾期天数',
           '账龄状态', '争议标记', '承诺回款日期', '备注'], data,
      [14, 8, 12, 10, 11, 7, 13, 13, 13, 13, 11, 9, 10, 9, 13, 40],
      f'棉朵BloomBaby · 销售订单与回款工作流 · 附件02 应收账款台账（开票区间{ISSUE_LO.isoformat()}~{BASE_DATE.isoformat()}，共{len(INV)}张）',
      notes=['口径说明：①本表为应收账款台账全量发票（含已结清/部分回款/未回款/争议冻结）；②未结清=发票金额-已回款（原币）；③未结清(CNY)=按附件05汇率折算；④到期日=开票日期+客户账期天数；⑤逾期天数=基准日-到期日（正数为已逾期）；⑥账龄状态按AR-01/AR-03预分类：未到期/1-30天/31-60天/61-90天/90天以上/争议冻结/已结清；⑦已回款与附件03回款流水一一勾稽，合计须一致；⑧承诺回款日期为客户书面承诺补款日。'])
wb.save(os.path.join(ATT, '附件02_应收账款台账.xlsx'))

# ---- 附件03 回款流水 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '回款流水'
data = [[p['id'], p['inv'], p['cust'], CMAP[p['cust']]['name'], d(p['d']), p['cur'],
         p['amt'], to_cny(p['amt'], p['cur']), p['ch']] for p in PAY]
sheet(ws, ['流水号', '发票号', '客户ID', '客户名称', '到账日期', '币种', '回款金额(原币)',
           '回款金额(CNY)', '回款渠道'], data,
      [14, 14, 8, 12, 11, 7, 13, 13, 11],
      f'棉朵BloomBaby · 销售订单与回款工作流 · 附件03 回款流水（截至{BASE_DATE.isoformat()}，共{len(PAY)}笔）',
      notes=['口径说明：①本表为截至基准日全部客户回款流水，与附件02台账已回款列一一勾稽；②回款金额(CNY)=原币金额×附件05汇率；③预付直销客户回款渠道为预付全款；④跨境客户回款以跨境电汇为主；⑤同一发票可对应多笔回款（分批到账）。'])
wb.save(os.path.join(ATT, '附件03_回款流水.xlsx'))

# ---- 附件04 应收账款账龄与催收规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '账龄与催收规则'
rules = [
    ['AR-01', '账龄分桶', f'按发票到期日距基准日{BASE_DATE.isoformat()}的天数分桶：未到期（到期日≥基准日）/1-30天/31-60天/61-90天/90天以上；逾期天数=基准日-到期日，正数为已逾期；部分回款发票按未结清余额计入对应桶'],
    ['AR-02', '币种折算', '金额统一折算为人民币（CNY）：USD×7.20、JPY×0.048、EUR×7.85（汇率见附件05，2026-03-31中间价）；原币与CNY双列展示，汇总指标一律用CNY口径'],
    ['AR-03', '争议冻结单列', '标记争议的发票单列"争议冻结"，不计入五个账龄桶、不计入逾期应收占比分子、不计入催收评分金额；争议解决后按剩余账龄重新归类'],
    ['AR-04', '未结清口径', '应收余额=发票金额-已回款（原币）；已结清发票不计入应收跟踪；部分回款按未结清余额计桶并跟踪承诺回款日期'],
    ['AR-05', 'DSO计算', f'DSO=期末应收未清余额(CNY)÷(近90天赊销额(CNY)÷90)；近90天=2025-12-31~2026-03-31；赊销额=非预付客户该窗口内开票金额（不论是否已回款，按开票日折CNY）；预付直销客户不计入赊销额'],
    ['AR-06', '逾期率指标', '逾期应收占比=逾期各桶（1-30/31-60/61-90/90天以上）未清余额合计(CNY)÷期末应收未清余额(CNY)；分子不含未到期与争议冻结'],
    ['AR-07', '催收优先级评分', '对有逾期未清余额的客户评分（满分100）：①账龄天数分=min(最老逾期天数÷90,1)×30；②金额档分按逾期未清余额CNY：<5万→5、5万~20万→15、20万~100万→25、≥100万→35；③客户等级分：A→15、B→10、C→5；④历史信用分：履约率≥95%且近12月逾期≤1次→20、履约率≥85%→15、≥75%→10、其余→5；争议冻结金额不计入评分'],
    ['AR-08', '分级与跟进', '评分≥60为高优先级（电话+书面催告，7日跟进）；40~59为中优先级（书面催告，14日跟进）；<40为低优先级（常规对账，30日跟进）；无逾期未清余额的客户不评级，正常账期管理；承诺回款客户在承诺到期日复核，逾期未补按升级处理'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 16, 110],
      f'棉朵BloomBaby · 销售订单与回款工作流 · 附件04 应收账款账龄与催收规则（AR-01~08，基准日{BASE_DATE.isoformat()}版）',
      notes=['口径说明：①本表为应收账款账龄分桶、指标计算与催收跟踪的唯一判定依据；②判定顺序=AR-01分桶→AR-02折算→AR-03争议单列→AR-04未结清口径→AR-05 DSO→AR-06逾期率→AR-07评分→AR-08分级动作；③金额一律以CNY为汇总口径；④边界天数（30/60/90天、金额档5万/20万/100万、评分60/40）不得改动。'])
ws2 = wb.create_sheet('评分权重明细')
score_rows = [
    ['账龄天数分', 'min(最老逾期天数/90,1)×30', '30', '最老逾期天数取该客户逾期发票的最大逾期天数（不含争议冻结）'],
    ['金额档分', '逾期未清余额CNY分档', '35', '<5万→5；5万~20万→15；20万~100万→25；≥100万→35'],
    ['客户等级分', '客户等级A/B/C', '15', 'A→15；B→10；C→5（等级见附件01）'],
    ['历史信用分', '承诺履约率+近12月逾期次数', '20', '履约率≥95%且逾期≤1次→20；≥85%→15；≥75%→10；其余→5'],
    ['合计', '四项相加', '100', '评分=天数分+金额档分+等级分+信用分'],
]
sheet(ws2, ['评分维度', '计算口径', '满分', '说明'], score_rows, [14, 34, 8, 60],
      f'棉朵BloomBaby · 附件04 催收评分权重明细（AR-07，基准日{BASE_DATE.isoformat()}）')
wb.save(os.path.join(ATT, '附件04_应收账款账龄与催收规则.xlsx'))

# ---- 附件05 汇率与期间口径 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '汇率与期间口径'
fx = [['币种', '折CNY汇率', '适用说明'],
      ['CNY', 1.0, '本位币，主口径'],
      ['USD', 7.20, '美元，跨境分销结算'],
      ['JPY', 0.048, '日元，东南亚跨境分销部分票据'],
      ['EUR', 7.85, '欧元，欧洲跨境分销结算']]
data = [[r[0], r[1], r[2]] for r in fx]
data.insert(0, ['汇率基准日', BASE_DATE.isoformat(), '中国外汇交易中心中间价（模拟口径）'])
sheet(ws, ['项目', '数值/币种', '说明'], data, [14, 16, 60],
      f'棉朵BloomBaby · 销售订单与回款工作流 · 附件05 汇率表（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①折CNY金额=原币金额×折CNY汇率；②汇率为基准日中间价口径，实际结算汇率差异计入财务费用不影响账龄分析；③CNY为主口径，全部汇总指标以CNY列示。'])
ws2 = wb.create_sheet('期间口径')
per = [
    ['月结基准日', BASE_DATE.isoformat(), '账龄天数、逾期率、DSO分子均以该日为准'],
    ['台账开票区间', f'{ISSUE_LO.isoformat()}~{BASE_DATE.isoformat()}', '附件02全部发票的开票日期范围'],
    ['DSO近90天赊销窗口', f'{DSO_LO.isoformat()}~{BASE_DATE.isoformat()}', 'AR-05：该窗口内非预付客户开票金额合计（CNY）'],
    ['账龄分桶', '未到期/1-30天/31-60天/61-90天/90天以上/争议冻结', 'AR-01/AR-03，按到期日距基准日天数'],
    ['逾期率口径', '逾期应收占比=逾期各桶未清余额÷期末应收未清余额', 'AR-06，金额口径CNY，分子不含未到期与争议冻结'],
    ['预付客户口径', '预付直销客户不计入赊销额与应收跟踪', 'AR-05；其发票仅作已结清记录留存台账'],
    ['争议冻结口径', '争议发票单列，不计入账龄桶/逾期占比/催收评分', 'AR-03，争议解决后按剩余账龄重新归类'],
    ['催收跟进周期', '高7日/中14日/低30日', 'AR-08，承诺回款客户到期日复核'],
]
sheet(ws2, ['项目', '口径内容', '说明'], per, [18, 52, 56],
      f'棉朵BloomBaby · 附件05 期间与统计口径（基准日{BASE_DATE.isoformat()}）')
wb.save(os.path.join(ATT, '附件05_汇率与期间口径.xlsx'))

# ============ deliverable 月度应收账款账龄与催收跟踪表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '账龄总览'
overview = [
    [f'棉朵BloomBaby · 2026年3月月度应收账款账龄与催收跟踪表（基准日{BASE_DATE.isoformat()}）', '', ''],
    ['', '', ''],
    ['跟踪对象', f'附件02应收账款台账{len(INV)}张发票（{ISSUE_LO.isoformat()}~{BASE_DATE.isoformat()}开票）；应收客户{len([c for c in CUSTOMERS if CUST_AGG[c["id"]]["total"] > 0])}家', ''],
    ['判定规则', '附件04 AR-01~08；汇率与期间口径附件05；客户档案附件01', ''],
    ['', '', ''],
    ['账龄分桶（CNY）', '未清金额', '发票张数'],
]
for b in BUCKETS + ['争议冻结']:
    overview.append([b, f'¥{BUCKET_SUM[b][0]:,.2f}', BUCKET_SUM[b][1]])
overview.append(['期末应收未清余额合计', f'¥{TOTAL_OPEN_CNY:,.2f}', len(OPEN)])
overview += [
    ['', '', ''],
    ['逾期应收（1-30+31-60+61-90+90天以上）', f'¥{OVERDUE_CNY:,.2f}', f'占比{OVERDUE_RATE}%（分母=期末应收未清¥{TOTAL_OPEN_CNY:,.2f}）'],
    ['DSO（AR-05）', f'{DSO}天', f'近90天赊销¥{DSO_SALES:,.2f}，日均¥{DSO_SALES/90:,.2f}'],
    ['争议冻结', f'¥{DISPUTE_CNY:,.2f}', '单列，不计入逾期占比与催收评分'],
    ['', '', ''],
    ['口径说明', '①金额单位=人民币元（CNY），原币明细见发票级明细表；②账龄按到期日距基准日天数分桶（AR-01）；③争议冻结单列（AR-03）；④DSO=期末应收未清÷近90天日均赊销；⑤逾期率=逾期各桶合计÷期末应收未清。', ''],
]
r = 1
ws.cell(r, 1, overview[0][0]).font = openpyxl.styles.Font(bold=True, size=12); r += 1
for row in overview[2:]:
    for j, v in enumerate(row, 1):
        if v is not None: ws.cell(r, j, v)
    r += 1
autowidth(ws, [30, 60, 60]); wrap_all(ws)

ws2 = wb.create_sheet('客户账龄汇总')
cust_rows = []
for c in sorted(CUSTOMERS, key=lambda x: -CUST_AGG[x['id']]['total']):
    a = CUST_AGG[c['id']]
    if a['total'] <= 0:
        continue
    sc = SCORES.get(c['id'])
    cust_rows.append([c['id'], c['name'], c['ctype'], c['level'], f"Net{c['terms']}" if c['terms'] else '预付现结',
                      f"¥{a['bucket']['未到期']:,.2f}", f"¥{a['bucket']['1-30天']:,.2f}",
                      f"¥{a['bucket']['31-60天']:,.2f}", f"¥{a['bucket']['61-90天']:,.2f}",
                      f"¥{a['bucket']['90天以上']:,.2f}", f"¥{a['bucket']['争议冻结']:,.2f}",
                      f"¥{a['total']:,.2f}", a['odays_cnt'], a['odays_max'],
                      f"{sc['total']}分/{sc['grade']}" if sc else '不评级'])
sheet(ws2, ['客户ID', '客户名称', '客户类型', '等级', '账期', '未到期(CNY)', '1-30天(CNY)',
            '31-60天(CNY)', '61-90天(CNY)', '90天以上(CNY)', '争议冻结(CNY)',
            '应收未清合计(CNY)', '逾期笔数', '最老逾期天数', '催收评分/等级'], cust_rows,
      [8, 12, 10, 7, 10, 13, 13, 13, 13, 13, 13, 15, 9, 11, 14],
      f'棉朵BloomBaby · 客户账龄汇总（基准日{BASE_DATE.isoformat()}，按应收未清CNY降序）',
      notes=['口径说明：①分桶金额为该客户未结清余额折CNY（AR-02）；②逾期笔数/最老逾期天数不含争议冻结发票；③催收评分按AR-07四维合成，分级阈值60/40（AR-08）；④无逾期客户不评级。'])

ws3 = wb.create_sheet('发票级明细')
det = [[i['id'], i['cust'], i['cname'], i['ctype'], d(i['issue']), i['cur'], i['amt'],
        i['paid'], i['open'], to_cny(i['open'], i['cur']) if i['open'] > 0.005 else 0,
        d(i['due']), overdue_days(i) if (i['open'] > 0.005 and not i['dispute']
                                       and overdue_days(i) > 0) else '',
        i['bucket'], i['dispute'] or '—', i['promise'] or '—']
       for i in OPEN]
sheet(ws3, ['发票号', '客户ID', '客户名称', '客户类型', '开票日期', '币种', '发票金额(原币)',
            '已回款(原币)', '未结清(原币)', '未结清(CNY)', '到期日', '逾期天数',
            '账龄桶', '争议标记', '承诺回款'], det,
      [14, 8, 12, 10, 11, 7, 13, 13, 13, 13, 11, 9, 10, 9, 13],
      f'棉朵BloomBaby · 发票级应收明细（未结清发票{len(det)}张，基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①仅列示基准日有未结清余额的发票；②未结清(CNY)按附件05汇率折算；③逾期天数=基准日-到期日，争议冻结票不计逾期天数；④承诺回款为客户书面承诺补款日，到期未补按AR-08升级。'])

ws4 = wb.create_sheet('催收优先级清单')
coll = []
for cid, s in sorted(SCORES.items(), key=lambda kv: -kv[1]['total']):
    c = CMAP[cid]; a = CUST_AGG[cid]
    act = {'高': '电话+书面催告，7日跟进', '中': '书面催告，14日跟进', '低': '常规对账，30日跟进'}[s['grade']]
    coll.append([cid, c['name'], c['ctype'], c['level'], f"{s['total']}分", s['grade'],
                 f"{s['days']}(天数分)", s['amt'], s['lvl'], s['cred'],
                 f"¥{s['overdue']:,.2f}", s['odays_max'], act,
                 next((i['promise'] for i in OPEN if i['cust'] == cid and i['promise']), '—')])
sheet(ws4, ['客户ID', '客户名称', '客户类型', '等级', '催收评分', '优先级',
            '天数分(≤30)', '金额档分(≤35)', '等级分(≤15)', '信用分(≤20)',
            '逾期未清(CNY)', '最老逾期天数', '跟进动作', '承诺回款'], coll,
      [8, 12, 10, 7, 10, 8, 11, 11, 9, 9, 14, 11, 26, 12],
      f'棉朵BloomBaby · 催收优先级清单（{len(coll)}家有逾期客户，基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①评分=天数分+金额档分+等级分+信用分（AR-07，满分100）；②分级：≥60高/40~59中/<40低（AR-08）；③争议冻结金额不计入评分；④承诺回款客户到期日复核，逾期未补升级处理。'])

ws5 = wb.create_sheet('DSO与逾期指标')
met = [
    ['期末应收未清余额(CNY)', f'¥{TOTAL_OPEN_CNY:,.2f}', f'未结清发票{len(OPEN)}张'],
    ['近90天赊销额(CNY)', f'¥{DSO_SALES:,.2f}', '2025-12-31~2026-03-31非预付客户开票金额'],
    ['日均赊销额(CNY)', f'¥{DSO_SALES/90:,.2f}', '近90天赊销额÷90'],
    ['DSO(天)', f'{DSO}', '期末应收未清÷日均赊销（AR-05）'],
    ['逾期应收占比', f'{OVERDUE_RATE}%', f'逾期各桶¥{OVERDUE_CNY:,.2f}÷期末应收未清¥{TOTAL_OPEN_CNY:,.2f}（AR-06）'],
    ['争议冻结余额(CNY)', f'¥{DISPUTE_CNY:,.2f}', '单列，不计入逾期占比与催收评分（AR-03）'],
    ['应收客户数', f'{len([c for c in CUSTOMERS if CUST_AGG[c["id"]]["total"] > 0])}家', '有未清应收的客户（预付直销无应收）'],
    ['逾期客户数', f'{len(SCORES)}家', '有逾期未清余额的客户'],
]
sheet(ws5, ['指标', '数值', '口径说明'], met, [22, 18, 70],
      f'棉朵BloomBaby · DSO与逾期指标（基准日{BASE_DATE.isoformat()}）')
bk = [[b, f'¥{BUCKET_SUM[b][0]:,.2f}', BUCKET_SUM[b][1]] for b in BUCKETS + ['争议冻结']]
ws5b = wb.create_sheet('账龄分桶汇总')
sheet(ws5b, ['账龄桶', '未清金额(CNY)', '发票张数'], bk, [14, 18, 10],
      f'棉朵BloomBaby · 账龄分桶汇总（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①分桶按AR-01/AR-03；②争议冻结单列；③已结清发票不计入应收跟踪。'])

ws6 = wb.create_sheet('口径与规则说明')
cal = [
    ['月结基准日', BASE_DATE.isoformat()],
    ['台账开票区间', f'{ISSUE_LO.isoformat()}~{BASE_DATE.isoformat()}'],
    ['判定规则', '附件04 AR-01~08'],
    ['汇率口径', 'CNY主口径：USD×7.20、JPY×0.048、EUR×7.85（附件05，基准日中间价）'],
    ['DSO窗口', f'近90天={DSO_LO.isoformat()}~{BASE_DATE.isoformat()}；赊销=非预付客户开票金额（不论是否回款）'],
    ['逾期率口径', '逾期应收占比=逾期各桶未清余额÷期末应收未清余额（AR-06）'],
    ['争议冻结', '单列，不计入账龄桶/逾期占比/催收评分（AR-03）'],
    ['部分回款', '按未结清余额计桶，跟踪承诺回款日期（AR-04）'],
    ['催收评分', '天数分30+金额档分35+等级分15+信用分20=100（AR-07）；分级60/40（AR-08）'],
    ['跟进周期', '高优先级7日/中14日/低30日；承诺回款到期日复核'],
    ['复算方式', '全部指标可由附件02台账+附件03回款流水+附件05汇率独立复算'],
]
sheet(ws6, ['项目', '内容'], cal, [18, 110],
      f'棉朵BloomBaby · 口径与规则说明（基准日{BASE_DATE.isoformat()}）')
wb.save(os.path.join(DEL, '棉朵BloomBaby月度应收账款账龄与催收跟踪表.xlsx'))

# ============ stats.json ============
stats = dict(
    base_date=BASE_DATE.isoformat(), issue_window=f'{ISSUE_LO.isoformat()}~{BASE_DATE.isoformat()}',
    dso_window=f'{DSO_LO.isoformat()}~{BASE_DATE.isoformat()}', rates=RATES,
    customers=len(CUSTOMERS), customer_types=dict(Counter(c['ctype'] for c in CUSTOMERS)),
    invoices=len(INV), payments=len(PAY), open_invoices=len(OPEN),
    bucket_counts={b: BUCKET_SUM[b][1] for b in list(BUCKETS) + ['争议冻结', '已结清']},
    bucket_cny={b: BUCKET_SUM[b][0] for b in list(BUCKETS) + ['争议冻结']},
    total_open_cny=TOTAL_OPEN_CNY, overdue_cny=OVERDUE_CNY, overdue_rate_pct=OVERDUE_RATE,
    dispute_cny=DISPUTE_CNY,
    dso_sales_cny=DSO_SALES, dso_days=DSO,
    ar_customer_count=len([c for c in CUSTOMERS if CUST_AGG[c['id']]['total'] > 0]),
    overdue_customer_count=len(SCORES),
    grade_counts=dict(GRADE_CNT),
    customer_summary={c['id']: dict(name=c['name'], ctype=c['ctype'], level=c['level'],
        total=CUST_AGG[c['id']]['total'], overdue=CUST_AGG[c['id']]['overdue'],
        odays_cnt=CUST_AGG[c['id']]['odays_cnt'], odays_max=CUST_AGG[c['id']]['odays_max'],
        score=(SCORES[c['id']]['total'] if c['id'] in SCORES else None),
        grade=(SCORES[c['id']]['grade'] if c['id'] in SCORES else None)) for c in CUSTOMERS},
    scores={k: v for k, v in SCORES.items()},
    edge_cases={
        'dispute': next((i['id'] for i in OPEN if i['dispute']), None),
        'promise': next((i['id'] for i in OPEN if i['promise']), None),
        'oldest_overdue': max(((overdue_days(i), i['id']) for i in OPEN if i['bucket'] in OVERDUE_BUCKETS), default=None),
        'credit_freeze': 'C06',
        'prepaid': 'C11',
    },
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
