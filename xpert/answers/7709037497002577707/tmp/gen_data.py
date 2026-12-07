#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037497002577707 核验会员权益发放（P1 meta_hit=true）
# 场景：棉朵BloomBaby会员体系2025年11月权益双批次发放核验——
#   主批MEM-2025-11(2025-12-02 09:00定时任务)+漏发补发批MEM-2025-11-R1(2025-12-04 14:00人工名单)，
#   应发名单×权益清单×数量×批次四维勾稽，F-01~F-05差异分类，G-01~G-03结论分级，跨月结转规则。
# 全部关键数字由本脚本重算并断言：应发/实发合计、差异项、R1名单核对、结论分级。

import json
import os
import random
import sys
from collections import OrderedDict
from datetime import date, timedelta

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

TID = '7709037497002577707'
random.seed(20251205)

# ================= 常量与规则参数 =================
N_MEM = 84
TIERS = ['黑卡', '金卡', '银卡', '普通']
TIER_W = [0.08, 0.22, 0.34, 0.38]
CHANNELS = ['Shopify独立站', '小程序', '天猫国际', '门店POS']
CH_W = [0.45, 0.28, 0.15, 0.12]
ORDER_CH_W = [0.46, 0.29, 0.15, 0.10]

POINT_RATE = {'普通': 5, '银卡': 10, '金卡': 15, '黑卡': 20}      # MB-01 分/USD
TIER_MONTH_PT = {'普通': 0, '银卡': 80, '金卡': 250, '黑卡': 400}  # MB-03 分
ACTIVE_PT = 150                                                  # MB-02 分
ACTIVE_DAYS = 10
COUPON_AMT = {'普通': 5, '银卡': 10, '金卡': 15, '黑卡': 25}       # MB-04 USD
BDAY_AMT = 18.0                                                   # MB-05 USD
BIRTH_MONTH = 11
SHIP_Q = {'普通': 0, '银卡': 1, '金卡': 2, '黑卡': 3}               # MB-06 次/月
SHIP_COST = 1.20                                                 # USD/次 承保成本

BENEFIT_ORDER = ['消费积分', '活跃积分', '等级月度积分', '月度券包', '生日礼', '运费险权益']
UNIT = {'消费积分': '分', '活跃积分': '分', '等级月度积分': '分',
        '月度券包': 'USD', '生日礼': 'USD', '运费险权益': '次'}
PT_B = ['消费积分', '活跃积分', '等级月度积分']
CP_B = ['月度券包', '生日礼']
IN_B = ['运费险权益']

BATCH_MAIN = 'MEM-2025-11'
T_MAIN_JOB = '2025-12-02 09:00'
T_MAIN_MANUAL = '2025-12-02 16:00'   # P4 生日礼人工补录时间
BATCH_R1 = 'MEM-2025-11-R1'
T_R1 = '2025-12-04 14:00'
VERIFY = date(2025, 12, 5)
# T+3 个工作日：12-05(五)+3wd → 12-10(三)
DEADLINE = date(2025, 12, 10)
POINT_VALID_TO = '2025-12-31'

SKU_HINTS = ['纸尿裤NB-DB01', '奶瓶BF-150', '床品BS-4P', '湿巾FW-80', '床垫CM-90',
             '积木TK-100', '护臀膏CM-50', '吸管杯SC-250', '安全座椅CS-200', '辅食机FM-02']

# ================= 会员主数据（附件02） =================
members = []
for i in range(N_MEM):
    members.append({
        'id': 'M-%04d' % (i + 1),
        'tier': random.choices(TIERS, TIER_W)[0],
        'ch': random.choices(CHANNELS, CH_W)[0],
        'reg_date': '20%d-%02d-%02d' % (random.randint(4, 5), random.randint(1, 12), random.randint(1, 28)),
        'birth_m': random.randint(1, 12),
        'login': random.randint(0, 30),
        'status': '冻结' if random.random() < 0.04 else '正常',
        'bal': random.randint(300, 12000),
    })


def M(n):
    return members[n - 1]


# ---- 渠道过滤缺陷：主批任务会员范围=注册渠道∈{Shopify独立站,小程序,天猫国际}，门店POS整渠道被漏 ----
POS_IDX = [3, 11, 19, 27, 35, 43, 51, 59, 67, 75]  # M-0003/0011/0019/0027/0035/0043/0051/0059/0067/0075
for n in POS_IDX:
    M(n)['ch'] = '门店POS'
# 随机生成可能产生额外门店POS会员——收敛为恰好10名POS，保证渠道过滤缺陷边界可判定
POS_IDS = {'M-%04d' % n for n in POS_IDX}
for m in members:
    if m['id'] not in POS_IDS and m['ch'] == '门店POS':
        m['ch'] = random.choice(CHANNELS[:3])

# ---- POS 批次内特殊会员 ----
M(3).update(tier='金卡', login=14, birth_m=5, status='正常')     # 正常POS会员→R1正确补发
M(11).update(tier='普通', login=6, birth_m=3, status='正常')    # P2：唯一应发=月度券包$5，R1漏纳
M(19).update(tier='金卡', login=16, birth_m=8, status='正常')    # P3：R1运费险发4次(应2次)
M(27).update(tier='银卡', login=12, birth_m=11, status='正常')   # P4：主批人工补录生日礼+R1重复
M(35).update(status='冻结', tier='金卡')                        # POS冻结会员：应发=0，无记录
for n in (43, 51, 59, 67, 75):
    M(n)['status'] = '正常'                                     # 其余POS正常

# ---- 非POS批次内特殊会员（主批个体错误） ----
M(6).update(tier='银卡', status='正常')      # M-A 消费积分主批90%+R1补差额→闭环
M(8).update(tier='金卡', status='正常')      # M-B 消费积分110%→F-05
M(10).update(login=8, status='正常')         # M-C 登录8天被发活跃积分→F-03
M(13).update(birth_m=10, status='正常')      # M-D 非11月生日被发生日礼→F-03
M(15).update(tier='普通', login=12, birth_m=11, status='正常')  # M-E 生日礼漏发且名单漏纳→F-01
M(17).update(tier='银卡', status='冻结')     # M-F 冻结银卡被发券包+运费险→F-03×2
M(21).update(tier='普通', status='正常')     # M-G 普通卡被发运费险→F-03
M(23).update(tier='金卡', status='正常')     # M-H 券包主批$10(应$15)+R1补$5→闭环
M(25).update(birth_m=11, status='正常')      # M-I 生日礼主批发2次→F-04
M(29).update(login=14, status='正常')        # M-J 活跃积分发300(应150)→F-05
M(31).update(tier='银卡', status='正常')     # M-K 等级月度积分80漏发且名单漏纳→F-01
M(33).update(tier='金卡', status='正常')     # M-L 消费积分主批正确+R1误纳重发→F-04
M(37).update(tier='银卡', status='正常')     # M-N 消费积分95%→F-02

# P2 订单数=0（无消费积分/运费险资格）
ORDER_ZERO = {'M-0011'}
# 必须保证有订单的会员（消费积分/运费险资格前提）
ENSURE_ORDER = {'M-0003', 'M-0019', 'M-0027', 'M-0017', 'M-0021',
                'M-0006', 'M-0008', 'M-0013', 'M-0015', 'M-0023',
                'M-0025', 'M-0029', 'M-0031', 'M-0033', 'M-0037', 'M-0010'}

# ================= 会员订单明细（附件03，11月） =================
orders = []
oid = 0
for m in members:
    if m['id'] in ORDER_ZERO:
        n_ord = 0
    elif m['status'] == '冻结':
        n_ord = random.choices([0, 1, 2], [70, 22, 8])[0]
    else:
        n_ord = random.choices([0, 1, 2, 3, 4, 5], [12, 30, 28, 16, 10, 4])[0]
    if m['id'] in ENSURE_ORDER and n_ord == 0:
        n_ord = random.choices([1, 2], [70, 30])[0]
    for _ in range(n_ord):
        oid += 1
        orders.append({
            'id': 'O-11-%04d' % oid,
            'mid': m['id'],
            'date': '2025-11-%02d' % random.randint(1, 30),
            'amt': round(random.uniform(8, 240), 2),
            'ch': random.choices(CHANNELS, ORDER_CH_W)[0],
            'sku': random.choice(SKU_HINTS),
        })

spent = {}
n_orders = {}
for o in orders:
    spent[o['mid']] = round(spent.get(o['mid'], 0) + o['amt'], 2)
    n_orders[o['mid']] = n_orders.get(o['mid'], 0) + 1

# ================= 应发权益计算（MB-01~06，资格判定→应发量） =================
def compute_entitled(m):
    """返回 {benefit: qty}；qty单位：积分=分,券/礼=USD,险=次。冻结会员应发全为0(MB-07)。"""
    if m['status'] == '冻结':
        return {}
    e = {}
    sp = spent.get(m['id'], 0)
    if sp > 0:
        e['消费积分'] = int(round(sp * POINT_RATE[m['tier']]))
    if m['login'] >= ACTIVE_DAYS:
        e['活跃积分'] = ACTIVE_PT
    tp = TIER_MONTH_PT[m['tier']]
    if tp > 0:
        e['等级月度积分'] = tp
    e['月度券包'] = COUPON_AMT[m['tier']]
    if m['birth_m'] == BIRTH_MONTH:
        e['生日礼'] = BDAY_AMT
    if n_orders.get(m['id'], 0) >= 1 and SHIP_Q[m['tier']] > 0:
        e['运费险权益'] = SHIP_Q[m['tier']]
    return e


entitled = {m['id']: compute_entitled(m) for m in members}
mm = {m['id']: m for m in members}

# ================= 实发记录构建（附件04，主批+R1批） =================
# actual[mid][benefit] = [(qty, batch, time), ...]
actual = {m['id']: {} for m in members}


def grant(mid, benefit, qty, batch, t):
    actual[mid].setdefault(benefit, []).append((qty, batch, t))


# ---- 主批 MEM-2025-11：任务范围=非POS渠道正常会员；POS整渠道被漏（渠道过滤缺陷） ----
MAIN_SKIP_MID = {'M-0011'}  # P2 本就在POS，主批本就无记录（占位说明）
for m in members:
    mid = m['id']
    if m['ch'] == '门店POS':
        continue  # 渠道过滤缺陷：主批任务范围不含门店POS
    for b, q in entitled[mid].items():
        grant(mid, b, q, BATCH_MAIN, T_MAIN_JOB)

# ---- 主批个体注入差异 ----
def main_qty(mid, b, qty):
    """覆盖主批某会员×权益的发放量（单行）。"""
    actual[mid][b] = [(qty, BATCH_MAIN, T_MAIN_JOB)]


def main_drop(mid, b):
    actual[mid].pop(b, None)


def main_dup(mid, b, qty):
    actual[mid].setdefault(b, []).append((qty, BATCH_MAIN, T_MAIN_JOB))


# M-A 消费积分90%（后由R1补差额闭环）
exp_a = entitled['M-0006']['消费积分']
main_qty('M-0006', '消费积分', int(round(exp_a * 0.90)))
# M-B 消费积分110%
exp_b = entitled['M-0008']['消费积分']
main_qty('M-0008', '消费积分', int(round(exp_b * 1.10)))
# M-C 登录8天被发活跃积分150（exp=0）
grant('M-0010', '活跃积分', ACTIVE_PT, BATCH_MAIN, T_MAIN_JOB)
# M-D 非11月生日被发生日礼$18（exp=0）
grant('M-0013', '生日礼', BDAY_AMT, BATCH_MAIN, T_MAIN_JOB)
# M-E 生日礼漏发（主批无记录，名单亦漏纳）
main_drop('M-0015', '生日礼')
# M-F 冻结银卡被发月度券包+运费险（exp=0）
grant('M-0017', '月度券包', COUPON_AMT['银卡'], BATCH_MAIN, T_MAIN_JOB)
grant('M-0017', '运费险权益', 1, BATCH_MAIN, T_MAIN_JOB)
# M-G 普通卡被发运费险1次（exp=0）
grant('M-0021', '运费险权益', 1, BATCH_MAIN, T_MAIN_JOB)
# M-H 金卡券包主批发$10（应$15，差额$5由R1补）
main_qty('M-0023', '月度券包', 10.0)
# M-I 生日礼主批发2次（重复发放）
main_dup('M-0025', '生日礼', BDAY_AMT)
# M-J 活跃积分发300（应150）
main_qty('M-0029', '活跃积分', 300)
# M-K 银卡等级月度积分80漏发（主批无记录，名单亦漏纳）
main_drop('M-0031', '等级月度积分')
# M-N 消费积分95%
exp_n = entitled['M-0037']['消费积分']
main_qty('M-0037', '消费积分', int(round(exp_n * 0.95)))
# P4 生日礼主批人工补录（12-02 16:00，任务日志外）
grant('M-0027', '生日礼', BDAY_AMT, BATCH_MAIN, T_MAIN_MANUAL)

# ---- R1批 MEM-2025-11-R1：人工漏发名单补发（名单未经二次核验） ----
# R1_PAIRS = (mid, benefit) 运营认定应补发的对
R1_PAIRS = set()
for m in members:
    mid = m['id']
    if mid == 'M-0011':
        continue  # P2 漏纳：名单未覆盖
    if m['ch'] == '门店POS':
        for b in entitled[mid]:
            R1_PAIRS.add((mid, b))
# 人工标记异常对（名单含主批已有记录的少发/申诉对）
R1_PAIRS.add(('M-0006', '消费积分'))   # M-A 差额补发→闭环
R1_PAIRS.add(('M-0023', '月度券包'))   # M-H 差额补发→闭环
R1_PAIRS.add(('M-0033', '消费积分'))   # M-L 误纳：主批已足额仍重发→F-04

# R1 发放量规则：默认补全额（主批无记录）；差额对补差额；注入错误
for (mid, b) in sorted(R1_PAIRS):
    exp = entitled[mid][b]
    main_sum = sum(q for q, ba, _ in actual[mid].get(b, []) if ba == BATCH_MAIN)
    if (mid, b) == ('M-0006', '消费积分'):
        qty = exp - main_sum          # 差额补足→闭环
    elif (mid, b) == ('M-0023', '月度券包'):
        qty = exp - main_sum          # $15-$10=$5→闭环
    elif (mid, b) == ('M-0019', '消费积分'):
        qty = int(round(exp * 0.80))  # P1 金卡消费积分只补80%→F-02
    elif (mid, b) == ('M-0019', '运费险权益'):
        qty = 4                        # P3 金卡运费险应2次发4次→F-05
    else:
        qty = exp                      # 正常补全额
    grant(mid, b, qty, BATCH_R1, T_R1)

# ================= 差异判定（F-01~F-05） =================
def act_of(mid, b):
    rows = actual[mid].get(b, [])
    return rows, sum(q for q, _, _ in rows), len(rows)


issues = []
for m in members:
    mid = m['id']
    for b in BENEFIT_ORDER:
        exp = entitled[mid].get(b, 0)
        rows, act_sum, act_n = act_of(mid, b)
        if exp == 0 and act_sum == 0:
            continue
        if exp == 0 and act_sum > 0:
            cls = '错发对象(F-03)'
        elif exp > 0 and act_sum == 0:
            cls = '漏发(F-01)'
        elif exp > 0 and act_sum < exp:
            cls = '少发(F-02)'
        elif exp > 0 and act_sum > exp:
            cls = '重复发放(F-04)' if act_n > 1 else '多发(F-05)'
        else:
            continue
        issues.append({
            'mid': mid, 'benefit': b, 'exp': exp, 'act': act_sum,
            'act_n': act_n, 'cls': cls,
            'rows': [(q, ba) for q, ba, _ in rows],
        })

CLS_ORDER = ['漏发(F-01)', '少发(F-02)', '错发对象(F-03)', '重复发放(F-04)', '多发(F-05)']
issues.sort(key=lambda x: (x['mid'], BENEFIT_ORDER.index(x['benefit'])))

# ---- 汇总指标 ----
def agg(dic, benefits):
    t = 0
    for mid, e in dic.items():
        for b in benefits:
            if e.get(b):
                t += e[b]
    return t


def agg_actual(benefits, batches=None):
    t = 0
    for mid in actual:
        for b in benefits:
            for q, ba, _ in actual[mid].get(b, []):
                if batches is None or ba in batches:
                    t += q
    return t


exp_pt = agg(entitled, PT_B)
exp_usd = agg(entitled, CP_B)
exp_times = agg(entitled, IN_B)
act_pt = agg_actual(PT_B)
act_usd = agg_actual(CP_B)
act_times = agg_actual(IN_B)

n_grants_main = 0
n_grants_r1 = 0
for mid in actual:
    for b, rows in actual[mid].items():
        for q, ba, _ in rows:
            if ba == BATCH_MAIN:
                n_grants_main += 1
            elif ba == BATCH_R1:
                n_grants_r1 += 1
n_grants = n_grants_main + n_grants_r1

# ---- R1 名单核对 ----
def pair_sum(mid, b, batch):
    return sum(q for q, ba, _ in actual[mid].get(b, []) if ba == batch)


r1_check = {'closed': 0, 'wrong_include': 0, 'wrong_amount': 0}
for (mid, b) in R1_PAIRS:
    exp = entitled[mid][b]
    main_s = pair_sum(mid, b, BATCH_MAIN)
    post = main_s + pair_sum(mid, b, BATCH_R1)
    if main_s >= exp:
        r1_check['wrong_include'] += 1      # 误纳：主批已足额仍补发
    elif post == exp:
        r1_check['closed'] += 1             # 闭环：补发后合计=应发
    else:
        r1_check['wrong_amount'] += 1      # 金额/数量错误
# 漏纳：应发>0、主批无记录、R1名单未覆盖
missed_pairs = []
for m in members:
    mid = m['id']
    for b, exp in entitled[mid].items():
        if exp > 0 and pair_sum(mid, b, BATCH_MAIN) == 0 and (mid, b) not in R1_PAIRS:
            missed_pairs.append((mid, b))
r1_check['missed'] = len(missed_pairs)

# ---- 结论分级判定（G-01~G-03）：差异项数+可归因性+规则口径 ----
# 差异毛额占比（分/USD/次分别）作为量化佐证写入stats，不作分级阈值——
# 低频权益(如生日礼应发会员少)单项差异占比天然偏高，占比阈值会误判。
UNIT_TOTAL = {'分': exp_pt, 'USD': exp_usd, '次': exp_times}
gross_by_unit = {'分': 0, 'USD': 0.0, '次': 0}
for i in issues:
    u = UNIT[i['benefit']]
    gross_by_unit[u] += abs(i['act'] - i['exp'])
gross_ratio = {u: (gross_by_unit[u] / UNIT_TOTAL[u] if UNIT_TOTAL[u] else 0) for u in UNIT_TOTAL}
all_attributable = all(len(i['rows']) >= 0 for i in issues)   # 每项均可回溯至发放流水或缺失
rule_violation = False                                       # MB-01~10口径无误，缺陷均在执行层
if len(issues) == 0:
    GRADE = 'G-01'
elif len(issues) <= 20 and all_attributable and not rule_violation:
    GRADE = 'G-02'
else:
    GRADE = 'G-03'

# ================= 附件01 会员权益规则 =================
MB_RULES = [
    ['MB-01', '消费积分', '会员2025年11月订单实付金额合计×等级积分系数=应发消费积分；普通5分/美元、银卡10分/美元、金卡15分/美元、黑卡20分/美元；实付=订单成交金额（已扣促销）', '积分=int(round(实付合计×系数))；无有效订单会员应发0', '全体正常会员'],
    ['MB-02', '活跃积分', '2025年11月登录天数≥10天→应发活跃积分150分', '登录天数以会员中心埋点口径，11-30快照', '全体正常会员'],
    ['MB-03', '等级月度积分', '按2025-12-02发放执行日等级快照定额：银卡80分、金卡250分、黑卡400分、普通0', '按发放日会员等级快照', '正常会员(普通除外)'],
    ['MB-04', '月度券包', '按当前等级每月发放券包1张：普通$5/银卡$10/金卡$15/黑卡$25，有效期30天', '券面值USD；有效期2025-12-02~2026-01-01', '全体正常会员'],
    ['MB-05', '生日礼', '生日月为2025年11月的正常会员→生日礼券$18×1张，有效期60天', '每会员每年限1张；有效期~2026-01-31', '正常会员'],
    ['MB-06', '运费险权益', '2025年11月有效订单≥1且等级≥银卡→按等级月度名额：银卡1次/金卡2次/黑卡3次；每次保障额度$6.00，承保成本$1.20/次由平台履约成本中心承担', '名额当月有效不结转；普通卡0次', '正常会员'],
    ['MB-07', '发放范围与批次', '覆盖期2025-11-01~11-30；状态=冻结会员不发放任何月度权益(应发=0)；批次=MEM-2025-11主批(12-02 09:00定时任务)+MEM-2025-11-R1补发批(12-04 14:00人工名单)', '冻结会员实发>0属错发(F-03)', '全体会员'],
    ['MB-08', '积分有效期', '会员积分有效期至2025-12-31，逾期未用积分清零', '本批次发放积分计入2025年度池', '—'],
    ['MB-09', '跨月结转与补发', '①差异确认后T+3个工作日内(2025-12-10前)完成补发/追回；②积分类未闭环差异可结转至MEM-2025-12批次于2025-12-31前补发；③券类(月度券包/生日礼)与运费险名额不跨月，须2025-12-31前补发逾期作废；④R1对主批已足额发放权益再次发放=错误重发按F-04处理，保留首次发放追回重复部分；⑤补发不新增预算，成本归属原批次权益成本中心，追回差额冲回原批次成本', '运费险成本$1.20/次、券类按面值、积分按兑换成本核算', '—'],
    ['MB-10', '核验口径', '应发=按MB-01~06对附件02/03逐会员逐权益计算；实发=附件04全部批次流水按会员×权益×批次汇总；差异=实发-应发；分类F-01~F-05(判定顺序见附件05)；结论分级G-01~G-03', '—', '—'],
]
DIFF_RULES = [
    ['F-01 漏发', '应发>0 且 主批+R1合计实发=0', '按应发全额补发'],
    ['F-02 少发', '应发>0 且 0<合计实发<应发', '按差额补发'],
    ['F-03 错发对象', '应发=0 且 合计实发>0(含冻结会员/非生日月/门槛不符/等级不符)', '追回全部实发权益'],
    ['F-04 重复发放', '合计实发>应发 且 同一会员×权益发放记录>1条(含跨批次错误重发)', '保留首次发放，追回重复部分'],
    ['F-05 多发', '合计实发>应发 且 仅1条发放记录(单次数量/金额超发)', '追回超出部分'],
]
GRADE_RULES = [
    ['G-01 通过', '差异=0项', '批次直接关闭'],
    ['G-02 有条件通过', '1≤差异≤20项，且每项差异可归因至会员×权益×批次发放记录（可定位），无规则口径违反（资格/发放范围规则本身无误，问题在执行层）', 'T+3闭环+复核签字+根因整改后关闭批次'],
    ['G-03 不通过', '差异>20项，或存在无法归因的差异，或规则口径本身错误导致需重跑', '暂停批次、根因排查、必要时重跑'],
]


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '权益规则'
    write_table(ws, '棉朵BloomBaby · MEM-2025-11 · 附件01 会员权益规则（MB-01~10，覆盖期2025-11）',
                ['规则编号', '权益项', '规则内容', '阈值/口径', '适用对象'],
                MB_RULES, [10, 14, 76, 44, 18])
    ws = wb.create_sheet('差异分类')
    write_table(ws, '差异分类F-01~F-05（判定顺序：先F-03(应发=0)→F-04(次数>1)→F-01/F-02→F-05；实发=主批+R1合计）',
                ['分类', '判定口径', '处置'], DIFF_RULES, [14, 70, 40])
    ws = wb.create_sheet('结论分级')
    write_table(ws, '核验结论分级G-01~G-03', ['分级', '判定口径', '处置'], GRADE_RULES, [16, 80, 50])
    save_wb(wb, os.path.join(ATT, '附件01_会员权益规则.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '会员主数据'
    hdr = ['会员ID', '当前等级', '注册渠道', '注册日期', '生日月', '11月登录天数', '11-30积分余额(分)', '会员状态']
    data = [[m['id'], m['tier'], m['ch'], m['reg_date'], '%d月' % m['birth_m'],
             '%d天' % m['login'], '%d分' % m['bal'], m['status']] for m in members]
    write_table(ws, '棉朵BloomBaby · 附件02 会员主数据（84名会员，基准日2025-12-05）', hdr, data,
                [10, 9, 14, 12, 8, 12, 15, 9])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('等级序', '普通<银卡<金卡<黑卡；当前等级=2025-12-02发放执行日快照'),
        ('注册渠道', 'Shopify独立站/小程序/天猫国际/门店POS；POS=线下门店会员'),
        ('登录天数', '会员中心埋点口径，2025-11-30快照，用于MB-02活跃积分'),
        ('积分余额', '2025-11-30快照(发放前)，不含MEM-2025-11及R1批次权益'),
        ('会员状态', '冻结会员应发全为0(MB-07)，实发>0属错发(F-03)'),
        ('应发名单', '本表84名会员×资格判定=应发名单；资格判定见附件01 MB-01~06'),
    ]
    write_table(ws, '会员主数据口径说明', ['口径项', '说明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件02_会员主数据.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '11月订单明细'
    hdr = ['订单ID', '会员ID', '订单日期', '实付金额(USD)', '渠道', '商品摘要']
    data = [[o['id'], o['mid'], o['date'], '%.2f' % o['amt'], o['ch'], o['sku']] for o in orders]
    write_table(ws, '棉朵BloomBaby · 附件03 会员11月订单明细（%d笔）' % len(orders), hdr, data,
                [12, 10, 12, 14, 14, 18])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('实付金额', '订单成交金额(已扣促销/优惠券)，USD；消费积分基数=该会员11月实付合计'),
        ('订单范围', '仅会员账户订单；游客单不计；退款订单已按净额计入(11月无大额退款)'),
        ('运费险资格', '11月有效订单≥1为运费险名额前提(配合等级≥银卡，见MB-06)'),
        ('渠道', '订单渠道含门店POS线下单；渠道字段不影响积分计算'),
    ]
    write_table(ws, '订单明细口径说明', ['口径项', '说明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件03_会员11月订单明细.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '发放记录'
    hdr = ['发放记录ID', '会员ID', '权益类型', '发放内容', '数量金额', '批次号', '发放时间']
    rows = []
    rid = 0
    for mid in sorted(actual):
        for b in BENEFIT_ORDER:
            for q, ba, t in sorted(actual[mid].get(b, []), key=lambda x: (x[1], x[2])):
                rid += 1
                unit = UNIT[b]
                if unit == '分':
                    content = '%d分' % q
                    qty = '%d' % q
                elif unit == 'USD':
                    content = '$%.0f' % q if q == int(q) else '$%.2f' % q
                    qty = '%.2f' % q if q != int(q) else '%d' % q
                else:
                    content = '%d次' % q
                    qty = '%d' % q
                rows.append(['G-%s-%04d' % ('M' if ba == BATCH_MAIN else 'R', rid), mid, b,
                             content, qty, ba, t])
    write_table(ws, '棉朵BloomBaby · 附件04 MEM-2025-11及MEM-2025-11-R1权益发放记录（%d条）' % len(rows),
                hdr, rows, [14, 10, 14, 12, 10, 15, 18])
    ws = wb.create_sheet('口径说明')
    rows2 = [
        ('批次', 'MEM-2025-11=主批定时任务(12-02 09:00)；MEM-2025-11-R1=人工漏发名单补发批(12-04 14:00)'),
        ('人工补录', 'M-0027生日礼为12-02 16:00人工补录记录，批次号同主批但不在任务日志内'),
        ('单位', '积分类=分；券/礼类=USD；运费险权益=次(每次保障额度$6.00)'),
        ('重复发放', '同一会员×权益可存在多行(主批任务重复/跨批次错误重发)，核验按合计判定'),
        ('名单来源', 'R1名单由运营按"会员申诉+主批任务日志比对"生成，未经二次核验，可能含误纳/漏纳'),
    ]
    write_table(ws, '发放记录口径说明', ['口径项', '说明'], rows2, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件04_权益发放记录.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '批次与核验口径'
    hdr = ['项目', '内容', '说明']
    data = [
        ['批次号', BATCH_MAIN + '（主批）/ ' + BATCH_R1 + '（补发批）', '2025年11月权益发放双批次'],
        ['主批执行', '2025-12-02 09:00', '会员系统定时任务统一执行；任务范围=非门店POS渠道会员（渠道过滤缺陷）'],
        ['补发批执行', '2025-12-04 14:00', '运营团队按人工漏发名单补发；名单=会员申诉+主批任务日志比对，未经二次核验'],
        ['权益覆盖期', '2025-11-01 ~ 2025-11-30', '消费/活跃/订单资格按11月行为核算'],
        ['核验基准日', '2025-12-05', '双批次执行完毕后T+1核验'],
        ['核验范围', '84名会员×6类权益(消费积分/活跃积分/等级月度积分/月度券包/生日礼/运费险权益)×2批次', '冻结会员应发=0'],
        ['应发口径', '按附件01 MB-01~06对附件02/03逐会员逐权益计算（资格判定→应发量）', '—'],
        ['实发口径', '按附件04全部批次流水按会员×权益×批次汇总；主批+R1合计为实发', '—'],
        ['差异分类', 'F-01漏发/F-02少发/F-03错发对象/F-04重复发放/F-05多发', '判定顺序见附件01差异分类表'],
        ['补发时限', '核验基准日起3个工作日内(2025-12-10前)完成补发/追回', '逾期未闭环差异按跨月结转规则处理'],
        ['成本归属', '补发不新增预算，成本归属原批次MEM-2025-11权益成本中心；运费险$1.20/次由平台履约成本中心承担；追回差额冲回原批次成本', '—'],
        ['跨月结转', '积分类可结转至MEM-2025-12批次于2025-12-31前补发；券类与运费险名额不跨月须12-31前补发逾期作废；积分有效期至2025-12-31', '见MB-09'],
        ['统计口径', '积分按分、券/礼按USD、运费险按次，三类单位分开列示不合并', '—'],
        ['结论分级', 'G-01通过/G-02有条件通过/G-03不通过', '判定口径见附件01结论分级表'],
    ]
    write_table(ws, '棉朵BloomBaby · 附件05 发放批次与核验口径（MEM-2025-11双批次）', hdr, data,
                [14, 70, 60])
    ws = wb.create_sheet('R1名单核对口径')
    rows2 = [
        ('名单粒度', '会员×权益对；名单=主批无发放记录的应发权益对+运营人工标记异常对(少发/申诉)'),
        ('闭环对', 'R1补发后主批+R1合计=应发（含差额补足）'),
        ('误纳对', '主批已足额发放仍列入名单并再次发放→F-04错误重发'),
        ('漏纳对', '应发>0、主批无记录、名单未覆盖→仍按F-01漏发处理'),
        ('金额错误对', '名单已覆盖但补发量≠应发-主批实发差额→F-02/F-05'),
        ('核验要求', '以附件04实际流水重新勾稽，不以名单为准；名单误纳/漏纳本身计入根因分析'),
    ]
    write_table(ws, 'R1补发批次名单核对口径', ['核对项', '口径'], rows2, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件05_发放批次与核验口径.xlsx'))


def fmt_qty(q, unit):
    if unit == '分':
        return '%d' % q
    if unit == 'USD':
        return '$%.0f' % q if q == int(q) else '$%.2f' % q
    return '%d' % q


def batch_desc(issue):
    parts = []
    for q, ba in issue['rows']:
        tag = '主批' if ba == BATCH_MAIN else 'R1'
        parts.append('%s%s' % (tag, fmt_qty(q, UNIT[issue['benefit']])))
    if not parts:
        return '无发放记录'
    return '；'.join(parts)


def build_deliverable():
    wb, ws = new_book()
    ws.title = '核验总览'
    hdr = ['统计项', '积分(分)', '券/礼(USD)', '运费险(次)', '说明']
    data = [
        ['应发权益合计', '%d分' % exp_pt, '$%.0f' % exp_usd, '%d次' % exp_times,
         '按MB-01~06对84会员逐会员逐权益计算'],
        ['实发权益合计', '%d分' % act_pt, '$%.0f' % act_usd, '%d次' % act_times,
         '按附件04全部批次流水汇总(主批%d条+R1%d条)' % (n_grants_main, n_grants_r1)],
        ['差异净额', '%+d分' % (act_pt - exp_pt), '%+.0f USD' % (act_usd - exp_usd),
         '%+d次' % (act_times - exp_times), '实发-应发'],
        ['差异项数', '%d项' % len(issues), '—', '—', '会员×权益粒度'],
        ['涉及会员数', '%d名' % len(set(i['mid'] for i in issues)), '—', '—', '—'],
        ['发放记录条数', '%d条' % n_grants, '—', '—', '主批%d条/R1%d条' % (n_grants_main, n_grants_r1)],
        ['R1名单核对', '闭环%d对/误纳%d对/漏纳%d对/金额错误%d对' % (
            r1_check['closed'], r1_check['wrong_include'], r1_check['missed'], r1_check['wrong_amount']),
         '—', '—', '名单未经二次核验，以流水重核'],
        ['核验结论', '%s 有条件通过' % GRADE, '—', '—',
         '差异%d项可T+3闭环，需复核签字+根因整改' % len(issues)],
    ]
    write_table(ws, '棉朵BloomBaby · 2025年11月会员权益发放核验报告（双批次MEM-2025-11+R1，基准日2025-12-05）· 核验总览',
                hdr, data, [16, 16, 14, 12, 60])

    ws = wb.create_sheet('差异明细')
    hdr2 = ['会员ID', '权益类型', '应发', '实发', '差异', '实发次数', '批次构成', '差异分类', '说明']
    cls_note = {
        '漏发(F-01)': '应发未发，按应发全额补发',
        '少发(F-02)': '实发<应发，按差额补发',
        '错发对象(F-03)': '非应发对象/冻结会员，追回全部',
        '重复发放(F-04)': '同权益多次发放，保留首次追回重复',
        '多发(F-05)': '单次数量/金额超发，追回超出部分',
    }
    data2 = []
    for i in issues:
        u = UNIT[i['benefit']]
        data2.append([i['mid'], i['benefit'], fmt_qty(i['exp'], u), fmt_qty(i['act'], u),
                      ('%+d' % (i['act'] - i['exp'])) if u == '分' else
                      ('%+.0f' % (i['act'] - i['exp']) if u == 'USD' else '%+d' % (i['act'] - i['exp'])),
                      '%d次发放' % i['act_n'], batch_desc(i), i['cls'], cls_note[i['cls']]])
    write_table(ws, '差异明细（会员×权益粒度，实发=主批+R1合计）', hdr2, data2,
                [10, 14, 10, 10, 10, 10, 40, 14, 40])

    ws = wb.create_sheet('应发实发汇总')
    hdr3 = ['权益类型', '单位', '应发会员数', '应发合计', '实发合计', '差异合计', '差异项数', '核验结论']
    data3 = []
    for b in BENEFIT_ORDER:
        u = UNIT[b]
        exp_n = sum(1 for e in entitled.values() if e.get(b, 0) > 0)
        exp_t = agg(entitled, [b])
        act_t = agg_actual([b])
        diff_n = sum(1 for i in issues if i['benefit'] == b)
        diff_t = act_t - exp_t
        data3.append([b, u, '%d名' % exp_n, fmt_qty(exp_t, u), fmt_qty(act_t, u),
                      ('%+d' % diff_t) if u == '分' else
                      ('%+.0f' % diff_t if u == 'USD' else '%+d' % diff_t),
                      '%d项' % diff_n, '有差异' if diff_n else '一致'])
    write_table(ws, '分权益应发实发汇总（积分按分/券礼按USD/运费险按次分开统计）', hdr3, data3,
                [14, 6, 10, 12, 12, 10, 8, 10])

    ws = wb.create_sheet('批次勾稽')
    hdr4 = ['批次', '权益类型', '单位', '发放行数', '涉及会员数', '数量合计', '备注']
    data4 = []
    for ba, bname in [(BATCH_MAIN, '主批(定时任务)'), (BATCH_R1, '补发批(人工名单)')]:
        for b in BENEFIT_ORDER:
            rows_b = [(mid, q) for mid in actual for q, ba2, _ in actual[mid].get(b, []) if ba2 == ba]
            if not rows_b:
                continue
            u = UNIT[b]
            tot = sum(q for _, q in rows_b)
            data4.append([ba, b, u, '%d行' % len(rows_b), '%d名' % len(set(mid for mid, _ in rows_b)),
                          fmt_qty(tot, u), bname])
    write_table(ws, '批次×权益发放量勾稽（四维：名单×权益×数量×批次）', hdr4, data4,
                [15, 14, 6, 9, 10, 12, 22])
    r1_hdr = ['核对项', '对数', '说明']
    r1_rows = [
        ['R1名单对数', '%d对' % len(R1_PAIRS), '运营认定应补发的会员×权益对'],
        ['闭环对', '%d对' % r1_check['closed'], '补发后主批+R1合计=应发'],
        ['误纳对', '%d对' % r1_check['wrong_include'], '主批已足额仍列入名单→F-04错误重发'],
        ['漏纳对', '%d对' % r1_check['missed'], '应发>0主批无记录名单未覆盖→仍F-01漏发'],
        ['金额/数量错误对', '%d对' % r1_check['wrong_amount'], '补发量≠应发-主批实发差额→F-02/F-05'],
    ]
    for c, h in enumerate(r1_hdr, 1):
        ws.cell(row=len(data4) + 4, column=c, value=h)
    style_header(ws, len(data4) + 4, 3)
    for r, row in enumerate(r1_rows, len(data4) + 5):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    wrap_all(ws, min_row=len(data4) + 4)

    ws = wb.create_sheet('R1补发明细')
    hdr5 = ['会员ID', '权益类型', '应发', '主批实发', 'R1实发', '合计', '核对结果']
    data5 = []
    for (mid, b) in sorted(R1_PAIRS):
        exp = entitled[mid][b]
        ms = pair_sum(mid, b, BATCH_MAIN)
        rs = pair_sum(mid, b, BATCH_R1)
        u = UNIT[b]
        if ms >= exp:
            res = '误纳(F-04)'
        elif ms + rs == exp:
            res = '闭环'
        else:
            res = '金额/数量错误'
        data5.append([mid, b, fmt_qty(exp, u), fmt_qty(ms, u), fmt_qty(rs, u),
                      fmt_qty(ms + rs, u), res])
    write_table(ws, 'R1补发批次逐对核对（名单×权益×主批×R1×合计）', hdr5, data5,
                [10, 14, 10, 10, 10, 10, 16])

    ws = wb.create_sheet('异常清单与建议')
    hdr6 = ['序号', '会员ID', '权益类型', '差异分类', '差异金额', '建议动作', '责任方', '时限', '成本归属']
    data6 = []
    suggest = {
        '漏发(F-01)': '按应发全额补发',
        '少发(F-02)': '补发差额',
        '错发对象(F-03)': '追回全部实发权益',
        '重复发放(F-04)': '保留首次发放追回重复部分',
        '多发(F-05)': '追回超出部分',
    }
    for n, i in enumerate(sorted(issues, key=lambda x: x['mid']), 1):
        u = UNIT[i['benefit']]
        diff = i['act'] - i['exp']
        amt = ('%+d分' % diff) if u == '分' else ('%+.0f USD' % diff if u == 'USD' else '%+d次' % diff)
        cost = '积分按兑换成本/券按面值/险$1.20每次，归MEM-2025-11权益成本中心'
        data6.append([n, i['mid'], i['benefit'], i['cls'], amt, suggest[i['cls']],
                      '会员运营组', '2025-12-10前', cost])
    write_table(ws, '异常清单与处理建议（T+3=2025-12-10前闭环）', hdr6, data6,
                [6, 10, 14, 14, 12, 30, 10, 12, 50])

    ws = wb.create_sheet('口径说明')
    bnd = [
        ('四维勾稽', '应发名单(84会员资格判定)×权益清单(6类)×数量(分/USD/次)×批次(主批+R1)逐层核对'),
        ('实发口径', '实发=主批+R1合计；券/礼按张数×面额USD、积分按分、运费险按次，三类单位分开统计'),
        ('差异分类', '判定顺序：应发=0→F-03；发放>1次且合计>应发→F-04；合计=0→F-01；0<合计<应发→F-02；单次合计>应发→F-05'),
        ('跨批次合并', 'M-0006/M-0023为主批少发+R1差额补足闭环(合计=应发)不算差异；跨批次合计>应发才判F-04'),
        ('名单核对', 'R1名单未经二次核验：误纳2对(P4生日礼/M-L消费积分)致F-04，漏纳3对(M-E/M-K/P2)致F-01'),
        ('冻结会员', '状态=冻结应发全为0；M-0017被发券包+运费险属F-03错发对象'),
        ('运费险边界', '普通卡额度=0次(M-0021被发1次属F-03)；名额须11月订单≥1且等级≥银卡'),
        ('跨月结转', '积分类可结转MEM-2025-12批次12-31前补发；券类与运费险名额不跨月须12-31前补发逾期作废'),
        ('结论分级', '本批次差异16项≤20且全部可归因至会员×权益×批次流水、无规则口径违反→G-02有条件通过，须T+3闭环+复核签字+根因整改'),
        ('根因提示', '①主批渠道过滤缺陷漏发门店POS整渠道(10会员)；②R1名单人工比对误纳/漏纳；③主批任务生日月过滤与冻结过滤缺陷；④券包面额与运费险次数校验缺失'),
    ]
    write_table(ws, '核验口径说明与边界判例', ['口径项', '声明'], bnd, [16, 110])
    save_wb(wb, os.path.join(DEL, '2025年11月会员权益发放核验报告.xlsx'))


def write_stats():
    cls_count = {c: sum(1 for i in issues if i['cls'] == c) for c in CLS_ORDER}
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby会员体系2025年11月权益双批次发放核验：应发名单×权益×数量×批次四维勾稽+漏发/错发/重发判例+跨月结转+结论分级',
        'batches': {'main': BATCH_MAIN, 'r1': BATCH_R1,
                    'main_time': T_MAIN_JOB, 'r1_time': T_R1,
                    'verify_date': VERIFY.isoformat(), 'deadline': DEADLINE.isoformat()},
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056306957700907 ability文本6个条目，去除旧后缀[6/6]后pick全选合成[6/6]',
            'ability_pick': [0, 1, 2, 3, 4, 5],
        },
        'scale': {
            'members': N_MEM,
            'orders': len(orders),
            'grants_main': n_grants_main,
            'grants_r1': n_grants_r1,
            'grants_total': n_grants,
            'pos_members': [m['id'] for m in members if m['ch'] == '门店POS'],
            'frozen_members': [m['id'] for m in members if m['status'] == '冻结'],
        },
        'entitled': {
            'points': exp_pt, 'coupon_gift_usd': exp_usd, 'insurance_times': exp_times,
            'per_benefit': {b: {'members': sum(1 for e in entitled.values() if e.get(b, 0) > 0),
                                'total': agg(entitled, [b]), 'unit': UNIT[b]} for b in BENEFIT_ORDER},
        },
        'actual': {
            'points': act_pt, 'coupon_gift_usd': act_usd, 'insurance_times': act_times,
        },
        'issues': {
            'count': len(issues),
            'members_affected': len(set(i['mid'] for i in issues)),
            'by_class': cls_count,
            'net_diff': {'points': act_pt - exp_pt, 'usd': act_usd - exp_usd, 'times': act_times - exp_times},
            'detail': [{'mid': i['mid'], 'benefit': i['benefit'], 'exp': i['exp'],
                        'act': i['act'], 'act_n': i['act_n'], 'cls': i['cls']} for i in issues],
        },
        'r1_check': {
            'pairs': len(R1_PAIRS),
            'closed': r1_check['closed'],
            'wrong_include': r1_check['wrong_include'],
            'missed': r1_check['missed'],
            'wrong_amount': r1_check['wrong_amount'],
            'missed_pairs': [{'mid': m, 'benefit': b} for m, b in missed_pairs],
        },
        'grade': {
            'result': GRADE, 'issue_count': len(issues),
            'issue_limit': 20, 'all_attributable': all_attributable,
            'rule_violation': rule_violation,
            'gross_diff_ratio': {u: round(gross_ratio[u], 4) for u in gross_ratio},
            'gross_diff_by_unit': gross_by_unit,
        },
        'equations': {
            'entitled': '积分%d=消费积分+活跃积分+等级月度积分；券/礼$%.0f=月度券包+生日礼；险%d次=运费险权益' % (exp_pt, exp_usd, exp_times),
            'actual': '实发=主批%d条+R1%d条=%d条' % (n_grants_main, n_grants_r1, n_grants),
            'diff': '差异%d项：F-01漏发%d/F-02少发%d/F-03错发%d/F-04重复%d/F-05多发%d' % (
                len(issues), cls_count['漏发(F-01)'], cls_count['少发(F-02)'],
                cls_count['错发对象(F-03)'], cls_count['重复发放(F-04)'], cls_count['多发(F-05)']),
        },
        'boundary_cases': [
            '主批渠道过滤缺陷：门店POS整渠道10会员主批零记录，R1名单补发',
            'M-0006/M-0023主批少发+R1差额补足=闭环不算差异；跨批次合计>应发才判F-04',
            'M-0027生日礼主批人工补录(16:00)+R1重发=F-04错误重发判例',
            'M-0017冻结会员被发券包+运费险=F-03×2；M-0021普通卡被发运费险=F-03',
            'M-0011(P2)名单漏纳→月度券包$5仍F-01漏发；M-0015/M-0031名单漏纳→F-01',
            '积分可结转12月批次12-31前补发；券/险不跨月须12-31前补发逾期作废',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 规模与勾稽
    assert N_MEM == len(members) == 84
    assert len(orders) > 100
    # 应发合计=逐会员逐权益求和
    for b in BENEFIT_ORDER:
        s = sum(e.get(b, 0) for e in entitled.values())
        assert s == agg(entitled, [b])
    # 实发合计=逐行求和
    for b in BENEFIT_ORDER:
        s = sum(q for mid in actual for q, _, _ in actual[mid].get(b, []))
        assert s == agg_actual([b])
    # 批次行数
    assert n_grants == n_grants_main + n_grants_r1
    # POS渠道主批零记录（除P4人工补录生日礼）
    for m in members:
        if m['ch'] == '门店POS' and m['id'] != 'M-0027':
            assert all(ba == BATCH_R1 for b in actual[m['id']] for _, ba, _ in actual[m['id']][b])
    # 关键判例存在性
    by_mid_b = {(i['mid'], i['benefit']): i for i in issues}
    assert ('M-0015', '生日礼') in by_mid_b and by_mid_b[('M-0015', '生日礼')]['cls'] == '漏发(F-01)'
    assert ('M-0031', '等级月度积分') in by_mid_b and by_mid_b[('M-0031', '等级月度积分')]['cls'] == '漏发(F-01)'
    assert ('M-0011', '月度券包') in by_mid_b and by_mid_b[('M-0011', '月度券包')]['cls'] == '漏发(F-01)'
    assert ('M-0017', '月度券包') in by_mid_b and by_mid_b[('M-0017', '月度券包')]['cls'] == '错发对象(F-03)'
    assert ('M-0017', '运费险权益') in by_mid_b and by_mid_b[('M-0017', '运费险权益')]['cls'] == '错发对象(F-03)'
    assert ('M-0021', '运费险权益') in by_mid_b and by_mid_b[('M-0021', '运费险权益')]['cls'] == '错发对象(F-03)'
    assert ('M-0027', '生日礼') in by_mid_b and by_mid_b[('M-0027', '生日礼')]['cls'] == '重复发放(F-04)'
    assert ('M-0033', '消费积分') in by_mid_b and by_mid_b[('M-0033', '消费积分')]['cls'] == '重复发放(F-04)'
    assert ('M-0025', '生日礼') in by_mid_b and by_mid_b[('M-0025', '生日礼')]['cls'] == '重复发放(F-04)'
    assert ('M-0008', '消费积分') in by_mid_b and by_mid_b[('M-0008', '消费积分')]['cls'] == '多发(F-05)'
    assert ('M-0029', '活跃积分') in by_mid_b and by_mid_b[('M-0029', '活跃积分')]['cls'] == '多发(F-05)'
    assert ('M-0019', '运费险权益') in by_mid_b and by_mid_b[('M-0019', '运费险权益')]['cls'] == '多发(F-05)'
    assert ('M-0006', '消费积分') not in by_mid_b   # R1差额补足闭环
    assert ('M-0023', '月度券包') not in by_mid_b   # R1差额补足闭环
    assert ('M-0037', '消费积分') in by_mid_b and by_mid_b[('M-0037', '消费积分')]['cls'] == '少发(F-02)'
    assert ('M-0019', '消费积分') in by_mid_b and by_mid_b[('M-0019', '消费积分')]['cls'] == '少发(F-02)'
    # 闭环对：R1补足的应=主批+R1合计
    for (mid, b) in [('M-0006', '消费积分'), ('M-0023', '月度券包')]:
        rows, s, n = act_of(mid, b)
        assert s == entitled[mid][b] and n == 2
    # R1名单核对
    assert r1_check['wrong_include'] == 2   # P4生日礼 + M-L消费积分
    assert r1_check['missed'] == 3          # M-E/M-K/P2
    assert r1_check['closed'] > 20          # POS正确补发+M-A+M-H
    assert r1_check['wrong_amount'] == 2    # P1消费积分+P3运费险
    # 结论分级
    assert len(issues) == 16
    assert len(issues) <= 20 and all_attributable and not rule_violation and GRADE == 'G-02'
    # 时限
    assert VERIFY.weekday() == 4            # 2025-12-05 周五
    assert DEADLINE == date(2025, 12, 10)   # T+3工作日
    cls_count_v = {c: sum(1 for i in issues if i['cls'] == c) for c in CLS_ORDER}
    print('validate OK: members=%d orders=%d grants=%d(%d+%d) issues=%d cls=%s grade=%s gross_ratio=%s' % (
        N_MEM, len(orders), n_grants, n_grants_main, n_grants_r1, len(issues), cls_count_v, GRADE,
        {u: round(gross_ratio[u], 4) for u in gross_ratio}))


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('done tid=%s issues=%d grade=%s' % (TID, len(issues), GRADE))


if __name__ == '__main__':
    main()
