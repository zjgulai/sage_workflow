#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037497003101995 门店促销执行工作流 > 监控门店促销执行（P1，meta_hit=true）
场景：棉朵BloomBaby「棉朵之家」5店「鲜度焕新周」临期清仓促销执行监控。
  与同 s3 姊妹题（年货节陈列/话术/赠品/价签四项合规检查）差异：
  - 主线=批次效期×折扣梯度执行复核：剩余效期 d<30→5折 / d<15→3折 / d<7→1折，
    d<0 禁售须下架报损；实收价与梯度要求一致性核查（欠折/超折/误折/未入池）；
  - 库存水位消化进度联动：应消化率=已过天数÷可售天数，实际消化率低于应消化
    分级黄牌/红牌，联动处置=提前执行下一档/调拨/到期报损预案；
  - 监控办法 MON-01~08（效期分档/价格一致/偏差定级/消化联动/过期红线/
    入池完整/价签时效/评级整改）。
输入：附件01方案摘要、附件02批次效期台账（效期<45天全量28行）、
  附件03折扣梯度价格表（10 SKU）、附件04批次执行明细（POS实收/价签/进销存）、
  附件05监控办法+异常事件台账（EV-01~14原始记录）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本按规则实际计算，保证可复算。
"""
import json, os, sys
from datetime import date
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037497003101995")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

MON_DATE = date(2025, 12, 14)          # 监控基准日
START = date(2025, 12, 8)              # 活动开始
END = date(2025, 12, 21)               # 活动结束（14天）
ELAPSED = (MON_DATE - START).days + 1  # 已过天数=7
TOL = 0.5                              # 价格一致容差（元）
RED_LINE = 0.6                         # 消化红线：实际<0.6×应消化→红牌

D = lambda s: date(*map(int, s.split('-')))

STORES = {'SH': ('上海月星店', '华东'), 'CD': ('成都悠方店', '西南'),
          'HZ': ('杭州西溪店', '华东'), 'BJ': ('北京蓝色港湾店', '华北'),
          'GZ': ('广州天河店', '华南')}

# SKU 主数据：sku -> (品名, 规格, 吊牌价)
SKUS = {
    'RM-01': ('婴儿营养米粉', '450g/盒', 68.0),
    'SN-02': ('宝宝磨牙饼干', '120g/盒', 32.0),
    'PC-03': ('果泥吸吸袋', '90g/袋', 12.8),
    'FM-04': ('较大婴儿配方奶粉2段', '800g/罐', 268.0),
    'LC-05': ('儿童乳酸菌饮品', '100ml×4/排', 45.0),
    'YG-06': ('孕产妇营养粉', '600g/罐', 158.0),
    'WJ-07': ('婴儿手口湿巾', '80抽/包', 18.0),
    'SK-08': ('婴儿洗发沐浴露', '500ml/瓶', 56.0),
    'YF-09': ('婴幼儿鳕鱼肝油滴剂', '60ml/瓶', 88.0),
    'PB-10': ('儿童水果条', '20g×10/盒', 24.0),
}
GRAD = {'T1': 0.5, 'T2': 0.3, 'T3': 0.1}
TNAME = {'T1': '5折', 'T2': '3折', 'T3': '1折'}


def tier_of(d):
    """MON-01 效期分档：d<0禁售；0~6→T3(1折)；7~14→T2(3折)；15~29→T1(5折)；≥30不入池。"""
    if d < 0: return '禁售'
    if d <= 6: return 'T3'
    if d <= 14: return 'T2'
    if d <= 29: return 'T1'
    return '不入池'


def req_price(sku, tier):
    return round(SKUS[sku][2] * GRAD[tier], 1)


# ============ 批次效期台账（附件02/04 底表，28行） ============
# init=12-08入池盘点期初, sold=12-08~14累计售出, today=其中12-14当日售出,
# spoil=已报损, rem=期末剩余, pos=POS实收均价, tagp=货架价签价, pooled=台账入池标记
BATCHES = [
    # ---- SH 上海月星店 ----
    dict(st='SH', sku='FM-04', lot='L-F2603', exp='2025-12-26', pooled=True,  init=40,  sold=26, today=0, spoil=0,  rem=14, pos=80.4, tagp=80.4, status='在售'),
    dict(st='SH', sku='PC-03', lot='L-P1102', exp='2025-12-18', pooled=True,  init=120, sold=95, today=0, spoil=0,  rem=25, pos=1.3,  tagp=1.3,  status='在售'),
    dict(st='SH', sku='RM-01', lot='L-R0902', exp='2026-01-06', pooled=True,  init=60,  sold=12, today=0, spoil=0,  rem=48, pos=34.0, tagp=34.0, status='在售'),
    dict(st='SH', sku='SN-02', lot='L-S0707', exp='2025-12-21', pooled=True,  init=50,  sold=18, today=0, spoil=0,  rem=32, pos=15.9, tagp=15.9, status='在售'),
    dict(st='SH', sku='YG-06', lot='L-Y1120', exp='2026-01-08', pooled=True,  init=24,  sold=8,  today=0, spoil=0,  rem=16, pos=79.0, tagp=79.0, status='在售'),
    # ---- CD 成都悠方店 ----
    dict(st='CD', sku='FM-04', lot='L-F2610', exp='2025-12-30', pooled=True,  init=36,  sold=22, today=0, spoil=0,  rem=14, pos=134.0, tagp=134.0, status='在售'),
    dict(st='CD', sku='YF-09', lot='L-YF2201', exp='2025-12-22', pooled=True, init=48,  sold=30, today=0, spoil=0,  rem=18, pos=26.4, tagp=26.4, status='在售'),
    dict(st='CD', sku='LC-05', lot='L-L1708', exp='2025-12-17', pooled=True,  init=80,  sold=72, today=0, spoil=0,  rem=8,  pos=4.5,  tagp=4.5,  status='在售'),
    dict(st='CD', sku='WJ-07', lot='L-W0110', exp='2026-01-10', pooled=True,  init=100, sold=30, today=0, spoil=0,  rem=70, pos=9.0,  tagp=9.0,  status='在售'),
    dict(st='CD', sku='RM-01', lot='L-R0915', exp='2025-12-24', pooled=True,  init=42,  sold=20, today=0, spoil=0,  rem=22, pos=20.4, tagp=20.4, status='在售'),
    dict(st='CD', sku='PB-10', lot='L-PB0115', exp='2026-01-15', pooled=False, init=40, sold=0,  today=0, spoil=0,  rem=40, pos=None, tagp=24.0, status='原价在售'),
    # ---- HZ 杭州西溪店 ----
    dict(st='HZ', sku='PB-10', lot='L-PB0915', exp='2025-12-20', pooled=True, init=90,  sold=20, today=0, spoil=0,  rem=70, pos=7.2,  tagp=7.2,  status='在售'),
    dict(st='HZ', sku='SK-08', lot='L-SK0803', exp='2026-01-03', pooled=True, init=45,  sold=16, today=0, spoil=0,  rem=29, pos=28.0, tagp=28.0, status='在售'),
    dict(st='HZ', sku='PC-03', lot='L-P1110', exp='2025-12-16', pooled=True,  init=60,  sold=49, today=0, spoil=0,  rem=11, pos=1.3,  tagp=1.3,  status='在售'),
    dict(st='HZ', sku='RM-01', lot='L-R0921', exp='2025-12-28', pooled=True,  init=55,  sold=24, today=0, spoil=0,  rem=31, pos=20.4, tagp=20.4, status='在售'),
    dict(st='HZ', sku='WJ-07', lot='L-W1226', exp='2025-12-26', pooled=False, init=40,  sold=3,  today=0, spoil=0,  rem=37, pos=18.0, tagp=18.0, status='原价在售'),
    # ---- BJ 北京蓝色港湾店 ----
    dict(st='BJ', sku='LC-05', lot='L-L1206', exp='2025-12-13', pooled=True,  init=60,  sold=48, today=3, spoil=0,  rem=12, pos=4.5,  tagp=4.5,  status='在售'),
    dict(st='BJ', sku='FM-04', lot='L-F2508', exp='2025-12-25', pooled=True,  init=30,  sold=8,  today=0, spoil=0,  rem=22, pos=80.4, tagp=80.4, status='在售'),
    dict(st='BJ', sku='YG-06', lot='L-Y1125', exp='2026-01-12', pooled=True,  init=24,  sold=9,  today=0, spoil=0,  rem=15, pos=79.0, tagp=79.0, status='在售'),
    dict(st='BJ', sku='WJ-07', lot='L-W1228', exp='2025-12-28', pooled=True,  init=70,  sold=35, today=0, spoil=0,  rem=35, pos=5.4,  tagp=5.4,  status='在售'),
    dict(st='BJ', sku='SN-02', lot='L-S0104', exp='2026-01-04', pooled=True,  init=44,  sold=13, today=0, spoil=0,  rem=31, pos=16.0, tagp=16.0, status='在售'),
    dict(st='BJ', sku='SK-08', lot='L-SK0118', exp='2026-01-18', pooled=True, init=30,  sold=7,  today=0, spoil=0,  rem=23, pos=28.0, tagp=28.0, status='在售'),
    # ---- GZ 广州天河店 ----
    dict(st='GZ', sku='YF-09', lot='L-YF1023', exp='2025-12-23', pooled=True, init=52,  sold=30, today=0, spoil=0,  rem=22, pos=15.0, tagp=26.4, status='在售'),
    dict(st='GZ', sku='PC-03', lot='L-P1219', exp='2025-12-19', pooled=True,  init=110, sold=88, today=0, spoil=0,  rem=22, pos=1.3,  tagp=3.8,  status='在售'),
    dict(st='GZ', sku='RM-01', lot='L-R0108', exp='2026-01-08', pooled=True,  init=48,  sold=10, today=0, spoil=0,  rem=38, pos=34.0, tagp=34.0, status='在售'),
    dict(st='GZ', sku='SN-02', lot='L-S1227', exp='2025-12-27', pooled=True,  init=64,  sold=30, today=0, spoil=0,  rem=34, pos=9.6,  tagp=9.6,  status='在售'),
    dict(st='GZ', sku='FM-04', lot='L-F0102', exp='2026-01-02', pooled=True,  init=28,  sold=9,  today=0, spoil=0,  rem=19, pos=134.0, tagp=134.0, status='在售'),
    dict(st='GZ', sku='LC-05', lot='L-L1205', exp='2025-12-12', pooled=True,  init=38,  sold=18, today=0, spoil=20, rem=0,  pos=4.5,  tagp=None, status='已报损',
         note='12-13到期日打烊未售完20瓶，已按流程下架报损'),
]

# 派生字段
for b in BATCHES:
    b['d'] = (D(b['exp']) - MON_DATE).days
    b['tier'] = tier_of(b['d'])
    b['req'] = req_price(b['sku'], b['tier']) if b['tier'] in GRAD else None
    b['name'] = SKUS[b['sku']][0]


def price_verdict(b):
    """MON-02/03/05/06 价格与状态核查 -> (判定, 级别, 说明)"""
    d = b['d']
    if b['status'] == '已报损':
        return ('已报损', '—', f'到期下架报损{b["spoil"]}件，处置合规')
    if not b['pooled']:
        if 0 <= d < 30:
            return ('未入池', '严重', f'效期d={d}应入池{b["tier"]}({TNAME[b["tier"]]}={b["req"]}元)，台账未入池按原价{SKUS[b["sku"]][2]}元在售{b["sold"]}件')
        return ('正确排除', '—', f'效期d={d}≥30未临期，不属清仓范围')
    if d < 0:
        return ('过期禁售', '严重', f'到期日{b["exp"]}已过期{-d}天，基准日仍成交{b["today"]}笔且货架陈列{b["rem"]}件')
    if d >= 30:
        return ('误折', '一般', f'效期d={d}≥30非临期品，误入池并执行折扣实收{b["pos"]}元（吊牌{SKUS[b["sku"]][2]}元）')
    dev = round(b['pos'] - b['req'], 2)
    if abs(dev) <= TOL:
        v = '合规' if b['tagp'] == b['pos'] else '价签不一致'
        if v == '价签不一致':
            return ('价签不一致', '一般', f'POS实收{b["pos"]}元=应执行价合规，但货架价签{b["tagp"]}元未同步更换')
        return ('合规', '—', f'实收{b["pos"]}元=应执行{b["tier"]}价{b["req"]}元')
    if dev > TOL:
        sev = '严重' if d <= 6 else '一般'
        return ('欠折', sev, f'实收{b["pos"]}元高于应执行{b["tier"]}价{b["req"]}元（偏差+{dev}元/件）')
    sev = '严重' if b['pos'] < round(b['req'] * 0.7, 2) else '一般'
    return ('超折', sev, f'实收{b["pos"]}元低于应执行{b["tier"]}价{b["req"]}元（偏差{dev}元/件，审批线{round(b["req"]*0.7,2)}元）')


def digest_verdict(b):
    """MON-04 消化水位：应消化率=已过÷(已过+d)；达标/黄牌(实际<应)/红牌(实际<0.6×应)"""
    d = b['d']
    if not b['pooled'] or d < 0 or d >= 30 or b['status'] == '已报损':
        return (None, None, '不适用')
    req_rate = ELAPSED / (ELAPSED + d)
    act = b['sold'] / b['init']
    if act < req_rate * RED_LINE:
        return (req_rate, act, '红牌')
    if act < req_rate:
        return (req_rate, act, '黄牌')
    return (req_rate, act, '达标')


def digest_action(b, level):
    """MON-04 联动处置"""
    if level == '黄牌':
        nxt = {'T1': 'T2', 'T2': 'T3', 'T3': None}[b['tier']]
        if nxt:
            return f'黄牌：12-15起提前执行{TNAME[nxt]}={req_price(b["sku"], nxt)}元，48h内消化率追平'
        return '黄牌：已是1折，启动同城即时零售调拨+到期前内购/报损预案'
    if level == '红牌':
        nxt = {'T1': 'T2', 'T2': 'T3', 'T3': None}[b['tier']]
        act = f'即日降档执行{TNAME[nxt]}={req_price(b["sku"], nxt)}元' if nxt else '已处1折档'
        return f'红牌：{act}+同城即时零售调拨+到期日{b["exp"]}前未清{b["rem"]}件报损预案'
    return '—'


# 计算全部批次
for b in BATCHES:
    b['pv'] = price_verdict(b)
    rr, act, lv = digest_verdict(b)
    b['req_rate'], b['act_rate'], b['dg'] = rr, act, lv
    b['dg_action'] = digest_action(b, lv) if lv in ('黄牌', '红牌') else '—'

# ============ 异常事件台账（附件05 sheet2 原始记录 EV-01~14） ============
EVENTS = [
    ('EV-01', 'SH', 'SN-02', 'L-S0707', '价格偏差', 'POS日结均价15.9元，当日批次档位T2应执行9.6元', 'POS日结比对', '2025-12-14 22:10'),
    ('EV-02', 'HZ', 'PB-10', 'L-PB0915', '价格偏差', '实收7.2元（按3折执行），批次剩余效期d=6应执行T3档1折=2.4元', 'POS日结比对', '2025-12-14 22:12'),
    ('EV-03', 'GZ', 'YF-09', 'L-YF1023', '价格偏差', '实收15.0元低于应执行T2价26.4元（低于审批线18.48元），查无加速清仓审批记录', 'POS日结比对', '2025-12-14 22:15'),
    ('EV-04', 'BJ', 'LC-05', 'L-L1206', '食安红线', '批次到期日2025-12-13已过期（d=-1），12-14仍成交3笔4.5元/件，货架盘点陈列12瓶', '食安巡检告警', '2025-12-14 21:40'),
    ('EV-05', 'HZ', 'WJ-07', 'L-W1226', '入池完整性', '效期2025-12-26（d=12）台账入池标记=否，原价18.0元在售已售3件', '门店盘点上报', '2025-12-14 20:05'),
    ('EV-06', 'BJ', 'SK-08', 'L-SK0118', '入池完整性', '效期2026-01-18（d=35）未临期，台账误入池标记=是并执行5折28.0元售出7件', 'POS日结比对', '2025-12-14 22:08'),
    ('EV-07', 'GZ', 'PC-03', 'L-P1219', '价签一致性', '货架价签3.8元（旧T2档未更换），POS实收1.3元（T3档正确）', '价签巡检', '2025-12-14 16:30'),
    ('EV-08', 'GZ', '—', '—', '报送时效', '门店批次盘点表12-14于22:35报送，超过22:00截止时限', '系统报送日志', '2025-12-14 22:35'),
    ('EV-09', 'SH', 'RM-01', 'L-R0902', '消化预警', '实际消化率20.0%低于应消化率23.3%', '系统水位预警', '2025-12-14 21:00'),
    ('EV-10', 'BJ', 'FM-04', 'L-F2508', '消化预警', '实际消化率26.7%低于应消化率38.9%', '系统水位预警', '2025-12-14 21:00'),
    ('EV-11', 'HZ', 'PB-10', 'L-PB0915', '消化预警', '实际消化率22.2%低于红牌线32.3%（0.6×应消化53.8%）', '系统水位预警', '2025-12-14 21:00'),
    ('EV-12', 'GZ', 'RM-01', 'L-R0108', '消化预警', '实际消化率20.8%低于应消化率21.9%', '系统水位预警', '2025-12-14 21:00'),
    ('EV-13', 'SH', 'SN-02', 'L-S0707', '消化预警', '实际消化率36.0%低于应消化率50.0%', '系统水位预警', '2025-12-14 21:00'),
    ('EV-14', 'CD', '—', '—', '正向记录', '全店5个入池批次执行合规、报送及时；PB-10批次d=32未到期正确排除未入池', '监控复核', '2025-12-14 22:20'),
]

# ============ 汇总计算 ============
sev_count = defaultdict(lambda: defaultdict(int))   # st -> 严重/一般 -> n
warn_count = defaultdict(lambda: defaultdict(int))  # st -> 黄牌/红牌 -> n
ok_count = defaultdict(int)
for b in BATCHES:
    v, sev, _ = b['pv']
    if sev in ('严重', '一般'):
        sev_count[b['st']][sev] += 1
    if v == '合规':
        ok_count[b['st']] += 1
    if b['dg'] in ('黄牌', '红牌'):
        warn_count[b['st']][b['dg']] += 1
# 事件级一般异常（报送时效 EV-08 计入门店一般异常）
for e in EVENTS:
    if e[4] == '报送时效':
        sev_count[e[1]]['一般'] += 1

def rate_store(st):
    """MON-08：优=零异常零预警；良=无严重且无红牌；差=有严重或红牌"""
    if sev_count[st]['严重'] == 0 and sev_count[st]['一般'] == 0 \
            and warn_count[st]['黄牌'] == 0 and warn_count[st]['红牌'] == 0:
        return '优'
    if sev_count[st]['严重'] == 0 and warn_count[st]['红牌'] == 0:
        return '良'
    return '差'

RATING = {st: rate_store(st) for st in STORES}

print('=== 批次核查 ===')
for b in BATCHES:
    print(f"  {b['st']} {b['sku']} {b['lot']} exp={b['exp']} d={b['d']:>3} tier={b['tier']:>3} "
          f"req={b['req']} pos={b['pos']} -> {b['pv'][0]}({b['pv'][1]}) | "
          f"消化={b['act_rate'] and round(b['act_rate']*100,1)}% 应={b['req_rate'] and round(b['req_rate']*100,1)}% {b['dg']}")
print('=== 门店汇总 ===')
for st in STORES:
    n_ledger = sum(1 for b in BATCHES if b['st'] == st)
    print(f"  {st} {STORES[st][0]}: 台账{n_ledger} 合规{ok_count[st]} "
          f"严重{sev_count[st]['严重']} 一般{sev_count[st]['一般']} "
          f"黄{warn_count[st]['黄牌']} 红{warn_count[st]['红牌']} -> {RATING[st]}")

# 退差与损失核算
def refund(b):
    return round((b['pos'] - b['req']) * b['sold'], 1)

b_sn02 = next(b for b in BATCHES if b['st'] == 'SH' and b['sku'] == 'SN-02')
b_pb10 = next(b for b in BATCHES if b['st'] == 'HZ' and b['sku'] == 'PB-10')
b_yf09 = next(b for b in BATCHES if b['st'] == 'GZ' and b['sku'] == 'YF-09')
b_sk08 = next(b for b in BATCHES if b['st'] == 'BJ' and b['sku'] == 'SK-08')
REFUND_SN = refund(b_sn02)   # 欠折退差（实收-应执行）×已售
REFUND_PB = refund(b_pb10)
LOSS_YF = round((b_yf09['req'] - b_yf09['pos']) * b_yf09['sold'], 1)          # 超折损失
LOSS_SK = round((SKUS['SK-08'][2] - b_sk08['pos']) * b_sk08['sold'], 1)       # 误折损失=吊牌-实收
print(f'退差 SN-02={REFUND_SN} PB-10={REFUND_PB} | 损失 YF-09={LOSS_YF} SK-08={LOSS_SK}')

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

# ---- 附件01 临期清仓促销方案摘要 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '方案要点'
rows = [
    ['活动名称', '「鲜度焕新周」临期商品清仓促销'],
    ['活动时段', '2025-12-08~2025-12-21（14天），每日营业时段内执行'],
    ['监控基准日', '2025-12-14（活动第7天，中期执行复核）'],
    ['适用门店', '棉朵之家5家直营店：SH上海月星店（华东）、CD成都悠方店（西南）、HZ杭州西溪店（华东）、BJ北京蓝色港湾店（华北）、GZ广州天河店（华南）'],
    ['适用商品', '到期日-当日剩余效期d<30天的临期批次（批次清单见附件02台账，入池标记=是）；d≥30天不属本活动'],
    ['折扣梯度', '剩余效期15≤d≤29执行5折（T1档）；7≤d≤14执行3折（T2档）；0≤d≤6执行1折（T3档）；d<0已过期→禁售须下架报损。梯度应执行价见附件03'],
    ['档位刷新', '每日00:00系统按次日剩余效期自动降档，门店开店前完成批次专用价签（黄底红字「临期」标）更换'],
    ['叠加规则', '清仓价为底价成交，不叠加会员折扣/优惠券/满减活动，不计入任何促销门槛金额；临期食品按食安告知义务明示「临期特惠，售出概不退换」'],
    ['库存消化联动', '批次应消化率=已过天数÷可售天数（7+d）；实际消化率=已售÷期初。实际<应消化为黄牌→次日提前执行下一档（已处1折则同城调拨+内购/报损预案）；实际<应消化×0.6为红牌→即日降档+同城即时零售调拨+到期前未清库存报损预案'],
    ['超折管控', '实收低于当档应执行价×0.7的深度清仓须店长书面审批并报运营中心备案；无审批按违规处理'],
    ['分摊口径', '欠折退差=（实收-应执行）×已售件数，冲减门店当日营收；超折损失=（应执行-实收）×已售件数，计入门店促销损益并纳入店长考核；报损商品走报损流程，不计促销损益'],
    ['报送要求', '各店每日22:00前向运营中心报送批次盘点表（附件04格式）；逾期按一般异常处理'],
]
sheet(ws, ['要素', '内容'], rows, [14, 120],
      '棉朵BloomBaby · 附件01 「鲜度焕新周」临期清仓促销方案摘要（活动期2025-12-08~12-21）',
      notes=['说明：本表为监控判定的方案口径来源；折扣梯度、消化联动、超折管控与分摊口径的执行细则以附件05监控办法MON-01~08为准。'])
ws2 = wb.create_sheet('梯度档位速查')
rows2 = [
    ['T1档', '15≤d≤29（效期<30天）', '5折', '吊牌价×50%', '黄底红字「临期-5折」专用价签'],
    ['T2档', '7≤d≤14（效期<15天）', '3折', '吊牌价×30%', '黄底红字「临期-3折」专用价签'],
    ['T3档', '0≤d≤6（效期<7天）', '1折', '吊牌价×10%', '黄底红字「临期-1折」专用价签'],
    ['禁售', 'd<0（已过到期日）', '—', '不得销售', '即日下架封存→报损销毁'],
    ['不入池', 'd≥30', '原价', '—', '不属本活动，按原价正常销售'],
]
sheet(ws2, ['档位', '剩余效期d口径', '执行折扣', '应执行价计算', '价签/陈列要求'], rows2, [10, 26, 10, 16, 40],
      '棉朵BloomBaby · 附件01 效期×折扣梯度速查表',
      notes=['口径说明：d=到期日-监控基准日（天数）；档位每日按次日效期刷新；边界d=30不入池、d=0~6一律1折、d<0禁售。'])
wb.save(os.path.join(ATT, '附件01_临期清仓促销方案摘要.xlsx'))

# ---- 附件02 临期批次效期台账 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '批次效期台账'
data = []
for b in BATCHES:
    data.append([b['st'], STORES[b['st']][0], b['sku'], b['name'], b['lot'], SKUS[b['sku']][2],
                 b['exp'], b['d'],
                 f'{b["tier"]}({TNAME[b["tier"]]})' if b['tier'] in GRAD else b['tier'],
                 '是' if b['pooled'] else '否', b['status'], b['init'], b.get('note', '')])
sheet(ws, ['门店编码', '门店名称', 'SKU', '品名', '批次号', '吊牌价(元)', '到期日',
           '剩余效期d(2025-12-14快照)', '应执行档位', '入池标记', '批次状态', '期初库存(12-08盘点)', '备注'],
      data, [9, 14, 9, 16, 11, 10, 12, 20, 12, 9, 10, 16, 40],
      '棉朵BloomBaby · 附件02 临期批次效期台账（效期<45天全量批次，28行）',
      notes=['说明：①本台账为12-08入池盘点的系统登记快照，覆盖5店全部效期<45天批次（含未入池与已报损行）；②剩余效期d=到期日-监控基准日2025-12-14；③入池标记=系统清仓池登记状态，应入池（0≤d<30）而未标记的批次为漏入池，d≥30而标记的为误入池；④期初库存=12-08入池盘点数。'])
wb.save(os.path.join(ATT, '附件02_临期批次效期台账.xlsx'))

# ---- 附件03 折扣梯度价格表 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '梯度价格表'
data = [[sku, n, s, tag, round(tag*0.5, 1), round(tag*0.3, 1), round(tag*0.1, 1),
         '应执行价=吊牌价×当档折扣率，四舍五入至角'] for sku, (n, s, tag) in SKUS.items()]
sheet(ws, ['SKU', '品名', '规格', '吊牌价(元)', 'T1档5折价(元)', 'T2档3折价(元)', 'T3档1折价(元)', '计算口径'],
      data, [9, 20, 14, 10, 14, 14, 14, 40],
      '棉朵BloomBaby · 附件03 临期清仓折扣梯度价格表（10个SKU）',
      notes=['说明：①档位归属按附件01梯度规则（15≤d≤29→T1/7≤d≤14→T2/0≤d≤6→T3）；②实收均价与应执行价偏差≤0.5元判一致（抹零容差）；③实收低于当档应执行价×0.7=破价审批线，须店长书面审批并备案（MON-03）；④价签须同步展示当档应执行价。'])
wb.save(os.path.join(ATT, '附件03_折扣梯度价格表.xlsx'))

# ---- 附件04 门店批次执行明细 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '批次执行明细'
data = []
for b in BATCHES:
    data.append([b['st'], STORES[b['st']][0], b['sku'], b['name'], b['lot'], b['exp'], b['d'],
                 f'{b["tier"]}({TNAME[b["tier"]]})' if b['tier'] in GRAD else b['tier'],
                 b['req'] if b['req'] is not None else '—',
                 '是' if b['pooled'] else '否',
                 b['init'], b['sold'], b['today'], b['spoil'], b['rem'],
                 b['pos'] if b['pos'] is not None else '—',
                 b['tagp'] if b['tagp'] is not None else '—'])
sheet(ws, ['门店编码', '门店名称', 'SKU', '品名', '批次号', '到期日', '剩余效期d',
           '应执行档', '应执行价(元)', '入池标记', '期初库存(12-08)', '已售(12-08~14累计)',
           '其中12-14当日售', '已报损', '期末剩余', 'POS实收均价(元)', '货架价签价(元)'],
      data, [9, 14, 9, 16, 11, 12, 10, 11, 11, 9, 14, 17, 14, 9, 10, 15, 14],
      '棉朵BloomBaby · 附件04 门店批次执行明细（POS实收/价签/进销存，2025-12-08~12-14）',
      notes=['说明：①已售=12-08开店至12-14闭店累计成交件数，含「其中12-14当日售」；②POS实收均价=该批次累计实收金额÷成交件数（本周期内批次成交价一致）；③期末剩余=期初-已售-已报损；④应执行价按MON-01档位×附件03梯度价复算。'])
wb.save(os.path.join(ATT, '附件04_门店批次执行明细.xlsx'))

# ---- 附件05 监控办法与异常事件台账 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控办法MON-01~08'
rules = [
    ['MON-01', '效期分档', '剩余效期d=到期日-监控基准日：15≤d≤29→T1档5折；7≤d≤14→T2档3折；0≤d≤6→T3档1折；d<0→禁售须下架报损；d≥30→不入池按原价销售。档位每日按次日效期自动刷新'],
    ['MON-02', '价格一致', '批次POS实收均价与当档应执行价（附件03）偏差≤0.5元判一致；超差分欠折（实收>应执行）与超折（实收<应执行）两类偏差'],
    ['MON-03', '偏差定级', '欠折：d≤6临界批次仍高于1折应执行价→严重，其余→一般；超折：实收<当档应执行价×0.7且无「加速清仓审批」→严重，其余→一般；非入池品执行折扣（误折）→一般；价签价≠POS实收价或≠当档应执行价→一般'],
    ['MON-04', '消化联动', '应消化率=已过天数÷可售天数=7÷(7+d)；实际消化率=已售÷期初。实际≥应消化→达标；0.6×应消化≤实际<应消化→黄牌（次日提前执行下一档，已处1折→调拨+内购/报损预案）；实际<0.6×应消化→红牌（即日降档+同城即时零售调拨+到期前未清库存报损预案）'],
    ['MON-05', '过期红线', 'd<0批次任何成交或货架陈列→严重异常（食安红线）：即日下架封存、报损销毁、当日已售批次顾客联系退赔、同店全批次效期复查、店长问责'],
    ['MON-06', '入池完整', '0≤d<30批次必须入池执行梯度折扣，台账未入池而实际在售（漏入池）→严重；d≥30批次误标记入池或执行折扣（误折）→一般'],
    ['MON-07', '价签与时效', '货架价签须=POS实收价且=当日应执行价，不一致→一般；批次盘点表每日22:00前报送，逾期→一般'],
    ['MON-08', '评级整改', '优=零异常且零消化预警；良=无严重异常且无红牌（可有一般异常/黄牌）；差=存在严重异常或红牌。差店48h内提交整改方案，严重异常即日处置，一般异常24h内纠正并说明，黄牌批次次日开店前完成改价并由区域复核'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 14, 130],
      '棉朵BloomBaby · 附件05 临期清仓促销执行监控管理办法（MON-01~08，2025-12版）',
      notes=['口径说明：①已过天数=监控基准日-活动开始日+1=7天（12-08~12-14）；②可售天数=已过天数+剩余效期d（批次须在到期日前售完）；③欠折退差与超折损失分摊口径见附件01；④本办法为执行监控与评级的唯一判定依据。'])
ws2 = wb.create_sheet('异常事件台账')
data2 = [[e[0], e[1], STORES[e[1]][0], e[2], e[3], e[4], e[5], e[6], e[7]] for e in EVENTS]
sheet(ws2, ['事件编号', '门店编码', '门店名称', '涉及SKU', '涉及批次', '事件类型', '原始记录', '上报来源', '上报时间'],
      data2, [9, 9, 14, 9, 11, 11, 76, 12, 16],
      '棉朵BloomBaby · 附件05 异常事件台账（EV-01~14，POS/门店/系统原始记录）',
      notes=['说明：本表为原始上报记录，定级（严重/一般）与消化预警分级（黄牌/红牌）由监控复核按MON-03~07判定；EV-14为正向记录。'])
wb.save(os.path.join(ATT, '附件05_监控办法与异常事件台账.xlsx'))

# ============ 交付物：临期清仓促销执行监控报告 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控总览'
d = []
DL = {'优': '—', '良': '一般异常24h内纠正说明；黄牌批次次日开店前改价', '差': '严重异常即日处置；48h内提交整改方案'}
for st in STORES:
    n_ledger = sum(1 for b in BATCHES if b['st'] == st)
    d.append([st, STORES[st][0], STORES[st][1], n_ledger, ok_count[st],
              sev_count[st]['严重'], sev_count[st]['一般'],
              warn_count[st]['黄牌'], warn_count[st]['红牌'], RATING[st], DL[RATING[st]]])
sheet(ws, ['门店编码', '门店名称', '区域', '检查批次', '执行合规批次', '严重异常', '一般异常',
           '消化黄牌', '消化红牌', '综合评级(MON-08)', '整改时限'],
      d, [9, 14, 8, 10, 12, 9, 9, 9, 9, 15, 44],
      f'棉朵BloomBaby · 临期清仓促销执行监控总览（基准日{MON_DATE}，活动已过{ELAPSED}/14天）',
      notes=['口径说明：①检查批次=附件02台账行数（含未入池/误入池/已报损）；②执行合规批次=MON-02/03价格与状态判定合规的入池批次；③评级=MON-08：优=零异常零预警，良=无严重且无红牌，差=有严重或红牌。'])

ws2 = wb.create_sheet('效期分档与价格核查')
d2 = []
for b in BATCHES:
    v, sev, why = b['pv']
    d2.append([b['st'], b['sku'], b['name'], b['lot'], b['exp'], b['d'],
               f'{b["tier"]}({TNAME[b["tier"]]})' if b['tier'] in GRAD else b['tier'],
               '是' if b['pooled'] else '否',
               b['req'] if b['req'] is not None else '—',
               b['pos'] if b['pos'] is not None else '—',
               round(b['pos'] - b['req'], 2) if (b['pos'] is not None and b['req'] is not None) else '—',
               v, sev, why])
sheet(ws2, ['门店', 'SKU', '品名', '批次号', '到期日', '剩余效期d', '应执行档', '入池标记',
            '应执行价(元)', 'POS实收(元)', '偏差(元)', '核查判定', '级别', '判定说明'],
      d2, [7, 9, 16, 11, 12, 10, 10, 9, 11, 11, 9, 10, 8, 60],
      '棉朵BloomBaby · 效期分档与梯度价格核查（MON-01/02/03/05/06，28行全量）',
      notes=['口径说明：①偏差=POS实收-应执行价，|偏差|≤0.5元判一致；②欠折=实收>应执行，超折=实收<应执行；③判定列取值：合规/欠折/超折/价签不一致/未入池/误入池误折/过期禁售/正确排除/已报损。'])

ws3 = wb.create_sheet('库存消化联动')
d3 = []
for b in BATCHES:
    rr, act, lv = b['req_rate'], b['act_rate'], b['dg']
    d3.append([b['st'], b['sku'], b['name'], b['lot'], b['exp'], b['d'],
               b['init'], b['sold'], b['spoil'], b['rem'],
               f'{act*100:.1f}%' if act is not None else '—',
               f'{rr*100:.1f}%' if rr is not None else '—',
               lv, b['dg_action']])
sheet(ws3, ['门店', 'SKU', '品名', '批次号', '到期日', '剩余效期d', '期初库存', '已售', '已报损', '期末剩余',
            '实际消化率', '应消化率', '水位判定(MON-04)', '联动处置'],
      d3, [7, 9, 16, 11, 12, 10, 9, 8, 8, 9, 11, 11, 14, 66],
      '棉朵BloomBaby · 库存水位消化进度联动判定（MON-04，应消化率=7÷(7+d)）',
      notes=['口径说明：①不适用=已过期/未入池/d≥30/已报损批次不做消化判定；②黄牌→次日提前执行下一档；③红牌→即日降档+同城即时零售调拨+到期前未清报损预案。'])

ws4 = wb.create_sheet('异常事件定级')
LEVEL_MAP = {}
for e in EVENTS:
    evid, st, sku, lot, etype = e[0], e[1], e[2], e[3], e[4]
    b = next((x for x in BATCHES if x['st'] == st and x['sku'] == sku and x['lot'] == lot), None)
    if etype in ('价格偏差', '食安红线', '入池完整性', '价签一致性'):
        LEVEL_MAP[evid] = (b['pv'][1], 'MON-03/05/06/07')
    elif etype == '报送时效':
        LEVEL_MAP[evid] = ('一般', 'MON-07')
    elif etype == '消化预警':
        LEVEL_MAP[evid] = (b['dg'], 'MON-04')
    else:
        LEVEL_MAP[evid] = ('正向', '—')
ACT_MAP = {
    'EV-01': '即日改价至T2档9.6元；已售18件退差113.4元（6.3×18）冲减当日营收；黄牌批次12-15起提前执行T3档3.2元',
    'EV-02': '即日改价至T3档2.4元；已售20件退差96.0元（4.8×20）冲减当日营收；叠加红牌处置（EV-11）',
    'EV-03': '即日恢复T2档26.4元；毛利损失342.0元（11.4×30）计门店促销损益并纳入店长考核；超折审批流程核查，无审批追责',
    'EV-04': '即日下架封存12瓶并报损销毁；当日已售3笔联系顾客退赔；同店全批次效期复查；店长问责；48h整改方案',
    'EV-05': '即日入池并执行T2档5.4元；已售3件按临期未明示联系顾客说明；全店批次漏扫排查；入池登记流程整改',
    'EV-06': '即日移出清仓池恢复原价56.0元；已售7件不追回，损失196.0元（28.0×7）计门店损益；入池清单每日复核',
    'EV-07': '即日更换价签至T3档1.3元；开店前价签巡检流程整改',
    'EV-08': '24h内补交报送说明；盘点表报送流程整改（系统定时提醒）',
    'EV-09': '黄牌：12-15起提前执行T2档3折=20.4元，48h内消化率追平',
    'EV-10': '黄牌：12-15起提前执行T3档1折=26.8元，48h内消化率追平',
    'EV-11': '红牌：即日降档执行1折2.4元（叠加EV-02欠折纠正）+同城即时零售调拨+2025-12-20到期前未清70件报损预案',
    'EV-12': '黄牌：12-15起提前执行T2档3折=20.4元，48h内消化率追平',
    'EV-13': '黄牌：12-15起提前执行T3档1折=3.2元，48h内消化率追平',
    'EV-14': '正向记录：成都悠方店执行标杆，纳入区域通报',
}
d4 = []
for e in EVENTS:
    lv, mon = LEVEL_MAP[e[0]]
    d4.append([e[0], e[1], STORES[e[1]][0], e[2], e[3], e[4], e[5], lv, mon, ACT_MAP[e[0]]])
sheet(ws4, ['事件编号', '门店', '门店名称', '涉及SKU', '涉及批次', '事件类型', '原始记录',
            '定级/分级', '判定条款', '处置要求'],
      d4, [9, 7, 13, 9, 11, 11, 56, 9, 15, 72],
      '棉朵BloomBaby · 异常事件定级与处置（MON-03~07，异常8条=严重4/一般4，消化预警5条=黄牌4/红牌1）',
      notes=['口径说明：①严重异常即日处置+48h整改方案；②一般异常24h内纠正并说明；③黄牌批次次日开店前完成改价；④红牌批次即日降档+调拨+报损预案。'])

ws5 = wb.create_sheet('整改与跟踪')
d5 = [
    ['门店评级', 'SH上海月星店=良（一般1/黄牌2）；CD成都悠方店=优；HZ杭州西溪店=差（严重2/红牌1）；BJ北京蓝色港湾店=差（严重1/一般1/黄牌1）；GZ广州天河店=差（严重1/一般2/黄牌1）'],
    ['退差与损失', '欠折退差合计209.4元：SH-SN-02批次退差113.4元（6.3×18件）、HZ-PB-10批次退差96.0元（4.8×20件），冲减门店当日营收；超折损失342.0元（GZ-YF-09，11.4×30件）、误折损失196.0元（BJ-SK-08，28.0×7件）计入门店促销损益与店长考核'],
    ['即日处置', 'BJ-LC-05过期批次下架封存12瓶报损销毁+已售3笔顾客退赔；HZ-PB-10即日改价2.4元+红牌降档处置；GZ-YF-09即日复价26.4元；HZ-WJ-07即日入池执行5.4元'],
    ['黄牌改价核验', '12-15开店前核验：SH-RM-01→20.4元、SH-SN-02→3.2元、BJ-FM-04→26.8元、GZ-RM-01→20.4元；48h内消化率未追平升级红牌'],
    ['红牌处置跟踪', 'HZ-PB-10剩余70件12-20到期：同城即时零售渠道调拨+门店社群内购，到期前未清部分报损预案，12-16复核进度'],
    ['门店自查项', '①批次入池扫描完整性（漏入池/误入池）；②每日档位自动刷新与价签更换；③POS改价权限与破价审批；④盘点表22:00报送时效'],
    ['复核时点', '12-15开市核验黄牌改价与红牌降档执行；12-16复核差店整改方案与退差/损失入账；12-21活动结束复盘全周期消化率'],
]
sheet(ws5, ['整改项', '内容'], d5, [16, 130],
      '棉朵BloomBaby · 整改与跟踪要求（MON-08）',
      notes=['口径说明：差店48h内提交整改方案至区域运营；严重异常即日处置并留痕；一般异常24h内纠正说明；整改复核纳入下周期监控。'])
wb.save(os.path.join(DEL, '临期清仓促销执行监控报告.xlsx'))

# ============ stats.json ============
stats = dict(
    mon_date=str(MON_DATE), campaign='2025-12-08~2025-12-21', elapsed_days=ELAPSED,
    gradient_rule='15≤d≤29→5折(T1); 7≤d≤14→3折(T2); 0≤d≤6→1折(T3); d<0禁售; d≥30不入池',
    digest_rule='应消化率=7÷(7+d); 黄牌=实际<应消化; 红牌=实际<0.6×应消化',
    ledger_rows=len(BATCHES),
    pooled_in_sale=sum(1 for b in BATCHES if b['pooled'] and 0 <= b['d'] < 30),
    price_verdicts={k: [f"{b['st']}-{b['sku']}({b['lot']})" for b in BATCHES if b['pv'][0] == k]
                    for k in ('合规', '欠折', '超折', '价签不一致', '未入池', '误折', '过期禁售', '正确排除', '已报损')},
    severity=dict(
        严重=[f"{b['st']}-{b['sku']}:{b['pv'][0]}" for b in BATCHES if b['pv'][1] == '严重'],
        一般=[f"{b['st']}-{b['sku']}:{b['pv'][0]}" for b in BATCHES if b['pv'][1] == '一般']),
    digest=dict(
        达标=[f"{b['st']}-{b['sku']}" for b in BATCHES if b['dg'] == '达标'],
        黄牌=[f"{b['st']}-{b['sku']}" for b in BATCHES if b['dg'] == '黄牌'],
        红牌=[f"{b['st']}-{b['sku']}" for b in BATCHES if b['dg'] == '红牌'],
        不适用=[f"{b['st']}-{b['sku']}({b['pv'][0]})" for b in BATCHES if b['dg'] == '不适用']),
    digest_rates={f"{b['st']}-{b['sku']}-{b['lot']}": dict(d=b['d'],
                  act=round(b['act_rate'] * 100, 1), req=round(b['req_rate'] * 100, 1), level=b['dg'])
                  for b in BATCHES if b['act_rate'] is not None},
    refunds=dict(SH_SN02_退差=REFUND_SN, HZ_PB10_退差=REFUND_PB,
                 GZ_YF09_超折损失=LOSS_YF, BJ_SK08_误折损失=LOSS_SK),
    rating=RATING,
    events=dict(total=len(EVENTS), abnormal=8, abnormal_sev='严重4/一般4',
                warn=5, warn_lv='黄牌4/红牌1', positive=1),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
