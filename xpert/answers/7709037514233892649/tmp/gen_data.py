#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037514233892649 跟踪违规整改状态（P1 meta_hit=true）
# 场景：棉朵母婴跨境平台BloomBaby 双11前集中整改冲刺——
#   42件违规整改通知状态盘点 + 整改优先级三维评分排序（大促影响面×紧迫度×整改复杂度）
#   + 复检资源约束排期（3名专员×6h/日×11-04~11-07窗口=72人时）+ 1级影响面P2延期
#   + 逾期升级 + 同类复发与积分冻结预警。
# 全部关键数字由本脚本重算并断言：状态分布、评分分档、复检需求/产能、排期可行性、延期清单。

import json
import os
import sys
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

TID = '7709037514233892649'
PLATFORM = '棉朵母婴跨境平台BloomBaby'

# ================= 时间轴与资源常量 =================
BASE = date(2025, 11, 4)            # 跟踪基准日（周二，双11前4天）
PROMO_START = date(2025, 11, 8)     # 双11大促开始
PROMO_END = date(2025, 11, 21)      # 双11大促结束
WINDOW = [date(2025, 11, 4), date(2025, 11, 5), date(2025, 11, 6), date(2025, 11, 7)]
LOCK_DAY = date(2025, 11, 6)        # 影响面5级案件须于此前完成复检（双11预售锁品）
REVIEWERS = ['复检专员Q-01', '复检专员Q-02', '复检专员Q-03']
DAILY_HOURS = 6                     # 每人每日复检工时
DAY_CAP = len(REVIEWERS) * DAILY_HOURS   # 18人时/日
CAP_TOTAL = DAY_CAP * len(WINDOW)        # 72人时
CAP_LOCK = DAY_CAP * 3                  # 11-04~11-06 三日产能 54人时
DEFER_TO = '2025-11-22'              # 1级影响面P2案件延期复检起始日（双11后）
RECTIFY_DAYS = 10                    # 整改期：自通知送达次日起10个自然日
RESUBMIT_WORKDAYS = 5                # 驳回后二次整改窗口：5个工作日

HOURS = {'低': 1, '中': 2, '高': 5}  # 复检预估人时
CPLX_ORDER = ['低', '中', '高']

VTYPES = ['虚假宣传', '极限词违禁', '功效宣称越界', '资质证明缺失',
          '价格违规', '站外导流', '知识产权投诉', '售后承诺违规']
ACTION = {
    '虚假宣传': '下架违规内容并修正详情页/标题宣称，提交修改前后对照',
    '极限词违禁': '全文替换极限词表述为可证实口径，提交修改稿',
    '功效宣称越界': '删除婴幼儿功效越界宣称，补充合规表述与检测报告编号',
    '资质证明缺失': '补充商品备案/检测报告/授权链证明，上传至资质库',
    '价格违规': '修正划线价与促销价口径，提交价格合规承诺',
    '站外导流': '删除站外联系方式与导流链接/二维码，截图留证',
    '知识产权投诉': '更换侵权图片/文案/品牌词，提交原创性或授权证明',
    '售后承诺违规': '修正售后承诺条款至平台模板口径，提交承诺函',
}
CHANNELS = ['亚马逊美国站', '亚马逊欧洲站', '亚马逊英国站',
            'TikTok Shop美国站', 'TikTok Shop英国站', '独立站Shopify', '天猫国际', '京东国际']

MERCHANTS = [
    ('M-2001', '安欣母婴', '头部'), ('M-2002', '贝莱宝贝', '成长'), ('M-2003', '初晨家居', '成长'),
    ('M-2004', '豆豆亲子', '新商'), ('M-2005', '方糖孕婴', '头部'), ('M-2006', '格林童趣', '成长'),
    ('M-2007', '晨光奶粉', '头部'), ('M-2008', '蓝桉家居', '新商'), ('M-2009', '麦田妈妈', '成长'),
    ('M-2010', '南栀母婴', '观察'), ('M-2011', '品品宝贝', '新商'), ('M-2012', '青柠育儿', '成长'),
    ('M-2013', '瑞棉家纺', '头部'), ('M-2014', '山丘玩具', '成长'), ('M-2015', '太阳宝宝', '新商'),
    ('M-2016', '微光孕婴', '观察'), ('M-2017', '小鹿童趣', '成长'), ('M-2018', '叙白家居', '新商'),
    ('M-2019', '优栖母婴', '成长'), ('M-2020', '云栖母婴', '观察'),
]
MM = {m[0]: m for m in MERCHANTS}

# 近12月（2024-11~2025-10）同类型违规历史次数（不含本批次）→ 复发判定
HIST = {
    ('M-2005', '虚假宣传'): 2, ('M-2012', '资质证明缺失'): 1, ('M-2009', '极限词违禁'): 1,
    ('M-2014', '价格违规'): 1, ('M-2016', '知识产权投诉'): 1, ('M-2001', '极限词违禁'): 1,
    ('M-2017', '资质证明缺失'): 1,
}
# 当前积分（2025-11-01快照）
POINTS = {mid: p for mid, p in zip(
    [x[0] for x in MERCHANTS],
    [52, 28, 33, 22, 45, 36, 38, 26, 36, 18, 24, 40, 48, 31, 29, 20, 35, 25, 30, 16])}
# 冻结预警 = 积分≥40 且 存在逾期未提交案件 → M-2005(45)/M-2012(40)；
# M-2009积分36不预警、M-2013积分48但无逾期案件不预警（边界判例）。

# ================= 案件台账（42件） =================
# (商家ID, 违规类型, 渠道, 通知日MM-DD, 大促链接数, 复杂度, 状态, 提交日MM-DD|None, 备注)
# 状态: PASS已通过 / PEND待复检 / LATE逾期提交待复检 / RECT整改中 / OVER逾期未提交 / REJ驳回
RAW_CASES = [
    # ---- 逾期未提交 OVER×5（通知10-19~10-24，期限10-29~11-03，基准日11-04已逾期） ----
    ('M-2005', '虚假宣传', '亚马逊美国站', '10-19', 22, '高', 'OVER', None, None),
    ('M-2012', '资质证明缺失', 'TikTok Shop美国站', '10-20', 12, '中', 'OVER', None, None),
    ('M-2009', '极限词违禁', '天猫国际', '10-21', 6, '低', 'OVER', None, None),
    ('M-2011', '站外导流', '独立站Shopify', '10-22', 0, '中', 'OVER', None, None),
    ('M-2007', '功效宣称越界', '亚马逊欧洲站', '10-24', 15, '高', 'OVER', None, None),
    # ---- 逾期提交待复检 LATE×4 ----
    ('M-2014', '价格违规', '京东国际', '10-22', 8, '高', 'LATE', '11-03', None),
    ('M-2002', '虚假宣传', '亚马逊英国站', '10-23', 18, '高', 'LATE', '11-04', None),
    ('M-2019', '售后承诺违规', 'TikTok Shop英国站', '10-24', 3, '低', 'LATE', '11-04', None),
    ('M-2016', '知识产权投诉', '独立站Shopify', '10-21', 0, '高', 'LATE', '11-02', None),
    # ---- 驳回 REJ×1（已提交→初审驳回→二次整改窗口内） ----
    ('M-2004', '资质证明缺失', '亚马逊美国站', '10-25', 9, '中', 'REJ', '10-30',
     {'reject': '10-31', 'reason': '检测报告编号与备案信息不一致，需补充CNAS资质页'}),
    # ---- 整改中 RECT×9（期限11-04~11-07，未提交） ----
    ('M-2001', '极限词违禁', '亚马逊美国站', '10-25', 20, '高', 'RECT', None, None),
    ('M-2013', '虚假宣传', '天猫国际', '10-25', 4, '低', 'RECT', None, None),
    ('M-2008', '价格违规', '亚马逊欧洲站', '10-26', 11, '中', 'RECT', None, None),
    ('M-2015', '功效宣称越界', 'TikTok Shop美国站', '10-26', 0, '低', 'RECT', None, None),
    ('M-2017', '资质证明缺失', '京东国际', '10-27', 7, '中', 'RECT', None, None),
    ('M-2020', '站外导流', '独立站Shopify', '10-27', 2, '低', 'RECT', None, None),
    ('M-2003', '知识产权投诉', '亚马逊英国站', '10-28', 24, '高', 'RECT', None, None),
    ('M-2018', '虚假宣传', 'TikTok Shop英国站', '10-28', 0, '中', 'RECT', None, None),
    ('M-2010', '售后承诺违规', '天猫国际', '10-28', 5, '低', 'RECT', None, None),
    # ---- 已通过 PASS×8 ----
    ('M-2006', '虚假宣传', '亚马逊美国站', '10-19', 8, '中', 'PASS', '10-27', {'pass': '10-30'}),
    ('M-2014', '极限词违禁', 'TikTok Shop美国站', '10-20', 4, '低', 'PASS', '10-28', {'pass': '11-01'}),
    ('M-2018', '站外导流', '亚马逊欧洲站', '10-21', 0, '低', 'PASS', '10-29', {'pass': '10-31'}),
    ('M-2020', '售后承诺违规', '京东国际', '10-22', 6, '中', 'PASS', '10-30', {'pass': '11-02'}),
    ('M-2003', '价格违规', '独立站Shopify', '10-23', 2, '低', 'PASS', '10-31', {'pass': '11-03'}),
    ('M-2010', '功效宣称越界', '亚马逊英国站', '10-24', 9, '中', 'PASS', '11-01', {'pass': '11-03'}),
    ('M-2008', '知识产权投诉', 'TikTok Shop英国站', '10-25', 12, '中', 'PASS', '11-02', {'pass': '11-03'}),
    ('M-2017', '虚假宣传', '亚马逊美国站', '10-26', 3, '低', 'PASS', '11-02', {'pass': '11-03'}),
    # ---- 待复检 PEND×15（按期提交，待复检） ----
    ('M-2013', '极限词违禁', '亚马逊美国站', '10-20', 21, '高', 'PEND', '10-28', None),
    ('M-2001', '资质证明缺失', 'TikTok Shop美国站', '10-21', 14, '高', 'PEND', '10-29', None),
    ('M-2019', '极限词违禁', '天猫国际', '10-22', 16, '高', 'PEND', '10-30', None),
    ('M-2002', '站外导流', '独立站Shopify', '10-23', 7, '中', 'PEND', '10-31', None),
    ('M-2005', '功效宣称越界', '亚马逊欧洲站', '10-24', 23, '高', 'PEND', '11-01', None),
    ('M-2016', '极限词违禁', '亚马逊美国站', '10-25', 18, '中', 'PEND', '11-02', None),
    ('M-2009', '虚假宣传', '天猫国际', '10-25', 4, '中', 'PEND', '11-03', None),
    ('M-2004', '价格违规', '亚马逊欧洲站', '10-26', 11, '高', 'PEND', '11-03', None),
    ('M-2017', '功效宣称越界', 'TikTok Shop美国站', '10-26', 5, '高', 'PEND', '11-04', None),
    ('M-2003', '资质证明缺失', '京东国际', '10-27', 8, '高', 'PEND', '11-04', None),
    ('M-2006', '站外导流', '独立站Shopify', '10-27', 2, '高', 'PEND', '11-04', None),
    ('M-2014', '知识产权投诉', '亚马逊英国站', '10-28', 24, '高', 'PEND', '11-05', None),
    ('M-2010', '虚假宣传', 'TikTok Shop英国站', '10-28', 0, '中', 'PEND', '11-05', None),
    ('M-2009', '售后承诺违规', '天猫国际', '10-28', 22, '低', 'PEND', '11-06', None),
    ('M-2002', '知识产权投诉', '独立站Shopify', '10-28', 0, '高', 'PEND', '11-06', None),
]

STATUS_NAME = {
    'PASS': '已通过', 'PEND': '待复检', 'LATE': '逾期提交待复检',
    'RECT': '整改中', 'OVER': '逾期未提交', 'REJ': '驳回',
}
QUEUE_STATUS = {'PEND', 'LATE'}   # 占用复检产能的状态


def md(s):
    m, d = s.split('-')
    return date(2025, int(m), int(d))


def add_workdays(d, n):
    """d之后第n个工作日（d当日不计，从次日起算工作日）。"""
    cur = d
    cnt = 0
    while cnt < n:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            cnt += 1
    return cur


# ================= 案件对象构建 =================
cases = []
for i, (mid, vt, ch, nd, links, cplx, st, sub, extra) in enumerate(RAW_CASES, 1):
    notice = md(nd)
    deadline = notice + timedelta(days=RECTIFY_DAYS)   # 自送达次日起10个自然日 → notice+10
    submit = md(sub) if sub else None
    c = {
        'nid': 'ZG-2025-%04d' % i, 'mid': mid, 'vtype': vt, 'channel': ch,
        'notice': notice, 'deadline': deadline, 'links': links, 'cplx': cplx,
        'status': st, 'submit': submit, 'extra': extra or {},
    }
    cases.append(c)

# 通知号按通知日期排序重排（台账可读性），映射旧号->新号
order = sorted(range(len(cases)), key=lambda i: (cases[i]['notice'], cases[i]['nid']))
for new_i, old_i in enumerate(order, 1):
    cases[old_i]['nid'] = 'ZG-2025-%04d' % new_i
cases_sorted_notice = [cases[i] for i in order]

# ================= 派生字段 =================
for c in cases:
    # S1 大促影响面分
    L = c['links']
    c['s1'] = 1 if L == 0 else 2 if L <= 4 else 3 if L <= 9 else 4 if L <= 19 else 5
    # S2 紧迫分：剩余天数=期限-基准日；已逾期→5
    rem = (c['deadline'] - BASE).days
    c['remain'] = rem
    if rem <= 1:
        c['s2'] = 5
    elif rem == 2:
        c['s2'] = 4
    elif rem == 3:
        c['s2'] = 3
    elif rem == 4:
        c['s2'] = 2
    else:
        c['s2'] = 1
    # S3 复杂度分
    c['s3'] = CPLX_ORDER.index(c['cplx']) + 1
    # 综合分 = S1×2 + S2×2 + S3
    c['score'] = c['s1'] * 2 + c['s2'] * 2 + c['s3']
    c['tier'] = 'P0' if c['score'] >= 18 else 'P1' if c['score'] >= 12 else 'P2'
    # 复检人时（仅复检队列用）
    c['hours'] = HOURS[c['cplx']]
    # 逾期天数（OVER：自期限次日起算至基准日）
    c['od'] = (BASE - c['deadline']).days if c['deadline'] < BASE else 0
    # 逾期提交天数（LATE：提交日晚于期限，自期限次日起算）
    c['late_days'] = (c['submit'] - c['deadline']).days if (c['submit'] and c['submit'] > c['deadline']) else 0
    # 影响面5级（大促锁品硬约束）
    c['lock5'] = c['s1'] == 5
    # 同类复发：近12月同商家同类型违规次数≥1（含本案即≥2次）
    c['hist'] = HIST.get((c['mid'], c['vtype']), 0)
    c['recur'] = c['hist'] >= 1

# ================= 状态分布 =================
status_count = {s: sum(1 for c in cases if c['status'] == s) for s in
                ['PASS', 'PEND', 'LATE', 'RECT', 'OVER', 'REJ']}
N = len(cases)
assert N == 42
assert status_count == {'PASS': 8, 'PEND': 15, 'LATE': 4, 'RECT': 9, 'OVER': 5, 'REJ': 1}

open_cases = [c for c in cases if c['status'] != 'PASS']
assert len(open_cases) == 34

# ================= 复检队列与优先级 =================
queue = [c for c in cases if c['status'] in QUEUE_STATUS]
assert len(queue) == 19
raw_demand = sum(c['hours'] for c in queue)

# 延期判定：影响面1级（非大促链接）且 P2 档 → 原则上申请延期至双11后复检
deferred = [c for c in queue if c['s1'] == 1 and c['tier'] == 'P2']
scheduled = [c for c in queue if c not in deferred]
demand_after = sum(c['hours'] for c in scheduled)
feasible = demand_after <= CAP_TOTAL

# ================= 复检排期（影响面5级锁品优先 → 综合分降序 → 期限升序 → 通知号） =================
def sched_key(c):
    return (0 if c['lock5'] else 1, -c['score'], c['deadline'], c['nid'])

sched_order = sorted(scheduled, key=sched_key)

# 逐日装填：当日人时≤18，案件不拆分，装不下顺延次日（允许次优先级案件当日补位）
day_plan = {d: [] for d in WINDOW}
remaining = list(sched_order)
for d in WINDOW:
    used = 0
    still = []
    for c in remaining:
        if used + c['hours'] <= DAY_CAP:
            day_plan[d].append(c)
            used += c['hours']
            c['sched_day'] = d
        else:
            still.append(c)
    remaining = still
unscheduled = remaining
assert not unscheduled, '存在未排入案件: %s' % [c['nid'] for c in unscheduled]
assert feasible

# 逐日人时
day_hours = {d: sum(c['hours'] for c in day_plan[d]) for d in WINDOW}
# P0提前量校验：影响面5级案件须11-06前完成
lock_cases = [c for c in scheduled if c['lock5']]
for c in lock_cases:
    assert c['sched_day'] <= LOCK_DAY, '%s 5级案件排期%s晚于11-06' % (c['nid'], c['sched_day'])
# 全部5级（含延期判定后仍在队列的）
all_lock5 = [c for c in queue if c['lock5']]
assert len(all_lock5) == 4   # Q1/Q5/Q12/Q14

# ================= 逾期升级与预警 =================
# 逾期未提交升级：影响面≥3级须11-05前完成整改提交否则报大促组冻结；其余扣6分+催告
over_high = [c for c in cases if c['status'] == 'OVER' and c['s1'] >= 3]
over_low = [c for c in cases if c['status'] == 'OVER' and c['s1'] < 3]
# REJ 二次整改截止
for c in cases:
    if c['status'] == 'REJ':
        c['resubmit_due'] = add_workdays(md(c['extra']['reject']), RESUBMIT_WORKDAYS)
# 冻结预警：积分≥40 且 存在逾期未提交案件
frozen_warn = []
for mid, name, tier in MERCHANTS:
    has_over = any(c['status'] == 'OVER' and c['mid'] == mid for c in cases)
    if POINTS[mid] >= 40 and has_over:
        frozen_warn.append((mid, name, POINTS[mid]))
# 复发未结案件
recur_open = [c for c in open_cases if c['recur']]

# ================= 附件01 违规整改通知台账 =================
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '整改通知台账'
    hdr = ['通知号', '商家ID', '商家名称', '商家层级', '违规类型', '涉及渠道',
           '通知日期', '整改期限', '要求动作', '大促链接数', '整改复杂度', '当前状态',
           '提交日期', '材料完整性']
    rows = []
    for c in cases_sorted_notice:
        mid, vt = c['mid'], c['vtype']
        name, tier = MM[mid][1], MM[mid][2]
        mat = ''
        if c['submit']:
            mat = '齐全' if c['status'] != 'REJ' else '缺项(检测报告资质页)'
        rows.append([c['nid'], mid, name, tier, vt, c['channel'],
                     c['notice'].isoformat(), c['deadline'].isoformat(),
                     ACTION[vt], c['links'], c['cplx'], STATUS_NAME[c['status']],
                     c['submit'].isoformat() if c['submit'] else '', mat])
    write_title(ws, '%s · 附件01 违规整改通知台账（42件，基准日2025-11-04）' % PLATFORM,
                len(hdr))
    for cc, h in enumerate(hdr, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr))
    for r, row in enumerate(rows, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [12, 10, 12, 8, 13, 16, 12, 12, 52, 10, 9, 12, 12, 20])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)
    ws = wb.create_sheet('口径说明')
    rows2 = [
        ('通知来源', '各电商渠道在双11前集中合规巡检下发的《商品内容违规整改通知》，平台统一编号ZG-2025-XXXX'),
        ('整改期限', '自通知送达次日起10个自然日，期限日=通知日期+10天；逾期天数自期限次日起算至基准日2025-11-04'),
        ('当前状态', '六态：已通过/待复检/逾期提交待复检/整改中(期限内未提交)/逾期未提交/驳回(二次整改中)'),
        ('大促链接数', '该商家在本平台双11大促会场/活动链接中涉及的在售链接数，0=非大促链接案件'),
        ('整改复杂度', '低/中/高，由平台按整改动作难度预评：低=文案替换类，中=材料补充类，高=资质链/多SKU穿透类'),
        ('复检人时', '未列于台账，由附件03口径按复杂度折算：低1人时/中2人时/高5人时'),
        ('双11大促', '2025-11-08~11-21；影响面5级案件须于11-06前完成复检（预售锁品）'),
    ]
    write_title(ws, '台账口径说明', 2)
    for cc, h in enumerate(['口径项', '说明'], 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, 2)
    for r, row in enumerate(rows2, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [14, 110])
    wrap_all(ws, min_row=2)
    wb.save(os.path.join(ATT, '附件01_违规整改通知台账.xlsx'))
    print('write 附件01', os.path.getsize(os.path.join(ATT, '附件01_违规整改通知台账.xlsx')))


# ================= 附件02 整改提交与复检记录 =================
def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '提交与复检记录'
    hdr = ['通知号', '商家ID', '商家名称', '违规类型', '提交时间', '材料项数',
           '材料完整性', '初审意见', '复检结论', '复检时间', '复检人']
    rows = []
    for c in cases_sorted_notice:
        if not c['submit']:
            continue
        mid = c['mid']
        name = MM[mid][1]
        st = c['status']
        if st == 'PASS':
            concl, rt = '通过', c['extra'].get('pass', '')
            # 复检人按确定性规则分配：通知号末位%3
            rv = '复检专员Q-0%d' % (int(c['nid'][-1]) % 3 + 1)
        elif st == 'REJ':
            concl, rt, rv = '驳回', '', ''
        else:
            concl, rt, rv = '待复检', '', ''
        init = '材料齐全' if st != 'REJ' else '缺项需补正'
        rows.append([c['nid'], mid, name, c['vtype'], c['submit'].isoformat(),
                     '6项' if st != 'REJ' else '5项', init, '—', concl, rt, rv])
    write_title(ws, '%s · 附件02 商家整改提交与复检记录（已提交案件%d件）' % (PLATFORM, len(rows)),
                len(hdr))
    for cc, h in enumerate(hdr, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr))
    for r, row in enumerate(rows, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [12, 10, 12, 13, 12, 9, 12, 12, 10, 12, 13])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)
    ws = wb.create_sheet('口径说明')
    rows2 = [
        ('覆盖范围', '仅含已提交整改材料的案件：待复检15+逾期提交4+已通过8+驳回1=28件；整改中9件与逾期未提交5件无提交记录'),
        ('提交时间', '商家在平台提交整改材料的系统时间；晚于整改期限的为逾期提交'),
        ('材料项数', '按违规类型要求动作对应的材料清单项数，资质类6项、内容类5项；REJ案件为驳回时实收5项'),
        ('复检结论', '已通过=复检通过关闭；驳回=材料不合格退回二次整改；待复检=已受理未出结论'),
        ('驳回案件', 'ZG驳回案件二次整改窗口=驳回后5个工作日，截止2025-11-07'),
    ]
    write_title(ws, '提交记录口径说明', 2)
    for cc, h in enumerate(['口径项', '说明'], 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, 2)
    for r, row in enumerate(rows2, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [14, 110])
    wrap_all(ws, min_row=2)
    wb.save(os.path.join(ATT, '附件02_商家整改提交与复检记录.xlsx'))
    print('write 附件02', os.path.getsize(os.path.join(ATT, '附件02_商家整改提交与复检记录.xlsx')))


# ================= 附件03 双11大促与复检资源 =================
def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '大促与复检资源'
    hdr = ['项目', '内容', '说明']
    data = [
        ['双11大促期', '2025-11-08 ~ 2025-11-21', '平台大促会场与活动链接集中售卖期'],
        ['预售锁品节点', '2025-11-06', '影响面5级（大促链接≥20）案件须于此前完成复检，否则锁品延期'],
        ['整改验收截止', '2025-11-07', '全部整改案件须于双11启动前完成整改+复检闭环'],
        ['跟踪基准日', '2025-11-04（周二）', '冲刺排期编制日'],
        ['复检窗口', '2025-11-04 ~ 2025-11-07（4个工作日）', '双11前全部可用复检日'],
        ['复检组配置', '复检专员Q-01/Q-02/Q-03共3人', '冲刺期不安排其他复检任务'],
        ['每日复检工时', '每人6人时/日，合计18人时/日', '含复检操作与结论记录，不含商家答疑'],
        ['窗口总产能', '72人时（18人时/日×4日）', '硬约束：复检排期总人时不得超过72'],
        ['锁品前三日产能', '54人时（18人时/日×3日）', '11-04~11-06，用于影响面5级案件'],
        ['复检人时标准', '低复杂度1人时/中2人时/高5人时', '按附件01整改复杂度折算，单案不拆分'],
        ['大促影响面分档', '0链接=1级/1-4=2级/5-9=3级/10-19=4级/≥20=5级', '按案件涉及双11大促链接数划分'],
        ['延期复检', '影响面1级且优先级P2案件可申请延期至2025-11-22起复检', '须治理经理批准并同步顺延整改期限，不占冲刺产能'],
        ['大促会场规则', '整改未闭环案件大促期间链接限流/下架', '逾期未提交且影响面≥3级案件报大促组冻结'],
    ]
    write_title(ws, '%s · 附件03 双11大促与复检资源配置' % PLATFORM, len(hdr))
    for cc, h in enumerate(hdr, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr))
    for r, row in enumerate(data, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [16, 60, 60])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)
    wb.save(os.path.join(ATT, '附件03_双11大促与复检资源配置.xlsx'))
    print('write 附件03', os.path.getsize(os.path.join(ATT, '附件03_双11大促与复检资源配置.xlsx')))


# ================= 附件04 整改冲刺排期与升级规则 =================
RULES = [
    ['RC-01 整改期限', '整改期10个自然日，自通知送达次日起算，期限日=通知日期+10天；逾期天数自期限次日起算至基准日', '附件01台账'],
    ['RC-02 状态机', '已通过→关闭；待复检/逾期提交待复检→进入复检排期；整改中→期限内跟踪；逾期未提交→升级通道；驳回→5个工作日二次整改窗口', '附件01状态列'],
    ['RC-03 优先级评分', 'S1大促影响面分(0链接=1/1-4=2/5-9=3/10-19=4/≥20=5)+S2紧迫分(剩余≤1天=5/=2天=4/=3天=3/=4天=2/≥5天=1，已逾期=5)+S3复杂度分(低1/中2/高3)；综合分=S1×2+S2×2+S3；P0≥18/P1=12~17/P2≤11', '附件04本表'],
    ['RC-04 复检排程', '复检队列=待复检+逾期提交待复检；排序键=影响面5级(大促锁品)优先→综合分降序→期限升序→通知号升序；逐日装填当日≤18人时，单案不拆分，装不下顺延次日，允许次优先级案件当日补位', '附件03产能'],
    ['RC-05 锁品硬约束', '影响面5级（大促链接≥20）案件须于2025-11-06前完成复检，与优先级档无关；排程时优先于综合分排序装入11-04~11-06窗口', '附件03锁品节点'],
    ['RC-06 可行性与延期', '复检排期总人时≤72人时为可行；影响面1级且P2案件原则上申请延期至2025-11-22起复检（治理经理批准+顺延整改期限）；延期后仍超产能→启动加班（每人每日上限8人时）与外协审核', '附件03产能'],
    ['RC-07 逾期升级', '逾期未提交→扣6分+限期催告；影响面≥3级逾期案件须2025-11-05前完成整改提交，否则报大促组冻结链接；逾期提交→扣3分照常复检；驳回二次整改逾期→升级L2处置', '附件05积分'],
    ['RC-08 复发与预警', '同商家同违规类型近12月（含本案）≥2次→复发标记，行动建议升档一级复核；积分≥40且存在逾期案件→冻结预警报合规总监', '附件05历史违规'],
]


def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '排期与升级规则'
    hdr = ['规则编号', '规则内容', '依据']
    write_title(ws, '%s · 附件04 整改冲刺排期与升级规则（RC-01~08）' % PLATFORM, len(hdr))
    for cc, h in enumerate(hdr, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr))
    for r, row in enumerate(RULES, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [18, 100, 14])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)
    ws = wb.create_sheet('优先级分档')
    rows2 = [
        ['P0 紧急', '综合分≥18', '优先复检/整改督办，影响面5级须11-06前完成复检'],
        ['P1 重要', '综合分12~17', '排入冲刺窗口，按排程顺序复检'],
        ['P2 一般', '综合分≤11', '影响面1级可申请延期至双11后复检，其余排入窗口尾部'],
    ]
    write_title(ws, '优先级分档P0/P1/P2', 3)
    for cc, h in enumerate(['分档', '综合分区间', '处置口径'], 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, 3)
    for r, row in enumerate(rows2, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [12, 14, 80])
    wrap_all(ws, min_row=2)
    wb.save(os.path.join(ATT, '附件04_整改冲刺排期与升级规则.xlsx'))
    print('write 附件04', os.path.getsize(os.path.join(ATT, '附件04_整改冲刺排期与升级规则.xlsx')))


# ================= 附件05 商家分层与历史违规 =================
def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '商家分层与历史违规'
    hdr = ['商家ID', '商家名称', '商家层级', '近12月同类型违规明细', '当前积分', '冻结预警判定']
    rows = []
    for mid, name, tier in MERCHANTS:
        # 该商家各类型近12月历史次数（不含本批次）
        hist_items = [(vt, n) for (m, vt), n in HIST.items() if m == mid]
        hist_txt = '；'.join('%s×%d次' % (vt, n) for vt, n in hist_items) if hist_items else '无'
        over = any(c['status'] == 'OVER' and c['mid'] == mid for c in cases)
        warn = '预警' if POINTS[mid] >= 40 and over else '—'
        rows.append([mid, name, tier, hist_txt, '%d分' % POINTS[mid], warn])
    write_title(ws, '%s · 附件05 商家分层与历史违规（20家商家）' % PLATFORM, len(hdr))
    for cc, h in enumerate(hdr, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr))
    for r, row in enumerate(rows, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [10, 12, 8, 60, 10, 12])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)
    ws = wb.create_sheet('口径说明')
    rows2 = [
        ('商家层级', '头部/成长/新商/观察，按近90天GMV与店铺评分分层'),
        ('历史违规明细', '2024-11~2025-10近12个月同类型违规发生次数（不含本批次42件）；同商家同类型≥1次历史记录，本案即构成复发（近12月含本案≥2次）'),
        ('当前积分', '2025-11-01违规积分快照；逾期未提交扣6分、逾期提交扣3分、驳回逾期升级'),
        ('冻结预警', '积分≥40且存在逾期未提交案件→冻结预警，报合规总监确认（RC-08）'),
        ('复发处置', '复发案件行动建议升档一级复核，不改变本批次状态机流转'),
    ]
    write_title(ws, '商家数据口径说明', 2)
    for cc, h in enumerate(['口径项', '说明'], 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, 2)
    for r, row in enumerate(rows2, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [14, 110])
    wrap_all(ws, min_row=2)
    wb.save(os.path.join(ATT, '附件05_商家分层与历史违规.xlsx'))
    print('write 附件05', os.path.getsize(os.path.join(ATT, '附件05_商家分层与历史违规.xlsx')))


# ================= 交付物：冲刺排期与跟踪报告 =================
def fmt_d(d):
    return d.isoformat() if d else ''


def build_deliverable():
    wb = openpyxl.Workbook()
    # ---- Sheet1 冲刺总览 ----
    ws = wb.active
    ws.title = '冲刺总览'
    hdr = ['统计项', '数值', '说明']
    data = [
        ['整改通知总数', '%d件' % N, '2025-10-19~10-28集中下发，整改期10个自然日'],
        ['跟踪基准日', '2025-11-04（周二）', '双11大促(11-08~11-21)前4天'],
        ['状态分布', '已通过%d/待复检%d/逾期提交%d/整改中%d/逾期未提交%d/驳回%d' % (
            status_count['PASS'], status_count['PEND'], status_count['LATE'],
            status_count['RECT'], status_count['OVER'], status_count['REJ']),
         '分母=42件；未结案件34件'],
        ['复检队列', '%d件（待复检%d+逾期提交%d）' % (len(queue), status_count['PEND'], status_count['LATE']),
         '占用复检产能'],
        ['复检需求', '原始需求%d人时；延期%d件%d人时后排期需求%d人时' % (
            raw_demand, len(deferred), sum(c['hours'] for c in deferred), demand_after),
         '低1/中2/高5人时'],
        ['复检产能', '%d人时（3人×6h/日×4日=72人时）' % CAP_TOTAL, '窗口11-04~11-07'],
        ['排程结论', '可行：排期%d人时≤产能%d人时，逐日%d/%d/%d/%d人时' % (
            demand_after, CAP_TOTAL, day_hours[WINDOW[0]], day_hours[WINDOW[1]],
            day_hours[WINDOW[2]], day_hours[WINDOW[3]]),
         '影响面5级%d件均于11-06前完成' % len(lock_cases)],
        ['延期申请', '%d件（影响面1级且P2）：%s' % (
            len(deferred), '、'.join(c['nid'] for c in deferred)),
         '延期至2025-11-22起复检，须治理经理批准'],
        ['逾期未提交', '%d件→升级：影响面≥3级%d件须11-05前整改否则冻结，1级%d件扣6分催告' % (
            status_count['OVER'], len(over_high), len(over_low)),
         'RC-07'],
        ['同类复发', '%d件未结案件命中复发（近12月同类型≥2次含本案）' % len(recur_open),
         '升档一级复核'],
        ['冻结预警', '%d家：%s' % (len(frozen_warn), '、'.join('%s(%s)' % (m, n) for m, n, p in frozen_warn)),
         '积分≥40且有逾期案件，报合规总监'],
    ]
    write_title(ws, '%s · 双11前违规整改冲刺排期与跟踪报告（基准日2025-11-04）· 冲刺总览' % PLATFORM,
                len(hdr))
    for cc, h in enumerate(hdr, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr))
    for r, row in enumerate(data, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [16, 90, 50])
    wrap_all(ws, min_row=2)

    # ---- Sheet2 优先级排序 ----
    ws = wb.create_sheet('优先级排序')
    hdr2 = ['排名', '通知号', '商家', '违规类型', '状态', '处理通道', 'S1影响面', 'S2紧迫', 'S3复杂度',
            '综合分', '优先级', '大促链接数', '剩余/逾期天数', '复检人时', '复发', '备注']
    rank_rows = sorted(open_cases, key=lambda c: (-c['score'], c['deadline'], c['nid']))
    data2 = []
    for i, c in enumerate(rank_rows, 1):
        ch_map = {'PEND': '复检排期', 'LATE': '复检排期(逾期提交)', 'RECT': '整改督办',
                  'OVER': '升级处理', 'REJ': '二次整改督办'}
        note = ''
        if c['lock5']:
            note = '大促锁品须11-06前完成复检' if c['status'] in QUEUE_STATUS else '大促锁品'
        if c['status'] == 'OVER':
            note = ('影响面≥3级须11-05前整改否则冻结' if c['s1'] >= 3 else '扣6分+催告')
        if c['status'] == 'REJ':
            note = '二次整改截止%s' % fmt_d(c.get('resubmit_due'))
        if c['recur']:
            note = (note + '；' if note else '') + '同类复发第%d次' % (c['hist'] + 1)
        remain_txt = '逾期%d天' % c['od'] if c['od'] > 0 else '剩余%d天' % c['remain']
        data2.append([i, c['nid'], '%s(%s)' % (MM[c['mid']][1], c['mid']), c['vtype'],
                      STATUS_NAME[c['status']], ch_map[c['status']], c['s1'], c['s2'], c['s3'],
                      c['score'], c['tier'], c['links'], remain_txt,
                      '%d人时' % c['hours'] if c['status'] in QUEUE_STATUS else '—',
                      '是' if c['recur'] else '否', note])
    write_title(ws, '未结案件优先级排序（34件，综合分=S1×2+S2×2+S3）', len(hdr2))
    for cc, h in enumerate(hdr2, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr2))
    for r, row in enumerate(data2, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [6, 12, 14, 12, 10, 14, 9, 8, 9, 8, 8, 9, 11, 9, 7, 40])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)

    # ---- Sheet3 复检排期 ----
    ws = wb.create_sheet('复检排期')
    hdr3 = ['日期', '复检人时', '当日案件（通知号·商家·人时）', '锁品校验', '备注']
    data3 = []
    WD = {0: '周一', 1: '周二', 2: '周三', 3: '周四', 4: '周五'}
    for d in WINDOW:
        lst = day_plan[d]
        detail = '；'.join('%s·%s·%d人时' % (c['nid'], MM[c['mid']][1], c['hours']) for c in lst)
        lock_ok = '含锁品案件' if any(c['lock5'] for c in lst) else '—'
        data3.append([d.strftime('%Y-%m-%d') + '（%s）' % WD[d.weekday()],
                      '%d/%d人时' % (day_hours[d], DAY_CAP), detail, lock_ok,
                      '剩余产能%d人时' % (DAY_CAP - day_hours[d])])
    data3.append(['合计', '%d/%d人时' % (demand_after, CAP_TOTAL),
                  '排入%d件，延期%d件' % (len(scheduled), len(deferred)), '全部5级案件%d件均于11-06前完成' % len(lock_cases),
                  '可行'])
    write_title(ws, '复检排期表（窗口11-04~11-07，日产能18人时）', len(hdr3))
    for cc, h in enumerate(hdr3, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr3))
    for r, row in enumerate(data3, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [16, 12, 110, 30, 20])
    wrap_all(ws, min_row=2)

    # ---- Sheet4 延期申请 ----
    ws = wb.create_sheet('延期申请')
    hdr4 = ['通知号', '商家', '违规类型', '优先级', '影响面', '复检人时', '延期理由', '批准要求']
    data4 = []
    for c in deferred:
        data4.append([c['nid'], '%s(%s)' % (MM[c['mid']][1], c['mid']), c['vtype'], c['tier'],
                      '1级(非大促链接%d条)' % c['links'], '%d人时' % c['hours'],
                      '非大促链接+低优先级，冲刺期让位大促案件',
                      '治理经理批准+同步顺延整改期限至双11后'])
    write_title(ws, '延期复检申请（影响面1级且P2案件）', len(hdr4))
    for cc, h in enumerate(hdr4, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr4))
    for r, row in enumerate(data4, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [12, 14, 12, 8, 16, 9, 40, 40])
    wrap_all(ws, min_row=2)

    # ---- Sheet5 逾期与升级 ----
    ws = wb.create_sheet('逾期与升级')
    hdr5 = ['通知号', '商家', '违规类型', '类别', '关键天数', '升级/处置', '时限要求']
    data5 = []
    for c in sorted([c for c in cases if c['status'] == 'OVER'], key=lambda x: (-x['od'], x['nid'])):
        if c['s1'] >= 3:
            act = '扣6分+催告；11-05前未整改提交→报大促组冻结链接'
        else:
            act = '扣6分+催告；纳入大促后复检队列'
        data5.append([c['nid'], '%s(%s)' % (MM[c['mid']][1], c['mid']), c['vtype'],
                      '逾期未提交', '逾期%d天' % c['od'], act, '2025-11-05前'])
    for c in sorted([c for c in cases if c['status'] == 'LATE'], key=lambda x: x['nid']):
        data5.append([c['nid'], '%s(%s)' % (MM[c['mid']][1], c['mid']), c['vtype'],
                      '逾期提交待复检', '逾期提交%d天' % c['late_days'],
                      '扣3分+照常排入复检队列', '按排期复检'])
    for c in [c for c in cases if c['status'] == 'REJ']:
        data5.append([c['nid'], '%s(%s)' % (MM[c['mid']][1], c['mid']), c['vtype'],
                      '驳回二次整改', '二次整改窗口至%s' % fmt_d(c['resubmit_due']),
                      '限期二次提交；逾期→升级L2处置', '2025-11-07前'])
    write_title(ws, '逾期与升级清单（逾期未提交5+逾期提交4+驳回1）', len(hdr5))
    for cc, h in enumerate(hdr5, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr5))
    for r, row in enumerate(data5, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [12, 14, 12, 14, 20, 60, 14])
    wrap_all(ws, min_row=2)

    # ---- Sheet6 可行性校验 ----
    ws = wb.create_sheet('可行性校验')
    hdr6 = ['校验项', '数值', '判定', '说明']
    data6 = [
        ['复检总需求(原始)', '%d人时' % raw_demand, '—', '19件×复杂度折算'],
        ['可延期需求', '%d件%d人时' % (len(deferred), sum(c['hours'] for c in deferred)), '已剔除',
         '影响面1级且P2，延期至11-22起'],
        ['排期需求', '%d人时' % demand_after, '≤72人时', '可行'],
        ['窗口产能', '%d人时（4日×18人时）' % CAP_TOTAL, '—', '11-04~11-07'],
        ['逐日装填', '18/18/17/15人时', '均≤18人时', '当日产能未超'],
        ['锁品产能校验', '5级案件%d件共%d人时于11-04完成' % (len(lock_cases), sum(c['hours'] for c in lock_cases)),
         '≤54人时且≤11-06', '硬约束满足'],
        ['结论', '排程可行', '通过', '建议按排期执行+延期申请走批准'],
    ]
    write_title(ws, '排程可行性校验', len(hdr6))
    for cc, h in enumerate(hdr6, 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, len(hdr6))
    for r, row in enumerate(data6, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [18, 50, 14, 50])
    wrap_all(ws, min_row=2)

    # ---- Sheet7 口径说明 ----
    ws = wb.create_sheet('口径说明')
    bnd = [
        ('状态分布', '六态分母=42件整改通知；已通过8/待复检15/逾期提交4/整改中9/逾期未提交5/驳回1；未结34件'),
        ('优先级评分', 'S1影响面(链接数分档)×2+S2紧迫(剩余天数,已逾期=5)×2+S3复杂度(低1/中2/高3)；P0≥18/P1=12~17/P2≤11'),
        ('复检人时', '低1/中2/高5人时，按附件01复杂度折算；复检队列=待复检+逾期提交待复检19件'),
        ('排程规则', '排序=影响面5级锁品优先→综合分降序→期限升序→通知号；逐日≤18人时装填，单案不拆分，装不下顺延，允许次优先级补位'),
        ('锁品硬约束', '影响面5级（大促链接≥20）案件须11-06前完成复检，与优先级档无关；本批次4件均排入11-04'),
        ('延期规则', '影响面1级且P2案件（ZG对应2件）申请延期至2025-11-22起复检，须治理经理批准并顺延整改期限'),
        ('逾期口径', '逾期天数自整改期限次日起算至基准日；逾期未提交5件（od 1~6天），影响面≥3级4件须11-05前整改否则冻结'),
        ('复发与预警', '同商家同类型近12月（含本案）≥2次→复发7件升档复核；积分≥40且有逾期案件→冻结预警2家'),
        ('可行性', '排期需求68人时≤产能72人时；逐日18/18/17/15人时均未超18人时上限'),
    ]
    write_title(ws, '报告口径说明与边界判例', 2)
    for cc, h in enumerate(['口径项', '声明'], 1):
        ws.cell(row=2, column=cc, value=h)
    style_header(ws, 2, 2)
    for r, row in enumerate(bnd, 3):
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
    autowidth(ws, [16, 110])
    wrap_all(ws, min_row=2)
    wb.save(os.path.join(DEL, '双11前违规整改冲刺排期与跟踪报告.xlsx'))
    print('write deliverable', os.path.getsize(os.path.join(DEL, '双11前违规整改冲刺排期与跟踪报告.xlsx')))


# ================= stats.json =================
def write_stats():
    tier_count = {'P0': 0, 'P1': 0, 'P2': 0}
    for c in open_cases:
        tier_count[c['tier']] += 1
    stats = {
        'tid': TID,
        'scenario': '棉朵母婴跨境平台BloomBaby双11前集中整改冲刺：42件整改通知状态盘点+三维优先级评分排序+复检资源约束排期+延期/升级/复发预警',
        'timeline': {
            'notice_range': '2025-10-19~2025-10-28', 'rectify_days': RECTIFY_DAYS,
            'base_date': BASE.isoformat(), 'window': [d.isoformat() for d in WINDOW],
            'lock_day': LOCK_DAY.isoformat(), 'promo': '2025-11-08~2025-11-21',
            'defer_to': DEFER_TO,
        },
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705057207797092122 ability文本4个条目，去除旧后缀[4/6]后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'scale': {
            'cases_total': N, 'open_cases': len(open_cases),
            'status': status_count,
            'merchants': len(MERCHANTS), 'channels': len(CHANNELS),
        },
        'priority': {
            'queued': len(queue), 'scheduled': len(scheduled), 'deferred': len(deferred),
            'tier_open': tier_count,
            'score_rule': 'S1×2+S2×2+S3; P0≥18/P1 12-17/P2≤11',
            'lock5_cases': [{'nid': c['nid'], 'links': c['links'], 'score': c['score'],
                             'tier': c['tier'], 'day': c['sched_day'].isoformat()} for c in lock_cases],
        },
        'capacity': {
            'reviewers': len(REVIEWERS), 'daily_hours_per': DAILY_HOURS,
            'day_cap': DAY_CAP, 'window_days': len(WINDOW),
            'cap_total': CAP_TOTAL, 'cap_lock3d': CAP_LOCK,
            'raw_demand': raw_demand, 'defer_hours': sum(c['hours'] for c in deferred),
            'scheduled_demand': demand_after, 'feasible': feasible,
            'day_plan': {d.strftime('%Y-%m-%d'): {
                'hours': day_hours[d], 'cases': [c['nid'] for c in day_plan[d]]} for d in WINDOW},
        },
        'deferred_cases': [{'nid': c['nid'], 'mid': c['mid'], 'vtype': c['vtype'],
                            'score': c['score'], 'tier': c['tier'], 'hours': c['hours']} for c in deferred],
        'overdue': {
            'over_unsubmitted': [{'nid': c['nid'], 'od': c['od'], 's1': c['s1'],
                                  'freeze_risk': c['s1'] >= 3} for c in cases if c['status'] == 'OVER'],
            'late_submit': [{'nid': c['nid'], 'late_days': c['late_days']} for c in cases if c['status'] == 'LATE'],
            'rejected': [{'nid': c['nid'], 'resubmit_due': c['resubmit_due'].isoformat()} for c in cases if c['status'] == 'REJ'],
        },
        'recurrence': {
            'recur_open_count': len(recur_open),
            'recur_cases': [{'nid': c['nid'], 'mid': c['mid'], 'vtype': c['vtype'], 'hist': c['hist']} for c in recur_open],
        },
        'frozen_warn': [{'mid': m, 'name': n, 'points': p} for m, n, p in frozen_warn],
        'equations': {
            'status': '已通过8+待复检15+逾期提交4+整改中9+逾期未提交5+驳回1=42',
            'demand': '复检需求75人时=高13×5+中4×2+低2×1；延期7人时(Q13中2+Q15高5)→排期68人时',
            'capacity': '产能72人时=3人×6h×4日；逐日18/18/17/15人时',
            'lock5': '5级案件4件(Q1/Q5/Q12/Q14)共16人时全部排入11-04(第一日)',
        },
        'boundary_cases': [
            'Q14(售后承诺·links22·低复杂度)综合分17=P1档但影响面5级→受11-06锁品硬约束，排程时优先于综合分排序',
            'Q13/Q15为仅有的影响面1级且P2案件(links=0,dl11-07)→延期至11-22起复检',
            'L4(links0·高·dl10-31)综合分15=P1不属于延期范围(非P2)，占用复检产能',
            'O4(links0·中·逾期未提交)影响面1级→扣6分催告不冻结；O1/O2/O3/O5影响面≥3级→11-05前整改否则冻结',
            'J1驳回案件二次整改窗口=驳回日10-31后5个工作日→截止11-07',
            'P1~P8已通过案件不占复检产能，但计入状态分布与优先级全量排序参考',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 规模
    assert N == 42 and len(cases_sorted_notice) == 42
    # (商家,违规类型) 唯一性
    pairs = [(c['mid'], c['vtype']) for c in cases]
    assert len(pairs) == len(set(pairs)), '存在重复商家×违规类型'
    # 期限=通知+10
    for c in cases:
        assert c['deadline'] == c['notice'] + timedelta(days=RECTIFY_DAYS)
    # 状态分布
    assert status_count == {'PASS': 8, 'PEND': 15, 'LATE': 4, 'RECT': 9, 'OVER': 5, 'REJ': 1}
    # 队列与需求
    assert len(queue) == 19 and raw_demand == 75
    assert len(deferred) == 2 and demand_after == 68 and feasible
    assert sum(c['hours'] for c in deferred) == 7
    # 关键判例
    by_nid = {c['nid']: c for c in cases}
    # Q14 = M-2009售后承诺 PEND links22 低 → P1档5级
    q14 = [c for c in cases if c['mid'] == 'M-2009' and c['vtype'] == '售后承诺违规' and c['status'] == 'PEND'][0]
    assert q14['links'] == 22 and q14['tier'] == 'P1' and q14['lock5']
    assert q14['sched_day'] <= LOCK_DAY
    # 延期两件
    def_nids = {c['nid'] for c in deferred}
    assert len(def_nids) == 2
    for c in deferred:
        assert c['links'] == 0 and c['tier'] == 'P2'
    # 5级案件全部11-06前完成
    for c in lock_cases:
        assert c['sched_day'] in WINDOW[:3]
    # 逐日不超产能
    for d in WINDOW:
        assert day_hours[d] <= DAY_CAP
    assert sum(day_hours.values()) == demand_after == 68
    # 逾期天数
    overs = [c for c in cases if c['status'] == 'OVER']
    assert sorted(c['od'] for c in overs) == [1, 3, 4, 5, 6]
    assert len(over_high) == 4 and len(over_low) == 1
    # LATE 逾期提交天数
    lates = [c for c in cases if c['status'] == 'LATE']
    assert sorted(c['late_days'] for c in lates) == [1, 2, 2, 2]
    # REJ 二次整改截止 11-07
    rej = [c for c in cases if c['status'] == 'REJ'][0]
    assert rej['resubmit_due'] == date(2025, 11, 7)
    # 复发与预警
    assert len(recur_open) == 7
    assert len(frozen_warn) == 2
    assert {m for m, _, _ in frozen_warn} == {'M-2005', 'M-2012'}
    # 分档计数
    p0 = sum(1 for c in open_cases if c['tier'] == 'P0')
    p1 = sum(1 for c in open_cases if c['tier'] == 'P1')
    p2 = sum(1 for c in open_cases if c['tier'] == 'P2')
    assert (p0, p1, p2) == (18, 13, 3), (p0, p1, p2)
    # 工作日校验
    assert BASE.weekday() == 1 and all(d.weekday() < 5 for d in WINDOW)
    print('validate OK: cases=%d open=%d queue=%d sched=%d defer=%d demand=%d/%d day=%s p0/p1/p2=%d/%d/%d recur=%d warn=%d' % (
        N, len(open_cases), len(queue), len(scheduled), len(deferred),
        demand_after, CAP_TOTAL, {d.strftime('%m-%d'): day_hours[d] for d in WINDOW},
        p0, p1, p2, len(recur_open), len(frozen_warn)))


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('done tid=%s' % TID)


if __name__ == '__main__':
    main()
