#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037434088197930 评估客户影响程度（P2 meta_hit=false）
# 场景：棉朵BloomBaby单笔常规客户投诉影响评估。2025-12-08双11后客服周复盘，
# 当日新受理10张单笔投诉工单，逐单按客户价值/投诉历史/传播半径/安全敏感度
# 四维评分→影响等级分档（低/中/高/重大）→响应优先级排序。
# 与T7（批量聚集评估）、T9（VIP高净值评估）差异化：本批均为普通/银卡常规客户、
# 单笔工单逐单评估，不做聚类聚合、不含金卡/VIP口径。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys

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

TID = '7709037434088197930'
BATCH_DATE = '2025-12-08'
HISTORY_START = '2024-12-08'  # 近12月窗口下界（含）
MARGIN = 0.35          # 母婴品类综合毛利率假设（IMP-02）
RETENTION = {'新客': 1.5, '成长期': 2.5, '成熟期': 3.0, '衰退期': 1.0}
GIFT_NOTE = '常规客户口径：本批会员等级仅普通/银卡，不含金卡及以上VIP客户'

MONTHS = ['2024-12', '2025-01', '2025-02', '2025-03', '2025-04', '2025-05',
          '2025-06', '2025-07', '2025-08', '2025-09', '2025-10', '2025-11']

# ============================================================
# 主数据：10张单笔投诉工单 × 10个常规客户。
# 全部原始字段为输入，CLV/各维得分/等级/优先级均由本脚本重算。
# ============================================================
CASES = [
    # ---------- W01 奶粉疑似过敏：重大（安全健康+高传播+黑猫受理） ----------
    dict(case='W01', ticket='TK-20251208-001', cust='C-1001',
         channel_in='黑猫投诉', cat='奶粉', item='奶粉-疑似过敏反应',
         order='SO-88213', order_amt=426.00, recv='2025-12-08 09:12',
         safety='是', complaint_type='安全健康类',
         demand='称宝宝饮用后全身起疹，要求检测报告并赔偿就医费用',
         member='银卡', stage='成熟期', reg='2022-03-18', bind_ch='天猫', city='杭州',
         gmv12=12800.00, orders12=55, active_months=['2024-12', '2025-01', '2025-02',
                     '2025-03', '2025-04', '2025-05', '2025-07', '2025-08',
                     '2025-09', '2025-10', '2025-11'],
         history=[('2025-11-08', '出行装备-物流延迟', '中', '未结', '否'),
                  ('2025-07-19', '纸尿裤-退货运费争议', '低', '已结', '否'),
                  ('2025-05-02', '奶粉-发票抬头错误', '低', '已结', '否'),
                  ('2025-03-14', '玩具-掉漆', '中', '已结', '否')],
         social=[('小红书', '2025-12-07 21:34', '宝宝喝了棉朵这款奶粉全身起疹，急需核实',
                  52300, 21400, 12800, 11500),
                 ('微博', '2025-12-08 08:12', '吐槽棉朵BloomBaby奶粉过敏事件',
                  8400, 2100, 600, 900)],
         review=('天猫', '差评', '2025-12-08', '宝宝喝完起疹子，客服一直推诿', '含投诉词'),
         exposure=('黑猫投诉', '已受理', '2025-12-07', '奶粉过敏投诉已被平台受理并分配专员')),
    # ---------- W02 辅食配料表/检测报告争议：高（食品安全+社媒+黑猫受理） ----------
    dict(case='W02', ticket='TK-20251208-002', cust='C-1002',
         channel_in='天猫', cat='辅食', item='辅食-配料表与检测报告争议',
         order='SO-90117', order_amt=268.50, recv='2025-12-08 09:47',
         safety='否', complaint_type='食品安全类',
         demand='质疑辅食配料表与第三方检测报告不一致，要求公开检测报告原件',
         member='普通', stage='成长期', reg='2024-06-02', bind_ch='天猫', city='杭州',
         gmv12=5600.00, orders12=22, active_months=['2024-12', '2025-01', '2025-03',
                     '2025-04', '2025-06', '2025-08', '2025-10', '2025-11'],
         history=[('2025-10-21', '辅食-临期', '低', '已结', '否'),
                  ('2025-06-15', '玩具-掉漆', '低', '已结', '否'),
                  ('2025-02-09', '出行装备-快递破损', '低', '已结', '否')],
         social=[('小红书', '2025-12-06 19:02', '棉朵辅食配料表和检测报告对不上？',
                  18200, 8900, 5100, 1900)],
         review=('天猫', '差评', '2025-12-07', '配料表成分与宣传不符，检测报告存疑', '含投诉词'),
         exposure=('黑猫投诉', '已受理', '2025-12-07', '辅食检测争议投诉已被平台受理')),
    # ---------- W03 纸尿裤红疹：总分59属中档→IMP-04安全健康硬规则升级高+未结顺延P0 ----------
    dict(case='W03', ticket='TK-20251208-003', cust='C-1003',
         channel_in='京东', cat='纸尿裤', item='纸尿裤-红疹过敏',
         order='SO-77452', order_amt=359.00, recv='2025-12-08 10:05',
         safety='是', complaint_type='安全健康类',
         demand='称宝宝使用后臀部红疹加重，要求退一赔三并提供材质检测',
         member='银卡', stage='成熟期', reg='2021-11-25', bind_ch='京东', city='宁波',
         gmv12=7400.00, orders12=31, active_months=['2024-12', '2025-01', '2025-02',
                     '2025-03', '2025-04', '2025-06', '2025-07', '2025-08',
                     '2025-09', '2025-10'],
         history=[('2025-10-12', '纸尿裤-尺码偏大', '中', '已结', '否'),
                  ('2025-07-30', '纸尿裤-包装破损', '低', '已结', '否'),
                  ('2025-04-18', '出行装备-物流延迟', '中', '未结', '否'),
                  ('2025-01-22', '奶粉-发票问题', '低', '已结', '否')],
         social=[],
         review=('京东', '无评价', '-', '客户未留平台评价', '无'),
         exposure=('黑猫投诉', '未受理', '2025-12-08', '已提交黑猫投诉，平台尚未受理')),
    # ---------- W04 提篮物流延迟：总分29属低档→IMP-07同事项重复投诉升级中 ----------
    dict(case='W04', ticket='TK-20251208-004', cust='C-1004',
         channel_in='天猫', cat='出行装备', item='出行装备-提篮物流延迟',
         order='SO-91560', order_amt=1280.00, recv='2025-12-08 10:32',
         safety='否', complaint_type='服务物流类',
         demand='双11提篮订单迟迟未发货，要求尽快发货并说明物流节点',
         member='普通', stage='成长期', reg='2025-04-11', bind_ch='天猫', city='杭州',
         gmv12=2600.00, orders12=5, active_months=['2025-09', '2025-10', '2025-11'],
         history=[('2025-10-19', '出行装备-提篮物流延迟', '中', '已结', '是'),
                  ('2025-06-27', '出行装备-提篮物流延迟', '中', '已结', '是')],
         social=[],
         review=('天猫', '无评价', '-', '客户未留平台评价', '无'),
         exposure=None),
    # ---------- W05 玩具尺寸不符：中（商品质量+小红书低互动） ----------
    dict(case='W05', ticket='TK-20251208-005', cust='C-1005',
         channel_in='抖音', cat='玩具', item='玩具-尺寸规格不符',
         order='SO-66821', order_amt=199.00, recv='2025-12-08 11:08',
         safety='否', complaint_type='商品质量类',
         demand='实物尺寸与页面标注不符，宝宝无法正常使用，要求退换',
         member='普通', stage='成长期', reg='2024-09-14', bind_ch='抖音', city='苏州',
         gmv12=4800.00, orders12=16, active_months=['2024-12', '2025-02', '2025-04',
                     '2025-06', '2025-08', '2025-10', '2025-11'],
         history=[('2025-11-15', '洗护-过期', '中', '已结', '否'),
                  ('2025-08-03', '出行装备-快递丢件', '中', '已结', '否'),
                  ('2025-05-21', '奶粉-发票问题', '低', '已结', '否'),
                  ('2025-02-11', '纸尿裤-退货运费争议', '低', '已结', '否')],
         social=[('小红书', '2025-12-05 20:47', '棉朵这款益智玩具实物比页面小一圈',
                  620, 340, 160, 80)],
         review=('抖音', '无评价', '-', '客户未留平台评价', '无'),
         exposure=None),
    # ---------- W06 疑似二手拆封纸尿裤：中（低价值客户+差评+黑猫未受理） ----------
    dict(case='W06', ticket='TK-20251208-006', cust='C-1006',
         channel_in='抖音', cat='纸尿裤', item='纸尿裤-疑似二手拆封',
         order='SO-70234', order_amt=146.00, recv='2025-12-08 11:26',
         safety='否', complaint_type='商品质量类',
         demand='怀疑收到二手拆封纸尿裤，要求检测并按假货处理',
         member='普通', stage='衰退期', reg='2022-08-30', bind_ch='抖音', city='杭州',
         gmv12=1350.00, orders12=9, active_months=['2025-04', '2025-11'],
         history=[('2025-09-08', '纸尿裤-尺码偏小', '低', '已结', '否'),
                  ('2025-04-16', '奶粉-临期', '低', '已结', '否')],
         social=[('小红书', '2025-12-04 16:20', '收到的棉朵纸尿裤好像是拆封二手货',
                  720, 430, 210, 140)],
         review=('抖音', '差评', '2025-12-07', '怀疑是二手拆封货，已联系客服无果', '含投诉词'),
         exposure=('黑猫投诉', '未受理', '2025-12-08', '已提交黑猫投诉，平台尚未受理')),
    # ---------- W07 客服态度/退货纠纷：中（高价值高频投诉但无传播，未结×2→P1） ----------
    dict(case='W07', ticket='TK-20251208-007', cust='C-1007',
         channel_in='小程序', cat='洗护', item='洗护-退货纠纷客服态度',
         order='SO-55098', order_amt=318.00, recv='2025-12-08 13:44',
         safety='否', complaint_type='服务物流类',
         demand='退货被以过保为由拒绝，客服态度恶劣，要求主管介入',
         member='银卡', stage='成熟期', reg='2021-05-09', bind_ch='小程序', city='上海',
         gmv12=9800.00, orders12=40, active_months=['2024-12', '2025-01', '2025-02',
                     '2025-03', '2025-04', '2025-05', '2025-06', '2025-07',
                     '2025-08', '2025-09', '2025-10', '2025-11'],
         history=[('2025-11-20', '洗护-过敏', '高', '已结', '否'),
                  ('2025-09-14', '出行装备-物流延迟', '中', '未结', '否'),
                  ('2025-07-02', '奶粉-发票抬头错误', '低', '已结', '否'),
                  ('2025-05-11', '辅食-赠品少发', '中', '未结', '否'),
                  ('2025-03-19', '洗护-尺码咨询', '低', '已结', '否'),
                  ('2025-01-08', '出行装备-快递破损', '中', '已结', '否')],
         social=[],
         review=('天猫', '中评', '2025-12-06', '东西还行，但退货被拒且客服态度差', '含投诉词'),
         exposure=None),
    # ---------- W08 发票与价格争议：低 ----------
    dict(case='W08', ticket='TK-20251208-008', cust='C-1008',
         channel_in='京东', cat='奶粉', item='奶粉-发票与价格争议',
         order='SO-33871', order_amt=589.00, recv='2025-12-08 14:15',
         safety='否', complaint_type='服务物流类',
         demand='称下单价与结算价不一致，要求说明差价原因并更正发票',
         member='普通', stage='成长期', reg='2024-03-22', bind_ch='京东', city='杭州',
         gmv12=3200.00, orders12=11, active_months=['2024-12', '2025-02', '2025-05',
                     '2025-07', '2025-10', '2025-11'],
         history=[('2025-08-25', '出行装备-快递延迟', '低', '已结', '否')],
         social=[],
         review=('京东', '无评价', '-', '客户未留平台评价', '无'),
         exposure=None),
    # ---------- W09 辅食赠品缺失：低（新客小基数投诉率高但影响有限） ----------
    dict(case='W09', ticket='TK-20251208-009', cust='C-1009',
         channel_in='门店', cat='辅食', item='辅食-赠品缺失',
         order='SO-M2331', order_amt=159.00, recv='2025-12-08 15:02',
         safety='否', complaint_type='服务物流类',
         demand='门店购买辅食赠品未随单发放，要求补发或退款赠品价值',
         member='普通', stage='新客', reg='2025-10-19', bind_ch='门店', city='杭州',
         gmv12=890.00, orders12=3, active_months=['2025-11'],
         history=[('2025-10-28', '辅食-临期咨询', '低', '已结', '否')],
         social=[],
         review=('小程序', '无评价', '-', '客户未留平台评价', '无'),
         exposure=None),
    # ---------- W10 满减规则争议+12315：总分59属中档→IMP-05监管曝光硬规则升级高 ----------
    dict(case='W10', ticket='TK-20251208-010', cust='C-1010',
         channel_in='抖音', cat='纸尿裤', item='纸尿裤-满减活动规则争议',
         order='SO-41902', order_amt=445.00, recv='2025-12-08 15:36',
         safety='否', complaint_type='服务物流类',
         demand='称满减凑单规则与页面宣传不符，多付差价，要求退差并公开规则',
         member='银卡', stage='衰退期', reg='2020-12-08', bind_ch='抖音', city='宁波',
         gmv12=6100.00, orders12=24, active_months=['2024-12', '2025-02', '2025-05',
                     '2025-08', '2025-11'],
         history=[('2025-11-26', '纸尿裤-尺码偏大', '中', '已结', '否'),
                  ('2025-07-14', '出行装备-快递破损', '中', '已结', '否'),
                  ('2025-03-30', '奶粉-发票问题', '低', '已结', '否')],
         social=[('小红书', '2025-12-07 09:41', '棉朵满减凑单规则太坑，差点被套路',
                  14200, 6900, 4100, 2800)],
         review=('抖音', '差评', '2025-12-08', '满减规则与宣传不符，客服解释不清', '含投诉词'),
         exposure=('12315', '已登记', '2025-12-08', '消费者已向12315平台登记投诉')),
]

CASE_IDS = [c['case'] for c in CASES]

# ============================================================
# 评分模型（IMP-01~08，全部由附件05固化）
# ============================================================
def clv_of(c):
    """CLV=近12月GMV×毛利率0.35×留存年限系数（按生命周期阶段）。"""
    return c['gmv12'] * MARGIN * RETENTION[c['stage']]


def active_month_count(c):
    return len(c['active_months'])


def past_count(c):
    return len(c['history'])


def open_tickets(c):
    return sum(1 for h in c['history'] if h[3] == '未结')


def max_grade(c):
    order = {'低': 0, '中': 1, '高': 2, '重大': 3}
    return max((h[2] for h in c['history']), key=lambda g: order[g])


def same_issue_count(c):
    """同事项投诉次数（含当前工单）：当前事项与历史事项标签精确匹配计数+1。"""
    return 1 + sum(1 for h in c['history'] if h[1] == c['item'])


# ---------- D1 客户价值（满分30） ----------
def score_clv(c):
    v = clv_of(c)
    if v >= 10000:
        return 18, f'CLV={v:.2f}元≥10000'
    if v >= 5000:
        return 14, f'CLV={v:.2f}元∈[5000,10000)'
    if v >= 2000:
        return 10, f'CLV={v:.2f}元∈[2000,5000)'
    if v >= 800:
        return 6, f'CLV={v:.2f}元∈[800,2000)'
    return 3, f'CLV={v:.2f}元<800'


def score_member(c):
    return (6, '银卡会员') if c['member'] == '银卡' else (4, '普通会员')


def score_repurchase(c):
    n = active_month_count(c)
    if n >= 10:
        return 6, f'复购月数{n}≥10'
    if n >= 7:
        return 4, f'复购月数{n}∈[7,9]'
    if n >= 4:
        return 2, f'复购月数{n}∈[4,6]'
    return 0, f'复购月数{n}<4'


def score_d1(c):
    a, an = score_clv(c)
    b, bn = score_member(c)
    d, dn = score_repurchase(c)
    return a + b + d, [(a, an), (b, bn), (d, dn)]


# ---------- D2 投诉历史（满分25，历史投诉不含当前工单） ----------
def score_hist_count(c):
    n = past_count(c)
    if n >= 5:
        return 10, f'近12月历史投诉{n}次≥5'
    if n >= 3:
        return 8, f'近12月历史投诉{n}次∈[3,4]'
    if n == 2:
        return 5, f'近12月历史投诉2次'
    if n == 1:
        return 2, '近12月历史投诉1次'
    return 0, '近12月无历史投诉'


def score_complaint_rate(c):
    n = past_count(c)
    rate = n / c['orders12']
    pct = rate * 100
    if pct >= 15:
        return 8, f'投诉率{pct:.1f}%≥15%（{n}/{c["orders12"]}）'
    if pct >= 8:
        return 5, f'投诉率{pct:.1f}%∈[8%,15%)（{n}/{c["orders12"]}）'
    if pct >= 3:
        return 2, f'投诉率{pct:.1f}%∈[3%,8%)（{n}/{c["orders12"]}）'
    return 0, f'投诉率{pct:.1f}%<3%（{n}/{c["orders12"]}）'


def score_hist_grade(c):
    g = max_grade(c)
    return {'重大': 7, '高': 4, '中': 2, '低': 0}[g], f'历史最高处理等级={g}'


def score_d2(c):
    a, an = score_hist_count(c)
    b, bn = score_complaint_rate(c)
    d, dn = score_hist_grade(c)
    return a + b + d, [(a, an), (b, bn), (d, dn)]


# ---------- D3 传播半径（满分30） ----------
def score_social(c):
    if not c['social']:
        return 0, '无社媒发帖'
    best = max(sum(p[3:7]) for p in c['social'])
    n_posts = len(c['social'])
    if best >= 100000:
        return 14, f'社媒最高单帖互动量{best}≥100000（{n_posts}帖取最高）'
    if best >= 10000:
        return 10, f'社媒最高单帖互动量{best}∈[10000,100000)（{n_posts}帖取最高）'
    if best >= 1000:
        return 6, f'社媒最高单帖互动量{best}∈[1000,10000)（{n_posts}帖取最高）'
    return 3, f'社媒最高单帖互动量{best}<1000（{n_posts}帖取最高）'


def score_review(c):
    star, kw = c['review'][1], c['review'][4]
    if star == '差评' and kw == '含投诉词':
        return 8, f"{c['review'][0]}差评含投诉/质量关键词"
    if star == '差评':
        return 5, f"{c['review'][0]}普通差评"
    if star == '中评':
        return 2, f"{c['review'][0]}中评提及投诉内容"
    return 0, f"{c['review'][0]}无有效评价"


def score_exposure(c):
    if not c['exposure']:
        return 0, '无外部曝光'
    ch, status = c['exposure'][0], c['exposure'][1]
    if ch == '媒体' or ch == '12315':
        return 8, f'{ch}{status}（外部曝光最高档）'
    if status == '已受理':
        return 6, '黑猫投诉已受理'
    if status == '未受理':
        return 3, '黑猫投诉已提交未受理'
    return 0, f'{ch}{status}'


def score_d3(c):
    a, an = score_social(c)
    b, bn = score_review(c)
    d, dn = score_exposure(c)
    return a + b + d, [(a, an), (b, bn), (d, dn)]


# ---------- D4 安全与健康敏感度（满分15） ----------
D4_MAP = {'安全健康类': 15, '食品安全类': 10, '商品质量类': 5, '服务物流类': 0}


def score_d4(c):
    return D4_MAP[c['complaint_type']], f"投诉类型={c['complaint_type']}"


# ---------- 总分→分数档位 ----------
def score_band(total):
    if total >= 80:
        return '重大'
    if total >= 60:
        return '高'
    if total >= 40:
        return '中'
    return '低'


GRADE_UP = {'低': '中', '中': '高', '高': '重大', '重大': '重大'}
PRIORITY = {'重大': 'P0', '高': 'P1', '中': 'P2', '低': 'P3'}
SLA = {'P0': '2小时', 'P1': '8小时', 'P2': '24小时', 'P3': '48小时'}
HANDLER = {'P0': '客服主管+危机公关组', 'P1': '客服主管', 'P2': '一线客服专员+跟进专员',
           'P3': '一线客服专员'}


def evaluate(c):
    d1, d1_sub = score_d1(c)
    d2, d2_sub = score_d2(c)
    d3, d3_sub = score_d3(c)
    d4, d4_note = score_d4(c)
    total = d1 + d2 + d3 + d4
    band = score_band(total)
    hard = []
    if c['complaint_type'] == '安全健康类':
        hard.append('IMP-04')
    if c['exposure'] and c['exposure'][0] in ('媒体', '12315'):
        hard.append('IMP-05')
    if same_issue_count(c) >= 2:
        hard.append('IMP-07')
    if open_tickets(c) > 0:
        hard.append('IMP-08')
    # 硬规则校正：IMP-04/05 提升等级下限至高；IMP-07 上调一档
    final = band
    route = '分数档位'
    if 'IMP-04' in hard or 'IMP-05' in hard:
        if score_band_rank(final) < score_band_rank('高'):
            final = '高'
            route = 'IMP-04/05硬规则升级'
    if 'IMP-07' in hard and final != '重大':
        final = GRADE_UP[final]
        route = 'IMP-07同事项重复升级' if route == '分数档位' else route + '+IMP-07'
    pr = PRIORITY[final]
    if 'IMP-08' in hard and pr != 'P0':
        order = ['P3', 'P2', 'P1', 'P0']
        pr = order[order.index(pr) + 1]
        route += '+IMP-08优先级顺延'
    return dict(d1=d1, d1_sub=d1_sub, d2=d2, d2_sub=d2_sub, d3=d3, d3_sub=d3_sub,
                d4=d4, d4_note=d4_note, total=total, band=band, hard=hard,
                final=final, priority=pr, sla=SLA[pr], handler=HANDLER[pr], route=route)


def score_band_rank(b):
    return {'低': 0, '中': 1, '高': 2, '重大': 3}[b]


RESULT = {c['case']: evaluate(c) for c in CASES}
RANK = sorted(CASE_IDS,
              key=lambda k: (['P0', 'P1', 'P2', 'P3'].index(RESULT[k]['priority']),
                             -RESULT[k]['total'], CASE_IDS.index(k)))
RANK_NO = {k: i + 1 for i, k in enumerate(RANK)}


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


def monthly_amounts(c):
    """把近12月GMV按复购月数确定性分摊到活跃月份，合计严格等于gmv12。"""
    n = len(c['active_months'])
    total = c['gmv12']
    if n == 1:
        return {c['active_months'][0]: round(total, 2)}
    base = round(total / n, 2)
    out = {}
    acc = 0.0
    for i, m in enumerate(c['active_months']):
        if i == n - 1:
            out[m] = round(total - acc, 2)
        else:
            amt = round(base * (1.0 + ((i * 13 + CASE_IDS.index(c['case'])) % 5 - 2) * 0.04), 2)
            out[m] = amt
            acc += amt
    # 修正尾差：确保合计=total
    diff = round(total - sum(out.values()), 2)
    out[c['active_months'][-1]] = round(out[c['active_months'][-1]] + diff, 2)
    return out


def monthly_orders(c, gmv_map):
    """月度订单数按GMV占比分摊，总数严格等于orders12。"""
    total = c['orders12']
    g = sum(gmv_map.values())
    keys = list(gmv_map.keys())
    out = {}
    acc = 0
    for i, m in enumerate(keys):
        if i == len(keys) - 1:
            out[m] = total - acc
        else:
            v = max(1, round(gmv_map[m] / g * total))
            out[m] = v
            acc += v
    if out[keys[-1]] < 1:
        out[keys[-1]] = 1
    return out


# ============================================================
# 附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01 投诉工单与客户档案 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    tk_rows = [[c['ticket'], c['case'], c['cust'], c['channel_in'], c['cat'],
                c['item'], c['order'], f"{c['order_amt']:.2f}", c['recv'],
                c['complaint_type'], c['safety'], c['demand']] for c in CASES]
    write_table(wb, '工单清单', f'2025-12-08新受理单笔投诉工单清单（{BATCH_DATE}，共10张）',
                ['工单号', '工单标记', '客户ID', '受理渠道', '商品品类', '投诉事项',
                 '关联订单号', '订单金额元', '受理时间', '投诉类型大类', '安全健康标记', '客户诉求摘要'],
                tk_rows, [18, 8, 10, 10, 10, 18, 12, 10, 18, 12, 12, 52])
    cust_rows = [[c['cust'], c['case'], c['member'], c['stage'], c['reg'], c['bind_ch'],
                  c['city'], c['orders12'], GIFT_NOTE] for c in CASES]
    write_table(wb, '客户基础档案', '投诉客户基础档案（常规客户口径）',
                ['客户ID', '工单标记', '会员等级', '生命周期阶段', '注册时间', '绑定渠道',
                 '所在城市', '近12月订单数', '客户口径说明'],
                cust_rows, [10, 8, 10, 12, 12, 10, 8, 14, 46])
    write_table(wb, '字段口径说明', '工单与客户档案字段口径',
                ['字段', '口径'], [
                    ['工单号', '客服系统受理流水号，2025-12-08当日新受理单笔工单'],
                    ['投诉事项', '投诉类型+细分问题的组合标签，用于IMP-07同事项重复判定'],
                    ['投诉类型大类', '安全健康类/食品安全类/商品质量类/服务物流类，决定D4得分'],
                    ['安全健康标记', '投诉内容涉及婴幼儿安全或健康的标记为「是」，命中IMP-04'],
                    ['会员等级', '普通/银卡；本批不含金卡及以上VIP客户（VIP口径由专项流程评估）'],
                    ['生命周期阶段', '新客/成长期/成熟期/衰退期，按注册时长+近12月消费活跃度判定'],
                    ['受理渠道', '客户发起投诉的渠道：天猫/京东/抖音/小程序/门店/黑猫投诉'],
                ], [20, 90])
    wb.save(os.path.join(ATT, '附件01_投诉工单与客户档案.xlsx'))

    # ---------- 附件02 客户消费与生命周期价值 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gmv_rows = []
    order_rows = []
    for c in CASES:
        gm = monthly_amounts(c)
        om = monthly_orders(c, gm)
        c['_gmv_map'] = gm
        c['_order_map'] = om
        for m in MONTHS:
            gmv_rows.append([c['cust'], c['case'], m, gm.get(m, 0.00), om.get(m, 0)])
            order_rows.append([c['cust'], m, gm.get(m, 0.00), om.get(m, 0)])
    write_table(wb, '月度消费明细', '近12月（2024-12~2025-11）月度消费明细',
                ['客户ID', '工单标记', '月份', 'GMV元', '订单数'],
                gmv_rows, [10, 8, 10, 12, 10])
    val_rows = []
    for c in CASES:
        gm = c['_gmv_map']
        val_rows.append([c['cust'], c['case'], c['member'], c['stage'],
                         round(sum(gm.values()), 2), c['orders12'], active_month_count(c),
                         round(clv_of(c), 2), score_clv(c)[0]])
    write_table(wb, '客户价值汇总', '客户价值汇总（CLV=近12月GMV×0.35×留存系数）',
                ['客户ID', '工单标记', '会员等级', '生命周期阶段', '近12月GMV元',
                 '近12月订单数', '复购月数', 'CLV估算元', 'CLV得分'],
                val_rows, [10, 8, 10, 12, 14, 14, 10, 14, 10])
    write_table(wb, '口径说明', '客户价值与CLV口径',
                ['项目', '口径'], [
                    ['近12月GMV', '2024-12-08~2025-11-30消费金额合计，与月度明细合计一致'],
                    ['复购月数', '近12月内GMV>0的自然月数量，0订单月不计'],
                    ['CLV估算', 'CLV=近12月GMV×毛利率0.35×留存年限系数；系数：新客1.5/成长期2.5/成熟期3.0/衰退期1.0'],
                    ['CLV分档', '≥10000→18；[5000,10000)→14；[2000,5000)→10；[800,2000)→6；<800→3'],
                    ['会员等级分', '银卡→6；普通→4'],
                    ['复购月数分', '≥10→6；[7,9]→4；[4,6]→2；<4→0'],
                    ['生命周期阶段', '新客=注册<6月且复购月数≤2；成长期=注册6月~2年或复购月数3~9；成熟期=注册>2年且复购月数≥10；衰退期=曾活跃但近12月复购月数≤5'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件02_客户消费与生命周期价值.xlsx'))

    # ---------- 附件03 历史投诉记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hist_rows = []
    for c in CASES:
        for h in c['history']:
            hist_rows.append([c['cust'], c['case'], h[0], h[1], h[2], h[3],
                              '是' if h[4] == '是' else '否'])
    write_table(wb, '历史投诉明细', '近12月历史投诉明细（不含2025-12-08当前工单）',
                ['客户ID', '工单标记', '投诉日期', '投诉事项', '处理等级', '状态', '是否同事项'],
                hist_rows, [10, 8, 12, 18, 10, 8, 12])
    stat_rows = []
    for c in CASES:
        n = past_count(c)
        rate = n / c['orders12'] * 100
        stat_rows.append([c['cust'], c['case'], n, c['orders12'],
                          f'{rate:.1f}%', max_grade(c), open_tickets(c),
                          same_issue_count(c), c['item']])
    write_table(wb, '投诉统计汇总', '客户投诉历史统计（评估输入）',
                ['客户ID', '工单标记', '近12月历史投诉次数', '近12月订单数', '投诉率',
                 '历史最高处理等级', '未结工单数', '同事项投诉次数含本次', '当前投诉事项'],
                stat_rows, [10, 8, 16, 14, 10, 16, 12, 18, 20])
    write_table(wb, '口径说明', '投诉历史口径',
                ['项目', '口径'], [
                    ['历史投诉次数', '2024-12-08~2025-12-07受理的投诉工单数，不含当前工单'],
                    ['投诉率', '近12月历史投诉次数÷近12月订单数'],
                    ['历史最高处理等级', '历史投诉中处理等级的最高档（低/中/高/重大）'],
                    ['未结工单数', '状态为「未结/处理中」的历史工单数，命中IMP-08'],
                    ['同事项投诉次数', '当前工单事项与历史投诉事项标签精确匹配的累计次数（含本次），≥2命中IMP-07'],
                    ['处理等级', '历史工单当时的处理等级结论，用于D2c取分'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件03_历史投诉记录.xlsx'))

    # ---------- 附件04 传播与舆情信号 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    soc_rows = []
    for c in CASES:
        for s in c['social']:
            inter = sum(s[3:7])
            soc_rows.append([c['ticket'], c['case'], s[0], s[1], s[2],
                             s[3], s[4], s[5], s[6], inter])
    write_table(wb, '社媒传播明细', '投诉相关社媒发帖明细（互动量=点赞+评论+收藏+转发）',
                ['工单号', '工单标记', '平台', '发布时间', '内容摘要', '点赞', '评论',
                 '收藏', '转发', '互动量合计'],
                soc_rows, [18, 8, 10, 18, 44, 10, 10, 10, 10, 12])
    rev_rows = []
    for c in CASES:
        r = c['review']
        rev_rows.append([c['ticket'], c['case'], r[0], r[1], r[2], r[3], r[4]])
    write_table(wb, '平台评价明细', '投诉客户主购渠道平台评价状态',
                ['工单号', '工单标记', '平台', '评价星级', '评价时间', '评价摘要', '关键词标记'],
                rev_rows, [18, 8, 10, 10, 12, 52, 14])
    exp_rows = []
    for c in CASES:
        if c['exposure']:
            e = c['exposure']
            exp_rows.append([c['ticket'], c['case'], e[0], e[1], e[2], e[3]])
        else:
            exp_rows.append([c['ticket'], c['case'], '无', '-', '-', '未监测到外部曝光'])
    write_table(wb, '外部曝光记录', '投诉外部曝光渠道记录（黑猫投诉/12315/媒体）',
                ['工单号', '工单标记', '曝光渠道', '状态', '记录时间', '记录摘要'],
                exp_rows, [18, 8, 12, 10, 12, 56])
    write_table(wb, '口径说明', '传播与舆情口径',
                ['项目', '口径'], [
                    ['社媒互动量', '单帖互动量=点赞+评论+收藏+转发；同一工单多帖取最高单帖互动量分档'],
                    ['社媒分档', '≥100000→14；[10000,100000)→10；[1000,10000)→6；<1000→3；无发帖→0'],
                    ['平台差评', '差评且含投诉/质量关键词→8；普通差评→5；中评提及→2；无有效评价→0'],
                    ['外部曝光', '媒体报道/12315登记→8；黑猫投诉已受理→6；黑猫投诉未受理→3；无→0；同工单多渠道取最高单一来源'],
                    ['舆情监测窗口', '2025-12-01~2025-12-08全渠道监测'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件04_传播与舆情信号.xlsx'))

    # ---------- 附件05 影响评估规则与决策口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['IMP-01', '评估维度与权重', '四维评分：D1客户价值30+D2投诉历史25+D3传播半径30+D4安全敏感度15，合计满分100。', '权重不可调整'],
        ['IMP-02', '分档取值', 'D1：CLV分18/14/10/6/3+会员分6/4+复购月数分6/4/2/0；D2：投诉次数分10/8/5/2/0+投诉率分8/5/2/0+历史等级分7/4/2/0；D3：社媒分14/10/6/3/0+差评分8/5/2/0+曝光分8/6/3/0；D4：安全健康15/食品安全10/商品质量5/服务物流0。', '各维只取最高命中档'],
        ['IMP-03', '等级分档', '总分≥80→重大；[60,80)→高；[40,60)→中；<40→低。分档为初判，须经IMP-04/05/07/08校正。', '硬规则优先于分数'],
        ['IMP-04', '安全健康硬规则', '投诉类型=安全健康类（过敏/呛咳/异物/质量安全召回级）→影响等级下限为高，无论总分档位；工单标记「安全健康-优先处置」。', '母婴品类高敏感度'],
        ['IMP-05', '监管媒体硬规则', '存在媒体报道或12315登记→影响等级下限为高，无论总分档位。', '监管曝光一票升级'],
        ['IMP-06', '响应优先级矩阵', '重大→P0立即响应（SLA2h，主管+危机公关）；高→P1优先响应（SLA8h，主管）；中→P2常规响应（SLA24h，一线+跟进）；低→P3标准响应（SLA48h，一线）。', '等级与优先级一一对应'],
        ['IMP-07', '同事项重复投诉', '同一客户近12月内对同一投诉事项累计投诉≥2次（含当前工单）→影响等级上调一档（低→中、中→高、高→重大，重大不再上调）。', '重复投诉=未解决信号'],
        ['IMP-08', '未结工单顺延', '存在未结投诉工单→响应优先级顺延一档（P3→P2、P2→P1、P1→P0，P0不变），SLA与处理人随之调整。', '未结工单优先回访'],
    ]
    write_table(wb, '评分规则总表', '投诉影响评估规则IMP-01~08',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules, [12, 20, 100, 26])
    write_table(wb, '分档取值表', '四维评分分档取值速查',
                ['维度', '子项', '分档', '得分', '说明'], [
                    ['D1客户价值', 'CLV估算', '≥10000元', 18, 'CLV=近12月GMV×0.35×留存系数'],
                    ['D1客户价值', 'CLV估算', '[5000,10000)元', 14, '同上'],
                    ['D1客户价值', 'CLV估算', '[2000,5000)元', 10, '同上'],
                    ['D1客户价值', 'CLV估算', '[800,2000)元', 6, '同上'],
                    ['D1客户价值', 'CLV估算', '<800元', 3, '同上'],
                    ['D1客户价值', '会员等级', '银卡', 6, '常规客户上限，不含金卡/VIP'],
                    ['D1客户价值', '会员等级', '普通', 4, '—'],
                    ['D1客户价值', '复购月数', '≥10个月', 6, '近12月GMV>0的月数'],
                    ['D1客户价值', '复购月数', '[7,9]个月', 4, '—'],
                    ['D1客户价值', '复购月数', '[4,6]个月', 2, '—'],
                    ['D1客户价值', '复购月数', '<4个月', 0, '—'],
                    ['D2投诉历史', '历史投诉次数', '≥5次', 10, '不含当前工单'],
                    ['D2投诉历史', '历史投诉次数', '[3,4]次', 8, '—'],
                    ['D2投诉历史', '历史投诉次数', '2次', 5, '—'],
                    ['D2投诉历史', '历史投诉次数', '1次', 2, '—'],
                    ['D2投诉历史', '投诉率', '≥15%', 8, '历史投诉次数÷近12月订单数'],
                    ['D2投诉历史', '投诉率', '[8%,15%)', 5, '—'],
                    ['D2投诉历史', '投诉率', '[3%,8%)', 2, '—'],
                    ['D2投诉历史', '投诉率', '<3%', 0, '—'],
                    ['D2投诉历史', '历史最高等级', '重大', 7, '历史工单处理等级最高档'],
                    ['D2投诉历史', '历史最高等级', '高', 4, '—'],
                    ['D2投诉历史', '历史最高等级', '中', 2, '—'],
                    ['D2投诉历史', '历史最高等级', '低', 0, '—'],
                    ['D3传播半径', '社媒互动量', '≥100000', 14, '单帖互动量=赞+评+藏+转，多帖取最高'],
                    ['D3传播半径', '社媒互动量', '[10000,100000)', 10, '—'],
                    ['D3传播半径', '社媒互动量', '[1000,10000)', 6, '—'],
                    ['D3传播半径', '社媒互动量', '<1000', 3, '—'],
                    ['D3传播半径', '平台评价', '差评含投诉/质量词', 8, '主购渠道评价'],
                    ['D3传播半径', '平台评价', '普通差评', 5, '—'],
                    ['D3传播半径', '平台评价', '中评提及', 2, '—'],
                    ['D3传播半径', '平台评价', '无有效评价', 0, '—'],
                    ['D3传播半径', '外部曝光', '媒体报道/12315', 8, '同工单多渠道取最高单一来源'],
                    ['D3传播半径', '外部曝光', '黑猫投诉已受理', 6, '—'],
                    ['D3传播半径', '外部曝光', '黑猫投诉未受理', 3, '—'],
                    ['D3传播半径', '外部曝光', '无', 0, '—'],
                    ['D4安全敏感度', '投诉类型', '安全健康类', 15, '过敏/呛咳/异物/质量安全召回级'],
                    ['D4安全敏感度', '投诉类型', '食品安全类', 10, '配料表/检测报告/保质期争议'],
                    ['D4安全敏感度', '投诉类型', '商品质量类', 5, '漏液/尺寸/二手痕迹/破损'],
                    ['D4安全敏感度', '投诉类型', '服务物流类', 0, '物流/客服/退换/价格/规则/赠品'],
                ], [14, 14, 26, 8, 52])
    write_table(wb, '等级与响应矩阵', '影响等级→响应优先级矩阵（IMP-03/06）',
                ['影响等级', '总分区间', '响应优先级', 'SLA', '处理人', '升级动作'], [
                    ['重大', '≥80', 'P0', '2小时', '客服主管+危机公关组', '电话回访+方案预审+舆情监控值守'],
                    ['高', '[60,80)', 'P1', '8小时', '客服主管', '主管直管+方案加急审批'],
                    ['中', '[40,60)', 'P2', '24小时', '一线客服专员+跟进专员', '标准流程+48小时回访'],
                    ['低', '<40', 'P3', '48小时', '一线客服专员', '标准流程处理'],
                ], [12, 14, 14, 10, 24, 44])
    write_table(wb, '留痕字段字典', '评估留痕字段字典',
                ['字段', '必填', '说明'], [
                    ['工单号/客户ID', '是', '与附件01一致'],
                    ['四维得分', '是', 'D1/D2/D3/D4逐项得分与子项依据'],
                    ['影响总分', '是', '四维合计，满分100'],
                    ['分数档位', '是', '重大/高/中/低初判'],
                    ['命中硬规则', '是', 'IMP-04/05/07/08编号；无命中写「仅分数判定」'],
                    ['最终等级', '是', '硬规则校正后的等级'],
                    ['响应优先级', '是', 'P0/P1/P2/P3（含IMP-08顺延结果）'],
                    ['SLA与处理人', '是', '按IMP-06矩阵'],
                    ['判定路径', '是', '分数档位/硬规则升级/顺延的完整路径说明'],
                ], [20, 12, 80])
    wb.save(os.path.join(ATT, '附件05_影响评估规则与决策口径.xlsx'))


# ============================================================
# 交付物：投诉影响评估与响应优先级台账（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ov_rows = []
    for k in CASE_IDS:
        c = next(x for x in CASES if x['case'] == k)
        r = RESULT[k]
        ov_rows.append([k, c['ticket'], c['cust'], c['item'], c['complaint_type'],
                        r['total'], r['band'], '/'.join(r['hard']) if r['hard'] else '仅分数判定',
                        r['final'], r['priority'], r['sla'], RANK_NO[k]])
    write_table(wb, '评估总览', '单笔投诉影响评估总览（10工单·常规客户口径）',
                ['工单标记', '工单号', '客户ID', '投诉事项', '投诉类型', '影响总分',
                 '分数档位', '命中硬规则', '最终等级', '响应优先级', 'SLA', '优先级排序'],
                ov_rows, [8, 18, 10, 20, 12, 10, 10, 18, 10, 12, 10, 12])

    sc_rows = []
    for k in CASE_IDS:
        c = next(x for x in CASES if x['case'] == k)
        r = RESULT[k]
        for dim, subs, tot, note in [
            ('D1客户价值', r['d1_sub'], r['d1'], f"CLV={clv_of(c):.2f}元"),
            ('D2投诉历史', r['d2_sub'], r['d2'], f"历史{past_count(c)}次/订单{c['orders12']}单/最高{max_grade(c)}"),
            ('D3传播半径', r['d3_sub'], r['d3'], ''),
            ('D4安全敏感度', [(r['d4'], r['d4_note'])], r['d4'], ''),
        ]:
            for pts, basis in subs:
                sc_rows.append([k, c['ticket'], dim, pts, basis])
            sc_rows.append([k, c['ticket'], f'{dim}合计', tot, note])
        sc_rows.append([k, c['ticket'], '影响总分', r['total'],
                        f"分数档位={r['band']}；最终={r['final']}（{r['route']}）→{r['priority']}"])
    write_table(wb, '评分明细', '四维评分明细（可由附件02/03/04复算）',
                ['工单标记', '工单号', '维度/得分', '子项得分', '取分依据'],
                sc_rows, [8, 18, 16, 10, 90])

    adj_rows = []
    for k in CASE_IDS:
        r = RESULT[k]
        adj_rows.append([k, r['total'], r['band'],
                         '/'.join(r['hard']) if r['hard'] else '无',
                         r['final'], r['route']])
    write_table(wb, '等级分档与硬规则校正', '分数档位→硬规则校正→最终等级',
                ['工单标记', '影响总分', '分数档位初判', '命中硬规则', '最终等级', '判定路径'],
                adj_rows, [8, 10, 14, 20, 12, 40])

    pq_rows = []
    for k in RANK:
        c = next(x for x in CASES if x['case'] == k)
        r = RESULT[k]
        pq_rows.append([RANK_NO[k], k, c['ticket'], c['cust'], c['item'],
                        r['final'], r['priority'], r['sla'], r['handler'],
                        '安全健康-优先处置' if 'IMP-04' in r['hard'] else
                        ('监管曝光-优先处置' if 'IMP-05' in r['hard'] else
                         ('同事项重复-加急' if 'IMP-07' in r['hard'] else
                          ('未结工单-顺延' if 'IMP-08' in r['hard'] else '标准处理')))])
    write_table(wb, '响应优先级排序', '响应优先级排序队列（优先级→总分→受理时间）',
                ['排名', '工单标记', '工单号', '客户ID', '投诉事项', '最终等级',
                 '响应优先级', 'SLA', '处理人', '处置标记'],
                pq_rows, [8, 8, 18, 10, 20, 10, 12, 10, 22, 18])

    case_rows = [
        ['W01', '安全健康类+重大分档', f"奶粉疑似过敏属安全健康类（IMP-04），总分{RESULT['W01']['total']}≥80本身即重大；另有黑猫投诉已受理、社媒双平台发酵。处置=P0立即响应，电话回访+检测报告调取+危机公关值守。"],
        ['W02', '食品安全类+高分档', '辅食配料表/检测报告争议属食品安全类（D4=10），总分65∈[60,80)判高；小红书3.4万互动+天猫差评+黑猫受理。处置=P1优先响应，主管直管+检测报告公开流程。'],
        ['W03', '安全健康硬规则升级', '纸尿裤红疹属安全健康类（IMP-04），总分59仅属中档，但安全健康类下限为高→最终高；另有未结工单命中IMP-08，优先级由P1顺延至P0。处置=立即响应+材质检测+未结物流工单一并回访。'],
        ['W04', '同事项重复投诉升级', '提篮物流延迟为同一客户第3次同事项投诉（含本次，IMP-07），总分29仅属低档→上调一档为中；无传播无未结。处置=P2常规响应+发货节点主动告知+物流时效补偿评估。'],
        ['W05', '商品质量中档', '玩具尺寸不符属商品质量类，总分47∈[40,60)判中；小红书1200互动未达高热度。处置=P2常规响应+退换流程+页面标注核查。'],
        ['W06', '低价值客户中档', '疑似二手拆封属商品质量类，客户CLV仅472.5元、复购月数2，但抖音差评+小红书1500互动+黑猫未受理推高传播分，总分42判中。处置=P2常规响应+拆封检测+差评安抚。'],
        ['W07', '高价值高频投诉中档', '退货纠纷客服态度属服务物流类，总分54判中；客户价值D1=30、投诉历史D2=22均高，但无传播无监管曝光。2个未结工单命中IMP-08，优先级由P2顺延至P1。处置=主管回访+未结工单清理+客服话术复盘。'],
        ['W08', '价格争议低档', '发票与价格争议属服务物流类，总分23<40判低；无传播无历史升级。处置=P3标准响应+差价核查+发票更正。'],
        ['W09', '新客小基数低档', '赠品缺失属服务物流类，总分17<40判低；投诉率66.7%系新客小基数（1/3单）放大，CLV仅467元、复购月数1，D1/D3均低。处置=P3标准响应+赠品补发，不因高投诉率升级。'],
        ['W10', '监管曝光硬规则升级', '满减规则争议属服务物流类，总分59仅属中档，但存在12315登记命中IMP-05→最终高；小红书2.8万互动+抖音差评同步发酵。处置=P1优先响应+规则口径核查+12315对接准备。'],
    ]
    write_table(wb, '判例说明', '关键判例与硬规则校正说明',
                ['工单标记', '判例类型', '判例说明'], case_rows, [8, 22, 110])

    cal_rows = [
        ['CLV估算', 'CLV=近12月GMV×毛利率0.35×留存系数（新客1.5/成长期2.5/成熟期3.0/衰退期1.0）', 'IMP-02'],
        ['D1客户价值', 'CLV分+会员分+复购月数分，满分30', 'IMP-01/02'],
        ['D2投诉历史', '历史投诉次数分+投诉率分+历史最高等级分，满分25；历史投诉不含当前工单', 'IMP-01/02'],
        ['D3传播半径', '社媒互动量分+平台评价分+外部曝光分，满分30；多帖/多渠道取最高单一来源', 'IMP-01/02'],
        ['D4安全敏感度', '按投诉类型大类定值：安全健康15/食品安全10/商品质量5/服务物流0，满分15', 'IMP-01/02'],
        ['等级分档', '≥80重大/[60,80)高/[40,60)中/<40低', 'IMP-03'],
        ['硬规则', 'IMP-04安全健康下限高；IMP-05监管媒体下限高；IMP-07同事项重复上调一档；IMP-08未结工单优先级顺延', 'IMP-04~08'],
        ['响应矩阵', '重大P0(2h)/高P1(8h)/中P2(24h)/低P3(48h)', 'IMP-06'],
        ['数据血缘', 'GMV/订单←附件02月度明细；投诉历史←附件03；社媒/差评/曝光←附件04；规则←附件05', '本台账'],
    ]
    write_table(wb, '口径说明', '指标口径与数据血缘说明',
                ['口径项', '公式/定义', '依据'], cal_rows, [18, 80, 20])

    wb.save(os.path.join(DEL, '投诉影响评估与响应优先级台账.xlsx'))


def build_stats():
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby单笔常规客户投诉影响评估',
        batch_date=BATCH_DATE,
        history_window=f'{HISTORY_START}~2025-12-07',
        tickets=len(CASES),
        caliber=GIFT_NOTE,
        weights=dict(d1=30, d2=25, d3=30, d4=15, total=100),
        clv=dict(margin=MARGIN, retention=RETENTION,
                 formula='CLV=近12月GMV×0.35×留存系数'),
        cases={k: dict(
            cust=next(c for c in CASES if c['case'] == k)['cust'],
            item=next(c for c in CASES if c['case'] == k)['item'],
            complaint_type=next(c for c in CASES if c['case'] == k)['complaint_type'],
            clv=round(clv_of(next(c for c in CASES if c['case'] == k)), 2),
            gmv12=next(c for c in CASES if c['case'] == k)['gmv12'],
            orders12=next(c for c in CASES if c['case'] == k)['orders12'],
            active_months=active_month_count(next(c for c in CASES if c['case'] == k)),
            past_complaints=past_count(next(c for c in CASES if c['case'] == k)),
            open_tickets=open_tickets(next(c for c in CASES if c['case'] == k)),
            same_issue=same_issue_count(next(c for c in CASES if c['case'] == k)),
            d1=RESULT[k]['d1'], d2=RESULT[k]['d2'], d3=RESULT[k]['d3'], d4=RESULT[k]['d4'],
            total=RESULT[k]['total'], band=RESULT[k]['band'], hard=RESULT[k]['hard'],
            final=RESULT[k]['final'], priority=RESULT[k]['priority'],
            sla=RESULT[k]['sla'], route=RESULT[k]['route'], rank=RANK_NO[k],
        ) for k in CASE_IDS},
        tier_summary=dict(
            major=[k for k in CASE_IDS if RESULT[k]['final'] == '重大'],
            high=[k for k in CASE_IDS if RESULT[k]['final'] == '高'],
            medium=[k for k in CASE_IDS if RESULT[k]['final'] == '中'],
            low=[k for k in CASE_IDS if RESULT[k]['final'] == '低'],
        ),
        hard_rule_fired=dict(
            IMP04=[k for k in CASE_IDS if 'IMP-04' in RESULT[k]['hard']],
            IMP05=[k for k in CASE_IDS if 'IMP-05' in RESULT[k]['hard']],
            IMP07=[k for k in CASE_IDS if 'IMP-07' in RESULT[k]['hard']],
            IMP08=[k for k in CASE_IDS if 'IMP-08' in RESULT[k]['hard']],
        ),
        priority_queue=RANK,
    )
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    for k in CASE_IDS:
        r = RESULT[k]
        c = next(x for x in CASES if x['case'] == k)
        print(k, c['item'], 'D=', r['d1'], r['d2'], r['d3'], r['d4'],
              'total=', r['total'], 'band=', r['band'], 'hard=', r['hard'],
              '->', r['final'], r['priority'], 'rank=', RANK_NO[k])
    print('tier', json.dumps(stats['tier_summary'], ensure_ascii=False))
    print('queue', RANK)


if __name__ == '__main__':
    main()
