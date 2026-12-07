#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037455093468971 监控技术服务恢复（P2 meta_hit=false）
场景：棉朵BloomBaby双12大促主库切换后6小时黄金观察期（2025-12-12 22:00 ~ 2025-12-13 04:00，CNY口径）
监控对象：OMS订单中台(SVC-OMS)、微信/支付宝支付回调(SVC-PAY)、全渠道库存扣减(SVC-INV)、微信小程序详情页(SVC-MINI)
功能：生成5份标准化输入附件xlsx + 1份6-Sheet恢复监控台账交付物xlsx + tmp/stats.json（全量真值重算）。
"""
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

TID = '7709037455093468971'
INCIDENT_ID = 'INC-20251212-REC'
OBSERVATION_WINDOW = '2025-12-12 22:00 ~ 2025-12-13 04:00'
CURRENCY = 'CNY'

# 24个15min滚动观察窗
WINDOWS = []
for idx in range(24):
    start_total_min = 22 * 60 + idx * 15
    end_total_min = start_total_min + 15
    sh, sm = (start_total_min // 60) % 24, start_total_min % 60
    eh, em = (end_total_min // 60) % 24, end_total_min % 60
    s_day = '12-12' if start_total_min < 24 * 60 else '12-13'
    e_day = '12-12' if end_total_min < 24 * 60 else '12-13'
    if idx < 8:
        stage = '阶段1_切换初期震荡(W01-W08)'
    elif idx < 16:
        stage = '阶段2_零点跨日校验(W09-W16)'
    else:
        stage = '阶段3_收口稳态观察(W17-W24)'
    WINDOWS.append({
        'wid': f'W{idx + 1:02d}',
        'idx': idx,
        'span': f'{sh:02d}:{sm:02d}-{eh:02d}:{em:02d}',
        'full_start': f'2025-{s_day} {sh:02d}:{sm:02d}',
        'full_end': f'2025-{e_day} {eh:02d}:{em:02d}',
        'stage': stage,
    })

# 四大核心微服务主数据与SLO门禁基准（REC-02/REC-03）
SERVICES = [
    {
        'sid': 'SVC-OMS',
        'name': 'OMS订单中台',
        'tier': 'Tier-0',
        'owner': '陈凯（履约架构组）',
        'scope': '天猫旗舰店/京东自营/微信小程序订单路由与杭州仓拆单',
        'base_avail': 99.96,
        'base_p99': 240,
        'base_err': 0.04,
        'min_avail': 99.90,
        'max_p99': 450,
        'max_backlog': 200,
        'redline_avail': 99.60,   # min_avail - 0.30
        'redline_p99': 675,       # max_p99 * 1.5
        'redline_backlog': 400,   # max_backlog * 2.0
        'init_backlog': 240,
        'init_dlq': 0,
    },
    {
        'sid': 'SVC-PAY',
        'name': '微信/支付宝支付回调',
        'tier': 'Tier-0',
        'owner': '林静（支付结算组）',
        'scope': '微信小程序商城与国内收银台异步回调验签入账',
        'base_avail': 99.98,
        'base_p99': 150,
        'base_err': 0.02,
        'min_avail': 99.95,
        'max_p99': 300,
        'max_backlog': 100,
        'redline_avail': 99.65,   # min_avail - 0.30
        'redline_p99': 450,       # max_p99 * 1.5
        'redline_backlog': 200,   # max_backlog * 2.0
        'init_backlog': 110,
        'init_dlq': 0,
    },
    {
        'sid': 'SVC-INV',
        'name': '全渠道库存扣减',
        'tier': 'Tier-0',
        'owner': '周远（库存中台组）',
        'scope': '杭州仓及SH-S01/CD-S01门店云仓共享库存实时锁定与回补',
        'base_avail': 99.96,
        'base_p99': 140,
        'base_err': 0.04,
        'min_avail': 99.90,
        'max_p99': 250,
        'max_backlog': 150,
        'redline_avail': 99.60,   # min_avail - 0.30
        'redline_p99': 375,       # max_p99 * 1.5
        'redline_backlog': 300,   # max_backlog * 2.0
        'init_backlog': 260,
        'init_dlq': 0,
    },
    {
        'sid': 'SVC-MINI',
        'name': '微信小程序详情页',
        'tier': 'Tier-1',
        'owner': '苏晴（私域前端网关组）',
        'scope': '棉朵BloomBaby微信小程序商城商品详情与大促满减渲染API',
        'base_avail': 99.92,
        'base_p99': 320,
        'base_err': 0.08,
        'min_avail': 99.80,
        'max_p99': 600,
        'max_backlog': 500,
        'redline_avail': 99.50,   # min_avail - 0.30
        'redline_p99': 900,       # max_p99 * 1.5
        'redline_backlog': 1000,  # max_backlog * 2.0
        'init_backlog': 520,
        'init_dlq': 0,
    },
]
SVC_MAP = {s['sid']: s for s in SERVICES}

# 主库切换与观察期变更台账（附件01 Sheet 2）
CUTOVER_CHANGES = [
    ['CHG-01', '2025-12-12 21:55', '2025-12-12 22:00', '全服务', '主库切换完成', '双12主库VIP切换至新主节点并开启读写分离，22:00进入6小时黄金观察期', '陈凯', '已完成'],
    ['CHG-02', '2025-12-12 22:20', '2025-12-12 22:24', 'SVC-PAY', '连接池调优', '将微信/支付宝回调异步消费者线程从32扩至64，消除首窗积压', '林静', '已生效'],
    ['CHG-03', '2025-12-12 22:32', '2025-12-12 22:35', 'SVC-PAY', '死信重放', '人工核对并重放W01期间2条回调验签超时死信，入账完全一致', '林静', '已闭环'],
    ['CHG-04', '2025-12-12 23:02', '2025-12-12 23:06', 'SVC-OMS', '死信重放', '人工核对并重放W01-W02期间4条拆单路由死信至杭州仓WMS', '陈凯', '已闭环'],
    ['CHG-05', '2025-12-13 00:08', '2025-12-13 00:12', 'SVC-MINI', '应急扩容+缓存重建', '针对W08-W09跨日优惠券缓存雪崩，扩容2个只读副本并预热NB-DB01/BB-1000/FM-02详情页', '苏晴', '已生效'],
    ['CHG-06', '2025-12-13 01:31', '2025-12-13 01:35', 'SVC-INV', '分片锁优化+死信重放', '针对W11-W14尾款释放与SH-S01/CD-S01云仓冲撞，上线热点SKU分段锁并重放16条死信', '周远', '部分闭环(W18新增4条)'],
]

# 补偿标准与异常类型字典（REC-06）
COMP_POLICY = {
    '延迟履约(15-60min)': {'payout': 5.0, 'caliber': '直接业务损失'},
    '严重超时(>60min)': {'payout': 20.0, 'caliber': '直接业务损失'},
    '支付回调超时退单': {'payout': 15.0, 'caliber': '直接业务损失'},
    '库存超卖锁单回滚': {'payout': 30.0, 'caliber': '直接业务损失'},
    '详情页白屏跳转流失': {'payout': 0.0, 'caliber': '潜在导购跳失参考'},
}

# ============================================================
# 构建24×4=96窗确定性原始采样流水 + 队列积压流水 + 订单影响明细
# 所有派生指标由下游纯函数真实读取明细表计算
# ============================================================
def build_raw_timeseries():
    """返回 (metrics_rows, backlog_rows, impact_rows)"""
    metrics_rows = []
    backlog_rows = []
    impact_rows = []

    # 每个服务24窗的原始参数轨迹（设计精确的恢复/毛刺/假恢复反弹形态）
    # (req_total, req_fail, p99, p95, cpu, db_pool, enqueued_delta, dlq_add, dlq_replay)
    # 注: 消费量 consumed = start_backlog + enqueued - target_end_backlog - dlq_add
    plans = {}

    # 1. SVC-OMS: W01-W03切换初期未稳 -> W04-W08达标 -> W09单窗零点毛刺(未破红线) -> W10-W24连续15窗稳态
    oms_spec = [
        # W01-W03 fail
        (48000, 144, 610, 410, 78.5, 84.0, 290, 2, 0),   # W01 avail=99.70%
        (46000, 106, 540, 360, 74.0, 80.5, 255, 2, 0),   # W02 avail=99.77%
        (44000, 70,  480, 320, 70.2, 76.0, 212, 0, 0),   # W03 avail=99.84%
        # W04-W08 pass (5 windows)
        (42000, 29,  390, 260, 64.0, 69.5, 165, 0, 0),   # W04 avail=99.93%
        (40000, 24,  345, 230, 61.2, 66.0, 130, 0, 4),   # W05 replay 4 dlq
        (38000, 19,  310, 210, 58.0, 63.0, 108, 0, 0),   # W06
        (36000, 18,  295, 195, 56.4, 61.2, 95,  0, 0),   # W07
        (35000, 17,  285, 190, 55.1, 60.0, 88,  0, 0),   # W08
        # W09 minor midnight glitch (single window, NOT redline: avail=99.85%, p99=505<=675, backlog=188<=200)
        (41000, 61,  505, 340, 71.0, 77.5, 188, 0, 0),   # W09 avail=99.85%
        # W10-W24 pass (15 windows)
        (37000, 22,  340, 225, 60.5, 65.0, 132, 0, 0),   # W10
        (34000, 17,  300, 200, 56.0, 61.0, 105, 0, 0),   # W11
        (31000, 15,  280, 185, 53.2, 58.5, 92,  0, 0),   # W12
        (28000, 11,  265, 175, 50.8, 56.0, 82,  0, 0),   # W13
        (25000, 10,  255, 168, 48.5, 54.0, 74,  0, 0),   # W14
        (22000, 9,   248, 162, 46.2, 52.5, 68,  0, 0),   # W15
        (20000, 8,   242, 158, 45.0, 51.0, 64,  0, 0),   # W16
        # Stage 3 W17-W24
        (18500, 7,   238, 154, 44.2, 50.2, 60,  0, 0),   # W17
        (17000, 6,   235, 152, 43.0, 49.0, 56,  0, 0),   # W18
        (16000, 6,   230, 148, 41.8, 48.2, 52,  0, 0),   # W19
        (15000, 5,   225, 145, 40.5, 47.0, 49,  0, 0),   # W20
        (14500, 5,   222, 142, 39.2, 46.0, 47,  0, 0),   # W21
        (14000, 4,   218, 140, 38.4, 45.2, 45,  0, 0),   # W22
        (13500, 4,   215, 138, 37.6, 44.5, 43,  0, 0),   # W23
        (13000, 4,   212, 136, 36.8, 43.8, 42,  0, 0),   # W24
    ]
    plans['SVC-OMS'] = oms_spec

    # 2. SVC-PAY: W01 fail -> W02-W24连续23窗稳态达标 (min_avail=99.95, max_p99=300, max_backlog=100)
    pay_spec = [
        (52000, 78,  365, 245, 72.0, 78.0, 128, 2, 0),   # W01 avail=99.85%, p99=365, backlog=128
        (50000, 15,  245, 165, 62.5, 68.0, 76,  0, 0),   # W02 avail=99.97%
        (47000, 14,  210, 142, 58.0, 63.5, 58,  0, 2),   # W03 replay 2 dlq
        (45000, 13,  195, 130, 54.5, 60.0, 48,  0, 0),   # W04
        (43000, 12,  182, 122, 52.0, 57.5, 44,  0, 0),   # W05
        (41000, 12,  175, 118, 49.8, 55.2, 40,  0, 0),   # W06
        (39000, 11,  170, 115, 48.2, 53.8, 37,  0, 0),   # W07
        (37000, 10,  168, 112, 46.5, 52.0, 35,  0, 0),   # W08
        (42000, 12,  188, 125, 51.0, 56.5, 46,  0, 0),   # W09 midnight peak handled smoothly
        (38000, 11,  172, 116, 47.4, 53.0, 38,  0, 0),   # W10
        (34000, 10,  162, 110, 44.8, 50.5, 34,  0, 0),   # W11
        (31000, 9,   158, 106, 42.5, 48.2, 31,  0, 0),   # W12
        (28000, 8,   154, 104, 40.2, 46.5, 29,  0, 0),   # W13
        (25000, 7,   150, 100, 38.6, 45.0, 27,  0, 0),   # W14
        (23000, 6,   148, 98,  37.2, 43.8, 25,  0, 0),   # W15
        (21000, 6,   146, 96,  36.0, 42.5, 24,  0, 0),   # W16
        # Stage 3 W17-W24
        (19500, 5,   144, 95,  35.1, 41.8, 23,  0, 0),   # W17
        (18000, 5,   142, 94,  34.2, 41.0, 22,  0, 0),   # W18
        (17000, 5,   140, 92,  33.4, 40.2, 21,  0, 0),   # W19
        (16000, 4,   138, 90,  32.6, 39.5, 20,  0, 0),   # W20
        (15000, 4,   136, 89,  31.8, 38.8, 19,  0, 0),   # W21
        (14500, 4,   135, 88,  31.2, 38.2, 19,  0, 0),   # W22
        (14000, 4,   134, 87,  30.6, 37.6, 18,  0, 0),   # W23
        (13500, 3,   132, 86,  30.1, 37.0, 18,  0, 0),   # W24
    ]
    plans['SVC-PAY'] = pay_spec

    # 3. SVC-INV: W01-W04 fail -> W05-W10 pass(6窗) -> W11-W14假恢复重度反弹(4窗) -> W15-W17 pass(3窗) -> W18残余毛刺 -> W19-W24 pass(6窗)
    # 阈值: min_avail=99.90, max_p99=250, max_backlog=150; redline: avail<99.60, p99>375, backlog>300
    inv_spec = [
        # W01-W04 fail
        (65000, 286, 435, 290, 84.0, 88.5, 310, 3, 0),   # W01 avail=99.56%, p99=435, backlog=310
        (62000, 192, 360, 245, 79.5, 84.0, 260, 2, 0),   # W02 avail=99.69%
        (58000, 128, 315, 215, 75.0, 79.5, 215, 1, 0),   # W03 avail=99.78%
        (55000, 94,  280, 190, 71.2, 76.0, 178, 0, 0),   # W04 avail=99.83%
        # W05-W10 pass (6 windows) -> provisional recovery!
        (51000, 31,  220, 150, 64.0, 69.0, 132, 0, 0),   # W05 avail=99.94%
        (48000, 24,  198, 135, 61.5, 66.5, 118, 0, 0),   # W06
        (46000, 23,  185, 126, 59.0, 64.0, 106, 0, 0),   # W07
        (44000, 22,  180, 122, 57.5, 62.5, 98,  0, 0),   # W08
        (49000, 29,  210, 142, 62.8, 67.5, 124, 0, 0),   # W09
        (47000, 24,  202, 138, 61.0, 65.8, 115, 0, 0),   # W10
        # W11-W14 severe false recovery bounce (4 windows)
        (61000, 268, 495, 330, 86.2, 91.0, 325, 4, 0),   # W11 avail=99.56%, p99=495, backlog=325
        (64000, 461, 585, 390, 90.4, 94.5, 365, 4, 0),   # W12 avail=99.28% < 99.60, p99=585 > 375, backlog=365 > 300
        (59000, 283, 460, 310, 84.5, 89.0, 290, 3, 0),   # W13 avail=99.52%, p99=460
        (55000, 165, 385, 260, 78.8, 83.2, 225, 1, 0),   # W14 avail=99.70%, p99=385
        # W15-W17 pass (3 windows) after 01:35 sharding lock fix & 16 dlq replay
        (46000, 28,  228, 155, 65.0, 70.5, 135, 0, 16),  # W15 replay 16 dlq -> 2 left
        (42000, 21,  195, 132, 61.0, 66.2, 118, 0, 0),   # W16
        (39000, 19,  188, 128, 58.6, 64.0, 108, 0, 0),   # W17
        # W18 residual spike (1 window, NOT redline: avail=99.83%>=99.60, p99=315<=375, backlog=168<=300)
        (43000, 73,  315, 215, 64.8, 71.2, 168, 4, 0),   # W18 +4 dlq -> 6 dlq unclosed
        # W19-W24 pass (6 windows)
        (36000, 22,  218, 148, 57.2, 62.8, 140, 0, 0),   # W19
        (33000, 17,  198, 134, 54.5, 60.0, 124, 0, 0),   # W20
        (30000, 15,  182, 124, 52.0, 57.5, 112, 0, 0),   # W21
        (28000, 14,  170, 116, 49.6, 55.2, 102, 0, 0),   # W22
        (26000, 12,  162, 110, 47.4, 53.0, 96,  0, 0),   # W23
        (24000, 10,  155, 105, 45.8, 51.4, 92,  0, 0),   # W24
    ]
    plans['SVC-INV'] = inv_spec

    # 4. SVC-MINI: W01-W02 fail -> W03-W07 pass(5窗) -> W08-W09假恢复反弹(2窗,23:45-00:15) -> W10-W24连续15窗稳态
    # 阈值: min_avail=99.80, max_p99=600, max_backlog=500; redline: avail<99.50, p99>900, backlog>1000
    mini_spec = [
        (85000, 298, 740, 490, 76.0, 74.0, 640, 0, 0),   # W01 avail=99.65%
        (82000, 230, 660, 440, 72.5, 71.0, 540, 0, 0),   # W02 avail=99.72%
        # W03-W07 pass (5 windows) -> provisional recovery!
        (78000, 94,  495, 330, 63.0, 62.5, 380, 0, 0),   # W03 avail=99.88%
        (74000, 81,  445, 298, 59.5, 59.0, 310, 0, 0),   # W04
        (70000, 70,  415, 275, 56.2, 56.0, 240, 0, 0),   # W05
        (68000, 68,  398, 264, 54.0, 54.2, 195, 0, 0),   # W06
        (66000, 66,  388, 258, 52.8, 53.0, 165, 0, 0),   # W07
        # W08-W09 false recovery bounce (23:45-00:15 midnight coupon & badge cache avalanche)
        (88000, 510, 960, 640, 84.0, 82.0, 1120, 0, 0),  # W08 avail=99.42%<99.50, p99=960>900, backlog=1120>1000
        (91000, 410, 815, 545, 79.5, 77.5, 760,  0, 0),  # W09 avail=99.55%, p99=815, backlog=760
        # W10-W24 pass (15 windows) after 00:12 read-replica scale & cache rebuild
        (72000, 86,  430, 285, 58.0, 57.5, 320, 0, 0),   # W10
        (65000, 65,  390, 260, 53.2, 53.5, 210, 0, 0),   # W11
        (58000, 52,  365, 242, 49.0, 50.0, 145, 0, 0),   # W12
        (52000, 42,  348, 232, 46.2, 47.5, 98,  0, 0),   # W13
        (46000, 37,  338, 224, 43.8, 45.2, 68,  0, 0),   # W14
        (42000, 29,  330, 218, 41.5, 43.5, 45,  0, 0),   # W15
        (38000, 27,  324, 214, 39.8, 42.0, 32,  0, 0),   # W16
        # Stage 3 W17-W24
        (35000, 24,  320, 212, 38.4, 40.8, 26,  0, 0),   # W17
        (32000, 22,  316, 209, 37.0, 39.5, 22,  0, 0),   # W18
        (30000, 21,  312, 206, 35.8, 38.4, 19,  0, 0),   # W19
        (28000, 17,  308, 204, 34.5, 37.2, 17,  0, 0),   # W20
        (26500, 16,  305, 202, 33.4, 36.2, 15,  0, 0),   # W21
        (25000, 15,  302, 200, 32.5, 35.4, 14,  0, 0),   # W22
        (24000, 14,  298, 198, 31.8, 34.6, 13,  0, 0),   # W23
        (23000, 14,  295, 196, 31.0, 34.0, 12,  0, 0),   # W24
    ]
    plans['SVC-MINI'] = mini_spec

    # 异常受影响订单批次配置（仅在故障/毛刺/过渡恢复相关窗口产生受影响业务，单窗明细和与附件02严格对齐）
    # key=(sid, wid) -> list of (channel, sku, issue_type, aff_cnt, cancel_cnt, unit_price)
    impact_plan = {
        # SVC-OMS
        ('SVC-OMS', 'W01'): [
            ('天猫旗舰店', 'NB-DB01', '严重超时(>60min)', 46, 5, 218.0),
            ('微信小程序', 'FM-02',   '延迟履约(15-60min)', 82, 0, 268.0),
        ],
        ('SVC-OMS', 'W02'): [
            ('京东自营',   'BF-150',  '延迟履约(15-60min)', 74, 0, 168.0),
            ('天猫旗舰店', 'BB-1000', '严重超时(>60min)',   24, 3, 1390.0),
        ],
        ('SVC-OMS', 'W03'): [
            ('微信小程序', 'NB-Pull', '延迟履约(15-60min)', 58, 0, 236.0),
        ],
        ('SVC-OMS', 'W09'): [
            ('天猫旗舰店', 'CM-50',   '延迟履约(15-60min)', 52, 0, 128.0),
        ],
        # SVC-PAY
        ('SVC-PAY', 'W01'): [
            ('微信小程序', 'NB-DB01', '支付回调超时退单', 38, 6, 215.0),
            ('天猫旗舰店', 'CS-200',  '延迟履约(15-60min)', 32, 0, 980.0),
        ],
        # SVC-INV
        ('SVC-INV', 'W01'): [
            ('天猫旗舰店', 'NB-DB01', '库存超卖锁单回滚', 36, 14, 218.0),
            ('SH-S01云仓', 'FM-02',   '严重超时(>60min)',   48, 4,  268.0),
        ],
        ('SVC-INV', 'W02'): [
            ('微信小程序', 'NB-Pull', '库存超卖锁单回滚', 24, 9,  236.0),
            ('CD-S01云仓', 'BF-150',  '延迟履约(15-60min)', 64, 0,  168.0),
        ],
        ('SVC-INV', 'W03'): [
            ('京东自营',   'BB-1000', '严重超时(>60min)',   28, 3,  1390.0),
            ('天猫旗舰店', 'NB-DB01', '延迟履约(15-60min)', 52, 0,  218.0),
        ],
        ('SVC-INV', 'W04'): [
            ('微信小程序', 'CS-200',  '延迟履约(15-60min)', 42, 0,  980.0),
        ],
        ('SVC-INV', 'W11'): [
            ('天猫旗舰店', 'NB-DB01', '库存超卖锁单回滚', 45, 18, 218.0),
            ('SH-S01云仓', 'BB-1000', '严重超时(>60min)',   32, 4,  1390.0),
        ],
        ('SVC-INV', 'W12'): [
            ('微信小程序', 'FM-02',   '库存超卖锁单回滚', 62, 24, 268.0),
            ('CD-S01云仓', 'NB-Pull', '严重超时(>60min)',   54, 7,  236.0),
            ('京东自营',   'CS-200',  '延迟履约(15-60min)', 48, 0,  980.0),
        ],
        ('SVC-INV', 'W13'): [
            ('天猫旗舰店', 'BF-150',  '库存超卖锁单回滚', 38, 12, 168.0),
            ('SH-S01云仓', 'NB-DB01', '严重超时(>60min)',   44, 5,  218.0),
        ],
        ('SVC-INV', 'W14'): [
            ('微信小程序', 'NB-Pull', '严重超时(>60min)',   34, 4,  236.0),
            ('CD-S01云仓', 'CM-50',   '延迟履约(15-60min)', 40, 0,  128.0),
        ],
        ('SVC-INV', 'W18'): [
            ('SH-S01云仓', 'NB-DB01', '库存超卖锁单回滚', 16, 4,  218.0),
            ('CD-S01云仓', 'BF-150',  '延迟履约(15-60min)', 28, 0,  168.0),
        ],
        # SVC-MINI (potential bounce-loss only, caliber = 潜在导购跳失参考)
        ('SVC-MINI', 'W01'): [
            ('微信小程序', 'NB-DB01', '详情页白屏跳转流失', 68, 18, 218.0),
        ],
        ('SVC-MINI', 'W02'): [
            ('微信小程序', 'FM-02',   '详情页白屏跳转流失', 52, 14, 268.0),
        ],
        ('SVC-MINI', 'W08'): [
            ('微信小程序', 'BB-1000', '详情页白屏跳转流失', 96, 22, 1390.0),
        ],
        ('SVC-MINI', 'W09'): [
            ('微信小程序', 'CS-200',  '详情页白屏跳转流失', 78, 16, 980.0),
        ],
    }

    batch_seq = 1
    for s in SERVICES:
        sid = s['sid']
        cur_backlog = s['init_backlog']
        cur_dlq = s['init_dlq']
        for w_idx, w in enumerate(WINDOWS):
            wid = w['wid']
            req_tot, req_fail, p99, p95, cpu, db_pool, target_end_bl, dlq_add, dlq_rep = plans[sid][w_idx]

            # 保证入队与消费满足物理队列恒等式: end_bl = start_bl + enq - cons - dlq_add
            enq = int(round(req_tot * (0.08 if sid != 'SVC-MINI' else 0.04)))
            cons = cur_backlog + enq - target_end_bl - dlq_add
            assert cons >= 0, f'{sid} {wid} cons<0: {cons}'
            end_bl = cur_backlog + enq - cons - dlq_add
            assert end_bl == target_end_bl
            end_dlq = cur_dlq + dlq_add - dlq_rep
            assert end_dlq >= 0

            # 从impact_plan汇总本窗受影响笔数（确保附件02与附件03严格一致）
            items = impact_plan.get((sid, wid), [])
            aff_sum = sum(x[3] for x in items)

            metrics_rows.append({
                'wid': wid,
                'span': w['span'],
                'stage': w['stage'],
                'sid': sid,
                'sname': s['name'],
                'req_total': req_tot,
                'req_fail': req_fail,
                'p99_ms': p99,
                'p95_ms': p95,
                'cpu_pct': cpu,
                'db_pool_pct': db_pool,
                'affected_cnt': aff_sum,
            })

            backlog_rows.append({
                'wid': wid,
                'span': w['span'],
                'sid': sid,
                'start_backlog': cur_backlog,
                'enqueued': enq,
                'consumed': cons,
                'dlq_added': dlq_add,
                'end_backlog': end_bl,
                'dlq_start': cur_dlq,
                'dlq_replayed': dlq_rep,
                'dlq_end': end_dlq,
            })

            for ch, sku, itype, acnt, ccnt, price in items:
                pol = COMP_POLICY[itype]
                impact_rows.append({
                    'batch_id': f'IMP-{batch_seq:03d}',
                    'wid': wid,
                    'span': w['span'],
                    'sid': sid,
                    'channel': ch,
                    'sku': sku,
                    'issue_type': itype,
                    'affected_orders': acnt,
                    'canceled_orders': ccnt,
                    'unit_price': price,
                    'unit_payout': pol['payout'],
                    'caliber': pol['caliber'],
                })
                batch_seq += 1

            cur_backlog = end_bl
            cur_dlq = end_dlq

    return metrics_rows, backlog_rows, impact_rows


# ============================================================
# 原始告警与人工介入日志（附件04）
# 包含2条演练压测探针噪声 + 1条重复抖动合并噪声，25条真实有效告警
# ============================================================
def build_alert_and_ops_logs():
    # (alert_id, trig_time, clear_time, wid, sid, level, msg, cls, valid_flag, ack_min, mttr_min)
    alerts = [
        ('ALT-001', '2025-12-12 22:01', '2025-12-12 22:48', 'W01', 'SVC-OMS',  'P1-严重', 'OMS主库切换后路由错误率0.30%>0.10%且P99=610ms', '真实业务告警', '是', 2, 47),
        ('ALT-002', '2025-12-12 22:02', '2025-12-12 22:24', 'W01', 'SVC-PAY',  'P1-严重', '微信/支付宝回调验签队列积压128笔超100上限',     '真实业务告警', '是', 2, 22),
        ('ALT-003', '2025-12-12 22:03', '2025-12-12 23:04', 'W01', 'SVC-INV',  'P1-严重', 'NB-DB01/FM-02行锁争抢导致扣减可用率跌至99.56%',  '真实业务告警', '是', 1, 61),
        ('ALT-004', '2025-12-12 22:04', '2025-12-12 22:32', 'W01', 'SVC-MINI', 'P2-警告', '小程序详情页冷启动P99=740ms超600ms阈值',        '真实业务告警', '是', 3, 28),
        ('ALT-005', '2025-12-12 22:10', '未消警',           'W01', 'SVC-OMS',  'P1-严重', '[自动化拨测演练]合成压测单路由探针超时告警',      '演练压测探针', '否-压测噪声', 0, None),
        ('ALT-006', '2025-12-12 22:18', '2025-12-12 22:47', 'W02', 'SVC-OMS',  'P2-警告', 'OMS杭州仓拆单连接池利用率80.5%告警',            '真实业务告警', '是', 3, 29),
        ('ALT-007', '2025-12-12 22:20', '2025-12-12 22:58', 'W02', 'SVC-INV',  'P2-警告', '全渠道库存扣减积压260条持续超150阈值',          '真实业务告警', '是', 2, 38),
        ('ALT-008', '2025-12-12 22:22', '2025-12-12 22:36', 'W02', 'SVC-PAY',  'P3-提示', 'W01遗留2条回调死信待人工复核重放',              '真实业务告警', '是', 2, 14),
        ('ALT-009', '2025-12-12 22:34', '2025-12-12 23:05', 'W03', 'SVC-OMS',  'P2-警告', 'W01-W02累计4条拆单死信待推送WMS重放',           '真实业务告警', '是', 3, 31),
        ('ALT-010', '2025-12-12 22:38', '2025-12-12 23:02', 'W03', 'SVC-INV',  'P2-警告', '库存扣减P99=315ms连续3窗未收敛',                '真实业务告警', '是', 2, 24),
        ('ALT-011', '2025-12-12 23:47', '2025-12-13 00:18', 'W08', 'SVC-MINI', 'P1-严重', '双12零点预热前优惠券规则失效致可用率跌破99.50%', '真实业务告警', '是', 2, 31),
        ('ALT-012', '2025-12-12 23:50', '2025-12-13 00:19', 'W08', 'SVC-MINI', 'P2-警告', '小程序详情页异步缓存队列飙升至1120条超红线',    '真实业务告警', '是', 2, 29),
        ('ALT-013', '2025-12-13 00:02', '2025-12-13 00:16', 'W09', 'SVC-OMS',  'P2-警告', '零点日切对账瞬时锁表致P99=505ms单窗毛刺',       '真实业务告警', '是', 2, 14),
        ('ALT-014', '2025-12-13 00:04', '2025-12-13 00:21', 'W09', 'SVC-MINI', 'P2-警告', '跨日详情页P99=815ms连续2窗未达标',              '真实业务告警', '是', 1, 17),
        ('ALT-015', '2025-12-13 00:31', '2025-12-13 01:38', 'W11', 'SVC-INV',  'P1-严重', '双12尾款集中支付叠加SH-S01云仓同步锁冲突爆发',  '真实业务告警', '是', 1, 67),
        ('ALT-016', '2025-12-13 00:31', '2025-12-13 00:34', 'W11', 'SVC-INV',  'P1-严重', '[重复聚合]与ALT-015同源30秒内重复webhook触发',   '重复抖动合并', '否-重复聚合', 0, None),
        ('ALT-017', '2025-12-13 00:35', '2025-12-13 01:36', 'W11', 'SVC-INV',  'P2-警告', '库存扣减DB连接池利用率达91.0%逼近饱和',         '真实业务告警', '是', 2, 61),
        ('ALT-018', '2025-12-13 00:46', '2025-12-13 01:40', 'W12', 'SVC-INV',  'P1-严重', '假恢复反弹峰值:可用率99.28%跌破99.60%红线',     '真实业务告警', '是', 1, 54),
        ('ALT-019', '2025-12-13 00:48', '2025-12-13 01:39', 'W12', 'SVC-INV',  'P1-严重', '全渠道库存积压365条超300红线且死信新增4条',     '真实业务告警', '是', 1, 51),
        ('ALT-020', '2025-12-13 00:50', '2025-12-13 01:35', 'W12', 'SVC-INV',  'P2-警告', '全渠道库存CPU持续90.4%高水位',                  '真实业务告警', '是', 2, 45),
        ('ALT-021', '2025-12-13 01:02', '2025-12-13 01:37', 'W13', 'SVC-INV',  'P1-严重', 'BF-150/NB-DB01扣减P99=460ms持续超红线',         '真实业务告警', '是', 2, 35),
        ('ALT-022', '2025-12-13 01:18', '2025-12-13 01:38', 'W14', 'SVC-INV',  'P2-警告', 'CD-S01云仓库存回补队列滞留225条',               '真实业务告警', '是', 2, 20),
        ('ALT-023', '2025-12-13 01:28', '2025-12-13 01:39', 'W14', 'SVC-INV',  'P2-警告', '库存死信队列累计18条待分片锁上线后重放',        '真实业务告警', '是', 3, 11),
        ('ALT-024', '2025-12-13 01:48', '2025-12-13 01:55', 'W16', 'SVC-PAY',  'P2-警告', '[全链路混沌演练]定时合成支付回调延迟注入探针',   '演练压测探针', '否-压测噪声', 0, None),
        ('ALT-025', '2025-12-13 01:52', '2025-12-13 02:02', 'W16', 'SVC-INV',  'P3-提示', '分片锁切换后首批16条死信重放成功校验',          '真实业务告警', '是', 2, 10),
        ('ALT-026', '2025-12-13 02:18', '2025-12-13 02:34', 'W18', 'SVC-INV',  'P2-警告', '云仓异步对账重放引发W18单窗积压168条与P99=315ms','真实业务告警', '是', 2, 16),
        ('ALT-027', '2025-12-13 02:22', '未消警',           'W18', 'SVC-INV',  'P2-警告', 'W18对账重放新产生4条库存死信(累计未闭环6条待核销)','真实业务告警', '是', 2, None),
        ('ALT-028', '2025-12-13 02:46', '2025-12-13 02:56', 'W20', 'SVC-OMS',  'P3-提示', '杭州仓深夜波次汇总推送确认完成',                '真实业务告警', '是', 1, 10),
    ]

    # (log_id, time, wid, sid, action_type, emergency_p1_flag, operator, detail)
    ops_logs = [
        ('OPS-01', '2025-12-12 22:05', 'W01', '全服务',   '例行巡检确认',       '否', '值班SRE-张明', '主库切换后例行核对VIP路由与读写分离流量分发比例'),
        ('OPS-02', '2025-12-12 22:22', 'W02', 'SVC-PAY',  '参数配置微调',       '否', '林静',         '扩大支付回调消费并发线程32->64，消解首窗积压'),
        ('OPS-03', '2025-12-12 22:35', 'W03', 'SVC-PAY',  '死信人工重放',       '否', '林静',         '重放W01期间2条回调超时死信，支付对账100%齐平'),
        ('OPS-04', '2025-12-12 23:05', 'W05', 'SVC-OMS',  '死信人工重放',       '否', '陈凯',         '重放W01-W02共4条OMS拆单死信，杭州仓WMS接收成功'),
        ('OPS-05', '2025-12-13 00:12', 'W09', 'SVC-MINI', 'P1应急扩容重启',     '是', '苏晴',         '应对W08-W09假恢复反弹，扩容2个只读副本并重建热点SKU缓存'),
        ('OPS-06', '2025-12-13 01:35', 'W15', 'SVC-INV',  'P1应急热修复与重放', '是', '周远',         '应对W11-W14假恢复反弹，上线SKU分段锁并人工重放16条库存死信'),
        ('OPS-07', '2025-12-13 02:20', 'W18', 'SVC-INV',  '例行告警挂起核查',   '否', '周远',         '确认ALT-027死信对账差异，安排04:00延长期内逐笔核销，未执行重启或降级'),
        ('OPS-08', '2025-12-13 03:30', 'W23', '全服务',   '例行收口巡检',       '否', '值班SRE-张明', '收口前核对CPU/DB连接池水位及最后4窗稳定性，准备关单评审材料'),
    ]
    return alerts, ops_logs


# ============================================================
# 纯函数核验与重算引擎（所有数字从原始流水实时计算）
# ============================================================
def analyze_all(metrics_rows, backlog_rows, impact_rows, alerts, ops_logs):
    bl_idx = {(r['sid'], r['wid']): r for r in backlog_rows}

    # 1. 逐窗SLO判定与假恢复反弹检测
    per_service = {}
    enriched_rows = []

    for s in SERVICES:
        sid = s['sid']
        s_metrics = [m for m in metrics_rows if m['sid'] == sid]
        assert len(s_metrics) == 24

        # 状态机跟踪连续达标与反弹
        streak = 0
        max_streak = 0
        provisional_recovered = False
        bounces = []
        minor_glitches = []
        in_fail_span = False
        fail_span_start = None
        fail_span_severe = False
        pre_bounce_streak = 0

        svc_win_results = []
        for idx, m in enumerate(s_metrics):
            wid = m['wid']
            bl = bl_idx[(sid, wid)]
            avail_pct = (m['req_total'] - m['req_fail']) / m['req_total'] * 100.0
            err_pct = m['req_fail'] / m['req_total'] * 100.0

            ok_avail = avail_pct >= s['min_avail']
            ok_p99 = m['p99_ms'] <= s['max_p99']
            ok_bl = bl['end_backlog'] <= s['max_backlog']
            win_pass = ok_avail and ok_p99 and ok_bl

            severe_breach = (
                avail_pct < s['redline_avail']
                or m['p99_ms'] > s['redline_p99']
                or bl['end_backlog'] > s['redline_backlog']
            )

            if win_pass:
                if in_fail_span:
                    span_len = idx - fail_span_start
                    if provisional_recovered and (span_len >= 2 or fail_span_severe):
                        bounces.append({
                            'start_wid': WINDOWS[fail_span_start]['wid'],
                            'end_wid': WINDOWS[idx - 1]['wid'],
                            'time_range': f"{WINDOWS[fail_span_start]['span'].split('-')[0]}~{WINDOWS[idx - 1]['span'].split('-')[1]}",
                            'length_windows': span_len,
                            'pre_bounce_streak': pre_bounce_streak,
                            'severe_redline': fail_span_severe,
                        })
                    elif provisional_recovered and span_len == 1:
                        minor_glitches.append({
                            'wid': WINDOWS[fail_span_start]['wid'],
                            'span': WINDOWS[fail_span_start]['span'],
                            'pre_glitch_streak': pre_bounce_streak,
                        })
                    in_fail_span = False
                streak += 1
                if streak > max_streak:
                    max_streak = streak
                if streak >= 3:
                    provisional_recovered = True
                status_tag = '达标'
            else:
                if not in_fail_span:
                    in_fail_span = True
                    fail_span_start = idx
                    fail_span_severe = severe_breach
                    pre_bounce_streak = streak
                else:
                    fail_span_severe = fail_span_severe or severe_breach
                streak = 0
                status_tag = '切换初期未稳' if not provisional_recovered else ('红线触发待定' if severe_breach else '不达标')

            row_obj = {
                **m,
                'avail_pct': round(avail_pct, 4),
                'err_pct': round(err_pct, 4),
                'end_backlog': bl['end_backlog'],
                'dlq_end': bl['dlq_end'],
                'ok_avail': ok_avail,
                'ok_p99': ok_p99,
                'ok_bl': ok_bl,
                'win_pass': win_pass,
                'severe_breach': severe_breach,
                'trailing_streak_here': streak,
                'status_tag': status_tag,
            }
            svc_win_results.append(row_obj)

        # 如果末尾结束在失败区间（本场景所有服务W19-W24均达标，仍保留完整闭合逻辑）
        if in_fail_span and provisional_recovered:
            span_len = 24 - fail_span_start
            if span_len >= 2 or fail_span_severe:
                bounces.append({
                    'start_wid': WINDOWS[fail_span_start]['wid'],
                    'end_wid': WINDOWS[23]['wid'],
                    'time_range': f"{WINDOWS[fail_span_start]['span'].split('-')[0]}~{WINDOWS[23]['span'].split('-')[1]}",
                    'length_windows': span_len,
                    'pre_bounce_streak': pre_bounce_streak,
                    'severe_redline': fail_span_severe,
                })

        # 第二遍标记每个不达标窗精确属于假恢复反弹还是单窗毛刺
        bounce_wids = set()
        for b in bounces:
            i0 = int(b['start_wid'][1:]) - 1
            i1 = int(b['end_wid'][1:]) - 1
            for k in range(i0, i1 + 1):
                bounce_wids.add(WINDOWS[k]['wid'])
        glitch_wids = {g['wid'] for g in minor_glitches}
        for r in svc_win_results:
            if not r['win_pass']:
                if r['wid'] in bounce_wids:
                    r['status_tag'] = '假恢复反弹'
                elif r['wid'] in glitch_wids:
                    r['status_tag'] = '单窗轻微毛刺(重置计数)'
                else:
                    r['status_tag'] = '切换初期未稳'

        enriched_rows.extend(svc_win_results)

        pass_cnt = sum(1 for r in svc_win_results if r['win_pass'])
        stage1_pass = sum(1 for r in svc_win_results[:8] if r['win_pass'])
        stage2_pass = sum(1 for r in svc_win_results[8:16] if r['win_pass'])
        stage3_pass = sum(1 for r in svc_win_results[16:24] if r['win_pass'])
        last4_pass = sum(1 for r in svc_win_results[20:24] if r['win_pass'])

        stage3_max_cpu = max(r['cpu_pct'] for r in svc_win_results[16:24])
        stage3_max_db = max(r['db_pool_pct'] for r in svc_win_results[16:24])
        w24 = svc_win_results[-1]

        per_service[sid] = {
            'sid': sid,
            'name': s['name'],
            'tier': s['tier'],
            'pass_windows': pass_cnt,
            'total_windows': 24,
            'pass_rate_pct': round(pass_cnt / 24 * 100, 1),
            'stage1_pass': stage1_pass,
            'stage2_pass': stage2_pass,
            'stage3_pass': stage3_pass,
            'stage3_pass_rate_pct': round(stage3_pass / 8 * 100, 1),
            'last4_pass': last4_pass,
            'max_streak': max_streak,
            'trailing_streak': svc_win_results[-1]['trailing_streak_here'],
            'bounces': bounces,
            'bounce_count': len(bounces),
            'minor_glitches': minor_glitches,
            'w24_avail_pct': w24['avail_pct'],
            'w24_p99_ms': w24['p99_ms'],
            'w24_backlog': w24['end_backlog'],
            'max_backlog_limit': s['max_backlog'],
            'w24_dlq': w24['dlq_end'],
            'stage3_max_cpu_pct': stage3_max_cpu,
            'stage3_max_db_pool_pct': stage3_max_db,
            'overall_avail_pct': round(
                sum(r['req_total'] - r['req_fail'] for r in svc_win_results)
                / sum(r['req_total'] for r in svc_win_results) * 100, 4
            ),
            'total_requests': sum(r['req_total'] for r in svc_win_results),
            'total_failed_requests': sum(r['req_fail'] for r in svc_win_results),
        }

    # 2. 告警去噪与消警率核算 (REC-05)
    raw_alert_cnt = len(alerts)
    noise_drill_cnt = sum(1 for a in alerts if a[8] == '否-压测噪声')
    noise_dup_cnt = sum(1 for a in alerts if a[8] == '否-重复聚合')
    valid_alerts = [a for a in alerts if a[8] == '是']
    valid_cnt = len(valid_alerts)
    cleared_valid = [a for a in valid_alerts if a[2] != '未消警']
    uncleared_valid = [a for a in valid_alerts if a[2] == '未消警']
    uncleared_p1 = [a for a in uncleared_valid if a[5].startswith('P1')]
    uncleared_p2 = [a for a in uncleared_valid if a[5].startswith('P2')]
    clearance_rate_pct = round(len(cleared_valid) / valid_cnt * 100, 1)
    mttr_min = round(sum(a[10] for a in cleared_valid) / len(cleared_valid), 1)

    # 3. 阶段3人工介入核验 (02:00~04:00 = W17~W24)
    stage3_wids = {f'W{i:02d}' for i in range(17, 25)}
    stage3_emergency_ops = [o for o in ops_logs if o[2] in stage3_wids and o[5] == '是']

    # 4. 五项关单硬门禁判定 (REC-04)
    g1_pass = all(
        ps['trailing_streak'] >= 8 and ps['pass_rate_pct'] >= 75.0
        for ps in per_service.values()
    )
    g2_pass = all(
        ps['w24_backlog'] <= ps['max_backlog_limit'] and ps['w24_dlq'] == 0
        for ps in per_service.values()
    )
    max_s3_cpu = max(ps['stage3_max_cpu_pct'] for ps in per_service.values())
    max_s3_db = max(ps['stage3_max_db_pool_pct'] for ps in per_service.values())
    g3_pass = (max_s3_cpu <= 70.0) and (max_s3_db <= 75.0)
    g4_pass = (
        clearance_rate_pct >= 95.0
        and len(uncleared_p1) == 0
        and len(uncleared_p2) <= 1
    )
    g5_pass = (len(stage3_emergency_ops) == 0) and all(
        ps['last4_pass'] == 4 for ps in per_service.values()
    )

    gates = [
        {
            'gid': 'G1',
            'name': '末尾连续稳态与全期达标率门禁',
            'rule': '全服务末尾连续稳定窗>=8窗(2h) 且 全期达标率>=75.0%(18/24窗)',
            'actual': f"SVC-PAY(23窗/95.8%)、SVC-OMS(15窗/83.3%)、SVC-MINI(15窗/83.3%)达标；SVC-INV末尾仅{per_service['SVC-INV']['trailing_streak']}窗且全期{per_service['SVC-INV']['pass_windows']}/24={per_service['SVC-INV']['pass_rate_pct']}%",
            'passed': g1_pass,
        },
        {
            'gid': 'G2',
            'name': '实时积压收敛与死信清零门禁',
            'rule': 'W24期末积压<=各服务阈值 且 全服务未闭环死信(DLQ)=0',
            'actual': f"4服务实时积压全部<=阈值(SVC-INV={per_service['SVC-INV']['w24_backlog']}<=150)，但SVC-INV仍有{per_service['SVC-INV']['w24_dlq']}条死信待核销重放",
            'passed': g2_pass,
        },
        {
            'gid': 'G3',
            'name': '阶段3资源水位冗余门禁',
            'rule': '阶段3(W17-W24)全服务单窗平均CPU<=70.0% 且 DB连接池<=75.0%',
            'actual': f'阶段3全服务单窗最高CPU={max_s3_cpu:.1f}%<=70.0%，最高DB连接池={max_s3_db:.1f}%<=75.0%',
            'passed': g3_pass,
        },
        {
            'gid': 'G4',
            'name': '有效告警消警与高危清零门禁',
            'rule': '去噪后有效告警消警率>=95.0%，遗留未消警P1=0条 且 P2<=1条',
            'actual': f'剔除{noise_drill_cnt+noise_dup_cnt}条噪声后有效{valid_cnt}条已消警{len(cleared_valid)}条({clearance_rate_pct:.1f}%)，遗留P1=0条、P2={len(uncleared_p2)}条(ALT-027)',
            'passed': g4_pass,
        },
        {
            'gid': 'G5',
            'name': '收口期无P1应急干预与零反弹门禁',
            'rule': '02:00-04:00无P1应急重启/降级干预 且 最后4窗(03:00-04:00)全服务100%达标',
            'actual': f'02:00-04:00 P1应急干预={len(stage3_emergency_ops)}次，最后4窗4服务全部4/4达标无反弹',
            'passed': g5_pass,
        },
    ]
    gates_passed_cnt = sum(1 for g in gates if g['passed'])

    # 5. 分层关单决策裁决 (REC-07)
    tier0_below_60 = [ps['sid'] for ps in per_service.values() if ps['tier'] == 'Tier-0' and ps['pass_rate_pct'] < 60.0]
    tier0_last4_fail = [ps['sid'] for ps in per_service.values() if ps['tier'] == 'Tier-0' and ps['last4_pass'] == 0]
    rollback_triggered = (
        len(tier0_below_60) >= 2
        or len(tier0_last4_fail) >= 1
        or len(uncleared_p1) >= 2
        or gates_passed_cnt <= 2
    )
    if rollback_triggered:
        decision = '触发回滚'
    elif gates_passed_cnt == 5:
        decision = '准予关单'
    else:
        decision = '延长观察'

    # 6. CNY业务延迟与赔付损失核算 (REC-06)
    loss_by_svc = {s['sid']: {'affected_orders': 0, 'canceled_orders': 0, 'payout_cny': 0.0, 'gmv_loss_cny': 0.0, 'direct_total_cny': 0.0, 'potential_gmv_cny': 0.0} for s in SERVICES}
    loss_by_channel = {}
    loss_by_type = {}
    direct_payout_total = 0.0
    direct_gmv_loss_total = 0.0
    direct_affected_orders = 0
    direct_canceled_orders = 0
    potential_bounce_orders = 0
    potential_gmv_total = 0.0

    enriched_impacts = []
    for item in impact_rows:
        payout = round(item['affected_orders'] * item['unit_payout'], 2)
        gmv_loss = round(item['canceled_orders'] * item['unit_price'], 2)
        row_total = round(payout + gmv_loss, 2)
        sid = item['sid']
        ch = item['channel']
        it = item['issue_type']
        is_direct = (item['caliber'] == '直接业务损失')

        if is_direct:
            direct_payout_total = round(direct_payout_total + payout, 2)
            direct_gmv_loss_total = round(direct_gmv_loss_total + gmv_loss, 2)
            direct_affected_orders += item['affected_orders']
            direct_canceled_orders += item['canceled_orders']
            loss_by_svc[sid]['affected_orders'] += item['affected_orders']
            loss_by_svc[sid]['canceled_orders'] += item['canceled_orders']
            loss_by_svc[sid]['payout_cny'] = round(loss_by_svc[sid]['payout_cny'] + payout, 2)
            loss_by_svc[sid]['gmv_loss_cny'] = round(loss_by_svc[sid]['gmv_loss_cny'] + gmv_loss, 2)
            loss_by_svc[sid]['direct_total_cny'] = round(loss_by_svc[sid]['direct_total_cny'] + row_total, 2)

            loss_by_channel.setdefault(ch, {'affected': 0, 'canceled': 0, 'payout': 0.0, 'gmv_loss': 0.0, 'total': 0.0})
            loss_by_channel[ch]['affected'] += item['affected_orders']
            loss_by_channel[ch]['canceled'] += item['canceled_orders']
            loss_by_channel[ch]['payout'] = round(loss_by_channel[ch]['payout'] + payout, 2)
            loss_by_channel[ch]['gmv_loss'] = round(loss_by_channel[ch]['gmv_loss'] + gmv_loss, 2)
            loss_by_channel[ch]['total'] = round(loss_by_channel[ch]['total'] + row_total, 2)
        else:
            potential_bounce_orders += item['canceled_orders']
            potential_gmv_total = round(potential_gmv_total + gmv_loss, 2)
            loss_by_svc[sid]['affected_orders'] += item['affected_orders']
            loss_by_svc[sid]['canceled_orders'] += item['canceled_orders']
            loss_by_svc[sid]['potential_gmv_cny'] = round(loss_by_svc[sid]['potential_gmv_cny'] + gmv_loss, 2)

        loss_by_type.setdefault(it, {'caliber': item['caliber'], 'affected': 0, 'canceled': 0, 'payout': 0.0, 'gmv_loss': 0.0, 'total': 0.0})
        loss_by_type[it]['affected'] += item['affected_orders']
        loss_by_type[it]['canceled'] += item['canceled_orders']
        loss_by_type[it]['payout'] = round(loss_by_type[it]['payout'] + payout, 2)
        loss_by_type[it]['gmv_loss'] = round(loss_by_type[it]['gmv_loss'] + gmv_loss, 2)
        loss_by_type[it]['total'] = round(loss_by_type[it]['total'] + row_total, 2)

        enriched_impacts.append({**item, 'payout_cny': payout, 'gmv_loss_cny': gmv_loss, 'row_total_cny': row_total})

    direct_total_loss_cny = round(direct_payout_total + direct_gmv_loss_total, 2)

    return {
        'enriched_rows': enriched_rows,
        'per_service': per_service,
        'alerts_summary': {
            'raw_total': raw_alert_cnt,
            'excluded_drill': noise_drill_cnt,
            'excluded_duplicate': noise_dup_cnt,
            'valid_total': valid_cnt,
            'valid_cleared': len(cleared_valid),
            'valid_uncleared': len(uncleared_valid),
            'uncleared_p1': len(uncleared_p1),
            'uncleared_p2': len(uncleared_p2),
            'uncleared_ids': [a[0] for a in uncleared_valid],
            'clearance_rate_pct': clearance_rate_pct,
            'mttr_min': mttr_min,
        },
        'stage3_emergency_ops_count': len(stage3_emergency_ops),
        'gates': gates,
        'gates_passed_count': gates_passed_cnt,
        'gates_failed_ids': [g['gid'] for g in gates if not g['passed']],
        'decision': decision,
        'loss': {
            'currency': CURRENCY,
            'direct_affected_orders': direct_affected_orders,
            'direct_canceled_orders': direct_canceled_orders,
            'direct_payout_cny': direct_payout_total,
            'direct_gmv_loss_cny': direct_gmv_loss_total,
            'direct_total_loss_cny': direct_total_loss_cny,
            'potential_mini_affected_visits': sum(x['affected_orders'] for x in impact_rows if x['caliber'] != '直接业务损失'),
            'potential_mini_lost_orders': potential_bounce_orders,
            'potential_mini_gmv_cny': potential_gmv_total,
            'by_service': loss_by_svc,
            'by_channel': loss_by_channel,
            'by_type': loss_by_type,
        },
        'enriched_impacts': enriched_impacts,
    }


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


# ============================================================
# 生成 5 份输入附件
# ============================================================
def generate_attachments(metrics_rows, backlog_rows, impact_rows, alerts, ops_logs):
    # ---------- 附件01 微服务基线与切换变更清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    svc_rows = [
        [s['sid'], s['name'], s['tier'], s['owner'], s['scope'],
         f"{s['base_avail']:.2f}%", s['base_p99'], f"{s['base_err']:.2f}%",
         f">={s['min_avail']:.2f}%", f"<={s['max_p99']}", f"<={s['max_backlog']}"]
        for s in SERVICES
    ]
    write_table(
        wb, '微服务清单与SLA基线',
        f'棉朵BloomBaby 双12主库切换核心微服务SLA基线（事件编号：{INCIDENT_ID}）',
        ['服务ID', '微服务名称', 'SLO等级', '负责团队', '覆盖业务链路',
         '切前7日可用率基线', '切前7日P99基线ms', '切前7日错误率基线',
         '恢复达标可用率下限', '恢复达标P99上限ms', '恢复达标积压上限'],
        svc_rows, [12, 22, 10, 20, 48, 16, 16, 16, 18, 16, 16]
    )
    write_table(
        wb, '主库切换与应急变更台账',
        f'双12大促主库切换及观察期变更操作台账（{OBSERVATION_WINDOW}）',
        ['变更单号', '开始时间', '结束时间', '涉及服务', '变更类型', '变更内容摘要', '执行人', '当前状态'],
        CUTOVER_CHANGES, [10, 18, 18, 12, 18, 56, 10, 22]
    )
    write_table(
        wb, '口径说明',
        '微服务与变更台账字段口径说明',
        ['字段/术语', '口径定义'], [
            ['观察期窗口', f'{OBSERVATION_WINDOW}（北京时间），按15min滚动采样共24个窗（W01~W24）'],
            ['SLO等级', 'Tier-0核心交易链路（OMS/支付回调/库存扣减）与Tier-1核心导购链路（微信小程序详情页）'],
            ['恢复达标下限/上限', '单窗必须同时满足可用率、P99耗时与期末积压三项阈值，方判为单窗SLO达标'],
            ['切换前基线', '2025-12-05~12-11同小时段（22:00~04:00）生产集群7日均值，仅供对比参考'],
        ], [22, 92]
    )
    wb.save(os.path.join(ATT, '附件01_微服务基线与切换变更清单.xlsx'))

    # ---------- 附件02 15min黄金指标采样流水 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = [
        [r['wid'], r['span'], r['stage'], r['sid'], r['sname'],
         r['req_total'], r['req_fail'], r['p99_ms'], r['p95_ms'],
         r['cpu_pct'], r['db_pool_pct'], r['affected_cnt']]
        for r in metrics_rows
    ]
    write_table(
        wb, '时序采样流水',
        f'4大核心微服务15min黄金指标原始采样流水（24窗×4服务=96条，{OBSERVATION_WINDOW}）',
        ['窗口编号', '时间窗', '观察阶段', '服务ID', '微服务名称',
         '总请求数', '失败请求数', 'P99耗时ms', 'P95耗时ms',
         '平均CPU使用率%', 'DB连接池利用率%', '受影响业务笔数'],
        m_rows, [10, 14, 24, 12, 22, 12, 12, 12, 12, 16, 18, 16]
    )
    write_table(
        wb, '探针与采样状态',
        '各观察阶段APM监控探针与时钟同步校验记录',
        ['观察阶段', '覆盖窗口', '探针在线率', '时钟偏差ms', '采样完整性说明'], [
            ['阶段1_切换初期震荡', 'W01-W08 (22:00-00:00)', '100.0%', '<=5', '96条明细全量原始入库，含22:10自动化演练拨测告警噪声（见附件04单独标识）'],
            ['阶段2_零点跨日校验', 'W09-W16 (00:00-02:00)', '100.0%', '<=4', '零点优惠券批处理及尾款支付洪峰期间采样连续无丢点'],
            ['阶段3_收口稳态观察', 'W17-W24 (02:00-04:00)', '100.0%', '<=3', '收口期完整覆盖8个15min窗，用于核验G1/G3/G5收口硬门禁'],
        ], [24, 24, 12, 12, 76]
    )
    write_table(
        wb, '采样口径说明',
        '黄金指标原始字段计算口径说明',
        ['字段', '定义与衍生公式'], [
            ['可用率%', '由本表原始字段重算：可用率% = (总请求数 - 失败请求数) ÷ 总请求数 × 100%'],
            ['错误率%', '错误率% = 失败请求数 ÷ 总请求数 × 100%'],
            ['P99/P95耗时ms', '单15min滚动窗内网关/RPC端到端响应第99/95百分位耗时（毫秒）'],
            ['平均CPU/DB连接池%', '各服务集群Pod平均CPU使用率及对应主/从DB连接池峰值占总连接上限百分比'],
            ['受影响业务笔数', '对应窗口内超时/失败导致履约延迟或跳失的订单/访问笔数，与附件03异常明细严格对齐'],
        ], [20, 92]
    )
    wb.save(os.path.join(ATT, '附件02_15min黄金指标采样流水.xlsx'))

    # ---------- 附件03 消息积压与订单受影响明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    b_rows = [
        [r['wid'], r['span'], r['sid'], r['start_backlog'], r['enqueued'],
         r['consumed'], r['dlq_added'], r['end_backlog'],
         r['dlq_start'], r['dlq_replayed'], r['dlq_end']]
        for r in backlog_rows
    ]
    write_table(
        wb, '15min积压与死信快照',
        '15min滚动窗口队列积压与死信(DLQ)变动快照（96条）',
        ['窗口编号', '时间窗', '服务ID', '期初积压量', '15min新增入队',
         '15min成功消费', '新增死信数', '期末待处理积压量',
         '期初未闭环死信', '人工重放核销死信', '期末未闭环死信'],
        b_rows, [10, 14, 12, 14, 14, 14, 12, 18, 16, 18, 16]
    )
    i_rows = [
        [r['batch_id'], r['wid'], r['span'], r['sid'], r['channel'], r['sku'],
         r['issue_type'], r['affected_orders'], r['canceled_orders'],
         r['unit_price'], r['unit_payout'], r['caliber']]
        for r in impact_rows
    ]
    write_table(
        wb, '受影响异常订单与延迟明细',
        '观察期内受服务波动影响订单及补偿基数明细（CNY口径）',
        ['批次ID', '窗口编号', '时间窗', '服务ID', '业务渠道', '代表SKU',
         '异常类型', '受影响订单/笔数', '其中退单或跳失单数',
         '平均客单价CNY', '单笔赔付标准CNY', '损益归属口径'],
        i_rows, [10, 10, 14, 12, 14, 12, 20, 16, 18, 16, 16, 20]
    )
    write_table(
        wb, '口径说明',
        '积压恒等式与业务损失核算输入口径',
        ['项目', '公式/口径定义'], [
            ['积压恒等式', '期末待处理积压量 = 期初积压量 + 15min新增入队 - 15min成功消费 - 新增死信数'],
            ['死信净留存恒等式', '期末未闭环死信 = 期初未闭环死信 + 新增死信数 - 人工重放核销死信'],
            ['赔付补偿支出CNY', '逐行按 受影响订单/笔数 × 单笔赔付标准CNY 计算并求和（仅限直接业务损失口径）'],
            ['直接退单流失GMV', '逐行按 其中退单或跳失单数 × 平均客单价CNY 计算（仅限直接业务损失口径）'],
            ['潜在导购跳失GMV参考', 'SVC-MINI小程序详情页白屏跳转估算流失GMV，按REC-06单列参考，严禁计入直接业务损失合计'],
        ], [22, 92]
    )
    wb.save(os.path.join(ATT, '附件03_消息积压与订单受影响明细.xlsx'))

    # ---------- 附件04 告警消警与探针事件日志 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    a_rows = [
        [a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9],
         a[10] if a[10] is not None else '-']
        for a in alerts
    ]
    write_table(
        wb, '告警与消警流水',
        '观察期监控告警触发、去噪标识与消警时效流水（28条）',
        ['告警ID', '触发时间', '恢复消警时间', '窗口编号', '服务ID', '告警级别',
         '告警内容摘要', '告警分类', '是否纳入有效核算', '确认响应min', '消警耗时min'],
        a_rows, [10, 18, 18, 10, 12, 12, 46, 16, 16, 12, 12]
    )
    write_table(
        wb, '人工介入与变更操作日志',
        '观察期SRE与研发值班人工介入操作审计日志',
        ['操作ID', '操作时间', '窗口编号', '涉及服务', '操作类型', '是否P1应急重启/降级', '操作人', '操作内容及结果'],
        ops_logs, [10, 18, 10, 12, 18, 20, 14, 58]
    )
    write_table(
        wb, '日志口径说明',
        '告警去噪与人工介入G4/G5核验口径',
        ['规则项', '口径说明'], [
            ['有效告警过滤(REC-05)', '仅「是否纳入有效核算=是」的真实业务告警计入消警率与MTTR；剔除演练压测探针(2条)与重复抖动合并(1条)'],
            ['消警率与MTTR', '消警率 = 已消警有效告警数 ÷ 有效告警总数；MTTR = 已消警有效告警的消警耗时min算术均值'],
            ['G5收口期干预判定', '仅「02:00-04:00 (W17-W24)」且「是否P1应急重启/降级=是」记为违规应急介入；例行巡检与确认排程不触发阻断'],
        ], [22, 92]
    )
    wb.save(os.path.join(ATT, '附件04_告警消警与探针事件日志.xlsx'))

    # ---------- 附件05 恢复监控规则与关单门禁口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rec_rules = [
        ['REC-01', '观察期分期与采样网格', '观察期为2025-12-12 22:00至2025-12-13 04:00（6小时），按15min滚动采样共24窗（W01~W24），切分为阶段1(W01-W08切换初期震荡)、阶段2(W09-W16零点跨日校验)、阶段3(W17-W24收口稳态观察)。', '禁止混入切换前时段'],
        ['REC-02', '单窗SLO达标判定', '每个15min窗须同时满足：(1)可用率>=(服务SLA下限)，可用率=(总请求-失败请求)/总请求×100%；(2)P99耗时<=(服务P99上限)；(3)期末积压量<=(服务积压上限)。三项缺一即判为单窗不达标。', '三指标AND联合判定'],
        ['REC-03', '假恢复与抖动反弹识别', '某服务连续达标>=3个窗（45min）即进入「初步恢复态」。此后若再次出现连续>=2个窗不达标，或单窗跌破回滚红线（可用率低于达标线0.30pct以上 / P99超上限1.5倍 / 积压超上限2.0倍），即判定发生「假恢复/抖动反弹」；若仅出现1个窗轻微不达标且未破红线、下窗即恢复，则定性为「单窗轻微毛刺」，仅重置末尾连续达标计数，不计为假恢复反弹。', '严格区分假恢复与单窗毛刺'],
        ['REC-04', '五项关单硬门禁G1~G5', 'G1末尾连续稳定>=8窗(2h)且全期达标率>=75.0%；G2期末实时积压<=上限且未闭环死信=0；G3阶段3全服务单窗CPU<=70.0%且DB连接池<=75.0%；G4去噪有效告警消警率>=95.0%且遗留P1=0/P2<=1；G5 02:00-04:00零P1应急重启降级干预且末4窗(03:00-04:00)全服务4/4达标。', '五门禁逐一量化核验'],
        ['REC-05', '告警去噪与MTTR口径', '严格剔除「演练压测探针」与「重复抖动合并」记录后计算有效告警数、消警率与MTTR（仅对已消警有效告警求均值）。', '禁止用原始28条作分母'],
        ['REC-06', '观察期损益核算(CNY)', '直接赔付支出=Σ(直接损失行受影响订单数×单笔赔付标准CNY)；直接退单流失GMV=Σ(直接损失行退单数×客单价CNY)；直接观察期总损失=赔付支出+退单流失GMV。SVC-MINI详情页白屏跳转估算GMV按「潜在导购跳失参考」单列，不得混入直接损失合计。', '直接损失与潜在跳失严格分离'],
        ['REC-07', '分层关单决策矩阵', '准予关单：G1~G5全部5项通过；触发回滚：满足(a)>=2个Tier-0服务全期<60%或任一Tier-0末4窗全败/(b)任一Tier-0发生>=2次假恢复反弹且W24仍恶化/(c)遗留未消警P1>=2或资金超卖失控/(d)通过门禁<=2项；延长观察：未触发回滚红线但存在1~2项门禁未通过，须延长观察2h并列明解锁条件。', '严禁未达全门禁强行关单'],
        ['REC-08', '台账交付与血缘要求', '交付《双12主库切换后核心微服务恢复监控台账.xlsx》须含6个工作表，所有汇总、门禁与CNY损失须可由附件01~04逐行复算。', '6-Sheet完整闭环'],
    ]
    write_table(wb, '规则总览REC01_08', '恢复监控规则与关单门禁口径 REC-01~08',
                ['规则编号', '规则名称', '规则正文与公式', '执行约束'], rec_rules, [12, 24, 96, 26])

    slo_rows = [
        [s['sid'], s['name'], s['tier'], f">={s['min_avail']:.2f}%", f"<={s['max_p99']}ms",
         f"<={s['max_backlog']}", f"<{s['redline_avail']:.2f}%", f">{s['redline_p99']}ms", f">{s['redline_backlog']}"]
        for s in SERVICES
    ]
    write_table(wb, '分服务SLO与红线阈值', '分服务单窗达标阈值与假恢复红线阈值（REC-02/03）',
                ['服务ID', '服务名称', '等级', '达标可用率下限', '达标P99上限', '达标积压上限',
                 '红线可用率下限', '红线P99上限', '红线积压上限'],
                slo_rows, [12, 22, 10, 16, 14, 14, 16, 14, 14])

    comp_rows = [
        ['延迟履约(15-60min)', '5.00', '按受影响单数发放5元无门槛延迟赔付券，不计直接退单GMV', '直接业务损失'],
        ['严重超时(>60min)', '20.00', '按受影响单数发放20元补偿，并按实际取消单数×客单价计流失GMV', '直接业务损失'],
        ['支付回调超时退单', '15.00', '按受影响单数发放15元安抚补偿，并按退单数×客单价计流失GMV', '直接业务损失'],
        ['库存超卖锁单回滚', '30.00', '按受影响单数赔付30元违约金，并按强制回滚单数×客单价计流失GMV', '直接业务损失'],
        ['详情页白屏跳转流失', '0.00', '无直接现金赔付；按预估跳失转化单数×客单价单列潜在跳失GMV参考', '潜在导购跳失参考'],
    ]
    write_table(wb, '补偿与损失口径表', '观察期异常类型赔付标准与损益归属字典（REC-06）',
                ['异常类型', '单笔赔付标准CNY', '计算说明', '损益归属口径'],
                comp_rows, [22, 18, 66, 20])

    gate_def_rows = [
        ['G1', '末尾连续稳态与全期达标率', '全服务末尾连续稳定>=8窗(2h) 且 全期达标率>=75.0%', '4服务均须满足，任意1个不达标即FAIL'],
        ['G2', '实时积压收敛与死信清零', 'W24期末积压<=各服务积压上限 且 未闭环死信(DLQ)=0', '任一服务存在未闭环死信或期末积压超标即FAIL'],
        ['G3', '阶段3基础设施资源水位', 'W17-W24全服务单窗CPU<=70.0% 且 DB连接池<=75.0%', '预留>=25%余量防早高峰突增'],
        ['G4', '有效告警消警与高危清零', '有效告警消警率>=95.0%，遗留P1=0 且 P2<=1', '剔除压测与重复噪声后核算；遗留P1>=1直接FAIL'],
        ['G5', '收口无P1介入与末4窗零反弹', '02:00-04:00零P1应急重启/降级干预 且 W21-W24全服务4/4达标', '验证收口期具备自主稳态能力'],
    ]
    write_table(wb, '关单五项硬门禁与决策矩阵', 'G1~G5硬门禁标准与分层决策规则（REC-04/07）',
                ['门禁编号', '门禁名称', '量化通过标准', '裁决说明'],
                gate_def_rows, [12, 24, 58, 46])

    wb.save(os.path.join(ATT, '附件05_恢复监控规则与关单门禁口径.xlsx'))


# ============================================================
# 生成 6-Sheet 交付物台账
# ============================================================
def generate_deliverable(analysis, alerts, ops_logs):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ps = analysis['per_service']
    al = analysis['alerts_summary']
    loss = analysis['loss']

    # Sheet 1: 关单决策与门禁总览
    s1_rows = []
    for g in analysis['gates']:
        s1_rows.append([
            '硬门禁核验', g['gid'], g['name'], g['rule'], g['actual'],
            '通过' if g['passed'] else '不通过',
            '无阻塞' if g['passed'] else '阻塞关单-需在延长观察窗内闭环'
        ])
    s1_rows.append([
        '最终分层裁决', 'REC-07', f"总体裁决：{analysis['decision']}",
        '5项全通过=准予关单；存在1~2项未通过且未触红线=延长观察；触及红线或<=2项通过=触发回滚',
        f"硬门禁通过 {analysis['gates_passed_count']}/5 项（G3/G4/G5通过；G1/G2受SVC-INV阻塞不通过），未触发回滚红线",
        analysis['decision'],
        '延长观察2小时（2025-12-13 04:00~06:00），锁定SVC-INV连续达标补足>=8窗及6条死信清零'
    ])
    s1_rows.append(['', '', '', '', '', '', ''])
    s1_rows.append(['分服务总览', '服务ID', '服务名称(等级)', '全期达标窗/率 & 阶段3达标率', '末尾连续稳定窗 & 假恢复反弹记录', 'W24积压/死信', '分服务处置建议'])
    for s in SERVICES:
        p = ps[s['sid']]
        b_desc = '无假恢复反弹' if not p['bounces'] else '; '.join(f"{b['start_wid']}~{b['end_wid']}({b['time_range']})" for b in p['bounces'])
        if p['minor_glitches']:
            b_desc += '；另含单窗毛刺:' + ','.join(g['wid'] for g in p['minor_glitches'])
        disp = '可放行转常规值守' if (p['trailing_streak'] >= 8 and p['w24_dlq'] == 0) else '冻结关单-延长观察2h盯防'
        s1_rows.append([
            p['tier'], p['sid'], f"{p['name']}({p['tier']})",
            f"{p['pass_windows']}/24 ({p['pass_rate_pct']:.1f}%)；阶段3={p['stage3_pass']}/8 ({p['stage3_pass_rate_pct']:.1f}%)",
            f"末尾连续{p['trailing_streak']}窗(最大{p['max_streak']}窗)；{b_desc}",
            f"积压{p['w24_backlog']}/{p['max_backlog_limit']}；死信{p['w24_dlq']}条",
            disp
        ])
    write_table(
        wb, '关单决策与门禁总览',
        f"双12主库切换后核心微服务恢复监控与关单裁决总览（{OBSERVATION_WINDOW}｜总体裁决：{analysis['decision']}）",
        ['模块', '编号/ID', '核验项/服务名称', '门禁标准/全期表现', '实测结果/反弹记录', '裁决/W24状态', '阻塞说明/处置建议'],
        s1_rows, [14, 12, 26, 48, 52, 16, 42]
    )

    # Sheet 2: 分服务15min恢复明细 (96行)
    s2_rows = [
        [r['wid'], r['span'], r['stage'], r['sid'], r['sname'],
         r['req_total'], r['req_fail'], f"{r['avail_pct']:.4f}%", f"{r['err_pct']:.4f}%",
         r['p99_ms'], r['end_backlog'], r['dlq_end'],
         '是' if r['ok_avail'] else '否', '是' if r['ok_p99'] else '否', '是' if r['ok_bl'] else '否',
         '达标' if r['win_pass'] else '不达标', r['trailing_streak_here'],
         '是' if r['severe_breach'] else '否', r['status_tag']]
        for r in analysis['enriched_rows']
    ]
    write_table(
        wb, '分服务15min恢复明细',
        '四大核心微服务24×15min滚动采样恢复判定明细（96条全量可复算）',
        ['窗口', '时间窗', '观察阶段', '服务ID', '微服务名称',
         '总请求数', '失败请求数', '计算可用率%', '计算错误率%',
         'P99耗时ms', '期末积压量', '期末未闭环死信',
         '可用率达标', 'P99达标', '积压达标', '单窗SLO判定',
         '连续稳定计数', '是否破红线', '状态标签'],
        s2_rows, [8, 13, 24, 10, 20, 11, 11, 13, 13, 11, 12, 14, 11, 10, 10, 12, 13, 11, 22]
    )

    # Sheet 3: 假恢复反弹与门禁诊断
    s3_rows = []
    for s in SERVICES:
        p = ps[s['sid']]
        if p['bounces']:
            for bi, b in enumerate(p['bounces'], 1):
                s3_rows.append([
                    p['sid'], p['name'], f'假恢复反弹#{bi}',
                    f"{b['start_wid']}~{b['end_wid']} ({b['time_range']})",
                    b['pre_bounce_streak'], b['length_windows'],
                    '是(触发可用率/P99/积压红线)' if b['severe_redline'] else '否(连续>=2窗不达标)',
                    f"反弹前已连续{b['pre_bounce_streak']}窗达标进入初步恢复态，随后连续{b['length_windows']}窗反弹失效并重置计数；最终末尾连续稳定={p['trailing_streak']}窗"
                ])
        else:
            s3_rows.append([
                p['sid'], p['name'], '无假恢复反弹', '-', 0, 0, '否',
                f"切换初期未稳后进入稳态，无连续>=2窗反弹；最终末尾连续稳定={p['trailing_streak']}窗"
            ])
        for g in p['minor_glitches']:
            s3_rows.append([
                p['sid'], p['name'], '单窗轻微毛刺(非假恢复)',
                f"{g['wid']} ({g['span']})", g['pre_glitch_streak'], 1, '否(未触红线且单窗即恢复)',
                f"仅1个窗口轻微不达标且未破红线、下窗即恢复；按REC-03不计为假恢复反弹，但重置连续稳态计数"
            ])
    # 阶段对比行
    s3_rows.append(['', '', '', '', '', '', '', ''])
    s3_rows.append(['阶段对比', '服务ID', '阶段1(W01-W08)达标', '阶段2(W09-W16)达标', '阶段3(W17-W24)达标', '全期达标率', '末尾连续稳态', 'G1门禁诊断'])
    for s in SERVICES:
        p = ps[s['sid']]
        s3_rows.append([
            p['tier'], p['sid'], f"{p['stage1_pass']}/8", f"{p['stage2_pass']}/8", f"{p['stage3_pass']}/8",
            f"{p['pass_windows']}/24 ({p['pass_rate_pct']:.1f}%)", f"{p['trailing_streak']} 窗",
            'PASS (>=8窗且>=75%)' if (p['trailing_streak'] >= 8 and p['pass_rate_pct'] >= 75.0) else 'FAIL (未满足末尾>=8窗或全期>=75%)'
        ])
    write_table(
        wb, '假恢复反弹与门禁诊断',
        '假恢复/抖动反弹、单窗毛刺边界判定与分阶段收敛诊断（REC-03/G1）',
        ['服务ID', '微服务名称', '事件类型', '异常时间窗', '反弹前连续达标窗', '持续失效窗数', '是否触及红线', '诊断路径与计数重置说明'],
        s3_rows, [12, 22, 22, 24, 16, 14, 24, 68]
    )

    # Sheet 4: 告警消警与资源水位核验
    s4_rows = [
        ['告警去噪总览(G4)', '原始告警总条数', al['raw_total'], '条', '附件04告警与消警流水全量记录'],
        ['告警去噪总览(G4)', '剔除：演练压测探针噪声', al['excluded_drill'], '条', 'ALT-005(22:10拨测未消警噪声)、ALT-024(01:48混沌探针)'],
        ['告警去噪总览(G4)', '剔除：重复抖动合并', al['excluded_duplicate'], '条', 'ALT-016(与ALT-015同源30秒重复webhook)'],
        ['告警去噪总览(G4)', '有效业务告警总数', al['valid_total'], '条', '28 - 2 - 1 = 25条真实业务告警'],
        ['告警去噪总览(G4)', '有效已消警数', al['valid_cleared'], '条', '含P1/P2/P3已恢复闭环有效告警'],
        ['告警去噪总览(G4)', '有效告警消警率', f"{al['clearance_rate_pct']:.1f}%", '>=95.0%', f"{al['valid_cleared']}/{al['valid_total']}={al['clearance_rate_pct']:.1f}%，满足G4消警率门槛"],
        ['告警去噪总览(G4)', '有效已消警MTTR均值', f"{al['mttr_min']:.1f}", '分钟', '按24条已消警有效告警的消警耗时min求算术平均'],
        ['告警去噪总览(G4)', '遗留未消警P1严重告警', al['uncleared_p1'], '=0', 'P1全部清零'],
        ['告警去噪总览(G4)', '遗留未消警P2警告告警', al['uncleared_p2'], '<=1', f"仅{','.join(al['uncleared_ids'])}（SVC-INV死信6条对账中）"],
        ['', '', '', '', ''],
        ['资源水位与介入(G3/G5)', '核验项', '实测峰值/次数', '门禁门槛', '核验结论'],
    ]
    for s in SERVICES:
        p = ps[s['sid']]
        s4_rows.append([
            '资源水位(G3)', f"{p['sid']} 阶段3(W17-W24)峰值",
            f"CPU={p['stage3_max_cpu_pct']:.1f}% / DB池={p['stage3_max_db_pool_pct']:.1f}%",
            'CPU<=70.0% & DB<=75.0%',
            '通过（具备>=25%以上安全冗余）'
        ])
    s4_rows.append([
        '人工介入(G5)', '02:00-04:00 P1应急重启/降级次数',
        analysis['stage3_emergency_ops_count'], '0次',
        '通过（00:12/01:35应急变更均发生在02:00前；02:20仅为告警确认排程）'
    ])
    write_table(
        wb, '告警消警与资源水位核验',
        '告警去噪消警率(G4)、阶段3资源水位(G3)与人工介入(G5)核验明细',
        ['核验域', '指标名称', '实测值', '门禁标准/单位', '依据与复算说明'],
        s4_rows, [20, 32, 26, 22, 62]
    )

    # Sheet 5: 观察期损失核算CNY
    s5_rows = []
    s5_rows.append(['--- 分服务损益汇总 ---', '服务ID', '服务名称', '受影响单/笔数', '退单或跳失单数', '赔付支出CNY', '退单/跳失GMV_CNY', '归属总额CNY'])
    for s in SERVICES:
        sid = s['sid']
        ls = loss['by_service'][sid]
        if sid != 'SVC-MINI':
            s5_rows.append([
                '直接业务损失', sid, s['name'], ls['affected_orders'], ls['canceled_orders'],
                f"{ls['payout_cny']:.2f}", f"{ls['gmv_loss_cny']:.2f}", f"{ls['direct_total_cny']:.2f}"
            ])
        else:
            s5_rows.append([
                '潜在导购跳失参考(不计入直接损失)', sid, s['name'], ls['affected_orders'], ls['canceled_orders'],
                '0.00', f"{ls['potential_gmv_cny']:.2f}", f"{ls['potential_gmv_cny']:.2f} (单列参考)"
            ])
    s5_rows.append([
        '直接业务损失总计', 'ALL-DIRECT', 'OMS+PAY+INV三大交易服务合计',
        loss['direct_affected_orders'], loss['direct_canceled_orders'],
        f"{loss['direct_payout_cny']:.2f}", f"{loss['direct_gmv_loss_cny']:.2f}",
        f"{loss['direct_total_loss_cny']:.2f}"
    ])
    s5_rows.append(['', '', '', '', '', '', '', ''])
    s5_rows.append(['--- 分渠道直接损失 ---', '渠道', '口径', '受影响单数', '退单取消数', '赔付支出CNY', '退单流失GMV_CNY', '直接损失合计CNY'])
    for ch, v in sorted(loss['by_channel'].items(), key=lambda x: -x[1]['total']):
        s5_rows.append([
            '渠道拆分', ch, '直接业务损失', v['affected'], v['canceled'],
            f"{v['payout']:.2f}", f"{v['gmv_loss']:.2f}", f"{v['total']:.2f}"
        ])
    s5_rows.append(['', '', '', '', '', '', '', ''])
    s5_rows.append(['--- 明细复算底稿 ---', '批次/窗口', '服务/渠道/SKU', '受影响单', '退单/跳失单', '赔付支出CNY', '退单/跳失GMV_CNY', '口径归属'])
    for r in analysis['enriched_impacts']:
        s5_rows.append([
            r['batch_id'], f"{r['wid']} {r['issue_type']}", f"{r['sid']}|{r['channel']}|{r['sku']}",
            r['affected_orders'], r['canceled_orders'],
            f"{r['payout_cny']:.2f}", f"{r['gmv_loss_cny']:.2f}", r['caliber']
        ])
    write_table(
        wb, '观察期损失核算CNY',
        f"观察期业务延迟赔付与退单损失核算台账（CNY口径｜直接损失：{loss['direct_total_loss_cny']:.2f}元）",
        ['分类/批次', '编码/渠道', '说明/明细', '受影响单/笔数', '退单或跳失单数',
         '赔付补偿支出CNY', '退单/跳失GMV_CNY', '合计CNY/归属口径'],
        s5_rows, [24, 22, 30, 14, 16, 16, 18, 22]
    )

    # Sheet 6: 口径与解锁行动说明
    s6_rows = [
        ['可用率重算公式', '可用率% = (总请求数 - 失败请求数) ÷ 总请求数 × 100%（数据源：附件02）', 'REC-02'],
        ['单窗SLO达标判定', '可用率>=下限 AND P99<=上限 AND 期末积压<=上限；三项全中记为达标', 'REC-02'],
        ['假恢复vs单窗毛刺', '进入初步恢复态(连续>=3窗达标)后：连续>=2窗失败或单窗破红线=假恢复反弹；仅单窗轻微失败未破红线=单窗毛刺(重置计数)', 'REC-03'],
        ['五项关单硬门禁', 'G1末尾连续>=8窗且全期>=75%；G2积压<=上限且死信=0；G3阶段3 CPU<=70% & DB<=75%；G4去噪消警率>=95% & 遗留P1=0/P2<=1；G5 02:00-04:00无P1应急干预且末4窗全达标', 'REC-04'],
        ['告警去噪口径', '总告警28条剔除2条压测探针(ALT-005/024)与1条重复合并(ALT-016)，有效25条中消警24条(96.0%)', 'REC-05'],
        ['CNY直接损失vs潜在跳失', f"直接赔付{loss['direct_payout_cny']:.2f}元 + 直接退单流失GMV {loss['direct_gmv_loss_cny']:.2f}元 = {loss['direct_total_loss_cny']:.2f}元；SVC-MINI白屏潜在跳失GMV {loss['potential_mini_gmv_cny']:.2f}元单列参考", 'REC-06'],
        ['延长观察解锁条件(04:00~06:00)', '1) SVC-INV在W25-W26继续连续达标使末尾稳态补足>=8窗；2) 核销并重放6条遗留库存死信至DLQ=0；3) 闭环ALT-027告警。若延长期内再发>=2窗反弹或死信继续扩大，立即触发主库回滚。', 'REC-07'],
        ['数据血缘', '黄金指标←附件02；积压/死信/受影响明细←附件03；告警/介入←附件04；阈值与规则←附件01/05', 'REC-08'],
    ]
    write_table(
        wb, '口径与解锁行动说明',
        '核心指标计算口径、数据血缘与04:00~06:00延长观察解锁清单',
        ['口径/行动项', '公式定义与操作细则', '规则依据'],
        s6_rows, [26, 92, 16]
    )

    out_path = os.path.join(DEL, '双12主库切换后核心微服务恢复监控台账.xlsx')
    wb.save(out_path)
    return out_path


def build_stats(analysis):
    ps = analysis['per_service']
    return {
        'tid': TID,
        'incident_id': INCIDENT_ID,
        'scenario': '棉朵BloomBaby双12大促主库切换后6小时黄金观察期核心微服务恢复监控',
        'observation_window': OBSERVATION_WINDOW,
        'currency': CURRENCY,
        'windows_per_service': 24,
        'total_timeseries_rows': 96,
        'services': {
            sid: {
                'name': v['name'],
                'tier': v['tier'],
                'pass_windows': v['pass_windows'],
                'pass_rate_pct': v['pass_rate_pct'],
                'stage1_pass': v['stage1_pass'],
                'stage2_pass': v['stage2_pass'],
                'stage3_pass': v['stage3_pass'],
                'stage3_pass_rate_pct': v['stage3_pass_rate_pct'],
                'last4_pass': v['last4_pass'],
                'max_streak': v['max_streak'],
                'trailing_streak': v['trailing_streak'],
                'bounce_count': v['bounce_count'],
                'bounces': v['bounces'],
                'minor_glitches': v['minor_glitches'],
                'w24_avail_pct': v['w24_avail_pct'],
                'w24_p99_ms': v['w24_p99_ms'],
                'w24_backlog': v['w24_backlog'],
                'max_backlog_limit': v['max_backlog_limit'],
                'w24_dlq': v['w24_dlq'],
                'stage3_max_cpu_pct': v['stage3_max_cpu_pct'],
                'stage3_max_db_pool_pct': v['stage3_max_db_pool_pct'],
                'overall_avail_pct': v['overall_avail_pct'],
                'total_requests': v['total_requests'],
                'total_failed_requests': v['total_failed_requests'],
            }
            for sid, v in ps.items()
        },
        'alerts': analysis['alerts_summary'],
        'stage3_emergency_ops_count': analysis['stage3_emergency_ops_count'],
        'gates': {g['gid']: {'passed': g['passed'], 'name': g['name'], 'actual': g['actual']} for g in analysis['gates']},
        'gates_passed_count': analysis['gates_passed_count'],
        'gates_failed_ids': analysis['gates_failed_ids'],
        'decision': analysis['decision'],
        'loss': analysis['loss'],
    }


def main():
    metrics_rows, backlog_rows, impact_rows = build_raw_timeseries()
    alerts, ops_logs = build_alert_and_ops_logs()
    analysis = analyze_all(metrics_rows, backlog_rows, impact_rows, alerts, ops_logs)

    generate_attachments(metrics_rows, backlog_rows, impact_rows, alerts, ops_logs)
    dlv_path = generate_deliverable(analysis, alerts, ops_logs)
    stats = build_stats(analysis)

    stats_path = os.path.join(HERE, 'stats.json')
    with open(stats_path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print('generated attachments=5 deliverable=', os.path.basename(dlv_path), 'stats=', stats_path)
    print('decision=', stats['decision'], 'gates_passed=', f"{stats['gates_passed_count']}/5",
          'failed=', stats['gates_failed_ids'])
    for sid, v in stats['services'].items():
        print(f"  {sid}: pass={v['pass_windows']}/24 ({v['pass_rate_pct']}%), "
              f"trailing={v['trailing_streak']}, bounces={v['bounce_count']}, "
              f"glitches={len(v['minor_glitches'])}, w24_bl={v['w24_backlog']}, w24_dlq={v['w24_dlq']}")
    print('alerts=', stats['alerts'])
    print('loss_direct=', stats['loss']['direct_total_loss_cny'],
          'payout=', stats['loss']['direct_payout_cny'],
          'gmv_loss=', stats['loss']['direct_gmv_loss_cny'],
          'mini_potential=', stats['loss']['potential_mini_gmv_cny'])


if __name__ == '__main__':
    main()
