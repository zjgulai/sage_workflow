#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467600424740 划分商家经营层级（P2 meta_hit=false）
# 场景：棉朵BloomBaby严选开放平台 2025年12月全池28家商家经营层级定级。
# 基准日：2025-12-01，基于近90天（2025-09-02~2025-11-30，拆分P1/P2/P3三个30天周期）
# 原始经营与合规数据，按 TIER-01~08 规则引擎完成：
# 四维加权评分（规模35/增长25/体验履约25/货品内容15）→ 评分初档 → 绝对硬门槛校验 →
# 合规红线直降/降两档与权益冻结 → 新晋/新商保护期缓冲（黄牌观察）→ 升层冲刺白名单识别。
# 产出：attachments 5份 + deliverables 1份（7 sheet 可审计台账）+ tmp/stats.json。
from datetime import date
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

TID = '7709037467600424740'
ANCHOR_DATE = '2025-12-01'
ANCHOR_DT = date(2025, 12, 1)
WINDOW_STR = '2025-09-02~2025-11-30'
CONTENT_BASELINE = 60  # 近90天内容达标考核基线（每30天20次，3周期合计60次）

PERIODS = [
    ('P1', '2025-09-02~2025-10-01'),
    ('P2', '2025-10-02~2025-10-31'),
    ('P3', '2025-11-01~2025-11-30'),
]

TIERS = ['S', 'A', 'B', 'C', 'D']
TIER_RANK = {'S': 4, 'A': 3, 'B': 2, 'C': 1, 'D': 0}
TIER_MIN_SCORE = {'S': 85, 'A': 72, 'B': 56, 'C': 40, 'D': 0}

# TIER-03 层级绝对硬门槛
TIER_HARD = {
    'S': dict(gmv=800000.0, d3=19, max_refund=0.05, min_ship48=0.95),
    'A': dict(gmv=300000.0, d3=16, max_refund=0.08, min_ship48=0.92),
    'B': dict(gmv=100000.0, d3=12, max_refund=0.12, min_ship48=0.00),
    'C': dict(gmv=30000.0, d3=6, max_refund=1.00, min_ship48=0.00),
    'D': dict(gmv=0.0, d3=0, max_refund=1.00, min_ship48=0.00),
}

# TIER-07 分层权益配置矩阵
TIER_EQUITY = {
    'S': ('1.50x 搜索加权 + 首页资源位', '年框返点 3.5%', 'S级大促核心主会场直通', '专属KA运营总监1对1周度复盘'),
    'A': ('1.25x 搜索加权 + 类目置顶坑位', '季度阶梯返点 2.2%', '大促重点分会场优先入围', '专属商家成长顾问双周对接'),
    'B': ('1.05x 常规曝光加权', '达标激励返点 1.0%', '大促常规会场报名资格', '区域运营群+月度诊断辅导'),
    'C': ('1.00x 基础自然流量', '无返点激励（仅基础佣金）', '限大促长尾清仓专场', '自助成长任务+系统工单响应'),
    'D': ('0.60x 流量降权观察', '无返点激励', '取消全平台大促报名资格', '限期30天整改/清退预警'),
}

# ============================================================
# 主数据：28 家棉朵BloomBaby严选开放平台商家（7品类 × 4家）
# 全部输入均为基础经营参数与合规事件；附件按分周期/分货品生成原始明细，
# 所有指标、四维分、初档、硬门槛、红线、保护期、冲刺白名单均由原始明细重算。
# ============================================================
MERCHANTS = [
    # ---------- S 层（4家） ----------
    dict(mid='M01', shop='柔舒棉品旗舰店', cat='纸尿裤', coop='品牌旗舰', join_date='2023-05-10',
         last_tier='S', just_promoted='否', owner='林晨',
         monthly_net=1350000, p2_net=1250000, mom=0.28, refund=0.024, new_cust=0.42, aov=225, ship48=0.988,
         dsr=(4.92, 4.89, 4.89), old_act=35, new_act=17, old_shf=42, new_shf=20,
         content_split=[(9, 8), (9, 9), (10, 10)]),
    dict(mid='M02', shop='优倍护旗舰店', cat='奶粉', coop='品牌旗舰', join_date='2023-08-20',
         last_tier='S', just_promoted='否', owner='周晓敏',
         monthly_net=1100000, p2_net=1050000, mom=0.18, refund=0.028, new_cust=0.38, aov=420, ship48=0.985,
         dsr=(4.89, 4.89, 4.86), old_act=33, new_act=11, old_shf=38, new_shf=14,
         content_split=[(8, 8), (9, 8), (10, 9)]),
    dict(mid='M03', shop='初养食光旗舰店', cat='辅食', coop='品牌旗舰', join_date='2024-01-15',
         last_tier='A', just_promoted='否', owner='林晨',
         monthly_net=860000, p2_net=800000, mom=0.26, refund=0.036, new_cust=0.46, aov=165, ship48=0.962,
         dsr=(4.83, 4.83, 4.80), old_act=30, new_act=12, old_shf=35, new_shf=15,
         content_split=[(7, 8), (8, 8), (9, 8)]),
    dict(mid='M04', shop='乐贝出行专卖店', cat='出行装备', coop='品牌授权', join_date='2024-03-01',
         last_tier='S', just_promoted='否', owner='陈子昂',
         monthly_net=820000, p2_net=780000, mom=0.16, refund=0.038, new_cust=0.36, aov=680, ship48=0.970,
         dsr=(4.86, 4.86, 4.86), old_act=28, new_act=8, old_shf=34, new_shf=10,
         content_split=[(7, 7), (8, 7), (8, 8)]),

    # ---------- A 层（7家：含 M05/M06 高分低规模卡档、M08 刚晋级保护期缓冲、M09 轻微扣分边界） ----------
    dict(mid='M05', shop='润贝儿护理专营店', cat='洗护', coop='严选联营', join_date='2024-04-10',
         last_tier='A', just_promoted='否', owner='张悦',
         monthly_net=640000, p2_net=600000, mom=0.28, refund=0.025, new_cust=0.48, aov=155, ship48=0.984,
         dsr=(4.89, 4.89, 4.86), old_act=30, new_act=15, old_shf=36, new_shf=18,
         content_split=[(8, 9), (9, 9), (9, 9)]),
    dict(mid='M06', shop='温润喂养旗舰店', cat='喂养', coop='品牌旗舰', join_date='2024-05-18',
         last_tier='A', just_promoted='否', owner='周晓敏',
         monthly_net=776000, p2_net=730000, mom=0.26, refund=0.027, new_cust=0.38, aov=210, ship48=0.982,
         dsr=(4.86, 4.86, 4.86), old_act=31, new_act=11, old_shf=38, new_shf=14,
         content_split=[(7, 7), (7, 8), (8, 8)]),
    dict(mid='M07', shop='星木益智旗舰店', cat='玩具', coop='品牌旗舰', join_date='2024-02-12',
         last_tier='A', just_promoted='否', owner='王宇轩',
         monthly_net=540000, p2_net=520000, mom=0.16, refund=0.040, new_cust=0.32, aov=185, ship48=0.965,
         dsr=(4.80, 4.80, 4.80), old_act=24, new_act=8, old_shf=30, new_shf=11,
         content_split=[(7, 7), (8, 7), (8, 8)]),
    dict(mid='M08', shop='舒眠棉品专卖店', cat='纸尿裤', coop='品牌授权', join_date='2024-07-01',
         last_tier='A', just_promoted='是', owner='林晨',
         monthly_net=340000, p2_net=330000, mom=0.06, refund=0.045, new_cust=0.26, aov=220, ship48=0.960,
         dsr=(4.78, 4.78, 4.78), old_act=22, new_act=4, old_shf=27, new_shf=6,
         content_split=[(6, 6), (6, 6), (6, 6)]),
    dict(mid='M09', shop='纯润母婴专营店', cat='洗护', coop='品牌授权', join_date='2023-11-05',
         last_tier='A', just_promoted='否', owner='张悦',
         monthly_net=460000, p2_net=430000, mom=0.18, refund=0.042, new_cust=0.36, aov=150, ship48=0.968,
         dsr=(4.80, 4.80, 4.80), old_act=23, new_act=7, old_shf=29, new_shf=9,
         content_split=[(7, 7), (7, 7), (8, 8)]),
    dict(mid='M10', shop='贝谷成长旗舰店', cat='辅食', coop='品牌旗舰', join_date='2024-06-18',
         last_tier='B', just_promoted='否', owner='赵思琪',
         monthly_net=420000, p2_net=390000, mom=0.26, refund=0.046, new_cust=0.40, aov=160, ship48=0.955,
         dsr=(4.76, 4.76, 4.76), old_act=22, new_act=6, old_shf=28, new_shf=8,
         content_split=[(7, 7), (7, 7), (8, 7)]),
    dict(mid='M11', shop='暖暖哺育专卖店', cat='喂养', coop='严选联营', join_date='2024-08-02',
         last_tier='A', just_promoted='否', owner='周晓敏',
         monthly_net=320000, p2_net=300000, mom=0.16, refund=0.048, new_cust=0.36, aov=205, ship48=0.940,
         dsr=(4.78, 4.78, 4.78), old_act=20, new_act=6, old_shf=25, new_shf=8,
         content_split=[(7, 7), (8, 7), (8, 9)]),

    # ---------- B 层（8家：含 M12 高分卡档A→B、M13 百万高规模低体验降档A→B、M14/M16 冲刺白名单、M15 新商≤90天保护期缓冲、M17 不入白名单对照） ----------
    dict(mid='M12', shop='安途童行专卖店', cat='出行装备', coop='严选联营', join_date='2024-09-01',
         last_tier='B', just_promoted='否', owner='陈子昂',
         monthly_net=260000, p2_net=240000, mom=0.28, refund=0.026, new_cust=0.46, aov=640, ship48=0.982,
         dsr=(4.86, 4.86, 4.86), old_act=21, new_act=7, old_shf=26, new_shf=9,
         content_split=[(7, 7), (7, 7), (8, 7)]),
    dict(mid='M13', shop='鲸悦母婴专营店', cat='纸尿裤', coop='严选联营', join_date='2023-09-12',
         last_tier='A', just_promoted='否', owner='林晨',
         monthly_net=1120000, p2_net=1060000, mom=0.16, refund=0.085, new_cust=0.26, aov=215, ship48=0.930,
         dsr=(4.76, 4.76, 4.76), old_act=36, new_act=10, old_shf=45, new_shf=14,
         content_split=[(6, 6), (7, 6), (7, 7)]),
    dict(mid='M14', shop='益智星球旗舰店', cat='玩具', coop='品牌旗舰', join_date='2024-06-05',
         last_tier='B', just_promoted='否', owner='王宇轩',
         monthly_net=385000, p2_net=370000, mom=0.10, refund=0.042, new_cust=0.28, aov=180, ship48=0.958,
         dsr=(4.80, 4.80, 4.80), old_act=20, new_act=6, old_shf=26, new_shf=9,
         content_split=[(7, 7), (7, 8), (8, 8)]),
    dict(mid='M15', shop='稚羽初护专卖店', cat='洗护', coop='品牌授权', join_date='2025-09-10',
         last_tier='B', just_promoted='否', owner='张悦',
         monthly_net=115000, p2_net=110000, mom=0.08, refund=0.045, new_cust=0.30, aov=145, ship48=0.935,
         dsr=(4.76, 4.76, 4.76), old_act=10, new_act=2, old_shf=14, new_shf=4,
         content_split=[(6, 6), (6, 6), (6, 6)]),
    dict(mid='M16', shop='禾田辅食专营店', cat='辅食', coop='严选联营', join_date='2024-04-22',
         last_tier='B', just_promoted='否', owner='赵思琪',
         monthly_net=291000, p2_net=270000, mom=0.26, refund=0.048, new_cust=0.30, aov=155, ship48=0.960,
         dsr=(4.78, 4.78, 4.78), old_act=21, new_act=7, old_shf=27, new_shf=10,
         content_split=[(7, 7), (7, 8), (8, 8)]),
    dict(mid='M17', shop='蜜语哺育专营店', cat='喂养', coop='严选联营', join_date='2024-07-15',
         last_tier='B', just_promoted='否', owner='周晓敏',
         monthly_net=190000, p2_net=175000, mom=0.28, refund=0.045, new_cust=0.30, aov=195, ship48=0.960,
         dsr=(4.80, 4.80, 4.80), old_act=20, new_act=6, old_shf=25, new_shf=8,
         content_split=[(7, 7), (7, 8), (8, 8)]),
    dict(mid='M18', shop='爱诺贝滋专卖店', cat='奶粉', coop='品牌授权', join_date='2024-05-03',
         last_tier='B', just_promoted='否', owner='李明远',
         monthly_net=220000, p2_net=210000, mom=0.10, refund=0.046, new_cust=0.30, aov=400, ship48=0.940,
         dsr=(4.78, 4.78, 4.78), old_act=16, new_act=4, old_shf=22, new_shf=6,
         content_split=[(7, 7), (7, 7), (7, 7)]),
    dict(mid='M19', shop='麦田优行专营店', cat='出行装备', coop='品牌授权', join_date='2024-03-20',
         last_tier='B', just_promoted='否', owner='陈子昂',
         monthly_net=250000, p2_net=240000, mom=0.08, refund=0.055, new_cust=0.36, aov=610, ship48=0.935,
         dsr=(4.76, 4.76, 4.76), old_act=15, new_act=3, old_shf=20, new_shf=5,
         content_split=[(6, 6), (6, 7), (7, 7)]),

    # ---------- C 层（5家：含 M20 百万高规模低体验降档B→C、M21 中度红线降两档A→C、M22 冲刺白名单C→B、M23 非保护正常降档B→C） ----------
    dict(mid='M20', shop='蓝海优选母婴店', cat='纸尿裤', coop='严选联营', join_date='2023-10-08',
         last_tier='B', just_promoted='否', owner='林晨',
         monthly_net=1040000, p2_net=1020000, mom=0.02, refund=0.124, new_cust=0.26, aov=210, ship48=0.890,
         dsr=(4.65, 4.65, 4.65), old_act=28, new_act=14, old_shf=38, new_shf=18,
         content_split=[(5, 6), (5, 6), (5, 6)]),
    dict(mid='M21', shop='星光童趣旗舰店', cat='玩具', coop='品牌旗舰', join_date='2024-01-12',
         last_tier='A', just_promoted='否', owner='王宇轩',
         monthly_net=450000, p2_net=420000, mom=0.18, refund=0.045, new_cust=0.36, aov=190, ship48=0.962,
         dsr=(4.80, 4.80, 4.80), old_act=21, new_act=7, old_shf=27, new_shf=10,
         content_split=[(7, 7), (7, 8), (8, 8)]),
    dict(mid='M22', shop='乐哺优选专卖店', cat='喂养', coop='品牌授权', join_date='2024-08-18',
         last_tier='C', just_promoted='否', owner='周晓敏',
         monthly_net=135000, p2_net=125000, mom=0.16, refund=0.062, new_cust=0.28, aov=185, ship48=0.930,
         dsr=(4.76, 4.76, 4.76), old_act=14, new_act=2, old_shf=19, new_shf=4,
         content_split=[(7, 7), (7, 7), (7, 7)]),
    dict(mid='M23', shop='净柔宝宝护理店', cat='洗护', coop='严选联营', join_date='2024-05-10',
         last_tier='B', just_promoted='否', owner='张悦',
         monthly_net=92000, p2_net=95000, mom=-0.04, refund=0.068, new_cust=0.26, aov=135, ship48=0.928,
         dsr=(4.76, 4.76, 4.76), old_act=10, new_act=2, old_shf=15, new_shf=4,
         content_split=[(6, 6), (6, 6), (6, 6)]),
    dict(mid='M24', shop='漫漫出行好物店', cat='出行装备', coop='严选联营', join_date='2024-08-25',
         last_tier='C', just_promoted='否', owner='陈子昂',
         monthly_net=68000, p2_net=67000, mom=0.02, refund=0.070, new_cust=0.22, aov=520, ship48=0.925,
         dsr=(4.68, 4.68, 4.68), old_act=8, new_act=2, old_shf=12, new_shf=4,
         content_split=[(5, 6), (5, 6), (5, 6)]),

    # ---------- D 层（4家：含 M25/M26 严重红线一票直降D，M27/M28 自然低分/硬门槛不足） ----------
    dict(mid='M25', shop='臻享营养旗舰店', cat='奶粉', coop='品牌授权', join_date='2023-11-20',
         last_tier='S', just_promoted='否', owner='李明远',
         monthly_net=920000, p2_net=870000, mom=0.18, refund=0.028, new_cust=0.38, aov=410, ship48=0.982,
         dsr=(4.86, 4.86, 4.86), old_act=28, new_act=10, old_shf=35, new_shf=13,
         content_split=[(8, 9), (8, 9), (9, 9)]),
    dict(mid='M26', shop='甜果辅食专卖店', cat='辅食', coop='严选联营', join_date='2024-06-11',
         last_tier='B', just_promoted='否', owner='赵思琪',
         monthly_net=240000, p2_net=225000, mom=0.16, refund=0.045, new_cust=0.28, aov=150, ship48=0.955,
         dsr=(4.76, 4.76, 4.76), old_act=16, new_act=4, old_shf=22, new_shf=6,
         content_split=[(7, 7), (7, 7), (7, 7)]),
    dict(mid='M27', shop='童年小栈玩具店', cat='玩具', coop='严选联营', join_date='2024-08-05',
         last_tier='D', just_promoted='否', owner='王宇轩',
         monthly_net=38000, p2_net=38000, mom=-0.12, refund=0.095, new_cust=0.12, aov=140, ship48=0.885,
         dsr=(4.50, 4.50, 4.50), old_act=6, new_act=0, old_shf=11, new_shf=0,
         content_split=[(3, 4), (3, 4), (3, 4)]),
    dict(mid='M28', shop='初乳优品营养店', cat='奶粉', coop='严选联营', join_date='2024-10-12',
         last_tier='C', just_promoted='否', owner='李明远',
         monthly_net=24000, p2_net=25000, mom=-0.08, refund=0.085, new_cust=0.18, aov=360, ship48=0.900,
         dsr=(4.55, 4.55, 4.55), old_act=6, new_act=1, old_shf=10, new_shf=2,
         content_split=[(4, 5), (4, 5), (4, 5)]),
]

# 合规红线稽核事件明细（附件03唯一数据源）
REDLINE_EVENTS = [
    ('RL-202509-01', 'M25', '2025-10-14', '母婴质检抽检不合格',
     '平台飞检发现批次婴幼儿奶粉营养标签实测值与备案不符并涉微生物超标预警',
     15, '严重一票否决', '一票降级至D层+权益全冻结+下架同批次商品整改'),
    ('RL-202511-02', 'M26', '2025-11-12', '严重虚假发货',
     '双11期间连续32笔辅食订单上传空包单号且48h后无实际物理揽收轨迹',
     12, '严重一票否决', '一票降级至D层+权益全冻结+赔付消费者违约金'),
    ('RL-202510-03', 'M21', '2025-10-28', '价格欺诈先涨后降',
     '双11预热前7天大幅抬高原价再叠加虚假满减宣传，经价格稽查核实',
     6, '中度红线', '计入中度红线扣分（累计达6分及以上触发降两档）'),
    ('RL-202511-04', 'M21', '2025-11-18', '未经报备跨类目乱挂',
     '将普通木制摆件误挂入0-3岁婴幼儿益智玩具安全类目引流',
     2, '轻度违规', '累计红线积分达8分，触发TIER-04降两档+权益部分冻结'),
    ('RL-202511-05', 'M09', '2025-11-06', '活动报备延迟',
     '大促满减素材延迟4小时提交备案，未造成客诉及价差损失',
     3, '轻度警示', '累计红线3分(<6分阈值)，不触发降级，记入轻度警示'),
]

# ============================================================
# 1. 从主数据生成原始分周期/分货品明细表，保证跨表精确自洽
# ============================================================
def build_raw_records():
    period_rows = {}
    sku_rows = {}
    content_rows = {}
    for m in MERCHANTS:
        mid = m['mid']
        total_net = m['monthly_net'] * 3
        p2_net = m['p2_net']
        p3_net = round(p2_net * (1.0 + m['mom']))
        p1_net = total_net - p2_net - p3_net
        assert p1_net > 0, f'{mid} p1_net <= 0: {p1_net}'

        p_list = []
        for (pid, pwin), p_net in zip(PERIODS, [p1_net, p2_net, p3_net]):
            gross = round(p_net / (1.0 - m['refund']))
            refund_amt = gross - p_net
            new_cust_amt = round(p_net * m['new_cust'])
            old_cust_amt = p_net - new_cust_amt
            orders = max(20, round(gross / m['aov']))
            ship_48h_orders = round(orders * m['ship48'])
            p_list.append(dict(
                pid=pid, pwin=pwin, gross=gross, refund=refund_amt, net=p_net,
                new_cust=new_cust_amt, old_cust=old_cust_amt,
                orders=orders, ship48=ship_48h_orders
            ))
        period_rows[mid] = p_list

        tot_act = m['old_act'] + m['new_act']
        new_gmv = round(total_net * (m['new_act'] / tot_act) * 0.85)
        old_gmv = total_net - new_gmv
        sku_rows[mid] = [
            dict(attr='常规老品', shelf=m['old_shf'], active=m['old_act'], net=old_gmv),
            dict(attr='近90天新品', shelf=m['new_shf'], active=m['new_act'], net=new_gmv),
        ]

        c_list = []
        for (pid, pwin), (lv, vd) in zip(PERIODS, m['content_split']):
            c_list.append(dict(pid=pid, pwin=pwin, live=lv, video=vd, total=lv + vd, baseline=20))
        content_rows[mid] = c_list
    return period_rows, sku_rows, content_rows


PERIOD_DATA, SKU_DATA, CONTENT_DATA = build_raw_records()


# ============================================================
# 2. TIER-01~06 评分与规则引擎（全部从原始明细复算）
# ============================================================
def sc_monthly_gmv(v):
    if v >= 800000:
        return 25, f'月均净GMV={v:,.0f}元≥80万'
    if v >= 500000:
        return 21, f'月均净GMV={v:,.0f}元∈[50万,80万)'
    if v >= 300000:
        return 17, f'月均净GMV={v:,.0f}元∈[30万,50万)'
    if v >= 150000:
        return 12, f'月均净GMV={v:,.0f}元∈[15万,30万)'
    if v >= 50000:
        return 7, f'月均净GMV={v:,.0f}元∈[5万,15万)'
    return 3, f'月均净GMV={v:,.0f}元<5万'


def sc_active_sku(n):
    if n >= 40:
        return 10, f'动销SKU={n}个≥40'
    if n >= 25:
        return 8, f'动销SKU={n}个∈[25,40)'
    if n >= 15:
        return 6, f'动销SKU={n}个∈[15,25)'
    if n >= 8:
        return 4, f'动销SKU={n}个∈[8,15)'
    return 2, f'动销SKU={n}个<8'


def sc_mom(r):
    p = r * 100
    if p >= 25:
        return 15, f'环比增速={p:.1f}%≥25%'
    if p >= 15:
        return 12, f'环比增速={p:.1f}%∈[15%,25%)'
    if p >= 5:
        return 9, f'环比增速={p:.1f}%∈[5%,15%)'
    if p >= 0:
        return 6, f'环比增速={p:.1f}%∈[0%,5%)'
    if p >= -10:
        return 3, f'环比增速={p:.1f}%∈[-10%,0%)'
    return 0, f'环比增速={p:.1f}%<-10%'


def sc_new_cust(r):
    p = r * 100
    if p >= 45:
        return 10, f'新客贡献比={p:.1f}%≥45%'
    if p >= 35:
        return 8, f'新客贡献比={p:.1f}%∈[35%,45%)'
    if p >= 25:
        return 6, f'新客贡献比={p:.1f}%∈[25%,35%)'
    if p >= 15:
        return 4, f'新客贡献比={p:.1f}%∈[15%,25%)'
    return 2, f'新客贡献比={p:.1f}%<15%'


def sc_ship48(r):
    p = r * 100
    if p >= 98:
        return 9, f'48h发货率={p:.1f}%≥98%'
    if p >= 95:
        return 7, f'48h发货率={p:.1f}%∈[95%,98%)'
    if p >= 92:
        return 5, f'48h发货率={p:.1f}%∈[92%,95%)'
    if p >= 88:
        return 3, f'48h发货率={p:.1f}%∈[88%,92%)'
    return 0, f'48h发货率={p:.1f}%<88%'


def sc_refund(r):
    p = r * 100
    if p <= 3.0 + 1e-9:
        return 8, f'净退款率={p:.2f}%≤3.0%'
    if p <= 5.0 + 1e-9:
        return 6, f'净退款率={p:.2f}%∈(3.0%,5.0%]'
    if p <= 8.0 + 1e-9:
        return 4, f'净退款率={p:.2f}%∈(5.0%,8.0%]'
    if p <= 12.0 + 1e-9:
        return 2, f'净退款率={p:.2f}%∈(8.0%,12.0%]'
    return 0, f'净退款率={p:.2f}%>12.0%'


def sc_dsr(v):
    if v >= 4.85:
        return 8, f'综合DSR={v:.2f}≥4.85'
    if v >= 4.75:
        return 6, f'综合DSR={v:.2f}∈[4.75,4.85)'
    if v >= 4.60:
        return 4, f'综合DSR={v:.2f}∈[4.60,4.75)'
    if v >= 4.40:
        return 2, f'综合DSR={v:.2f}∈[4.40,4.60)'
    return 0, f'综合DSR={v:.2f}<4.40'


def sc_new_sku(r):
    p = r * 100
    if p >= 30:
        return 8, f'新品动销占比={p:.1f}%≥30%'
    if p >= 20:
        return 6, f'新品动销占比={p:.1f}%∈[20%,30%)'
    if p >= 10:
        return 4, f'新品动销占比={p:.1f}%∈[10%,20%)'
    if p >= 5:
        return 2, f'新品动销占比={p:.1f}%∈[5%,10%)'
    return 0, f'新品动销占比={p:.1f}%<5%'


def sc_content(r):
    p = r * 100
    if p >= 85:
        return 7, f'内容达标率={p:.1f}%≥85%'
    if p >= 70:
        return 5, f'内容达标率={p:.1f}%∈[70%,85%)'
    if p >= 50:
        return 3, f'内容达标率={p:.1f}%∈[50%,70%)'
    if p >= 30:
        return 1, f'内容达标率={p:.1f}%∈[30%,50%)'
    return 0, f'内容达标率={p:.1f}%<30%'


def score_band(total):
    for t in TIERS:
        if total >= TIER_MIN_SCORE[t]:
            return t
    return 'D'


def hard_fail_reasons(tier, monthly_net, d3, refund_rate, ship48_rate):
    h = TIER_HARD[tier]
    reasons = []
    if monthly_net < h['gmv'] - 1e-6:
        reasons.append(f"月均净GMV {monthly_net:,.0f}<{h['gmv']:,.0f}")
    if d3 < h['d3']:
        reasons.append(f"D3体验分 {d3}<{h['d3']}")
    if refund_rate > h['max_refund'] + 1e-9:
        reasons.append(f"净退款率 {refund_rate*100:.2f}%>{h['max_refund']*100:.1f}%")
    if ship48_rate < h['min_ship48'] - 1e-9:
        reasons.append(f"48h发货率 {ship48_rate*100:.1f}%<{h['min_ship48']*100:.1f}%")
    return reasons


def evaluate_all():
    res = {}
    for m in MERCHANTS:
        mid = m['mid']
        ps = PERIOD_DATA[mid]
        skus = SKU_DATA[mid]
        cont = CONTENT_DATA[mid]

        total_gross = sum(p['gross'] for p in ps)
        total_refund = sum(p['refund'] for p in ps)
        total_net = sum(p['net'] for p in ps)
        monthly_net = total_net / 3.0
        p2_net = ps[1]['net']
        p3_net = ps[2]['net']
        mom_rate = (p3_net - p2_net) / p2_net
        total_new_cust = sum(p['new_cust'] for p in ps)
        new_cust_ratio = total_new_cust / total_net
        total_orders = sum(p['orders'] for p in ps)
        total_ship48 = sum(p['ship48'] for p in ps)
        ship48_rate = total_ship48 / total_orders
        refund_rate = total_refund / total_gross
        dsr_avg = round(sum(m['dsr']) / 3.0, 2)

        old_act = skus[0]['active']
        new_act = skus[1]['active']
        total_act = old_act + new_act
        new_sku_ratio = new_act / total_act
        content_done = sum(c['total'] for c in cont)
        content_rate = content_done / CONTENT_BASELINE

        d1a, d1a_n = sc_monthly_gmv(monthly_net)
        d1b, d1b_n = sc_active_sku(total_act)
        d1 = d1a + d1b

        d2a, d2a_n = sc_mom(mom_rate)
        d2b, d2b_n = sc_new_cust(new_cust_ratio)
        d2 = d2a + d2b

        d3a, d3a_n = sc_ship48(ship48_rate)
        d3b, d3b_n = sc_refund(refund_rate)
        d3c, d3c_n = sc_dsr(dsr_avg)
        d3 = d3a + d3b + d3c

        d4a, d4a_n = sc_new_sku(new_sku_ratio)
        d4b, d4b_n = sc_content(content_rate)
        d4 = d4a + d4b

        total_score = d1 + d2 + d3 + d4
        init_band = score_band(total_score)

        # TIER-03 硬门槛校验
        hard_tier = 'D'
        for t in TIERS[TIERS.index(init_band):]:
            if not hard_fail_reasons(t, monthly_net, d3, refund_rate, ship48_rate):
                hard_tier = t
                break
        init_hard_fails = hard_fail_reasons(init_band, monthly_net, d3, refund_rate, ship48_rate)
        if hard_tier == init_band:
            hard_tag = '硬门槛全过'
        elif any('月均净GMV' in r for r in init_hard_fails) and not any('D3体验分' in r or '退款率' in r or '发货率' in r for r in init_hard_fails):
            hard_tag = f'高分低规模卡档({init_band}→{hard_tier})'
        else:
            hard_tag = f'体验履约不达标降档({init_band}→{hard_tier})'

        # TIER-04 合规红线校验
        ev_list = [e for e in REDLINE_EVENTS if e[1] == mid]
        rl_pts = sum(e[5] for e in ev_list)
        has_veto = any(e[6] == '严重一票否决' for e in ev_list) or rl_pts >= 12
        redline_downgraded = False
        if has_veto:
            tier_after_rl = 'D'
            rl_tag = f'严重红线({rl_pts}分≥12)一票直降D'
            equity_status = '权益全冻结'
            redline_downgraded = True
        elif rl_pts >= 6:
            new_idx = min(len(TIERS) - 1, TIERS.index(hard_tier) + 2)
            tier_after_rl = TIERS[new_idx]
            rl_tag = f'中度红线({rl_pts}分∈[6,12))降两档({hard_tier}→{tier_after_rl})'
            equity_status = '权益部分冻结'
            redline_downgraded = True
        elif rl_pts > 0:
            tier_after_rl = hard_tier
            rl_tag = f'轻微警示({rl_pts}分<6阈值,不降档)'
            equity_status = '正常(附警示)'
        else:
            tier_after_rl = hard_tier
            rl_tag = '无违规(0分)'
            equity_status = '正常'

        # TIER-05 新晋/新商保护期缓冲
        tenure_days = (ANCHOR_DT - date.fromisoformat(m['join_date'])).days
        is_new_merchant = tenure_days <= 90
        is_protected = (m['just_promoted'] == '是') or is_new_merchant
        last_tier = m['last_tier']

        if not redline_downgraded and TIER_RANK[tier_after_rl] < TIER_RANK[last_tier] and is_protected:
            final_tier = last_tier
            reason_src = '上期刚晋级' if m['just_promoted'] == '是' else f'新商入驻{tenure_days}天≤90天'
            buffer_tag = f'保护期缓冲({reason_src}:保留{last_tier}+黄牌观察)'
            equity_status = '黄牌观察(暂停新增倾斜)'
            migration_tag = '保护缓冲(黄牌)'
        else:
            final_tier = tier_after_rl
            if redline_downgraded:
                buffer_tag = '命中合规红线不适用保护期'
                migration_tag = '红线直降' if has_veto else '红线降两档'
            elif TIER_RANK[final_tier] < TIER_RANK[last_tier]:
                buffer_tag = '非新晋/非≤90天新商(真实降档)'
                if '卡档' in hard_tag:
                    migration_tag = '硬门槛卡档降档'
                elif '体验履约' in hard_tag:
                    migration_tag = '高规模低体验降档'
                else:
                    migration_tag = '真实降档'
            elif TIER_RANK[final_tier] > TIER_RANK[last_tier]:
                buffer_tag = '自然晋级'
                migration_tag = '自然晋级'
            else:
                buffer_tag = '层级维持'
                if '卡档' in hard_tag:
                    migration_tag = '高分低规模卡档'
                elif '体验履约' in hard_tag:
                    migration_tag = '高规模低体验降档'
                else:
                    migration_tag = '维持'

        # TIER-06 升层冲刺白名单
        sprint_flag = False
        sprint_gap = '—'
        sprint_note = '—'
        if final_tier == 'S':
            sprint_note = '已达最高S层'
        elif redline_downgraded:
            sprint_note = '命中红线冻结，不入白名单'
        elif '保护期缓冲' in buffer_tag:
            sprint_note = '黄牌观察保护期，不入白名单'
        else:
            nxt = TIERS[TIERS.index(final_tier) - 1]
            nh = TIER_HARD[nxt]
            score_gap = TIER_MIN_SCORE[nxt] - total_score
            gmv_gap_amt = max(0.0, nh['gmv'] - monthly_net)
            gmv_gap_pct = gmv_gap_amt / nh['gmv'] if nh['gmv'] > 0 else 0.0
            non_gmv_fails = []
            if d3 < nh['d3']:
                non_gmv_fails.append(f"D3体验分差{nh['d3']-d3}分")
            if refund_rate > nh['max_refund'] + 1e-9:
                non_gmv_fails.append(f"净退款率超{(refund_rate-nh['max_refund'])*100:.2f}pct")
            if ship48_rate < nh['min_ship48'] - 1e-9:
                non_gmv_fails.append(f"48h发货率差{(nh['min_ship48']-ship48_rate)*100:.1f}pct")

            if not non_gmv_fails and ((0 < score_gap <= 2.0 and gmv_gap_pct <= 0.05) or (score_gap <= 0 and 0 < gmv_gap_pct <= 0.05)):
                sprint_flag = True
                gaps = []
                if score_gap > 0:
                    gaps.append(f"总分距{nxt}层({TIER_MIN_SCORE[nxt]}分)差{score_gap:.0f}分")
                if gmv_gap_amt > 0:
                    gaps.append(f"月均净GMV距{nxt}层({nh['gmv']/10000:.0f}万)差¥{gmv_gap_amt:,.0f}({gmv_gap_pct*100:.1f}%)")
                sprint_gap = '；'.join(gaps)
                sprint_note = f'入围{nxt}层冲刺白名单'
            else:
                reasons_no = []
                if score_gap > 2.0:
                    reasons_no.append(f'总分差{score_gap:.0f}分>2.0')
                if gmv_gap_pct > 0.05:
                    reasons_no.append(f'GMV缺口{gmv_gap_pct*100:.1f}%>5.0%')
                reasons_no.extend(non_gmv_fails)
                sprint_note = '未入围(' + '；'.join(reasons_no) + ')'

        res[mid] = dict(
            mid=mid, shop=m['shop'], cat=m['cat'], coop=m['coop'],
            join_date=m['join_date'], tenure_days=tenure_days,
            is_new_merchant=is_new_merchant, last_tier=last_tier,
            just_promoted=m['just_promoted'], owner=m['owner'],
            total_gross=total_gross, total_refund=total_refund, total_net=total_net,
            monthly_net=round(monthly_net, 2), p1_net=ps[0]['net'], p2_net=p2_net, p3_net=p3_net,
            mom_rate=round(mom_rate, 4), total_new_cust=total_new_cust,
            new_cust_ratio=round(new_cust_ratio, 4),
            total_orders=total_orders, total_ship48=total_ship48,
            ship48_rate=round(ship48_rate, 4), refund_rate=round(refund_rate, 4),
            dsr_tuple=m['dsr'], dsr_avg=dsr_avg,
            old_act=old_act, new_act=new_act, total_act=total_act,
            new_sku_ratio=round(new_sku_ratio, 4),
            content_done=content_done, content_rate=round(content_rate, 4),
            d1a=d1a, d1a_n=d1a_n, d1b=d1b, d1b_n=d1b_n, d1=d1,
            d2a=d2a, d2a_n=d2a_n, d2b=d2b, d2b_n=d2b_n, d2=d2,
            d3a=d3a, d3a_n=d3a_n, d3b=d3b, d3b_n=d3b_n, d3c=d3c, d3c_n=d3c_n, d3=d3,
            d4a=d4a, d4a_n=d4a_n, d4b=d4b, d4b_n=d4b_n, d4=d4,
            total_score=total_score, init_band=init_band,
            init_hard_fails=init_hard_fails, hard_tier=hard_tier, hard_tag=hard_tag,
            rl_pts=rl_pts, has_veto=has_veto, redline_downgraded=redline_downgraded,
            tier_after_rl=tier_after_rl, rl_tag=rl_tag,
            buffer_tag=buffer_tag, final_tier=final_tier,
            equity_status=equity_status, migration_tag=migration_tag,
            sprint_flag=sprint_flag, sprint_gap=sprint_gap, sprint_note=sprint_note,
        )
    return res


RESULT = evaluate_all()
ORDER = sorted([m['mid'] for m in MERCHANTS],
               key=lambda k: (-TIER_RANK[RESULT[k]['final_tier']], -RESULT[k]['total_score'], k))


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
# 3. 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 商家基础档案与上期层级 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows_01 = []
    for m in MERCHANTS:
        r = RESULT[m['mid']]
        rows_01.append([
            m['mid'], m['shop'], m['cat'], m['coop'], m['join_date'],
            r['tenure_days'], '是' if r['is_new_merchant'] else '否',
            m['last_tier'], m['just_promoted'], m['owner']
        ])
    write_table(wb, '商家基础档案', f'棉朵BloomBaby严选开放平台商家基础档案（基准日{ANCHOR_DATE}·共28家）',
                ['商家ID', '店铺名称', '主营品类', '合作模式', '入驻日期',
                 '截至12月1日入驻天数', '是否新商(≤90天)', '上期(11月)层级',
                 '上期是否刚晋级', '所属运营小二'],
                rows_01, [10, 20, 12, 12, 14, 20, 16, 16, 16, 14])
    write_table(wb, '入驻与保护口径', '基础档案与新晋/新商保护期字段口径',
                ['字段', '口径说明'], [
                    ['评估基准日', f'{ANCHOR_DATE}（执行12月全池商家分层定级，货币CNY）'],
                    ['入驻天数', f'截至{ANCHOR_DATE}的自然日天数 = ({ANCHOR_DATE} - 入驻日期).days'],
                    ['是否新商(≤90天)', '入驻天数≤90天（即入驻日期≥2025-09-02）标记为「是」，纳入TIER-05新商保护期候选'],
                    ['上期是否刚晋级', '上期（11月定级）刚从较低层级晋升至当前上期层级的商家标记为「是」，纳入TIER-05保护期候选'],
                    ['保护期互斥说明', '依据TIER-04与TIER-05，触发严重/中度合规红线降级的商家不享有保护期缓冲权益'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件01_商家基础档案与上期层级.xlsx'))

    # ---------- 附件02 近90天交易规模与增长明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    p_rows = []
    for m in MERCHANTS:
        mid = m['mid']
        for p in PERIOD_DATA[mid]:
            p_rows.append([
                mid, m['shop'], p['pid'], p['pwin'],
                p['gross'], p['refund'], p['net'],
                p['new_cust'], p['old_cust'], p['orders']
            ])
    write_table(wb, '分周期交易明细', f'近90天分周期交易与退款原始明细（{WINDOW_STR}·84行）',
                ['商家ID', '店铺名称', '周期', '统计时间窗', '毛GMV(元)',
                 '退款金额(元)', '净GMV(元)', '新客净GMV(元)', '老客净GMV(元)', '应发货订单数'],
                p_rows, [10, 20, 8, 24, 14, 14, 14, 14, 14, 14])
    sum_rows = []
    for m in MERCHANTS:
        r = RESULT[m['mid']]
        sum_rows.append([
            r['mid'], r['shop'], r['total_gross'], r['total_refund'],
            r['total_net'], round(r['monthly_net'], 2), r['p2_net'], r['p3_net'],
            f"{r['mom_rate']*100:.2f}%", r['total_new_cust'], f"{r['new_cust_ratio']*100:.2f}%"
        ])
    write_table(wb, '交易与增长汇总', '近90天交易规模与增长口径汇总（由分周期明细聚合）',
                ['商家ID', '店铺名称', '90天总毛GMV(元)', '90天总退款(元)',
                 '90天总净GMV(元)', '月均净GMV(元)', 'P2净GMV(元)', 'P3净GMV(元)',
                 'GMV环比增速', '90天新客净GMV(元)', '新客贡献比'],
                sum_rows, [10, 20, 16, 16, 16, 16, 14, 14, 14, 18, 12])
    write_table(wb, '口径说明', '交易规模与增长口径说明',
                ['指标', '公式与口径'], [
                    ['统计时间窗', '近90天（2025-09-02~2025-11-30），等分P1(09-02~10-01)、P2(10-02~10-31)、P3(11-01~11-30)三个30天周期'],
                    ['净GMV', '净GMV = 毛GMV - 退款金额（含新客净GMV与老客净GMV，两者之和严格等于净GMV）'],
                    ['月均净GMV', '全池28家统一按近90天总净GMV ÷ 3 核算（含入驻≤90天新商，不做天数折算，对齐客观体量门槛）'],
                    ['GMV环比增速', '最新30天周期P3净GMV较上一30天周期P2净GMV环比 = (P3净GMV - P2净GMV) ÷ P2净GMV'],
                    ['新客贡献比', '90天新客净GMV合计 ÷ 90天总净GMV合计'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件02_近90天交易规模与增长明细.xlsx'))

    # ---------- 附件03 体验履约与合规审计记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    f_rows = []
    for m in MERCHANTS:
        mid = m['mid']
        for p in PERIOD_DATA[mid]:
            f_rows.append([
                mid, m['shop'], p['pid'], p['pwin'],
                p['orders'], p['ship48'], f"{p['ship48']/p['orders']*100:.1f}%"
            ])
    write_table(wb, '分周期履约明细', f'近90天分周期订单发货明细（{WINDOW_STR}·84行）',
                ['商家ID', '店铺名称', '周期', '统计时间窗',
                 '应发货订单数', '48h内揽收订单数', '周期48h发货率'],
                f_rows, [10, 20, 8, 24, 14, 18, 16])
    exp_rows = []
    for m in MERCHANTS:
        r = RESULT[m['mid']]
        d_desc, d_serv, d_logi = r['dsr_tuple']
        exp_rows.append([
            r['mid'], r['shop'], r['total_orders'], r['total_ship48'],
            f"{r['ship48_rate']*100:.2f}%", r['total_refund'], r['total_gross'],
            f"{r['refund_rate']*100:.2f}%", f"{d_desc:.2f}", f"{d_serv:.2f}",
            f"{d_logi:.2f}", f"{r['dsr_avg']:.2f}"
        ])
    write_table(wb, '履约与DSR汇总', '近90天体验履约与净退款汇总（跨附件引用毛GMV与退款）',
                ['商家ID', '店铺名称', '90天应发货单数', '90天48h揽收单数',
                 '48h准时发货率', '90天总退款(元)', '90天总毛GMV(元)',
                 '净退款率', '描述DSR', '服务DSR', '物流DSR', '店铺综合DSR'],
                exp_rows, [10, 20, 16, 18, 14, 16, 16, 12, 11, 11, 11, 14])
    rl_rows = [list(e) for e in REDLINE_EVENTS]
    write_table(wb, '合规红线事件明细', '近90天平台合规稽核与红线事件记录',
                ['事件ID', '商家ID', '发生日期', '违规类型', '事件摘要',
                 '红线扣分', '红线级别', '审计处置建议'],
                rl_rows, [14, 10, 12, 20, 56, 10, 16, 38])
    write_table(wb, '口径说明', '体验履约与合规红线口径',
                ['指标', '公式与口径'], [
                    ['48h准时发货率', '近90天三周期48h内揽收订单数之和 ÷ 近90天总应发货订单数之和（分子分母加总口径）'],
                    ['净退款率', '近90天总退款金额 ÷ 近90天总毛GMV（与附件02数值严格同源）'],
                    ['店铺综合DSR', '三项DSR算术均值 = (描述相符DSR + 服务态度DSR + 物流服务DSR) ÷ 3'],
                    ['合规红线扣分', '近90天（2025-09-02~2025-11-30）有效稽核扣分累计；≥12分或严重一票否决事件直降D层；[6,12)分强制降两档；<6分仅作轻度警示'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件03_体验履约与合规审计记录.xlsx'))

    # ---------- 附件04 货品动销与内容运营明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sku_table = []
    for m in MERCHANTS:
        mid = m['mid']
        for sr in SKU_DATA[mid]:
            sku_table.append([
                mid, m['shop'], sr['attr'], sr['shelf'], sr['active'], sr['net']
            ])
    write_table(wb, '类目货品动销明细', f'近90天商家货品结构与动销SKU明细（{WINDOW_STR}·56行）',
                ['商家ID', '店铺名称', '货品属性', '在架SKU数', '动销SKU数', '对应净GMV(元)'],
                sku_table, [10, 20, 14, 12, 12, 16])
    cnt_table = []
    for m in MERCHANTS:
        mid = m['mid']
        for cr in CONTENT_DATA[mid]:
            cnt_table.append([
                mid, m['shop'], cr['pid'], cr['pwin'],
                cr['live'], cr['video'], cr['total'], cr['baseline']
            ])
    write_table(wb, '自播与内容达标明细', f'近90天分周期自播及短视频内容达标明细（{WINDOW_STR}·84行）',
                ['商家ID', '店铺名称', '周期', '统计时间窗',
                 '自播有效达标场次', '优质短视频达标篇数', '有效达标合计', '周期考核基线'],
                cnt_table, [10, 20, 8, 24, 18, 20, 14, 14])
    write_table(wb, '口径说明', '货品动销与内容运营口径',
                ['指标', '公式与口径'], [
                    ['动销SKU数', '常规老品动销SKU数 + 近90天新品动销SKU数（近90天有效净成交≥1件的SKU）'],
                    ['新品动销占比', '近90天新品动销SKU数 ÷ 总动销SKU数（新品指2025-09-02后首次上架SKU）'],
                    ['货品GMV一致性', '每商常规老品与近90天新品净GMV之和严格等于附件02近90天总净GMV'],
                    ['自播/内容达标率', f'近90天有效达标内容总次数（自播有效场次+优质短视频篇数）÷ 平台统一90天考核基线（{CONTENT_BASELINE}次）'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件04_货品动销与内容运营明细.xlsx'))

    # ---------- 附件05 商家分层规则与定级口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules_05 = [
        ['TIER-01', '评价窗口与四维权重',
         f'基准日{ANCHOR_DATE}，基于近90天({WINDOW_STR}，P1/P2/P3三周期)经营数据，货币CNY。四维总分100=D1规模35(月均净GMV25+动销SKU10)+D2增长25(GMV环比15+新客贡献10)+D3体验履约25(48h发货9+净退款率8+综合DSR8)+D4货品内容15(新品动销占比8+内容达标率7)。',
         '权重合计100，严禁调整'],
        ['TIER-02', '评分初档映射',
         '按四维总分映射初判层级：S≥85分；A∈[72,85)分；B∈[56,72)分；C∈[40,56)分；D<40分。',
         '仅作初判，须经TIER-03~05校正'],
        ['TIER-03', '绝对硬门槛校验',
         '各层绝对硬门槛：S(月均净GMV≥80万,D3≥19,净退款率≤5.0%,48h发货≥95.0%)；A(月均净GMV≥30万,D3≥16,净退款率≤8.0%,48h发货≥92.0%)；B(月均净GMV≥10万,D3≥12,净退款率≤12.0%)；C(月均净GMV≥3万,D3≥6)；D(无下限)。须取同时满足初档与全部硬门槛的最高层级，显式执行高分低规模卡档与高规模低体验降档。',
         '所有硬门槛AND联立'],
        ['TIER-04', '合规红线直降与冻结',
         '近90天有效红线积分：严重红线(≥12分或母婴质检不合格/售假造假/严重虚假发货一票否决)无论得分多高直接降级至D层并权益全冻结；中度红线([6,12)分)在硬门槛后层级基础上强制降两档并权益部分冻结；<6分仅作轻度警示不降档。',
         '合规优先级高于评分与保护期'],
        ['TIER-05', '新晋与新商保护期缓冲',
         '未命中TIER-04红线降级、且硬门槛后定级低于上期层级的商家，若满足「上期刚晋级=是」或「入驻天数≤90天」，启用保护期缓冲：保留原层级不降级，并加挂「黄牌观察」（暂停新增资源倾斜，下期未达标则正式降档）。',
         '红线商家不可享保护期'],
        ['TIER-06', '升层冲刺白名单',
         '最终定级非S、无红线降级且非黄牌观察商家：若目标上一层级的非GMV硬门槛已全部达标，且满足「(0<总分缺口≤2.0分 且 GMV缺口≤5.0%)」或「(总分已达标 且 0<GMV缺口≤5.0%)」，自动列入升层冲刺白名单并标出准确缺口项。',
         '硬门槛差距>5%或体验不达标不入围'],
        ['TIER-07', '分层权益配置矩阵',
         '按最终定级匹配S/A/B/C/D五层流量加权、返点比例、大促坑位与运营对接频次；黄牌观察暂停新增资源倾斜，部分冻结取消返点及加权坑位，全冻结取消大促资格并限期整改。',
         '对应权益表'],
        ['TIER-08', '口径边界与数据血缘',
         '本题聚焦2025-12-01单期全池商家层级划分；不展开跨季度5×5迁移矩阵及资源预算增减测算，亦不替代后续单商诊断与任务包生成。月均净GMV统一÷3，比率均以90天汇总分子÷分母复算。',
         '严守s3任务边界'],
    ]
    write_table(wb, '分层规则总表', '商家分层规则引擎 TIER-01~08',
                ['规则编号', '规则名称', '规则正文', '执行约束'], rules_05, [12, 22, 108, 28])

    bins_05 = [
        ['D1规模(35)', 'D1a 月均净GMV', '≥800,000元', 25, '近90天总净GMV÷3'],
        ['D1规模(35)', 'D1a 月均净GMV', '[500,000, 800,000)元', 21, '同上'],
        ['D1规模(35)', 'D1a 月均净GMV', '[300,000, 500,000)元', 17, '同上'],
        ['D1规模(35)', 'D1a 月均净GMV', '[150,000, 300,000)元', 12, '同上'],
        ['D1规模(35)', 'D1a 月均净GMV', '[50,000, 150,000)元', 7, '同上'],
        ['D1规模(35)', 'D1a 月均净GMV', '<50,000元', 3, '同上'],
        ['D1规模(35)', 'D1b 动销SKU数', '≥40个', 10, '老品+新品动销SKU之和'],
        ['D1规模(35)', 'D1b 动销SKU数', '[25, 40)个', 8, '同上'],
        ['D1规模(35)', 'D1b 动销SKU数', '[15, 25)个', 6, '同上'],
        ['D1规模(35)', 'D1b 动销SKU数', '[8, 15)个', 4, '同上'],
        ['D1规模(35)', 'D1b 动销SKU数', '<8个', 2, '同上'],
        ['D2增长(25)', 'D2a GMV环比增速', '≥25%', 15, '(P3净GMV-P2净GMV)÷P2净GMV'],
        ['D2增长(25)', 'D2a GMV环比增速', '[15%, 25%)', 12, '同上'],
        ['D2增长(25)', 'D2a GMV环比增速', '[5%, 15%)', 9, '同上'],
        ['D2增长(25)', 'D2a GMV环比增速', '[0%, 5%)', 6, '同上'],
        ['D2增长(25)', 'D2a GMV环比增速', '[-10%, 0%)', 3, '同上'],
        ['D2增长(25)', 'D2a GMV环比增速', '<-10%', 0, '同上'],
        ['D2增长(25)', 'D2b 新客贡献比', '≥45%', 10, '90天新客净GMV÷总净GMV'],
        ['D2增长(25)', 'D2b 新客贡献比', '[35%, 45%)', 8, '同上'],
        ['D2增长(25)', 'D2b 新客贡献比', '[25%, 35%)', 6, '同上'],
        ['D2增长(25)', 'D2b 新客贡献比', '[15%, 25%)', 4, '同上'],
        ['D2增长(25)', 'D2b 新客贡献比', '<15%', 2, '同上'],
        ['D3体验履约(25)', 'D3a 48h准时发货率', '≥98.0%', 9, '90天48h揽收单数÷总应发货单数'],
        ['D3体验履约(25)', 'D3a 48h准时发货率', '[95.0%, 98.0%)', 7, '同上'],
        ['D3体验履约(25)', 'D3a 48h准时发货率', '[92.0%, 95.0%)', 5, '同上'],
        ['D3体验履约(25)', 'D3a 48h准时发货率', '[88.0%, 92.0%)', 3, '同上'],
        ['D3体验履约(25)', 'D3a 48h准时发货率', '<88.0%', 0, '同上'],
        ['D3体验履约(25)', 'D3b 净退款率', '≤3.0%', 8, '90天总退款÷总毛GMV'],
        ['D3体验履约(25)', 'D3b 净退款率', '(3.0%, 5.0%]', 6, '同上'],
        ['D3体验履约(25)', 'D3b 净退款率', '(5.0%, 8.0%]', 4, '同上'],
        ['D3体验履约(25)', 'D3b 净退款率', '(8.0%, 12.0%]', 2, '同上'],
        ['D3体验履约(25)', 'D3b 净退款率', '>12.0%', 0, '同上'],
        ['D3体验履约(25)', 'D3c 店铺综合DSR', '≥4.85', 8, '(描述+服务+物流)÷3'],
        ['D3体验履约(25)', 'D3c 店铺综合DSR', '[4.75, 4.85)', 6, '同上'],
        ['D3体验履约(25)', 'D3c 店铺综合DSR', '[4.60, 4.75)', 4, '同上'],
        ['D3体验履约(25)', 'D3c 店铺综合DSR', '[4.40, 4.60)', 2, '同上'],
        ['D3体验履约(25)', 'D3c 店铺综合DSR', '<4.40', 0, '同上'],
        ['D4货品内容(15)', 'D4a 新品动销占比', '≥30%', 8, '新品动销SKU数÷总动销SKU数'],
        ['D4货品内容(15)', 'D4a 新品动销占比', '[20%, 30%)', 6, '同上'],
        ['D4货品内容(15)', 'D4a 新品动销占比', '[10%, 20%)', 4, '同上'],
        ['D4货品内容(15)', 'D4a 新品动销占比', '[5%, 10%)', 2, '同上'],
        ['D4货品内容(15)', 'D4a 新品动销占比', '<5%', 0, '同上'],
        ['D4货品内容(15)', 'D4b 内容达标率', '≥85%', 7, '有效自播+短视频合计÷60次'],
        ['D4货品内容(15)', 'D4b 内容达标率', '[70%, 85%)', 5, '同上'],
        ['D4货品内容(15)', 'D4b 内容达标率', '[50%, 70%)', 3, '同上'],
        ['D4货品内容(15)', 'D4b 内容达标率', '[30%, 50%)', 1, '同上'],
        ['D4货品内容(15)', 'D4b 内容达标率', '<30%', 0, '同上'],
    ]
    write_table(wb, '四维分档取值表', '四维9子项分档取值速查（满分100分）',
                ['维度(满分)', '子指标', '取值区间', '得分', '计算口径'], bins_05, [16, 18, 24, 8, 42])

    hard_rows = [
        ['S', '≥85', '≥800,000元', '≥19分', '≤5.0%', '≥95.0%', '核心战略头部商家'],
        ['A', '[72, 85)', '≥300,000元', '≥16分', '≤8.0%', '≥92.0%', '重点成长骨干商家'],
        ['B', '[56, 72)', '≥100,000元', '≥12分', '≤12.0%', '无下限', '腰部稳定经营商家'],
        ['C', '[40, 56)', '≥30,000元', '≥6分', '无上限', '无下限', '长尾培育商家'],
        ['D', '<40', '无下限', '无下限', '无上限', '无下限', '低效观察/红线整改商家'],
    ]
    write_table(wb, '层级门槛与硬规则表', 'TIER-02/03 各层级总分初档与绝对硬门槛',
                ['层级', '总分初档', '月均净GMV门槛', 'D3体验分门槛', '净退款率上限', '48h发货率下限', '层级定位'],
                hard_rows, [8, 12, 16, 14, 14, 14, 28])

    eq_rows = []
    for t in TIERS:
        trf, reb, camp, svc = TIER_EQUITY[t]
        eq_rows.append([t, trf, reb, camp, svc])
    write_table(wb, '层级权益配置矩阵', 'TIER-07 分层运营权益与限制规则矩阵',
                ['层级', '流量加权权益', '返点激励政策', '大促坑位准入', '运营对接与管控'],
                eq_rows, [8, 28, 24, 28, 34])

    dict_rows = [
        ['商家ID/店铺名称/品类', '是', '与附件01完全一致'],
        ['四维分与9子项分', '是', '由附件02/03/04原始字段复算并按四维分档取值表赋分'],
        ['综合总分与评分初档', '是', 'D1+D2+D3+D4（精确整数），按TIER-02映射S/A/B/C/D'],
        ['硬门槛校验与后层级', '是', '按TIER-03核验GMV/D3/退款率/48h发货率，输出卡档或降档原因'],
        ['红线积分与处置', '是', '按附件03累计扣分与一票否决事件执行TIER-04直降D/降两档及冻结'],
        ['保护期缓冲标记', '是', '按附件01入驻天数≤90或上期刚晋级执行TIER-05保留原层级+黄牌观察'],
        ['升层冲刺白名单', '是', '按TIER-06标记入围商家及精确量化缺口项'],
    ]
    write_table(wb, '留痕字段字典', '定级台账可审计留痕字段字典',
                ['字段', '必填', '血缘与校核要求'], dict_rows, [24, 8, 86])
    wb.save(os.path.join(ATT, '附件05_商家分层规则与定级口径.xlsx'))


# ============================================================
# 4. 生成交付物：商家经营层级划分与定级台账.xlsx（7个sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 全池定级总览
    s1_rows = []
    for mid in ORDER:
        r = RESULT[mid]
        s1_rows.append([
            r['mid'], r['shop'], r['cat'], r['tenure_days'], r['last_tier'],
            round(r['monthly_net'], 2), r['total_act'], r['d1'], r['d2'], r['d3'], r['d4'],
            r['total_score'], r['init_band'], r['hard_tag'], r['rl_tag'],
            r['buffer_tag'], r['final_tier'], r['equity_status'],
            '是' if r['sprint_flag'] else '否', r['sprint_gap']
        ])
    write_table(wb, '全池定级总览', f'棉朵BloomBaby严选开放平台2025年12月商家分层定级总览（{ANCHOR_DATE}·28家）',
                ['商家ID', '店铺名称', '主营品类', '入驻天数', '上期层级',
                 '月均净GMV(元)', '动销SKU', 'D1规模', 'D2增长', 'D3体验', 'D4货品内容',
                 '综合总分', '评分初档', '硬门槛校验', '合规红线判定', '保护期缓冲判定',
                 '最终层级', '权益状态', '冲刺白名单', '升层精确缺口'],
                s1_rows, [8, 18, 10, 10, 10, 15, 9, 8, 8, 8, 11, 10, 10, 22, 26, 28, 10, 22, 11, 32])

    # Sheet 2: 四维评分明细
    s2_rows = []
    for mid in ORDER:
        r = RESULT[mid]
        s2_rows.append([
            r['mid'], r['shop'], round(r['monthly_net'], 2), r['d1a'],
            r['total_act'], r['d1b'], r['d1'],
            f"{r['mom_rate']*100:.2f}%", r['d2a'], f"{r['new_cust_ratio']*100:.2f}%", r['d2b'], r['d2'],
            f"{r['ship48_rate']*100:.2f}%", r['d3a'], f"{r['refund_rate']*100:.2f}%", r['d3b'],
            f"{r['dsr_avg']:.2f}", r['d3c'], r['d3'],
            f"{r['new_sku_ratio']*100:.2f}%", r['d4a'], f"{r['content_rate']*100:.2f}%", r['d4b'], r['d4'],
            r['total_score']
        ])
    write_table(wb, '四维评分明细', '28家商家9大子指标底层复算与四维评分明细（可溯源至附件02/03/04）',
                ['商家ID', '店铺名称', '月均净GMV(元)', 'D1a分', '动销SKU', 'D1b分', 'D1小计',
                 'GMV环比', 'D2a分', '新客贡献比', 'D2b分', 'D2小计',
                 '48h发货率', 'D3a分', '净退款率', 'D3b分', '综合DSR', 'D3c分', 'D3小计',
                 '新品占比', 'D4a分', '内容达标率', 'D4b分', 'D4小计', '综合总分'],
                s2_rows, [8, 18, 14, 7, 9, 7, 8, 10, 7, 11, 7, 8, 10, 7, 10, 7, 9, 7, 8, 10, 7, 11, 7, 8, 10])

    # Sheet 3: 硬门槛红线与保护校验
    s3_rows = []
    for mid in ORDER:
        r = RESULT[mid]
        fail_str = '全部达标' if not r['init_hard_fails'] else '；'.join(r['init_hard_fails'])
        s3_rows.append([
            r['mid'], r['shop'], r['last_tier'], r['just_promoted'],
            r['tenure_days'], r['total_score'], r['init_band'],
            fail_str, r['hard_tier'], r['rl_pts'], r['rl_tag'],
            r['tier_after_rl'], r['buffer_tag'], r['final_tier'],
            r['migration_tag'], r['equity_status']
        ])
    write_table(wb, '硬门槛红线与保护校验', '逐商规则引擎判定链：初档→TIER-03硬门槛→TIER-04红线→TIER-05保护期',
                ['商家ID', '店铺名称', '上期层级', '刚晋级', '入驻天数',
                 '总分', '初档', '初档硬门槛核验未过项', '硬门槛后层级',
                 '红线分', '红线判定', '红线后层级', '保护期缓冲判定',
                 '最终层级', '定级分类', '权益状态'],
                s3_rows, [8, 18, 10, 8, 10, 7, 7, 38, 12, 8, 28, 12, 32, 10, 18, 22])

    # Sheet 4: 升层冲刺白名单
    s4_rows = []
    near_ids = {'M17', 'M12', 'M05'}
    for mid in ORDER:
        r = RESULT[mid]
        if r['sprint_flag'] or mid in near_ids:
            nxt = TIERS[TIERS.index(r['final_tier']) - 1]
            s4_rows.append([
                r['mid'], r['shop'], r['cat'], r['final_tier'], nxt,
                r['total_score'], TIER_MIN_SCORE[nxt], round(r['monthly_net'], 2),
                TIER_HARD[nxt]['gmv'], r['d3'], TIER_HARD[nxt]['d3'],
                '入围' if r['sprint_flag'] else '未入围(近线对照)',
                r['sprint_gap'] if r['sprint_flag'] else r['sprint_note']
            ])
    write_table(wb, '升层冲刺白名单', 'TIER-06 升层冲刺白名单及近线不入围对照（总分差≤2.0分或GMV缺口≤5.0%）',
                ['商家ID', '店铺名称', '主营品类', '当前层级', '冲刺目标',
                 '当前总分', '目标总分', '月均净GMV(元)', '目标GMV门槛',
                 '当前D3分', '目标D3门槛', '名单状态', '准确缺口/未入围原因'],
                s4_rows, [8, 18, 10, 10, 10, 10, 10, 14, 14, 10, 11, 14, 42])

    # Sheet 5: 关键判例专项复核
    case_specs = [
        ('M05', '高分低规模卡档(S→A)', 'TIER-03'),
        ('M06', '高分低规模卡档(S→A)+GMV≤5%冲刺', 'TIER-03/06'),
        ('M12', '高分低规模卡档(A→B)', 'TIER-03'),
        ('M13', '百万GMV高规模低体验降档(A→B)', 'TIER-03'),
        ('M20', '百万GMV高规模低体验降档(B→C)', 'TIER-03'),
        ('M25', '严重红线一票直降D(S→D·质检不合格)', 'TIER-04'),
        ('M26', '严重红线一票直降D(B→D·严重虚假发货)', 'TIER-04'),
        ('M21', '中度红线强制降两档(A→C·累计8分)', 'TIER-04'),
        ('M09', '轻微扣分未达红线阈值边界(3分<6)', 'TIER-04'),
        ('M08', '上期刚晋级保护期缓冲(保留A+黄牌观察)', 'TIER-05'),
        ('M15', '入驻≤90天新商保护期缓冲(保留B+黄牌)', 'TIER-05'),
        ('M23', '非刚晋级老商真实降档对照(B→C)', 'TIER-05'),
        ('M14', '总分距A差2.0分冲刺入围', 'TIER-06'),
        ('M16', '总分差1.0分+GMV差3.0%双缺口冲刺入围', 'TIER-06'),
        ('M17', '总分差1.0分但GMV差36.7%未入围对照', 'TIER-06'),
        ('M22', '总分距B差1.0分冲刺入围', 'TIER-06'),
    ]
    s5_rows = []
    for mid, ctype, rule_id in case_specs:
        r = RESULT[mid]
        evidence = (
            f"总分={r['total_score']}({r['init_band']}档), 月均净GMV=¥{r['monthly_net']:,.0f}, "
            f"D3={r['d3']}(48h={r['ship48_rate']*100:.1f}%, 退款={r['refund_rate']*100:.2f}%, DSR={r['dsr_avg']:.2f}), "
            f"红线分={r['rl_pts']}, 上期={r['last_tier']}(刚晋级={r['just_promoted']}), 入驻={r['tenure_days']}天"
        )
        conclusion = f"最终定级={r['final_tier']}｜{r['hard_tag']}｜{r['rl_tag']}｜{r['buffer_tag']}｜权益={r['equity_status']}"
        if r['sprint_flag']:
            conclusion += f"｜冲刺缺口={r['sprint_gap']}"
        s5_rows.append([mid, r['shop'], rule_id, ctype, evidence, conclusion])
    write_table(wb, '关键判例专项复核', '核心判例与边界对照专项审计（16家关键判例）',
                ['商家ID', '店铺名称', '适用规则', '判例类型', '核心定量证据', '最终判定与处置'],
                s5_rows, [8, 18, 12, 30, 62, 64])

    # Sheet 6: 层级分布与权益汇总
    tot_pool_monthly = sum(r['monthly_net'] for r in RESULT.values())
    s6_rows = []
    for t in TIERS:
        grp = [r for r in RESULT.values() if r['final_tier'] == t]
        cnt = len(grp)
        gmv_sum = sum(r['monthly_net'] for r in grp)
        avg_sc = sum(r['total_score'] for r in grp) / cnt if cnt else 0
        avg_d3 = sum(r['d3'] for r in grp) / cnt if cnt else 0
        yellow_cnt = sum(1 for r in grp if '黄牌观察' in r['equity_status'])
        rl_cnt = sum(1 for r in grp if r['redline_downgraded'])
        sp_cnt = sum(1 for r in grp if r['sprint_flag'])
        trf, reb, camp, svc = TIER_EQUITY[t]
        s6_rows.append([
            t, cnt, f"{cnt/len(MERCHANTS)*100:.1f}%", round(gmv_sum, 2),
            f"{gmv_sum/tot_pool_monthly*100:.1f}%", round(avg_sc, 1), round(avg_d3, 1),
            yellow_cnt, rl_cnt, sp_cnt, f"{trf} / {reb} / {camp} / {svc}"
        ])
    s6_rows.append([
        '全池合计', len(MERCHANTS), '100.0%', round(tot_pool_monthly, 2), '100.0%',
        round(sum(r['total_score'] for r in RESULT.values()) / len(MERCHANTS), 1),
        round(sum(r['d3'] for r in RESULT.values()) / len(MERCHANTS), 1),
        sum(1 for r in RESULT.values() if '黄牌观察' in r['equity_status']),
        sum(1 for r in RESULT.values() if r['redline_downgraded']),
        sum(1 for r in RESULT.values() if r['sprint_flag']),
        '2025年12月全池28家分层治理落地'
    ])
    write_table(wb, '层级分布与权益汇总', 'S/A/B/C/D五层分布、体量贡献与TIER-07权益配置汇总',
                ['层级', '商家数', '数量占比', '月均净GMV合计(元)', 'GMV占比',
                 '平均总分', '平均D3分', '黄牌观察数', '红线冻结数', '冲刺白名单数', 'TIER-07核心权益配置'],
                s6_rows, [10, 9, 10, 18, 10, 10, 10, 12, 12, 14, 72])

    # Sheet 7: 口径与数据血缘说明
    s7_rows = [
        ['时间锚点与数据窗', f'基准日{ANCHOR_DATE}，近90天({WINDOW_STR}，等分P1/P2/P3三周期)，货币CNY', 'TIER-01 / 附件02'],
        ['四维权重与初档', 'D1规模35+D2增长25+D3体验履约25+D4货品内容15=100；初档S≥85/A≥72/B≥56/C≥40/D<40', 'TIER-01/02 / 附件05'],
        ['月均净GMV与环比', '月均净GMV=90天总净GMV÷3（全池统一）；GMV环比=(P3净GMV-P2净GMV)÷P2净GMV', '附件02'],
        ['履约与净退款率', '48h发货率=90天48h揽收单数之和÷总应发货单数之和；净退款率=总退款÷总毛GMV；DSR=三项均值', '附件03'],
        ['货品与内容口径', f'新品动销占比=新品动销SKU÷总动销SKU；内容达标率=有效内容合计÷{CONTENT_BASELINE}；货品净GMV与附件02严格相等', '附件04'],
        ['决策执行顺序', '评分初档(TIER-02)→绝对硬门槛(TIER-03)→合规红线(TIER-04)→保护期缓冲(TIER-05)→冲刺白名单(TIER-06)', '附件05'],
        ['s3跨流程边界', '仅执行2025-12-01单期商家分层定级；不越界做季度5×5迁移矩阵、预算净增减测算或下期任务包生成', 'TIER-08'],
    ]
    write_table(wb, '口径与数据血缘说明', '指标口径、判定顺序与跨附件血缘说明',
                ['口径项', '公式/规则与血缘说明', '依据来源'], s7_rows, [20, 96, 20])

    wb.save(os.path.join(DEL, '商家经营层级划分与定级台账.xlsx'))


def build_stats():
    tier_dist = {t: [mid for mid in ORDER if RESULT[mid]['final_tier'] == t] for t in TIERS}
    tot_monthly_gmv = round(sum(r['monthly_net'] for r in RESULT.values()), 2)
    tot_90d_net_gmv = sum(r['total_net'] for r in RESULT.values())
    tot_90d_gross_gmv = sum(r['total_gross'] for r in RESULT.values())
    tot_90d_refund = sum(r['total_refund'] for r in RESULT.values())
    stats = dict(
        tid=TID,
        brand='棉朵BloomBaby',
        platform='棉朵BloomBaby严选开放平台',
        anchor_date=ANCHOR_DATE,
        window=WINDOW_STR,
        merchant_count=len(MERCHANTS),
        weights=dict(d1=35, d2=25, d3=25, d4=15, total=100),
        pool_totals=dict(
            total_90d_gross_gmv=tot_90d_gross_gmv,
            total_90d_refund=tot_90d_refund,
            total_90d_net_gmv=tot_90d_net_gmv,
            monthly_net_gmv_sum=tot_monthly_gmv,
            pool_avg_score=round(sum(r['total_score'] for r in RESULT.values()) / len(MERCHANTS), 2),
        ),
        tier_counts={t: len(tier_dist[t]) for t in TIERS},
        tier_merchants=tier_dist,
        tier_gmv_share={
            t: round(sum(RESULT[m]['monthly_net'] for m in tier_dist[t]) / tot_monthly_gmv * 100, 1)
            for t in TIERS
        },
        tier_monthly_gmv={
            t: round(sum(RESULT[m]['monthly_net'] for m in tier_dist[t]), 2)
            for t in TIERS
        },
        special_cases=dict(
            high_score_low_gmv_capped=[m for m in ORDER if '高分低规模卡档' in RESULT[m]['hard_tag']],
            high_gmv_low_exp_downgraded=[m for m in ORDER if '体验履约不达标降档' in RESULT[m]['hard_tag']],
            redline_veto_D=[m for m in ORDER if RESULT[m]['has_veto']],
            redline_drop2=[m for m in ORDER if RESULT[m]['redline_downgraded'] and not RESULT[m]['has_veto']],
            redline_minor_warn=[m for m in ORDER if RESULT[m]['rl_pts'] > 0 and not RESULT[m]['redline_downgraded']],
            buffer_yellow=[m for m in ORDER if '保护期缓冲' in RESULT[m]['buffer_tag']],
            real_downgrade_non_rl=[m for m in ORDER if RESULT[m]['migration_tag'] in ('真实降档', '高规模低体验降档', '硬门槛卡档降档')],
            sprint_whitelist=[m for m in ORDER if RESULT[m]['sprint_flag']],
            sprint_near_excluded=['M05', 'M12', 'M17'],
        ),
        merchants={mid: RESULT[mid] for mid in ORDER},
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
    print('tier_counts:', json.dumps(stats['tier_counts'], ensure_ascii=False))
    print('tier_merchants:', json.dumps(stats['tier_merchants'], ensure_ascii=False))
    print('special_cases:', json.dumps(stats['special_cases'], ensure_ascii=False))
    for mid in ORDER:
        r = RESULT[mid]
        print(f"{mid} {r['shop']} ({r['cat']}): D=({r['d1']},{r['d2']},{r['d3']},{r['d4']})={r['total_score']} "
              f"init={r['init_band']} hard={r['hard_tier']} rl={r['tier_after_rl']}({r['rl_pts']}) "
              f"final={r['final_tier']} last={r['last_tier']} | {r['hard_tag']} | {r['buffer_tag']} | "
              f"sprint={r['sprint_flag']}({r['sprint_gap']})")


if __name__ == '__main__':
    main()
