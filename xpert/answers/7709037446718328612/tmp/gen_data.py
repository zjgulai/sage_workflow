#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446718328612 评估商家层级迁移（P2 meta_hit=false）
# 场景：棉朵BloomBaby严选开放平台 2025 Q3→Q4 商家层级季度迁移评估（时间锚点 2025-12-01）。
# 覆盖 30 家横跨 S/A/B/C/D 五层的严选合作商家，依据 MIG-01~08 完成：
#   1) Q4四维综合分与硬门槛→经营评估层级→合规红线强制降级(理论目标层级)→新晋保护期缓冲(实际执行层级)
#   2) 5×5 实际执行迁移矩阵 & 5×5 理论目标迁移矩阵
#   3) 三类迁移路径归因（经营驱动 / 合规红线强制降级 / 新晋保护期缓冲豁免）
#   4) 平台权益资源池单季预算净变动测算（区分真实净释放与保护期占用成本）
#   5) 核心大类（奶粉/纸尿裤/安全座椅）高危跌落与流失预警清单及挽回目标GMV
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

TID = '7709037446718328612'
ANCHOR_DATE = '2025-12-01'
Q3_MONTHS = ['2025-07', '2025-08', '2025-09']
Q4_MONTHS = ['2025-10', '2025-11']
ALL_MONTHS = Q3_MONTHS + Q4_MONTHS
TIERS = ['S', 'A', 'B', 'C', 'D']
TIER_RANK = {'S': 4, 'A': 3, 'B': 2, 'C': 1, 'D': 0}
CORE_CATS = {'奶粉', '纸尿裤', '安全座椅'}

# MIG-02 五层核心门槛（综合经营分 / Q4月均净GMV / 履约体验分）
TIER_GATES = {
    'S': dict(score=85, gmv=1200000, exp=88.0),
    'A': dict(score=72, gmv=550000, exp=82.0),
    'B': dict(score=56, gmv=220000, exp=75.0),
    'C': dict(score=38, gmv=60000, exp=65.0),
    'D': dict(score=0, gmv=0, exp=0.0),
}

# MIG-07 各层级单季权益配额标准（流量激励券元 + 佣金返点率 + 专属客服/活动资源折算元）
TIER_QUOTA = {
    'S': dict(coupon=120000, rebate=0.030, service=45000),
    'A': dict(coupon=50000, rebate=0.020, service=20000),
    'B': dict(coupon=18000, rebate=0.010, service=6000),
    'C': dict(coupon=4000, rebate=0.005, service=1000),
    'D': dict(coupon=0, rebate=0.000, service=0),
}

# ============================================================
# 主数据：30 家棉朵BloomBaby严选合作商家原始业务输入
# ============================================================
# 字段说明：
#   id, name, cat, mode, join_date, q3_tier, q3_promo_sa (Q3是否刚晋升S/A),
#   q3_avg_net, q3_score, q3_exp, owner_team,
#   q4_avg_net, aov, buyers_per_order_ratio(用于确定买家数<=订单数),
#   sku_total, sku_active, rep_buyers,
#   ship_total, ship_ontime, recv_total, quality_ret, ticket_total, ticket_24h,
#   violations: [(code, date, vtype, redline, pts, desc)]
MERCHANTS = [
    # ==================== Q3 = S 层 (5家) ====================
    dict(id='M-01', name='诺米星奶粉官方旗舰店', cat='奶粉', mode='品牌授权旗舰店',
         join_date='2023-04-10', q3_tier='S', q3_promo_sa=False,
         q3_avg_net=1520000, q3_score=91, q3_exp=92.8, owner='战略大商一组',
         q4_avg_net=1680000, aov=320, buyer_cnt=5000, sku_total=60, sku_active=54, rep_buyers=1950,
         ship_total=10000, ship_ontime=9650, recv_total=10000, quality_ret=80, ticket_total=500, ticket_24h=475,
         violations=[]),
    dict(id='M-02', name='贝适护纸尿裤自营旗舰店', cat='纸尿裤', mode='品牌授权旗舰店',
         join_date='2023-06-18', q3_tier='S', q3_promo_sa=False,
         q3_avg_net=1380000, q3_score=88, q3_exp=90.5, owner='战略大商一组',
         q4_avg_net=1410000, aov=200, buyer_cnt=8000, sku_total=50, sku_active=43, rep_buyers=2880,
         ship_total=12000, ship_ontime=11280, recv_total=12000, quality_ret=120, ticket_total=600, ticket_24h=552,
         violations=[('AUD-202511-01', '2025-11-14', '客服响应轻微超时(非红线)', '无', 2, '双11高峰期个别工单超时2小时回复，扣2分')]),
    dict(id='M-03', name='稚安美奶粉严选专卖店', cat='奶粉', mode='严选专卖店',
         join_date='2024-02-15', q3_tier='S', q3_promo_sa=True,
         q3_avg_net=1260000, q3_score=86, q3_exp=89.2, owner='战略大商二组',
         q4_avg_net=960000, aov=300, buyer_cnt=4000, sku_total=50, sku_active=39, rep_buyers=1240,
         ship_total=6000, ship_ontime=5340, recv_total=6000, quality_ret=120, ticket_total=400, ticket_24h=344,
         violations=[]),
    dict(id='M-04', name='优护盾纸尿裤品牌店', cat='纸尿裤', mode='品牌授权旗舰店',
         join_date='2023-09-05', q3_tier='S', q3_promo_sa=False,
         q3_avg_net=1320000, q3_score=87, q3_exp=89.0, owner='战略大商一组',
         q4_avg_net=480000, aov=200, buyer_cnt=4000, sku_total=50, sku_active=32, rep_buyers=1040,
         ship_total=5000, ship_ontime=4050, recv_total=5000, quality_ret=150, ticket_total=400, ticket_24h=320,
         violations=[]),
    dict(id='M-05', name='乐哺星辅食官方旗舰店', cat='辅食', mode='品牌授权旗舰店',
         join_date='2023-07-20', q3_tier='S', q3_promo_sa=False,
         q3_avg_net=1240000, q3_score=86, q3_exp=90.1, owner='战略大商二组',
         q4_avg_net=1290000, aov=150, buyer_cnt=10000, sku_total=40, sku_active=35, rep_buyers=3500,
         ship_total=15000, ship_ontime=13800, recv_total=15000, quality_ret=180, ticket_total=500, ticket_24h=440,
         violations=[('AUD-202511-02', '2025-11-19', '母婴食品第三方抽检不合格(铁锌含量不符)', 'R1', 24, '触发R1严重食安质量红线，扣24分并一票直降D层清退观察')]),

    # ==================== Q3 = A 层 (7家) ====================
    dict(id='M-06', name='安贝诺安全座椅官方旗舰店', cat='安全座椅', mode='品牌授权旗舰店',
         join_date='2023-05-12', q3_tier='A', q3_promo_sa=False,
         q3_avg_net=980000, q3_score=82, q3_exp=87.6, owner='核心品类组',
         q4_avg_net=1350000, aov=1500, buyer_cnt=1500, sku_total=25, sku_active=22, rep_buyers=555,
         ship_total=2000, ship_ontime=1920, recv_total=2000, quality_ret=20, ticket_total=200, ticket_24h=186,
         violations=[]),
    dict(id='M-07', name='柔羽舒纸尿裤旗舰店', cat='纸尿裤', mode='品牌授权旗舰店',
         join_date='2023-11-01', q3_tier='A', q3_promo_sa=False,
         q3_avg_net=780000, q3_score=78, q3_exp=84.4, owner='核心品类组',
         q4_avg_net=860000, aov=200, buyer_cnt=5000, sku_total=50, sku_active=38, rep_buyers=1450,
         ship_total=8000, ship_ontime=7120, recv_total=8000, quality_ret=160, ticket_total=400, ticket_24h=332,
         violations=[('AUD-202510-03', '2025-10-24', '商品详情页参数标注瑕疵(非红线)', '无', 2, '详情页尺码表未及时更新，限期整改扣2分')]),
    dict(id='M-08', name='萌芽谷喂养用品专卖店', cat='喂养用品', mode='严选专卖店',
         join_date='2024-01-18', q3_tier='A', q3_promo_sa=False,
         q3_avg_net=640000, q3_score=75, q3_exp=83.6, owner='重点成长组',
         q4_avg_net=690000, aov=180, buyer_cnt=5000, sku_total=40, sku_active=30, rep_buyers=1350,
         ship_total=6000, ship_ontime=5340, recv_total=6000, quality_ret=120, ticket_total=300, ticket_24h=246,
         violations=[]),
    dict(id='M-09', name='护途仕安全座椅严选店', cat='安全座椅', mode='严选专卖店',
         join_date='2025-07-05', q3_tier='A', q3_promo_sa=False,
         q3_avg_net=610000, q3_score=74, q3_exp=83.2, owner='新商孵化组',
         q4_avg_net=430000, aov=1400, buyer_cnt=500, sku_total=25, sku_active=18, rep_buyers=110,
         ship_total=1000, ship_ontime=840, recv_total=1000, quality_ret=25, ticket_total=100, ticket_24h=81,
         violations=[]),
    dict(id='M-10', name='斯诺途婴儿推车专卖店', cat='婴儿推车', mode='严选专卖店',
         join_date='2023-08-22', q3_tier='A', q3_promo_sa=False,
         q3_avg_net=600000, q3_score=74, q3_exp=83.0, owner='重点成长组',
         q4_avg_net=460000, aov=1150, buyer_cnt=600, sku_total=30, sku_active=21, rep_buyers=150,
         ship_total=1000, ship_ontime=800, recv_total=1000, quality_ret=30, ticket_total=100, ticket_24h=79,
         violations=[('AUD-202511-04', '2025-11-09', '促销赠品漏发客诉较多(非红线)', '无', 2, '双11赠品漏发引发集中咨询，扣2分')]),
    dict(id='M-11', name='棉云朵纸尿裤专卖店', cat='纸尿裤', mode='严选专卖店',
         join_date='2023-10-14', q3_tier='A', q3_promo_sa=False,
         q3_avg_net=720000, q3_score=77, q3_exp=84.0, owner='核心品类组',
         q4_avg_net=195000, aov=195, buyer_cnt=1500, sku_total=40, sku_active=22, rep_buyers=270,
         ship_total=2000, ship_ontime=1500, recv_total=2000, quality_ret=80, ticket_total=200, ticket_24h=144,
         violations=[]),
    dict(id='M-12', name='舒乐贝洗护品牌专卖店', cat='洗护用品', mode='严选专卖店',
         join_date='2024-03-15', q3_tier='A', q3_promo_sa=True,
         q3_avg_net=580000, q3_score=74, q3_exp=83.5, owner='重点成长组',
         q4_avg_net=440000, aov=160, buyer_cnt=4000, sku_total=50, sku_active=38, rep_buyers=1120,
         ship_total=5000, ship_ontime=4450, recv_total=5000, quality_ret=100, ticket_total=300, ticket_24h=252,
         violations=[('AUD-202511-05', '2025-11-16', '双11批量虚假发货且物流轨迹空转', 'R2', 12, '触发R2严重履约红线，扣12分，在经营评估层级降2档并穿透新晋保护期')]),

    # ==================== Q3 = B 层 (9家) ====================
    dict(id='M-13', name='贝恩乐奶粉严选店', cat='奶粉', mode='区域联营店',
         join_date='2024-03-10', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=480000, q3_score=69, q3_exp=80.2, owner='重点成长组',
         q4_avg_net=710000, aov=310, buyer_cnt=3000, sku_total=40, sku_active=33, rep_buyers=900,
         ship_total=4000, ship_ontime=3600, recv_total=4000, quality_ret=60, ticket_total=200, ticket_24h=174,
         violations=[]),
    dict(id='M-14', name='轻舒宝纸尿裤专卖店', cat='纸尿裤', mode='严选专卖店',
         join_date='2024-05-08', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=390000, q3_score=66, q3_exp=79.5, owner='重点成长组',
         q4_avg_net=610000, aov=190, buyer_cnt=4000, sku_total=40, sku_active=32, rep_buyers=1120,
         ship_total=6000, ship_ontime=5340, recv_total=6000, quality_ret=120, ticket_total=300, ticket_24h=255,
         violations=[]),
    dict(id='M-15', name='奇积木益智玩具官方店', cat='益智玩具', mode='品牌授权旗舰店',
         join_date='2024-04-20', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=280000, q3_score=65, q3_exp=81.0, owner='潜力孵化组',
         q4_avg_net=460000, aov=200, buyer_cnt=3000, sku_total=50, sku_active=44, rep_buyers=1080,
         ship_total=4000, ship_ontime=3800, recv_total=4000, quality_ret=40, ticket_total=200, ticket_24h=186,
         violations=[]),
    dict(id='M-16', name='沃护佳婴儿推车旗舰店', cat='婴儿推车', mode='品牌授权旗舰店',
         join_date='2023-12-01', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=450000, q3_score=68, q3_exp=78.0, owner='重点成长组',
         q4_avg_net=620000, aov=1240, buyer_cnt=800, sku_total=20, sku_active=15, rep_buyers=208,
         ship_total=1000, ship_ontime=800, recv_total=1000, quality_ret=25, ticket_total=100, ticket_24h=80,
         violations=[]),
    dict(id='M-17', name='暖阳果辅食专卖店', cat='辅食', mode='严选专卖店',
         join_date='2024-06-15', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=330000, q3_score=63, q3_exp=77.8, owner='潜力孵化组',
         q4_avg_net=355000, aov=142, buyer_cnt=3500, sku_total=40, sku_active=29, rep_buyers=875,
         ship_total=5000, ship_ontime=4300, recv_total=5000, quality_ret=125, ticket_total=250, ticket_24h=200,
         violations=[]),
    dict(id='M-18', name='丝倍柔洗护专卖店', cat='洗护用品', mode='严选专卖店',
         join_date='2024-08-01', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=310000, q3_score=61, q3_exp=76.5, owner='潜力孵化组',
         q4_avg_net=305000, aov=152, buyer_cnt=3000, sku_total=40, sku_active=28, rep_buyers=660,
         ship_total=4000, ship_ontime=3360, recv_total=4000, quality_ret=100, ticket_total=200, ticket_24h=158,
         violations=[('AUD-202510-06', '2025-10-29', '主图牛皮癣违规整改(非红线)', '无', 2, '活动贴纸遮挡主图，扣2分并下架调整')]),
    dict(id='M-19', name='亲觅喂养用品工厂店', cat='喂养用品', mode='严选工厂店',
         join_date='2024-07-12', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=340000, q3_score=62, q3_exp=77.2, owner='潜力孵化组',
         q4_avg_net=360000, aov=180, buyer_cnt=3000, sku_total=40, sku_active=30, rep_buyers=780,
         ship_total=4000, ship_ontime=3440, recv_total=4000, quality_ret=100, ticket_total=200, ticket_24h=158,
         violations=[('AUD-202511-07', '2025-11-11', '大促价格先涨后降暨违规好评返现', 'R3', 6, '触发R3一般合规红线，扣6分并在经营评估层级基础上强制降1档')]),
    dict(id='M-20', name='舒安途安全座椅工厂店', cat='安全座椅', mode='严选工厂店',
         join_date='2024-02-28', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=290000, q3_score=58, q3_exp=75.6, owner='潜力孵化组',
         q4_avg_net=185000, aov=925, buyer_cnt=300, sku_total=20, sku_active=12, rep_buyers=48,
         ship_total=400, ship_ontime=300, recv_total=400, quality_ret=16, ticket_total=100, ticket_24h=72,
         violations=[]),
    dict(id='M-21', name='净贝儿洗护工厂店', cat='洗护用品', mode='严选工厂店',
         join_date='2024-09-10', q3_tier='B', q3_promo_sa=False,
         q3_avg_net=300000, q3_score=60, q3_exp=79.0, owner='潜力孵化组',
         q4_avg_net=320000, aov=160, buyer_cnt=3000, sku_total=40, sku_active=30, rep_buyers=780,
         ship_total=4000, ship_ontime=3520, recv_total=4000, quality_ret=80, ticket_total=200, ticket_24h=168,
         violations=[('AUD-202511-08', '2025-11-22', '婴儿洗护沐浴液抽检菌落总数超标', 'R1', 24, '触发R1严重安全质量红线，扣24分并一票直降D层清退观察')]),

    # ==================== Q3 = C 层 (6家) ====================
    dict(id='M-22', name='臻奶优奶粉严选工厂店', cat='奶粉', mode='严选工厂店',
         join_date='2024-11-05', q3_tier='C', q3_promo_sa=False,
         q3_avg_net=180000, q3_score=51, q3_exp=73.5, owner='新商孵化组',
         q4_avg_net=620000, aov=310, buyer_cnt=3000, sku_total=35, sku_active=27, rep_buyers=840,
         ship_total=4000, ship_ontime=3400, recv_total=4000, quality_ret=60, ticket_total=200, ticket_24h=166,
         violations=[]),
    dict(id='M-23', name='小棉袄纸尿裤工厂店', cat='纸尿裤', mode='严选工厂店',
         join_date='2025-01-12', q3_tier='C', q3_promo_sa=False,
         q3_avg_net=165000, q3_score=49, q3_exp=72.0, owner='新商孵化组',
         q4_avg_net=285000, aov=190, buyer_cnt=2000, sku_total=30, sku_active=23, rep_buyers=460,
         ship_total=3000, ship_ontime=2580, recv_total=3000, quality_ret=75, ticket_total=200, ticket_24h=160,
         violations=[]),
    dict(id='M-24', name='趣搭乐益智玩具专卖店', cat='益智玩具', mode='严选专卖店',
         join_date='2025-02-18', q3_tier='C', q3_promo_sa=False,
         q3_avg_net=140000, q3_score=47, q3_exp=71.2, owner='新商孵化组',
         q4_avg_net=245000, aov=175, buyer_cnt=2000, sku_total=40, sku_active=30, rep_buyers=360,
         ship_total=2800, ship_ontime=2324, recv_total=2800, quality_ret=70, ticket_total=200, ticket_24h=156,
         violations=[]),
    dict(id='M-25', name='甜甜麦辅食工厂店', cat='辅食', mode='严选工厂店',
         join_date='2024-10-15', q3_tier='C', q3_promo_sa=False,
         q3_avg_net=120000, q3_score=45, q3_exp=69.5, owner='基础培育组',
         q4_avg_net=128000, aov=128, buyer_cnt=1500, sku_total=30, sku_active=19, rep_buyers=255,
         ship_total=2000, ship_ontime=1540, recv_total=2000, quality_ret=70, ticket_total=200, ticket_24h=142,
         violations=[]),
    dict(id='M-26', name='童趣行婴儿推车专卖店', cat='婴儿推车', mode='区域联营店',
         join_date='2025-08-12', q3_tier='C', q3_promo_sa=False,
         q3_avg_net=110000, q3_score=42, q3_exp=68.0, owner='新商孵化组',
         q4_avg_net=52000, aov=1040, buyer_cnt=90, sku_total=20, sku_active=9, rep_buyers=10,
         ship_total=100, ship_ontime=70, recv_total=100, quality_ret=5, ticket_total=50, ticket_24h=32,
         violations=[]),
    dict(id='M-27', name='润柔肌洗护专卖店', cat='洗护用品', mode='严选专卖店',
         join_date='2024-09-22', q3_tier='C', q3_promo_sa=False,
         q3_avg_net=95000, q3_score=40, q3_exp=66.5, owner='基础培育组',
         q4_avg_net=55000, aov=110, buyer_cnt=800, sku_total=25, sku_active=12, rep_buyers=96,
         ship_total=1000, ship_ontime=680, recv_total=1000, quality_ret=50, ticket_total=100, ticket_24h=63,
         violations=[]),

    # ==================== Q3 = D 层 (3家) ====================
    dict(id='M-28', name='好安睡喂养用品店', cat='喂养用品', mode='区域联营店',
         join_date='2024-08-15', q3_tier='D', q3_promo_sa=False,
         q3_avg_net=48000, q3_score=34, q3_exp=63.0, owner='整改观察组',
         q4_avg_net=265000, aov=165, buyer_cnt=2400, sku_total=30, sku_active=22, rep_buyers=480,
         ship_total=3200, ship_ontime=2752, recv_total=3200, quality_ret=80, ticket_total=200, ticket_24h=156,
         violations=[]),
    dict(id='M-29', name='智拼堡益智玩具店', cat='益智玩具', mode='区域联营店',
         join_date='2024-11-20', q3_tier='D', q3_promo_sa=False,
         q3_avg_net=45000, q3_score=32, q3_exp=61.5, owner='整改观察组',
         q4_avg_net=98000, aov=140, buyer_cnt=1000, sku_total=25, sku_active=15, rep_buyers=160,
         ship_total=1400, ship_ontime=1078, recv_total=1400, quality_ret=49, ticket_total=100, ticket_24h=70,
         violations=[]),
    dict(id='M-30', name='廉居宝婴儿推车店', cat='婴儿推车', mode='区域联营店',
         join_date='2024-07-01', q3_tier='D', q3_promo_sa=False,
         q3_avg_net=40000, q3_score=29, q3_exp=60.0, owner='整改观察组',
         q4_avg_net=34000, aov=850, buyer_cnt=60, sku_total=20, sku_active=8, rep_buyers=5,
         ship_total=80, ship_ontime=52, recv_total=80, quality_ret=4, ticket_total=40, ticket_24h=25,
         violations=[('AUD-202510-09', '2025-10-18', '售后退货逾期未处理(非红线)', '无', 4, '整改期内售后逾期2单，扣4分')]),
]

assert len(MERCHANTS) == 30


# ============================================================
# 确定性分月交易流水生成器（确保 Q3 3个月均=q3_avg_net，Q4 2个月均=q4_avg_net）
# ============================================================
def build_monthly_series(m, idx):
    """生成5个月（2025-07~2025-11）原始支付GMV/退款/净GMV/订单/买家明细，
    确保 Q3 3个月均值严格等于 q3_avg_net，Q4 2个月均值严格等于 q4_avg_net。
    """
    # Q3 三月权重微调（保证合计 = 3 * q3_avg_net）
    d1 = ((idx % 5) - 2) * 1000
    d2 = (((idx * 3) % 5) - 2) * 1000
    q3_nets = [m['q3_avg_net'] + d1, m['q3_avg_net'] + d2, m['q3_avg_net'] - d1 - d2]
    # Q4 两月（11月含双11大促略高于10月，且两月合计 = 2 * q4_avg_net）
    shift_q4 = int(round(m['q4_avg_net'] * 0.12 / 1000.0)) * 1000
    if shift_q4 == 0 and m['q4_avg_net'] >= 2000:
        shift_q4 = 1000
    q4_nets = [m['q4_avg_net'] - shift_q4, m['q4_avg_net'] + shift_q4]

    # 退款率按履约退货水平设置（3% ~ 8% 整数百分比），保证 支付GMV - 退款 = 净GMV 严格成立
    ref_pct = 0.04 if m['q3_tier'] in ('S', 'A') else (0.05 if m['q3_tier'] == 'B' else 0.06)
    rows = []
    q4_orders_sum = 0
    for mi, mon in enumerate(ALL_MONTHS):
        qtr = 'Q3' if mi < 3 else 'Q4'
        net = q3_nets[mi] if mi < 3 else q4_nets[mi - 3]
        refund = int(round(net * ref_pct / 100.0)) * 100
        gross = net + refund
        orders = max(10, int(round(net / m['aov'])))
        buyers = max(8, int(round(orders * 0.85)))
        if qtr == 'Q4':
            q4_orders_sum += orders
        rows.append(dict(
            id=m['id'], name=m['name'], cat=m['cat'], month=mon, quarter=qtr,
            gross=gross, refund=refund, net=net, orders=orders, buyers=buyers,
        ))
    # 校验 Q4 累计买家数 >= 单月买家且合理
    assert sum(r['net'] for r in rows[:3]) == 3 * m['q3_avg_net']
    assert sum(r['net'] for r in rows[3:]) == 2 * m['q4_avg_net']
    return rows


MONTHLY_DATA = []
MERCHANT_MONTHLY = {}
for idx, m in enumerate(MERCHANTS):
    ser = build_monthly_series(m, idx)
    MONTHLY_DATA.extend(ser)
    MERCHANT_MONTHLY[m['id']] = ser


# ============================================================
# MIG-01 ~ MIG-08 核心计算引擎（严格从附件原始明细复算）
# ============================================================
def days_onboard(join_date):
    from datetime import date
    y, mo, d = [int(x) for x in join_date.split('-')]
    y2, mo2, d2 = [int(x) for x in ANCHOR_DATE.split('-')]
    return (date(y2, mo2, d2) - date(y, mo, d)).days


def full_quarters_onboard(join_date):
    # 截至 2025-12-01 已完整经历的整自然季度数（2025-Q3为最近一个完整季度）
    days = days_onboard(join_date)
    # 入驻晚于 2025-06-01 (<180天) 即未满2个完整季度
    return 1 if days < 180 else max(2, days // 90)


def score_d1a_gmv(q4_avg_net):
    if q4_avg_net >= 1200000:
        return 25, 'Q4月均净GMV≥120万元'
    if q4_avg_net >= 550000:
        return 20, 'Q4月均净GMV∈[55万,120万)'
    if q4_avg_net >= 220000:
        return 14, 'Q4月均净GMV∈[22万,55万)'
    if q4_avg_net >= 60000:
        return 8, 'Q4月均净GMV∈[6万,22万)'
    return 3, 'Q4月均净GMV<6万元'


def score_d1b_growth(growth):
    pct = growth * 100
    if pct >= 25.0:
        return 10, f'环比增速{pct:+.1f}%≥+25%'
    if pct >= 10.0:
        return 7, f'环比增速{pct:+.1f}%∈[+10%,+25%)'
    if pct >= -10.0:
        return 4, f'环比增速{pct:+.1f}%∈[-10%,+10%)'
    if pct >= -25.0:
        return 2, f'环比增速{pct:+.1f}%∈[-25%,-10%)'
    return 0, f'环比增速{pct:+.1f}%<-25%'


def score_d2a_repurchase(rep_rate):
    pct = rep_rate * 100
    if pct >= 35.0:
        return 15, f'90天复购率{pct:.1f}%≥35%'
    if pct >= 25.0:
        return 11, f'90天复购率{pct:.1f}%∈[25%,35%)'
    if pct >= 15.0:
        return 7, f'90天复购率{pct:.1f}%∈[15%,25%)'
    return 3, f'90天复购率{pct:.1f}%<15%'


def score_d2b_active_sku(active_rate):
    pct = active_rate * 100
    if pct >= 85.0:
        return 10, f'动销SKU率{pct:.1f}%≥85%'
    if pct >= 70.0:
        return 7, f'动销SKU率{pct:.1f}%∈[70%,85%)'
    if pct >= 50.0:
        return 4, f'动销SKU率{pct:.1f}%∈[50%,70%)'
    return 1, f'动销SKU率{pct:.1f}%<50%'


def score_d3_exp(exp_score):
    if exp_score >= 88.0:
        return 25, f'履约体验分{exp_score:.1f}≥88.0'
    if exp_score >= 82.0:
        return 20, f'履约体验分{exp_score:.1f}∈[82.0,88.0)'
    if exp_score >= 75.0:
        return 14, f'履约体验分{exp_score:.1f}∈[75.0,82.0)'
    if exp_score >= 65.0:
        return 8, f'履约体验分{exp_score:.1f}∈[65.0,75.0)'
    return 3, f'履约体验分{exp_score:.1f}<65.0'


def tier_by_score(total):
    for t in TIERS:
        if total >= TIER_GATES[t]['score']:
            return t
    return 'D'


def tier_by_gmv(gmv):
    for t in TIERS:
        if gmv >= TIER_GATES[t]['gmv']:
            return t
    return 'D'


def tier_by_exp(exp):
    for t in TIERS:
        if exp >= TIER_GATES[t]['exp']:
            return t
    return 'D'


def min_tier(*tiers):
    return min(tiers, key=lambda t: TIER_RANK[t])


def shift_tier_down(tier, steps):
    new_rank = max(0, TIER_RANK[tier] - steps)
    return next(t for t, r in TIER_RANK.items() if r == new_rank)


def tier_budget(q4_avg_net, tier):
    """MIG-07：按 Q4季度估算净GMV = Q4月均净GMV × 3 计算单季权益包总价值。"""
    q4_qtr_net = q4_avg_net * 3
    q = TIER_QUOTA[tier]
    rebate_amt = round(q4_qtr_net * q['rebate'], 2)
    total = round(q['coupon'] + rebate_amt + q['service'], 2)
    return dict(q4_qtr_net=q4_qtr_net, coupon=q['coupon'], rebate_rate=q['rebate'],
                rebate_amt=rebate_amt, service=q['service'], total=total)


def evaluate_merchant(m):
    ser = MERCHANT_MONTHLY[m['id']]
    q3_net_sum = sum(r['net'] for r in ser if r['quarter'] == 'Q3')
    q4_net_sum = sum(r['net'] for r in ser if r['quarter'] == 'Q4')
    q3_avg_net = round(q3_net_sum / 3, 2)
    q4_avg_net = round(q4_net_sum / 2, 2)
    growth = (q4_avg_net - q3_avg_net) / q3_avg_net

    rep_rate = m['rep_buyers'] / m['buyer_cnt']
    sku_rate = m['sku_active'] / m['sku_total']

    ontime_rate = m['ship_ontime'] / m['ship_total']
    qual_ret_rate = m['quality_ret'] / m['recv_total']
    resp_rate = m['ticket_24h'] / m['ticket_total']
    exp_score = round(ontime_rate * 40.0 + max(0.0, 100.0 - qual_ret_rate * 1000.0) * 0.3 + resp_rate * 30.0, 1)

    deduct_pts = sum(v[4] for v in m['violations'])
    redlines = [v[3] for v in m['violations'] if v[3] != '无']
    if 'R1' in redlines:
        redline = 'R1'
    elif 'R2' in redlines:
        redline = 'R2'
    elif 'R3' in redlines:
        redline = 'R3'
    else:
        redline = '无'

    # 四维得分
    d1a, d1a_note = score_d1a_gmv(q4_avg_net)
    d1b, d1b_note = score_d1b_growth(growth)
    d1 = d1a + d1b
    d2a, d2a_note = score_d2a_repurchase(rep_rate)
    d2b, d2b_note = score_d2b_active_sku(sku_rate)
    d2 = d2a + d2b
    d3, d3_note = score_d3_exp(exp_score)
    d4 = max(0, 15 - deduct_pts)
    d4_note = f'基础15-扣分{deduct_pts}={d4}'
    total_score = d1 + d2 + d3 + d4

    # MIG-02 层级初判与硬门槛校正
    t_score = tier_by_score(total_score)
    t_gmv = tier_by_gmv(q4_avg_net)
    t_exp = tier_by_exp(exp_score)
    t_ops = min_tier(t_score, t_gmv, t_exp)
    capped_reason = '无卡档'
    if TIER_RANK[t_ops] < TIER_RANK[t_score]:
        reasons = []
        if TIER_RANK[t_gmv] < TIER_RANK[t_score]:
            reasons.append(f'GMV门槛限{t_gmv}')
        if TIER_RANK[t_exp] < TIER_RANK[t_score]:
            reasons.append(f'体验门槛限{t_exp}')
        capped_reason = '+'.join(reasons)

    # MIG-03 合规红线强制降级 → 形成 Q4 理论目标层级
    if redline == 'R1':
        t_theory = 'D'
        redline_action = 'R1一票直降D层'
    elif redline == 'R2':
        t_theory = shift_tier_down(t_ops, 2)
        redline_action = f'R2强制降2档({t_ops}→{t_theory})'
    elif redline == 'R3':
        t_theory = shift_tier_down(t_ops, 1)
        redline_action = f'R3强制降1档({t_ops}→{t_theory})'
    else:
        t_theory = t_ops
        redline_action = '无红线触发'

    # MIG-04 新晋保护期资格与缓冲豁免 → 形成 Q4 实际执行层级
    days = days_onboard(m['join_date'])
    f_qtrs = full_quarters_onboard(m['join_date'])
    is_new_join = days < 180
    in_protection = m['q3_promo_sa'] or is_new_join
    prot_reason = []
    if m['q3_promo_sa']:
        prot_reason.append('Q3新晋S/A层')
    if is_new_join:
        prot_reason.append(f'入驻未满2季({days}天)')
    prot_label = '+'.join(prot_reason) if prot_reason else '无保护期'

    q3_tier = m['q3_tier']
    theory_diff = TIER_RANK[t_theory] - TIER_RANK[q3_tier]
    yellow_card = False
    prot_effect = '不适用'

    if in_protection and theory_diff < 0:
        if redline != '无':
            t_actual = t_theory
            prot_effect = f'红线({redline})穿透保护期·不予豁免'
        elif abs(theory_diff) <= 2:
            t_actual = q3_tier
            yellow_card = True
            prot_effect = f'保护期豁免保留{q3_tier}层(理论{t_theory})·挂黄牌观察'
        else:
            t_actual = shift_tier_down(t_theory, -1)  # 降幅>=3档最多缓冲1档
            yellow_card = True
            prot_effect = f'降幅≥3档部分缓冲({t_theory}→{t_actual})'
    else:
        t_actual = t_theory
        if in_protection:
            prot_effect = '在保护期且达标保级/晋升'

    actual_diff = TIER_RANK[t_actual] - TIER_RANK[q3_tier]

    # MIG-05 迁移状态分类
    if actual_diff >= 2:
        mig_status = '跨级跃升'
    elif actual_diff == 1:
        mig_status = '常规晋升'
    elif actual_diff == 0:
        if yellow_card:
            mig_status = '保护期留级(黄牌)'
        elif q3_tier == 'D':
            mig_status = 'D层延续(拟清退)'
        else:
            mig_status = '稳态保持'
    elif actual_diff == -1:
        mig_status = '常规降级'
    else:
        mig_status = '断崖跌落'

    # D层清退/观察分层
    if t_actual == 'D':
        if redline == 'R1' or (q3_tier == 'D' and t_actual == 'D'):
            d_action = '拟清退(触发退出流程)'
        else:
            d_action = '限期30天整改观察'
    else:
        d_action = '非D层'

    # MIG-06 三类迁移路径归因
    if yellow_card:
        attribution = '新晋保护期缓冲豁免'
    elif redline != '无' and TIER_RANK[t_actual] < TIER_RANK[q3_tier]:
        attribution = '合规红线强制降级'
    elif actual_diff != 0:
        attribution = '经营驱动迁移(晋升)' if actual_diff > 0 else '经营驱动迁移(滑坡)'
    else:
        if capped_reason != '无卡档':
            attribution = f'经营稳态保持({capped_reason})'
        elif q3_tier == 'D':
            attribution = '经营持续未达标(连续D层)'
        else:
            attribution = '经营稳态保持(达标续档)'

    # MIG-07 预算测算
    b_q3 = tier_budget(q4_avg_net, q3_tier)
    b_theory = tier_budget(q4_avg_net, t_theory)
    b_actual = tier_budget(q4_avg_net, t_actual)

    return dict(
        id=m['id'], name=m['name'], cat=m['cat'], mode=m['mode'],
        join_date=m['join_date'], days_onboard=days, full_quarters=f_qtrs,
        q3_tier=q3_tier, q3_promo_sa=m['q3_promo_sa'], is_new_join=is_new_join,
        in_protection=in_protection, prot_label=prot_label, prot_effect=prot_effect,
        yellow_card=yellow_card, owner=m['owner'],
        q3_net_sum=q3_net_sum, q4_net_sum=q4_net_sum,
        q3_avg_net=q3_avg_net, q4_avg_net=q4_avg_net, growth=round(growth, 4),
        sku_total=m['sku_total'], sku_active=m['sku_active'], sku_rate=round(sku_rate, 4),
        buyer_cnt=m['buyer_cnt'], rep_buyers=m['rep_buyers'], rep_rate=round(rep_rate, 4),
        ontime_rate=round(ontime_rate, 4), qual_ret_rate=round(qual_ret_rate, 4),
        resp_rate=round(resp_rate, 4), exp_score=exp_score,
        deduct_pts=deduct_pts, redline=redline,
        d1a=d1a, d1b=d1b, d1=d1, d2a=d2a, d2b=d2b, d2=d2, d3=d3, d4=d4,
        d1a_note=d1a_note, d1b_note=d1b_note, d2a_note=d2a_note, d2b_note=d2b_note,
        d3_note=d3_note, d4_note=d4_note, total_score=total_score,
        t_score=t_score, t_gmv=t_gmv, t_exp=t_exp, t_ops=t_ops, capped_reason=capped_reason,
        t_theory=t_theory, redline_action=redline_action, t_actual=t_actual,
        theory_diff=theory_diff, actual_diff=actual_diff,
        mig_status=mig_status, d_action=d_action, attribution=attribution,
        b_q3=b_q3, b_theory=b_theory, b_actual=b_actual,
        delta_actual=round(b_actual['total'] - b_q3['total'], 2),
        delta_theory=round(b_theory['total'] - b_q3['total'], 2),
        prot_cost=round(b_actual['total'] - b_theory['total'], 2),
    )


EVALS = [evaluate_merchant(m) for m in MERCHANTS]
EVAL_MAP = {e['id']: e for e in EVALS}

# 构建 5×5 矩阵
def build_matrix(target_key):
    mat = {q3: {q4: 0 for q4 in TIERS} for q3 in TIERS}
    for e in EVALS:
        mat[e['q3_tier']][e[target_key]] += 1
    return mat


ACTUAL_MATRIX = build_matrix('t_actual')
THEORY_MATRIX = build_matrix('t_theory')

# MIG-08 高危跌落与流失预警清单
RETENTION_LIST = []
for e in EVALS:
    high_contrib = (e['q3_tier'] in ('S', 'A')) or (e['q3_avg_net'] >= 400000)
    risk_hit = (e['actual_diff'] <= -2) or (e['theory_diff'] <= -2) or e['yellow_card']
    if e['cat'] in CORE_CATS and high_contrib and risk_hit and e['redline'] != 'R1':
        prio = 'P0' if e['actual_diff'] <= -2 else 'P1'
        risk_type = '断崖跌落高危流失' if e['actual_diff'] <= -2 else '保护期黄牌降级预警'
        tier_floor = TIER_GATES[e['q3_tier']]['gmv']
        floor_gap = max(0.0, tier_floor - e['q4_avg_net'])
        rec_monthly = max(0.0, e['q3_avg_net'] - e['q4_avg_net'])
        rec_quarterly = round(rec_monthly * 3, 2)
        RETENTION_LIST.append(dict(
            id=e['id'], name=e['name'], cat=e['cat'], q3_tier=e['q3_tier'],
            t_theory=e['t_theory'], t_actual=e['t_actual'],
            prio=prio, risk_type=risk_type,
            q3_avg_net=e['q3_avg_net'], q4_avg_net=e['q4_avg_net'],
            floor_gap=floor_gap, rec_monthly=rec_monthly, rec_quarterly=rec_quarterly,
            exp_score=e['exp_score'], owner=e['owner'],
        ))

RETENTION_LIST.sort(key=lambda r: (0 if r['prio'] == 'P0' else 1, -r['rec_quarterly'], r['id']))
for i, r in enumerate(RETENTION_LIST, 1):
    r['rank'] = i


# ============================================================
# Excel 生成工具
# ============================================================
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
# 5 份输入附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01 商家主档与Q3基线台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r01 = []
    for m in MERCHANTS:
        e = EVAL_MAP[m['id']]
        r01.append([
            m['id'], m['name'], m['cat'], m['mode'], m['join_date'],
            e['days_onboard'], e['full_quarters'], m['q3_tier'],
            '是' if m['q3_promo_sa'] else '否',
            '是' if e['is_new_join'] else '否',
            e['prot_label'], m['q3_avg_net'], m['q3_score'], m['q3_exp'], m['owner'],
        ])
    write_table(wb, '商家基础与Q3基线', f'棉朵BloomBaby严选平台合作商家主档与Q3基线（锚点{ANCHOR_DATE}，共30家）',
                ['商家ID', '商家名称', '主营类目', '合作模式', '入驻日期', '入驻天数',
                 '合作完整季度数', 'Q3原层级', 'Q3新晋S/A层', '入驻未满2季',
                 '保护期资格标签', 'Q3月均净GMV元', 'Q3综合经营分', 'Q3履约体验分', '负责运营分组'],
                r01, [10, 24, 12, 16, 12, 10, 14, 10, 12, 12, 22, 16, 14, 14, 14])
    write_table(wb, '主档字段口径', '商家主档与保护期认定口径',
                ['字段', '口径说明'], [
                    ['评估时间锚点', '2025-12-01（Q3基线=2025-07~09；Q4评估期=2025-10~11已结期中数据）'],
                    ['入驻天数与未满2季', '以2025-12-01减入驻日期计算；入驻晚于2025-06-01（入驻天数<180天）认定为入驻未满2个完整季度'],
                    ['Q3新晋S/A层', 'Q3季度初刚晋升进入S层或A层的商家，享有1个季度的层级巩固保护期'],
                    ['货币单位', '全部金额统一为人民币元（CNY）'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件01_商家主档与Q3基线台账.xlsx'))

    # ---------- 附件02 Q3至Q4分月交易与货品动销明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = [[r['id'], r['name'], r['cat'], r['month'], r['quarter'],
               r['gross'], r['refund'], r['net'], r['orders'], r['buyers']] for r in MONTHLY_DATA]
    write_table(wb, '分月交易明细', '2025-07~2025-11 分月交易明细（30家×5月=150行，净GMV=支付GMV-退款金额）',
                ['商家ID', '商家名称', '主营类目', '月份', '所属季度', '支付GMV元',
                 '退款金额元', '净GMV元', '成交订单数', '成交买家数'],
                m_rows, [10, 24, 12, 10, 10, 14, 14, 14, 12, 12])
    sku_rows = [[m['id'], m['name'], m['cat'], m['sku_total'], m['sku_active'],
                 m['buyer_cnt'], m['rep_buyers']] for m in MERCHANTS]
    write_table(wb, 'Q4货品与复购明细', 'Q4（2025-10~11）货品动销与90天老客复购原始计数（30家）',
                ['商家ID', '商家名称', '主营类目', 'Q4在架SKU数', 'Q4动销SKU数',
                 'Q4成交买家数', 'Q4 90天老客复购买家数'],
                sku_rows, [10, 24, 12, 14, 14, 14, 20])
    write_table(wb, '交易与货品口径', '交易与货品复算口径',
                ['指标', '公式与口径'], [
                    ['月度净GMV', '净GMV = 支付GMV - 退款金额'],
                    ['Q3月均净GMV', '(2025-07净GMV + 2025-08净GMV + 2025-09净GMV) ÷ 3'],
                    ['Q4月均净GMV', '(2025-10净GMV + 2025-11净GMV) ÷ 2（截至2025-12-01已结两月）'],
                    ['月均净GMV环比增速', '(Q4月均净GMV - Q3月均净GMV) ÷ Q3月均净GMV'],
                    ['动销SKU率', 'Q4动销SKU数 ÷ Q4在架SKU数'],
                    ['90天老客复购率', 'Q4 90天老客复购买家数 ÷ Q4成交买家数'],
                ], [22, 88])
    wb.save(os.path.join(ATT, '附件02_Q3至Q4分月交易与货品动销明细.xlsx'))

    # ---------- 附件03 Q4履约体验原始计数明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    exp_rows = [[m['id'], m['name'], m['cat'], m['ship_total'], m['ship_ontime'],
                 m['recv_total'], m['quality_ret'], m['ticket_total'], m['ticket_24h']]
                for m in MERCHANTS]
    write_table(wb, '履约与售后原始计数', 'Q4（2025-10~11）履约体验与售后响应原始计数明细（30家）',
                ['商家ID', '商家名称', '主营类目', '应发总单数', '48h准时发货单数',
                 '签收总单数', '品质退货单数', '受理售后工单数', '24h响应工单数'],
                exp_rows, [10, 24, 12, 14, 16, 14, 14, 16, 16])
    write_table(wb, '履约体验口径', '履约体验分复算口径（满分100）',
                ['指标', '公式与口径'], [
                    ['48h准时发货率', '48h准时发货单数 ÷ 应发总单数'],
                    ['品质退货率', '品质退货单数 ÷ 签收总单数'],
                    ['售后24h响应率', '24h响应工单数 ÷ 受理售后工单数'],
                    ['履约体验分（满分100）', 'round(48h准时发货率×40 + max(0, 100 - 品质退货率×1000)×0.3 + 售后24h响应率×30, 1)'],
                ], [24, 92])
    wb.save(os.path.join(ATT, '附件03_Q4履约体验原始计数明细.xlsx'))

    # ---------- 附件04 Q4合规稽核与质检违规记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    v_rows = []
    for m in MERCHANTS:
        for v in m['violations']:
            v_rows.append([v[0], m['id'], m['name'], m['cat'], v[1], v[2], v[3], v[4], v[5],
                           '是' if v[3] != '无' else '否'])
    write_table(wb, '合规违规稽核明细', 'Q4（2025-10~11）合规稽核与第三方抽检违规记录',
                ['稽核单号', '商家ID', '商家名称', '主营类目', '发生日期', '违规类型',
                 '红线等级', '合规扣分', '违规事实与处置说明', '是否触发一票降级'],
                v_rows, [16, 10, 24, 12, 12, 28, 10, 10, 50, 16])
    s_rows = []
    for m in MERCHANTS:
        e = EVAL_MAP[m['id']]
        s_rows.append([m['id'], m['name'], m['cat'], len(m['violations']),
                       e['deduct_pts'], e['redline'], e['d4']])
    write_table(wb, '合规扣分汇总', '全30家商家Q4合规扣分与红线等级汇总',
                ['商家ID', '商家名称', '主营类目', '违规笔数', 'Q4合规扣分合计', '最高红线等级', 'D4合规安全得分'],
                s_rows, [10, 24, 12, 10, 16, 14, 16])
    write_table(wb, '合规红线口径', '红线分级与扣分口径（MIG-03）',
                ['红线等级', '扣分标准', '典型违规场景', '强制降级与保护期穿透'], [
                    ['R1（严重食安/质量红线）', '24分/次', '母婴食品/洗护第三方抽检不合格、标签造假、售假窜货', '一票直降D层清退观察；穿透一切保护期'],
                    ['R2（严重履约/虚假交易）', '12分/次', '批量虚假发货、物流空转、刷单套取平台激励券', '在经营评估层级基础上降2档（最低D）；穿透保护期'],
                    ['R3（一般合规违规）', '6分/次', '价格虚标先涨后降、未报备超卖、违规好评返现', '在经营评估层级基础上降1档（最低D）；穿透保护期'],
                    ['无红线一般扣分', '2~4分/次', '轻微客服超时、主图/尺码标注瑕疵、一般漏发', '仅按 D4 = max(0, 15 - 扣分) 扣减经营分，不触发强制降档'],
                ], [22, 12, 46, 48])
    wb.save(os.path.join(ATT, '附件04_Q4合规稽核与质检违规记录.xlsx'))

    # ---------- 附件05 层级迁移规则与预算口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['MIG-01', 'Q4四维综合经营分', '四维满分100：D1交易规模与增长35(D1a月均净GMV25+D1b环比增速10) + D2货品动销与复购25(D2a90天复购率15+D2b动销SKU率10) + D3履约体验质量25 + D4合规安全15(max(0,15-合规扣分))。', '各子项只取最高命中档'],
        ['MIG-02', 'S/A/B/C/D五层门槛', '先按总分初判(S≥85/A≥72/B≥56/C≥38/D<38)，再校验硬门槛：S(GMV≥120万且履约≥88.0)、A(≥55万且≥82.0)、B(≥22万且≥75.0)、C(≥6万且≥65.0)，取得分初判与硬门槛可达层级的较低档作为「Q4经营评估层级」。', '严防高分低规模/高规模低体验卡档失效'],
        ['MIG-03', '合规红线强制降级', '在Q4经营评估层级基础上叠加红线：R1一票直降D层；R2降2档(最低D)；R3降1档(最低D)，形成「Q4理论目标层级」。所有红线均穿透保护期。', '安全与诚信红线一票否决'],
        ['MIG-04', '新晋保护期缓冲豁免', '满足(Q3新晋S/A层 或 入驻未满2季[<180天])且未命中R1/R2/R3红线的商家，触发降级(理论层级<Q3原层级且降幅≤2档)时保留Q3原层级作为「Q4实际执行层级」，并挂「保护期黄牌观察」(降幅≥3档最多缓冲1档)。', '避免新晋/冷启商家因单季波动误伤'],
        ['MIG-05', '5×5迁移矩阵与D层处置', '统计Q3原层级×Q4实际执行层级(与理论目标层级对照)：实际级差≥+2跨级跃升、+1常规晋升、0稳态保持(单列保护期留级黄牌)、-1常规降级、≤-2断崖跌落。落入D层中：命中R1或连续2季D层标「拟清退」，其余首次入D标「限期30天整改观察」。', '区分经营退出与红线清退'],
        ['MIG-06', '迁移路径三类归因', '非稳态/保护期商家归为三类：①经营驱动迁移(晋升/滑坡)；②合规红线强制降级；③新晋保护期缓冲豁免。达标稳态标「经营稳态保持」。', '支撑复盘归因与规则调优'],
        ['MIG-07', '权益预算净变动测算', '按单季折算净GMV=Q4月均净GMV×3核算各商家权益包=流量激励券+季度估算净GMV×返点率+专属资源折算。对比Q3原层级预算B_Q3、Q4理论预算B_Theory、Q4实际预算B_Actual：实际净变动=B_Actual-B_Q3=晋升增支-真实净释放=理论净变动+保护期占用成本。', '区分真实净释放与保护期占用成本'],
        ['MIG-08', '高危跌落与挽留清单', '筛选主营类目∈{奶粉,纸尿裤,安全座椅}且Q3高贡献(Q3∈{S,A}或Q3月均≥40万)且(断崖跌落≤-2档 或 保护期黄牌预警)且非R1清退商家；月均挽回目标GMV=max(0,Q3月均净GMV-Q4月均净GMV)，季度挽回目标=月均×3，按P0(断崖)>P1(黄牌)、季度挽回GMV降序排序。', '集中挽留核心大类高贡献产能'],
    ]
    write_table(wb, 'MIG规则总表', '商家层级迁移评估规则 MIG-01~08',
                ['规则编号', '规则名称', '规则正文与计算逻辑', '管理目的'],
                rules, [12, 22, 98, 28])

    brackets = [
        ['D1交易规模与增长(35)', 'D1a Q4月均净GMV', '≥1,200,000元', 25, 'Q4已结两月(2025-10~11)月均'],
        ['D1交易规模与增长(35)', 'D1a Q4月均净GMV', '[550,000, 1,200,000)元', 20, '同上'],
        ['D1交易规模与增长(35)', 'D1a Q4月均净GMV', '[220,000, 550,000)元', 14, '同上'],
        ['D1交易规模与增长(35)', 'D1a Q4月均净GMV', '[60,000, 220,000)元', 8, '同上'],
        ['D1交易规模与增长(35)', 'D1a Q4月均净GMV', '<60,000元', 3, '同上'],
        ['D1交易规模与增长(35)', 'D1b 月均环比增速', '≥+25.0%', 10, '(Q4月均-Q3月均)÷Q3月均'],
        ['D1交易规模与增长(35)', 'D1b 月均环比增速', '[+10.0%, +25.0%)', 7, '同上'],
        ['D1交易规模与增长(35)', 'D1b 月均环比增速', '[-10.0%, +10.0%)', 4, '同上'],
        ['D1交易规模与增长(35)', 'D1b 月均环比增速', '[-25.0%, -10.0%)', 2, '同上'],
        ['D1交易规模与增长(35)', 'D1b 月均环比增速', '<-25.0%', 0, '同上'],
        ['D2货品动销与复购(25)', 'D2a 90天老客复购率', '≥35.0%', 15, 'Q4 90天复购买家÷Q4成交买家'],
        ['D2货品动销与复购(25)', 'D2a 90天老客复购率', '[25.0%, 35.0%)', 11, '同上'],
        ['D2货品动销与复购(25)', 'D2a 90天老客复购率', '[15.0%, 25.0%)', 7, '同上'],
        ['D2货品动销与复购(25)', 'D2a 90天老客复购率', '<15.0%', 3, '同上'],
        ['D2货品动销与复购(25)', 'D2b 动销SKU率', '≥85.0%', 10, 'Q4动销SKU÷在架SKU'],
        ['D2货品动销与复购(25)', 'D2b 动销SKU率', '[70.0%, 85.0%)', 7, '同上'],
        ['D2货品动销与复购(25)', 'D2b 动销SKU率', '[50.0%, 70.0%)', 4, '同上'],
        ['D2货品动销与复购(25)', 'D2b 动销SKU率', '<50.0%', 1, '同上'],
        ['D3履约体验质量(25)', 'D3 履约体验分', '≥88.0分', 25, '附件03三率加权得分(满分100)'],
        ['D3履约体验质量(25)', 'D3 履约体验分', '[82.0, 88.0)分', 20, '同上'],
        ['D3履约体验质量(25)', 'D3 履约体验分', '[75.0, 82.0)分', 14, '同上'],
        ['D3履约体验质量(25)', 'D3 履约体验分', '[65.0, 75.0)分', 8, '同上'],
        ['D3履约体验质量(25)', 'D3 履约体验分', '<65.0分', 3, '同上'],
        ['D4合规安全(15)', 'D4 合规安全得分', 'max(0, 15 - 合规扣分)', 15, '基础15分扣减Q4累计违规扣分'],
    ]
    write_table(wb, '得分分档取值表', 'Q4四维评分分档取值表（MIG-01）',
                ['维度(满分)', '子项', '区间/公式', '得分', '计算口径'],
                brackets, [22, 18, 24, 8, 36])

    gates_rows = []
    for t in TIERS:
        g = TIER_GATES[t]
        q = TIER_QUOTA[t]
        gates_rows.append([
            t, f'≥{g["score"]}分' if g['score'] > 0 else '<38或未达C门槛',
            f'≥{g["gmv"]:,}元' if g['gmv'] > 0 else '无下限',
            f'≥{g["exp"]:.1f}分' if g['exp'] > 0 else '无下限',
            q['coupon'], f'{q["rebate"]*100:.1f}%', q['service'],
            '冻结权益/清退或限期整改' if t == 'D' else f'S/A/B/C权益包({t}档)'
        ])
    write_table(wb, '五层硬门槛与权益配额表', 'S/A/B/C/D 五层门槛与单季权益配额标准（MIG-02/07）',
                ['层级', '综合分下限', 'Q4月均净GMV下限', '履约体验分下限',
                 '季度流量激励券(元)', '平台佣金返点率', '专属客服/活动折算(元)', '备注'],
                gates_rows, [8, 16, 18, 16, 18, 14, 22, 24])

    dict_rows = [
        ['Q4经营评估层级', '是', 'min_tier(得分初判层级, GMV门槛层级, 体验门槛层级)'],
        ['Q4理论目标层级', '是', 'Q4经营评估层级经 MIG-03(R1/R2/R3红线)校正后的层级'],
        ['Q4实际执行层级', '是', 'Q4理论目标层级经 MIG-04(保护期缓冲)校正后的最终执行层级'],
        ['迁移状态与级差', '是', '实际执行层级较Q3原层级的档位差及MIG-05分类'],
        ['权益预算拆解', '是', 'B_Q3 / B_Theory / B_Actual 及 晋升增支 / 真实净释放 / 保护期占用成本'],
        ['挽留优先清单', '是', '核心大类高贡献跌落/黄牌商家及单商月均/季度挽回目标GMV'],
    ]
    write_table(wb, '留痕字段字典', '交付台账审计留痕字典',
                ['字段', '必填', '口径要求'], dict_rows, [20, 8, 72])
    wb.save(os.path.join(ATT, '附件05_层级迁移规则与预算口径.xlsx'))


# ============================================================
# 交付物：商家层级迁移评估与权益预算台账（7 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 1. 迁移评估总览
    ov_rows = []
    for e in EVALS:
        ov_rows.append([
            e['id'], e['name'], e['cat'], e['q3_tier'],
            e['total_score'], e['q4_avg_net'], f'{e["growth"]*100:+.1f}%',
            e['exp_score'], e['deduct_pts'], e['redline'],
            e['t_ops'], e['t_theory'], e['prot_label'], e['t_actual'],
            f'{e["actual_diff"]:+d}', e['mig_status'], e['attribution'],
            '黄牌观察' if e['yellow_card'] else (e['d_action'] if e['t_actual'] == 'D' else '正常'),
        ])
    write_table(wb, '迁移评估总览', f'2025 Q3→Q4 商家层级迁移评估总览（30家，锚点{ANCHOR_DATE}）',
                ['商家ID', '商家名称', '主营类目', 'Q3原层级', 'Q4综合分', 'Q4月均净GMV元',
                 '环比增速', '履约体验分', '合规扣分', '红线', '经营评估层级',
                 '理论目标层级', '保护期资格', '实际执行层级', '执行级差',
                 '迁移状态', '迁移路径归因', '特殊监管标记'],
                ov_rows, [8, 22, 10, 10, 10, 14, 10, 10, 10, 8, 12, 12, 20, 12, 10, 16, 22, 18])

    # 2. 评分与门槛明细
    sc_rows = []
    for e in EVALS:
        sc_rows.append([
            e['id'], e['name'], e['q3_avg_net'], e['q4_avg_net'], f'{e["growth"]*100:+.1f}%',
            f'{e["rep_rate"]*100:.1f}%', f'{e["sku_rate"]*100:.1f}%', e['exp_score'], e['deduct_pts'],
            e['d1a'], e['d1b'], e['d2a'], e['d2b'], e['d3'], e['d4'], e['total_score'],
            e['t_score'], e['t_gmv'], e['t_exp'], e['t_ops'], e['capped_reason'],
            e['redline_action'], e['t_theory'], e['prot_effect'], e['t_actual'],
        ])
    write_table(wb, '评分与门槛明细', 'Q4四维评分、硬门槛校验与规则校正全链路明细（30家）',
                ['商家ID', '商家名称', 'Q3月均净GMV', 'Q4月均净GMV', '环比增速',
                 '90天复购率', '动销SKU率', '履约体验分', '合规扣分',
                 'D1a规模', 'D1b增速', 'D2a复购', 'D2b动销', 'D3履约', 'D4合规', 'Q4总分',
                 '得分初判', 'GMV门槛', '体验门槛', '经营评估层级', '卡档原因',
                 '红线校正', '理论目标层级', '保护期处置', '实际执行层级'],
                sc_rows, [8, 22, 14, 14, 10, 10, 10, 10, 10, 8, 8, 8, 8, 8, 8, 8,
                          10, 10, 10, 12, 20, 20, 12, 28, 12])

    # 3. 5×5 迁移矩阵（实际执行 + 理论目标对照）
    mat_rows = []
    for t in TIERS:
        row_total = sum(ACTUAL_MATRIX[t].values())
        mat_rows.append(['实际执行矩阵(Q3→Q4实际)', t] + [ACTUAL_MATRIX[t][c] for c in TIERS] + [row_total])
    col_sums_a = [sum(ACTUAL_MATRIX[r][c] for r in TIERS) for c in TIERS]
    mat_rows.append(['实际执行矩阵(Q3→Q4实际)', 'Q4合计'] + col_sums_a + [sum(col_sums_a)])
    mat_rows.append(['---', '---', '-', '-', '-', '-', '-', '-'])
    for t in TIERS:
        row_total = sum(THEORY_MATRIX[t].values())
        mat_rows.append(['理论目标矩阵(Q3→Q4理论)', t] + [THEORY_MATRIX[t][c] for c in TIERS] + [row_total])
    col_sums_t = [sum(THEORY_MATRIX[r][c] for r in TIERS) for c in TIERS]
    mat_rows.append(['理论目标矩阵(Q3→Q4理论)', 'Q4理论合计'] + col_sums_t + [sum(col_sums_t)])

    # 迁移结构汇总追加在下方空行后
    mat_rows.append(['---', '---', '-', '-', '-', '-', '-', '-'])
    status_order = ['跨级跃升', '常规晋升', '稳态保持', '保护期留级(黄牌)', 'D层延续(拟清退)', '常规降级', '断崖跌落']
    for st in status_order:
        ids = [e['id'] for e in EVALS if e['mig_status'] == st]
        mat_rows.append(['迁移状态分布(实际执行)', st, len(ids), f'{len(ids)/30*100:.1f}%', ', '.join(ids), '', '', ''])
    write_table(wb, '5x5迁移矩阵', 'Q3→Q4 5×5 层级迁移矩阵（实际执行 vs 理论目标）与迁移结构汇总',
                ['矩阵口径', 'Q3原层级\\Q4层级', 'S', 'A', 'B', 'C', 'D', '行合计'],
                mat_rows, [26, 20, 10, 10, 32, 10, 10, 10])

    # 4. 三类归因与保护期判例
    case_rows = []
    for e in EVALS:
        if e['yellow_card'] or e['redline'] != '无' or e['capped_reason'] != '无卡档' or abs(e['actual_diff']) >= 2 or e['t_actual'] == 'D':
            case_rows.append([
                e['id'], e['name'], e['cat'], e['q3_tier'], e['total_score'],
                e['t_ops'], e['t_theory'], e['t_actual'],
                e['attribution'], e['mig_status'],
                f"卡档:{e['capped_reason']} | 红线:{e['redline_action']} | 保护:{e['prot_effect']} | D处置:{e['d_action']}"
            ])
    write_table(wb, '三类归因与保护期判例', '关键判例对照（保护期留级 vs 红线强制降级 vs 硬门槛卡档 vs 跨级跃升/断崖跌落）',
                ['商家ID', '商家名称', '类目', 'Q3原层级', 'Q4总分', '经营评估层级',
                 '理论目标层级', '实际执行层级', '迁移路径归因', '迁移状态', '完整判定逻辑与对比说明'],
                case_rows, [8, 22, 10, 10, 8, 12, 12, 12, 22, 16, 60])

    # 5. 权益预算净变动测算
    bd_rows = []
    for e in EVALS:
        bd_rows.append([
            e['id'], e['name'], e['cat'], e['q3_tier'], e['t_theory'], e['t_actual'],
            e['b_q3']['q4_qtr_net'], e['b_q3']['total'], e['b_theory']['total'], e['b_actual']['total'],
            e['delta_theory'], e['delta_actual'], e['prot_cost'],
            e['b_actual']['coupon'], e['b_actual']['rebate_amt'], e['b_actual']['service'],
            '保护期占用' if e['prot_cost'] > 0 else ('真实降级释放' if e['delta_actual'] < 0 else ('晋升增支' if e['delta_actual'] > 0 else '持平')),
        ])
    sum_bq3 = round(sum(e['b_q3']['total'] for e in EVALS), 2)
    sum_bth = round(sum(e['b_theory']['total'] for e in EVALS), 2)
    sum_bac = round(sum(e['b_actual']['total'] for e in EVALS), 2)
    sum_dth = round(sum_bth - sum_bq3, 2)
    sum_dac = round(sum_bac - sum_bq3, 2)
    sum_pcost = round(sum_bac - sum_bth, 2)
    upgrade_add = round(sum(max(0.0, e['delta_actual']) for e in EVALS), 2)
    actual_rel = round(sum(max(0.0, -e['delta_actual']) for e in EVALS), 2)
    theory_rel = round(sum(max(0.0, -e['delta_theory']) for e in EVALS), 2)
    bd_rows.append([
        '合计', '全池30家权益预算总计', '-', '-', '-', '-',
        round(sum(e['b_q3']['q4_qtr_net'] for e in EVALS), 2),
        sum_bq3, sum_bth, sum_bac, sum_dth, sum_dac, sum_pcost,
        sum(e['b_actual']['coupon'] for e in EVALS),
        round(sum(e['b_actual']['rebate_amt'] for e in EVALS), 2),
        sum(e['b_actual']['service'] for e in EVALS),
        f'晋升增支{upgrade_add:,.0f}-真实净释放{actual_rel:,.0f}=实际净变动{sum_dac:+,.0f}；保护占用{sum_pcost:,.0f}',
    ])
    write_table(wb, '权益预算净变动测算', '单季平台权益资源池预算净变动测算（按Q4季估净GMV=Q4月均×3，CNY）',
                ['商家ID', '商家名称', '类目', 'Q3', '理论', '实际',
                 'Q4季估净GMV', 'Q3基准预算', '理论目标预算', '实际执行预算',
                 '理论净变动', '实际净变动', '保护期占用成本',
                 '实际流量券', '实际返点金额', '实际专属资源', '预算变动性质'],
                bd_rows, [8, 22, 10, 6, 6, 6, 14, 14, 14, 14, 14, 14, 14, 12, 14, 12, 34])

    # 6. 高危跌落与挽留清单
    ret_rows = []
    for r in RETENTION_LIST:
        action_plan = (
            '48h内派驻品类小二联合品牌BD复盘主销SKU断货/价盘问题，配置专项补货绿色通道与复购唤醒券包'
            if r['prio'] == 'P0' else
            '启动新商/新晋S-A季中诊断，匹配双12流量扶持诊断+转化漏斗优化，锁定90天复购回升目标'
        )
        ret_rows.append([
            r['rank'], r['prio'], r['id'], r['name'], r['cat'],
            r['q3_tier'], r['t_theory'], r['t_actual'], r['risk_type'],
            r['q3_avg_net'], r['q4_avg_net'], r['floor_gap'],
            r['rec_monthly'], r['rec_quarterly'], r['exp_score'], r['owner'], action_plan,
        ])
    # 追加R1清退隔离提示行
    for e in EVALS:
        if e['redline'] == 'R1':
            ret_rows.append([
                '-', '隔离', e['id'], e['name'], e['cat'],
                e['q3_tier'], e['t_theory'], e['t_actual'], 'R1严重质量红线(不予商业挽留)',
                e['q3_avg_net'], e['q4_avg_net'], 0, 0, 0, e['exp_score'], e['owner'],
                '命中R1食安/质检红线强制直降D层并启动清退隔离流程，严禁发放商业挽留资源',
            ])
    write_table(wb, '高危跌落与挽留清单', '核心大类（奶粉/纸尿裤/安全座椅）高危跌落与保护期黄牌挽留优先清单（MIG-08）',
                ['优先级排名', '处置分级', '商家ID', '商家名称', '核心类目',
                 'Q3原层级', '理论层级', '实际层级', '风险类型',
                 'Q3月均净GMV', 'Q4月均净GMV', '保级底线月缺口',
                 '单商月均挽回目标GMV', '单商季度挽回目标GMV', '履约体验分', '负责分组', '专项介入策略'],
                ret_rows, [10, 10, 8, 22, 10, 10, 10, 10, 22, 14, 14, 14, 18, 18, 12, 14, 52])

    # 7. 口径与数据血缘说明
    cal_rows = [
        ['时间窗口径', 'Q3=2025-07~09(3个月)，Q4=2025-10~11(已结2个月，锚点2025-12-01)', '附件01/02'],
        ['净GMV与环比', '净GMV=支付GMV-退款金额；Q3月均=3月和÷3；Q4月均=2月和÷2；环比=(Q4月均-Q3月均)÷Q3月均', '附件02'],
        ['货品与复购', '动销SKU率=Q4动销SKU÷在架SKU；90天复购率=Q4复购买家÷成交买家', '附件02'],
        ['履约体验分', 'round(48h准时发货率×40 + max(0,100-品质退货率×1000)×0.3 + 售后24h响应率×30, 1)', '附件03'],
        ['四维总分与门槛', 'D1(35)+D2(25)+D3(25)+D4(15)=100；经营评估层级=min(得分初判, GMV门槛, 体验门槛)', '附件05 MIG-01/02'],
        ['红线与保护期', 'R1直降D/R2降2档/R3降1档(穿透保护期)；无红线且Q3新晋S/A或入驻<180天降级保留原级挂黄牌', '附件05 MIG-03/04'],
        ['权益预算拆解', '单季估算净GMV=Q4月均净GMV×3；Δ_Actual = Δ_Theory + 保护期占用 = 晋升增支 - 真实净释放', '附件05 MIG-07'],
        ['高危挽留清单', '奶粉/纸尿裤/安全座椅 + Q3高贡献(S/A或≥40万) + 断崖≤-2或黄牌(排除R1清退)；挽回目标=Q3月均-Q4月均', '附件05 MIG-08'],
    ]
    write_table(wb, '口径与数据血缘说明', '指标公式、规则联动与数据血缘',
                ['口径项', '公式/规则定义', '来源附件'], cal_rows, [20, 86, 22])

    wb.save(os.path.join(DEL, '商家层级迁移评估与权益预算台账.xlsx'))


# ============================================================
# stats.json 落盘（全部数字源自上述计算）
# ============================================================
def build_stats():
    sum_bq3 = round(sum(e['b_q3']['total'] for e in EVALS), 2)
    sum_bth = round(sum(e['b_theory']['total'] for e in EVALS), 2)
    sum_bac = round(sum(e['b_actual']['total'] for e in EVALS), 2)
    sum_dth = round(sum_bth - sum_bq3, 2)
    sum_dac = round(sum_bac - sum_bq3, 2)
    sum_pcost = round(sum_bac - sum_bth, 2)
    upgrade_add = round(sum(max(0.0, e['delta_actual']) for e in EVALS), 2)
    actual_rel = round(sum(max(0.0, -e['delta_actual']) for e in EVALS), 2)
    theory_rel = round(sum(max(0.0, -e['delta_theory']) for e in EVALS), 2)

    status_counts = {}
    for st in ['跨级跃升', '常规晋升', '稳态保持', '保护期留级(黄牌)', 'D层延续(拟清退)', '常规降级', '断崖跌落']:
        ids = [e['id'] for e in EVALS if e['mig_status'] == st]
        status_counts[st] = dict(count=len(ids), ids=ids)

    attr_counts = {}
    for e in EVALS:
        attr_counts.setdefault(e['attribution'], []).append(e['id'])

    stats = dict(
        tid=TID,
        brand='棉朵BloomBaby',
        anchor_date=ANCHOR_DATE,
        merchant_count=len(MERCHANTS),
        q3_tier_counts={t: sum(1 for e in EVALS if e['q3_tier'] == t) for t in TIERS},
        q4_theory_tier_counts={t: sum(1 for e in EVALS if e['t_theory'] == t) for t in TIERS},
        q4_actual_tier_counts={t: sum(1 for e in EVALS if e['t_actual'] == t) for t in TIERS},
        actual_matrix=ACTUAL_MATRIX,
        theory_matrix=THEORY_MATRIX,
        migration_status_summary=status_counts,
        attribution_summary={k: dict(count=len(v), ids=v) for k, v in attr_counts.items()},
        hard_threshold_caps=[e['id'] for e in EVALS if e['capped_reason'] != '无卡档'],
        redline_cases={r: [e['id'] for e in EVALS if e['redline'] == r] for r in ['R1', 'R2', 'R3']},
        protection_buffered_cases=[
            dict(id=e['id'], name=e['name'], q3=e['q3_tier'], theory=e['t_theory'],
                 actual=e['t_actual'], prot_label=e['prot_label'], prot_cost=e['prot_cost'])
            for e in EVALS if e['yellow_card']
        ],
        protection_penetrated_cases=[e['id'] for e in EVALS if e['in_protection'] and e['redline'] != '无'],
        d_tier_disposal=dict(
            exit_proposed=[e['id'] for e in EVALS if e['d_action'] == '拟清退(触发退出流程)'],
            rectify_30d=[e['id'] for e in EVALS if e['d_action'] == '限期30天整改观察'],
        ),
        budget_summary=dict(
            q3_baseline_total=sum_bq3,
            q4_theory_total=sum_bth,
            q4_actual_total=sum_bac,
            theory_net_change=sum_dth,
            actual_net_change=sum_dac,
            protection_occupied_cost=sum_pcost,
            upgrade_added_cost=upgrade_add,
            actual_net_released=actual_rel,
            theory_releasable=theory_rel,
        ),
        retention_queue=RETENTION_LIST,
        retention_total_monthly_target=round(sum(r['rec_monthly'] for r in RETENTION_LIST), 2),
        retention_total_quarterly_target=round(sum(r['rec_quarterly'] for r in RETENTION_LIST), 2),
        merchants={e['id']: e for e in EVALS},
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
    print('Q3 tiers:', stats['q3_tier_counts'])
    print('Q4 theory tiers:', stats['q4_theory_tier_counts'])
    print('Q4 actual tiers:', stats['q4_actual_tier_counts'])
    print('Actual 5x5 matrix:', ACTUAL_MATRIX)
    print('Status summary:', {k: v['count'] for k, v in stats['migration_status_summary'].items()})
    print('Hard caps:', stats['hard_threshold_caps'])
    print('Redlines:', stats['redline_cases'])
    print('Protection buffered:', [x['id'] for x in stats['protection_buffered_cases']])
    print('Protection penetrated:', stats['protection_penetrated_cases'])
    print('D disposal:', stats['d_tier_disposal'])
    print('Budget:', stats['budget_summary'])
    print('Retention queue:', [(r['rank'], r['prio'], r['id'], r['cat'], r['rec_monthly'], r['rec_quarterly']) for r in RETENTION_LIST])
    for e in EVALS:
        print(f"  {e['id']} {e['cat']:4s} Q3={e['q3_tier']} score={e['total_score']:2d} "
              f"(D1={e['d1']:2d},D2={e['d2']:2d},D3={e['d3']:2d},D4={e['d4']:2d}) "
              f"GMV={e['q4_avg_net']:9.0f} exp={e['exp_score']:4.1f} red={e['redline']:2s} "
              f"ops={e['t_ops']} th={e['t_theory']} ac={e['t_actual']} "
              f"st={e['mig_status']} dAct={e['delta_actual']:+10.1f} pCost={e['prot_cost']:8.1f}")


if __name__ == '__main__':
    main()
