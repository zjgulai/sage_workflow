#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488291991350 筛选直播商品货盘（P2 meta_hit=false）
# 场景：棉朵BloomBaby TikTok Shop US 圣诞季（2025-12-15~25）跨境直播货盘筛选
# 锚点日期：2025-12-01；纯 USD 美元口径；26 候选 SKU -> 四重硬门槛审计 -> 16 合格综合评分 -> Top 14 入池 + 2 合格替补 + 10 硬淘汰。
# 与同 s3 姊妹题差异化：T4(抖音日常日播 30->18 CNY)、T5(双12大促价保对冲 32->16 CNY)；
# 本题聚焦 TikTok Shop US 圣诞跨境直播（美西仓本地现货门槛/CPC+CPSC+FDA合规/USD净毛利率>=20%/破损率<=4.5%/视觉演示度）。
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

TID = '7709037488291991350'
ANCHOR_DATE = '2025-12-01'
CAMPAIGN_WINDOW = '2025-12-15~2025-12-25'
HIST_WINDOW = '2025-09-02~2025-11-30'
CERT_MIN_EXPIRY = '2025-12-31'

# 规则阈值常量（全部显式写入附件05）
MIN_US_AVAIL_STOCK = 80
MAX_DELIVERY_DAYS = 3
MAX_DAMAGE_RATE = 0.045
MIN_NET_MARGIN_PCT = 20.0
HIGH_MARGIN_ADDON_MIN_PCT = 28.0
STOCK_WARNING_THRESHOLD = 150
POOL_MIN_WEIGHTED_MARGIN = 24.0
PLATFORM_FEE_RATE = 0.05
CREATOR_FEE_RATE = 0.15
RETURN_LOSS_FACTOR = 0.50

LAST_MILE_TIERS = [
    (0.5, 3.80, '<0.5kg'),
    (1.5, 4.90, '[0.5,1.5)kg'),
    (4.0, 7.50, '[1.5,4.0)kg'),
    (999.0, 14.50, '≥4.0kg'),
]

XMAS_GPM_FACTOR = {
    '圣诞限定礼盒装': 1.25,
    '礼盒组合装': 1.15,
    '常规单品配贺卡': 1.05,
    '刚需耗材无礼盒': 1.00,
}

QUADRANT_TARGET = {
    '引流福利品': (2, 3, '2–3款'),
    '核心爆品': (4, 5, '4–5款'),
    '圣诞礼品大件': (3, 4, '3–4款'),
    '高毛利加购品': (3, 4, '3–4款（且单品净毛利率≥28.0%）'),
}

# ============================================================
# 26 候选 SKU 原始输入明细（全数可由附件01~04复算）
# ============================================================
SKUS = [
    # ---------- 拟入池 14 款候选（按四象限布局，全过四重硬门槛） ----------
    # 1. 引流福利品（3款）
    dict(
        sku='FW-80-6P', name='婴儿手口湿巾80抽×6连包（圣诞家庭装）', cat='消耗品',
        quadrant='引流福利品', gift_type='礼盒组合装',
        site_price=22.90, live_price=18.80, plan_k_impr=10, weight_kg=0.95,
        us_total=480, us_safety=40, us_locked=25, in_transit=120, eta_date='2025-12-10',
        hz_stock=950, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+FDA食品接触', cpc_id='CPC-BB-2025-018', cpsc_status='豁免',
        fda_status='已备案', cert_exp='2026-08-31', cert_note='证照齐全有效',
        fob=3.60, freight=1.15, duty=0.65,
        hist_impr=180000, hist_clicks=14400, hist_orders=1872, hist_gmv=99000.0,
        hist_shipped=1800, hist_returns=36, hist_damaged=18,
        demo_point='单手抽一张不连抽+棉柔厚度对比+圣诞家庭囤货贴标开箱',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='BF-150', name='防胀气硅胶奶瓶150ml（圣诞入门礼盒）', cat='喂养',
        quadrant='引流福利品', gift_type='圣诞限定礼盒装',
        site_price=17.90, live_price=14.80, plan_k_impr=7, weight_kg=0.28,
        us_total=430, us_safety=35, us_locked=20, in_transit=80, eta_date='2025-12-09',
        hz_stock=780, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC+FDA食品接触', cpc_id='CPC-BB-2025-024', cpsc_status='通过',
        fda_status='已备案', cert_exp='2026-09-30', cert_note='通过CPSIA邻苯与双酚A零检出',
        fob=2.60, freight=0.65, duty=0.45,
        hist_impr=150000, hist_clicks=11250, hist_orders=1462, hist_gmv=76500.0,
        hist_shipped=1400, hist_returns=28, hist_damaged=14,
        demo_point='倒置回气阀冒泡防胀气实测+超软奶嘴捏压回弹+圣诞丝带盒展示',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='NB-DB01', name='纸尿裤日用NB圣诞体验箱（64片装）', cat='消耗品',
        quadrant='引流福利品', gift_type='礼盒组合装',
        site_price=19.90, live_price=16.80, plan_k_impr=9, weight_kg=1.10,
        us_total=520, us_safety=50, us_locked=30, in_transit=150, eta_date='2025-12-08',
        hz_stock=860, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+FDA备案', cpc_id='CPC-BB-2025-011', cpsc_status='通过',
        fda_status='已备案', cert_exp='2026-07-31', cert_note='致敏源与荧光剂测试通过',
        fob=3.10, freight=1.10, duty=0.50,
        hist_impr=200000, hist_clicks=16800, hist_orders=2184, hist_gmv=108000.0,
        hist_shipped=2100, hist_returns=42, hist_damaged=21,
        demo_point='300ml蓝水瞬吸对比+干爽纸巾按压不反渗测试+腰围弹性拉伸',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),

    # 2. 核心爆品（4款入池）
    dict(
        sku='FM-02', name='电动辅食料理机（圣诞辅食礼盒版）', cat='喂养',
        quadrant='核心爆品', gift_type='圣诞限定礼盒装',
        site_price=79.00, live_price=64.80, plan_k_impr=12, weight_kg=1.35,
        us_total=310, us_safety=30, us_locked=20, in_transit=100, eta_date='2025-12-11',
        hz_stock=650, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC+FDA食品接触', cpc_id='CPC-BB-2025-032', cpsc_status='通过',
        fda_status='已备案', cert_exp='2026-10-31', cert_note='UL1082小家电安规+FDA Tritan杯体备案',
        fob=18.20, freight=4.80, duty=3.50,
        hist_impr=140000, hist_clicks=10500, hist_orders=1312, hist_gmv=123200.0,
        hist_shipped=1250, hist_returns=35, hist_damaged=15,
        demo_point='10秒水果肉泥搅打+刀头一键拆洗演示+安全童锁防误触实测',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='BF-250-Set', name='防胀气PPSU奶瓶圣诞喂养3件套', cat='喂养',
        quadrant='核心爆品', gift_type='圣诞限定礼盒装',
        site_price=42.90, live_price=34.80, plan_k_impr=8, weight_kg=0.65,
        us_total=360, us_safety=35, us_locked=25, in_transit=90, eta_date='2025-12-10',
        hz_stock=720, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC+FDA食品接触', cpc_id='CPC-BB-2025-025', cpsc_status='通过',
        fda_status='已备案', cert_exp='2026-09-30', cert_note='PPSU耐高温180℃认证齐全',
        fob=7.80, freight=1.90, duty=1.10,
        hist_impr=160000, hist_clicks=12800, hist_orders=1600, hist_gmv=131200.0,
        hist_shipped=1550, hist_returns=31, hist_damaged=18,
        demo_point='摔落不碎抗冲击实测+防胀气导气管拆洗+圣诞礼盒手提开箱',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='NB-Pull-Box', name='拉拉裤圣诞囤货大箱（120片装）', cat='消耗品',
        quadrant='核心爆品', gift_type='礼盒组合装',
        site_price=44.90, live_price=36.80, plan_k_impr=10, weight_kg=2.10,
        us_total=340, us_safety=40, us_locked=30, in_transit=110, eta_date='2025-12-11',
        hz_stock=540, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+FDA备案', cpc_id='CPC-BB-2025-012', cpsc_status='通过',
        fda_status='已备案', cert_exp='2026-07-31', cert_note='全美标吸水材质安全达标',
        fob=8.60, freight=2.50, duty=1.10,
        hist_impr=130000, hist_clicks=10400, hist_orders=1144, hist_gmv=92300.0,
        hist_shipped=1100, hist_returns=22, hist_damaged=11,
        demo_point='高弹泡泡腰围拉扯+整夜12小时锁水演示+手撕侧边速脱展示',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='SW-01', name='有机棉防惊跳圣诞款睡袋', cat='家居',
        quadrant='核心爆品', gift_type='圣诞限定礼盒装',
        site_price=39.90, live_price=32.80, plan_k_impr=6, weight_kg=0.52,
        us_total=138, us_safety=18, us_locked=15, in_transit=80, eta_date='2025-12-16',
        hz_stock=490, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC阻燃安全', cpc_id='CPC-BB-2025-041', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-06-30', cert_note='16 CFR 1615/1616睡衣阻燃及小零件达标（美西现货仅105件触发预警）',
        fob=7.10, freight=1.80, duty=1.00,
        hist_impr=120000, hist_clicks=9120, hist_orders=1003, hist_gmv=86400.0,
        hist_shipped=980, hist_returns=29, hist_damaged=10,
        demo_point='双向拉链秒换尿布+防夹下巴护布+蝴蝶袖束缚防惊跳演示',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),

    # 3. 圣诞礼品大件（4款入池）
    dict(
        sku='TK-Xmas', name='圣诞主题早教木质积木大礼盒', cat='玩具',
        quadrant='圣诞礼品大件', gift_type='圣诞限定礼盒装',
        site_price=49.90, live_price=39.80, plan_k_impr=11, weight_kg=1.10,
        us_total=410, us_safety=30, us_locked=20, in_transit=60, eta_date='2025-12-10',
        hz_stock=520, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC ASTM F963', cpc_id='CPC-BB-2025-055', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-11-30', cert_note='ASTM F963重金属油漆+防吞咽大颗粒通过',
        fob=8.20, freight=2.40, duty=1.20,
        hist_impr=135000, hist_clicks=10800, hist_orders=1350, hist_gmv=116100.0,
        hist_shipped=1300, hist_returns=26, hist_damaged=13,
        demo_point='圣诞树/驯鹿磁吸拼搭+360°圆角打磨特写+湿布擦拭不掉色',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='BB-1000', name='轻便单手秒收婴儿车（圣诞出行礼盒版）', cat='出行',
        quadrant='圣诞礼品大件', gift_type='圣诞限定礼盒装',
        site_price=219.00, live_price=189.00, plan_k_impr=18, weight_kg=8.80,
        us_total=126, us_safety=15, us_locked=15, in_transit=40, eta_date='2025-12-20',
        hz_stock=210, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC ASTM F833', cpc_id='CPC-BB-2025-002', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-12-31', cert_note='ASTM F833婴儿推车稳定性与刹车锁通过（美西现货仅96件触发预警）',
        fob=61.00, freight=15.00, duty=10.00,
        hist_impr=90000, hist_clicks=5400, hist_orders=432, hist_gmv=82800.0,
        hist_shipped=420, hist_returns=12, hist_damaged=6,
        demo_point='单手1秒折叠拎起+过减速带避震测试+可登机尺寸实测',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='CS-200', name='提篮式安全座椅（美标FMVSS 213圣诞装）', cat='出行',
        quadrant='圣诞礼品大件', gift_type='圣诞限定礼盒装',
        site_price=159.00, live_price=139.00, plan_k_impr=18, weight_kg=5.20,
        us_total=210, us_safety=20, us_locked=12, in_transit=50, eta_date='2025-12-12',
        hz_stock=330, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC+FMVSS 213', cpc_id='CPC-BB-2025-004', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-12-31', cert_note='FMVSS 213碰撞测试与LATCH接口认证通过',
        fob=41.50, freight=10.50, duty=6.00,
        hist_impr=95000, hist_clicks=5890, hist_orders=530, hist_gmv=79800.0,
        hist_shipped=520, hist_returns=14, hist_damaged=8,
        demo_point='ISOFIX/LATCH 5秒卡扣演示+侧翼EPS防撞慢回弹按压',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='TK-100-X', name='益智磁性积木100pcs圣诞礼盒装', cat='玩具',
        quadrant='圣诞礼品大件', gift_type='圣诞限定礼盒装',
        site_price=36.90, live_price=29.80, plan_k_impr=9, weight_kg=0.85,
        us_total=350, us_safety=30, us_locked=20, in_transit=70, eta_date='2025-12-11',
        hz_stock=480, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC ASTM F963', cpc_id='CPC-BB-2025-058', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-10-31', cert_note='磁通量指数<50kG²mm²安全合规',
        fob=6.10, freight=1.90, duty=0.90,
        hist_impr=115000, hist_clicks=8625, hist_orders=905, hist_gmv=74750.0,
        hist_shipped=880, hist_returns=18, hist_damaged=11,
        demo_point='强磁悬浮塔楼不倒+超声波密封防磁铁脱落特写',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),

    # 4. 高毛利加购品（3款入池，净毛利率均>=28.0%）
    dict(
        sku='CM-50-2P', name='婴儿舒缓护臀膏50ml×2圣诞礼盒装', cat='洗护',
        quadrant='高毛利加购品', gift_type='圣诞限定礼盒装',
        site_price=24.90, live_price=19.80, plan_k_impr=9, weight_kg=0.32,
        us_total=460, us_safety=40, us_locked=25, in_transit=100, eta_date='2025-12-09',
        hz_stock=740, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+FDA OTC备案', cpc_id='CPC-BB-2025-061', cpsc_status='豁免',
        fda_status='已备案', cert_exp='2026-08-31', cert_note='FDA氧化锌护肤OTC专论合规备案',
        fob=3.10, freight=0.95, duty=0.55,
        hist_impr=105000, hist_clicks=7875, hist_orders=945, hist_gmv=58800.0,
        hist_shipped=920, hist_returns=14, hist_damaged=8,
        demo_point='手背涂抹一秒成膜隔水珠实测+圣诞礼袋两支装展示',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='BS-300-Set', name='二类婴儿洗发沐浴+润肤乳圣诞洗护礼盒', cat='洗护',
        quadrant='高毛利加购品', gift_type='礼盒组合装',
        site_price=32.90, live_price=26.80, plan_k_impr=9, weight_kg=0.80,
        us_total=330, us_safety=30, us_locked=20, in_transit=80, eta_date='2025-12-10',
        hz_stock=610, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+FDA化妆品备案', cpc_id='CPC-BB-2025-064', cpsc_status='豁免',
        fda_status='已备案', cert_exp='2026-09-30', cert_note='MoCRA设施与产品列名完成',
        fob=5.10, freight=1.50, duty=0.80,
        hist_impr=100000, hist_clicks=7200, hist_orders=792, hist_gmv=55000.0,
        hist_shipped=770, hist_returns=15, hist_damaged=9,
        demo_point='按压绵密云朵泡泡+pH试纸5.5弱酸性现场显色对比',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='HT-01', name='人体工学透气婴儿背带（四季礼盒版）', cat='出行',
        quadrant='高毛利加购品', gift_type='礼盒组合装',
        site_price=44.90, live_price=36.80, plan_k_impr=6, weight_kg=0.85,
        us_total=148, us_safety=20, us_locked=16, in_transit=60, eta_date='2025-12-17',
        hz_stock=410, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC ASTM F2236', cpc_id='CPC-BB-2025-008', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-07-31', cert_note='ASTM F2236织带承重与扣具拉力通过（美西现货仅112件触发预警）',
        fob=8.20, freight=2.30, duty=1.30,
        hist_impr=90000, hist_clicks=6120, hist_orders=581, hist_gmv=48600.0,
        hist_shipped=560, hist_returns=14, hist_damaged=5,
        demo_point='真人试背M型护髋坐姿演示+单人盲扣操作',
        demo_actions=2, demo_contrast='中对比', demo_asset='完备',
    ),

    # ---------- 2 款合格但评分竞争落选 → 转入合格替补池（Rank #15 & #16） ----------
    dict(
        sku='BS-4P', name='婴儿纯棉床品4件套（素色常规款）', cat='家居',
        quadrant='核心爆品', gift_type='常规单品配贺卡',
        site_price=45.90, live_price=39.80, plan_k_impr=8, weight_kg=1.15,
        us_total=250, us_safety=25, us_locked=15, in_transit=40, eta_date='2025-12-13',
        hz_stock=500, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC织物测试', cpc_id='CPC-BB-2025-044', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-06-30', cert_note='OEKO-TEX及CPSIA安全测试通过',
        fob=10.80, freight=2.90, duty=1.50,
        hist_impr=85000, hist_clicks=4930, hist_orders=394, hist_gmv=31450.0,
        hist_shipped=380, hist_returns=12, hist_damaged=4,
        demo_point='纯棉面料近景质感展示+套枕展示（缺动态强演示）',
        demo_actions=1, demo_contrast='中对比', demo_asset='缺演示视频',
    ),
    dict(
        sku='MP-60-2P', name='防水隔尿床笠60×80双条装（简装）', cat='家居',
        quadrant='高毛利加购品', gift_type='刚需耗材无礼盒',
        site_price=25.90, live_price=21.80, plan_k_impr=7, weight_kg=0.78,
        us_total=370, us_safety=30, us_locked=20, in_transit=50, eta_date='2025-12-12',
        hz_stock=620, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC', cpc_id='CPC-BB-2025-049', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-08-31', cert_note='邻苯与TPU防水膜无毒检测通过',
        fob=3.90, freight=1.25, duty=0.65,
        hist_impr=80000, hist_clicks=4320, hist_orders=302, hist_gmv=22400.0,
        hist_shipped=290, hist_returns=9, hist_damaged=3,
        demo_point='倒水防渗基础展示（无礼盒感，适合作为高毛利替补加购）',
        demo_actions=1, demo_contrast='弱对比', demo_asset='缺演示视频',
    ),

    # ---------- 10 款硬门槛一票否决淘汰 SKU ----------
    # TTUS-01 履约与美西可用现货不达标（3款）
    dict(
        sku='MB-300', name='新生儿便携提篮（经典款）', cat='出行',
        quadrant='圣诞礼品大件', gift_type='礼盒组合装',
        site_price=119.00, live_price=105.00, plan_k_impr=10, weight_kg=3.80,
        us_total=110, us_safety=25, us_locked=20, in_transit=90, eta_date='2025-12-19',
        hz_stock=310, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC ASTM F2050', cpc_id='CPC-BB-2025-005', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-10-31', cert_note='美西总库存110但扣安全25与预占20后仅剩65件(<80)',
        fob=33.00, freight=8.50, duty=5.00,
        hist_impr=75000, hist_clicks=4500, hist_orders=360, hist_gmv=42000.0,
        hist_shipped=350, hist_returns=10, hist_damaged=5,
        demo_point='提篮手提与遮阳篷开合演示',
        demo_actions=2, demo_contrast='中对比', demo_asset='完备',
    ),
    dict(
        sku='CM-Winter', name='加厚连体睡衣NB（圣诞红限量款）', cat='服饰',
        quadrant='引流福利品', gift_type='圣诞限定礼盒装',
        site_price=24.90, live_price=21.80, plan_k_impr=10, weight_kg=0.42,
        us_total=0, us_safety=0, us_locked=0, in_transit=300, eta_date='2025-12-24',
        hz_stock=640, fulfill_mode='杭州直邮空派', delivery_days=10,
        cert_req='CPC+CPSC织物阻燃', cpc_id='CPC-BB-2025-071', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-09-30', cert_note='美西0现货且杭州直邮空派需10天(>7天)，无法圣诞节前签收',
        fob=5.20, freight=1.40, duty=0.80,
        hist_impr=60000, hist_clicks=4200, hist_orders=378, hist_gmv=28200.0,
        hist_shipped=360, hist_returns=11, hist_damaged=4,
        demo_point='圣诞红连体衣上身展示',
        demo_actions=1, demo_contrast='中对比', demo_asset='完备',
    ),
    dict(
        sku='BB-1100', name='双人折叠婴儿车（旗舰礼盒版）', cat='出行',
        quadrant='圣诞礼品大件', gift_type='圣诞限定礼盒装',
        site_price=289.00, live_price=259.00, plan_k_impr=15, weight_kg=12.50,
        us_total=95, us_safety=15, us_locked=8, in_transit=160, eta_date='2025-12-23',
        hz_stock=180, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC ASTM F833', cpc_id='CPC-BB-2025-003', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-12-31', cert_note='美西可用仅72件(<80)，160件海运12-23方到港不计入可用现货',
        fob=88.00, freight=22.00, duty=14.00,
        hist_impr=70000, hist_clicks=3850, hist_orders=269, hist_gmv=66500.0,
        hist_shipped=260, hist_returns=8, hist_damaged=4,
        demo_point='双座位双向切换+一键折叠展示',
        demo_actions=3, demo_contrast='强对比', demo_asset='完备',
    ),

    # TTUS-02 美国母婴法规合规一票否决（3款）
    dict(
        sku='TP-02', name='婴儿红外额温枪（医用级测温款）', cat='健康',
        quadrant='高毛利加购品', gift_type='礼盒组合装',
        site_price=29.90, live_price=25.80, plan_k_impr=8, weight_kg=0.30,
        us_total=260, us_safety=20, us_locked=15, in_transit=40, eta_date='2025-12-11',
        hz_stock=420, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+FDA 510(k)/OTC', cpc_id='CPC-BB-2025-081', cpsc_status='通过',
        fda_status='缺失', cert_exp='2026-08-31', cert_note='缺FDA 510(k)医疗器械列名备案，禁止美区直播带货',
        fob=5.80, freight=1.10, duty=0.70,
        hist_impr=65000, hist_clicks=4550, hist_orders=455, hist_gmv=33800.0,
        hist_shipped=440, hist_returns=13, hist_damaged=6,
        demo_point='1秒无接触额温静音测温展示',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='NP-01', name='婴儿床围防撞加厚护栏', cat='家居',
        quadrant='核心爆品', gift_type='常规单品配贺卡',
        site_price=44.90, live_price=38.80, plan_k_impr=8, weight_kg=1.60,
        us_total=220, us_safety=20, us_locked=10, in_transit=30, eta_date='2025-12-12',
        hz_stock=380, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC婴儿床护栏法规', cpc_id='CPC-BB-2025-048', cpsc_status='未通过',
        fda_status='豁免', cert_exp='2026-07-31', cert_note='美国CPSC婴儿床护栏安全测试未通过，存在下架合规红线',
        fob=10.50, freight=2.80, duty=1.40,
        hist_impr=72000, hist_clicks=4680, hist_orders=374, hist_gmv=29520.0,
        hist_shipped=360, hist_returns=14, hist_damaged=7,
        demo_point='床围升降防夹手演示',
        demo_actions=2, demo_contrast='中对比', demo_asset='完备',
    ),
    dict(
        sku='SW-60', name='婴儿感统触觉球60cm（礼盒款）', cat='玩具',
        quadrant='引流福利品', gift_type='礼盒组合装',
        site_price=21.90, live_price=18.80, plan_k_impr=8, weight_kg=0.48,
        us_total=290, us_safety=25, us_locked=15, in_transit=50, eta_date='2025-12-11',
        hz_stock=450, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC ASTM F963', cpc_id='CPC-BB-2025-052', cpsc_status='通过',
        fda_status='豁免', cert_exp='2025-10-31', cert_note='CPC年度证书已于2025-10-31过期，未完成复测更新',
        fob=4.10, freight=1.10, duty=0.55,
        hist_impr=82000, hist_clicks=5740, hist_orders=516, hist_gmv=36900.0,
        hist_shipped=500, hist_returns=12, hist_damaged=8,
        demo_point='多种纹理触感球挤压回弹演示',
        demo_actions=2, demo_contrast='中对比', demo_asset='完备',
    ),

    # TTUS-03 历史破损率 > 4.5% 淘汰（2款：1款纯破损淘汰 + 1款破损与毛利双淘汰）
    dict(
        sku='BF-250G', name='高硼硅玻璃防胀气奶瓶圣诞2只装', cat='喂养',
        quadrant='核心爆品', gift_type='圣诞限定礼盒装',
        site_price=32.90, live_price=27.80, plan_k_impr=9, weight_kg=0.72,
        us_total=280, us_safety=25, us_locked=15, in_transit=40, eta_date='2025-12-10',
        hz_stock=420, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+CPSC+FDA食品接触', cpc_id='CPC-BB-2025-029', cpsc_status='通过',
        fda_status='已备案', cert_exp='2026-09-30', cert_note='材质认证有效，但尾程玻璃瓶碎裂客诉集中',
        fob=6.90, freight=1.80, duty=1.00,
        hist_impr=96000, hist_clicks=7200, hist_orders=720, hist_gmv=52800.0,
        hist_shipped=600, hist_returns=24, hist_damaged=36,  # 6.0% 破损率 (>4.5%), 净毛利率~23.58%(>=20%) -> 纯破损淘汰!
        demo_point='高硼硅玻璃透亮耐高温演示',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),
    dict(
        sku='PT-03G', name='玻璃恒温调奶壶1.5L（美规110V）', cat='喂养',
        quadrant='核心爆品', gift_type='礼盒组合装',
        site_price=36.90, live_price=31.80, plan_k_impr=8, weight_kg=1.55,
        us_total=240, us_safety=20, us_locked=15, in_transit=30, eta_date='2025-12-12',
        hz_stock=360, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC+FDA食品接触', cpc_id='CPC-BB-2025-038', cpsc_status='通过',
        fda_status='已备案', cert_exp='2026-08-31', cert_note='美规UL插头合格，但玻璃壶体尾程破损率5.4%且1.55kg尾程费$7.50压穿毛利',
        fob=9.20, freight=2.80, duty=1.50,
        hist_impr=88000, hist_clicks=6160, hist_orders=554, hist_gmv=44000.0,
        hist_shipped=500, hist_returns=25, hist_damaged=27,  # 5.4% 破损率 + 净毛利率<20% 双重淘汰!
        demo_point='45℃恒温数显冲奶实测',
        demo_actions=2, demo_contrast='强对比', demo_asset='完备',
    ),

    # TTUS-04 净毛利率 < 20.0% 淘汰（2款纯毛利穿底）
    dict(
        sku='FW-80', name='婴儿手口湿巾80抽（单包试用装）', cat='消耗品',
        quadrant='引流福利品', gift_type='刚需耗材无礼盒',
        site_price=7.90, live_price=6.80, plan_k_impr=10, weight_kg=0.35,
        us_total=620, us_safety=50, us_locked=30, in_transit=100, eta_date='2025-12-08',
        hz_stock=1200, fulfill_mode='美西本地仓', delivery_days=2,
        cert_req='CPC+FDA备案', cpc_id='CPC-BB-2025-017', cpsc_status='豁免',
        fda_status='已备案', cert_exp='2026-08-31', cert_note='单包客单$6.80叠加美西尾程$3.80严重倒挂，须改6连包组合',
        fob=0.95, freight=0.30, duty=0.15,
        hist_impr=90000, hist_clicks=7200, hist_orders=792, hist_gmv=36000.0,
        hist_shipped=760, hist_returns=15, hist_damaged=8,
        demo_point='单包随身湿巾擦拭测试',
        demo_actions=1, demo_contrast='中对比', demo_asset='完备',
    ),
    dict(
        sku='CM-90', name='护脊婴儿床垫90×190（大件标准款）', cat='家居',
        quadrant='圣诞礼品大件', gift_type='常规单品配贺卡',
        site_price=95.00, live_price=79.00, plan_k_impr=10, weight_kg=7.50,
        us_total=210, us_safety=20, us_locked=12, in_transit=40, eta_date='2025-12-14',
        hz_stock=280, fulfill_mode='美西本地仓', delivery_days=3,
        cert_req='CPC+CPSC 16 CFR 1241', cpc_id='CPC-BB-2025-046', cpsc_status='通过',
        fda_status='豁免', cert_exp='2026-10-31', cert_note='重货7.5kg触发$14.50尾程费叠加圣诞折价，净毛利率跌破20%',
        fob=24.00, freight=6.80, duty=3.80,
        hist_impr=68000, hist_clicks=3740, hist_orders=261, hist_gmv=30600.0,
        hist_shipped=250, hist_returns=8, hist_damaged=4,
        demo_point='床垫透气孔与护脊硬度按压展示',
        demo_actions=1, demo_contrast='中对比', demo_asset='完备',
    ),
]

assert len(SKUS) == 26, f'Expected 26 candidate SKUs, got {len(SKUS)}'


def last_mile_fee(weight_kg):
    for upper, fee, _ in LAST_MILE_TIERS:
        if weight_kg < upper:
            return fee, _
    return 14.50, '≥4.0kg'


def compute_sku(s):
    # 1. TTUS-01 库存与履约
    avail = s['us_total'] - s['us_safety'] - s['us_locked']
    t1_pass = (s['fulfill_mode'] == '美西本地仓' and s['delivery_days'] <= MAX_DELIVERY_DAYS and avail >= MIN_US_AVAIL_STOCK)
    if not t1_pass:
        if s['fulfill_mode'] != '美西本地仓' or s['delivery_days'] > MAX_DELIVERY_DAYS:
            t1_reason = f"非美西本地履约({s['fulfill_mode']},{s['delivery_days']}天>3天)"
        else:
            t1_reason = f"美西可用现货{avail}件<{MIN_US_AVAIL_STOCK}件"
    else:
        t1_reason = f"美西可用{avail}件(≥80)且{s['delivery_days']}日达"

    # 2. TTUS-02 美国母婴法规合规
    cert_valid_date = s['cert_exp'] >= CERT_MIN_EXPIRY
    cpsc_ok = s['cpsc_status'] in ('通过', '豁免')
    fda_ok = s['fda_status'] in ('已备案', '豁免')
    cpc_ok = bool(s['cpc_id']) and cert_valid_date
    t2_pass = cpc_ok and cpsc_ok and fda_ok
    if not t2_pass:
        bad = []
        if not cert_valid_date:
            bad.append(f"CPC过期({s['cert_exp']}<{CERT_MIN_EXPIRY})")
        if not cpsc_ok:
            bad.append(f"CPSC{s['cpsc_status']}")
        if not fda_ok:
            bad.append(f"FDA{s['fda_status']}")
        t2_reason = '、'.join(bad)
    else:
        t2_reason = f"CPC({s['cert_exp']}有效)+CPSC({s['cpsc_status']})+FDA({s['fda_status']})"

    # 3. TTUS-03 历史破损率与退货率
    return_rate = s['hist_returns'] / s['hist_shipped']
    damage_rate = s['hist_damaged'] / s['hist_shipped']
    t3_pass = damage_rate <= MAX_DAMAGE_RATE
    t3_reason = (f"破损率{damage_rate*100:.2f}%≤4.5%" if t3_pass
                 else f"破损率{damage_rate*100:.2f}%>4.5%({s['hist_damaged']}/{s['hist_shipped']})")

    # 4. TTUS-04 USD 净毛利率
    cogs = round(s['fob'] + s['freight'] + s['duty'], 2)
    plat_fee = round(s['live_price'] * PLATFORM_FEE_RATE, 2)
    creator_fee = round(s['live_price'] * CREATOR_FEE_RATE, 2)
    lm_fee, lm_tier = last_mile_fee(s['weight_kg'])
    loss_usd = round(s['live_price'] * return_rate * RETURN_LOSS_FACTOR + cogs * damage_rate, 2)
    net_margin_usd = round(s['live_price'] - cogs - plat_fee - creator_fee - lm_fee - loss_usd, 2)
    net_margin_pct = round(net_margin_usd / s['live_price'] * 100, 2)
    t4_pass = net_margin_pct >= MIN_NET_MARGIN_PCT
    t4_reason = (f"净毛利率{net_margin_pct:.2f}%≥20.0%" if t4_pass
                 else f"净毛利率{net_margin_pct:.2f}%<20.0%")

    # 硬门槛总结论
    veto_rules = []
    if not t1_pass:
        veto_rules.append('TTUS-01')
    if not t2_pass:
        veto_rules.append('TTUS-02')
    if not t3_pass:
        veto_rules.append('TTUS-03')
    if not t4_pass:
        veto_rules.append('TTUS-04')
    hard_pass = len(veto_rules) == 0

    # 历史直播 CVR & GPM
    hist_cvr = s['hist_orders'] / s['hist_clicks'] * 100
    hist_gpm = s['hist_gmv'] / (s['hist_impr'] / 1000.0)

    # 5. TTUS-05 四维评分（对所有SKU计算，但仅合格SKU参与入池排位）
    # D1 净毛利贡献 (35分 = 净毛利率20 + 单件净毛利额15)
    if net_margin_pct >= 35.0:
        d1a = 20
    elif net_margin_pct >= 30.0:
        d1a = 16
    elif net_margin_pct >= 25.0:
        d1a = 12
    else:
        d1a = 8

    if net_margin_usd >= 25.00:
        d1b = 15
    elif net_margin_usd >= 12.00:
        d1b = 12
    elif net_margin_usd >= 6.00:
        d1b = 8
    else:
        d1b = 4
    d1 = d1a + d1b

    # D2 镜头视觉演示度 (25分 = 动作数10 + 对比10 + 素材5)
    if s['demo_actions'] >= 3:
        d2a = 10
    elif s['demo_actions'] == 2:
        d2a = 7
    elif s['demo_actions'] == 1:
        d2a = 4
    else:
        d2a = 1
    d2b = {'强对比': 10, '中对比': 6, '弱对比': 2}[s['demo_contrast']]
    d2c = 5 if s['demo_asset'] == '完备' else 2
    d2 = d2a + d2b + d2c

    # D3 圣诞礼盒属性 (20分 = 礼盒形态12 + 送礼甜区8)
    d3a = {'圣诞限定礼盒装': 12, '礼盒组合装': 8, '常规单品配贺卡': 4, '刚需耗材无礼盒': 0}[s['gift_type']]
    p = s['live_price']
    if 19.00 <= p <= 69.99:
        d3b = 8
    elif 70.00 <= p <= 199.99:
        d3b = 5
    elif p < 19.00:
        d3b = 3
    else:
        d3b = 2
    d3 = d3a + d3b

    # D4 历史直播转化 (20分 = 历史CVR12 + 历史GPM8)
    if hist_cvr >= 12.0:
        d4a = 12
    elif hist_cvr >= 9.0:
        d4a = 9
    elif hist_cvr >= 6.0:
        d4a = 6
    else:
        d4a = 3

    if hist_gpm >= 800.0:
        d4b = 8
    elif hist_gpm >= 500.0:
        d4b = 6
    elif hist_gpm >= 300.0:
        d4b = 4
    else:
        d4b = 2
    d4 = d4a + d4b

    total_score = d1 + d2 + d3 + d4

    # TTUS-08 产出计算口径
    spot_gmv_cap = round(avail * s['live_price'], 2)
    xmas_factor = XMAS_GPM_FACTOR[s['gift_type']]
    exp_gpm = round(hist_gpm * xmas_factor, 2)
    exp_gmv = round(min(spot_gmv_cap, s['plan_k_impr'] * exp_gpm), 2)
    exp_net_usd = round(exp_gmv * (net_margin_pct / 100.0), 2)
    stock_capped = (s['plan_k_impr'] * exp_gpm) > spot_gmv_cap

    return dict(
        **s,
        avail=avail,
        t1_pass=t1_pass, t1_reason=t1_reason,
        t2_pass=t2_pass, t2_reason=t2_reason,
        return_rate=round(return_rate * 100, 2),
        damage_rate=round(damage_rate * 100, 2),
        t3_pass=t3_pass, t3_reason=t3_reason,
        cogs=cogs, plat_fee=plat_fee, creator_fee=creator_fee,
        lm_fee=lm_fee, lm_tier=lm_tier, loss_usd=loss_usd,
        net_margin_usd=net_margin_usd, net_margin_pct=net_margin_pct,
        t4_pass=t4_pass, t4_reason=t4_reason,
        veto_rules=veto_rules, hard_pass=hard_pass,
        hist_cvr=round(hist_cvr, 2), hist_gpm=round(hist_gpm, 2),
        d1a=d1a, d1b=d1b, d1=d1,
        d2a=d2a, d2b=d2b, d2c=d2c, d2=d2,
        d3a=d3a, d3b=d3b, d3=d3,
        d4a=d4a, d4b=d4b, d4=d4,
        total_score=total_score,
        spot_gmv_cap=spot_gmv_cap,
        xmas_factor=xmas_factor,
        exp_gpm=exp_gpm,
        exp_gmv=exp_gmv,
        exp_net_usd=exp_net_usd,
        stock_capped=stock_capped,
    )


COMPUTED = [compute_sku(s) for s in SKUS]
BY_SKU = {x['sku']: x for x in COMPUTED}
QUALIFIED = [x for x in COMPUTED if x['hard_pass']]
VETOED = [x for x in COMPUTED if not x['hard_pass']]

# 按 TTUS-05 综合分降序排位（同分按净毛利率降序、可用现货降序）
QUALIFIED_RANKED = sorted(
    QUALIFIED,
    key=lambda x: (-x['total_score'], -x['net_margin_pct'], -x['avail'], x['sku'])
)
for idx, x in enumerate(QUALIFIED_RANKED, 1):
    x['qual_rank'] = idx
    if idx <= 14:
        x['pool_status'] = '入池（主货盘）'
    else:
        x['pool_status'] = '淘汰（转合格替补池）'

for x in VETOED:
    x['qual_rank'] = None
    x['pool_status'] = '淘汰（硬门槛一票否决）'

IN_POOL = QUALIFIED_RANKED[:14]
BACKUP_POOL = QUALIFIED_RANKED[14:]
EXCLUDED_12 = BACKUP_POOL + VETOED

# 断言验证结构与约束
assert len(QUALIFIED) == 16, f'Expected 16 qualified, got {len(QUALIFIED)}'
assert len(VETOED) == 10, f'Expected 10 vetoed, got {len(VETOED)}'
assert len(IN_POOL) == 14, f'Expected 14 in pool, got {len(IN_POOL)}'
assert len(BACKUP_POOL) == 2, f'Expected 2 backups, got {len(BACKUP_POOL)}'
assert IN_POOL[-1]['total_score'] > BACKUP_POOL[0]['total_score'], (
    f"No clear cutoff gap: #14={IN_POOL[-1]['total_score']} vs #15={BACKUP_POOL[0]['total_score']}"
)

# 校验 TTUS-06 四象限配比与高毛利加购品门槛
QUAD_COUNTS = {}
for q in QUADRANT_TARGET:
    QUAD_COUNTS[q] = sum(1 for x in IN_POOL if x['quadrant'] == q)
    lo, hi, _ = QUADRANT_TARGET[q]
    assert lo <= QUAD_COUNTS[q] <= hi, f'Quadrant {q} count {QUAD_COUNTS[q]} out of [{lo}, {hi}]'

for x in IN_POOL:
    if x['quadrant'] == '高毛利加购品':
        assert x['net_margin_pct'] >= HIGH_MARGIN_ADDON_MIN_PCT, (
            f"{x['sku']} 高毛利加购品净毛利率 {x['net_margin_pct']}% < 28%"
        )

# 计算全盘 USD 产出（TTUS-08）
TOTAL_SPOT_GMV_CAP = round(sum(x['spot_gmv_cap'] for x in IN_POOL), 2)
TOTAL_PLAN_K_IMPR = sum(x['plan_k_impr'] for x in IN_POOL)
TOTAL_EXP_GMV = round(sum(x['exp_gmv'] for x in IN_POOL), 2)
TOTAL_EXP_NET_USD = round(sum(x['exp_net_usd'] for x in IN_POOL), 2)
WEIGHTED_EXP_GPM = round(TOTAL_EXP_GMV / TOTAL_PLAN_K_IMPR, 2)
WEIGHTED_NET_MARGIN_PCT = round(TOTAL_EXP_NET_USD / TOTAL_EXP_GMV * 100, 2)
STOCK_WARN_SKUS = [x for x in IN_POOL if x['avail'] < STOCK_WARNING_THRESHOLD]

# 替补映射
BACKUP_PLAN = {
    'SW-01': f"现货{BY_SKU['SW-01']['avail']}件(<150预警)，圣诞售罄时由合格替补 #15 BS-4P(核心爆品，可用{BY_SKU['BS-4P']['avail']}件，净毛利率{BY_SKU['BS-4P']['net_margin_pct']:.2f}%) 顶替坑位",
    'HT-01': f"现货{BY_SKU['HT-01']['avail']}件(<150预警)，圣诞售罄时由合格替补 #16 MP-60-2P(高毛利加购品，可用{BY_SKU['MP-60-2P']['avail']}件，净毛利率{BY_SKU['MP-60-2P']['net_margin_pct']:.2f}%) 顶替坑位",
    'BB-1000': f"现货{BY_SKU['BB-1000']['avail']}件(<150预警)，大件礼盒限量{BY_SKU['BB-1000']['avail']}台秒杀不补小件，售罄后将直播时长导流至同象限 CS-200({BY_SKU['CS-200']['avail']}件)",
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
# 生成 5 份原始输入附件（不预泄最终判定答案）
# ============================================================
def generate_attachments():
    # ---------- 附件01_TikTok圣诞候选货盘与价格表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r1 = []
    for s in SKUS:
        disc = round(s['live_price'] / s['site_price'] * 10, 1)
        r1.append([
            s['sku'], s['name'], s['cat'], s['quadrant'], s['gift_type'],
            s['site_price'], s['live_price'], f'{disc:.1f}折', s['plan_k_impr'],
            s['weight_kg'], '待筛选'
        ])
    write_table(
        wb, '候选SKU主表',
        f'棉朵BloomBaby TikTok Shop US 圣诞季直播候选货盘清单（26款，锚点{ANCHOR_DATE}）',
        ['SKU编码', '商品名称', '一级类目', '拟归属四象限', '圣诞礼盒属性',
         '站内日常价(USD)', '圣诞直播折后价(USD)', '折扣力度', '圣诞规划曝光(千次)',
         '单件计费重量(kg)', '当前状态'],
        r1, [14, 34, 10, 14, 16, 15, 16, 10, 16, 16, 10]
    )
    write_table(
        wb, '场次档期与象限说明',
        'TikTok Shop US 圣诞季直播排期与货盘结构规划说明',
        ['配置项', '内容口径'],
        [
            ['品牌与平台', '棉朵BloomBaby · TikTok Shop US（纯USD美元口径，不涉及国内CNY或价保）'],
            ['数据锚点日期', f'{ANCHOR_DATE}（距离圣诞直播开播尚余14天海/陆仓调拨与排品锁库时间）'],
            ['圣诞直播档期', f'{CAMPAIGN_WINDOW}（连续11天达人联播+品牌自播圣诞礼物冲刺专场）'],
            ['筛选目标规模', '从26款候选SKU中严格按TTUS-01~08精选14款入主货盘，另设合格替补池'],
            ['四象限结构', '引流福利品(2–3款) / 核心爆品(4–5款) / 圣诞礼品大件(3–4款) / 高毛利加购品(3–4款)'],
            ['圣诞规划曝光', '为全盘联播排期预先分配的每款千次曝光预算，用于TTUS-08核算预期GMV与加权GPM'],
        ], [18, 92]
    )
    wb.save(os.path.join(ATT, '附件01_TikTok圣诞候选货盘与价格表.xlsx'))

    # ---------- 附件02_美西海外仓与FBA库存及合规证照表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r2_inv = []
    for s in SKUS:
        r2_inv.append([
            s['sku'], s['name'], s['us_total'], s['us_safety'], s['us_locked'],
            s['in_transit'], s['eta_date'], s['hz_stock'], s['fulfill_mode'], s['delivery_days']
        ])
    write_table(
        wb, '分仓库存与履约明细',
        f'美西海外仓/FBA MCF库存快照与履约时效明细（截至{ANCHOR_DATE}）',
        ['SKU编码', '商品名称', '美西总库存(件)', '安全预留(件)', '已锁预占(件)',
         '海运在途(件)', '在途预计到仓日', '杭州国内仓(件)', '默认履约模式', '预计派送天数'],
        r2_inv, [14, 34, 14, 12, 12, 12, 14, 14, 14, 14]
    )
    r2_cert = []
    for s in SKUS:
        r2_cert.append([
            s['sku'], s['name'], s['cert_req'], s['cpc_id'],
            s['cpsc_status'], s['fda_status'], s['cert_exp'], s['cert_note']
        ])
    write_table(
        wb, '美国母婴合规证照台账',
        f'美国站CPC/CPSC/FDA母婴合规证照核验明细（核验基准{ANCHOR_DATE}）',
        ['SKU编码', '商品名称', '类目要求证照', 'CPC证书编号',
         'CPSC安全测试', 'FDA备案状态', '证书有效期截止', '质检与合规备注'],
        r2_cert, [14, 34, 20, 18, 14, 14, 14, 52]
    )
    wb.save(os.path.join(ATT, '附件02_美西海外仓与FBA库存及合规证照表.xlsx'))

    # ---------- 附件03_跨境到岸COGS与USD费用明细表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r3_cost = []
    for s in SKUS:
        r3_cost.append([
            s['sku'], s['name'], s['fob'], s['freight'], s['duty'],
            s['weight_kg'], '按TTUS-04阶梯查表', f'{PLATFORM_FEE_RATE*100:.1f}%',
            f'{CREATOR_FEE_RATE*100:.1f}%', s['cert_note'] if '毛利' in s['cert_note'] or '玻璃' in s['cert_note'] else '标准跨境成本口径'
        ])
    write_table(
        wb, '到岸COGS与费用参数明细',
        '26候选SKU采购头程关税成本与TT-US佣金参数明细（USD）',
        ['SKU编码', '商品名称', 'FOB采购成本(USD)', '跨境头程运费(USD)', '美国进口关税(USD)',
         '计费重量(kg)', '美西尾程口径', '平台佣金率', '达人分佣率', '成本备注'],
        r3_cost, [14, 34, 16, 16, 16, 14, 18, 12, 12, 42]
    )
    write_table(
        wb, '美西尾程阶梯费率表',
        '2025 Q4美西海外仓/FBA MCF单件尾程派送费率表（USD）',
        ['计费重量区间', '单件尾程派送费(USD)', '承运渠道说明'],
        [
            ['< 0.5 kg', 3.80, 'USPS Ground Advantage / 轻小件包'],
            ['[0.5, 1.5) kg', 4.90, 'UPS SurePost / FBA MCF 标准小包'],
            ['[1.5, 4.0) kg', 7.50, 'UPS Ground 标准中件'],
            ['≥ 4.0 kg', 14.50, 'UPS Ground 大件超重附加费口径'],
        ], [18, 20, 48]
    )
    wb.save(os.path.join(ATT, '附件03_跨境到岸COGS与USD费用明细表.xlsx'))

    # ---------- 附件04_历史直播表现与视觉演示评估表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r4_hist = []
    for s in SKUS:
        r4_hist.append([
            s['sku'], s['name'], s['hist_impr'], s['hist_clicks'], s['hist_orders'],
            s['hist_gmv'], s['hist_shipped'], s['hist_returns'], s['hist_damaged']
        ])
    write_table(
        wb, '近90天TTUS直播与退损明细',
        f'近90天TikTok Shop US直播转化与发货退损原始明细（{HIST_WINDOW}）',
        ['SKU编码', '商品名称', '直播曝光次数', '商品卡点击次数', '历史直播订单数',
         '历史直播GMV(USD)', '近90天总发货件数', '退货件数', '破损件数'],
        r4_hist, [14, 34, 14, 14, 14, 16, 16, 10, 10]
    )
    r4_demo = []
    for s in SKUS:
        r4_demo.append([
            s['sku'], s['name'], s['demo_point'],
            s['demo_actions'], s['demo_contrast'], s['demo_asset']
        ])
    write_table(
        wb, '镜头视觉演示度评估明细',
        '直播间镜头视觉演示度客观评估明细（对应TTUS-05 D2维度）',
        ['SKU编码', '商品名称', '直播核心演示点', '可演示强动作数(个)',
         '前后对比可视化程度', '英文实拍演示素材'],
        r4_demo, [14, 34, 48, 18, 20, 18]
    )
    wb.save(os.path.join(ATT, '附件04_历史直播表现与视觉演示评估表.xlsx'))

    # ---------- 附件05_TikTokUS圣诞选品规则与评分口径.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['TTUS-01', '本地履约与美西现货门槛',
         f'美西可用现货库存 = 美西总库存 - 安全预留 - 已锁预占（海运在途不计入）。须同时满足：①默认履约模式=美西本地仓且预计派送天数≤{MAX_DELIVERY_DAYS}天（禁杭州直邮/空派>7天）；②美西可用现货≥{MIN_US_AVAIL_STOCK}件。任一不满足一票淘汰。',
         '保障12-15~25圣诞节前签收'],
        ['TTUS-02', '美国母婴法规合规红线',
         f'须同时满足：①具备有效CPC证书编号且有效期截止≥{CERT_MIN_EXPIRY}（覆盖圣诞档期及售后窗口）；②CPSC安全测试状态为「通过」或「豁免」；③FDA备案状态为「已备案」或「豁免」。缺证、过期或测试未通过一票淘汰。',
         '美国母婴消费品法强制红线'],
        ['TTUS-03', '历史破损率上限门槛',
         '近90天历史破损率 = 破损件数 ÷ 近90天总发货件数 × 100%。凡历史破损率 > 4.5% 直接一票淘汰。',
         '防玻璃/重货尾程破损侵蚀评价与利润'],
        ['TTUS-04', '跨境直播USD净毛利率底线',
         '到岸COGS=round(FOB+头程+关税,2)；平台佣金=round(直播USD折后价×5.0%,2)；达人分佣=round(直播USD折后价×15.0%,2)；美西尾程按计费重量查表(<0.5:$3.80 / [0.5,1.5):$4.90 / [1.5,4.0):$7.50 / ≥4.0:$14.50)；预期退货破损损耗=round(直播USD折后价×历史退货率×0.50 + 到岸COGS×历史破损率,2)；净毛利($)=round(直播USD折后价-到岸COGS-平台佣金-达人分佣-尾程-损耗,2)；净毛利率(%)=round(净毛利÷直播USD折后价×100,2)。凡净毛利率 < 20.0% 强制淘汰。',
         '逐项保留2位小数后再相减，纯USD口径'],
        ['TTUS-05', '合格SKU四维综合评分',
         '仅对通过TTUS-01~04全部硬门槛的合格SKU打分（满分100）：D1净毛利贡献35（净毛利率20+单件毛利额15）+ D2镜头视觉演示度25（强动作数10+前后对比10+英文素材5）+ D3圣诞礼盒属性20（礼盒形态12+送礼价格甜区8）+ D4历史直播转化20（历史CVR12+历史GPM8）。同分依次按净毛利率降序、美西可用现货降序排位。',
         '选出Top 14入主货盘'],
        ['TTUS-06', '入池14款与四象限配比校验',
         '按TTUS-05排名取Top 14入池，并校验四象限结构：引流福利品2–3款、核心爆品4–5款、圣诞礼品大件3–4款、高毛利加购品3–4款（且高毛利加购品单品净毛利率须≥28.0%）；全盘加权预期净毛利率目标≥24.0%。',
         '兼顾流量拉新、GMV冲刺与利润护城河'],
        ['TTUS-07', '替补池与低库存预警机制',
         f'通过硬门槛但排名#15及以后的合格SKU转入「合格替补池」。入池14款中凡美西可用现货 < {STOCK_WARNING_THRESHOLD} 件者标记「库存预警」，须绑定同象限合格替补或采取限量秒杀不补货策略。',
         '防圣诞高峰断货开天窗'],
        ['TTUS-08', '全盘USD预期产出核算口径',
         '单品现货支持GMV上限($)=round(美西可用现货×直播USD折后价,2)；单品圣诞预期GPM($)=round(历史GPM×圣诞场景GPM修正系数,2)（圣诞限定礼盒1.25/礼盒组合1.15/单品配贺卡1.05/无礼盒1.00）；单品圣诞预期GMV($)=round(min(现货支持GMV上限, 圣诞规划曝光千次×预期GPM),2)；单品预期净毛利($)=round(预期GMV×净毛利率%,2)；全盘加权预期GPM($)=∑预期GMV÷∑规划曝光千次；全盘加权净毛利率(%)=∑预期净毛利÷∑预期GMV×100%。',
         '加权口径统一按预期GMV与规划曝光口径复算'],
    ]
    write_table(
        wb, '选品规则总表',
        '棉朵BloomBaby TikTok Shop US 圣诞季直播选品规则 TTUS-01~08',
        ['规则编号', '规则名称', '公式、阈值与判定口径', '业务意图'],
        rules, [12, 24, 108, 28]
    )
    bins = [
        ['D1净毛利贡献(35)', 'D1a 净毛利率', '≥35.0%', 20, 'TTUS-04算出之净毛利率'],
        ['D1净毛利贡献(35)', 'D1a 净毛利率', '[30.0%,35.0%)', 16, '同上'],
        ['D1净毛利贡献(35)', 'D1a 净毛利率', '[25.0%,30.0%)', 12, '同上'],
        ['D1净毛利贡献(35)', 'D1a 净毛利率', '[20.0%,25.0%)', 8, '同上'],
        ['D1净毛利贡献(35)', 'D1b 单件净毛利额', '≥$25.00', 15, 'TTUS-04算出之单件净毛利($)'],
        ['D1净毛利贡献(35)', 'D1b 单件净毛利额', '[$12.00,$25.00)', 12, '同上'],
        ['D1净毛利贡献(35)', 'D1b 单件净毛利额', '[$6.00,$12.00)', 8, '同上'],
        ['D1净毛利贡献(35)', 'D1b 单件净毛利额', '<$6.00', 4, '同上'],
        ['D2视觉演示度(25)', 'D2a 可演示强动作数', '≥3个', 10, '附件04可演示强动作数'],
        ['D2视觉演示度(25)', 'D2a 可演示强动作数', '2个', 7, '同上'],
        ['D2视觉演示度(25)', 'D2a 可演示强动作数', '1个', 4, '同上'],
        ['D2视觉演示度(25)', 'D2a 可演示强动作数', '0个', 1, '同上'],
        ['D2视觉演示度(25)', 'D2b 前后对比可视化', '强对比', 10, '吸水/防漏/秒折/温显等可视化对比'],
        ['D2视觉演示度(25)', 'D2b 前后对比可视化', '中对比', 6, '同上'],
        ['D2视觉演示度(25)', 'D2b 前后对比可视化', '弱对比', 2, '同上'],
        ['D2视觉演示度(25)', 'D2c 英文实拍素材', '完备', 5, '达人切片/短视频B-roll素材'],
        ['D2视觉演示度(25)', 'D2c 英文实拍素材', '缺演示视频', 2, '同上'],
        ['D3圣诞礼盒属性(20)', 'D3a 圣诞礼盒形态', '圣诞限定礼盒装', 12, '附件01礼盒属性'],
        ['D3圣诞礼盒属性(20)', 'D3a 圣诞礼盒形态', '礼盒组合装', 8, '同上'],
        ['D3圣诞礼盒属性(20)', 'D3a 圣诞礼盒形态', '常规单品配贺卡', 4, '同上'],
        ['D3圣诞礼盒属性(20)', 'D3a 圣诞礼盒形态', '刚需耗材无礼盒', 0, '同上'],
        ['D3圣诞礼盒属性(20)', 'D3b 送礼价格甜区', '[$19.00,$69.99]', 8, '北美圣诞送礼高转化价格甜区'],
        ['D3圣诞礼盒属性(20)', 'D3b 送礼价格甜区', '[$70.00,$199.99]', 5, '亲友大件礼'],
        ['D3圣诞礼盒属性(20)', 'D3b 送礼价格甜区', '<$19.00', 3, '凑单引流小件'],
        ['D3圣诞礼盒属性(20)', 'D3b 送礼价格甜区', '≥$200.00', 2, '超高客单'],
        ['D4历史直播转化(20)', 'D4a 历史CVR', '≥12.0%', 12, '历史直播订单数÷商品卡点击次数'],
        ['D4历史直播转化(20)', 'D4a 历史CVR', '[9.0%,12.0%)', 9, '同上'],
        ['D4历史直播转化(20)', 'D4a 历史CVR', '[6.0%,9.0%)', 6, '同上'],
        ['D4历史直播转化(20)', 'D4a 历史CVR', '<6.0%', 3, '同上'],
        ['D4历史直播转化(20)', 'D4b 历史GPM', '≥$800.00', 8, '历史直播GMV÷(直播曝光次数÷1000)'],
        ['D4历史直播转化(20)', 'D4b 历史GPM', '[$500.00,$800.00)', 6, '同上'],
        ['D4历史直播转化(20)', 'D4b 历史GPM', '[$300.00,$500.00)', 4, '同上'],
        ['D4历史直播转化(20)', 'D4b 历史GPM', '<$300.00', 2, '同上'],
    ]
    write_table(
        wb, '四维评分分档取值表',
        'TTUS-05 合格SKU四维综合评分分档速查表（满分100）',
        ['评分维度', '子项', '分档区间', '得分', '数据来源'],
        bins, [18, 20, 20, 8, 44]
    )
    write_table(
        wb, '四象限配比与系数表',
        '圣诞直播四象限结构约束与场景GPM系数（TTUS-06/08）',
        ['类别', '项', '标准值/区间', '说明'],
        [
            ['四象限配比(14款)', '引流福利品', '2–3款', '低价高转化引流入口'],
            ['四象限配比(14款)', '核心爆品', '4–5款', '强演示高复购主力走量品'],
            ['四象限配比(14款)', '圣诞礼品大件', '3–4款', '圣诞主题礼盒/大件出行礼'],
            ['四象限配比(14款)', '高毛利加购品', '3–4款', '单品净毛利率必须≥28.0%'],
            ['圣诞GPM修正系数', '圣诞限定礼盒装', '1.25', '圣诞礼盒送礼点击与转化加成'],
            ['圣诞GPM修正系数', '礼盒组合装', '1.15', '多件组货客单与转化加成'],
            ['圣诞GPM修正系数', '常规单品配贺卡', '1.05', '基础节日贺卡加成'],
            ['圣诞GPM修正系数', '刚需耗材无礼盒', '1.00', '维持原历史GPM基准'],
            ['整体盘面阈值', '全盘加权净毛利率', '≥24.0%', '保证圣诞推广佣金后健康盈利'],
            ['库存预警阈值', '美西可用现货预警线', '<150件', '入池后须配同象限替补或限量锁库'],
        ], [20, 20, 18, 52]
    )
    write_table(
        wb, '交付台账字段字典',
        '《TikTok_Shop_US圣诞季直播货盘筛选与审计台账》结构规范',
        ['工作表', '必填要素', '血缘来源'],
        [
            ['货盘筛选总览', '26款逐SKU综合判定、硬门槛状态、净毛利率、评分与入池/替补/淘汰结论', '附件01~05'],
            ['硬门槛审计明细', 'TTUS-01可用现货、TTUS-02证照、TTUS-03破损率、TTUS-04 USD费用拆解与净毛利率', '附件02/03/04/05'],
            ['合格SKU综合评分表', '16款合格SKU四维逐项得分、总分排名与Top14/替补分界', '附件01/04/05'],
            ['入池14款结构与产出核算', '14款现货上限GMV、规划曝光、预期GPM/GMV/净毛利、四象限配比校验', '附件01/02/04/05'],
            ['淘汰与替补方案清单', '12款未入主池原因（10硬否决+2评分转替补）及预警SKU替补映射', '附件02/03/04/05'],
            ['口径与规则说明', 'TTUS-01~08公式口径与数据血缘说明', '附件05'],
        ], [24, 62, 20]
    )
    wb.save(os.path.join(ATT, '附件05_TikTokUS圣诞选品规则与评分口径.xlsx'))


# ============================================================
# 生成交付物：TikTok_Shop_US圣诞季直播货盘筛选与审计台账.xlsx (6 sheet)
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 货盘筛选总览 (26行)
    s1_rows = []
    for x in COMPUTED:
        veto_str = '通过' if x['hard_pass'] else '淘汰(' + '+'.join(x['veto_rules']) + ')'
        rank_str = f"#{x['qual_rank']}" if x['qual_rank'] else '-'
        score_str = x['total_score'] if x['hard_pass'] else '-'
        if x['pool_status'] == '入池（主货盘）':
            note = '入选圣诞14款主货盘' + ('（低库存预警）' if x['avail'] < STOCK_WARNING_THRESHOLD else '')
        elif x['pool_status'] == '淘汰（转合格替补池）':
            note = f"合格第{x['qual_rank']}名，评分略低于#14，转入合格替补池"
        else:
            reasons = []
            if not x['t1_pass']:
                reasons.append(x['t1_reason'])
            if not x['t2_pass']:
                reasons.append(x['t2_reason'])
            if not x['t3_pass']:
                reasons.append(x['t3_reason'])
            if not x['t4_pass']:
                reasons.append(x['t4_reason'])
            note = '；'.join(reasons)
        s1_rows.append([
            x['sku'], x['name'], x['quadrant'], x['avail'],
            x['t2_reason'] if not x['t2_pass'] else '合规有效',
            f"{x['damage_rate']:.2f}%", x['live_price'], x['net_margin_usd'],
            f"{x['net_margin_pct']:.2f}%", veto_str, score_str, rank_str,
            x['pool_status'], note
        ])
    write_table(
        wb, '货盘筛选总览',
        f'TikTok Shop US 圣诞季直播货盘筛选总览（26候选→14入池+2替补+10硬淘汰，锚点{ANCHOR_DATE}）',
        ['SKU编码', '商品名称', '四象限', '美西可用现货', '合规结论', '历史破损率',
         '直播USD价', '单件净毛利($)', '净毛利率', '硬门槛结论', '综合评分',
         '合格排位', '最终归属', '核心判定依据'],
        s1_rows, [12, 30, 14, 12, 22, 12, 12, 13, 11, 20, 10, 10, 18, 44]
    )

    # Sheet 2: 硬门槛审计明细 (26行)
    s2_rows = []
    for x in COMPUTED:
        s2_rows.append([
            x['sku'], x['name'],
            x['us_total'], x['us_safety'], x['us_locked'], x['avail'],
            x['fulfill_mode'], x['delivery_days'], '通过' if x['t1_pass'] else '淘汰',
            x['cert_exp'], x['cpsc_status'], x['fda_status'], '通过' if x['t2_pass'] else '淘汰',
            f"{x['damage_rate']:.2f}%", f"{x['return_rate']:.2f}%", '通过' if x['t3_pass'] else '淘汰',
            x['live_price'], x['cogs'], x['plat_fee'], x['creator_fee'],
            x['lm_fee'], x['loss_usd'], x['net_margin_usd'], f"{x['net_margin_pct']:.2f}%",
            '通过' if x['t4_pass'] else '淘汰',
            '全部通过' if x['hard_pass'] else '淘汰(' + '+'.join(x['veto_rules']) + ')'
        ])
    write_table(
        wb, '硬门槛审计明细',
        '四重一票否决硬门槛逐品可审计复算明细（TTUS-01~04，纯USD口径）',
        ['SKU编码', '商品名称', '美西总库存', '安全预留', '已锁预占', '美西可用现货',
         '履约模式', '派送天', 'TTUS-01', '证照到期日', 'CPSC', 'FDA', 'TTUS-02',
         '破损率', '退货率', 'TTUS-03', '直播USD价', '到岸COGS', '平台5%',
         '达人15%', '尾程费', '退损预提', '净毛利($)', '净毛利率', 'TTUS-04', '硬门槛总结论'],
        s2_rows, [12, 28, 11, 10, 10, 12, 13, 8, 9, 12, 9, 9, 9, 9, 9, 9, 11, 11, 10, 10, 10, 10, 11, 11, 9, 20]
    )

    # Sheet 3: 合格SKU综合评分表 (16行)
    s3_rows = []
    for x in QUALIFIED_RANKED:
        s3_rows.append([
            x['qual_rank'], x['sku'], x['name'], x['quadrant'],
            f"{x['net_margin_pct']:.2f}%", x['net_margin_usd'], x['d1a'], x['d1b'], x['d1'],
            x['demo_actions'], x['demo_contrast'], x['demo_asset'], x['d2a'], x['d2b'], x['d2c'], x['d2'],
            x['gift_type'], x['live_price'], x['d3a'], x['d3b'], x['d3'],
            f"{x['hist_cvr']:.2f}%", f"{x['hist_gpm']:.2f}", x['d4a'], x['d4b'], x['d4'],
            x['total_score'], x['pool_status']
        ])
    write_table(
        wb, '合格SKU综合评分表',
        '16款合格SKU四维综合评分与Top 14入池排序（依据TTUS-05）',
        ['排位', 'SKU编码', '商品名称', '四象限',
         '净毛利率', '单件毛利($)', 'D1a利率分', 'D1b毛利分', 'D1小计(35)',
         '强动作数', '对比度', '素材', 'D2a动作分', 'D2b对比分', 'D2c素材分', 'D2小计(25)',
         '礼盒形态', '直播USD价', 'D3a礼盒分', 'D3b甜区分', 'D3小计(20)',
         '历史CVR', '历史GPM($)', 'D4a转化分', 'D4bGPM分', 'D4小计(20)',
         '总分(100)', '入池结论'],
        s3_rows, [6, 12, 28, 13, 10, 11, 10, 10, 11, 9, 9, 10, 10, 10, 10, 11, 16, 11, 10, 10, 11, 10, 11, 10, 10, 11, 10, 18]
    )

    # Sheet 4: 入池14款结构与产出核算
    s4_rows = []
    for x in IN_POOL:
        warn_flag = ('预警：' + BACKUP_PLAN[x['sku']]) if x['sku'] in BACKUP_PLAN else '库存充足(≥150)'
        s4_rows.append([
            x['qual_rank'], x['sku'], x['name'], x['quadrant'], x['avail'],
            x['live_price'], x['spot_gmv_cap'], x['plan_k_impr'],
            f"{x['hist_gpm']:.2f}", x['xmas_factor'], x['exp_gpm'],
            '是(受现货上限约束)' if x['stock_capped'] else '否',
            x['exp_gmv'], f"{x['net_margin_pct']:.2f}%", x['exp_net_usd'], warn_flag
        ])
    s4_rows.append([
        '-', 'TOTAL-14', '入池14款全盘汇总（TTUS-08加权口径）', '全四象限',
        sum(x['avail'] for x in IN_POOL), '-', TOTAL_SPOT_GMV_CAP, TOTAL_PLAN_K_IMPR,
        '-', '-', WEIGHTED_EXP_GPM,
        f"{sum(1 for x in IN_POOL if x['stock_capped'])}款受限",
        TOTAL_EXP_GMV, f"{WEIGHTED_NET_MARGIN_PCT:.2f}%", TOTAL_EXP_NET_USD,
        f"共{len(STOCK_WARN_SKUS)}款低库存预警(<150件)"
    ])
    # 追加象限配比校验子表行
    s4_rows.append(['', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
    s4_rows.append(['象限校验', '四象限名称', '目标款数区间', '实际入池款数', '占14款比例',
                    '现货支持GMV上限($)', '规划曝光(千次)', '预期GMV($)', '加权GPM($)',
                    '预期净毛利($)', '象限净毛利率', '校验结果', '', '', '', ''])
    for q, (lo, hi, rng_txt) in QUADRANT_TARGET.items():
        q_items = [x for x in IN_POOL if x['quadrant'] == q]
        q_cnt = len(q_items)
        q_cap = round(sum(x['spot_gmv_cap'] for x in q_items), 2)
        q_k = sum(x['plan_k_impr'] for x in q_items)
        q_gmv = round(sum(x['exp_gmv'] for x in q_items), 2)
        q_net = round(sum(x['exp_net_usd'] for x in q_items), 2)
        q_gpm = round(q_gmv / q_k, 2)
        q_m = round(q_net / q_gmv * 100, 2)
        s4_rows.append([
            'TTUS-06', q, rng_txt, q_cnt, f"{q_cnt/14*100:.1f}%",
            q_cap, q_k, q_gmv, q_gpm, q_net, f"{q_m:.2f}%", '达标', '', '', '', ''
        ])
    write_table(
        wb, '入池14款结构与产出核算',
        '入池14款圣诞产出核算与TTUS-06四象限配比校验（纯USD口径）',
        ['排位', 'SKU编码', '商品名称', '四象限', '美西可用现货', '直播USD价',
         '现货支持GMV上限($)', '规划曝光(千次)', '历史GPM($)', '圣诞系数',
         '预期GPM($)', '是否受库存上限约束', '圣诞预期GMV($)', '单品净毛利率',
         '预期净毛利额($)', '库存预警与替补预案'],
        s4_rows, [8, 12, 30, 14, 13, 11, 18, 14, 12, 10, 12, 18, 16, 12, 16, 48]
    )

    # Sheet 5: 淘汰与替补方案清单 (12行)
    s5_rows = []
    for x in EXCLUDED_12:
        if x['hard_pass']:
            etype = f"评分竞争淘汰（合格第{x['qual_rank']}名，得分{x['total_score']}）"
            reason = f"通过TTUS-01~04全部硬门槛（净毛利率{x['net_margin_pct']:.2f}%、可用现货{x['avail']}件），但因礼盒与视觉演示分偏低未能进Top 14"
            if x['sku'] == 'BS-4P':
                plan = '编入合格替补池1号：当SW-01(105件)售罄时立即接替核心爆品坑位'
            else:
                plan = '编入合格替补池2号：当HT-01(112件)售罄时立即接替高毛利加购品坑位'
        else:
            etype = '硬门槛一票否决（' + '+'.join(x['veto_rules']) + '）'
            parts = []
            if not x['t1_pass']:
                parts.append(x['t1_reason'])
            if not x['t2_pass']:
                parts.append(x['t2_reason'])
            if not x['t3_pass']:
                parts.append(x['t3_reason'])
            if not x['t4_pass']:
                parts.append(x['t4_reason'])
            reason = '；'.join(parts)
            if 'TTUS-01' in x['veto_rules']:
                plan = '禁止带入圣诞主盘；待海运在途到仓或空派补足美西≥80件后转入年货节再审'
            elif 'TTUS-02' in x['veto_rules']:
                plan = '合规红线一票锁定下架，须补齐有效期≥2025-12-31的CPC/CPSC/FDA认证后方能重申'
            elif 'TTUS-03' in x['veto_rules']:
                plan = '加严珍珠棉气泡柱防摔包装测试使破损率压降至≤4.5%后，或改推PPSU安全替代款(BF-250-Set)'
            else:
                plan = '单品尾程倒挂/重货压穿毛利，须改多连包组合装（如FW-80-6P）或上调直播售价至净毛利率≥20.0%'
        s5_rows.append([
            x['sku'], x['name'], x['quadrant'], etype,
            x['avail'], f"{x['damage_rate']:.2f}%", f"{x['net_margin_pct']:.2f}%",
            reason, plan
        ])
    write_table(
        wb, '淘汰与替补方案清单',
        '12款未入选主池SKU明细（10款硬门槛淘汰 + 2款合格替补池）及整改替补方案',
        ['SKU编码', '商品名称', '四象限', '淘汰/归属分类', '美西可用现货',
         '破损率', '净毛利率', '具体淘汰原因', '替补或整改复核方案'],
        s5_rows, [12, 30, 14, 24, 13, 10, 11, 48, 52]
    )

    # Sheet 6: 口径与规则说明
    s6_rows = [
        ['评估锚点与档期', f'数据锚点 {ANCHOR_DATE}，目标档期 TikTok Shop US 圣诞季 {CAMPAIGN_WINDOW}（11天），纯USD美元口径', '附件01/05'],
        ['TTUS-01 美西可用现货', '可用现货 = 美西总库存 - 安全预留 - 已锁预占（海运在途不计入）；须美西本地仓≤3天达且可用现货≥80件', '附件02/05'],
        ['TTUS-02 合规红线', f'须有效CPC编号且到期日≥{CERT_MIN_EXPIRY}、CPSC通过或豁免、FDA已备案或豁免', '附件02/05'],
        ['TTUS-03 破损率上限', '历史破损率 = 近90天破损件数 ÷ 总发货件数，须≤4.5%', '附件04/05'],
        ['TTUS-04 USD净毛利公式', '净毛利($) = 直播折后价 - 到岸COGS(FOB+头程+关税) - 平台5% - 达人15% - 尾程费 - 预期退损(折后价×退货率×0.50 + 到岸COGS×破损率)；净毛利率≥20.0%', '附件03/04/05'],
        ['TTUS-05 综合评分', '仅16款合格SKU参评：D1净毛利35 + D2视觉演示25 + D3圣诞礼盒20 + D4历史转化20 = 100分，取Top 14入池', '附件01/04/05'],
        ['TTUS-06 四象限配比', '引流福利2–3 / 核心爆品4–5 / 圣诞礼品大件3–4 / 高毛利加购3–4（且≥28.0%），全盘加权净毛利率≥24.0%', '附件05'],
        ['TTUS-07 替补与预警', '#15 BS-4P 与 #16 MP-60-2P 进入合格替补池；入池SKU可用现货<150件标预警并绑定替补或限量策略', '附件02/05'],
        ['TTUS-08 产出加权口径', '预期GMV = min(现货支持GMV上限, 规划曝光千次×历史GPM×圣诞系数)；加权GPM=∑预期GMV÷∑规划曝光千次；加权净毛利率=∑预期净毛利÷∑预期GMV', '附件01/04/05'],
        ['数据血缘边界', '本题仅针对TikTok Shop US圣诞季跨境USD选品，不含国内抖音/天猫CNY日播或30天价保对冲口径', '本台账'],
    ]
    write_table(
        wb, '口径与规则说明',
        'TikTok Shop US 圣诞季货盘筛选口径与数据血缘说明',
        ['口径项', '公式/定义', '依据来源'],
        s6_rows, [22, 92, 18]
    )

    wb.save(os.path.join(DEL, 'TikTok_Shop_US圣诞季直播货盘筛选与审计台账.xlsx'))


def build_stats():
    quad_stats = {}
    for q in QUADRANT_TARGET:
        items = [x for x in IN_POOL if x['quadrant'] == q]
        q_gmv = round(sum(x['exp_gmv'] for x in items), 2)
        q_net = round(sum(x['exp_net_usd'] for x in items), 2)
        q_k = sum(x['plan_k_impr'] for x in items)
        quad_stats[q] = dict(
            count=len(items),
            skus=[x['sku'] for x in items],
            spot_gmv_cap=round(sum(x['spot_gmv_cap'] for x in items), 2),
            plan_k_impr=q_k,
            exp_gmv=q_gmv,
            exp_net_usd=q_net,
            weighted_gpm=round(q_gmv / q_k, 2),
            weighted_margin_pct=round(q_net / q_gmv * 100, 2),
        )

    veto_breakdown = {
        'TTUS-01': [x['sku'] for x in VETOED if not x['t1_pass']],
        'TTUS-02': [x['sku'] for x in VETOED if not x['t2_pass']],
        'TTUS-03': [x['sku'] for x in VETOED if not x['t3_pass']],
        'TTUS-04': [x['sku'] for x in VETOED if not x['t4_pass']],
    }

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby TikTok Shop US 圣诞季跨境直播货盘筛选',
        anchor_date=ANCHOR_DATE,
        campaign_window=CAMPAIGN_WINDOW,
        currency='USD',
        counts=dict(
            candidates=len(SKUS),
            hard_pass=len(QUALIFIED),
            hard_vetoed=len(VETOED),
            in_pool=len(IN_POOL),
            backup_pool=len(BACKUP_POOL),
            excluded_total=len(EXCLUDED_12),
        ),
        pool_summary=dict(
            in_pool_skus=[x['sku'] for x in IN_POOL],
            backup_skus=[x['sku'] for x in BACKUP_POOL],
            vetoed_skus=[x['sku'] for x in VETOED],
            total_avail_units=sum(x['avail'] for x in IN_POOL),
            total_spot_gmv_cap=TOTAL_SPOT_GMV_CAP,
            total_plan_k_impr=TOTAL_PLAN_K_IMPR,
            total_exp_gmv=TOTAL_EXP_GMV,
            total_exp_net_usd=TOTAL_EXP_NET_USD,
            weighted_exp_gpm=WEIGHTED_EXP_GPM,
            weighted_net_margin_pct=WEIGHTED_NET_MARGIN_PCT,
            stock_capped_skus=[x['sku'] for x in IN_POOL if x['stock_capped']],
            stock_warning_skus=[x['sku'] for x in STOCK_WARN_SKUS],
        ),
        quadrant_summary=quad_stats,
        veto_breakdown=veto_breakdown,
        skus={
            x['sku']: dict(
                name=x['name'],
                quadrant=x['quadrant'],
                gift_type=x['gift_type'],
                live_price=x['live_price'],
                avail=x['avail'],
                cogs=x['cogs'],
                plat_fee=x['plat_fee'],
                creator_fee=x['creator_fee'],
                lm_fee=x['lm_fee'],
                loss_usd=x['loss_usd'],
                net_margin_usd=x['net_margin_usd'],
                net_margin_pct=x['net_margin_pct'],
                damage_rate=x['damage_rate'],
                return_rate=x['return_rate'],
                hist_cvr=x['hist_cvr'],
                hist_gpm=x['hist_gpm'],
                exp_gpm=x['exp_gpm'],
                spot_gmv_cap=x['spot_gmv_cap'],
                exp_gmv=x['exp_gmv'],
                exp_net_usd=x['exp_net_usd'],
                stock_capped=x['stock_capped'],
                hard_pass=x['hard_pass'],
                veto_rules=x['veto_rules'],
                d1=x['d1'], d2=x['d2'], d3=x['d3'], d4=x['d4'],
                total_score=x['total_score'],
                qual_rank=x['qual_rank'],
                pool_status=x['pool_status'],
            )
            for x in COMPUTED
        },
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
    print('counts:', json.dumps(stats['counts'], ensure_ascii=False))
    print('pool_summary:', json.dumps(stats['pool_summary'], ensure_ascii=False))
    print('veto_breakdown:', json.dumps(stats['veto_breakdown'], ensure_ascii=False))
    for x in QUALIFIED_RANKED:
        print(f"  #{x['qual_rank']:2d} {x['sku']:11s} {x['quadrant']:7s} avail={x['avail']:3d} "
              f"margin={x['net_margin_pct']:5.2f}% score={x['total_score']:2d} "
              f"(D={x['d1']},{x['d2']},{x['d3']},{x['d4']}) {x['pool_status']}")
    for x in VETOED:
        print(f"  VETO {x['sku']:11s} rules={x['veto_rules']} avail={x['avail']:3d} "
              f"dmg={x['damage_rate']:.2f}% margin={x['net_margin_pct']:.2f}%")


if __name__ == '__main__':
    main()
