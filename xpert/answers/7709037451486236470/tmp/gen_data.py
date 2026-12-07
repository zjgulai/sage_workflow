#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037451486236470 筛选直播商品货盘（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2025年双12巅峰专场爆发货盘筛选（纯CNY，锚点2025-12-05，32候选→16主坑位入池）
# 差异化：区别于T4（抖音日播30进18四象限复购）与T8（TikTok Shop US圣诞季USD美西仓跨境合规）
# 核心规则PRM12-01~08显式固化于附件05：
#   PRM12-01: 32候选→16主坑位（引流秒杀2/屯货核心爆品6/高客单大件礼盒5/利润连带3）
#   PRM12-02: 三仓可用现货48h可发 & 礼盒木桶短板可组套数 & 大促备货可售天数≥10.0天
#   PRM12-03: 综合机制让利幅度=(P_base+V_gift-P_live)/(P_base+V_gift)≥15.0%
#   PRM12-04: 扣让利/平台扣点/投流/履约后大促净毛利率达角色底线（5%/16%/20%/30%）& 单坑GMV达底线
#   PRM12-05: 30天双11最低价保红线与赔付盈亏校验（价保赔付=价差×在保件数；净赔穿底淘汰或改礼盒）
#   PRM12-06: 合格池20进16竞争力评分（GMV体量30+扣价保净毛利25+让利与CVR20+备货安全垫15+口碑风控10=100）
#   PRM12-07: 整场货盘结构校验（礼盒≥4/品类≥7/同二级≤3/总GMV≥220万/加权扣价保净毛利率≥22.0%）
#   PRM12-08: 合规改机制定制礼盒避价保标准与审计留痕口径
import json
import math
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

TID = '7709037451486236470'
ANCHOR_DATE = '2025-12-05'
LIVE_DATE = '2025-12-12'
WINDOW_30D = '2025-11-05~2025-12-04'
PROTECT_WINDOW = '2025-11-12~2025-12-04'
CURRENCY = 'CNY'

ROLE_QUOTA = {
    '引流秒杀款': 2,
    '屯货核心爆品': 6,
    '高客单大件礼盒': 5,
    '利润连带款': 3,
}
ROLE_MIN_MARGIN = {
    '引流秒杀款': 0.05,
    '屯货核心爆品': 0.16,
    '高客单大件礼盒': 0.20,
    '利润连带款': 0.30,
}
ROLE_MIN_GMV = {
    '引流秒杀款': 30000.0,
    '屯货核心爆品': 80000.0,
    '高客单大件礼盒': 100000.0,
    '利润连带款': 40000.0,
}

MIN_STOCK_DAYS = 10.0
MIN_DISCOUNT_RATE = 0.15
PORTFOLIO_MIN_GMV = 2200000.0
PORTFOLIO_MIN_MARGIN = 0.22
PORTFOLIO_MIN_BUNDLES = 4
PORTFOLIO_MIN_CATS = 7
MAX_SUBCAT_SLOTS = 3

# ============================================================
# 原始组件与单品库存底表（附件02分仓现货的唯一原始输入）
# 格式: comp_id: (name, hz, hn, hb, locked, reserved, ship48, unit_cost, note)
# 说明: 单品直接对应各自SKU；组合礼盒通过BOM按组件木桶短板核定可组套数；
#       每个选品或组件在WMS双12专项锁定配额池下独立核算，避免跨坑位重算歧义。
# ============================================================
RAW_COMPONENTS = {
    # 引流秒杀款 S01~S06
    'FW-80-6P': ('手口专用婴儿湿巾80抽×6包', 12000, 5500, 4500, 500, 1500, '是', '三仓现货充足'),
    'SC-250-PRO': ('防漏重力球吸管杯250ml', 6200, 3000, 2300, 200, 800, '是', '三仓现货充足'),
    'MP-60-2P': ('A类纯棉隔尿床笠60×80两条装', 2600, 1300, 980, 100, 300, '是', '三仓现货正常'),
    'CM-50-MINI': ('婴儿舒缓护臀膏50ml双支装', 2100, 1000, 800, 100, 200, '是', '杭州及分仓备货偏紧'),
    'TW-30-MINI': ('婴儿手口柔湿巾30抽随身装5包', 14000, 6000, 5500, 300, 1200, '是', '备货充足但低价亏损'),
    'BF-150-P1': ('PPSU防胀气奶瓶150ml单只装', 4800, 2200, 1800, 200, 600, '是', '现货充足但双11低价在保基数大'),

    # 屯货核心爆品 S07~S17（含单品与礼盒BOM组件）
    'NB-DB01-6B': ('云柔透气纸尿裤日用6包箱装', 11500, 5200, 4600, 400, 1100, '是', '核心爆品重仓备货'),
    'FW-100-12B': ('纯棉加厚婴儿柔巾100抽×12包箱', 13500, 6000, 5100, 400, 1100, '是', '三仓现货充沛'),
    'NB-Pull-XL4': ('皇室羽柔拉拉裤XL码4箱装', 6400, 3100, 2600, 200, 700, '是', '主箱库存充足'),
    'GIFT-FW80-4P': ('双12定制加赠80抽柔巾4包礼盒', 5500, 2600, 2200, 100, 600, '是', 'S09改制礼盒专享赠品池'),
    'MF-3-6B': ('A2有机婴幼儿配方奶粉3段6罐箱', 3200, 1400, 1200, 100, 300, '是', '恒温三仓现货'),
    'NB-DB02-6B': ('夜用星安睡纸尿裤6包箱装', 7000, 3200, 2600, 200, 600, '是', '三仓现货充足'),
    'FC-BASE-4': ('有机高铁原味米粉4盒装', 4600, 2100, 1800, 200, 500, '是', 'S12礼盒主组件'),
    'FC-VEG-4': ('有机高铁果蔬米粉4盒装', 4400, 1900, 1600, 200, 500, '是', 'S12礼盒短板组件(7200套)'),
    'FP-24P': ('有机果泥24袋屯货箱', 2300, 1000, 880, 80, 200, '是', '三仓备货正常'),
    'NB-NB4-C': ('新生儿日用NB纸尿裤4包', 2800, 1300, 1000, 100, 200, '是', 'S14礼盒组件(4800套)'),
    'NB-S4-C': ('新生儿夜用S纸尿裤4包', 2800, 1300, 1000, 100, 200, '是', 'S14礼盒组件(4800套)'),
    'BOX-NB-GIFT': ('新生儿定制礼盒外箱与手提袋', 1200, 500, 420, 50, 150, '是', 'S14礼盒短板组件仅1920套'),
    'MF-2-6B': ('A2有机婴幼儿配方奶粉2段6罐装', 3600, 1200, 900, 1500, 400, '否', '1500箱在途待检需72h+放行，48h不可发'),
    'SC-M12': ('宝宝零添加山楂棒棒糖12盒箱', 3400, 1500, 1200, 100, 400, '是', '三仓现货充足'),
    'BF-250-4P': ('PPSU耐摔奶瓶250ml四只装', 3100, 1400, 1100, 100, 300, '是', '现货充足但价保基数过大'),

    # 高客单大件礼盒 S18~S26（含单品与礼盒BOM组件）
    'BB-1100-BODY': ('双胞胎可折叠高景观婴儿车主机', 920, 420, 340, 30, 80, '是', 'S18主机'),
    'BB-1100-ACC': ('双人车防雨罩+蚊帐+棉垫组', 860, 380, 310, 20, 102, '是', 'S18礼盒组件(1428套)'),
    'CM-90-CORE': ('天然乳胶护脊婴儿床垫90×190', 1750, 820, 650, 60, 160, '是', 'S19主垫(3000张)'),
    'BS-4P-COVER': ('A类纯棉床品四件套礼盒装', 1620, 740, 560, 50, 170, '是', 'S19组件(2700套)'),
    'BB-1000': ('轻便一键收车婴儿车单品', 1600, 720, 540, 60, 200, '是', 'S20主车(2600台)'),
    'GIFT-STROLLER-5P': ('双12出行五件套配件礼盒包', 1350, 620, 460, 30, 150, '是', 'S20改制礼盒专享配件包(2250套)'),
    'CS-200-360': ('i-Size 360°旋转安全座椅旗舰款', 1200, 550, 420, 40, 130, '是', '三仓现货充足'),
    'FM-02-HOST': ('智能蒸煮搅拌辅食料理机主机', 2100, 960, 760, 80, 220, '是', 'S22主机(3520台)'),
    'FM-02-GLASS': ('双辅食玻璃碗+辅食刀头礼盒配件', 2020, 920, 740, 60, 220, '是', 'S22组件(3400套)'),
    'MB-300-HOST': ('新生儿睡篮式安全提篮主机', 1100, 480, 380, 40, 120, '是', 'S23主机(1800套)'),
    'MB-300-SHADE': ('提篮专用UPF50+遮阳篷蚊帐组', 980, 420, 340, 30, 150, '是', 'S23短板组件(1560套)'),
    'NP-01-RAIL': ('实木拼接安全床围护栏套装', 1400, 620, 480, 40, 160, '是', 'S24主护栏(2300套)'),
    'NP-01-PAD': ('定制亚麻防撞防护条组', 420, 180, 150, 20, 150, '是', 'S24短板组件仅580套'),
    'HT-01-BODY': ('四季恒温腰凳婴儿背带主件', 1800, 820, 640, 50, 170, '是', 'S25主件(3040件)'),
    'HT-01-BIB': ('纯棉防口水巾三片礼盒装', 1720, 780, 600, 40, 180, '是', 'S25配件(2880套)'),
    'BS-4P-INNER': ('A类60支兰精天丝婴儿床品四件套内芯', 1500, 660, 520, 40, 140, '是', '现货充足但双11低价在保基数大'),

    # 利润连带款 S27~S32
    'BS-300-BTL': ('二类婴童氨基酸洗发沐浴露500ml', 12000, 5400, 4400, 300, 1200, '是', 'S27双瓶装组件(每套用量2瓶)'),
    'BS-300-BAG': ('洗护定制礼盒手提袋', 5800, 2600, 2100, 100, 500, '是', 'S27外袋(9900套)'),
    'TP-02-KIT': ('医用级红外双模式额温耳温枪', 3200, 1450, 1150, 100, 300, '是', '三仓现货充足'),
    'TK-100-BOX': ('食品级硅胶早教积木100片收纳箱', 2200, 960, 760, 80, 240, '是', '三仓现货充足'),
    'SW-60-SET': ('多巴胺感统触觉球6件套', 1800, 820, 640, 60, 260, '是', '三仓现货正常'),
    'BF-250-SET': ('新生儿喂养消毒温奶器入门装', 2500, 1100, 880, 80, 300, '是', '现货正常但让利后毛利未达30%'),
    'CM-50-TRIO': ('金盏花舒缓护臀霜三支装', 2600, 1150, 920, 80, 290, '是', '现货正常但单坑GMV不足4万'),
}

# 组合礼盒BOM（附件01 Sheet 2：每个组件用量、组件单价、定制礼盒包材费）
BUNDLE_BOMS = {
    # 常规组合礼盒
    'FC-01-8P': {'pkg_cost': 6.0, 'items': [('FC-BASE-4', 1, 61.0), ('FC-VEG-4', 1, 61.0)]},
    'NB-DB-GIFT': {'pkg_cost': 8.0, 'items': [('NB-NB4-C', 1, 92.0), ('NB-S4-C', 1, 92.0), ('BOX-NB-GIFT', 1, 8.0)]},
    'BB-1100-SET': {'pkg_cost': 20.0, 'items': [('BB-1100-BODY', 1, 1050.0), ('BB-1100-ACC', 1, 110.0)]},
    'CM-90-SET': {'pkg_cost': 16.0, 'items': [('CM-90-CORE', 1, 364.0), ('BS-4P-COVER', 1, 130.0)]},
    'FM-02-PRO': {'pkg_cost': 11.0, 'items': [('FM-02-HOST', 1, 248.0), ('FM-02-GLASS', 1, 46.0)]},
    'MB-300-SET': {'pkg_cost': 14.0, 'items': [('MB-300-HOST', 1, 360.0), ('MB-300-SHADE', 1, 56.0)]},
    'NP-01-GIFT': {'pkg_cost': 12.0, 'items': [('NP-01-RAIL', 1, 290.0), ('NP-01-PAD', 1, 48.0)]},
    'HT-01-LUX': {'pkg_cost': 10.0, 'items': [('HT-01-BODY', 1, 185.0), ('HT-01-BIB', 1, 25.0)]},
    'BS-4P-SILK': {'pkg_cost': 10.0, 'items': [('BS-4P-INNER', 1, 195.0)]},
    'BS-300-DUO': {'pkg_cost': 4.0, 'items': [('BS-300-BTL', 2, 28.0), ('BS-300-BAG', 1, 2.0)]},
    # 改机制定制加赠礼盒（PRM12-08 预审批备案）
    'NB-Pull-XL4-D12G': {'pkg_cost': 4.0, 'items': [('NB-Pull-XL4', 1, 172.0), ('GIFT-FW80-4P', 1, 0.0)]},
    'BB-1000-D12G': {'pkg_cost': 12.0, 'items': [('BB-1000', 1, 720.0), ('GIFT-STROLLER-5P', 1, 0.0)]},
}

# 32款候选商品主表（原始输入字段，全部推导指标均由脚本计算）
# c_prod 对单品直接给出；对礼盒由 BOM 汇总校验完全一致
CANDIDATES = [
    # ---------- 引流秒杀款（S01~S06，目标2款） ----------
    dict(sid='S01', sku='FW-80-6P', name='棉朵手口专用婴儿湿巾80抽×6包组合装', form='单品',
         cat1='消耗品', cat2='湿巾', role='引流秒杀款',
         p_base=49.9, c_prod=25.5, c_fulfill=4.5, qc='质检合格',
         p_live=39.9, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.08, daily_avg=450.0, burst=2.5, est_units=2200,
         cvr=0.072, rating=0.984, ret_rate=0.032,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 39.9, 1800),
                ('2025-11-12~11-21(双11返场)', '是', 39.9, 2600)],
         can_upgrade=False, upgrade=None),

    dict(sid='S02', sku='SC-250-PRO', name='棉朵防漏重力球学饮吸管杯250ml', form='单品',
         cat1='喂养', cat2='学饮杯', role='引流秒杀款',
         p_base=69.0, c_prod=33.0, c_fulfill=4.5, qc='质检合格',
         p_live=49.9, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.08, daily_avg=200.0, burst=2.5, est_units=1200,
         cvr=0.063, rating=0.979, ret_rate=0.045,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 49.9, 900),
                ('2025-11-12~11-21(双11返场)', '是', 49.9, 1400)],
         can_upgrade=False, upgrade=None),

    dict(sid='S03', sku='MP-60-2P', name='棉朵A类纯棉隔尿床笠60×80两条装', form='单品',
         cat1='家居', cat2='隔尿垫', role='引流秒杀款',
         p_base=79.0, c_prod=42.0, c_fulfill=4.8, qc='质检合格',
         p_live=64.9, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.08, daily_avg=160.0, burst=2.0, est_units=650,
         cvr=0.042, rating=0.968, ret_rate=0.061,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 64.9, 600),
                ('2025-11-12~11-21(双11返场)', '是', 64.9, 850)],
         can_upgrade=False, upgrade=None),

    dict(sid='S04', sku='CM-50-MINI', name='棉朵婴儿舒缓护臀膏50ml便携双支装', form='单品',
         cat1='洗护', cat2='护肤', role='引流秒杀款',
         p_base=59.0, c_prod=27.0, c_fulfill=4.0, qc='质检合格',
         p_live=45.9, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.08, daily_avg=200.0, burst=2.5, est_units=1000,
         cvr=0.055, rating=0.978, ret_rate=0.038,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 45.9, 700),
                ('2025-11-12~11-21(双11返场)', '是', 45.9, 1100)],
         can_upgrade=False, upgrade=None),

    dict(sid='S05', sku='TW-30-MINI', name='棉朵婴儿手口柔湿巾30抽随身装5包', form='单品',
         cat1='消耗品', cat2='湿巾', role='引流秒杀款',
         p_base=19.9, c_prod=7.8, c_fulfill=2.8, qc='质检合格',
         p_live=9.9, mech_type='超值秒杀', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.08, daily_avg=600.0, burst=2.5, est_units=3500,
         cvr=0.085, rating=0.980, ret_rate=0.025,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 9.9, 2500),
                ('2025-11-12~11-21(双11返场)', '是', 9.9, 3200)],
         can_upgrade=False, upgrade=None),

    dict(sid='S06', sku='BF-150-P1', name='棉朵PPSU防胀气奶瓶150ml单只装', form='单品',
         cat1='喂养', cat2='奶瓶', role='引流秒杀款',
         p_base=79.0, c_prod=36.0, c_fulfill=4.5, qc='质检合格',
         p_live=59.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.08, daily_avg=200.0, burst=2.0, est_units=800,
         cvr=0.052, rating=0.976, ret_rate=0.044,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 69.0, 900),
                ('2025-11-12~11-21(双11返场)', '是', 69.0, 1400)],
         can_upgrade=False, upgrade=None),

    # ---------- 屯货核心爆品（S07~S17，目标6款） ----------
    dict(sid='S07', sku='NB-DB01-6B', name='棉朵云柔透气纸尿裤日用6包箱装', form='单品',
         cat1='消耗品', cat2='纸尿裤', role='屯货核心爆品',
         p_base=399.0, c_prod=196.0, c_fulfill=14.0, qc='质检合格',
         p_live=319.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=360.0, burst=2.5, est_units=1100,
         cvr=0.068, rating=0.986, ret_rate=0.028,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 319.0, 1600),
                ('2025-11-12~11-21(双11返场)', '是', 319.0, 2400)],
         can_upgrade=False, upgrade=None),

    dict(sid='S08', sku='FW-100-12B', name='棉朵纯棉加厚婴儿柔巾100抽×12包箱', form='单品',
         cat1='消耗品', cat2='湿巾', role='屯货核心爆品',
         p_base=119.0, c_prod=52.0, c_fulfill=7.5, qc='质检合格',
         p_live=95.0, mech_type='满减叠券', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=420.0, burst=2.5, est_units=2600,
         cvr=0.065, rating=0.982, ret_rate=0.031,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 99.0, 1200),
                ('2025-11-12~11-21(双11返场)', '是', 99.0, 1800)],
         can_upgrade=False, upgrade=None),

    dict(sid='S09', sku='NB-Pull-XL4', name='棉朵皇室羽柔拉拉裤XL码4箱装', form='单品',
         cat1='消耗品', cat2='纸尿裤', role='屯货核心爆品',
         p_base=359.0, c_prod=172.0, c_fulfill=12.0, qc='质检合格',
         p_live=279.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=240.0, burst=2.5, est_units=750,
         cvr=0.062, rating=0.981, ret_rate=0.034,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 309.0, 1500),
                ('2025-11-12~11-21(双11返场)', '是', 309.0, 2200)],
         can_upgrade=True,
         upgrade=dict(new_sku='NB-Pull-XL4-D12G',
                      new_name='棉朵皇室羽柔拉拉裤XL4箱+80抽柔巾4包定制礼盒',
                      new_form='组合礼盒', gift_comp='GIFT-FW80-4P',
                      gift_name='双12定制80抽柔巾4包礼盒',
                      v_gift_alt=68.0, c_gift_alt=16.0, pkg_extra=4.0,
                      p_live_alt=309.0, est_units_alt=850, daily_avg_alt=240.0, burst_alt=2.5)),

    dict(sid='S10', sku='MF-3-6B', name='棉朵A2有机婴幼儿配方奶粉3段6罐箱', form='单品',
         cat1='奶粉', cat2='配方奶粉', role='屯货核心爆品',
         p_base=1499.0, c_prod=780.0, c_fulfill=22.0, qc='质检合格',
         p_live=1199.0, mech_type='直降+加赠', gift_name='定制便携奶粉分装盒', v_gift=60.0, c_gift=18.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=120.0, burst=2.5, est_units=360,
         cvr=0.048, rating=0.989, ret_rate=0.021,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 1199.0, 520),
                ('2025-11-12~11-21(双11返场)', '是', 1199.0, 760)],
         can_upgrade=False, upgrade=None),

    dict(sid='S11', sku='NB-DB02-6B', name='棉朵夜用星安睡纸尿裤6包箱装', form='单品',
         cat1='消耗品', cat2='纸尿裤', role='屯货核心爆品',
         p_base=429.0, c_prod=216.0, c_fulfill=14.0, qc='质检合格',
         p_live=349.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=240.0, burst=2.5, est_units=680,
         cvr=0.052, rating=0.978, ret_rate=0.038,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 349.0, 900),
                ('2025-11-12~11-21(双11返场)', '是', 349.0, 1300)],
         can_upgrade=False, upgrade=None),

    dict(sid='S12', sku='FC-01-8P', name='棉朵有机高铁米粉8盒家庭屯货礼盒', form='组合礼盒',
         cat1='辅食', cat2='米粉', role='屯货核心爆品',
         p_base=279.0, c_prod=128.0, c_fulfill=11.0, qc='质检合格',
         p_live=219.0, mech_type='直降+加赠', gift_name='硅胶感温辅食勺', v_gift=29.0, c_gift=8.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=180.0, burst=2.5, est_units=760,
         cvr=0.046, rating=0.976, ret_rate=0.042,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 219.0, 800),
                ('2025-11-12~11-21(双11返场)', '是', 219.0, 1100)],
         can_upgrade=False, upgrade=None),

    dict(sid='S13', sku='FP-24P', name='棉朵有机混合果泥24袋屯货箱', form='单品',
         cat1='辅食', cat2='果泥', role='屯货核心爆品',
         p_base=199.0, c_prod=105.0, c_fulfill=9.5, qc='质检合格',
         p_live=165.0, mech_type='满减叠券', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=150.0, burst=2.0, est_units=700,
         cvr=0.038, rating=0.965, ret_rate=0.058,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 165.0, 620),
                ('2025-11-12~11-21(双11返场)', '是', 165.0, 840)],
         can_upgrade=False, upgrade=None),

    dict(sid='S14', sku='NB-DB-GIFT', name='棉朵新生儿纸尿裤8包定制送礼箱', form='组合礼盒',
         cat1='消耗品', cat2='纸尿裤', role='屯货核心爆品',
         p_base=449.0, c_prod=200.0, c_fulfill=16.0, qc='质检合格',
         p_live=359.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=120.0, burst=2.5, est_units=500,
         cvr=0.055, rating=0.980, ret_rate=0.035,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 359.0, 400),
                ('2025-11-12~11-21(双11返场)', '是', 359.0, 600)],
         can_upgrade=False, upgrade=None),

    dict(sid='S15', sku='MF-2-6B', name='棉朵A2有机婴幼儿配方奶粉2段6罐装', form='单品',
         cat1='奶粉', cat2='配方奶粉', role='屯货核心爆品',
         p_base=1499.0, c_prod=780.0, c_fulfill=22.0, qc='新批次待放行',
         p_live=1199.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=100.0, burst=2.5, est_units=300,
         cvr=0.049, rating=0.985, ret_rate=0.025,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 1199.0, 420),
                ('2025-11-12~11-21(双11返场)', '是', 1199.0, 610)],
         can_upgrade=False, upgrade=None),

    dict(sid='S16', sku='SC-M12', name='棉朵宝宝零添加山楂棒棒糖12盒箱', form='单品',
         cat1='辅食', cat2='零食', role='屯货核心爆品',
         p_base=159.0, c_prod=78.0, c_fulfill=8.0, qc='质检合格',
         p_live=139.0, mech_type='微降让利', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=160.0, burst=2.0, est_units=750,
         cvr=0.041, rating=0.974, ret_rate=0.040,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 139.0, 500),
                ('2025-11-12~11-21(双11返场)', '是', 139.0, 720)],
         can_upgrade=False, upgrade=None),

    dict(sid='S17', sku='BF-250-4P', name='棉朵PPSU耐摔奶瓶250ml四只屯货组', form='单品',
         cat1='喂养', cat2='奶瓶', role='屯货核心爆品',
         p_base=299.0, c_prod=136.0, c_fulfill=9.0, qc='质检合格',
         p_live=219.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=130.0, burst=2.5, est_units=500,
         cvr=0.047, rating=0.977, ret_rate=0.039,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 259.0, 680),
                ('2025-11-12~11-21(双11返场)', '是', 259.0, 1100)],
         can_upgrade=False, upgrade=None),

    # ---------- 高客单大件礼盒（S18~S26，目标5款） ----------
    dict(sid='S18', sku='BB-1100-SET', name='棉朵双胞胎可折叠高景观婴儿车至尊礼盒', form='组合礼盒',
         cat1='出行', cat2='婴儿车', role='高客单大件礼盒',
         p_base=2499.0, c_prod=1180.0, c_fulfill=65.0, qc='质检合格',
         p_live=1999.0, mech_type='直降+加赠', gift_name='车载防踢冰丝凉席', v_gift=120.0, c_gift=30.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=35.0, burst=2.4, est_units=180,
         cvr=0.035, rating=0.983, ret_rate=0.045,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 1999.0, 140),
                ('2025-11-12~11-21(双11返场)', '是', 1999.0, 220)],
         can_upgrade=False, upgrade=None),

    dict(sid='S19', sku='CM-90-SET', name='棉朵天然乳胶护脊床垫+纯棉四件套礼盒', form='组合礼盒',
         cat1='家居', cat2='床垫', role='高客单大件礼盒',
         p_base=999.0, c_prod=510.0, c_fulfill=38.0, qc='质检合格',
         p_live=899.0, mech_type='买赠等效', gift_name='纯棉隔尿床笠(正装)', v_gift=119.0, c_gift=26.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=60.0, burst=2.5, est_units=260,
         cvr=0.042, rating=0.981, ret_rate=0.048,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 899.0, 210),
                ('2025-11-12~11-21(双11返场)', '是', 899.0, 310)],
         can_upgrade=False, upgrade=None),

    dict(sid='S20', sku='BB-1000', name='棉朵轻便一键收车婴儿车', form='单品',
         cat1='出行', cat2='婴儿车', role='高客单大件礼盒',
         p_base=1499.0, c_prod=720.0, c_fulfill=48.0, qc='质检合格',
         p_live=1199.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=60.0, burst=2.5, est_units=190,
         cvr=0.043, rating=0.980, ret_rate=0.041,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 1349.0, 320),
                ('2025-11-12~11-21(双11返场)', '是', 1349.0, 480)],
         can_upgrade=True,
         upgrade=dict(new_sku='BB-1000-D12G',
                      new_name='棉朵轻便婴儿车双12冬季出行五件套定制礼盒',
                      new_form='组合礼盒', gift_comp='GIFT-STROLLER-5P',
                      gift_name='冬季防风脚套+遮阳篷+杯架+挂包礼盒',
                      v_gift_alt=259.0, c_gift_alt=68.0, pkg_extra=12.0,
                      p_live_alt=1349.0, est_units_alt=210, daily_avg_alt=60.0, burst_alt=2.5)),

    dict(sid='S21', sku='CS-200-360', name='棉朵i-Size 360°旋转安全座椅旗舰款', form='单品',
         cat1='出行', cat2='安全座椅', role='高客单大件礼盒',
         p_base=1899.0, c_prod=860.0, c_fulfill=55.0, qc='质检合格',
         p_live=1529.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=40.0, burst=2.5, est_units=170,
         cvr=0.034, rating=0.985, ret_rate=0.039,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 1579.0, 180),
                ('2025-11-12~11-21(双11返场)', '是', 1579.0, 260)],
         can_upgrade=False, upgrade=None),

    dict(sid='S22', sku='FM-02-PRO', name='棉朵智能蒸煮搅拌辅食料理机尊享礼盒', form='组合礼盒',
         cat1='喂养', cat2='辅食电器', role='高客单大件礼盒',
         p_base=699.0, c_prod=305.0, c_fulfill=22.0, qc='质检合格',
         p_live=559.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=80.0, burst=2.5, est_units=300,
         cvr=0.045, rating=0.978, ret_rate=0.052,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 559.0, 380),
                ('2025-11-12~11-21(双11返场)', '是', 559.0, 520)],
         can_upgrade=False, upgrade=None),

    dict(sid='S23', sku='MB-300-SET', name='棉朵新生儿睡篮式安全提篮+遮阳篷礼盒', form='组合礼盒',
         cat1='出行', cat2='提篮', role='高客单大件礼盒',
         p_base=999.0, c_prod=430.0, c_fulfill=36.0, qc='质检合格',
         p_live=829.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=48.0, burst=2.5, est_units=150,
         cvr=0.031, rating=0.969, ret_rate=0.065,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 829.0, 190),
                ('2025-11-12~11-21(双11返场)', '是', 829.0, 270)],
         can_upgrade=False, upgrade=None),

    dict(sid='S24', sku='NP-01-GIFT', name='棉朵实木拼接安全床围护栏+防撞条礼盒', form='组合礼盒',
         cat1='家居', cat2='安全护栏', role='高客单大件礼盒',
         p_base=799.0, c_prod=350.0, c_fulfill=34.0, qc='质检合格',
         p_live=639.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=40.0, burst=2.5, est_units=200,
         cvr=0.039, rating=0.977, ret_rate=0.049,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 639.0, 210),
                ('2025-11-12~11-21(双11返场)', '是', 639.0, 310)],
         can_upgrade=False, upgrade=None),

    dict(sid='S25', sku='HT-01-LUX', name='棉朵四季恒温腰凳婴儿背带礼盒', form='组合礼盒',
         cat1='出行', cat2='背带', role='高客单大件礼盒',
         p_base=499.0, c_prod=220.0, c_fulfill=18.0, qc='质检合格',
         p_live=399.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=72.0, burst=2.5, est_units=200,
         cvr=0.036, rating=0.975, ret_rate=0.046,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 399.0, 240),
                ('2025-11-12~11-21(双11返场)', '是', 399.0, 340)],
         can_upgrade=False, upgrade=None),

    dict(sid='S26', sku='BS-4P-SILK', name='棉朵A类60支兰精天丝床品四件套礼盒', form='组合礼盒',
         cat1='家居', cat2='床品', role='高客单大件礼盒',
         p_base=459.0, c_prod=205.0, c_fulfill=16.0, qc='质检合格',
         p_live=349.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.07, daily_avg=70.0, burst=2.5, est_units=350,
         cvr=0.041, rating=0.979, ret_rate=0.043,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 399.0, 620),
                ('2025-11-12~11-21(双11返场)', '是', 399.0, 950)],
         can_upgrade=False, upgrade=None),

    # ---------- 利润连带款（S27~S32，目标3款） ----------
    dict(sid='S27', sku='BS-300-DUO', name='棉朵二类婴童氨基酸洗发沐浴露双瓶礼盒', form='组合礼盒',
         cat1='洗护', cat2='洗护', role='利润连带款',
         p_base=169.0, c_prod=62.0, c_fulfill=7.0, qc='质检合格',
         p_live=135.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=180.0, burst=2.5, est_units=800,
         cvr=0.064, rating=0.987, ret_rate=0.029,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 135.0, 900),
                ('2025-11-12~11-21(双11返场)', '是', 135.0, 1250)],
         can_upgrade=False, upgrade=None),

    dict(sid='S28', sku='TP-02-KIT', name='棉朵医用级红外双模式额温耳温枪', form='单品',
         cat1='健康', cat2='监测', role='利润连带款',
         p_base=199.0, c_prod=78.0, c_fulfill=7.5, qc='质检合格',
         p_live=159.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=120.0, burst=2.5, est_units=550,
         cvr=0.051, rating=0.981, ret_rate=0.036,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 159.0, 560),
                ('2025-11-12~11-21(双11返场)', '是', 159.0, 820)],
         can_upgrade=False, upgrade=None),

    dict(sid='S29', sku='TK-100-BOX', name='棉朵食品级硅胶早教积木100片收纳箱', form='单品',
         cat1='玩具', cat2='益智玩具', role='利润连带款',
         p_base=189.0, c_prod=74.0, c_fulfill=9.5, qc='质检合格',
         p_live=149.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=100.0, burst=2.0, est_units=450,
         cvr=0.044, rating=0.979, ret_rate=0.041,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 149.0, 450),
                ('2025-11-12~11-21(双11返场)', '是', 149.0, 680)],
         can_upgrade=False, upgrade=None),

    dict(sid='S30', sku='SW-60-SET', name='棉朵多巴胺感统触觉球6件套', form='单品',
         cat1='玩具', cat2='感统玩具', role='利润连带款',
         p_base=129.0, c_prod=52.0, c_fulfill=7.0, qc='质检合格',
         p_live=105.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=100.0, burst=2.0, est_units=420,
         cvr=0.035, rating=0.968, ret_rate=0.059,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 105.0, 380),
                ('2025-11-12~11-21(双11返场)', '是', 105.0, 540)],
         can_upgrade=False, upgrade=None),

    dict(sid='S31', sku='BF-250-SET', name='棉朵新生儿喂养消毒温奶器入门装', form='单品',
         cat1='喂养', cat2='喂养电器', role='利润连带款',
         p_base=249.0, c_prod=122.0, c_fulfill=12.0, qc='质检合格',
         p_live=199.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=100.0, burst=2.0, est_units=400,
         cvr=0.042, rating=0.974, ret_rate=0.051,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 199.0, 410),
                ('2025-11-12~11-21(双11返场)', '是', 199.0, 590)],
         can_upgrade=False, upgrade=None),

    dict(sid='S32', sku='CM-50-TRIO', name='棉朵金盏花舒缓护臀霜三支装', form='单品',
         cat1='洗护', cat2='护肤', role='利润连带款',
         p_base=119.0, c_prod=46.0, c_fulfill=6.0, qc='质检合格',
         p_live=95.0, mech_type='直降立减', gift_name='无', v_gift=0.0, c_gift=0.0,
         fee_rate=0.05, ad_rate=0.06, daily_avg=90.0, burst=2.0, est_units=360,
         cvr=0.046, rating=0.976, ret_rate=0.037,
         waves=[('2025-11-08~11-11(双11抢先购)', '否', 95.0, 350),
                ('2025-11-12~11-21(双11返场)', '是', 95.0, 510)],
         can_upgrade=False, upgrade=None),
]

SIDS = [c['sid'] for c in CANDIDATES]


# ============================================================
# 基础计算与BOM/库存复算引擎
# ============================================================
def comp_avail(comp_id):
    _, hz, hn, hb, locked, reserved, ship48, _ = RAW_COMPONENTS[comp_id]
    return hz + hn + hb - locked - reserved, ship48


def calc_bom_cost(sku):
    bom = BUNDLE_BOMS[sku]
    return bom['pkg_cost'] + sum(qty * unit_c for _, qty, unit_c in bom['items'])


def stock_and_bottle(sku):
    """返回 (可用件数或可组套数, 48h可发, 短板组件ID, 短板说明)"""
    if sku in BUNDLE_BOMS:
        kits = []
        ship_ok = True
        for comp_id, qty, _ in BUNDLE_BOMS[sku]['items']:
            av, s48 = comp_avail(comp_id)
            k = av // qty
            kits.append((k, comp_id, av, qty, s48))
            if s48 != '是':
                ship_ok = False
        min_k, bot_id, bot_av, bot_qty, _ = min(kits, key=lambda x: x[0])
        comp_name = RAW_COMPONENTS[bot_id][0]
        note = f'木桶短板={bot_id}({comp_name})可用{bot_av}÷{bot_qty}={min_k}套'
        return min_k, ('是' if ship_ok else '否'), bot_id, note
    av, s48 = comp_avail(sku)
    return av, s48, sku, f'单品三仓可用={av}件'


def calc_discount(p_base, p_live, v_gift):
    return (p_base + v_gift - p_live) / (p_base + v_gift)


def calc_unit_margin(p_live, c_prod, c_gift, c_fulfill, fee_rate, ad_rate):
    return p_live * (1.0 - fee_rate - ad_rate) - c_prod - c_gift - c_fulfill


def calc_pp_metrics(c):
    """从附件04波段原始明细聚合近30天双11最低成交价与在保受影响件数。"""
    p_11min = min(w[2] for w in c['waves'])
    q_protect = sum(w[3] for w in c['waves'] if w[1] == '是')
    return p_11min, q_protect


# PRM12-06 竞争力评分（满分100，仅对通过硬门槛的合格池候选生效）
def score_gmv(gmv):
    if gmv >= 250000:
        return 30, f'预估GMV {gmv:,.0f}元≥25万'
    if gmv >= 150000:
        return 24, f'预估GMV {gmv:,.0f}元∈[15万,25万)'
    if gmv >= 100000:
        return 18, f'预估GMV {gmv:,.0f}元∈[10万,15万)'
    if gmv >= 50000:
        return 12, f'预估GMV {gmv:,.0f}元∈[5万,10万)'
    return 6, f'预估GMV {gmv:,.0f}元<5万'


def score_margin(nm):
    pct = nm * 100
    if pct >= 32.0:
        return 25, f'扣价保净毛利率{pct:.2f}%≥32%'
    if pct >= 25.0:
        return 20, f'扣价保净毛利率{pct:.2f}%∈[25%,32%)'
    if pct >= 18.0:
        return 15, f'扣价保净毛利率{pct:.2f}%∈[18%,25%)'
    if pct >= 10.0:
        return 10, f'扣价保净毛利率{pct:.2f}%∈[10%,18%)'
    return 5, f'扣价保净毛利率{pct:.2f}%<10%'


def score_promo_cvr(disc, cvr):
    dp, cp = disc * 100, cvr * 100
    d_pts = 10 if dp >= 25.0 else (8 if dp >= 20.0 else 5)
    c_pts = 10 if cp >= 6.0 else (8 if cp >= 4.0 else (5 if cp >= 2.5 else 2))
    return d_pts + c_pts, f'让利{dp:.1f}%({d_pts}分)+CVR {cp:.1f}%({c_pts}分)'


def score_stock_safety(days):
    if days >= 20.0:
        return 15, f'可售{days:.1f}天≥20天'
    if days >= 15.0:
        return 12, f'可售{days:.1f}天∈[15,20)天'
    return 8, f'可售{days:.1f}天∈[10,15)天'


def score_quality_risk(rating, ret_rate):
    rp, retp = rating * 100, ret_rate * 100
    if rp >= 97.5 and retp < 8.0:
        return 10, f'好评率{rp:.1f}%≥97.5%且退货率{retp:.1f}%<8%'
    if rp >= 95.0 and retp < 12.0:
        return 6, f'好评率{rp:.1f}%≥95%且退货率{retp:.1f}%<12%'
    return 2, f'好评率{rp:.1f}%/退货率{retp:.1f}%'


def evaluate_candidate(c):
    # 校验BOM成本一致性
    if c['sku'] in BUNDLE_BOMS:
        bom_c = calc_bom_cost(c['sku'])
        assert abs(bom_c - c['c_prod']) < 1e-6, f"{c['sku']} BOM mismatch: {bom_c} != {c['c_prod']}"

    avail, ship48, bot_id, stock_note = stock_and_bottle(c['sku'])
    promo_daily = c['daily_avg'] * c['burst']
    stock_days = avail / promo_daily
    disc = calc_discount(c['p_base'], c['p_live'], c['v_gift'])
    m_unit = calc_unit_margin(c['p_live'], c['c_prod'], c['c_gift'], c['c_fulfill'],
                              c['fee_rate'], c['ad_rate'])
    raw_nm = m_unit / c['p_live']
    est_gmv = c['p_live'] * c['est_units']
    gross_contrib = m_unit * c['est_units']

    p_11min, q_protect = calc_pp_metrics(c)
    pp_triggered = c['p_live'] < p_11min
    price_gap = max(0.0, p_11min - c['p_live'])
    pp_payout = price_gap * q_protect
    post_pp_contrib = gross_contrib - pp_payout
    post_pp_nm = post_pp_contrib / est_gmv

    role = c['role']
    min_nm = ROLE_MIN_MARGIN[role]
    min_gmv = ROLE_MIN_GMV[role]

    # 基础硬门槛（不含价保盈亏）
    base_fails = []
    if ship48 != '是':
        base_fails.append('48h可发未达标')
    if stock_days < MIN_STOCK_DAYS:
        base_fails.append(f'备货可售{stock_days:.1f}天<10天')
    if disc < MIN_DISCOUNT_RATE:
        base_fails.append(f'让利{disc*100:.1f}%<15%')
    if raw_nm < min_nm:
        if raw_nm < 0:
            base_fails.append(f'大促净毛利率{raw_nm*100:.2f}%负毛利亏损')
        else:
            base_fails.append(f'净毛利率{raw_nm*100:.2f}%<{min_nm*100:.0f}%底线')
    if est_gmv < min_gmv:
        base_fails.append(f'预估GMV {est_gmv:,.0f}<{min_gmv:,.0f}元')

    pp_fail = pp_triggered and (post_pp_contrib <= 0 or post_pp_nm < min_nm)

    # 判断是否启用 PRM12-08 合规改定制礼盒规避价保
    upgraded = False
    eff = dict(
        eff_sku=c['sku'], eff_name=c['name'], eff_form=c['form'],
        p_live=c['p_live'], v_gift=c['v_gift'], c_gift=c['c_gift'],
        c_prod=c['c_prod'], avail=avail, ship48=ship48, stock_note=stock_note,
        promo_daily=promo_daily, stock_days=stock_days, disc=disc,
        m_unit=m_unit, raw_nm=raw_nm, est_units=c['est_units'], est_gmv=est_gmv,
        gross_contrib=gross_contrib, pp_triggered=pp_triggered, price_gap=price_gap,
        pp_payout=pp_payout, post_pp_contrib=post_pp_contrib, post_pp_nm=post_pp_nm,
    )
    alt_eval = None
    if pp_fail and c['can_upgrade'] and not base_fails:
        u = c['upgrade']
        alt_sku = u['new_sku']
        alt_c_prod = calc_bom_cost(alt_sku)
        alt_avail, alt_s48, _, alt_snote = stock_and_bottle(alt_sku)
        alt_promo_daily = u['daily_avg_alt'] * u['burst_alt']
        alt_days = alt_avail / alt_promo_daily
        alt_disc = calc_discount(c['p_base'], u['p_live_alt'], u['v_gift_alt'])
        alt_m_unit = calc_unit_margin(u['p_live_alt'], alt_c_prod, u['c_gift_alt'],
                                      c['c_fulfill'], c['fee_rate'], c['ad_rate'])
        alt_nm = alt_m_unit / u['p_live_alt']
        alt_gmv = u['p_live_alt'] * u['est_units_alt']
        alt_contrib = alt_m_unit * u['est_units_alt']
        alt_pp_payout = 0.0  # PRM12-08 新礼盒规格且不破双11底价，规避同款比价价保
        alt_ok = (alt_s48 == '是' and alt_days >= MIN_STOCK_DAYS and
                  alt_disc >= MIN_DISCOUNT_RATE and alt_nm >= min_nm and
                  alt_gmv >= min_gmv and u['p_live_alt'] >= p_11min)
        alt_eval = dict(
            eff_sku=alt_sku, eff_name=u['new_name'], eff_form=u['new_form'],
            p_live=u['p_live_alt'], v_gift=u['v_gift_alt'], c_gift=u['c_gift_alt'],
            c_prod=alt_c_prod, avail=alt_avail, ship48=alt_s48, stock_note=alt_snote,
            promo_daily=alt_promo_daily, stock_days=alt_days, disc=alt_disc,
            m_unit=alt_m_unit, raw_nm=alt_nm, est_units=u['est_units_alt'],
            est_gmv=alt_gmv, gross_contrib=alt_contrib, pp_triggered=False,
            price_gap=0.0, pp_payout=alt_pp_payout, post_pp_contrib=alt_contrib,
            post_pp_nm=alt_nm, alt_ok=alt_ok,
        )
        if alt_ok:
            upgraded = True
            eff = alt_eval

    all_fails = list(base_fails)
    if pp_fail and not upgraded:
        all_fails.append(f'价保净赔穿底(赔付{pp_payout:,.0f}>增量毛利{gross_contrib:,.0f}，无可改礼盒)')

    qualified = len(all_fails) == 0

    if not pp_triggered:
        pp_status = '未破双11底价(赔付¥0)'
    elif upgraded:
        pp_status = f'原SKU净赔({post_pp_contrib:,.0f}元)→PRM12-08改定制礼盒规避价保(¥0)'
    elif pp_fail:
        pp_status = f'破价净赔穿底({post_pp_contrib:,.0f}元)'
    else:
        pp_status = f'破价但赔付可控净赚(赔付{pp_payout:,.0f}→净赚{post_pp_contrib:,.0f}元)'

    if qualified:
        s1, n1 = score_gmv(eff['est_gmv'])
        s2, n2 = score_margin(eff['post_pp_nm'])
        s3, n3 = score_promo_cvr(eff['disc'], c['cvr'])
        s4, n4 = score_stock_safety(eff['stock_days'])
        s5, n5 = score_quality_risk(c['rating'], c['ret_rate'])
        comp_score = s1 + s2 + s3 + s4 + s5
        score_detail = [(s1, n1), (s2, n2), (s3, n3), (s4, n4), (s5, n5)]
    else:
        comp_score = 0
        score_detail = []

    return dict(
        sid=c['sid'], orig_sku=c['sku'], orig_name=c['name'], orig_form=c['form'],
        cat1=c['cat1'], cat2=c['cat2'], role=role,
        p_base=c['p_base'], c_fulfill=c['c_fulfill'],
        fee_rate=c['fee_rate'], ad_rate=c['ad_rate'],
        cvr=c['cvr'], rating=c['rating'], ret_rate=c['ret_rate'],
        p_11min=p_11min, q_protect=q_protect,
        orig_avail=avail, orig_ship48=ship48, orig_stock_note=stock_note,
        orig_stock_days=stock_days, orig_disc=disc, orig_m_unit=m_unit,
        orig_raw_nm=raw_nm, orig_est_units=c['est_units'], orig_est_gmv=est_gmv,
        orig_gross_contrib=gross_contrib, orig_pp_triggered=pp_triggered,
        orig_price_gap=price_gap, orig_pp_payout=pp_payout,
        orig_post_pp_contrib=post_pp_contrib, orig_post_pp_nm=post_pp_nm,
        upgraded=upgraded, alt_eval=alt_eval, eff=eff,
        pp_status=pp_status, fails=all_fails, qualified=qualified,
        comp_score=comp_score, score_detail=score_detail,
    )


EVAL = {c['sid']: evaluate_candidate(c) for c in CANDIDATES}

# 同坑位角色内排名（先按PRM12-06总分降序，再按扣价保净贡献降序、预估GMV降序、SKU升序）
ROLE_RANKINGS = {}
SELECTED_SIDS = set()
BACKUP_SIDS = set()
for role_name, quota in ROLE_QUOTA.items():
    pool = [sid for sid in SIDS if EVAL[sid]['role'] == role_name and EVAL[sid]['qualified']]
    pool.sort(key=lambda sid: (
        -EVAL[sid]['comp_score'],
        -EVAL[sid]['eff']['post_pp_contrib'],
        -EVAL[sid]['eff']['est_gmv'],
        EVAL[sid]['eff']['eff_sku'],
    ))
    ROLE_RANKINGS[role_name] = pool
    for idx, sid in enumerate(pool, 1):
        EVAL[sid]['role_rank'] = idx
        if idx <= quota:
            EVAL[sid]['final_decision'] = '入池（主坑位）'
            SELECTED_SIDS.add(sid)
        else:
            EVAL[sid]['final_decision'] = '合格备选（配额淘汰）'
            BACKUP_SIDS.add(sid)

for sid in SIDS:
    if not EVAL[sid]['qualified']:
        EVAL[sid]['role_rank'] = None
        EVAL[sid]['final_decision'] = '硬门槛淘汰'

SELECTED_LIST = [sid for role_name in ROLE_QUOTA for sid in ROLE_RANKINGS[role_name][:ROLE_QUOTA[role_name]]]
BACKUP_LIST = [sid for role_name in ROLE_QUOTA for sid in ROLE_RANKINGS[role_name][ROLE_QUOTA[role_name]:]]
REJECTED_LIST = [sid for sid in SIDS if not EVAL[sid]['qualified']]

# 整场16款入池合规检查 (PRM12-07)
PORTFOLIO_GMV = sum(EVAL[s]['eff']['est_gmv'] for s in SELECTED_LIST)
PORTFOLIO_GROSS_CONTRIB = sum(EVAL[s]['eff']['gross_contrib'] for s in SELECTED_LIST)
PORTFOLIO_PP_PAYOUT = sum(EVAL[s]['eff']['pp_payout'] for s in SELECTED_LIST)
PORTFOLIO_NET_CONTRIB = sum(EVAL[s]['eff']['post_pp_contrib'] for s in SELECTED_LIST)
PORTFOLIO_WEIGHTED_NM = PORTFOLIO_NET_CONTRIB / PORTFOLIO_GMV
PORTFOLIO_BUNDLES = sum(1 for s in SELECTED_LIST if EVAL[s]['eff']['eff_form'] == '组合礼盒')
PORTFOLIO_CAT1 = sorted({EVAL[s]['cat1'] for s in SELECTED_LIST})
SUBCAT_COUNTS = {}
for s in SELECTED_LIST:
    sc = EVAL[s]['cat2']
    SUBCAT_COUNTS[sc] = SUBCAT_COUNTS.get(sc, 0) + 1
MAX_SUBCAT_COUNT = max(SUBCAT_COUNTS.values())

assert len(SELECTED_LIST) == 16
assert len(BACKUP_LIST) == 4
assert len(REJECTED_LIST) == 12
assert PORTFOLIO_GMV >= PORTFOLIO_MIN_GMV
assert PORTFOLIO_WEIGHTED_NM >= PORTFOLIO_MIN_MARGIN
assert PORTFOLIO_BUNDLES >= PORTFOLIO_MIN_BUNDLES
assert len(PORTFOLIO_CAT1) >= PORTFOLIO_MIN_CATS
assert MAX_SUBCAT_COUNT <= MAX_SUBCAT_SLOTS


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
# 生成 5 份原始附件
# ============================================================
def generate_attachments():
    # ---------- 附件01：双12候选商品主档与坑位角色表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = []
    for c in CANDIDATES:
        u = c['upgrade']
        m_rows.append([
            c['sid'], c['sku'], c['name'], c['form'], c['cat1'], c['cat2'], c['role'],
            round(c['p_base'], 2), round(c['c_prod'], 2), round(c['c_fulfill'], 2), c['qc'],
            '是' if c['can_upgrade'] else '否',
            u['new_sku'] if u else '-'
        ])
    write_table(wb, '候选商品主档',
                f'棉朵BloomBaby 2025双12大促候选商品主档（锚点{ANCHOR_DATE}，共32款，币种CNY）',
                ['选品编号', 'SKU编码', '商品名称', '商品形态', '一级品类', '二级品类', '目标坑位角色',
                 '日常成交基准价(元)', '采购成本(元)', '单件履约成本(元)', '质检状态',
                 '是否备案改定制礼盒', '改制新SKU编码'],
                m_rows, [10, 16, 36, 10, 10, 12, 16, 16, 12, 16, 14, 16, 18])

    bom_rows = []
    for bsku, binfo in BUNDLE_BOMS.items():
        for comp_id, qty, uc in binfo['items']:
            cname = RAW_COMPONENTS[comp_id][0]
            bom_rows.append([bsku, comp_id, cname, qty, round(uc, 2), round(binfo['pkg_cost'], 2),
                             round(calc_bom_cost(bsku), 2)])
    write_table(wb, '组合礼盒BOM构成', '组合礼盒及改制定制礼盒组件BOM明细（采购成本可复算）',
                ['礼盒SKU编码', '组件编码', '组件名称', '单套用量', '组件采购单价(元)',
                 '定制包材费(元)', '礼盒合计采购成本(元)'],
                bom_rows, [20, 18, 34, 10, 16, 14, 18])

    upg_rows = []
    for c in CANDIDATES:
        if c['can_upgrade']:
            u = c['upgrade']
            upg_rows.append([
                c['sid'], c['sku'], u['new_sku'], u['new_name'], u['gift_comp'],
                u['gift_name'], round(u['v_gift_alt'], 2), round(u['c_gift_alt'], 2),
                round(u['pkg_extra'], 2), round(u['p_live_alt'], 2), u['est_units_alt'],
                round(u['daily_avg_alt'], 1), round(u['burst_alt'], 1)
            ])
    write_table(wb, '改机制定制礼盒备案参数', 'PRM12-08 预审批备案改机制定制礼盒规格与加赠参数',
                ['选品编号', '原裸品SKU', '改制新礼盒SKU', '改制礼盒名称', '加赠组件编码',
                 '加赠礼盒描述', '加赠公允零售价(元)', '加赠采购成本(元)', '额外礼盒包材(元)',
                 '改后拟报到手价(元)', '改后预估单坑件数', '改后日常日均销量', '改后大促爆发系数'],
                upg_rows, [10, 14, 20, 34, 18, 28, 16, 16, 16, 16, 16, 16, 16])

    write_table(wb, '字段口径说明', '候选商品主档与BOM字段口径说明',
                ['字段', '口径说明'], [
                    ['选品编号', 'S01~S32，共32款，涵盖9大母婴品类（纯人民币CNY结算）'],
                    ['目标坑位角色', '引流秒杀款/屯货核心爆品/高客单大件礼盒/利润连带款，对应不同毛利与GMV门槛'],
                    ['采购成本(元)', '单品为供货采购含税价；组合礼盒严格等于BOM各组件成本×用量+定制包材费之和'],
                    ['是否备案改定制礼盒', '预先经品牌营销中心与法务审批备案的大促定制礼盒规格，仅用于PRM12-05破价穿底合规替补'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件01_双12候选商品主档与坑位角色表.xlsx'))

    # ---------- 附件02：双12三仓备货库存与木桶组套表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    inv_rows = []
    for cid, (cname, hz, hn, hb, locked, reserved, s48, note) in RAW_COMPONENTS.items():
        av = hz + hn + hb - locked - reserved
        inv_rows.append([cid, cname, hz, hn, hb, locked, reserved, av, s48, note])
    write_table(wb, '单品与组件分仓现货',
                f'国内杭州/华南/华北三仓双12专项配额库存快照（{ANCHOR_DATE}）',
                ['组件/SKU编码', '商品/组件名称', '杭州总仓(件)', '华南广州仓(件)', '华北廊坊仓(件)',
                 '冻结/质检锁库(件)', '已预占未发(件)', '可净用现货(件)', '48h可发', '备货状态备注'],
                inv_rows, [18, 34, 12, 14, 14, 16, 14, 14, 10, 36])

    kit_rows = []
    for bsku, binfo in BUNDLE_BOMS.items():
        kits_avail, s48, bot_id, bot_note = stock_and_bottle(bsku)
        for comp_id, qty, _ in binfo['items']:
            av, cs48 = comp_avail(comp_id)
            kit_rows.append([
                bsku, comp_id, RAW_COMPONENTS[comp_id][0], av, qty, av // qty, cs48,
                kits_avail, s48, '短板组件' if comp_id == bot_id else '非短板'
            ])
    write_table(wb, '礼盒木桶短板核定明细', '组合礼盒及改制礼盒实际可组套数核定（木桶短板口径）',
                ['礼盒SKU编码', '组件编码', '组件名称', '组件可用现货(件)', '单套用量',
                 '该组件可支撑套数', '组件48h可发', '礼盒实际可组套数', '礼盒48h可发', '是否短板'],
                kit_rows, [20, 18, 32, 16, 10, 16, 12, 16, 12, 12])

    write_table(wb, '库存与组套口径说明', '三仓现货与礼盒木桶短板口径说明',
                ['口径项', '公式/定义'], [
                    ['可净用现货(件)', '杭州总仓+华南广州仓+华北廊坊仓 - 冻结/质检锁库 - 已预占未发订单'],
                    ['WMS专项锁定说明', '各候选单品及礼盒组件已在WMS双12专项库位切分独立锁仓配额，不存在跨坑位重复扣减'],
                    ['48h可发判定', '单品须48h可发=是；组合礼盒须全部BOM组件均48h可发=是，任一组件不可发则整套否'],
                    ['礼盒实际可组套数', 'min(floor(组件_i 可净用现货 / 单套用量_i))，受最缺组件短板锁死（木桶原则）'],
                    ['备货可售天数', '可用件数（或礼盒实际可组套数）÷ 大促预期日均销量（大促预期日均销量=日常日均×爆发系数，见附件03）'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件02_双12三仓备货库存与木桶组套表.xlsx'))

    # ---------- 附件03：双12拟报机制价格费用与流量预测表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    pr_rows = []
    for c in CANDIDATES:
        pr_rows.append([
            c['sid'], c['sku'], c['name'], round(c['p_live'], 2), c['mech_type'],
            c['gift_name'], round(c['v_gift'], 2), round(c['c_gift'], 2),
            f"{c['fee_rate']*100:.1f}%", f"{c['ad_rate']*100:.1f}%"
        ])
    write_table(wb, '拟报价格与机制让利', '双12专场拟报直播到手价、随单赠品及平台投流费率',
                ['选品编号', 'SKU编码', '商品名称', '拟报双12到手价(元)', '大促机制类型',
                 '随单常规赠品', '赠品公允零售价(元)', '赠品采购成本(元)',
                 '平台技术服务费率', '大促千川投流费率'],
                pr_rows, [10, 16, 36, 18, 12, 22, 16, 16, 16, 16])

    fc_rows = []
    for c in CANDIDATES:
        promo_daily = c['daily_avg'] * c['burst']
        fc_rows.append([
            c['sid'], c['sku'], c['name'], round(c['daily_avg'], 1), round(c['burst'], 1),
            round(promo_daily, 1), c['est_units'], f"{c['cvr']*100:.1f}%",
            f"{c['rating']*100:.1f}%", f"{c['ret_rate']*100:.1f}%"
        ])
    write_table(wb, '销量转化与历史口碑', '大促爆发日均销量预测、单坑成交预估及历史口碑指标',
                ['选品编号', 'SKU编码', '商品名称', '近30天日常日均销量', '类目大促爆发系数',
                 '大促预期日均销量', '双12预估单坑件数', '近30天直播CVR',
                 '近30天商品好评率', '近30天退货率'],
                fc_rows, [10, 16, 36, 16, 16, 16, 16, 14, 16, 14])

    write_table(wb, '机制与成本口径说明', '让利幅度、净毛利与爆发系数口径',
                ['项目', '公式与口径'], [
                    ['综合机制让利幅度', '(日常成交基准价P_base + 随单赠品公允价V_gift - 拟报双12到手价P_live) ÷ (P_base + V_gift)'],
                    ['大促单件净毛利(元)', 'P_live × (1 - 平台费率 - 千川投流费率) - 采购成本C_prod - 赠品成本C_gift - 单件履约成本C_fulfill'],
                    ['大促净毛利率(%)', '大促单件净毛利 ÷ 拟报双12到手价P_live'],
                    ['大促预期日均销量', '近30天日常日均销量 × 类目大促爆发系数，作为PRM12-02备货可售天数分母'],
                    ['单坑预估GMV(元)', '拟报双12到手价P_live × 双12预估单坑件数'],
                ], [22, 98])
    wb.save(os.path.join(ATT, '附件03_双12拟报机制价格费用与流量预测表.xlsx'))

    # ---------- 附件04：近30天双11价保与成交底价记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    w_rows = []
    for c in CANDIDATES:
        for wname, in_win, price, qty in c['waves']:
            w_rows.append([
                c['sid'], c['sku'], c['name'], wname, in_win, round(price, 2), qty
            ])
    write_table(wb, '近30天成交与价保窗明细',
                f'近30天（{WINDOW_30D}）双11各波段成交低价与12-12在保订单基数明细',
                ['选品编号', 'SKU编码', '商品名称', '成交波段', '12-12是否仍在30天价保窗内',
                 '波段成交最低单价(元)', '波段有效订单件数'],
                w_rows, [10, 16, 36, 26, 22, 18, 16])

    sum_rows = []
    for c in CANDIDATES:
        p11, qp = calc_pp_metrics(c)
        sum_rows.append([
            c['sid'], c['sku'], c['name'], round(p11, 2), qp,
            '30天价保期内同款比价按双11最低价核算'
        ])
    write_table(wb, '30天底价与价保基数汇总',
                f'32款SKU近30天双11最低价与仍在价保窗内（{PROTECT_WINDOW}）订单件数汇总',
                ['选品编号', 'SKU编码', '商品名称', '近30天双11最低价P_11min(元)',
                 '12-12在保期受影响件数Q_protect', '口径说明'],
                sum_rows, [10, 16, 36, 22, 24, 34])

    write_table(wb, '价保判定口径说明', '双12价保红线与赔付口径说明',
                ['口径项', '说明'], [
                    ['价保监测窗口', f'{WINDOW_30D}（距{ANCHOR_DATE}锁盘日近30天，涵盖双11抢先购与双11返场）'],
                    ['30天价保在保判定', f'平台30天价保自成交日起算：2025-11-05~11-11订单至{LIVE_DATE}已满30天过保；{PROTECT_WINDOW}订单在{LIVE_DATE}仍处30天价保窗内'],
                    ['破价触发条件', '拟报双12直播到手价 P_live < 近30天双11最低价 P_11min，即判定为破价触发价保'],
                    ['价保赔付总额', '价差 × 在保期受影响订单件数 Q_protect，其中 价差 = max(0, P_11min - P_live)'],
                    ['同款规避说明', '按平台规则，改用PRM12-08备案定制加赠礼盒新SKU编码且定价≥P_11min，不与原裸品触发同款自动退差赔付'],
                ], [22, 98])
    wb.save(os.path.join(ATT, '附件04_近30天双11价保与成交底价记录.xlsx'))

    # ---------- 附件05：双12大促选品规则与价保口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['PRM12-01', '候选池与坑位配比',
         '从32款候选（单品+组合礼盒）精选16款主坑位入池：引流秒杀款2款 + 屯货核心爆品6款 + 高客单大件礼盒5款 + 利润连带款3款，合计16款。',
         '严格按角色配额入池'],
        ['PRM12-02', '备货安全天数与木桶短板',
         '所有入池商品须48h可发=是，且备货可售天数≥10.0天（可用件数÷大促预期日均销量）；组合礼盒须按BOM各组件可支撑套数取最小值（木桶短板口径）核定实际可组套数。',
         '硬门槛，不达标直接淘汰'],
        ['PRM12-03', '大促机制让利幅度',
         '综合机制让利幅度=(日常基准价P_base+随单赠品公允价V_gift-拟报双12到手价P_live)÷(P_base+V_gift)，必须≥15.0%（直降不足15%但叠加加赠等效≥15%视为达标）。',
         '硬门槛，体现大促爆发力'],
        ['PRM12-04', '大促净毛利率与单坑GMV底线',
         '大促单件净毛利=P_live×(1-平台费率-投流费率)-采购成本-赠品成本-履约成本；严禁负毛利亏损坑位，且净毛利率须达角色底线（引流≥5%/屯货≥16%/大件礼盒≥20%/利润≥30%），单坑预估GMV须达角色底线（引流≥3万/屯货≥8万/大件≥10万/利润≥4万）。',
         '硬门槛，双指标均需达标'],
        ['PRM12-05', '30天双11价保红线与盈亏检验',
         '若P_live<近30天双11成交最低价P_11min，触发价保：价保赔付总额=(P_11min-P_live)×在保窗订单件数Q_protect；扣价保后净贡献=大促增量毛利-价保赔付总额。若净贡献>0且扣价保净毛利率仍达角色底线，判为「赔付可控净赚」允许原SKU入池；若净赔穿底或跌破毛利底线，须启用PRM12-08合规改定制礼盒入池，否则直接淘汰。',
         '核心风控与改机制分流'],
        ['PRM12-06', '合格池竞争力评分排序',
         '通过PRM12-02~05全部硬门槛的候选进入同角色竞争池，按100分制评分择优取前2/6/5/3名：单坑预估GMV体量30 + 扣价保净毛利率25 + 让利与CVR20 + 备货安全垫15 + 口碑风控10；同分依次按扣价保净贡献降序、预估GMV降序、SKU升序排序。',
         '20进16配额择优与替补归档'],
        ['PRM12-07', '整场货盘组合合规校验',
         '16款入池组合须同时满足：生效商品形态为组合礼盒≥4款（高客单大件礼盒角色含大件单品与定制礼盒，礼盒数按生效形态统计）、覆盖一级品类≥7个、同二级品类≤3款、整场预期总GMV≥220万元、整场加权扣价保净毛利率≥22.0%、48h可发100%。',
         '整场盘面底线验收'],
        ['PRM12-08', '合规改定制礼盒规避价保标准',
         '仅允许启用附件01预审批备案的新礼盒SKU编码；改后定价≥P_11min规避原裸品同款自动比价（赔付=0），且加赠后等效让利≥15%、含赠品木桶可组套天数≥10天、扣赠品成本后净毛利率与单坑GMV均达角色底线。',
         '禁止临时虚构无备案SKU'],
    ]
    write_table(wb, '选品规则总表', '棉朵BloomBaby 双12大促选品规则与价保口径 PRM12-01~08',
                ['规则编号', '规则名称', '规则正文', '执行说明'],
                rules, [12, 24, 102, 26])

    role_rows = [
        ['引流秒杀款', 2, '是', '≥10.0天', '≥15.0%', '≥5.0%（严禁负毛利）', '≥30,000元', '扣价保净贡献>0且净毛利率≥5%'],
        ['屯货核心爆品', 6, '是', '≥10.0天', '≥15.0%', '≥16.0%', '≥80,000元', '扣价保净贡献>0且净毛利率≥16%'],
        ['高客单大件礼盒', 5, '是', '≥10.0天', '≥15.0%', '≥20.0%', '≥100,000元', '扣价保净贡献>0且净毛利率≥20%'],
        ['利润连带款', 3, '是', '≥10.0天', '≥15.0%', '≥30.0%', '≥40,000元', '扣价保净贡献>0且净毛利率≥30%'],
    ]
    write_table(wb, '硬门槛与坑位配比矩阵', '各坑位角色配额与硬门槛准入阈值矩阵（PRM12-01~05）',
                ['坑位角色', '目标坑位数', '48h可发', '备货可售天数', '综合让利幅度',
                 '扣价保净毛利率底线', '单坑预估GMV底线', '价保盈亏校验要求'],
                role_rows, [16, 12, 10, 14, 14, 20, 18, 30])

    sc_dict = [
        ['单坑GMV体量(30分)', '单坑预估GMV', '≥250,000元', 30, '含改礼盒后生效GMV'],
        ['单坑GMV体量(30分)', '单坑预估GMV', '[150,000, 250,000)元', 24, '—'],
        ['单坑GMV体量(30分)', '单坑预估GMV', '[100,000, 150,000)元', 18, '—'],
        ['单坑GMV体量(30分)', '单坑预估GMV', '[50,000, 100,000)元', 12, '—'],
        ['单坑GMV体量(30分)', '单坑预估GMV', '<50,000元', 6, '—'],
        ['净毛利率贡献(25分)', '扣价保净毛利率', '≥32.0%', 25, '扣让利、扣点、投流、履约及价保后净毛利率'],
        ['净毛利率贡献(25分)', '扣价保净毛利率', '[25.0%, 32.0%)', 20, '—'],
        ['净毛利率贡献(25分)', '扣价保净毛利率', '[18.0%, 25.0%)', 15, '—'],
        ['净毛利率贡献(25分)', '扣价保净毛利率', '[10.0%, 18.0%)', 10, '—'],
        ['净毛利率贡献(25分)', '扣价保净毛利率', '<10.0%', 5, '—'],
        ['让利与转化(20分)', '综合让利幅度(10分)', '≥25.0%→10；[20%,25%)→8；[15%,20%)→5', 10, '满分10分'],
        ['让利与转化(20分)', '近30天直播CVR(10分)', '≥6.0%→10；[4.0%,6.0%)→8；[2.5%,4.0%)→5；<2.5%→2', 10, '满分10分'],
        ['备货安全垫(15分)', '可售天数', '≥20.0天→15；[15.0,20.0)天→12；[10.0,15.0)天→8', 15, '组合礼盒按木桶天数计'],
        ['口碑风控(10分)', '好评率与退货率', '好评≥97.5%且退货<8%→10；好评≥95%且退货<12%→6；其余→2', 10, '双指标同时满足'],
    ]
    write_table(wb, '竞争力评分分档表', 'PRM12-06 合格候选同角色竞争力评分分档表（满分100）',
                ['评价维度', '指标子项', '分档区间', '满分/得分', '备注'],
                sc_dict, [18, 18, 42, 12, 34])

    write_table(wb, '改机制与留痕字典', '交付台账审计留痕字段字典',
                ['留痕字段', '必填', '审计说明'], [
                    ['生效SKU与商品形态', '是', '未改制填原SKU；命中PRM12-08填新礼盒SKU并标注改制前原SKU'],
                    ['可用库存与可售天数', '是', '礼盒必须注明木桶短板组件及可组套数'],
                    ['综合让利幅度', '是', '加赠等效让利须列示赠品公允价与计算依据'],
                    ['扣价保净毛利与净贡献', '是', '包含破价赔付额扣减后的真实净贡献与净毛利率'],
                    ['硬门槛与淘汰归因', '是', '硬淘汰须列示未通过的全部规则条款；配额淘汰须列示角色排名'],
                    ['整场16款汇总KPI', '是', 'GMV/净贡献/加权净毛利率/礼盒数/品类覆盖/同二级上限校验'],
                ], [22, 10, 82])
    wb.save(os.path.join(ATT, '附件05_双12大促选品规则与价保口径.xlsx'))


# ============================================================
# 生成交付物：双12大促货盘筛选与价保审计台账（6个Sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 货盘筛选总览（32款全量）
    ov_rows = []
    for sid in SIDS:
        r = EVAL[sid]
        e = r['eff']
        ov_rows.append([
            sid, e['eff_sku'], e['eff_name'], e['eff_form'], r['role'],
            round(r['p_base'], 2), round(e['p_live'], 2), f"{e['disc']*100:.1f}%",
            round(e['stock_days'], 1), e['ship48'], f"{e['raw_nm']*100:.2f}%",
            round(e['est_gmv'], 2), round(r['p_11min'], 2), round(e['pp_payout'], 2),
            round(e['post_pp_contrib'], 2), f"{e['post_pp_nm']*100:.2f}%",
            '通过' if r['qualified'] else '不通过：' + '；'.join(r['fails']),
            '是（PRM12-08）' if r['upgraded'] else '否',
            r['comp_score'] if r['qualified'] else '-',
            f"{r['role']}#{r['role_rank']}" if r['role_rank'] else '-',
            r['final_decision']
        ])
    write_table(wb, '货盘筛选总览',
                f'棉朵BloomBaby 2025双12大促货盘筛选总览（32候选→16主坑位入池，锚点{ANCHOR_DATE}）',
                ['选品编号', '生效SKU编码', '生效商品名称', '生效形态', '坑位角色',
                 '日常基准价', '双12到手价', '综合让利', '备货天数', '48h可发', '大促净毛利率',
                 '预估GMV(元)', '双11底价', '价保赔付(元)', '扣价保净贡献(元)', '扣价保净毛利率',
                 '硬门槛判定', '是否改礼盒入池', '竞争力得分', '同角色排名', '最终结论'],
                ov_rows, [10, 18, 34, 10, 16, 12, 12, 10, 10, 10, 12, 14, 12, 14, 16, 14, 30, 14, 12, 16, 18])

    # Sheet 2: 硬门槛与备货审计（32款逐款体检）
    gate_rows = []
    for sid in SIDS:
        r = EVAL[sid]
        e = r['eff']
        min_nm = ROLE_MIN_MARGIN[r['role']]
        min_gmv = ROLE_MIN_GMV[r['role']]
        gate_rows.append([
            sid, r['orig_sku'], e['eff_sku'], r['role'],
            e['avail'], e['ship48'], round(e['promo_daily'], 1), round(e['stock_days'], 1),
            '达标' if (e['ship48'] == '是' and e['stock_days'] >= MIN_STOCK_DAYS) else '不达标',
            e['stock_note'],
            f"{e['disc']*100:.1f}%", '达标' if e['disc'] >= MIN_DISCOUNT_RATE else '不达标',
            f"{e['raw_nm']*100:.2f}%", f"≥{min_nm*100:.0f}%",
            '达标' if e['raw_nm'] >= min_nm else '不达标',
            round(e['est_gmv'], 2), f"≥{min_gmv:,.0f}",
            '达标' if e['est_gmv'] >= min_gmv else '不达标',
            '通过' if r['qualified'] else '；'.join(r['fails'])
        ])
    write_table(wb, '硬门槛与备货审计', '32款候选商品硬门槛与三仓木桶备货审计明细（PRM12-02~04）',
                ['选品编号', '原SKU', '生效SKU', '坑位角色', '可用件数/套数', '48h可发',
                 '大促预期日均', '备货可售天数', '备货判定', '三仓与木桶短板依据',
                 '综合让利', '让利≥15%', '大促净毛利率', '角色毛利底线', '毛利判定',
                 '预估GMV(元)', '角色GMV底线', 'GMV判定', '综合硬门槛结果'],
                gate_rows, [10, 14, 18, 16, 14, 10, 14, 12, 10, 36, 10, 10, 12, 12, 10, 14, 14, 10, 32])

    # Sheet 3: 价保红线与改机制测算（全量32款+改制前后对比）
    pp_rows = []
    for sid in SIDS:
        r = EVAL[sid]
        c = next(x for x in CANDIDATES if x['sid'] == sid)
        pp_rows.append([
            sid, r['orig_sku'], r['orig_name'], r['role'],
            round(c['p_live'], 2), round(r['p_11min'], 2),
            '是' if r['orig_pp_triggered'] else '否',
            round(r['orig_price_gap'], 2), r['q_protect'],
            round(r['orig_pp_payout'], 2), round(r['orig_gross_contrib'], 2),
            round(r['orig_post_pp_contrib'], 2), f"{r['orig_post_pp_nm']*100:.2f}%",
            '是' if r['upgraded'] else '否',
            r['eff']['eff_sku'] if r['upgraded'] else '-',
            round(r['eff']['p_live'], 2) if r['upgraded'] else '-',
            f"{r['eff']['disc']*100:.1f}%" if r['upgraded'] else '-',
            round(r['eff']['stock_days'], 1) if r['upgraded'] else '-',
            round(r['eff']['pp_payout'], 2) if r['upgraded'] else '-',
            round(r['eff']['post_pp_contrib'], 2) if r['upgraded'] else '-',
            f"{r['eff']['post_pp_nm']*100:.2f}%" if r['upgraded'] else '-',
            r['pp_status']
        ])
    write_table(wb, '价保红线与改机制测算',
                '30天双11最低价保红线测算与PRM12-08改定制礼盒前后对比（全部32款）',
                ['选品编号', '原SKU', '原商品名称', '坑位角色', '原拟报到手价', '双11最低价',
                 '是否破价', '单件价差', '在保件数Q', '原价保赔付(元)', '原增量毛利(元)',
                 '原扣价保净贡献', '原扣价保净毛利率', '启用改礼盒', '改制新SKU',
                 '改后到手价', '改后让利', '改后备货天数', '改后价保赔付',
                 '改后净贡献(元)', '改后净毛利率', '价保处置结论'],
                pp_rows, [10, 14, 32, 16, 12, 12, 10, 10, 12, 14, 14, 14, 14, 10, 18, 12, 10, 12, 12, 14, 12, 34])

    # Sheet 4: 竞争力评分与20进16排序
    rk_rows = []
    for role_name in ROLE_QUOTA:
        for sid in ROLE_RANKINGS[role_name]:
            r = EVAL[sid]
            e = r['eff']
            subs = r['score_detail']
            rk_rows.append([
                role_name, ROLE_QUOTA[role_name], r['role_rank'], sid, e['eff_sku'], e['eff_name'],
                subs[0][0], subs[1][0], subs[2][0], subs[3][0], subs[4][0], r['comp_score'],
                round(e['post_pp_contrib'], 2), round(e['est_gmv'], 2),
                f"{subs[0][1]}；{subs[1][1]}；{subs[2][1]}；{subs[3][1]}；{subs[4][1]}",
                r['final_decision']
            ])
    write_table(wb, '竞争力评分与20进16排序',
                '合格池20款同角色PRM12-06竞争力评分与20进16排序（16入池+4备选）',
                ['坑位角色', '角色配额', '角色内排名', '选品编号', '生效SKU', '生效商品名称',
                 'GMV体量(30)', '净毛利率(25)', '让利与CVR(20)', '备货垫(15)', '口碑风控(10)',
                 '竞争力总分', '扣价保净贡献(元)', '预估GMV(元)', '得分依据明细', '最终结论'],
                rk_rows, [16, 10, 12, 10, 18, 34, 12, 12, 14, 12, 12, 12, 16, 14, 56, 18])

    # Sheet 5: 入池16款最终货盘与结构
    sel_rows = []
    for idx, sid in enumerate(SELECTED_LIST, 1):
        r = EVAL[sid]
        e = r['eff']
        sel_rows.append([
            idx, r['role'], sid, e['eff_sku'], e['eff_name'], e['eff_form'],
            r['cat1'], r['cat2'], round(r['p_base'], 2), round(e['p_live'], 2),
            f"{e['disc']*100:.1f}%", e['est_units'], round(e['est_gmv'], 2),
            round(e['pp_payout'], 2), round(e['post_pp_contrib'], 2),
            f"{e['post_pp_nm']*100:.2f}%", round(e['stock_days'], 1),
            '改制定制礼盒避价保' if r['upgraded'] else ('价保可控净赚入池' if e['pp_payout'] > 0 else '常规直选入池')
        ])
    sel_rows.append([
        '合计', '16款主坑位(2/6/5/3)', '16款', '-', '整场双12巅峰专场入池合计',
        f"礼盒{PORTFOLIO_BUNDLES}款", f"覆盖{len(PORTFOLIO_CAT1)}大类", f"同二级最多{MAX_SUBCAT_COUNT}款",
        '-', '-', '-', sum(EVAL[s]['eff']['est_units'] for s in SELECTED_LIST),
        round(PORTFOLIO_GMV, 2), round(PORTFOLIO_PP_PAYOUT, 2),
        round(PORTFOLIO_NET_CONTRIB, 2), f"{PORTFOLIO_WEIGHTED_NM*100:.2f}%",
        '-', '全部满足PRM12-07整场约束'
    ])
    write_table(wb, '入池16款最终货盘与结构',
                f'双12大促最终16款主坑位入池货盘（总GMV {PORTFOLIO_GMV:,.0f}元 / 加权净毛利率 {PORTFOLIO_WEIGHTED_NM*100:.2f}%）',
                ['总序号', '坑位角色', '选品编号', '入池SKU', '入池商品名称', '商品形态',
                 '一级品类', '二级品类', '日常基准价', '双12到手价', '综合让利', '预估件数',
                 '预估GMV(元)', '价保赔付(元)', '扣价保净贡献(元)', '扣价保净毛利率',
                 '备货可售天数', '入池路径标记'],
                sel_rows, [8, 16, 10, 18, 36, 10, 10, 12, 12, 12, 10, 12, 14, 14, 16, 14, 12, 22])

    # Sheet 6: 关键判例与口径说明
    e09, e20 = EVAL['S09'], EVAL['S20']
    e08, e21 = EVAL['S08'], EVAL['S21']
    e06, e17, e26 = EVAL['S06'], EVAL['S17'], EVAL['S26']
    e14, e24, e19 = EVAL['S14'], EVAL['S24'], EVAL['S19']
    e04, e05, e15, e16, e25, e31, e32 = (EVAL[k] for k in ('S04', 'S05', 'S15', 'S16', 'S25', 'S31', 'S32'))
    case_rows = [
        ['价保改定制礼盒避比价入池（核心）', 'S09 / S20',
         (f"S09皇室羽柔拉拉裤原拟报{e09['eff']['p_live'] - 30:.0f}元破双11底价{e09['p_11min']:.0f}元，"
          f"在保{e09['q_protect']}件触发价保赔付{e09['orig_pp_payout']:,.0f}元致净赔{e09['orig_post_pp_contrib']:,.0f}元穿底；"
          f"按PRM12-08改制为{e09['eff']['eff_sku']}定制加赠4包柔巾礼盒（定价{e09['eff']['p_live']:.0f}元不破底价、赔付归0、"
          f"等效让利{e09['eff']['disc']*100:.1f}%、木桶{e09['eff']['stock_days']:.1f}天、净毛利率{e09['eff']['post_pp_nm']*100:.2f}%），"
          f"净贡献{e09['eff']['post_pp_contrib']:,.1f}元高分入池。"
          f"S20轻便婴儿车原拟报1199元破双11底价{e20['p_11min']:.0f}元，在保{e20['q_protect']}件赔付{e20['orig_pp_payout']:,.0f}元"
          f"致净赔{e20['orig_post_pp_contrib']:,.1f}元；改制为{e20['eff']['eff_sku']}五件套定制礼盒（定价{e20['eff']['p_live']:.0f}元、"
          f"等效让利{e20['eff']['disc']*100:.1f}%、木桶{e20['eff']['stock_days']:.1f}天、净毛利率{e20['eff']['post_pp_nm']*100:.2f}%），"
          f"净贡献{e20['eff']['post_pp_contrib']:,.1f}元入池。")],
        ['价保赔付可控净赚原SKU入池', 'S08 / S21',
         (f"S08婴儿柔巾12包箱拟报95元微破双11底价{e08['p_11min']:.0f}元，在保{e08['q_protect']}件赔付{e08['orig_pp_payout']:,.0f}元，"
          f"但大促增量毛利{e08['orig_gross_contrib']:,.0f}元，扣价保后仍净赚{e08['eff']['post_pp_contrib']:,.0f}元"
          f"（净毛利率{e08['eff']['post_pp_nm']*100:.2f}%≥16%），无需改礼盒直接入池。"
          f"S21安全座椅拟报1529元破{e21['p_11min']:.0f}元赔付{e21['orig_pp_payout']:,.0f}元，"
          f"扣价保后仍净赚{e21['eff']['post_pp_contrib']:,.1f}元（净毛利率{e21['eff']['post_pp_nm']*100:.2f}%≥20%），原SKU入池。")],
        ['价保净赔穿底且无礼盒直接淘汰', 'S06 / S17 / S26',
         (f"S06单只奶瓶（赔付{e06['orig_pp_payout']:,.0f}>增量毛利{e06['orig_gross_contrib']:,.0f}，净赔{e06['orig_post_pp_contrib']:,.0f}）、"
          f"S17奶瓶4只组（赔付{e17['orig_pp_payout']:,.0f}>增量毛利{e17['orig_gross_contrib']:,.0f}，净赔{e17['orig_post_pp_contrib']:,.0f}）、"
          f"S26天丝四件套（赔付{e26['orig_pp_payout']:,.0f}>增量毛利{e26['orig_gross_contrib']:,.0f}，净赔{e26['orig_post_pp_contrib']:,.0f}），"
          "三者均无预审批改制礼盒备案，按PRM12-05直接硬淘汰。")],
        ['礼盒组件木桶短板锁死可售天数', 'S14 / S24',
         (f"S14新生儿纸尿裤礼盒主品够16天，但定制外箱与手提袋仅{e14['eff']['avail']}套对应{e14['eff']['stock_days']:.1f}天<10天；"
          f"S24床围护栏主件够23天，但定制防撞条仅{e24['eff']['avail']}套对应{e24['eff']['stock_days']:.1f}天<10天，按PRM12-02木桶口径硬淘汰。")],
        ['加赠等效折算让利≥15%达标', 'S19',
         (f"S19乳胶床垫+四件套礼盒日常{e19['p_base']:.0f}元、双12到手{e19['eff']['p_live']:.0f}元，直降仅10.0%<15%，"
          f"但随单加赠公允价119元隔尿床笠后等效让利=(999+119-899)/(999+119)={e19['eff']['disc']*100:.1f}%≥15.0%，合规入池。")],
        ['其他硬门槛典型淘汰', 'S04/S05/S15/S16/S25/S31/S32',
         (f"S04护臀膏可售{e04['eff']['stock_days']:.1f}天<10天淘汰；S05柔湿巾9.9元秒杀净毛利率{e05['eff']['raw_nm']*100:.2f}%负毛利穿底淘汰；"
          f"S15奶粉2段新批次质检放行需72h+不满足48h可发淘汰；S16山楂棒让利{e16['eff']['disc']*100:.1f}%<15%淘汰；"
          f"S25背带礼盒GMV {e25['eff']['est_gmv']:,.0f}<10万淘汰；S31温奶器净毛利率{e31['eff']['raw_nm']*100:.2f}%<利润款30%底线淘汰；"
          f"S32护臀霜三支装GMV {e32['eff']['est_gmv']:,.0f}<4万淘汰。")],
        ['20进16合格备选配额淘汰', 'S03 / S13 / S23 / S30',
         "4款全部通过PRM12-02~05硬门槛，但按PRM12-06竞争力得分分别在引流(#3)、屯货(#7)、大件礼盒(#6)、利润连带(#4)受坑位配额2/6/5/3限制落入备选池，供突发断货应急替补。"],
        ['整场16款口径与数据血缘', 'PRM12-07',
         f"16款合计预估GMV={PORTFOLIO_GMV:,.2f}元(≥220万)、价保总赔付={PORTFOLIO_PP_PAYOUT:,.2f}元、扣价保总净贡献={PORTFOLIO_NET_CONTRIB:,.2f}元、加权扣价保净毛利率={PORTFOLIO_WEIGHTED_NM*100:.2f}%(≥22%)、礼盒{PORTFOLIO_BUNDLES}款(≥4，按生效形态=组合礼盒计)、覆盖{len(PORTFOLIO_CAT1)}大类(≥7)、同二级品类最高{MAX_SUBCAT_COUNT}款(≤3)。原始输入分别追溯附件01主档BOM/附件02三仓库存/附件03价格预测/附件04双11波段明细/附件05规则口径。"],
    ]
    write_table(wb, '关键判例与口径说明', '双12大促选品与价保风控关键判例及指标口径血缘',
                ['判例/口径类别', '涉及选品/依据', '详细判定与数据血缘说明'],
                case_rows, [26, 24, 108])

    wb.save(os.path.join(DEL, '双12大促货盘筛选与价保审计台账.xlsx'))


def build_stats():
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 2025双12大促巅峰专场爆发货盘筛选',
        anchor_date=ANCHOR_DATE,
        live_date=LIVE_DATE,
        currency=CURRENCY,
        candidate_count=len(CANDIDATES),
        qualified_count=len(SELECTED_LIST) + len(BACKUP_LIST),
        selected_count=len(SELECTED_LIST),
        backup_count=len(BACKUP_LIST),
        rejected_count=len(REJECTED_LIST),
        role_quota=ROLE_QUOTA,
        selected_sids=SELECTED_LIST,
        backup_sids=BACKUP_LIST,
        rejected_sids=REJECTED_LIST,
        upgraded_sids=[s for s in SIDS if EVAL[s]['upgraded']],
        pp_controllable_sids=[s for s in SELECTED_LIST if not EVAL[s]['upgraded'] and EVAL[s]['eff']['pp_payout'] > 0],
        pp_net_loss_rejected_sids=[s for s in REJECTED_LIST if EVAL[s]['orig_pp_triggered'] and EVAL[s]['orig_post_pp_contrib'] <= 0],
        portfolio=dict(
            total_gmv=round(PORTFOLIO_GMV, 2),
            gross_contrib=round(PORTFOLIO_GROSS_CONTRIB, 2),
            total_pp_payout=round(PORTFOLIO_PP_PAYOUT, 2),
            net_contrib=round(PORTFOLIO_NET_CONTRIB, 2),
            weighted_net_margin_pct=round(PORTFOLIO_WEIGHTED_NM * 100, 2),
            bundle_count=PORTFOLIO_BUNDLES,
            cat1_count=len(PORTFOLIO_CAT1),
            cat1_list=PORTFOLIO_CAT1,
            subcat_counts=SUBCAT_COUNTS,
            max_subcat_count=MAX_SUBCAT_COUNT,
        ),
        role_rankings=ROLE_RANKINGS,
        items={sid: dict(
            orig_sku=EVAL[sid]['orig_sku'],
            eff_sku=EVAL[sid]['eff']['eff_sku'],
            eff_name=EVAL[sid]['eff']['eff_name'],
            eff_form=EVAL[sid]['eff']['eff_form'],
            role=EVAL[sid]['role'],
            cat1=EVAL[sid]['cat1'],
            cat2=EVAL[sid]['cat2'],
            p_base=round(EVAL[sid]['p_base'], 2),
            orig_p_live=round(next(c for c in CANDIDATES if c['sid'] == sid)['p_live'], 2),
            eff_p_live=round(EVAL[sid]['eff']['p_live'], 2),
            eff_disc_pct=round(EVAL[sid]['eff']['disc'] * 100, 1),
            orig_stock_days=round(EVAL[sid]['orig_stock_days'], 1),
            eff_stock_days=round(EVAL[sid]['eff']['stock_days'], 1),
            eff_avail=EVAL[sid]['eff']['avail'],
            eff_ship48=EVAL[sid]['eff']['ship48'],
            orig_raw_nm_pct=round(EVAL[sid]['orig_raw_nm'] * 100, 2),
            eff_raw_nm_pct=round(EVAL[sid]['eff']['raw_nm'] * 100, 2),
            eff_est_units=EVAL[sid]['eff']['est_units'],
            eff_est_gmv=round(EVAL[sid]['eff']['est_gmv'], 2),
            p_11min=round(EVAL[sid]['p_11min'], 2),
            q_protect=EVAL[sid]['q_protect'],
            orig_pp_payout=round(EVAL[sid]['orig_pp_payout'], 2),
            orig_gross_contrib=round(EVAL[sid]['orig_gross_contrib'], 2),
            orig_post_pp_contrib=round(EVAL[sid]['orig_post_pp_contrib'], 2),
            eff_pp_payout=round(EVAL[sid]['eff']['pp_payout'], 2),
            eff_post_pp_contrib=round(EVAL[sid]['eff']['post_pp_contrib'], 2),
            eff_post_pp_nm_pct=round(EVAL[sid]['eff']['post_pp_nm'] * 100, 2),
            upgraded=EVAL[sid]['upgraded'],
            qualified=EVAL[sid]['qualified'],
            fails=EVAL[sid]['fails'],
            comp_score=EVAL[sid]['comp_score'],
            score_parts=[x[0] for x in EVAL[sid]['score_detail']],
            role_rank=EVAL[sid]['role_rank'],
            final_decision=EVAL[sid]['final_decision'],
            pp_status=EVAL[sid]['pp_status'],
        ) for sid in SIDS},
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
    print('selected(16)=', SELECTED_LIST)
    print('backup(4)=', BACKUP_LIST)
    print('rejected(12)=', REJECTED_LIST)
    print('upgraded=', stats['upgraded_sids'])
    print('pp_controllable=', stats['pp_controllable_sids'])
    print('portfolio=', json.dumps(stats['portfolio'], ensure_ascii=False))


if __name__ == '__main__':
    main()
