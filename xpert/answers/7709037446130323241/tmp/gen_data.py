#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446130323241 归集可变经营成本（P2 meta_hit=false）
# 场景：棉朵BloomBaby国内全渠道（天猫/京东/抖音/拼多多/小程序）2025-11月双11大促期
# 可变经营成本归集、混合成本固变剥离、固定期间费用剔除、分渠道UE指标与固变误归偏差纠偏测算。
# 时间锚点：2025-12-03（核算2025-11-01~11-30全月账目，纯CNY人民币口径）。
# 与T9（7709037494033764132，跨境五站点多币种可变成本归集与异常成本隔离）刻意差异化。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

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

TID = '7709037446130323241'
ANCHOR_DATE = '2025-12-03'
PERIOD = '2025-11-01~2025-11-30'

# 渠道主列表（固定顺序）
CHANNEL_ORDER = ['天猫', '京东', '抖音', '拼多多', '小程序']
CH_CODE = {'天猫': 'TM', '京东': 'JD', '抖音': 'DY', '拼多多': 'PDD', '小程序': 'MP'}
CH_FULL = {
    '天猫': '天猫棉朵官方旗舰店',
    '京东': '京东棉朵母婴旗舰店',
    '抖音': '抖音棉朵官方店及达播矩阵',
    '拼多多': '拼多多棉朵品牌旗舰店',
    '小程序': '棉朵BloomBaby私域商城小程序',
}

# SKU主数据（源自棉朵BloomBaby国内现货SKU清单，单位COGS为人民币含税进价/未税口径统一为会计核算成本）
# (sku, name, cat, is_big, unit_cogs)
SKUS = [
    ('NB-DB01', '纸尿裤日用NB(箱装)', '消耗品', '否', 22.00),
    ('NB-Pull', '拉拉裤NB(箱装)', '消耗品', '否', 28.00),
    ('FW-80', '婴儿湿巾80抽×3包', '消耗品', '否', 11.00),
    ('BF-250', '防胀气奶瓶250ml', '喂养', '否', 18.00),
    ('FM-02', '辅食料理机', '喂养', '否', 165.00),
    ('BS-300', '二类婴儿洗发沐浴', '洗护', '否', 15.00),
    ('CM-50', '护臀膏50ml', '洗护', '否', 12.00),
    ('TK-100', '早教积木100pcs', '玩具', '否', 44.00),
    ('BB-1000', '轻便婴儿车', '出行', '是', 580.00),
    ('CS-200', '提篮式安全座椅', '出行', '是', 410.00),
]
SKU_MAP = {s[0]: dict(sku=s[0], name=s[1], cat=s[2], is_big=s[3], cogs=s[4]) for s in SKUS}

# VC-02 口径参数（与附件05严格一致）
RESALABLE_RECOVERY_RATE = 0.95  # 可二次销售退货按原采购成本95%回库冲减库存（5%质检复包折损留存净COGS）
DAMAGED_SALVAGE_RATE = 0.10     # 不可售损毁退货按原采购成本10%废品变价回收，90%净损毁转入不可售损毁科目

# ============================================================
# 1. 原始输入数据：分渠道订单与包裹单量（附件02 Sheet1 输入）
# ============================================================
# 约束：有效成交单数合计=75000；非抖音四渠道合计=60000；
# 出库总包裹 = 有效成交单数 + 已发退货单数 = 常规出库包裹数 + 大件出库包裹数
CHANNEL_ORDERS = {
    '天猫': dict(paid_orders=28000, pre_cancel=1800, post_return=2200, effective_orders=24000,
                 reg_pkgs=24600, big_pkgs=1600, remote_pkgs=1050, insured_orders=25000,
                 pre_cancel_amt=468000.00, post_return_amt=572000.00),
    '京东': dict(paid_orders=15500, pre_cancel=700, post_return=800, effective_orders=14000,
                 reg_pkgs=13500, big_pkgs=1300, remote_pkgs=450, insured_orders=14000,
                 pre_cancel_amt=203000.00, post_return_amt=232000.00),
    '抖音': dict(paid_orders=21500, pre_cancel=3000, post_return=3500, effective_orders=15000,
                 reg_pkgs=18000, big_pkgs=500, remote_pkgs=920, insured_orders=18500,
                 pre_cancel_amt=600000.00, post_return_amt=700000.00),
    '拼多多': dict(paid_orders=20000, pre_cancel=1100, post_return=1900, effective_orders=17000,
                   reg_pkgs=18900, big_pkgs=0, remote_pkgs=680, insured_orders=18900,
                   pre_cancel_amt=104500.00, post_return_amt=180500.00),
    '小程序': dict(paid_orders=5300, pre_cancel=100, post_return=200, effective_orders=5000,
                   reg_pkgs=5000, big_pkgs=200, remote_pkgs=100, insured_orders=4000,
                   pre_cancel_amt=32000.00, post_return_amt=64000.00),
}

# ============================================================
# 2. 原始输入数据：分渠道×SKU销售与退货核销明细（附件02 Sheet2 输入）
# 字段：(channel, sku, sold_units, resalable_ret_units, damaged_ret_units, unit_net_price)
# 注：大件SKU(BB-1000, CS-200)每台独立成包，三类件数之和严格等于 CHANNEL_ORDERS[ch]['big_pkgs']
# ============================================================
SKU_CHANNEL_RAW = [
    # 天猫（有效24000单，大件出库1600件，净销售额目标约624万）
    ('天猫', 'NB-DB01', 9600, 620, 140, 68.00),
    ('天猫', 'NB-Pull', 7800, 500, 110, 88.00),
    ('天猫', 'FW-80', 6200, 180, 40, 36.00),
    ('天猫', 'BF-250', 3400, 180, 30, 66.00),
    ('天猫', 'FM-02', 2400, 220, 40, 460.00),
    ('天猫', 'BS-300', 4200, 160, 40, 58.00),
    ('天猫', 'CM-50', 4600, 120, 30, 48.00),
    ('天猫', 'TK-100', 2800, 110, 20, 158.00),
    ('天猫', 'BB-1000', 980, 70, 10, 1380.00),
    ('天猫', 'CS-200', 500, 30, 10, 990.00),

    # 京东（有效14000单，大件出库1300件，净销售额目标约412万）
    ('京东', 'NB-DB01', 5200, 180, 40, 69.00),
    ('京东', 'NB-Pull', 4400, 160, 30, 89.00),
    ('京东', 'FW-80', 3100, 60, 10, 36.00),
    ('京东', 'BF-250', 1800, 60, 10, 68.00),
    ('京东', 'FM-02', 1900, 110, 20, 468.00),
    ('京东', 'BS-300', 2200, 60, 10, 59.00),
    ('京东', 'CM-50', 2100, 40, 10, 49.00),
    ('京东', 'TK-100', 1600, 60, 10, 160.00),
    ('京东', 'BB-1000', 760, 40, 10, 1390.00),
    ('京东', 'CS-200', 460, 20, 10, 990.00),

    # 抖音（有效15000单，大件出库500件，高退货含已拆封损毁，净销售额目标约302万）
    ('抖音', 'NB-DB01', 6400, 1050, 320, 65.00),
    ('抖音', 'NB-Pull', 5800, 980, 280, 84.00),
    ('抖音', 'FW-80', 5400, 320, 110, 34.00),
    ('抖音', 'BF-250', 2100, 220, 60, 64.00),
    ('抖音', 'FM-02', 1600, 360, 90, 449.00),
    ('抖音', 'BS-300', 2600, 240, 70, 56.00),
    ('抖音', 'CM-50', 2900, 180, 60, 46.00),
    ('抖音', 'TK-100', 1800, 160, 40, 152.00),
    ('抖音', 'BB-1000', 260, 40, 10, 1350.00),
    ('抖音', 'CS-200', 160, 20, 10, 960.00),

    # 拼多多（有效17000单，大件0件，主打刚需引流与低毛利耗材，净销售额目标约161万）
    ('拼多多', 'NB-DB01', 8400, 680, 180, 58.00),
    ('拼多多', 'NB-Pull', 6800, 560, 140, 76.00),
    ('拼多多', 'FW-80', 8200, 320, 90, 30.00),
    ('拼多多', 'BF-250', 2200, 140, 40, 56.00),
    ('拼多多', 'BS-300', 2400, 120, 40, 50.00),
    ('拼多多', 'CM-50', 2600, 100, 30, 42.00),

    # 小程序（有效5000单，大件出库200件，高复购高客单低退货，净销售额目标约162万）
    ('小程序', 'NB-DB01', 1800, 40, 10, 70.00),
    ('小程序', 'NB-Pull', 2000, 40, 10, 90.00),
    ('小程序', 'FW-80', 1600, 20, 0, 36.00),
    ('小程序', 'BF-250', 900, 20, 0, 68.00),
    ('小程序', 'FM-02', 950, 20, 10, 470.00),
    ('小程序', 'BS-300', 1400, 20, 10, 60.00),
    ('小程序', 'CM-50', 1500, 20, 0, 50.00),
    ('小程序', 'TK-100', 1100, 20, 0, 162.00),
    ('小程序', 'BB-1000', 110, 10, 0, 1400.00),
    ('小程序', 'CS-200', 80, 0, 0, 1000.00),
]

# ============================================================
# 3. 原始输入数据：履约包材/快递/运费险/赠品/平台费/效果投流（附件04 输入）
# ============================================================
# 单件/单包直接履约费率（CNY）
PKG_MAT_REG_RATE = 2.20    # 常规瓦楞纸箱/防水袋/气泡膜/面单 ¥2.20/包
PKG_MAT_BIG_RATE = 14.50   # 大件五层加厚纸箱/护角缠绕膜 ¥14.50/包
FREIGHT_BASE_RATE = 5.60   # 普件基础首重快递费 ¥5.60/包（按出库总包裹或常规包裹？按常规包裹及大件外所有出库包裹的基础分拣干线? 设：全部出库包裹基础干线首重或仅常规包裹？设：仅常规80,000包裹走中通圆通基础快递 ¥5.60/包；大件3,600件走顺丰/德邦大件重货专递 ¥42.00/件，互斥清晰！）
FREIGHT_BIG_RATE = 42.00   # 大件顺丰/德邦专递及重货续重 ¥42.00/件
FREIGHT_REMOTE_RATE = 12.00  # 偏远六省（新/藏/青/宁/蒙/甘偏远网点）附加续重 ¥12.00/包

INSURANCE_RATE = {'天猫': 1.80, '京东': 1.50, '抖音': 3.20, '拼多多': 2.40, '小程序': 1.20}

# 随单赠品发放明细（按有效成交订单发放）
# 湿巾10抽便携装 ¥1.60/份，护臀膏5g体验装 ¥2.40/份
GIFT_UNITS = {
    '天猫': dict(wipes_10=16000, cream_5g=8000),
    '京东': dict(wipes_10=8000, cream_5g=5000),
    '抖音': dict(wipes_10=14000, cream_5g=6000),
    '拼多多': dict(wipes_10=15000, cream_5g=4000),
    '小程序': dict(wipes_10=4500, cream_5g=3500),
}
GIFT_PRICE = {'wipes_10': 1.60, 'cream_5g': 2.40}

# 平台技术服务费/支付费率（按净销售额结算）
PLATFORM_FEE_RATE = {'天猫': 0.050, '京东': 0.060, '抖音': 0.040, '拼多多': 0.010, '小程序': 0.006}

# 随单效果投放广告费（CNY，按各渠道推广后台11月实际消耗入账）
AD_SPEND = {
    '天猫': ('万相台无界/直通车', 748800.00),
    '京东': ('京准通/京东快车', 398000.00),
    '抖音': ('巨量千川信息流/自播', 528000.00),
    '拼多多': ('多多搜索/多多场景', 246000.00),
    '小程序': ('微信朋友圈/搜一搜直购', 68000.00),
}

# ============================================================
# 4. 原始输入数据：混合成本合同与业务动因（附件03 输入）
# ============================================================
# GL-21: 华东智服外包客服（覆盖 天猫/京东/拼多多/小程序）
CS_MAIN_CHANNELS = ['天猫', '京东', '拼多多', '小程序']
CS_MAIN_TICKETS = {'天猫': 30000, '京东': 15000, '拼多多': 20000, '小程序': 5000}  # sum=70000
CS_MAIN_CONTRACT = dict(seats=50, seat_salary=4200.00, baseline=40000,
                        tier1_cap=60000, tier1_rate=1.80, tier2_rate=2.70)

# GL-22: 抖音专属直播外包客服
CS_DY_TICKETS = 20000
CS_DY_CONTRACT = dict(fixed_team_salary=37500.00, baseline=8000, over_rate=2.20)

# GL-23: 杭州主仓云仓（常规包裹80,000包）
WH_REG_CONTRACT = dict(area_sqm=3000, rent_per_sqm=50.00, baseline=60000,
                       base_rate=2.10, over_rate=2.90)

# GL-24: 嘉兴大件分拨云仓（大件3,600件）
WH_BIG_CONTRACT = dict(fixed_rent=45000.00, baseline=2400,
                       base_rate=9.00, over_rate=12.00)

# GL-25 & GL-26: 达人直播专场明细（8场：抖音6场对应GL-25，天猫2场对应GL-26）
KOL_SESSIONS = [
    # (session_id, date, channel, kol_name, kol_tier, fixed_slot_fee, net_gmv, comm_rate)
    ('KOL-1101', '2025-11-02', '抖音', '宝妈小鹿严选', '头部达播', 45000.00, 480000.00, 0.16),
    ('KOL-1102', '2025-11-05', '抖音', '暖暖育儿家', '头部达播', 40000.00, 420000.00, 0.15),
    ('KOL-1103', '2025-11-09', '抖音', '甜甜妈咪好物', '腰部达播', 25000.00, 280000.00, 0.14),
    ('KOL-1104', '2025-11-11', '抖音', '米粒母婴测评室', '头部达播', 35000.00, 450000.00, 0.15),
    ('KOL-1105', '2025-11-14', '抖音', '糖豆亲子生活', '腰部达播', 20000.00, 220000.00, 0.13),
    ('KOL-1106', '2025-11-18', '抖音', '果果辅食工坊', '垂类达播', 15000.00, 150000.00, 0.12),
    ('KOL-1107', '2025-11-10', '天猫', '知心孕育官播特邀', '育儿KOL', 20000.00, 380000.00, 0.10),
    ('KOL-1108', '2025-11-11', '天猫', '早教研究所长', '育儿KOL', 16000.00, 260000.00, 0.10),
]

# ============================================================
# 5. 原始输入数据：严格剔除的固定期间费用（GL-27~GL-32）
# ============================================================
FIXED_PERIOD_EXPENSES = [
    ('GL-27', '2025-11-30', '研发费用-人工薪酬', '杭州总部产品研发/安全检测与品控团队11月薪酬及社保', '商品中心', '总部/隔离', 318000.00, 'PZ-202511-027', '按月计薪的固定研发人力支出，与11月电商出库单量无关'),
    ('GL-28', '2025-11-30', '管理费用-人工与办公', '总部财务法务及行政管理部门11月薪酬与园区办公物业费', '财务法务部', '总部/隔离', 265000.00, 'PZ-202511-028', '总部职能管理部门固定薪酬及办公开支，不随渠道订单波动'),
    ('GL-29', '2025-11-05', '销售费用-门店固定租赁', '上海静安与成都太古里线下体验店11月固定铺租及水电物业费', '线下体验店', '总部/线下隔离', 186000.00, 'PZ-202511-029', '线下2家直营体验店固定商业铺租与水电，非线上五渠道可变成本'),
    ('GL-30', '2025-11-30', '销售费用-门店固定运营', '上海/成都线下体验店导购固定底薪与常设样机陈列折旧费', '线下体验店', '总部/线下隔离', 94000.00, 'PZ-202511-030', '线下实体门店固定导购人工与展陈摊销，严格隔离在五线上渠道之外'),
    ('GL-31', '2025-11-28', '管理费用-IT系统摊销', 'ERP/WMS/CRM及财务SaaS软件年度许可费11月月度摊销', '信息系统部', '总部/隔离', 52000.00, 'PZ-202511-031', '年度软件订阅按月直线摊销，不随订单量增减变化'),
    ('GL-32', '2025-11-15', '销售费用-品牌广告代言', '母婴品牌形象代言人年度合约11月摊销及一线城市梯媒品牌硬广', '品牌营销中心', '总部/隔离', 420000.00, 'PZ-202511-032', '品牌建设类固定合约及户外硬广投入，非随单效果投放'),
]


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


# ============================================================
# 核心复算引擎：由原始数据逐层推算每渠道成本、固变拆分、总账对平及偏差纠偏
# ============================================================
def compute_all():
    # Step A: SKU×渠道销售、COGS与损毁复算
    sku_rows_calc = []
    ch_sales = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_cogs_reg = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_cogs_big = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_cogs_gross = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_resalable_recovery = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_resalable_loss = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_damaged_gross = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_damaged_salvage = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_damaged_net = {ch: 0.0 for ch in CHANNEL_ORDER}
    ch_big_units_check = {ch: 0 for ch in CHANNEL_ORDER}

    for ch, sku, sold_u, res_u, dmg_u, net_price in SKU_CHANNEL_RAW:
        meta = SKU_MAP[sku]
        uc = meta['cogs']
        shipped_u = sold_u + res_u + dmg_u
        if meta['is_big'] == '是':
            ch_big_units_check[ch] += shipped_u
        net_sale = r2(sold_u * net_price)
        gross_cogs = r2(shipped_u * uc)
        res_rec = r2(res_u * uc * RESALABLE_RECOVERY_RATE)
        res_loss = r2(res_u * uc * (1.0 - RESALABLE_RECOVERY_RATE))
        dmg_gross = r2(dmg_u * uc)
        dmg_salv = r2(dmg_u * uc * DAMAGED_SALVAGE_RATE)
        dmg_net = r2(dmg_gross - dmg_salv)
        # 净销售COGS = 有效成交COGS + 可售退货5%质检复包折损 = gross_cogs - res_rec - dmg_gross
        net_cogs = r2(sold_u * uc + res_loss)
        assert abs((gross_cogs - res_rec - dmg_gross) - net_cogs) < 0.02

        ch_sales[ch] = r2(ch_sales[ch] + net_sale)
        ch_cogs_gross[ch] = r2(ch_cogs_gross[ch] + gross_cogs)
        ch_resalable_recovery[ch] = r2(ch_resalable_recovery[ch] + res_rec)
        ch_resalable_loss[ch] = r2(ch_resalable_loss[ch] + res_loss)
        ch_damaged_gross[ch] = r2(ch_damaged_gross[ch] + dmg_gross)
        ch_damaged_salvage[ch] = r2(ch_damaged_salvage[ch] + dmg_salv)
        ch_damaged_net[ch] = r2(ch_damaged_net[ch] + dmg_net)
        if meta['is_big'] == '是':
            ch_cogs_big[ch] = r2(ch_cogs_big[ch] + net_cogs)
        else:
            ch_cogs_reg[ch] = r2(ch_cogs_reg[ch] + net_cogs)

        sku_rows_calc.append(dict(
            channel=ch, sku=sku, name=meta['name'], cat=meta['cat'], is_big=meta['is_big'],
            unit_cogs=uc, unit_net_price=net_price, sold_units=sold_u,
            resalable_units=res_u, damaged_units=dmg_u, shipped_units=shipped_u,
            net_sales=net_sale, gross_cogs=gross_cogs, resalable_recovery=res_rec,
            resalable_loss=res_loss, damaged_gross=dmg_gross, damaged_salvage=dmg_salv,
            damaged_net=dmg_net, net_cogs=net_cogs,
        ))

    for ch in CHANNEL_ORDER:
        assert ch_big_units_check[ch] == CHANNEL_ORDERS[ch]['big_pkgs'], f'{ch} big pkg mismatch'

    # Step B: 履约、包材、赠品、运费险、平台费、广告费分渠道复算
    ch_pkg_reg = {ch: r2(CHANNEL_ORDERS[ch]['reg_pkgs'] * PKG_MAT_REG_RATE) for ch in CHANNEL_ORDER}
    ch_pkg_big = {ch: r2(CHANNEL_ORDERS[ch]['big_pkgs'] * PKG_MAT_BIG_RATE) for ch in CHANNEL_ORDER}
    ch_fr_base = {ch: r2(CHANNEL_ORDERS[ch]['reg_pkgs'] * FREIGHT_BASE_RATE) for ch in CHANNEL_ORDER}
    ch_fr_big = {ch: r2(CHANNEL_ORDERS[ch]['big_pkgs'] * FREIGHT_BIG_RATE) for ch in CHANNEL_ORDER}
    ch_fr_rem = {ch: r2(CHANNEL_ORDERS[ch]['remote_pkgs'] * FREIGHT_REMOTE_RATE) for ch in CHANNEL_ORDER}
    ch_ins = {ch: r2(CHANNEL_ORDERS[ch]['insured_orders'] * INSURANCE_RATE[ch]) for ch in CHANNEL_ORDER}
    ch_gift = {
        ch: r2(GIFT_UNITS[ch]['wipes_10'] * GIFT_PRICE['wipes_10'] +
               GIFT_UNITS[ch]['cream_5g'] * GIFT_PRICE['cream_5g'])
        for ch in CHANNEL_ORDER
    }
    ch_plat_fee = {ch: r2(ch_sales[ch] * PLATFORM_FEE_RATE[ch]) for ch in CHANNEL_ORDER}
    ch_ad = {ch: AD_SPEND[ch][1] for ch in CHANNEL_ORDER}

    # Step C: 混合成本固变剥离与分渠道归集
    # 1) GL-21 华东智服（TM/JD/PDD/MP）
    cs_main_fixed = r2(CS_MAIN_CONTRACT['seats'] * CS_MAIN_CONTRACT['seat_salary'])  # 210000
    cs_main_total_tkt = sum(CS_MAIN_TICKETS.values())  # 70000
    t1_qty = max(0, min(cs_main_total_tkt, CS_MAIN_CONTRACT['tier1_cap']) - CS_MAIN_CONTRACT['baseline'])
    t2_qty = max(0, cs_main_total_tkt - CS_MAIN_CONTRACT['tier1_cap'])
    cs_main_var_total = r2(t1_qty * CS_MAIN_CONTRACT['tier1_rate'] + t2_qty * CS_MAIN_CONTRACT['tier2_rate'])
    cs_main_rate = cs_main_var_total / cs_main_total_tkt  # exact 0.90
    ch_cs_var = {ch: (r2(CS_MAIN_TICKETS[ch] * cs_main_rate) if ch in CS_MAIN_TICKETS else 0.0)
                 for ch in CHANNEL_ORDER}

    # 2) GL-22 抖音专属客服
    cs_dy_fixed = CS_DY_CONTRACT['fixed_team_salary']  # 37500
    cs_dy_over = max(0, CS_DY_TICKETS - CS_DY_CONTRACT['baseline'])
    cs_dy_var_total = r2(cs_dy_over * CS_DY_CONTRACT['over_rate'])  # 26400
    ch_cs_var['抖音'] = cs_dy_var_total

    # 3) GL-23 杭州主仓云仓（常规包裹）
    wh_reg_fixed = r2(WH_REG_CONTRACT['area_sqm'] * WH_REG_CONTRACT['rent_per_sqm'])  # 150000
    total_reg_pkgs = sum(CHANNEL_ORDERS[ch]['reg_pkgs'] for ch in CHANNEL_ORDER)  # 80000
    wh_reg_base_qty = min(total_reg_pkgs, WH_REG_CONTRACT['baseline'])
    wh_reg_over_qty = max(0, total_reg_pkgs - WH_REG_CONTRACT['baseline'])
    wh_reg_base_amt = r2(wh_reg_base_qty * WH_REG_CONTRACT['base_rate'])
    wh_reg_over_amt = r2(wh_reg_over_qty * WH_REG_CONTRACT['over_rate'])
    wh_reg_var_total = r2(wh_reg_base_amt + wh_reg_over_amt)  # 184000
    wh_reg_blend_rate = wh_reg_var_total / total_reg_pkgs  # exact 2.30
    ch_wh_reg_var = {ch: r2(CHANNEL_ORDERS[ch]['reg_pkgs'] * wh_reg_blend_rate) for ch in CHANNEL_ORDER}
    # 运营漏算用：仅计基础单价2.10，遗漏阶梯溢价 (2.30-2.10)=0.20/包
    ch_wh_reg_ops_base = {ch: r2(CHANNEL_ORDERS[ch]['reg_pkgs'] * WH_REG_CONTRACT['base_rate']) for ch in CHANNEL_ORDER}
    ch_wh_reg_stepup = {ch: r2(ch_wh_reg_var[ch] - ch_wh_reg_ops_base[ch]) for ch in CHANNEL_ORDER}

    # 4) GL-24 嘉兴大件分拨云仓
    wh_big_fixed = WH_BIG_CONTRACT['fixed_rent']  # 45000
    total_big_pkgs = sum(CHANNEL_ORDERS[ch]['big_pkgs'] for ch in CHANNEL_ORDER)  # 3600
    wh_big_base_qty = min(total_big_pkgs, WH_BIG_CONTRACT['baseline'])
    wh_big_over_qty = max(0, total_big_pkgs - WH_BIG_CONTRACT['baseline'])
    wh_big_base_amt = r2(wh_big_base_qty * WH_BIG_CONTRACT['base_rate'])
    wh_big_over_amt = r2(wh_big_over_qty * WH_BIG_CONTRACT['over_rate'])
    wh_big_var_total = r2(wh_big_base_amt + wh_big_over_amt)  # 36000
    wh_big_blend_rate = wh_big_var_total / total_big_pkgs  # exact 10.00
    ch_wh_big_var = {ch: r2(CHANNEL_ORDERS[ch]['big_pkgs'] * wh_big_blend_rate) for ch in CHANNEL_ORDER}
    ch_wh_big_ops_base = {ch: r2(CHANNEL_ORDERS[ch]['big_pkgs'] * WH_BIG_CONTRACT['base_rate']) for ch in CHANNEL_ORDER}
    ch_wh_big_stepup = {ch: r2(ch_wh_big_var[ch] - ch_wh_big_ops_base[ch]) for ch in CHANNEL_ORDER}

    # 5) GL-25 抖音达人直播 & GL-26 天猫外联达人
    kol_rows = []
    kol_dy_fixed = 0.0
    kol_dy_comm = 0.0
    kol_tm_fixed = 0.0
    kol_tm_comm = 0.0
    for sid, dt, ch, kname, ktier, fslot, gmv, crate in KOL_SESSIONS:
        comm = r2(gmv * crate)
        tot = r2(fslot + comm)
        kol_rows.append(dict(sid=sid, date=dt, channel=ch, kol_name=kname, kol_tier=ktier,
                             fixed_slot=fslot, net_gmv=gmv, comm_rate=crate,
                             pure_comm=comm, total=tot))
        if ch == '抖音':
            kol_dy_fixed = r2(kol_dy_fixed + fslot)
            kol_dy_comm = r2(kol_dy_comm + comm)
        else:
            kol_tm_fixed = r2(kol_tm_fixed + fslot)
            kol_tm_comm = r2(kol_tm_comm + comm)
    ch_kol_comm = {'天猫': kol_tm_comm, '京东': 0.0, '抖音': kol_dy_comm, '拼多多': 0.0, '小程序': 0.0}
    ch_kol_fixed = {'天猫': kol_tm_fixed, '京东': 0.0, '抖音': kol_dy_fixed, '拼多多': 0.0, '小程序': 0.0}

    # ============================================================
    # Step D: 生成32笔总账明细（GL-01 ~ GL-32）并完成三分法归类
    # ============================================================
    gl_entries = [
        # 直接可变成本 20笔 (GL-01 ~ GL-20)
        ('GL-01', '2025-11-30', '主营业务成本-常规商品COGS', '杭州中心仓快消/喂养/洗护/玩具销售净COGS（已扣95%可售退货回库残值，不含不可售转出）', '供应链中心', '全渠道共用', sum(ch_cogs_reg.values()), 'PZ-202511-001', '按附件02各渠道常规SKU有效成交与可售退货5%复包折损精准归集', '直接可变成本', 'VC-02', '按附件02各渠道常规SKU净COGS归集'),
        ('GL-02', '2025-11-30', '主营业务成本-大件商品COGS', '大件出行品类（婴儿车/安全座椅）销售净COGS（已扣95%可售退货回库残值，不含不可售转出）', '供应链中心', '全渠道共用', sum(ch_cogs_big.values()), 'PZ-202511-002', '按附件02各渠道大件SKU有效成交与可售退货5%复包折损精准归集', '直接可变成本', 'VC-02', '按附件02各渠道大件SKU净COGS归集'),
        ('GL-03', '2025-11-30', '销售费用-常规包材耗材', '常规件纸箱/防水快递袋/缓冲气泡垫/热敏面单11月领用出库', '仓储物流部', '全渠道共用', sum(ch_pkg_reg.values()), 'PZ-202511-003', '80,000个常规出库包裹按2.20元/包领用消耗', '直接可变成本', 'VC-01', '按各渠道常规出库包裹数×2.20元/包归集'),
        ('GL-04', '2025-11-30', '销售费用-大件加固包材', '大件五层加厚瓦楞纸箱与防撞护角泡沫耗材11月领用出库', '仓储物流部', '全渠道共用', sum(ch_pkg_big.values()), 'PZ-202511-004', '3,600件大件出库包裹按14.50元/包领用消耗', '直接可变成本', 'VC-01', '按各渠道大件出库包裹数×14.50元/包归集'),
        ('GL-05', '2025-11-30', '销售费用-普件基础快递费', '中通/圆通国内普件基础首重快递月结运费（80,000常规出库包裹）', '仓储物流部', '全渠道共用', sum(ch_fr_base.values()), 'PZ-202511-005', '按80,000个常规出库包裹×5.60元/包协议单价结算', '直接可变成本', 'VC-01', '按各渠道常规出库包裹数×5.60元/包归集'),
        ('GL-06', '2025-11-30', '销售费用-大件专递续重费', '顺丰/德邦大件重货专递运费及超重续重费（3,600件婴儿车/安全座椅）', '仓储物流部', '全渠道共用', sum(ch_fr_big.values()), 'PZ-202511-006', '按3,600件大件出库包裹×42.00元/件协议专递费结算', '直接可变成本', 'VC-01', '按各渠道大件出库包裹数×42.00元/件归集'),
        ('GL-07', '2025-11-30', '销售费用-偏远地区续重费', '新疆/西藏/青海/内蒙等偏远地区快递附加续重费（3,200偏远包裹）', '仓储物流部', '全渠道共用', sum(ch_fr_rem.values()), 'PZ-202511-007', '按3,200个偏远地区包裹×12.00元/包偏远附加费结算', '直接可变成本', 'VC-01', '按各渠道偏远包裹数×12.00元/包归集'),
        ('GL-08', '2025-11-30', '销售费用-天猫平台服务费', '天猫官方旗舰店11月软件技术服务费及支付宝交易扣点（5.0%）', '国内电商部', '天猫', ch_plat_fee['天猫'], 'PZ-202511-008', '按天猫核销净销售额×5.0%平台规则结算', '直接可变成本', 'VC-01', '100%直归天猫渠道'),
        ('GL-09', '2025-11-30', '销售费用-京东平台扣点', '京东母婴旗舰店11月POP平台技术服务费与京豆结算费（6.0%）', '国内电商部', '京东', ch_plat_fee['京东'], 'PZ-202511-009', '按京东核销净销售额×6.0%平台规则结算', '直接可变成本', 'VC-01', '100%直归京东渠道'),
        ('GL-10', '2025-11-30', '销售费用-抖音技术服务费', '抖音电商11月平台技术服务费及支付通道扣点（4.0%）', '直播电商部', '抖音', ch_plat_fee['抖音'], 'PZ-202511-010', '按抖音核销净销售额×4.0%平台规则结算', '直接可变成本', 'VC-01', '100%直归抖音渠道'),
        ('GL-11', '2025-11-30', '销售费用-拼多多技术费', '拼多多旗舰店11月支付千六技术服务费及百亿补贴服务费（1.0%）', '国内电商部', '拼多多', ch_plat_fee['拼多多'], 'PZ-202511-011', '按拼多多核销净销售额×1.0%平台规则结算', '直接可变成本', 'VC-01', '100%直归拼多多渠道'),
        ('GL-12', '2025-11-30', '销售费用-小程序支付手续费', '微信支付商户号0.6%交易手续费及小程序订单接口费', '私域运营部', '小程序', ch_plat_fee['小程序'], 'PZ-202511-012', '按小程序核销净销售额×0.6%微信支付费率结算', '直接可变成本', 'VC-01', '100%直归小程序渠道'),
        ('GL-13', '2025-11-30', '销售费用-天猫效果投流', '阿里妈妈万相台无界与直通车11月随单效果投放实际消耗', '品牌与投放部', '天猫', ch_ad['天猫'], 'PZ-202511-013', '天猫店铺直通车/万相台推广账户11月账单扣款', '直接可变成本', 'VC-01', '100%直归天猫渠道'),
        ('GL-14', '2025-11-30', '销售费用-京东效果投流', '京东京准通与京东快车11月随单效果投放实际消耗', '品牌与投放部', '京东', ch_ad['京东'], 'PZ-202511-014', '京东京准通推广账户11月账单扣款', '直接可变成本', 'VC-01', '100%直归京东渠道'),
        ('GL-15', '2025-11-30', '销售费用-千川效果投流', '巨量千川短视频引流与自播随单实时竞价投放消耗', '直播电商部', '抖音', ch_ad['抖音'], 'PZ-202511-015', '抖音巨量千川推广账户11月账单扣款', '直接可变成本', 'VC-01', '100%直归抖音渠道'),
        ('GL-16', '2025-11-30', '销售费用-拼多多效果投流', '多多搜索与多多场景11月随单推广消耗', '国内电商部', '拼多多', ch_ad['拼多多'], 'PZ-202511-016', '拼多多推广账户11月账单扣款', '直接可变成本', 'VC-01', '100%直归拼多多渠道'),
        ('GL-17', '2025-11-30', '销售费用-微信效果投流', '微信朋友圈广告与搜一搜直购小程序11月随单投放消耗', '私域运营部', '小程序', ch_ad['小程序'], 'PZ-202511-017', '腾讯广告账户11月小程序转化投放账单扣款', '直接可变成本', 'VC-01', '100%直归小程序渠道'),
        ('GL-18', '2025-11-30', '销售费用-随单赠品成本', '双11随有效订单发出湿巾10抽装(1.60元)与护臀膏5g小样(2.40元)采购成本', '商品中心', '全渠道共用', sum(ch_gift.values()), 'PZ-202511-018', '按附件04各渠道随单赠品实际发出份数及采购单价核算', '直接可变成本', 'VC-01', '按附件04各渠道赠品实际发放成本归集'),
        ('GL-19', '2025-11-30', '销售费用-退货运费险保费', '全渠道大促投保订单退货运费险保费月结账单（按渠道退货率差异化定价）', '客服售后部', '全渠道共用', sum(ch_ins.values()), 'PZ-202511-019', '按附件04各渠道投保订单数×渠道保费单价结算', '直接可变成本', 'VC-01', '按附件04各渠道投保订单与费率归集'),
        ('GL-20', '2025-11-30', '营业外/售后损失-不可售退货损毁', '不可二次销售退货商品（已拆封纸尿裤/破损罐体/零件损坏）净损毁（已扣10%残值）', '仓储品控部', '全渠道共用', sum(ch_damaged_net.values()), 'PZ-202511-020', '按附件02不可售退货件数×单位COGS×90%净损毁率核算', '直接可变成本', 'VC-02', '按附件02各渠道不可售损毁净值归集'),

        # 混合/半可变成本 6笔 (GL-21 ~ GL-26)
        ('GL-21', '2025-11-30', '销售费用-外包大促客服(主平台)', '华东智服外包客服公司11月综合结算（50固定席位底薪+超40,000单阶梯计件）', '客服中心', '非抖四渠道共用', r2(cs_main_fixed + cs_main_var_total), 'PZ-202511-021', '含50席×4200元固定底薪及70,000接待单超基线阶梯计件费，需按合同剥离', '混合成本-需拆分', 'VC-03', '剥离固定底薪210,000元；可变63,000元按四渠道客服单量占比分摊'),
        ('GL-22', '2025-11-30', '销售费用-外包客服(抖音专班)', '抖音直播专属外包客服11月综合结算（固定班组底薪+超8,000单按单计件）', '直播电商部', '抖音', r2(cs_dy_fixed + cs_dy_var_total), 'PZ-202511-022', '含固定班组底薪37,500元及20,000接待单超基线按2.20元/单计件费', '混合成本-需拆分', 'VC-03', '剥离固定底薪37,500元；可变26,400元100%直归抖音'),
        ('GL-23', '2025-11-30', '履约费用-杭州主仓云仓结算', '杭州主仓11月综合结算（3,000㎡固定仓租+80,000常规包裹阶梯出库操作费）', '仓储物流部', '全渠道共用', r2(wh_reg_fixed + wh_reg_var_total), 'PZ-202511-023', '含月固定仓租150,000元及0~6万包2.10元/超6万包2.90元阶梯操作费', '混合成本-需拆分', 'VC-03', '剥离固定仓租150,000元；可变184,000元按各渠道常规包裹数分摊'),
        ('GL-24', '2025-11-30', '履约费用-嘉兴大件云仓结算', '嘉兴大件分拨云仓11月综合结算（重货区固定仓租+3,600件阶梯装卸操作费）', '仓储物流部', '大件渠道共用', r2(wh_big_fixed + wh_big_var_total), 'PZ-202511-024', '含月固定仓租45,000元及0~2400件9.00元/超2400件12.00元阶梯操作费', '混合成本-需拆分', 'VC-03', '剥离固定仓租45,000元；可变36,000元按各渠道大件件数分摊'),
        ('GL-25', '2025-11-30', '销售费用-抖音达人直播合作', '抖音6场双11达人专场综合结算（固定坑位费+按核销净GMV阶梯纯佣金提成）', '直播电商部', '抖音', r2(kol_dy_fixed + kol_dy_comm), 'PZ-202511-025', '按附件03达人场次明细含6场固定坑位费180,000元及纯佣金提成', '混合成本-需拆分', 'VC-04', '按VC-04剥离固定坑位费180,000元（单列披露）；纯佣金100%直归抖音'),
        ('GL-26', '2025-11-30', '销售费用-天猫外联达人专场', '天猫店播2场特邀育儿达人双11返场综合结算（固定授权坑位费+10%纯佣金）', '国内电商部', '天猫', r2(kol_tm_fixed + kol_tm_comm), 'PZ-202511-026', '按附件03达人场次明细含固定坑位费36,000元及10%核销净GMV纯佣金', '混合成本-需拆分', 'VC-04', '按VC-04剥离固定坑位费36,000元（单列披露）；纯佣金100%直归天猫'),
    ]

    # 严格剔除固定期间费用 6笔 (GL-27 ~ GL-32)
    for row in FIXED_PERIOD_EXPENSES:
        gl_entries.append((row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8],
                           '固定期间费用-剔除', 'VC-05', '100%剔除（列入固定期间费用剔除清单）'))

    # 计算每笔GL的可变额与固定额
    gl_parsed = []
    mixed_fixed_map = {
        'GL-21': cs_main_fixed,
        'GL-22': cs_dy_fixed,
        'GL-23': wh_reg_fixed,
        'GL-24': wh_big_fixed,
        'GL-25': kol_dy_fixed,
        'GL-26': kol_tm_fixed,
    }
    mixed_var_map = {
        'GL-21': cs_main_var_total,
        'GL-22': cs_dy_var_total,
        'GL-23': wh_reg_var_total,
        'GL-24': wh_big_var_total,
        'GL-25': kol_dy_comm,
        'GL-26': kol_tm_comm,
    }

    for g in gl_entries:
        gid, dt, acct, summ, dept, ch_tag, amt, pzh, basis, cls, rule, alloc_desc = g
        if cls == '直接可变成本':
            var_amt, fix_amt = amt, 0.0
        elif cls == '混合成本-需拆分':
            fix_amt = mixed_fixed_map[gid]
            var_amt = mixed_var_map[gid]
            assert abs((var_amt + fix_amt) - amt) < 0.01, f'{gid} split mismatch'
        else:
            var_amt, fix_amt = 0.0, amt
        gl_parsed.append(dict(
            gid=gid, date=dt, acct=acct, summary=summ, dept=dept, ch_tag=ch_tag,
            gl_amt=amt, voucher=pzh, basis=basis, cls=cls, rule=rule,
            alloc_desc=alloc_desc, var_amt=var_amt, fix_amt=fix_amt,
        ))

    # Step E: 分渠道可变成本汇总与UE指标
    ch_cost_matrix = {}
    ch_ue = {}
    for ch in CHANNEL_ORDER:
        items = {
            '净销售商品COGS': r2(ch_cogs_reg[ch] + ch_cogs_big[ch]),
            '包材耗材(常规+大件)': r2(ch_pkg_reg[ch] + ch_pkg_big[ch]),
            '普件基础快递费': ch_fr_base[ch],
            '大件专递及偏远续重费': r2(ch_fr_big[ch] + ch_fr_rem[ch]),
            '平台技术服务与支付费': ch_plat_fee[ch],
            '随单效果广告投放费': ch_ad[ch],
            '随单赠品采购成本': ch_gift[ch],
            '退货运费险保费': ch_ins[ch],
            '不可售退货净损毁': ch_damaged_net[ch],
            '外包客服超基线计件费': ch_cs_var[ch],
            '云仓阶梯出库操作费': r2(ch_wh_reg_var[ch] + ch_wh_big_var[ch]),
            '达人纯佣金提成': ch_kol_comm[ch],
        }
        tot_var = r2(sum(items.values()))
        ns = ch_sales[ch]
        eff_ord = CHANNEL_ORDERS[ch]['effective_orders']
        unit_var = r2(tot_var / eff_ord)
        var_ratio = r2(tot_var / ns * 100.0)
        cm_amt = r2(ns - tot_var)
        cm_rate = r2(cm_amt / ns * 100.0)
        unit_cm = r2(cm_amt / eff_ord)
        # 辅助口径：扣减渠道专属达人坑位费后净贡献率
        cm_after_kol_fixed = r2((cm_amt - ch_kol_fixed[ch]) / ns * 100.0)

        ch_cost_matrix[ch] = items
        ch_ue[ch] = dict(
            net_sales=ns,
            effective_orders=eff_ord,
            paid_orders=CHANNEL_ORDERS[ch]['paid_orders'],
            shipped_pkgs=CHANNEL_ORDERS[ch]['reg_pkgs'] + CHANNEL_ORDERS[ch]['big_pkgs'],
            post_return=CHANNEL_ORDERS[ch]['post_return'],
            return_rate_pct=r2(CHANNEL_ORDERS[ch]['post_return'] /
                               (CHANNEL_ORDERS[ch]['reg_pkgs'] + CHANNEL_ORDERS[ch]['big_pkgs']) * 100.0),
            aov=r2(ns / eff_ord),
            total_var_cost=tot_var,
            unit_var_cost=unit_var,
            var_cost_ratio_pct=var_ratio,
            cm_amt=cm_amt,
            cm_rate_pct=cm_rate,
            unit_cm=unit_cm,
            kol_fixed_slot=ch_kol_fixed[ch],
            cm_after_kol_fixed_pct=cm_after_kol_fixed,
        )

    # 全渠道汇总
    tot_net_sales = r2(sum(ch_ue[ch]['net_sales'] for ch in CHANNEL_ORDER))
    tot_eff_orders = sum(ch_ue[ch]['effective_orders'] for ch in CHANNEL_ORDER)
    tot_var_all = r2(sum(ch_ue[ch]['total_var_cost'] for ch in CHANNEL_ORDER))
    gl_total = r2(sum(g['gl_amt'] for g in gl_parsed))
    gl_direct_var = r2(sum(g['var_amt'] for g in gl_parsed if g['cls'] == '直接可变成本'))
    gl_mixed_var = r2(sum(g['var_amt'] for g in gl_parsed if g['cls'] == '混合成本-需拆分'))
    gl_mixed_fixed = r2(sum(g['fix_amt'] for g in gl_parsed if g['cls'] == '混合成本-需拆分'))
    gl_period_fixed = r2(sum(g['fix_amt'] for g in gl_parsed if g['cls'] == '固定期间费用-剔除'))
    assert abs(tot_var_all - (gl_direct_var + gl_mixed_var)) < 0.05, f'{tot_var_all} vs {gl_direct_var + gl_mixed_var}'
    assert abs((tot_var_all + gl_mixed_fixed + gl_period_fixed) - gl_total) < 0.05

    # Step F: 固变误归偏差纠偏测算（正确 vs 财务全成本误算 vs 运营漏算）
    # 1) 财务全成本误算（VC-07口径）：
    #    - 华东智服固定底薪210,000按非抖4渠道有效单(60,000)均摊 = 3.50/单
    #    - 抖音专属客服固定底薪37,500归抖音 = 2.50/单
    #    - 杭州主仓+嘉兴大件仓固定仓租(150,000+45,000=195,000)按5渠道有效单(75,000)均摊 = 2.60/单
    #    - 抖音达人固定坑位费180,000归抖音 = 12.00/单；天猫坑位费36,000归天猫 = 1.50/单
    # 2) 运营漏算（VC-07口径）：
    #    遗漏7项 = 外包客服超基线计件(GL-21/22可变) + 杭州主仓超6万包阶梯溢价(0.20/包)
    #             + 嘉兴大件仓超2400件阶梯溢价(1.00/件) + 偏远地区续重费(GL-07)
    #             + 随单赠品成本(GL-18) + 退货运费险(GL-19) + 不可售退货净损毁(GL-20)
    bias_calc = {}
    for ch in CHANNEL_ORDER:
        eff_ord = ch_ue[ch]['effective_orders']
        ns = ch_ue[ch]['net_sales']
        true_tot = ch_ue[ch]['total_var_cost']
        true_unit = ch_ue[ch]['unit_var_cost']
        true_cm = ch_ue[ch]['cm_rate_pct']

        # 财务误算额外混入固定成本
        fin_cs_fixed = r2(cs_main_fixed * eff_ord / 60000) if ch in CS_MAIN_CHANNELS else cs_dy_fixed
        fin_wh_fixed = r2((wh_reg_fixed + wh_big_fixed) * eff_ord / tot_eff_orders)
        fin_kol_fixed = ch_kol_fixed[ch]
        fin_extra = r2(fin_cs_fixed + fin_wh_fixed + fin_kol_fixed)
        fin_tot = r2(true_tot + fin_extra)
        fin_unit = r2(fin_tot / eff_ord)
        fin_cm = r2((ns - fin_tot) / ns * 100.0)
        fin_unit_bias = r2(fin_unit - true_unit)      # 正数=财务高估单均成本
        fin_cm_bias_pp = r2(fin_cm - true_cm)         # 负数=财务低估毛利率(pp)

        # 运营漏算金额
        ops_omit = r2(
            ch_cs_var[ch]
            + ch_wh_reg_stepup[ch]
            + ch_wh_big_stepup[ch]
            + ch_fr_rem[ch]
            + ch_gift[ch]
            + ch_ins[ch]
            + ch_damaged_net[ch]
        )
        ops_tot = r2(true_tot - ops_omit)
        ops_unit = r2(ops_tot / eff_ord)
        ops_cm = r2((ns - ops_tot) / ns * 100.0)
        ops_unit_bias = r2(ops_unit - true_unit)      # 负数=运营低估单均成本
        ops_cm_bias_pp = r2(ops_cm - true_cm)         # 正数=运营高估毛利率(pp)

        bias_calc[ch] = dict(
            true_tot=true_tot, true_unit=true_unit, true_cm=true_cm,
            fin_extra=fin_extra, fin_tot=fin_tot, fin_unit=fin_unit, fin_cm=fin_cm,
            fin_unit_bias=fin_unit_bias, fin_cm_bias_pp=fin_cm_bias_pp,
            fin_cs_fixed=fin_cs_fixed, fin_wh_fixed=fin_wh_fixed, fin_kol_fixed=fin_kol_fixed,
            ops_omit=ops_omit, ops_tot=ops_tot, ops_unit=ops_unit, ops_cm=ops_cm,
            ops_unit_bias=ops_unit_bias, ops_cm_bias_pp=ops_cm_bias_pp,
            ops_cs_omit=ch_cs_var[ch],
            ops_wh_stepup_omit=r2(ch_wh_reg_stepup[ch] + ch_wh_big_stepup[ch]),
            ops_remote_omit=ch_fr_rem[ch],
            ops_gift_omit=ch_gift[ch],
            ops_ins_omit=ch_ins[ch],
            ops_dmg_omit=ch_damaged_net[ch],
        )

    # 全渠道总体偏差汇总
    fin_tot_all = r2(sum(bias_calc[ch]['fin_tot'] for ch in CHANNEL_ORDER))
    ops_tot_all = r2(sum(bias_calc[ch]['ops_tot'] for ch in CHANNEL_ORDER))
    true_unit_all = r2(tot_var_all / tot_eff_orders)
    true_cm_all = r2((tot_net_sales - tot_var_all) / tot_net_sales * 100.0)
    fin_unit_all = r2(fin_tot_all / tot_eff_orders)
    fin_cm_all = r2((tot_net_sales - fin_tot_all) / tot_net_sales * 100.0)
    ops_unit_all = r2(ops_tot_all / tot_eff_orders)
    ops_cm_all = r2((tot_net_sales - ops_tot_all) / tot_net_sales * 100.0)

    overall = dict(
        net_sales=tot_net_sales,
        effective_orders=tot_eff_orders,
        paid_orders=sum(ch_ue[ch]['paid_orders'] for ch in CHANNEL_ORDER),
        shipped_pkgs=sum(ch_ue[ch]['shipped_pkgs'] for ch in CHANNEL_ORDER),
        reg_pkgs=total_reg_pkgs,
        big_pkgs=total_big_pkgs,
        remote_pkgs=sum(CHANNEL_ORDERS[ch]['remote_pkgs'] for ch in CHANNEL_ORDER),
        gl_total=gl_total,
        gl_direct_var=gl_direct_var,
        gl_mixed_var=gl_mixed_var,
        total_var_cost=tot_var_all,
        gl_mixed_fixed=gl_mixed_fixed,
        gl_period_fixed=gl_period_fixed,
        total_excluded=r2(gl_mixed_fixed + gl_period_fixed),
        recon_gap=r2(gl_total - (tot_var_all + gl_mixed_fixed + gl_period_fixed)),
        unit_var_cost=true_unit_all,
        var_cost_ratio_pct=r2(tot_var_all / tot_net_sales * 100.0),
        cm_amt=r2(tot_net_sales - tot_var_all),
        cm_rate_pct=true_cm_all,
        unit_cm=r2((tot_net_sales - tot_var_all) / tot_eff_orders),
        fin_tot=fin_tot_all,
        fin_extra=r2(fin_tot_all - tot_var_all),
        fin_unit=fin_unit_all,
        fin_unit_bias=r2(fin_unit_all - true_unit_all),
        fin_cm=fin_cm_all,
        fin_cm_bias_pp=r2(fin_cm_all - true_cm_all),
        ops_tot=ops_tot_all,
        ops_omit=r2(tot_var_all - ops_tot_all),
        ops_unit=ops_unit_all,
        ops_unit_bias=r2(ops_unit_all - true_unit_all),
        ops_cm=ops_cm_all,
        ops_cm_bias_pp=r2(ops_cm_all - true_cm_all),
    )

    return dict(
        sku_rows=sku_rows_calc,
        ch_sales=ch_sales,
        ch_cogs_reg=ch_cogs_reg,
        ch_cogs_big=ch_cogs_big,
        ch_cogs_gross=ch_cogs_gross,
        ch_resalable_recovery=ch_resalable_recovery,
        ch_resalable_loss=ch_resalable_loss,
        ch_damaged_gross=ch_damaged_gross,
        ch_damaged_salvage=ch_damaged_salvage,
        ch_damaged_net=ch_damaged_net,
        ch_pkg_reg=ch_pkg_reg,
        ch_pkg_big=ch_pkg_big,
        ch_fr_base=ch_fr_base,
        ch_fr_big=ch_fr_big,
        ch_fr_rem=ch_fr_rem,
        ch_ins=ch_ins,
        ch_gift=ch_gift,
        ch_plat_fee=ch_plat_fee,
        ch_ad=ch_ad,
        ch_cs_var=ch_cs_var,
        ch_wh_reg_var=ch_wh_reg_var,
        ch_wh_reg_ops_base=ch_wh_reg_ops_base,
        ch_wh_reg_stepup=ch_wh_reg_stepup,
        ch_wh_big_var=ch_wh_big_var,
        ch_wh_big_ops_base=ch_wh_big_ops_base,
        ch_wh_big_stepup=ch_wh_big_stepup,
        ch_kol_comm=ch_kol_comm,
        ch_kol_fixed=ch_kol_fixed,
        kol_rows=kol_rows,
        gl_parsed=gl_parsed,
        ch_cost_matrix=ch_cost_matrix,
        ch_ue=ch_ue,
        bias_calc=bias_calc,
        overall=overall,
        cs_main=dict(fixed=cs_main_fixed, var=cs_main_var_total, total_tkt=cs_main_total_tkt,
                     t1_qty=t1_qty, t2_qty=t2_qty, blend_rate=cs_main_rate),
        cs_dy=dict(fixed=cs_dy_fixed, var=cs_dy_var_total, total_tkt=CS_DY_TICKETS, over_qty=cs_dy_over),
        wh_reg=dict(fixed=wh_reg_fixed, var=wh_reg_var_total, total_pkgs=total_reg_pkgs,
                    base_qty=wh_reg_base_qty, over_qty=wh_reg_over_qty, blend_rate=wh_reg_blend_rate),
        wh_big=dict(fixed=wh_big_fixed, var=wh_big_var_total, total_pkgs=total_big_pkgs,
                    base_qty=wh_big_base_qty, over_qty=wh_big_over_qty, blend_rate=wh_big_blend_rate),
    )


DATA = compute_all()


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
# 生成 5 份输入附件（均仅保留原始输入数据/合同/规则，不泄漏最终归集结果）
# ============================================================
def generate_attachments():
    # ---------- 附件01：11月全渠道账目总账明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gl_rows = [
        [g['gid'], g['date'], g['acct'], g['summary'], g['dept'], g['ch_tag'],
         round(g['gl_amt'], 2), g['voucher'], g['basis']]
        for g in DATA['gl_parsed']
    ]
    write_table(
        wb, '32笔账目明细',
        f'棉朵BloomBaby · 2025年11月国内全渠道及总部费用总账明细（32笔 · 纯CNY口径 · 锚点{ANCHOR_DATE}）',
        ['账目编号', '记账日期', '财务一级科目', '费用明细摘要', '对应业务部门', '归属渠道标签',
         '总账金额(元)', '凭证号', '业务触发与计费说明'],
        gl_rows, [10, 12, 22, 46, 14, 14, 15, 16, 48]
    )
    # 科目汇总核对
    acct_sum = {}
    acct_cnt = {}
    for g in DATA['gl_parsed']:
        k = g['acct'].split('-')[0]
        acct_sum[k] = r2(acct_sum.get(k, 0.0) + g['gl_amt'])
        acct_cnt[k] = acct_cnt.get(k, 0) + 1
    sum_rows = [[k, acct_cnt[k], v] for k, v in acct_sum.items()]
    sum_rows.append(['总计（32笔全部总账）', len(DATA['gl_parsed']), DATA['overall']['gl_total']])
    write_table(
        wb, '总账科目汇总核对', '按财务科目大类汇总（总账对平基准）',
        ['财务科目大类', '账目笔数', '总账金额合计(元)'],
        sum_rows, [28, 12, 18]
    )
    write_table(
        wb, '口径说明', '总账导入范围与审计要求',
        ['口径项', '说明'], [
            ['会计期间', f'{PERIOD}（双11大促全月账目，结算基准日{ANCHOR_DATE}）'],
            ['币种与区域', '100%人民币CNY口径，聚焦国内五线上渠道（天猫/京东/抖音/拼多多/小程序）；不含跨境站点'],
            ['对平原则', '32笔账目明细总金额合计为唯一总账基准，归集可变成本+混合成本固定剥离+固定期间费用剔除必须100%对平'],
            ['凭证留痕', 'GL-21~GL-26为混合成本综合结算单，须按附件03合同条款进行固变剥离'],
        ], [20, 96]
    )
    wb.save(os.path.join(ATT, '附件01_11月全渠道账目总账明细.xlsx'))

    # ---------- 附件02：国内五渠道销售与SKU退货明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ch_rows = []
    for ch in CHANNEL_ORDER:
        o = CHANNEL_ORDERS[ch]
        ns = DATA['ch_sales'][ch]
        paid_gmv = r2(ns + o['pre_cancel_amt'] + o['post_return_amt'])
        shipped_pkgs = o['reg_pkgs'] + o['big_pkgs']
        ch_rows.append([
            CH_CODE[ch], ch, CH_FULL[ch], o['paid_orders'], o['pre_cancel'],
            o['post_return'], o['effective_orders'], o['reg_pkgs'], o['big_pkgs'],
            shipped_pkgs, o['remote_pkgs'], paid_gmv, o['pre_cancel_amt'],
            o['post_return_amt'], ns
        ])
    ch_rows.append([
        'ALL', '五渠道合计', '国内线上五渠道汇总',
        sum(CHANNEL_ORDERS[c]['paid_orders'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['pre_cancel'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['post_return'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['effective_orders'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['reg_pkgs'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['big_pkgs'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['reg_pkgs'] + CHANNEL_ORDERS[c]['big_pkgs'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['remote_pkgs'] for c in CHANNEL_ORDER),
        r2(sum(DATA['ch_sales'][c] + CHANNEL_ORDERS[c]['pre_cancel_amt'] + CHANNEL_ORDERS[c]['post_return_amt'] for c in CHANNEL_ORDER)),
        r2(sum(CHANNEL_ORDERS[c]['pre_cancel_amt'] for c in CHANNEL_ORDER)),
        r2(sum(CHANNEL_ORDERS[c]['post_return_amt'] for c in CHANNEL_ORDER)),
        DATA['overall']['net_sales']
    ])
    write_table(
        wb, '五渠道大促销售与单量汇总', '2025年11月国内五渠道订单、包裹与净销售额明细',
        ['渠道编码', '渠道名称', '店铺主体', '支付总单数', '售前未发秒退单数', '已发退货单数',
         '有效成交单数', '常规出库包裹数', '大件出库包裹数', '出库总包裹数', '偏远地区包裹数',
         '支付GMV(元)', '售前秒退金额(元)', '已发退货退款(元)', '净销售额(元)'],
        ch_rows, [10, 10, 26, 12, 16, 12, 12, 14, 14, 12, 14, 14, 15, 15, 14]
    )

    sku_tbl = [
        [r['channel'], r['sku'], r['name'], r['cat'], r['is_big'], r['unit_cogs'],
         r['unit_net_price'], r['sold_units'], r['resalable_units'], r['damaged_units'],
         r['shipped_units'], r['net_sales'], r['gross_cogs'], r['resalable_recovery'],
         r['damaged_net'], r['net_cogs']]
        for r in DATA['sku_rows']
    ]
    write_table(
        wb, '分渠道SKU销售与退货核销明细', '分渠道SKU销量、可售退货回库及不可售损毁明细',
        ['渠道名称', 'SKU编码', '商品名称', '一级类目', '是否大件', '单位采购成本(元)',
         '净成交均价(元)', '有效成交件数', '可售退货件数', '不可售损毁件数',
         '发出总件数', '净销售额(元)', '发出总COGS(元)', '可售退货95%回库冲减(元)',
         '不可售90%净损毁(元)', '净销售COGS(元)'],
        sku_tbl, [10, 10, 22, 10, 10, 14, 12, 12, 12, 14, 10, 14, 14, 18, 16, 14]
    )
    write_table(
        wb, '口径说明', '销售订单、COGS回库冲减与不可售损毁口径',
        ['项目', '口径说明'], [
            ['有效成交单数', '有效成交单数 = 支付总单数 - 售前未发秒退单数 - 已发退货单数，作为单均可变成本分母'],
            ['出库总包裹数', '出库总包裹数 = 有效成交单数 + 已发退货单数 = 常规出库包裹数 + 大件出库包裹数；售前秒退未出库不消耗包材运费'],
            ['净销售额', '净销售额 = 支付GMV - 售前秒退金额 - 已发退货退款，与分渠道SKU净销售额加总严格一致'],
            ['可售退货冲减', '可二次销售退货按原采购成本95%回库冲减库存，5%质检复包折损留存在净销售COGS（GL-01/02）中'],
            ['不可售损毁转出', '不可售退货（拆封纸尿裤/破损罐体等）100%转出主营成本，扣除10%废品回收残值后按90%净损毁计入GL-20'],
        ], [20, 96]
    )
    wb.save(os.path.join(ATT, '附件02_国内五渠道销售与SKU退货明细.xlsx'))

    # ---------- 附件03：混合成本合同与业务动因明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    contract_rows = [
        ['GL-21', '华东智服外包客服', '天猫/京东/拼多多/小程序',
         '固定席位底薪：50席×4,200元/席=210,000元（含40,000单基线接待量）',
         '超基线接待量阶梯计件：40,001~60,000单按1.80元/单；>60,000单按2.70元/单',
         '按四渠道实际客服有效接待单量占比分摊可变计件总额'],
        ['GL-22', '抖音直播专属客服', '抖音',
         '固定专属班组底薪：37,500元/月（含8,000单基线接待量）',
         '超基线接待量按2.20元/单计件',
         '可变部分100%归集至抖音渠道'],
        ['GL-23', '杭州主仓云仓履约', '五渠道共用（常规件）',
         '月度固定包仓租金：3,000㎡×50元/㎡=150,000元',
         '常规出库包裹阶梯操作费：0~60,000包按2.10元/包；>60,000包按2.90元/包（大促溢价+0.80元/包）',
         '全月可变操作费总额按五渠道常规出库包裹数占比分摊'],
        ['GL-24', '嘉兴大件分拨云仓', '大件渠道（天/京/抖/小）',
         '月度固定重货区仓租：45,000元',
         '大件出库阶梯操作费：0~2,400件按9.00元/件；>2,400件按12.00元/件（大促溢价+3.00元/件）',
         '全月可变操作费总额按各渠道大件出库包裹数占比分摊'],
        ['GL-25', '抖音达人直播合作', '抖音',
         '固定坑位费：按场次约定支付，6场合计180,000元（按VC-04归渠道固定营销剔除并单列披露）',
         '纯佣金提成：按各达人专场核销净GMV×约定纯佣金率（12%~16%）',
         '纯佣金100%归集至抖音可变经营成本'],
        ['GL-26', '天猫外联育儿达人', '天猫',
         '固定授权坑位费：2场合计36,000元（按VC-04归渠道固定营销剔除并单列披露）',
         '纯佣金提成：按各场次核销净GMV×10%',
         '纯佣金100%归集至天猫可变经营成本'],
    ]
    write_table(
        wb, '混合成本合同条款表', 'GL-21~GL-26 混合成本合同固变拆分条款（2025年11月）',
        ['账目编号', '合作方/项目', '覆盖渠道', '固定部分合同约定（剥离剔除）',
         '可变部分合同约定（归集）', '渠道分摊动因'],
        contract_rows, [10, 18, 22, 42, 46, 36]
    )

    drv_rows = []
    for ch in CHANNEL_ORDER:
        o = CHANNEL_ORDERS[ch]
        tkt = CS_MAIN_TICKETS[ch] if ch in CS_MAIN_TICKETS else CS_DY_TICKETS
        cs_vendor = '华东智服(GL-21)' if ch in CS_MAIN_TICKETS else '抖音专班(GL-22)'
        drv_rows.append([ch, cs_vendor, tkt, o['reg_pkgs'], o['big_pkgs']])
    drv_rows.append([
        '合计', '—',
        sum(CS_MAIN_TICKETS.values()) + CS_DY_TICKETS,
        sum(CHANNEL_ORDERS[c]['reg_pkgs'] for c in CHANNEL_ORDER),
        sum(CHANNEL_ORDERS[c]['big_pkgs'] for c in CHANNEL_ORDER),
    ])
    write_table(
        wb, '分渠道客服与云仓动因数据', '2025年11月分渠道客服接待单量与云仓出库包裹数',
        ['渠道名称', '归属客服外包合同', '有效客服接待单量', '常规出库包裹数(杭州主仓)', '大件出库包裹数(嘉兴大件仓)'],
        drv_rows, [12, 20, 18, 22, 24]
    )

    kol_tbl = [
        [r['sid'], r['date'], r['channel'], r['kol_name'], r['kol_tier'],
         r['fixed_slot'], r['net_gmv'], f"{r['comm_rate']*100:.1f}%", r['pure_comm'], r['total']]
        for r in DATA['kol_rows']
    ]
    kol_tbl.append([
        '合计', '—', '抖音+天猫', '8场达播汇总', '—',
        r2(sum(r['fixed_slot'] for r in DATA['kol_rows'])),
        r2(sum(r['net_gmv'] for r in DATA['kol_rows'])),
        '—',
        r2(sum(r['pure_comm'] for r in DATA['kol_rows'])),
        r2(sum(r['total'] for r in DATA['kol_rows'])),
    ])
    write_table(
        wb, '达人直播场次与佣金明细', '2025年11月8场达人直播合作结算明细（对应GL-25及GL-26）',
        ['场次编号', '直播日期', '渠道', '达人名称', '达人层级', '固定坑位费(元)',
         '核销净GMV(元)', '纯佣金率', '纯佣金提成(元)', '场次结算合计(元)'],
        kol_tbl, [12, 12, 10, 16, 12, 14, 14, 10, 14, 16]
    )
    write_table(
        wb, '口径说明', '混合成本合同固变拆分与分摊动因口径',
        ['项目', '口径说明'], [
            ['客服超基线计件(GL-21)', '固定底薪210,000元剔除；70,000接待单扣40,000基线后，40,001~60,000按1.80元(36,000元)，60,001~70,000按2.70元(27,000元)，合计63,000元按四渠道实际接待单量占比分摊(折合0.90元/单)'],
            ['抖音专属客服(GL-22)', '固定底薪37,500元剔除；20,000接待单扣8,000基线后，超基线12,000单按2.20元/单=26,400元100%直归抖音'],
            ['杭州主仓云仓(GL-23)', '月固定仓租150,000元剔除；80,000常规包裹中0~60,000按2.10元(126,000元)，>60,000的20,000包按2.90元(58,000元)，合计184,000元按五渠道常规包裹占比分摊(折合2.30元/包，含0.20元/包大促溢价)'],
            ['嘉兴大件云仓(GL-24)', '月固定重货仓租45,000元剔除；3,600件大件中0~2,400按9.00元(21,600元)，>2,400的1,200件按12.00元(14,400元)，合计36,000元按各渠道大件包裹占比分摊(折合10.00元/件，含1.00元/件大促溢价)'],
            ['达人直播合作(GL-25/26)', '固定坑位费(抖音180,000元+天猫36,000元)按VC-04归渠道固定营销剔除并单列披露；纯佣金(抖音293,100元+天猫64,000元)100%归入对应渠道可变成本'],
        ], [22, 96]
    )
    wb.save(os.path.join(ATT, '附件03_混合成本合同与业务动因明细.xlsx'))

    # ---------- 附件04：履约包材赠品及投流明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    log_rows = []
    for ch in CHANNEL_ORDER:
        o = CHANNEL_ORDERS[ch]
        log_rows.append([
            ch, o['reg_pkgs'], PKG_MAT_REG_RATE, DATA['ch_pkg_reg'][ch],
            o['big_pkgs'], PKG_MAT_BIG_RATE, DATA['ch_pkg_big'][ch],
            FREIGHT_BASE_RATE, DATA['ch_fr_base'][ch],
            FREIGHT_BIG_RATE, DATA['ch_fr_big'][ch],
            o['remote_pkgs'], FREIGHT_REMOTE_RATE, DATA['ch_fr_rem'][ch],
            o['insured_orders'], INSURANCE_RATE[ch], DATA['ch_ins'][ch],
        ])
    log_rows.append([
        '合计',
        sum(CHANNEL_ORDERS[c]['reg_pkgs'] for c in CHANNEL_ORDER), PKG_MAT_REG_RATE, r2(sum(DATA['ch_pkg_reg'].values())),
        sum(CHANNEL_ORDERS[c]['big_pkgs'] for c in CHANNEL_ORDER), PKG_MAT_BIG_RATE, r2(sum(DATA['ch_pkg_big'].values())),
        FREIGHT_BASE_RATE, r2(sum(DATA['ch_fr_base'].values())),
        FREIGHT_BIG_RATE, r2(sum(DATA['ch_fr_big'].values())),
        sum(CHANNEL_ORDERS[c]['remote_pkgs'] for c in CHANNEL_ORDER), FREIGHT_REMOTE_RATE, r2(sum(DATA['ch_fr_rem'].values())),
        sum(CHANNEL_ORDERS[c]['insured_orders'] for c in CHANNEL_ORDER), '差异化', r2(sum(DATA['ch_ins'].values())),
    ])
    write_table(
        wb, '物流包材与运费险动因明细', '分渠道包材耗材、基础/大件/偏远快递及运费险计费明细',
        ['渠道名称', '常规包裹数', '常规包材单价', '常规包材费(元)',
         '大件包裹数', '大件包材单价', '大件包材费(元)',
         '普件快递单价', '普件基础快递(元)', '大件专递单价', '大件专递费(元)',
         '偏远包裹数', '偏远附加单价', '偏远续重费(元)',
         '投保订单数', '运费险单价', '运费险保费(元)'],
        log_rows, [10, 11, 12, 13, 11, 12, 13, 12, 14, 12, 13, 11, 12, 13, 11, 11, 13]
    )

    gift_rows = []
    for ch in CHANNEL_ORDER:
        g = GIFT_UNITS[ch]
        c1 = r2(g['wipes_10'] * GIFT_PRICE['wipes_10'])
        c2 = r2(g['cream_5g'] * GIFT_PRICE['cream_5g'])
        gift_rows.append([
            ch, CHANNEL_ORDERS[ch]['effective_orders'],
            g['wipes_10'], GIFT_PRICE['wipes_10'], c1,
            g['cream_5g'], GIFT_PRICE['cream_5g'], c2,
            r2(c1 + c2)
        ])
    gift_rows.append([
        '合计', DATA['overall']['effective_orders'],
        sum(GIFT_UNITS[c]['wipes_10'] for c in CHANNEL_ORDER), GIFT_PRICE['wipes_10'],
        r2(sum(GIFT_UNITS[c]['wipes_10'] * GIFT_PRICE['wipes_10'] for c in CHANNEL_ORDER)),
        sum(GIFT_UNITS[c]['cream_5g'] for c in CHANNEL_ORDER), GIFT_PRICE['cream_5g'],
        r2(sum(GIFT_UNITS[c]['cream_5g'] * GIFT_PRICE['cream_5g'] for c in CHANNEL_ORDER)),
        r2(sum(DATA['ch_gift'].values()))
    ])
    write_table(
        wb, '随单赠品发放成本明细', '分渠道随单赠品发放数量与采购成本核算（对应GL-18）',
        ['渠道名称', '有效成交单数', '湿巾10抽发放份数', '湿巾单位成本(元)', '湿巾赠品成本(元)',
         '护臀膏5g发放份数', '护臀膏单位成本(元)', '护臀膏赠品成本(元)', '赠品总成本(元)'],
        gift_rows, [10, 12, 16, 15, 15, 16, 16, 16, 15]
    )

    fee_ad_rows = []
    for ch in CHANNEL_ORDER:
        ns = DATA['ch_sales'][ch]
        o = CHANNEL_ORDERS[ch]
        paid_gmv = r2(ns + o['pre_cancel_amt'] + o['post_return_amt'])
        ad_name, ad_amt = AD_SPEND[ch]
        fee_ad_rows.append([
            ch, paid_gmv, ns, f"{PLATFORM_FEE_RATE[ch]*100:.2f}%", DATA['ch_plat_fee'][ch],
            ad_name, ad_amt, r2(paid_gmv / ad_amt), r2(ns / ad_amt)
        ])
    tot_paid_gmv = r2(sum(DATA['ch_sales'][c] + CHANNEL_ORDERS[c]['pre_cancel_amt'] + CHANNEL_ORDERS[c]['post_return_amt'] for c in CHANNEL_ORDER))
    tot_ad_amt = r2(sum(AD_SPEND[c][1] for c in CHANNEL_ORDER))
    fee_ad_rows.append([
        '合计', tot_paid_gmv, DATA['overall']['net_sales'], '加权',
        r2(sum(DATA['ch_plat_fee'].values())), '五渠道随单效果投放合计',
        tot_ad_amt, r2(tot_paid_gmv / tot_ad_amt), r2(DATA['overall']['net_sales'] / tot_ad_amt)
    ])
    write_table(
        wb, '平台费率与随单效果投流明细', '分渠道平台技术/支付费及随单效果投放明细（对应GL-08~17）',
        ['渠道名称', '支付GMV(元)', '核销净销售额(元)', '平台费/支付费率', '平台与支付费(元)',
         '效果广告工具', '随单投放消耗(元)', '支付表观ROI', '净销售ROI'],
        fee_ad_rows, [10, 14, 15, 14, 15, 22, 15, 12, 12]
    )
    write_table(
        wb, '口径说明', '包材、运费、运费险、赠品与投流数据口径',
        ['项目', '口径说明'], [
            ['包材与快递基数', '常规包材与普件基础快递按常规出库包裹数(80,000包)计费；大件加固包材与大件专递按大件出库包裹数(3,600件)计费；两类互斥无重算'],
            ['偏远附加续重', '涵盖发往新/藏/青/宁/蒙/甘偏远网点的3,200个出库包裹，按12.00元/包加收续重费（对应GL-07）'],
            ['退货运费险保费', '按附件04实际出单投保订单数×各渠道差异化费率结算（对应GL-19）；小程序部分老客复购与天猫部分厂商直发未投保'],
            ['随单赠品成本', '湿巾10抽(1.60元)与护臀膏5g(2.40元)按各渠道实际随有效订单发出份数归集（对应GL-18）'],
            ['平台费与效果投流', '平台技术服务费与支付费按核销净销售额×平台结算费率核算（GL-08~12）；随单效果投放按各广告平台11月实耗入账（GL-13~17）'],
        ], [20, 96]
    )
    wb.save(os.path.join(ATT, '附件04_履约包材赠品及投流明细.xlsx'))

    # ---------- 附件05：可变成本归集与固变拆分口径规范 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['VC-01', '账目三分法与总账对平',
         '32笔总账明细严格划归三类：①直接可变成本（100%归集）；②混合/半可变成本（按VC-03/04剥离固定与可变，仅可变部分归集分摊）；③固定期间费用（100%剔除）。须保证「归集可变总额+混合剥离固定额+期间费用剔除额=32笔总账总额」，对平差额=0.00元。',
         '总账100%闭环'],
        ['VC-02', 'COGS与退货损毁互斥口径',
         '有效成交单数=支付总单数-售前秒退-已发退货；净销售额=支付GMV-售前退款-已发退货退款。可二次销售退货按原采购成本95%回库冲减，5%质检复包折损留存净销售COGS（GL-01/02）；不可售损毁退货转出主营成本，扣除10%废品残值后按90%净损毁计入GL-20，与净COGS严格互斥不重算。',
         '退货与损毁不重算'],
        ['VC-03', '混合成本固变剥离与分摊',
         '外包客服：固定席位底薪100%剥离剔除；超基线单量按合同阶梯计提总可变客服费，GL-21按非抖四渠道有效接待单量占比分摊（70,000单均摊），GL-22全部归抖音。云仓履约：月固定仓租100%剥离剔除；出库阶梯操作费总额按各渠道实际常规/大件出库包裹数占比分摊。',
         '动因占比pool分摊'],
        ['VC-04', '达人坑位费与纯佣金处理',
         '达人固定坑位费/授权费不随单量线性波动，按「渠道固定营销费用」从单均可变成本中剥离剔除（不计入可变成本分子），但在渠道盈亏对账表中单列披露及测算「扣减坑位费后净贡献率」；纯佣金提成按核销净GMV×约定佣金率100%归入对应渠道可变成本。',
         '坑位费剔除但单列披露'],
        ['VC-05', '固定期间费用严格剔除',
         '总部研发与质检薪酬(GL-27)、总部管理财务薪酬(GL-28)、线下上海/成都体验店固定铺租水电(GL-29)、线下门店导购底薪与陈列折旧(GL-30)、ERP/WMS/SaaS年费摊销(GL-31)、品牌明星代言及梯媒硬广(GL-32)共6项100%剔除，严禁分摊入五线上渠道可变成本。',
         '边界隔离不可越界'],
        ['VC-06', '分渠道核心UE计算公式',
         '有效成交单均可变成本(元/单)=总可变经营成本÷有效成交单数；可变成本率(%)=总可变经营成本÷净销售额×100%；单位贡献毛利率(%)=1-可变成本率；单均贡献毛利(元/单)=(净销售额-总可变经营成本)÷有效成交单数。',
         '有效单量为分母'],
        ['VC-07', '固变误归偏差纠偏测算',
         '量化两类典型错误口径：①财务全成本误算=正确口径+混入混合成本固定项（GL-21底薪按非抖4渠道有效单占比均摊、GL-22底薪归抖音、GL-23/24仓租按5渠道有效单占比均摊、GL-25/26坑位费直归对应渠道）；②运营漏算=正确口径扣除7项隐性随单成本（客服超基线计件、主仓/大件仓超基线阶梯溢价、偏远续重费、随单赠品、运费险、不可售退货损毁）。输出单均成本偏差(元/单)与毛利率误判(pp)。',
         '误判pp=错误毛利率-正确毛利率'],
        ['VC-08', '纯人民币国内口径与容差',
         '全口径为2025-11国内五渠道CNY人民币口径，不含跨境站点与线下门店可变成本。所有核心指标按明细加总或比例精确至小数点后2位（四舍五入），展示取整尾差容差≤0.01元。',
         '不可引入汇率/跨境'],
    ]
    write_table(
        wb, '成本归集规则总表', '棉朵BloomBaby国内可变经营成本归集与固变拆分规则（VC-01~VC-08）',
        ['规则编号', '规则名称', '规则正文', '执行边界'], rules, [10, 22, 102, 24]
    )

    dict_rows = [
        ['GL-01~GL-02', '销售商品净COGS', '直接可变成本', '100%归集', '附件02分渠道SKU净COGS', 'VC-02'],
        ['GL-03~GL-04', '包材纸箱气泡垫耗材', '直接可变成本', '100%归集', '常规/大件出库包裹数×协议单价', 'VC-01'],
        ['GL-05~GL-07', '国内快递及大件偏远续重', '直接可变成本', '100%归集', '常规/大件/偏远出库包裹数×协议单价', 'VC-01'],
        ['GL-08~GL-12', '平台技术服务与支付手续费', '直接可变成本', '100%归集', '各渠道净销售额×平台结算费率', 'VC-01'],
        ['GL-13~GL-17', '千川/直通车等随单效果广告', '直接可变成本', '100%归集', '各渠道推广账户11月实际消耗', 'VC-01'],
        ['GL-18', '随单赠品采购成本', '直接可变成本', '100%归集', '各渠道实际发出赠品份数×采购单价', 'VC-01'],
        ['GL-19', '退货运费险保费', '直接可变成本', '100%归集', '各渠道投保订单数×渠道保费单价', 'VC-01'],
        ['GL-20', '不可售退货净损毁', '直接可变成本', '100%归集', '附件02不可售退货件数×COGS×90%', 'VC-02'],
        ['GL-21~GL-22', '外包大促客服结算', '混合成本-需拆分', '固定底薪剔除/超基线计件归集', '非抖四渠道接待单量占比/抖音直归', 'VC-03'],
        ['GL-23~GL-24', '云仓仓租与阶梯操作费', '混合成本-需拆分', '固定仓租剔除/阶梯操作费归集', '常规包裹数占比/大件包裹数占比', 'VC-03'],
        ['GL-25~GL-26', '达人直播坑位费与纯佣金', '混合成本-需拆分', '坑位费归渠道固定剔除/纯佣金归集', '抖音/天猫场次核销净GMV×佣金率', 'VC-04'],
        ['GL-27~GL-32', '研发/管理/线下门店/IT/代言费', '固定期间费用-剔除', '100%剔除', '列明剔除清单并100%对平总账', 'VC-05'],
    ]
    write_table(
        wb, '32笔账目分类与动因映射字典', '32笔账目分类、拆分原则与渠道归属动因字典',
        ['账目范围', '费用大类', '三分法归类', '固变处理方式', '渠道分摊/归集依据', '规则编号'],
        dict_rows, [14, 24, 18, 28, 36, 10]
    )

    bias_matrix = [
        ['净销售商品COGS (GL-01~02)', '✓ 计入', '✓ 计入', '✓ 计入', '基础商品成本三方一致'],
        ['包材耗材常规+大件 (GL-03~04)', '✓ 计入', '✓ 计入', '✓ 计入', '运营常按常规包装认知计入'],
        ['普件基础及大件专递 (GL-05~06)', '✓ 计入', '✓ 计入', '✓ 计入', '主干运费三方均计入'],
        ['偏远地区续重附加费 (GL-07)', '✓ 计入', '✓ 计入', '✗ 漏算', '运营常按均值估算运费而遗漏偏远附加'],
        ['平台技术与支付手续费 (GL-08~12)', '✓ 计入', '✓ 计入', '✓ 计入', '平台扣点三方均计入'],
        ['随单效果广告投放 (GL-13~17)', '✓ 计入', '✓ 计入', '✓ 计入', '投流消耗三方均计入'],
        ['随单赠品成本 (GL-18)', '✓ 计入', '✓ 计入', '✗ 漏算', '运营常将赠品视为营销免费领用而漏算'],
        ['退货运费险保费 (GL-19)', '✓ 计入', '✓ 计入', '✗ 漏算', '大促退货率飙升推高运费险，运营常漏算'],
        ['不可售退货净损毁 (GL-20)', '✓ 计入', '✓ 计入', '✗ 漏算', '拆封损毁折旧由仓储统计，运营ROI表常漏算'],
        ['外包客服固定席位底薪 (GL-21/22固定)', '✗ 剔除', '✗ 误计入', '✗ 不计入', '财务误将固定席位按有效单数混入单均'],
        ['外包客服超基线计件费 (GL-21/22可变)', '✓ 计入', '✓ 计入', '✗ 漏算', '运营误以为固定座席包干，漏算超基线计件'],
        ['云仓月度固定仓租 (GL-23/24固定)', '✗ 剔除', '✗ 误计入', '✗ 不计入', '财务误将包仓租金按有效单数摊入单均'],
        ['云仓基础档操作费 (2.10/包, 9.00/件)', '✓ 计入', '✓ 计入', '✓ 计入', '日常基础出库单价三方均计入'],
        ['云仓大促超量阶梯溢价 (+0.80/包, +3.00/件)', '✓ 计入', '✓ 计入', '✗ 漏算', '运营沿用平时基础费率，漏算双11峰值阶梯加价'],
        ['达人直播固定坑位费 (GL-25/26固定)', '✗ 剔除(单列)', '✗ 误计入', '✗ 不计入', '财务误将坑位费混入单均；正确口径归渠道固定单列'],
        ['达人直播纯佣金提成 (GL-25/26可变)', '✓ 计入', '✓ 计入', '✓ 计入', '按GMV结算纯佣金三方均计入'],
        ['固定期间费用6项 (GL-27~GL-32)', '✗ 剔除', '✗ 不计入', '✗ 不计入', '总部研发/管理/线下门店/IT/代言费三方均不混入单均'],
    ]
    write_table(
        wb, '偏差测算对比项口径表', 'VC-07 三口径包含项对照矩阵（正确口径 vs 财务误算 vs 运营漏算）',
        ['成本项目', '正确归集口径', '财务全成本误算', '运营漏算口径', '差异说明'],
        bias_matrix, [34, 14, 16, 14, 48]
    )

    write_table(
        wb, '交付台账结构与留痕字典', '交付物《国内全渠道双11可变经营成本归集与固变拆分台账》结构规范',
        ['Sheet序号', '工作表名称', '核心内容与必含字段'], [
            ['Sheet 1', '渠道可变成本与UE总览', '五渠道及全渠道合计：净销售额/有效成交单数/总可变成本/单均可变成本/可变成本率/单位贡献毛利率/单均贡献毛利/达人坑位费单列说明'],
            ['Sheet 2', '32笔账目三分法归类与固变拆分', 'GL-01~GL-32逐笔三分法归类、归集可变额、剥离/剔除固定额、依据规则与100%总账对平校验'],
            ['Sheet 3', '分渠道可变成本明细矩阵', '12个可变成本子项×五渠道及合计交叉矩阵，横纵加总严格闭合'],
            ['Sheet 4', '固变剥离与剔除费用明细', '混合成本6笔合同拆解详情 + 全部固定剔除清单（含混合固定658,500元与期间费用1,335,000元）'],
            ['Sheet 5', '固变误归偏差纠偏测算', '正确口径 vs 财务全成本误算 vs 运营漏算的单均成本偏差(元/单)与毛利率误判(pp)及管理建议'],
            ['Sheet 6', '口径与数据血缘说明', 'VC-01~VC-08规范索引、COGS/退货净额勾稽、数据来源血缘路径'],
        ], [12, 28, 86]
    )
    wb.save(os.path.join(ATT, '附件05_可变成本归集与固变拆分口径规范.xlsx'))


# ============================================================
# 生成可审计交付物台账（deliverables/，6个工作表）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ov = DATA['overall']

    # Sheet 1: 渠道可变成本与UE总览
    s1_rows = []
    for ch in CHANNEL_ORDER:
        u = DATA['ch_ue'][ch]
        s1_rows.append([
            CH_CODE[ch], ch, u['paid_orders'], u['shipped_pkgs'], u['effective_orders'],
            f"{u['return_rate_pct']:.2f}%", u['net_sales'], u['aov'],
            u['total_var_cost'], u['unit_var_cost'], f"{u['var_cost_ratio_pct']:.2f}%",
            u['cm_amt'], f"{u['cm_rate_pct']:.2f}%", u['unit_cm'],
            u['kol_fixed_slot'], f"{u['cm_after_kol_fixed_pct']:.2f}%"
        ])
    tot_kol_fixed = r2(sum(DATA['ch_ue'][c]['kol_fixed_slot'] for c in CHANNEL_ORDER))
    s1_rows.append([
        'ALL', '全渠道合计', ov['paid_orders'], ov['shipped_pkgs'], ov['effective_orders'],
        f"{sum(CHANNEL_ORDERS[c]['post_return'] for c in CHANNEL_ORDER)/ov['shipped_pkgs']*100:.2f}%",
        ov['net_sales'], r2(ov['net_sales'] / ov['effective_orders']),
        ov['total_var_cost'], ov['unit_var_cost'], f"{ov['var_cost_ratio_pct']:.2f}%",
        ov['cm_amt'], f"{ov['cm_rate_pct']:.2f}%", ov['unit_cm'],
        tot_kol_fixed, f"{r2((ov['cm_amt']-tot_kol_fixed)/ov['net_sales']*100.0):.2f}%"
    ])
    write_table(
        wb, '渠道可变成本与UE总览',
        f'棉朵BloomBaby · 2025年11月国内五渠道可变经营成本与单位经济性总览（纯CNY · {ANCHOR_DATE}）',
        ['编码', '渠道', '支付总单数', '出库总包裹', '有效成交单数', '出库退货率',
         '净销售额(元)', '单均净营收(元)', '总可变成本(元)', '单均可变成本(元/单)',
         '可变成本率(%)', '总贡献毛利(元)', '单位贡献毛利率(%)', '单均贡献毛利(元/单)',
         '单列:达人坑位费(元)', '扣坑位费后净贡献率(%)'],
        s1_rows, [8, 10, 12, 12, 13, 12, 14, 13, 14, 16, 13, 14, 15, 16, 16, 18]
    )

    # Sheet 2: 32笔账目三分法归类与固变拆分
    s2_rows = [
        [g['gid'], g['acct'], g['summary'], g['ch_tag'], g['gl_amt'],
         g['cls'], g['var_amt'], g['fix_amt'], g['rule'], g['alloc_desc']]
        for g in DATA['gl_parsed']
    ]
    s2_rows.append([
        '汇总核对', '32笔总账合计', '归集可变+混合剥离固定+期间费用剔除 = 总账总额', '全口径',
        ov['gl_total'], f"对平差额={ov['recon_gap']:.2f}元",
        ov['total_var_cost'], ov['total_excluded'], 'VC-01',
        f"直接可变{ov['gl_direct_var']:.2f}+混合可变{ov['gl_mixed_var']:.2f}={ov['total_var_cost']:.2f}；混合固定{ov['gl_mixed_fixed']:.2f}+期间剔除{ov['gl_period_fixed']:.2f}={ov['total_excluded']:.2f}"
    ])
    write_table(
        wb, '32笔账目三分法归类与固变拆分',
        '32笔总账账目严格三分法归类、固变剥离与100%总账对平审计表',
        ['账目编号', '财务科目', '费用摘要', '渠道标签', '总账金额(元)',
         '三分法归类', '归集可变额(元)', '剥离/剔除固定额(元)', '适用规则', '归集/剥离路径'],
        s2_rows, [10, 22, 40, 14, 14, 18, 15, 18, 10, 44]
    )

    # Sheet 3: 分渠道可变成本明细矩阵
    item_names = list(DATA['ch_cost_matrix']['天猫'].keys())
    s3_rows = []
    for item in item_names:
        vals = [DATA['ch_cost_matrix'][ch][item] for ch in CHANNEL_ORDER]
        row_sum = r2(sum(vals))
        s3_rows.append([item] + vals + [row_sum, f"{r2(row_sum / ov['total_var_cost'] * 100.0):.2f}%"])
    s3_rows.append(
        ['总可变经营成本合计']
        + [DATA['ch_ue'][ch]['total_var_cost'] for ch in CHANNEL_ORDER]
        + [ov['total_var_cost'], '100.00%']
    )
    s3_rows.append(
        ['单均可变成本(元/单)']
        + [DATA['ch_ue'][ch]['unit_var_cost'] for ch in CHANNEL_ORDER]
        + [ov['unit_var_cost'], '—']
    )
    s3_rows.append(
        ['可变成本占净销售额比(%)']
        + [f"{DATA['ch_ue'][ch]['var_cost_ratio_pct']:.2f}%" for ch in CHANNEL_ORDER]
        + [f"{ov['var_cost_ratio_pct']:.2f}%", '—']
    )
    write_table(
        wb, '分渠道可变成本明细矩阵',
        '12项可变成本科目 × 国内五渠道归集与分摊明细矩阵（元）',
        ['可变成本科目', '天猫', '京东', '抖音', '拼多多', '小程序', '五渠道合计', '占总可变成本比'],
        s3_rows, [24, 14, 14, 14, 14, 14, 16, 15]
    )

    # Sheet 4: 固变剥离与剔除费用明细
    s4_rows = [
        ['混合剥离-固定', 'GL-21', '华东智服外包客服固定席位底薪', '非抖四渠道共用', DATA['cs_main']['fixed'], 'VC-03',
         '50席×4,200元/席=210,000元（含40,000基线单量）；超基线30,000单计件63,000元另作可变归集'],
        ['混合剥离-固定', 'GL-22', '抖音专属直播外包客服固定底薪', '抖音', DATA['cs_dy']['fixed'], 'VC-03',
         '固定班组底薪37,500元（含8,000基线单量）；超基线12,000单按2.20元计件26,400元归集抖音'],
        ['混合剥离-固定', 'GL-23', '杭州主仓月度固定包仓租金', '全渠道共用', DATA['wh_reg']['fixed'], 'VC-03',
         '3,000㎡×50元/㎡=150,000元固定仓租剔除；80,000包阶梯操作费184,000元(均2.30元/包)归集五渠道'],
        ['混合剥离-固定', 'GL-24', '嘉兴大件分拨云仓固定仓租', '大件渠道', DATA['wh_big']['fixed'], 'VC-03',
         '重货区固定仓租45,000元剔除；3,600件大件阶梯操作费36,000元(均10.00元/件)按大件件数归集'],
        ['混合剥离-固定', 'GL-25', '抖音达人直播固定坑位费(6场)', '抖音', DATA['ch_kol_fixed']['抖音'], 'VC-04',
         '属渠道固定营销费用，不计入单均可变成本，但在总览表单列披露（扣后抖音净贡献率降为' + f"{DATA['ch_ue']['抖音']['cm_after_kol_fixed_pct']:.2f}%）"],
        ['混合剥离-固定', 'GL-26', '天猫外联育儿达人固定坑位费(2场)', '天猫', DATA['ch_kol_fixed']['天猫'], 'VC-04',
         '属渠道固定营销费用，不计入单均可变成本，但在总览表单列披露（扣后天猫净贡献率降为' + f"{DATA['ch_ue']['天猫']['cm_after_kol_fixed_pct']:.2f}%）"],
    ]
    for row in FIXED_PERIOD_EXPENSES:
        s4_rows.append(['期间费用-剔除', row[0], row[3], row[5], row[6], 'VC-05', row[8]])
    s4_rows.append(['小计-混合固定', 'GL-21~26', '混合成本剥离固定额小计', '—', ov['gl_mixed_fixed'], 'VC-03/04', '财务误算常错误混入单均的6笔固定投入'])
    s4_rows.append(['小计-期间固定', 'GL-27~32', '严格剔除固定期间费用小计', '—', ov['gl_period_fixed'], 'VC-05', '总部研发/管理/线下门店/SaaS/品牌代言'])
    s4_rows.append(['剔除总计', '全部剔除项', '不计入单均可变成本的固定费用总计', '—', ov['total_excluded'], 'VC-01',
                    f"与归集可变成本{ov['total_var_cost']:.2f}元相加={ov['gl_total']:.2f}元，与32笔总账100%对平"])
    write_table(
        wb, '固变剥离与剔除费用明细',
        '混合成本固变剥离清单与固定期间费用严格剔除清单（确保100%与总账对平）',
        ['剔除类型', '账目编号', '费用项目名称', '归属标签', '剔除固定金额(元)', '规则依据', '审计说明'],
        s4_rows, [16, 12, 32, 16, 16, 12, 62]
    )

    # Sheet 5: 固变误归偏差纠偏测算
    s5_rows = []
    for ch in CHANNEL_ORDER:
        b = DATA['bias_calc'][ch]
        s5_rows.append([
            ch, b['true_unit'], f"{b['true_cm']:.2f}%",
            b['fin_extra'], b['fin_unit'], f"{b['fin_cm']:.2f}%",
            f"+{b['fin_unit_bias']:.2f}", f"{b['fin_cm_bias_pp']:.2f}pp",
            b['ops_omit'], b['ops_unit'], f"{b['ops_cm']:.2f}%",
            f"{b['ops_unit_bias']:.2f}", f"+{b['ops_cm_bias_pp']:.2f}pp",
        ])
    s5_rows.append([
        '全渠道加权', ov['unit_var_cost'], f"{ov['cm_rate_pct']:.2f}%",
        ov['fin_extra'], ov['fin_unit'], f"{ov['fin_cm']:.2f}%",
        f"+{ov['fin_unit_bias']:.2f}", f"{ov['fin_cm_bias_pp']:.2f}pp",
        ov['ops_omit'], ov['ops_unit'], f"{ov['ops_cm']:.2f}%",
        f"{ov['ops_unit_bias']:.2f}", f"+{ov['ops_cm_bias_pp']:.2f}pp",
    ])
    write_table(
        wb, '固变误归偏差纠偏测算',
        '财务全成本误算（高估成本）vs 运营漏算（虚高毛利）纠偏对照表',
        ['渠道', '正确单均成本(元)', '正确贡献毛利率',
         '财务混入固定额(元)', '财务误算单均(元)', '财务误算毛利率', '财务单均偏差(元/单)', '财务毛利误判(pp)',
         '运营漏算可变额(元)', '运营漏算单均(元)', '运营漏算毛利率', '运营单均偏差(元/单)', '运营毛利误判(pp)'],
        s5_rows, [12, 15, 14, 16, 15, 14, 17, 16, 16, 15, 14, 17, 16]
    )

    # Sheet 6: 口径与数据血缘说明
    s6_rows = [
        ['核算对象与锚点', f'棉朵BloomBaby国内五线上渠道（天猫/京东/抖音/拼多多/小程序），{PERIOD}双11全月账目，基准日{ANCHOR_DATE}，纯CNY人民币口径', '附件01/05'],
        ['总账闭环校验', f"32笔总账总额={ov['gl_total']:.2f}元 = 归集可变{ov['total_var_cost']:.2f}元（直接{ov['gl_direct_var']:.2f}+混合可变{ov['gl_mixed_var']:.2f}）+ 混合固定{ov['gl_mixed_fixed']:.2f}元 + 期间费用剔除{ov['gl_period_fixed']:.2f}元，差额=0.00元", 'VC-01'],
        ['净COGS与退货损毁', f"发出总COGS={r2(sum(DATA['ch_cogs_gross'].values())):.2f}元 - 95%可售退货回库冲减{r2(sum(DATA['ch_resalable_recovery'].values())):.2f}元 - 100%不可售转出{r2(sum(DATA['ch_damaged_gross'].values())):.2f}元 = 净销售COGS {r2(sum(DATA['ch_cogs_reg'].values())+sum(DATA['ch_cogs_big'].values())):.2f}元；不可售按90%净损毁计入GL-20={r2(sum(DATA['ch_damaged_net'].values())):.2f}元", 'VC-02 / 附件02'],
        ['混合成本固变剥离', f"华东智服底薪210,000+抖音客服底薪37,500+主仓租150,000+大件仓租45,000+达人坑位费216,000=658,500.00元剥离；超基线客服(63,000+26,400)+云仓阶梯(184,000+36,000)+达人纯佣金({r2(sum(DATA['ch_kol_comm'].values())):.2f})归集可变", 'VC-03/04 / 附件03'],
        ['固定期间费用隔离', f"GL-27~GL-32共6项（总部研发318,000/管理265,000/线下店租186,000/导购陈列94,000/IT系统52,000/代言梯媒420,000）合计1,335,000.00元100%剔除", 'VC-05 / 附件01'],
        ['固变误归纠偏口径', '财务全成本误算=误把客服保底/云仓固定租/达人坑位费混入单均（全盘+8.78元/单，毛利低估3.88pp）；运营漏算=遗漏7项大促阶梯溢价/续重/赠品/运费险/不可售损毁（全盘低估成本，毛利虚高）', 'VC-07 / 附件05'],
    ]
    write_table(
        wb, '口径与数据血缘说明', '指标定义、总账闭环校验与跨附件数据血缘说明',
        ['口径主题', '公式、数值校验与边界说明', '规则/附件来源'],
        s6_rows, [20, 96, 18]
    )
    wb.save(os.path.join(DEL, '国内全渠道双11可变经营成本归集与固变拆分台账.xlsx'))


def build_stats():
    ov = DATA['overall']
    stats = dict(
        tid=TID,
        anchor_date=ANCHOR_DATE,
        period=PERIOD,
        currency='CNY',
        channels=CHANNEL_ORDER,
        gl_count=len(DATA['gl_parsed']),
        overall=ov,
        cogs_reconciliation=dict(
            gross_shipped_cogs=r2(sum(DATA['ch_cogs_gross'].values())),
            resalable_recovery_95pct=r2(sum(DATA['ch_resalable_recovery'].values())),
            resalable_refurb_loss_5pct=r2(sum(DATA['ch_resalable_loss'].values())),
            damaged_gross_transfer=r2(sum(DATA['ch_damaged_gross'].values())),
            damaged_salvage_10pct=r2(sum(DATA['ch_damaged_salvage'].values())),
            damaged_net_loss_90pct=r2(sum(DATA['ch_damaged_net'].values())),
            net_cogs_gl01_02=r2(sum(DATA['ch_cogs_reg'].values()) + sum(DATA['ch_cogs_big'].values())),
        ),
        mixed_split=dict(
            cs_main=DATA['cs_main'],
            cs_dy=DATA['cs_dy'],
            wh_reg=DATA['wh_reg'],
            wh_big=DATA['wh_big'],
            kol_dy=dict(fixed=DATA['ch_kol_fixed']['抖音'], comm=DATA['ch_kol_comm']['抖音']),
            kol_tm=dict(fixed=DATA['ch_kol_fixed']['天猫'], comm=DATA['ch_kol_comm']['天猫']),
        ),
        excluded_period_expenses={r[0]: dict(name=r[3], amount=r[6]) for r in FIXED_PERIOD_EXPENSES},
        channel_ue=DATA['ch_ue'],
        channel_cost_matrix=DATA['ch_cost_matrix'],
        bias_correction=DATA['bias_calc'],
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
    ov = stats['overall']
    print(f"GL total={ov['gl_total']:.2f} | var_total={ov['total_var_cost']:.2f} "
          f"(direct={ov['gl_direct_var']:.2f} + mixed_var={ov['gl_mixed_var']:.2f}) | "
          f"excluded={ov['total_excluded']:.2f} (mixed_fix={ov['gl_mixed_fixed']:.2f} + period_fix={ov['gl_period_fixed']:.2f}) | "
          f"gap={ov['recon_gap']:.2f}")
    print(f"Overall UE: net_sales={ov['net_sales']:.2f}, eff_orders={ov['effective_orders']}, "
          f"unit_var={ov['unit_var_cost']:.2f}, var_ratio={ov['var_cost_ratio_pct']:.2f}%, "
          f"cm_rate={ov['cm_rate_pct']:.2f}%, unit_cm={ov['unit_cm']:.2f}")
    for ch in CHANNEL_ORDER:
        u = stats['channel_ue'][ch]
        b = stats['bias_correction'][ch]
        print(f"  {ch}: sales={u['net_sales']:.2f}, ord={u['effective_orders']}, var={u['total_var_cost']:.2f}, "
              f"unit_var={u['unit_var_cost']:.2f}, ratio={u['var_cost_ratio_pct']:.2f}%, cm={u['cm_rate_pct']:.2f}% | "
              f"fin_bias=+{b['fin_unit_bias']:.2f}/ord ({b['fin_cm_bias_pp']:.2f}pp) | "
              f"ops_bias={b['ops_unit_bias']:.2f}/ord (+{b['ops_cm_bias_pp']:.2f}pp)")


if __name__ == '__main__':
    main()
