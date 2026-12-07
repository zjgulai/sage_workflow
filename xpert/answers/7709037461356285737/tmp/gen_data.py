#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037461356285737 | 零售电商 > 商家分层经营工作流 > 诊断商家增长瓶颈（P1，meta_hit=true）
品牌与主体：棉朵BloomBaby严选开放平台 / 棉朵BloomBaby商家运营中心
场景：双11大促复盘暨双12筹备期重点商家（20家核心大促参战商家）爆发力与履约承压诊断
时间锚点：2025-11-24（日常基准期 2025-10-08~10-21 vs 双11爆发期 2025-11-08~11-21，大促后7天退款统计截至2025-11-24）
货币口径：人民币 CNY
产出：attachments/ 5份xlsx + deliverables/ 1份多sheet台账xlsx + tmp/stats.json
所有派生指标、分层、瓶颈、损失额、合规熔断、双12坑位重配与预期净增量GMV均由原始明细逐条复算。
"""
import json
import os
import sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = HERE
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037461356285737'
ANCHOR_DATE = '2025-11-24'
BASE_START = '2025-10-08'
PROMO_START = '2025-11-08'
DAYS_WIN = 14

# ============================================================
# 1. 全局规则参数（与附件05 PRM-01~08 及 双12资源池 100% 一致）
# ============================================================
# PRM-02 分层门槛
PS_MIN_GMV = 3000000.0
PS_MIN_BURST = 2.80
PS_MIN_PICKUP = 0.920
PS_MAX_REFUND = 0.090
PS_MIN_MARGIN = 0.220

PA_MIN_GMV = 1200000.0
PA_MIN_BURST = 2.00
PA_MIN_PICKUP = 0.850
PA_MAX_REFUND = 0.120

# PRM-03 失速诊断特征阈值
OVERLOAD_BURST = 2.20
OVERLOAD_PICKUP = 0.850
OVERLOAD_STOCKOUT = 0.120
OVERLOAD_REFUND = 0.120

LAGGING_BURST = 2.00
LAGGING_PICKUP = 0.850
LAGGING_PRESALE = 0.620
LAGGING_LIVE = 0.220

# PRM-04 四大瓶颈损失公式参数 & 优先级得分权重
REFUND_HEALTH_BASE = 0.080      # 行业健康退款率基准 8.0%
REFUND_LOSS_FACTOR = 0.50       # 超出基准部分按 50% 计提逆向履约与二次售损
MARGIN_PROMO_ALLOW = 0.060      # 大促满减合理让利容忍下浮 6.0pp
LIVE_TARGET_BURST = 2.20        # 重点商家及格爆发系数基准 2.20x
LIVE_OPP_FACTOR = 0.60          # 未达标缺口按 60% 计提机会损失

URGENCY_PTS = {'P-D': 20.0, 'P-B': 15.0, 'P-A': 10.0, 'P-S': 0.0}

# PRM-05 合规红线与黄牌预警阈值
H1_HIKE_MIN = 0.150             # 先涨后降调价涨幅 >= 15.0%
H1_COMP_MIN = 5                 # 价格欺诈实锤投诉 >= 5单
Y1_HIKE_MIN = 0.100             # 黄牌价欺关注涨幅 >= 10.0%
Y1_COMP_MIN = 2

H2_FAKE_RATE_MIN = 0.030        # 上传单号48h无揽收空转率 >= 3.0%
Y2_FAKE_RATE_MIN = 0.015        # 黄牌空转率预警 >= 1.5%

H3_OVERSELL_RATE_MIN = 0.025    # 超卖强退率 >= 2.5%
H3_OVERSELL_CNT_MIN = 150       # 或超卖强退单数 >= 150单
Y3_OVERSELL_RATE_MIN = 0.015    # 黄牌超卖预警 >= 1.5%
Y3_OVERSELL_CNT_MIN = 70

# PRM-06 双12策略包参数与配额池
PLATFORM_ADD_BUDGET = 280000.0  # 平台新增专项重配预算 (叠加P-D释放预算=可用总预算)
PACKAGES = {
    '主会场S级坑位': dict(
        cost=60000.0, cap=3, alpha=0.28, beta=0.40,
        cond='仅限无黄牌P-S(缺货<5%)及无黄牌P-A高爆发递补(爆发>=2.70x)',
        action='主会场首焦S级坑位+平台流量加权+核心爆款官方背书'),
    '预售备货绿色仓容补贴': dict(
        cost=35000.0, cap=4, alpha=0.12, beta=0.65,
        cond='缺货>=5%的P-S、断货/履约主瓶颈P-A，及无黄牌且48h揽收>=78%可整改P-B',
        action='开启预售锁库绿色通道+分仓云仓调拨补贴+峰值临时拣配扩容'),
    '达人专场加推': dict(
        cost=25000.0, cap=3, alpha=0.15, beta=0.55,
        cond='直播转化拉胯主瓶颈的P-A及无黄牌且48h揽收>=78%可整改P-B',
        action='官方达人撮合专场坑位+预售付定加码券+短视频种草流量助推'),
    '价盘重构与组合装毛利保护': dict(
        cost=15000.0, cap=3, alpha=0.08, beta=0.60,
        cond='满减价盘稀释主瓶颈的P-A及无黄牌且48h揽收>=78%可整改P-B',
        action='大促组合装/多件多折白名单+满减阈值上移护利+老客复购防价穿工具'),
    '合规整改观察与仓配限流兜底': dict(
        cost=5000.0, cap=4, alpha=0.00, beta=0.25,
        cond='48h揽收<78%重度爆仓P-B，或带黄牌预警的P-B商家',
        action='暂停高曝光大促坑位+下发履约/库存整改工单+日单量上限动态熔断保护'),
    '一票熔断取消资格': dict(
        cost=0.0, cap=99, alpha=0.00, beta=0.00,
        cond='命中H1/H2/H3任一红线的P-D合规熔断商家',
        action='一票熔断降入P-D+取消全部双12会场坑位与返佣补贴+释放原预锁资源并移交治理'),
}

# ============================================================
# 2. 20 家核心大促参战重点商家原始输入设定
# ============================================================
# 每天波动权重（14天），用于把原始14天台账还原为真实每日流水（保证14天求和精确等于总计）
BASE_W = [0.066, 0.068, 0.070, 0.072, 0.075, 0.078, 0.074, 0.067, 0.069, 0.071, 0.073, 0.076, 0.072, 0.069]
PROMO_W = [0.095, 0.078, 0.072, 0.145, 0.110, 0.060, 0.052, 0.048, 0.050, 0.055, 0.062, 0.068, 0.056, 0.049]
assert abs(sum(BASE_W) - 1.0) < 1e-9
assert abs(sum(PROMO_W) - 1.0) < 1e-9

MERCHANTS = [
    dict(
        mid='MB-P01', name='柔云母婴官方旗舰店', cat='纸尿裤耗材', mode='品牌旗舰', tenure_m=26, pre_tier='S',
        sku='NB-DB01', sku_name='纸尿裤日用NB', list_p=79.0, promo_p=59.0, cost_p=28.0, cap_daily=6500,
        pre_slot='主会场S级坑位', pre_budget=60000.0,
        # 日常基准14天汇总
        b_gmv=1680000.0, b_ord=24000, b_pv=960000, b_gp=537600.0, b_ref=67200.0,
        # 双11爆发14天汇总
        p_gmv=5124000.0, p_ord=84000, p_live=1947120.0, p_gp=1357860.0, p_pv=2850000, p_oos_h=6,
        # 预售与爆款售罄
        pre_book=18000, pre_pay=14130, daily_sku_qty=1850, oos_qty=2500, stock_prep=90000, stock_sold=86847,
        # 履约与售后 (截至11-24)
        ship_total=82000, ship_48h=79130, ref_7d=230580.0, ref_only=66612.0, ref_qual=88000.0, comp_pay=1800.0,
        peak_ord=11800, log_tickets=165,
        # 合规风控原始稽核
        low_30d=58.0, tag_price=79.0, deal_price=59.0, hike_pct=0.00, price_comp=0,
        fake_no=320, fake_hollow='否', oversell_no=18, audit_note='价格与物流轨迹均核验正常',
    ),
    dict(
        mid='MB-P02', name='贝乐星童趣旗舰店', cat='早教玩具', mode='品牌旗舰', tenure_m=19, pre_tier='A',
        sku='TK-100', sku_name='早教积木100pcs', list_p=89.0, promo_p=58.0, cost_p=29.0, cap_daily=3200,
        pre_slot='达人专场坑位', pre_budget=40000.0,
        b_gmv=910000.0, b_ord=13000, b_pv=520000, b_gp=345800.0, b_ref=36400.0,
        p_gmv=1838200.0, p_ord=30600, p_live=303303.0, p_gp=606606.0, p_pv=1260000, p_oos_h=4,
        pre_book=6000, pre_pay=3480, daily_sku_qty=720, oos_qty=400, stock_prep=35000, stock_sold=31693,
        ship_total=29800, ship_48h=27714, ref_7d=88233.6, ref_only=31249.4, ref_qual=34000.0, comp_pay=1500.0,
        peak_ord=4100, log_tickets=78,
        low_30d=59.9, tag_price=89.0, deal_price=58.0, hike_pct=0.03, price_comp=0,
        fake_no=140, fake_hollow='否', oversell_no=12, audit_note='达人合作场次偏少，履约与价格正常',
    ),
    dict(
        mid='MB-P03', name='暖棉宝贝家居专营店', cat='婴童家居寝具', mode='严选联营', tenure_m=22, pre_tier='S',
        sku='CM-90', sku_name='护脊婴儿床垫90×190', list_p=459.0, promo_p=349.0, cost_p=168.0, cap_daily=500,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=812000.0, b_ord=2200, b_pv=380000, b_gp=284200.0, b_ref=48720.0,
        p_gmv=2111200.0, p_ord=6400, p_live=717808.0, p_gp=633360.0, p_pv=1150000, p_oos_h=10,
        pre_book=2000, pre_pay=1420, daily_sku_qty=110, oos_qty=180, stock_prep=7000, stock_sold=6049,
        ship_total=6200, ship_48h=4588, ref_7d=249121.6, ref_only=88670.4, ref_qual=165000.0, comp_pay=42000.0,
        peak_ord=960, log_tickets=385,
        low_30d=359.0, tag_price=459.0, deal_price=349.0, hike_pct=0.02, price_comp=1,
        fake_no=62, fake_hollow='否', oversell_no=28, audit_note='大件床垫峰值超单仓拣配上限导致爆仓积压',
    ),
    dict(
        mid='MB-P04', name='优护佳洗护专卖店', cat='婴童洗护', mode='供应链专营', tenure_m=15, pre_tier='A',
        sku='BS-300', sku_name='二类婴儿洗发沐浴', list_p=39.9, promo_p=24.9, cost_p=10.0, cap_daily=4500,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=560000.0, b_ord=19200, b_pv=420000, b_gp=190400.0, b_ref=28000.0,
        p_gmv=1036000.0, p_ord=38400, p_live=155400.0, p_gp=300440.0, p_pv=820000, p_oos_h=8,
        pre_book=5000, pre_pay=2700, daily_sku_qty=1150, oos_qty=800, stock_prep=45000, stock_sold=41606,
        ship_total=37200, ship_48h=33294, ref_7d=78736.0, ref_only=30044.0, ref_qual=26000.0, comp_pay=6500.0,
        peak_ord=5100, log_tickets=120,
        low_30d=24.0, tag_price=49.0, deal_price=24.9, hike_pct=0.22, price_comp=12,
        fake_no=240, fake_hollow='否', oversell_no=25, audit_note='10月下旬调高标价22%后满减，券后24.9高于30天最低24.0且价欺投诉实锤12单',
    ),
    dict(
        mid='MB-P05', name='小鹿可可官方旗舰店', cat='婴童家居寝具', mode='品牌旗舰', tenure_m=30, pre_tier='S',
        sku='BS-4P', sku_name='婴儿床品4件套', list_p=159.0, promo_p=109.0, cost_p=52.0, cap_daily=3500,
        pre_slot='主会场S级坑位', pre_budget=60000.0,
        b_gmv=1470000.0, b_ord=12000, b_pv=780000, b_gp=529200.0, b_ref=66150.0,
        p_gmv=4263000.0, p_ord=38000, p_live=1534680.0, p_gp=1300215.0, p_pv=2380000, p_oos_h=24,
        pre_book=10000, pre_pay=7400, daily_sku_qty=950, oos_qty=3035, stock_prep=39100, stock_sold=39100,
        ship_total=37200, ship_48h=34968, ref_7d=217413.0, ref_only=80997.0, ref_qual=78000.0, comp_pay=3500.0,
        peak_ord=5400, log_tickets=112,
        low_30d=115.0, tag_price=159.0, deal_price=109.0, hike_pct=0.00, price_comp=0,
        fake_no=180, fake_hollow='否', oversell_no=15, audit_note='大促末段核心花色售罄停售24小时，合规正常',
    ),
    dict(
        mid='MB-P06', name='亲润营养健康馆', cat='奶粉辅食', mode='品牌旗舰', tenure_m=24, pre_tier='A',
        sku='NP-F1', sku_name='进口婴儿配方奶粉1段900g', list_p=349.0, promo_p=289.0, cost_p=215.0, cap_daily=1200,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=1050000.0, b_ord=3400, b_pv=490000, b_gp=315000.0, b_ref=31500.0,
        p_gmv=2919000.0, p_ord=10000, p_live=992460.0, p_gp=744345.0, p_pv=1450000, p_oos_h=12,
        pre_book=3500, pre_pay=2660, daily_sku_qty=240, oos_qty=380, stock_prep=10800, stock_sold=10100,
        ship_total=9800, ship_48h=9163, ref_7d=145950.0, ref_only=52542.0, ref_qual=35000.0, comp_pay=2200.0,
        peak_ord=1450, log_tickets=42,
        low_30d=295.0, tag_price=349.0, deal_price=289.0, hike_pct=0.00, price_comp=0,
        fake_no=45, fake_hollow='否', oversell_no=8, audit_note='高爆发高履约（差8.1万未过300万S线），全项合规零异常',
    ),
    dict(
        mid='MB-P07', name='麦兜出行装备旗舰店', cat='出行安全装备', mode='品牌旗舰', tenure_m=28, pre_tier='S',
        sku='BB-1000', sku_name='轻便婴儿车', list_p=999.0, promo_p=799.0, cost_p=398.0, cap_daily=900,
        pre_slot='主会场S级坑位', pre_budget=60000.0,
        b_gmv=1890000.0, b_ord=2250, b_pv=880000, b_gp=642600.0, b_ref=94500.0,
        p_gmv=5953500.0, p_ord=7400, p_live=2500470.0, p_gp=1696747.5, p_pv=3100000, p_oos_h=8,
        pre_book=3000, pre_pay=2400, daily_sku_qty=160, oos_qty=168, stock_prep=8000, stock_sold=7451,
        ship_total=7250, ship_48h=6946, ref_7d=267907.5, ref_only=101209.5, ref_qual=82000.0, comp_pay=2600.0,
        peak_ord=1050, log_tickets=54,
        low_30d=819.0, tag_price=999.0, deal_price=799.0, hike_pct=0.00, price_comp=0,
        fake_no=28, fake_hollow='否', oversell_no=5, audit_note='标杆大件领跑店，全周期稳态交付且无合规异常',
    ),
    dict(
        mid='MB-P08', name='禾麦元气辅食工坊', cat='奶粉辅食', mode='严选联营', tenure_m=16, pre_tier='A',
        sku='FP-02', sku_name='婴儿米粉原味250g', list_p=49.9, promo_p=34.9, cost_p=18.0, cap_daily=3500,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=728000.0, b_ord=18200, b_pv=460000, b_gp=240240.0, b_ref=29120.0,
        p_gmv=1201200.0, p_ord=33600, p_live=168168.0, p_gp=336336.0, p_pv=880000, p_oos_h=5,
        pre_book=5000, pre_pay=2600, daily_sku_qty=1050, oos_qty=900, stock_prep=42000, stock_sold=34418,
        ship_total=33000, ship_48h=29865, ref_7d=64864.8, ref_only=28828.8, ref_qual=22000.0, comp_pay=1900.0,
        peak_ord=4100, log_tickets=62,
        low_30d=36.0, tag_price=49.9, deal_price=34.9, hike_pct=0.02, price_comp=0,
        fake_no=160, fake_hollow='否', oversell_no=14, audit_note='预售转化及直播占比偏低，后端履约稳健且无合规风险',
    ),
    dict(
        mid='MB-P09', name='驰风母婴供应链专营店', cat='纸尿裤耗材', mode='供应链专营', tenure_m=14, pre_tier='A',
        sku='NB-Pull', sku_name='拉拉裤NB', list_p=99.0, promo_p=75.0, cost_p=36.0, cap_daily=2200,
        pre_slot='达人专场坑位', pre_budget=40000.0,
        b_gmv=630000.0, b_ord=8000, b_pv=360000, b_gp=176400.0, b_ref=31500.0,
        p_gmv=1512000.0, p_ord=20400, p_live=378000.0, p_gp=347760.0, p_pv=920000, p_oos_h=9,
        pre_book=4000, pre_pay=2640, daily_sku_qty=550, oos_qty=700, stock_prep=22000, stock_sold=20160,
        ship_total=20000, ship_48h=16400, ref_7d=151200.0, ref_only=60480.0, ref_qual=48000.0, comp_pay=38000.0,
        peak_ord=2900, log_tickets=410,
        low_30d=78.0, tag_price=99.0, deal_price=75.0, hike_pct=0.04, price_comp=1,
        fake_no=820, fake_hollow='是', oversell_no=40, audit_note='48h空转单号820单(4.10%)且核实存在异地空包首扫',
    ),
    dict(
        mid='MB-P10', name='安欣喂养直营店', cat='喂养用品', mode='严选联营', tenure_m=20, pre_tier='A',
        sku='FM-02', sku_name='辅食料理机', list_p=299.0, promo_p=229.0, cost_p=108.0, cap_daily=1100,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=930000.0, b_ord=3800, b_pv=440000, b_gp=306900.0, b_ref=41850.0,
        p_gmv=2250600.0, p_ord=10200, p_live=675180.0, p_gp=618915.0, p_pv=1290000, p_oos_h=30,
        pre_book=4000, pre_pay=2760, daily_sku_qty=280, oos_qty=1150, stock_prep=9830, stock_sold=9830,
        ship_total=10000, ship_48h=8850, ref_7d=144038.4, ref_only=54014.4, ref_qual=45000.0, comp_pay=7500.0,
        peak_ord=1480, log_tickets=195,
        low_30d=239.0, tag_price=299.0, deal_price=229.0, hike_pct=0.01, price_comp=0,
        fake_no=210, fake_hollow='否', oversell_no=32, audit_note='单号48h空转210单(2.10%)触发黄牌预警(未达3%红线)，且爆款断货30h',
    ),
    dict(
        mid='MB-P11', name='甜果芽喂养旗舰店', cat='喂养用品', mode='品牌旗舰', tenure_m=25, pre_tier='A',
        sku='PT-03', sku_name='恒温水壶1.5L', list_p=109.0, promo_p=75.0, cost_p=38.0, cap_daily=2600,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=784000.0, b_ord=9600, b_pv=430000, b_gp=266560.0, b_ref=35280.0,
        p_gmv=1842400.0, p_ord=24200, p_live=552720.0, p_gp=359268.0, p_pv=1120000, p_oos_h=5,
        pre_book=5000, pre_pay=3400, daily_sku_qty=680, oos_qty=480, stock_prep=26000, stock_sold=24565,
        ship_total=23800, ship_48h=21420, ref_7d=112386.4, ref_only=44217.6, ref_qual=39000.0, comp_pay=3000.0,
        peak_ord=3200, log_tickets=84,
        low_30d=79.0, tag_price=109.0, deal_price=75.0, hike_pct=0.00, price_comp=0,
        fake_no=115, fake_hollow='否', oversell_no=19, audit_note='平台满减+店铺券叠加导致毛利率跌14.5pp，合规正常',
    ),
    dict(
        mid='MB-P12', name='舒眠宝贝寝具专营店', cat='婴童家居寝具', mode='供应链专营', tenure_m=13, pre_tier='A',
        sku='SW-01', sku_name='防惊跳睡袋', list_p=119.0, promo_p=79.0, cost_p=38.0, cap_daily=1800,
        pre_slot='无', pre_budget=0.0,
        b_gmv=644000.0, b_ord=7600, b_pv=340000, b_gp=206080.0, b_ref=32200.0,
        p_gmv=1236480.0, p_ord=15600, p_live=247296.0, p_gp=166924.8, p_pv=720000, p_oos_h=4,
        pre_book=3000, pre_pay=1770, daily_sku_qty=450, oos_qty=320, stock_prep=17500, stock_sold=15652,
        ship_total=15200, ship_48h=13528, ref_7d=79134.72, ref_only=29675.52, ref_qual=28000.0, comp_pay=2500.0,
        peak_ord=2100, log_tickets=58,
        low_30d=82.0, tag_price=119.0, deal_price=79.0, hike_pct=0.00, price_comp=0,
        fake_no=75, fake_hollow='否', oversell_no=14, audit_note='盲目叠券致毛利率穿底至13.5%(-18.5pp)，且直播与预售蓄水偏弱',
    ),
    dict(
        mid='MB-P13', name='洁宝护幼洗护旗舰店', cat='婴童洗护', mode='品牌旗舰', tenure_m=27, pre_tier='S',
        sku='CM-50', sku_name='护臀膏50ml', list_p=29.9, promo_p=19.9, cost_p=7.5, cap_daily=15500,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=1232000.0, b_ord=52000, b_pv=710000, b_gp=431200.0, b_ref=49280.0,
        p_gmv=3511200.0, p_ord=168000, p_live=1158696.0, p_gp=1035804.0, p_pv=2150000, p_oos_h=22,
        pre_book=24000, pre_pay=17640, daily_sku_qty=5200, oos_qty=12860, stock_prep=176000, stock_sold=176000,
        ship_total=165000, ship_48h=153120, ref_7d=193116.0, ref_only=70224.0, ref_qual=64000.0, comp_pay=4200.0,
        peak_ord=23000, log_tickets=176,
        low_30d=20.9, tag_price=29.9, deal_price=19.9, hike_pct=0.00, price_comp=0,
        fake_no=660, fake_hollow='否', oversell_no=22, audit_note='护臀膏返场阶段售罄断货22小时，其余履约合规指标优良',
    ),
    dict(
        mid='MB-P14', name='童梦出行严选店', cat='出行安全装备', mode='严选联营', tenure_m=18, pre_tier='S',
        sku='CS-200', sku_name='提篮式安全座椅', list_p=699.0, promo_p=529.0, cost_p=268.0, cap_daily=550,
        pre_slot='主会场S级坑位', pre_budget=60000.0,
        b_gmv=1092000.0, b_ord=1950, b_pv=490000, b_gp=327600.0, b_ref=43680.0,
        p_gmv=3221400.0, p_ord=6000, p_live=1224132.0, p_gp=805350.0, p_pv=1680000, p_oos_h=26,
        pre_book=2200, pre_pay=1694, daily_sku_qty=180, oos_qty=720, stock_prep=5500, stock_sold=5500,
        ship_total=5750, ship_48h=4945, ref_7d=322140.0, ref_only=112749.0, ref_qual=96000.0, comp_pay=28000.0,
        peak_ord=920, log_tickets=295,
        low_30d=539.0, tag_price=699.0, deal_price=529.0, hike_pct=0.03, price_comp=1,
        fake_no=55, fake_hollow='否', oversell_no=210, audit_note='前端售罄后未下架持续超卖，强制退单210单(占支付单3.50%)触及H3红线',
    ),
    dict(
        mid='MB-P15', name='乐玩森林玩具专营店', cat='早教玩具', mode='供应链专营', tenure_m=15, pre_tier='A',
        sku='SW-60', sku_name='婴儿感统球60cm', list_p=59.9, promo_p=42.0, cost_p=22.0, cap_daily=2200,
        pre_slot='无', pre_budget=0.0,
        b_gmv=672000.0, b_ord=14500, b_pv=380000, b_gp=241920.0, b_ref=33600.0,
        p_gmv=1579200.0, p_ord=36800, p_live=489552.0, p_gp=489552.0, p_pv=1040000, p_oos_h=42,
        pre_book=6000, pre_pay=4050, daily_sku_qty=1350, oos_qty=10300, stock_prep=37600, stock_sold=37600,
        ship_total=36000, ship_48h=29700, ref_7d=129494.4, ref_only=52113.6, ref_qual=48000.0, comp_pay=16000.0,
        peak_ord=4900, log_tickets=245,
        low_30d=43.9, tag_price=59.9, deal_price=42.0, hike_pct=0.00, price_comp=0,
        fake_no=320, fake_hollow='否', oversell_no=36, audit_note='前中期卖爆后断货42h致损失43.26万(21.5%)，48h揽收82.5%，未触红线',
    ),
    dict(
        mid='MB-P16', name='奶瓶工匠旗舰店', cat='喂养用品', mode='品牌旗舰', tenure_m=21, pre_tier='A',
        sku='BF-250', sku_name='防胀气奶瓶250ml', list_p=42.0, promo_p=29.9, cost_p=13.0, cap_daily=4000,
        pre_slot='达人专场坑位', pre_budget=40000.0,
        b_gmv=700000.0, b_ord=21000, b_pv=410000, b_gp=231000.0, b_ref=28000.0,
        p_gmv=1610000.0, p_ord=52500, p_live=450800.0, p_gp=338100.0, p_pv=1080000, p_oos_h=6,
        pre_book=8000, pre_pay=5360, daily_sku_qty=1500, oos_qty=900, stock_prep=58000, stock_sold=53846,
        ship_total=51200, ship_48h=46080, ref_7d=94990.0, ref_only=37030.0, ref_qual=31000.0, comp_pay=2400.0,
        peak_ord=6800, log_tickets=92,
        low_30d=31.0, tag_price=42.0, deal_price=29.9, hike_pct=0.00, price_comp=0,
        fake_no=250, fake_hollow='否', oversell_no=20, audit_note='高性价比单品满减叠券致毛利率由33%跌至21%(-12pp)，合规正常',
    ),
    dict(
        mid='MB-P17', name='云朵纸品直营店', cat='纸尿裤耗材', mode='严选联营', tenure_m=17, pre_tier='A',
        sku='FW-80', sku_name='婴儿湿巾80抽', list_p=19.9, promo_p=12.9, cost_p=5.0, cap_daily=8000,
        pre_slot='无', pre_budget=0.0,
        b_gmv=840000.0, b_ord=52000, b_pv=510000, b_gp=235200.0, b_ref=42000.0,
        p_gmv=2058000.0, p_ord=144000, p_live=658560.0, p_gp=473340.0, p_pv=1420000, p_oos_h=12,
        pre_book=18000, pre_pay=12600, daily_sku_qty=4500, oos_qty=6000, stock_prep=168000, stock_sold=159535,
        ship_total=140000, ship_48h=102900, ref_7d=216090.0, ref_only=82320.0, ref_qual=95000.0, comp_pay=55000.0,
        peak_ord=21500, log_tickets=780,
        low_30d=13.9, tag_price=19.9, deal_price=12.9, hike_pct=0.00, price_comp=1,
        fake_no=980, fake_hollow='否', oversell_no=48, audit_note='大促峰值日单量超仓能2.6倍导致48h揽收跌至73.5%，退款率飙升至14.5%',
    ),
    dict(
        mid='MB-P18', name='宝贝安途严选专卖', cat='出行安全装备', mode='严选联营', tenure_m=14, pre_tier='A',
        sku='MB-300', sku_name='新生儿提篮', list_p=499.0, promo_p=399.0, cost_p=198.0, cap_daily=450,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=770000.0, b_ord=1850, b_pv=360000, b_gp=238700.0, b_ref=38500.0,
        p_gmv=1193500.0, p_ord=3600, p_live=143220.0, p_gp=310310.0, p_pv=640000, p_oos_h=6,
        pre_book=1250, pre_pay=600, daily_sku_qty=105, oos_qty=95, stock_prep=3800, stock_sold=2991,
        ship_total=3525, ship_48h=3102, ref_7d=83545.0, ref_only=29837.5, ref_qual=26000.0, comp_pay=4800.0,
        peak_ord=480, log_tickets=68,
        low_30d=409.0, tag_price=499.0, deal_price=399.0, hike_pct=0.02, price_comp=0,
        fake_no=32, fake_hollow='否', oversell_no=75, audit_note='超卖强退75单(占支付单2.08%)触发黄牌预警(未达2.5%/150单红线)，且直播转化低迷',
    ),
    dict(
        mid='MB-P19', name='星选母婴综合专营店', cat='喂养用品', mode='供应链专营', tenure_m=12, pre_tier='A',
        sku='SC-250', sku_name='吸管杯250ml', list_p=45.9, promo_p=32.9, cost_p=15.0, cap_daily=2600,
        pre_slot='品类会场坑位', pre_budget=40000.0,
        b_gmv=588000.0, b_ord=16000, b_pv=350000, b_gp=176400.0, b_ref=29400.0,
        p_gmv=1352400.0, p_ord=36400, p_live=311052.0, p_gp=284004.0, p_pv=810000, p_oos_h=10,
        pre_book=4500, pre_pay=2745, daily_sku_qty=880, oos_qty=1000, stock_prep=38000, stock_sold=36200,
        ship_total=35000, ship_48h=28350, ref_7d=128478.0, ref_only=47334.0, ref_qual=42000.0, comp_pay=26000.0,
        peak_ord=5200, log_tickets=340,
        low_30d=31.5, tag_price=55.0, deal_price=32.9, hike_pct=0.18, price_comp=8,
        fake_no=1260, fake_hollow='是', oversell_no=42, audit_note='调涨18%且实锤投诉8单(命中H1)叠加空转单号1260单(3.60%)及空包首扫(命中H2)',
    ),
    dict(
        mid='MB-P20', name='萌趣时光品牌店', cat='早教玩具', mode='品牌旗舰', tenure_m=23, pre_tier='A',
        sku='TK-Xmas', sku_name='节日积木礼盒', list_p=129.0, promo_p=89.0, cost_p=41.0, cap_daily=1800,
        pre_slot='达人专场坑位', pre_budget=40000.0,
        b_gmv=868000.0, b_ord=9200, b_pv=470000, b_gp=321160.0, b_ref=34720.0,
        p_gmv=1805440.0, p_ord=20200, p_live=343033.6, p_gp=577740.8, p_pv=1160000, p_oos_h=4,
        pre_book=4000, pre_pay=2380, daily_sku_qty=580, oos_qty=360, stock_prep=22000, stock_sold=20286,
        ship_total=19600, ship_48h=17875, ref_7d=93882.88, ref_only=36108.8, ref_qual=33000.0, comp_pay=2100.0,
        peak_ord=2750, log_tickets=65,
        low_30d=92.0, tag_price=129.0, deal_price=89.0, hike_pct=0.00, price_comp=0,
        fake_no=95, fake_hollow='否', oversell_no=11, audit_note='达人直播渗透率仅19.0%拖累爆发深度，履约与合规表现良好',
    ),
]


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def r1(x):
    return float(Decimal(str(x)).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP))


def split_14_float(total, weights):
    """按14天权重量化拆分为每天精确2位小数，确保14天加总严格等于total"""
    vals = [r2(total * w) for w in weights[:-1]]
    last = r2(total - sum(vals))
    vals.append(last)
    assert abs(r2(sum(vals)) - r2(total)) < 1e-9
    return vals


def split_14_int(total, weights):
    """按14天权重量化拆分为整数，确保14天加总严格等于total"""
    vals = [int(round(total * w)) for w in weights[:-1]]
    last = int(total) - sum(vals)
    vals.append(last)
    assert sum(vals) == int(total)
    return vals


def split_oos_hours(total_h):
    """把累计售罄停售小时数真实分配到双11后半段（11-11及11-17~11-21高峰返场）"""
    hrs = [0] * DAYS_WIN
    rem = int(total_h)
    # 先分配到第12~14天及第4天峰值日
    slots = [13, 12, 11, 10, 3, 4, 9]
    idx = 0
    while rem > 0:
        d = slots[idx % len(slots)]
        hrs[d] += 1
        rem -= 1
        idx += 1
    assert sum(hrs) == int(total_h)
    return hrs


# ============================================================
# 3. 构造原始日流水台账（先生成原始数据，再从原始表逐项复算）
# ============================================================
base_daily_rows = []
promo_daily_rows = []
base_dates = [(datetime.strptime(BASE_START, '%Y-%m-%d') + timedelta(days=i)).strftime('%Y-%m-%d') for i in range(DAYS_WIN)]
promo_dates = [(datetime.strptime(PROMO_START, '%Y-%m-%d') + timedelta(days=i)).strftime('%Y-%m-%d') for i in range(DAYS_WIN)]

for m in MERCHANTS:
    bg = split_14_float(m['b_gmv'], BASE_W)
    bo = split_14_int(m['b_ord'], BASE_W)
    bpv = split_14_int(m['b_pv'], BASE_W)
    bgp = split_14_float(m['b_gp'], BASE_W)
    bref = split_14_float(m['b_ref'], BASE_W)
    for i, d in enumerate(base_dates):
        base_daily_rows.append([m['mid'], d, bg[i], bo[i], bpv[i], bgp[i], bref[i]])

    pg = split_14_float(m['p_gmv'], PROMO_W)
    po = split_14_int(m['p_ord'], PROMO_W)
    plive = split_14_float(m['p_live'], PROMO_W)
    pgp = split_14_float(m['p_gp'], PROMO_W)
    ppv = split_14_int(m['p_pv'], PROMO_W)
    ph = split_oos_hours(m['p_oos_h'])
    for i, d in enumerate(promo_dates):
        promo_daily_rows.append([m['mid'], d, pg[i], po[i], plive[i], pgp[i], ppv[i], ph[i]])


# ============================================================
# 4. 辅助表格样式（复用 tmp/package_template/xlsx_common.py）
# ============================================================
THIN = Border(*[Side(style='thin', color='D0D0D0')] * 4)
SECT_FONT = Font(bold=True, size=11, color='1F4E78')
NOTE_FONT = Font(size=9, color='606060', italic=True)


def make_sheet(wb, name, title_text, notes, headers, rows, widths, fmts=None):
    if wb.active and wb.active.title == 'Sheet':
        ws = wb.active
        ws.title = name
    else:
        ws = wb.create_sheet(name)
    write_title(ws, title_text, len(headers))
    r = 2
    for nt in notes:
        c = ws.cell(row=r, column=1, value=nt)
        c.font = NOTE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 1
    hdr_row = r
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=hdr_row, column=j, value=h)
        c.border = THIN
    style_header(ws, hdr_row, len(headers))
    for i, row in enumerate(rows):
        rr = hdr_row + 1 + i
        for j, v in enumerate(row, 1):
            c = ws.cell(row=rr, column=j, value=v)
            c.border = THIN
            if fmts and j in fmts:
                c.number_format = fmts[j]
    wrap_all(ws, min_row=2)
    autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=hdr_row + 1, column=1)
    return ws


# ============================================================
# 5. 生成 5 份原始附件（attachments/）
# ============================================================
# 附件01：重点商家基础档案与日常基准流水
wb1 = openpyxl.Workbook()
ws_info1 = wb1.active
ws_info1.title = '口径说明'
write_title(ws_info1, '附件01 · 棉朵BloomBaby严选开放平台重点商家基础档案与日常基准流水', 6)
info1_rows = [
    ['评估时间锚点', ANCHOR_DATE, '双11大促复盘暨双12筹备期启动基准日'],
    ['日常基准窗口', '2025-10-08 ~ 2025-10-21（共14天）', '剔除国庆长假及双11蓄水预热的常规自然日销基准期'],
    ['入池商家范围', '20 家核心大促参战重点商家（MB-P01 ~ MB-P20）', '覆盖纸尿裤耗材/奶粉辅食/喂养用品/婴童洗护/婴童家居寝具/出行安全装备/早教玩具 7 大母婴类目'],
    ['日常日均GMV口径', 'Σ日常14天支付GMV / 14', '严禁用日均值简单平均替代，须从Sheet3原始日流水逐店加总复算'],
    ['大促前预锁坑位', '各商双11前意向锁定之双12资源坑位与预算(CNY)', '若商家长效合规被熔断(P-D)，其原预锁坑位及预算须全部收回并入双12可重配池'],
]
for idx, rdata in enumerate(info1_rows, 3):
    for j, val in enumerate(rdata, 1):
        c = ws_info1.cell(row=idx, column=j, value=val)
        c.border = THIN
        if j == 1:
            c.font = SECT_FONT
wrap_all(ws_info1, min_row=2)
autowidth(ws_info1, [20, 42, 58])

make_sheet(
    wb1, '商家主档案',
    '核心大促参战商家主档案（20家 · 货币CNY）',
    ['说明：合作模式含品牌旗舰/严选联营/供应链专营；单仓日均最大拣配能力反映日常常态峰值上限。'],
    ['商家ID', '商家名称', '一级类目', '合作模式', '入驻月数', '大促前层级', '核心爆款SKU', '爆款名称',
     '日常吊牌价CNY', '爆款大促券后均价CNY', '供货成本CNY', '单仓日均拣配上限(单)', '双11前预锁双12坑位', '预锁补贴预算CNY'],
    [[m['mid'], m['name'], m['cat'], m['mode'], m['tenure_m'], m['pre_tier'], m['sku'], m['sku_name'],
      m['list_p'], m['promo_p'], m['cost_p'], m['cap_daily'], m['pre_slot'], m['pre_budget']] for m in MERCHANTS],
    [10, 24, 15, 13, 10, 11, 13, 24, 14, 18, 12, 18, 18, 16],
    fmts={9: '#,##0.00', 10: '#,##0.00', 11: '#,##0.00', 12: '#,##0', 14: '#,##0.00'}
)
make_sheet(
    wb1, '日常基准期日流水',
    '日常基准期每日原始交易台账（2025-10-08 ~ 2025-10-21 · 20商×14天=280行）',
    ['说明：日常毛利额为扣减商品成本与日常满减优惠后的净毛利（CNY）；日常退款金额为基准期内已发生退款（CNY）。'],
    ['商家ID', '日期', '日常支付GMV_CNY', '日常支付订单数', '日常店铺曝光PV', '日常毛利额_CNY', '日常退款金额_CNY'],
    base_daily_rows,
    [10, 13, 18, 15, 16, 17, 17],
    fmts={3: '#,##0.00', 4: '#,##0', 5: '#,##0', 6: '#,##0.00', 7: '#,##0.00'}
)
wb1.save(os.path.join(ATT, '附件01_重点商家基础档案与日常基准流水.xlsx'))

# 附件02：双11大促日销与预售直播流水
wb2 = openpyxl.Workbook()
ws_info2 = wb2.active
ws_info2.title = '口径说明'
write_title(ws_info2, '附件02 · 双11大促日销、预售蓄水与爆款售罄原始台账', 6)
info2_rows = [
    ['双11爆发窗口', '2025-11-08 ~ 2025-11-21（共14天）', '包含开门红爆发(11-08~11)、常态促销(11-12~17)及返场冲刺(11-18~21)'],
    ['大促爆发系数', '大促日均GMV ÷ 日常日均GMV', '等价于 双11爆发期14天总支付GMV ÷ 日常基准期14天总支付GMV'],
    ['预售转化率', '预售尾款支付订单数 ÷ 预售付定订单数', '考核10-24~11-07预售蓄水在爆发期尾款转化效率'],
    ['直播成交占比', 'Σ双11直播间成交GMV ÷ 双11总支付GMV', '包含店铺自播与达人专场分销归因GMV'],
    ['爆款缺货损失GMV', '售罄时段预估损失件数 × 爆款大促券后均价', '缺货损失率 = 爆款缺货损失GMV ÷ (大促总支付GMV + 爆款缺货损失GMV)'],
]
for idx, rdata in enumerate(info2_rows, 3):
    for j, val in enumerate(rdata, 1):
        c = ws_info2.cell(row=idx, column=j, value=val)
        c.border = THIN
        if j == 1:
            c.font = SECT_FONT
wrap_all(ws_info2, min_row=2)
autowidth(ws_info2, [20, 42, 58])

make_sheet(
    wb2, '双11大促日流水',
    '双11爆发期每日原始交易台账（2025-11-08 ~ 2025-11-21 · 20商×14天=280行）',
    ['说明：大促满减及券后毛利额已扣减平台跨店满减商家分摊、店铺优惠券及商品采购成本（CNY）。'],
    ['商家ID', '日期', '大促支付GMV_CNY', '大促支付订单数', '直播间成交GMV_CNY', '大促满减及券后毛利额_CNY', '店铺曝光PV', '爆款售罄停售小时数_h'],
    promo_daily_rows,
    [10, 13, 18, 15, 19, 24, 14, 20],
    fmts={3: '#,##0.00', 4: '#,##0', 5: '#,##0.00', 6: '#,##0.00', 7: '#,##0', 8: '#,##0'}
)
make_sheet(
    wb2, '预售蓄水与爆款售罄明细',
    '预售蓄水转化及核心爆款备货售罄损失监测台账（20家）',
    ['说明：累计售罄断货小时数须与日流水加总一致；售罄时段预估损失件数为平台断货监测模型按同时段访客×加购转化还原。'],
    ['商家ID', '预售付定订单数', '预售尾款支付订单数', '核心爆款SKU', '爆款大促券后均价_CNY',
     '爆款大促日均正常需求件数', '累计售罄断货小时数_h', '售罄时段预估损失件数', '大促备货总库存件数', '大促实际动销件数'],
    [[m['mid'], m['pre_book'], m['pre_pay'], m['sku'], m['promo_p'],
      m['daily_sku_qty'], m['p_oos_h'], m['oos_qty'], m['stock_prep'], m['stock_sold']] for m in MERCHANTS],
    [10, 15, 18, 13, 20, 22, 20, 20, 18, 16],
    fmts={2: '#,##0', 3: '#,##0', 5: '#,##0.00', 6: '#,##0', 7: '#,##0', 8: '#,##0', 9: '#,##0', 10: '#,##0'}
)
wb2.save(os.path.join(ATT, '附件02_双11大促日销与预售直播流水.xlsx'))

# 附件03：大促仓配履约与售后退款台账
wb3 = openpyxl.Workbook()
ws_info3 = wb3.active
ws_info3.title = '口径说明'
write_title(ws_info3, '附件03 · 双11大促仓配揽收履约与大促后7天售后退款台账', 6)
info3_rows = [
    ['履约统计口径', '应发总订单数 = 大促支付订单数 - 未发货前置取消单数', '且 应发总订单数 = 48h内揽收订单数 + 超48h未揽收订单数'],
    ['48h揽收准时率', '48h内揽收订单数 ÷ 应发总订单数', '以物流公司首条有效揽收扫描回传时间为准'],
    ['大促后7天退款率', '(大促后7天内退货退款金额 + 仅退款及取消订单金额) ÷ 大促总支付GMV', '统一截数至 2025-11-24（首波已满7天追踪窗，返场波次覆盖3~6天高频退货峰期）'],
    ['赔付支出口径', '超时赔付及客诉补偿支出(CNY)', '包含48h延迟发货平台自动划扣赔付及大促客诉安抚补偿金'],
]
for idx, rdata in enumerate(info3_rows, 3):
    for j, val in enumerate(rdata, 1):
        c = ws_info3.cell(row=idx, column=j, value=val)
        c.border = THIN
        if j == 1:
            c.font = SECT_FONT
wrap_all(ws_info3, min_row=2)
autowidth(ws_info3, [20, 46, 56])

make_sheet(
    wb3, '履约与售后原始计数',
    '双11大促物流履约与售后退款原始计数台账（截至2025-11-24 · 20家）',
    ['说明：严禁改变分子分母口径；各店铺峰值单日下单量可对照附件01单仓日均拣配上限评估爆仓承压倍数。'],
    ['商家ID', '应发总订单数', '48h内揽收订单数', '超48h未揽收订单数', '大促后7天内退货退款金额_CNY',
     '仅退款及取消订单金额_CNY', '其中质量及破损引发退款金额_CNY', '超时赔付及客诉补偿支出_CNY', '峰值单日下单量_单', '物流投诉工单数'],
    [[m['mid'], m['ship_total'], m['ship_48h'], m['ship_total'] - m['ship_48h'], m['ref_7d'],
      m['ref_only'], m['ref_qual'], m['comp_pay'], m['peak_ord'], m['log_tickets']] for m in MERCHANTS],
    [10, 14, 16, 17, 22, 22, 24, 22, 16, 15],
    fmts={2: '#,##0', 3: '#,##0', 4: '#,##0', 5: '#,##0.00', 6: '#,##0.00', 7: '#,##0.00', 8: '#,##0.00', 9: '#,##0', 10: '#,##0'}
)
wb3.save(os.path.join(ATT, '附件03_大促仓配履约与售后退款台账.xlsx'))

# 附件04：大促合规风控核查底账
wb4 = openpyxl.Workbook()
ws_info4 = wb4.active
ws_info4.title = '口径说明'
write_title(ws_info4, '附件04 · 双11大促合规风控稽核底账（价格/虚假发货/超卖强退）', 6)
info4_rows = [
    ['H1 先涨后降稽核', '监测窗口 2025-10-08 ~ 2025-11-21', '记录近30天日常最低券后价、大促前15天调价涨幅、大促实际券后到手价及平台价保实锤投诉数'],
    ['H2 虚假发货稽核', '监测窗口 2025-11-08 ~ 2025-11-23', '记录上传单号超48h无实际揽收轨迹单数（空转率分母=附件03应发总订单数）及风控空包首扫抽检结果'],
    ['H3 超卖强退稽核', '监测窗口 2025-11-08 ~ 2025-11-24', '记录爆款售罄后未下架引发的超卖强退/引导撤单数（超卖强退率分母=附件02大促总支付订单数）'],
    ['判定指引', '本底账仅陈述客观稽核事实', '最终「一票熔断(P-D) / 黄牌预警 / 合规正常」结论须严格按附件05 PRM-05阈值规则判定'],
]
for idx, rdata in enumerate(info4_rows, 3):
    for j, val in enumerate(rdata, 1):
        c = ws_info4.cell(row=idx, column=j, value=val)
        c.border = THIN
        if j == 1:
            c.font = SECT_FONT
wrap_all(ws_info4, min_row=2)
autowidth(ws_info4, [20, 36, 62])

make_sheet(
    wb4, '合规风控稽核明细',
    '双11大促三大合规红线客观稽核记录表（20家 · 2025-11-24截数）',
    ['说明：价格字段单位为CNY；大促前15天调价涨幅=基准标价/销售价上调百分比。'],
    ['商家ID', '近30天日常最低券后价_CNY', '大促页面划线原价_CNY', '大促实际券后到手价_CNY',
     '大促前15天调价涨幅', '价格欺诈实锤投诉单数', '上传单号48h无揽收轨迹单数',
     '风控核实空包或异地虚假首扫', '超卖无货强制退单或引导撤单数', '稽核原始事件备注'],
    [[m['mid'], m['low_30d'], m['tag_price'], m['deal_price'], m['hike_pct'],
      m['price_comp'], m['fake_no'], m['fake_hollow'], m['oversell_no'], m['audit_note']] for m in MERCHANTS],
    [10, 22, 20, 20, 17, 19, 23, 23, 24, 48],
    fmts={2: '#,##0.00', 3: '#,##0.00', 4: '#,##0.00', 5: '0.0%', 6: '#,##0', 7: '#,##0', 9: '#,##0'}
)
wb4.save(os.path.join(ATT, '附件04_大促合规风控核查底账.xlsx'))

# 附件05：大促分层诊断规则与双12资源池
wb5 = openpyxl.Workbook()
ws_info5 = wb5.active
ws_info5.title = '口径说明'
write_title(ws_info5, '附件05 · 棉朵BloomBaby商家运营中心大促分层诊断规则与双12资源池', 6)
info5_rows = [
    ['唯一裁决口径', 'PRM-01 ~ PRM-08 为本题全链路计算、分层、归因、熔断与双12坑位重配的唯一依据', '严禁臆造或替换规则阈值；所有百分比加权汇总均按分子之和÷分母之和计算'],
    ['数值精度规范', '金额保留2位小数(CNY)，爆发系数保留2位小数(x)，比率百分比保留1位小数(%)，优先级得分保留1位小数', '所有底层复算在浮点精度下进行并按四舍五入输出展示'],
    ['时间与范围', '基准日 2025-11-24；日常期 10-08~10-21(14天)；爆发期 11-08~11-21(14天)', '入池共20家棉朵BloomBaby严选开放平台核心大促参战重点商家'],
]
for idx, rdata in enumerate(info5_rows, 3):
    for j, val in enumerate(rdata, 1):
        c = ws_info5.cell(row=idx, column=j, value=val)
        c.border = THIN
        if j == 1:
            c.font = SECT_FONT
wrap_all(ws_info5, min_row=2)
autowidth(ws_info5, [20, 56, 48])

PRM_RULES = [
    ('PRM-01', '核心指标复算公式',
     '①日常日均GMV=Σ日常14天支付GMV/14；日常毛利率=Σ日常毛利额/Σ日常支付GMV；\n'
     '②大促总支付GMV=Σ双11 14天支付GMV；大促日均GMV=大促总支付GMV/14；\n'
     '③大促爆发系数=大促日均GMV÷日常日均GMV；\n'
     '④预售转化率=预售尾款支付订单数÷预售付定订单数；直播成交占比=Σ直播间成交GMV÷大促总支付GMV；\n'
     '⑤大促毛利率=Σ大促满减及券后毛利额÷大促总支付GMV；毛利变化(pp)=(大促毛利率-日常毛利率)×100；\n'
     '⑥爆款缺货损失GMV=售罄时段预估损失件数×爆款大促券后均价；缺货损失率=缺货损失GMV÷(大促总支付GMV+缺货损失GMV)；\n'
     '⑦48h揽收准时率=48h内揽收订单数÷应发总订单数；大促后7天退款率=(7天内退货退款金额+仅退款及取消金额)÷大促总支付GMV。',
     '全部20家商家'),
    ('PRM-02', '大促四档分层门槛',
     '判定严格遵循「先合规熔断、再经营分层」：\n'
     '• 合规熔断层(P-D)：命中PRM-05任一红线即一票否决降入P-D（无视GMV体量与爆发）；\n'
     '• 大促领跑层(P-S)：未熔断且同时满足 大促总GMV≥¥3,000,000、爆发系数≥2.80x、48h揽收准时率≥92.0%、7天退款率≤9.0%、大促毛利率≥22.0%；\n'
     '• 爆发可扩层(P-A)：未熔断未达P-S，且同时满足 大促总GMV≥¥1,200,000、爆发系数≥2.00x、48h揽收准时率≥85.0%、7天退款率≤12.0%；\n'
     '• 承压失速层(P-B)：未熔断但不满足P-A任一项条件（如爆发<2.00x，或48h揽收<85.0%，或7天退款>12.0%，或大促GMV<¥1,200,000）。',
     '全部20家商家'),
    ('PRM-03', '失速与承压形态诊断',
     '区分P-S/P-A/P-B/P-D核心经营形态：\n'
     '• 「合规红线熔断」：归属P-D；\n'
     '• 「高爆发高履约（健康领跑）」：归属P-S；\n'
     '• 「前端卖爆但后端爆仓」：未熔断，爆发系数≥2.20x 且满足(48h揽收<85.0% 或 缺货损失率≥12.0% 或 7天退款率>12.0%)；\n'
     '• 「预售蓄水不足直播拉胯」：未熔断，48h揽收≥85.0% 且 爆发系数<2.00x 且满足(预售转化率<62.0% 或 直播成交占比<22.0%)；\n'
     '• 「高爆发轻度承压（扩容调优）」：未熔断之其余P-A（大促达标但存在局部缺货/直播偏低/价盘稀释瓶颈）。',
     '全部20家商家'),
    ('PRM-04', '四大瓶颈损失量化与优先级排序',
     '对每家商家核算四大典型瓶颈分项损失额(CNY)：\n'
     '①备货断货漏损 L1 = 爆款缺货损失GMV；\n'
     '②仓配爆仓履约逾期 L2 = 超时赔付及客诉补偿支出 + MAX(0, 7天退款率 - 8.0%) × 大促总支付GMV × 0.50；\n'
     '③满减价盘稀释(毛利穿底) L3 = MAX(0, 日常毛利率 - 6.0% - 大促毛利率) × 大促总支付GMV；\n'
     '④直播转化拉胯 L4 = IF(爆发系数<2.20x, (2.20×日常14天GMV - 大促总支付GMV)×0.60, 0)；\n'
     '主瓶颈 = argmax(L1, L2, L3, L4)；次瓶颈 = 第二大非零项；总瓶颈损失额 L_total = L1+L2+L3+L4；\n'
     '瓶颈损失占比 = L_total ÷ (大促总支付GMV + L1)；\n'
     '优先级得分(0-100) = ROUND(40×MIN(1, L_total/1,200,000) + 40×MIN(1, 瓶颈损失占比/0.35) + 紧迫加分, 1)，其中紧迫加分：P-D=20、P-B=15、P-A=10、P-S=0。',
     '全池优先级降序排列'),
    ('PRM-05', '大促合规红线熔断与黄牌预警',
     '【一票熔断红线（命中>=1项降入P-D）】：\n'
     '• H1 先涨后降价格欺诈：前15天调价涨幅≥15.0% 且 券后到手价≥近30天日常最低价 且 实锤投诉≥5单；\n'
     '• H2 虚假发货/单号空转：空转率(48h无揽收轨迹单数÷应发总订单数)≥3.0% 或 空包/异地虚假首扫核实="是"；\n'
     '• H3 超卖无货强制退单：超卖强退率(超卖退单数÷大促总支付订单数)≥2.5% 或 超卖强退单数≥150单。\n'
     '【黄牌预警观察线（未熔断但记入黄牌自查限权）】：\n'
     '• Y1：前15天涨幅∈[10%,15%) 或 实锤投诉∈[2,4]单；\n'
     '• Y2：空转率∈[1.5%,3.0%) 且 无空包核实；\n'
     '• Y3：超卖强退率∈[1.5%,2.5%) 且 超卖退单∈[70,149]单。',
     '全部20家商家'),
    ('PRM-06', '双12坑位重配与扶持策略匹配',
     '可用双12重配预算池 = P-D释放原预锁预算合计 + 平台新增专项资金(¥280,000)。策略匹配规则：\n'
     '• P-D：一票熔断取消资格(¥0)，回收全部原锁坑位与预算；\n'
     '• P-S：缺货损失率<5.0% →「主会场S级坑位」；缺货损失率≥5.0% →「预售备货绿色仓容补贴」；\n'
     '• P-A：若「主会场S级坑位」有余位(上限3席)且无黄牌且爆发系数≥2.70x → 递补「主会场S级坑位」；余者按主瓶颈匹配：「备货断货漏损/仓配爆仓履约逾期」→「预售备货绿色仓容补贴」，「直播转化拉胯」→「达人专场加推」，「满减价盘稀释」→「价盘重构与组合装毛利保护」；\n'
     '• P-B：若带黄牌预警 或 48h揽收<78.0% →「合规整改观察与仓配限流兜底」；否则(无黄牌且48h≥78%)按主瓶颈匹配绿色仓容补贴/达人加推/价盘重构，均受Sheet3席位上限与总预算上限约束。',
     '双12筹备重配'),
    ('PRM-07', '分层汇总与类目汇总加权口径',
     '所有分层/类目/全池汇总表的比率指标必须使用严格加权口径（分子之和÷分母之和），例如：\n'
     '加权爆发系数 = 分组大促总GMV ÷ 分组日常14天GMV；\n'
     '加权48h揽收准时率 = 分组48h揽收单数之和 ÷ 分组应发总订单数之和；\n'
     '加权7天退款率 = 分组7天累计退款额之和 ÷ 分组大促总GMV之和；\n'
     '禁止对单店比率做算术平均。',
     '汇总表与透视表'),
    ('PRM-08', '双12预期净增量GMV与ROI测算',
     '单商双12预期净增量GMV(CNY) = ROUND(双11大促总支付GMV × 策略包基础拉升系数α + 商家总瓶颈损失额 × 瓶颈修复系数β, 2)，各包(α, β)见Sheet3；\n'
     '单商/全池扶持ROI = 预期净增量GMV ÷ 双12重配扶持预算(CNY)。P-D商家净增量GMV=¥0.00。',
     '全部20家商家'),
]
make_sheet(
    wb5, 'PRM规则引擎(PRM-01~08)',
    '商家增长瓶颈诊断与双12重配核心规则表（PRM-01 ~ PRM-08）',
    ['说明：本表完整披露全部阈值、公式与分配优先级，交付物所有结论须能按本表直接复算。'],
    ['规则编号', '规则名称', '规则定义与计算公式', '适用范围'],
    PRM_RULES,
    [12, 26, 98, 18]
)

PKG_ROWS = [[k, v['cost'], v['cap'], v['alpha'], v['beta'], v['cond'], v['action']] for k, v in PACKAGES.items()]
make_sheet(
    wb5, '双12可重配坑位与预算池',
    '双12可重配扶持策略包配额上限、成本与增效系数表（PRM-06 / PRM-08）',
    [f'平台新增专项重配预算 = ¥{PLATFORM_ADD_BUDGET:,.2f}；可用重配总预算 = P-D熔断释放原预锁预算合计 + ¥{PLATFORM_ADD_BUDGET:,.2f}。'],
    ['双12重配策略包', '单商核算成本CNY', '席位配额上限', '基础拉升系数α', '瓶颈修复系数β', '准入条件', '核心扶持与执行动作'],
    PKG_ROWS,
    [28, 16, 14, 15, 15, 42, 46],
    fmts={2: '#,##0.00', 3: '#,##0', 4: '0.0%', 5: '0.0%'}
)

AC_ROWS = [
    ['AC-01', '全指标底层复算一致', '从附件01/02 280行原始日流水与附件03/04原始计数精确复算20商全部指标，无算术平均替代加权'],
    ['AC-02', '合规一票熔断先决', '按PRM-05核查H1/H2/H3红线与Y1/Y2/Y3黄牌，命中红线者无条件降入P-D并释放其原锁双12坑位预算'],
    ['AC-03', '分层与失速诊断准确', '按PRM-02/03输出P-S/P-A/P-B/P-D四层判定，严格区分「前端卖爆但后端爆仓」与「预售蓄水不足直播拉胯」'],
    ['AC-04', '瓶颈归因与排序可复现', '按PRM-04核算L1~L4分项损失、主次瓶颈、总损失额及优先级得分，给出20家完整优先级降序榜单'],
    ['AC-05', '双12坑位与预算刚性约束', '按PRM-06/08分配双12策略包，总预算≤(释放预算+¥280,000)且各包席位≤上限，测算预期净增量GMV与ROI'],
    ['AC-06', '交付物6表齐全可审计', '输出《双11大促商家分层诊断与双12坑位重配报告.xlsx》含6个指定Sheet，汇总与明细100%钩稽'],
]
make_sheet(
    wb5, '验收标准',
    '任务验收标准（AC-01 ~ AC-06）',
    ['交付要求：所有金额统一CNY；所有判定须引用PRM规则编号或原始字段。'],
    ['验收编号', '验收项目', '验收标准'],
    AC_ROWS,
    [12, 24, 92]
)
wb5.save(os.path.join(ATT, '附件05_大促分层诊断规则与双12资源池.xlsx'))
print('Attachments written:', sorted(os.listdir(ATT)))


# ============================================================
# 6. 严格从保存的 5 份附件 XLSX 读回原始数据，逐项复算！
# ============================================================
def read_sheet_rows(path, sheet_name):
    wb_r = openpyxl.load_workbook(path, data_only=True)
    ws_r = wb_r[sheet_name]
    rows = list(ws_r.iter_rows(values_only=True))
    # 定位表头行（第一列为 '商家ID' 的行）
    hdr_idx = None
    for i, row in enumerate(rows):
        if row and row[0] == '商家ID':
            hdr_idx = i
            break
    assert hdr_idx is not None, f'Cannot find header in {path}:{sheet_name}'
    hdr = rows[hdr_idx]
    out = []
    for row in rows[hdr_idx + 1:]:
        if row[0] is not None:
            out.append(dict(zip(hdr, row)))
    return out


att1_master = read_sheet_rows(os.path.join(ATT, '附件01_重点商家基础档案与日常基准流水.xlsx'), '商家主档案')
att1_daily = read_sheet_rows(os.path.join(ATT, '附件01_重点商家基础档案与日常基准流水.xlsx'), '日常基准期日流水')
att2_daily = read_sheet_rows(os.path.join(ATT, '附件02_双11大促日销与预售直播流水.xlsx'), '双11大促日流水')
att2_presale = read_sheet_rows(os.path.join(ATT, '附件02_双11大促日销与预售直播流水.xlsx'), '预售蓄水与爆款售罄明细')
att3_fulfill = read_sheet_rows(os.path.join(ATT, '附件03_大促仓配履约与售后退款台账.xlsx'), '履约与售后原始计数')
att4_audit = read_sheet_rows(os.path.join(ATT, '附件04_大促合规风控核查底账.xlsx'), '合规风控稽核明细')

# 聚合日流水
base_agg = {}
for row in att1_daily:
    mid = row['商家ID']
    d = base_agg.setdefault(mid, dict(gmv=0.0, ord=0, pv=0, gp=0.0, ref=0.0, days=0))
    d['gmv'] += float(row['日常支付GMV_CNY'])
    d['ord'] += int(row['日常支付订单数'])
    d['pv'] += int(row['日常店铺曝光PV'])
    d['gp'] += float(row['日常毛利额_CNY'])
    d['ref'] += float(row['日常退款金额_CNY'])
    d['days'] += 1

promo_agg = {}
for row in att2_daily:
    mid = row['商家ID']
    d = promo_agg.setdefault(mid, dict(gmv=0.0, ord=0, live=0.0, gp=0.0, pv=0, oos_h=0, days=0))
    d['gmv'] += float(row['大促支付GMV_CNY'])
    d['ord'] += int(row['大促支付订单数'])
    d['live'] += float(row['直播间成交GMV_CNY'])
    d['gp'] += float(row['大促满减及券后毛利额_CNY'])
    d['pv'] += int(row['店铺曝光PV'])
    d['oos_h'] += int(row['爆款售罄停售小时数_h'])
    d['days'] += 1

presale_map = {r['商家ID']: r for r in att2_presale}
fulfill_map = {r['商家ID']: r for r in att3_fulfill}
audit_map = {r['商家ID']: r for r in att4_audit}

RECS = []
for ms in att1_master:
    mid = ms['商家ID']
    b = base_agg[mid]
    p = promo_agg[mid]
    ps = presale_map[mid]
    fl = fulfill_map[mid]
    au = audit_map[mid]
    assert b['days'] == DAYS_WIN and p['days'] == DAYS_WIN
    assert p['oos_h'] == int(ps['累计售罄断货小时数_h'])
    assert int(fl['应发总订单数']) == int(fl['48h内揽收订单数']) + int(fl['超48h未揽收订单数'])

    # PRM-01 基础与大促指标
    b_gmv = r2(b['gmv'])
    b_daily_gmv = r2(b_gmv / DAYS_WIN)
    b_gp = r2(b['gp'])
    b_margin = b_gp / b_gmv

    p_gmv = r2(p['gmv'])
    p_daily_gmv = r2(p_gmv / DAYS_WIN)
    p_gp = r2(p['gp'])
    p_live = r2(p['live'])
    burst = p_daily_gmv / b_daily_gmv
    presale_cvr = int(ps['预售尾款支付订单数']) / int(ps['预售付定订单数'])
    live_share = p_live / p_gmv
    p_margin = p_gp / p_gmv
    margin_diff_pp = (p_margin - b_margin) * 100.0

    oos_loss_gmv = r2(int(ps['售罄时段预估损失件数']) * float(ps['爆款大促券后均价_CNY']))
    oos_loss_rate = oos_loss_gmv / (p_gmv + oos_loss_gmv)

    ship_tot = int(fl['应发总订单数'])
    ship_48 = int(fl['48h内揽收订单数'])
    pickup_48h_rate = ship_48 / ship_tot

    ref_total = r2(float(fl['大促后7天内退货退款金额_CNY']) + float(fl['仅退款及取消订单金额_CNY']))
    ref_7d_rate = ref_total / p_gmv
    comp_pay = r2(float(fl['超时赔付及客诉补偿支出_CNY']))
    peak_ratio = int(fl['峰值单日下单量_单']) / int(ms['单仓日均拣配上限(单)'])

    # PRM-05 合规红线与黄牌预警判定
    hike = float(au['大促前15天调价涨幅'])
    deal_p = float(au['大促实际券后到手价_CNY'])
    low_30 = float(au['近30天日常最低券后价_CNY'])
    p_comp = int(au['价格欺诈实锤投诉单数'])
    fake_cnt = int(au['上传单号48h无揽收轨迹单数'])
    fake_rate = fake_cnt / ship_tot
    fake_hollow = (au['风控核实空包或异地虚假首扫'] == '是')
    oversell_cnt = int(au['超卖无货强制退单或引导撤单数'])
    oversell_rate = oversell_cnt / int(p['ord'])

    h1 = (hike >= H1_HIKE_MIN and deal_p >= low_30 and p_comp >= H1_COMP_MIN)
    h2 = (fake_rate >= H2_FAKE_RATE_MIN or fake_hollow)
    h3 = (oversell_rate >= H3_OVERSELL_RATE_MIN or oversell_cnt >= H3_OVERSELL_CNT_MIN)
    red_hits = []
    if h1:
        red_hits.append('H1先涨后降')
    if h2:
        red_hits.append('H2虚假发货')
    if h3:
        red_hits.append('H3超卖强退')

    y1 = (not h1) and ((Y1_HIKE_MIN <= hike < H1_HIKE_MIN) or (Y1_COMP_MIN <= p_comp < H1_COMP_MIN))
    y2 = (not h2) and (Y2_FAKE_RATE_MIN <= fake_rate < H2_FAKE_RATE_MIN)
    y3 = (not h3) and (Y3_OVERSELL_RATE_MIN <= oversell_rate < H3_OVERSELL_RATE_MIN or Y3_OVERSELL_CNT_MIN <= oversell_cnt < H3_OVERSELL_CNT_MIN)
    yellow_hits = []
    if y1:
        yellow_hits.append('Y1调价关注')
    if y2:
        yellow_hits.append(f'Y2空转率{fake_rate*100:.2f}%')
    if y3:
        yellow_hits.append(f'Y3超卖强退{oversell_rate*100:.2f}%')

    if red_hits:
        comp_status = '一票熔断'
    elif yellow_hits:
        comp_status = '黄牌预警'
    else:
        comp_status = '合规正常'

    # PRM-02 四档分层
    if red_hits:
        tier = 'P-D'
    elif (p_gmv >= PS_MIN_GMV and burst >= PS_MIN_BURST and pickup_48h_rate >= PS_MIN_PICKUP
          and ref_7d_rate <= PS_MAX_REFUND and p_margin >= PS_MIN_MARGIN):
        tier = 'P-S'
    elif (p_gmv >= PA_MIN_GMV and burst >= PA_MIN_BURST and pickup_48h_rate >= PA_MIN_PICKUP
          and ref_7d_rate <= PA_MAX_REFUND):
        tier = 'P-A'
    else:
        tier = 'P-B'

    # PRM-03 诊断类型
    if tier == 'P-D':
        diag_type = '合规红线熔断'
    elif tier == 'P-S':
        diag_type = '高爆发高履约（健康领跑）'
    elif (burst >= OVERLOAD_BURST and (pickup_48h_rate < OVERLOAD_PICKUP or oos_loss_rate >= OVERLOAD_STOCKOUT or ref_7d_rate > OVERLOAD_REFUND)):
        diag_type = '前端卖爆但后端爆仓'
    elif (pickup_48h_rate >= LAGGING_PICKUP and burst < LAGGING_BURST and (presale_cvr < LAGGING_PRESALE or live_share < LAGGING_LIVE)):
        diag_type = '预售蓄水不足直播拉胯'
    elif tier == 'P-A':
        diag_type = '高爆发轻度承压（扩容调优）'
    else:
        diag_type = '复合型经营承压'

    # PRM-04 四大瓶颈损失量化与主次瓶颈、优先级得分
    l1 = oos_loss_gmv
    l2 = r2(comp_pay + max(0.0, ref_7d_rate - REFUND_HEALTH_BASE) * p_gmv * REFUND_LOSS_FACTOR)
    l3 = r2(max(0.0, b_margin - MARGIN_PROMO_ALLOW - p_margin) * p_gmv)
    l4 = r2((LIVE_TARGET_BURST * b_gmv - p_gmv) * LIVE_OPP_FACTOR) if burst < LIVE_TARGET_BURST else 0.0
    l_dict = {
        '备货断货漏损': l1,
        '仓配爆仓履约逾期': l2,
        '满减价盘稀释': l3,
        '直播转化拉胯': l4,
    }
    ranked_b = sorted(l_dict.items(), key=lambda kv: (-kv[1], kv[0]))
    main_b, main_loss = ranked_b[0]
    sec_b = ranked_b[1][0] if ranked_b[1][1] > 0 else '无显著次瓶颈'
    l_total = r2(l1 + l2 + l3 + l4)
    loss_ratio = l_total / (p_gmv + l1)
    urg = URGENCY_PTS[tier]
    prio_score = r1(40.0 * min(1.0, l_total / 1200000.0) + 40.0 * min(1.0, loss_ratio / 0.35) + urg)

    RECS.append(dict(
        mid=mid, name=ms['商家名称'], cat=ms['一级类目'], mode=ms['合作模式'],
        tenure_m=int(ms['入驻月数']), pre_tier=ms['大促前层级'],
        sku=ms['核心爆款SKU'], sku_name=ms['爆款名称'],
        pre_slot=ms['双11前预锁双12坑位'], pre_budget=r2(ms['预锁补贴预算CNY']),
        b_gmv=b_gmv, b_daily_gmv=b_daily_gmv, b_gp=b_gp, b_margin=b_margin,
        p_gmv=p_gmv, p_daily_gmv=p_daily_gmv, p_ord=int(p['ord']), p_gp=p_gp, p_live=p_live,
        burst=burst, presale_cvr=presale_cvr, live_share=live_share,
        p_margin=p_margin, margin_diff_pp=margin_diff_pp,
        oos_h=p['oos_h'], oos_qty=int(ps['售罄时段预估损失件数']),
        oos_loss_gmv=oos_loss_gmv, oos_loss_rate=oos_loss_rate,
        ship_tot=ship_tot, ship_48=ship_48, pickup_48h_rate=pickup_48h_rate,
        ref_total=ref_total, ref_7d_rate=ref_7d_rate, comp_pay=comp_pay, peak_ratio=peak_ratio,
        hike=hike, deal_p=deal_p, low_30=low_30, p_comp=p_comp,
        fake_cnt=fake_cnt, fake_rate=fake_rate, fake_hollow=au['风控核实空包或异地虚假首扫'],
        oversell_cnt=oversell_cnt, oversell_rate=oversell_rate,
        h1=h1, h2=h2, h3=h3, red_hits=red_hits, yellow_hits=yellow_hits, comp_status=comp_status,
        tier=tier, diag_type=diag_type,
        l1=l1, l2=l2, l3=l3, l4=l4, l_total=l_total, loss_ratio=loss_ratio,
        main_b=main_b, sec_b=sec_b, urg=urg, prio_score=prio_score,
        audit_note=au['稽核原始事件备注'],
    ))

# ============================================================
# 7. PRM-06 & PRM-08 双12坑位重配与预期增量GMV测算
# ============================================================
# 先汇总 P-D 释放资源
pd_recs = [r for r in RECS if r['tier'] == 'P-D']
released_budget = r2(sum(r['pre_budget'] for r in pd_recs))
released_slots = {}
for r in pd_recs:
    if r['pre_slot'] != '无':
        released_slots[r['pre_slot']] = released_slots.get(r['pre_slot'], 0) + 1
total_avail_budget = r2(released_budget + PLATFORM_ADD_BUDGET)

# 按 PRM-06 逐层匹配策略包（同时核验席位配额上限）
slot_used = {k: 0 for k in PACKAGES}

def assign_pkg(rec, target_pkg):
    """若目标包未达席位上限则分配，否则顺延至合规整改观察与仓配限流兜底"""
    if slot_used[target_pkg] < PACKAGES[target_pkg]['cap']:
        slot_used[target_pkg] += 1
        return target_pkg
    slot_used['合规整改观察与仓配限流兜底'] += 1
    return '合规整改观察与仓配限流兜底'

# 先定 P-D 和 P-S（确保 S 级坑位先满足合格 P-S 再递补 P-A）
for r in RECS:
    if r['tier'] == 'P-D':
        r['pkg'] = assign_pkg(r, '一票熔断取消资格')
    elif r['tier'] == 'P-S':
        if r['oos_loss_rate'] < 0.050:
            r['pkg'] = assign_pkg(r, '主会场S级坑位')
        else:
            r['pkg'] = assign_pkg(r, '预售备货绿色仓容补贴')

# 再按优先级/爆发顺序处理 P-A（先挑选符合递补 S 级坑位的高爆发无黄牌 P-A）
pa_recs = sorted([r for r in RECS if r['tier'] == 'P-A'], key=lambda x: -x['burst'])
for r in pa_recs:
    if slot_used['主会场S级坑位'] < PACKAGES['主会场S级坑位']['cap'] and not r['yellow_hits'] and r['burst'] >= 2.70:
        r['pkg'] = assign_pkg(r, '主会场S级坑位')
    elif r['main_b'] in ('备货断货漏损', '仓配爆仓履约逾期'):
        r['pkg'] = assign_pkg(r, '预售备货绿色仓容补贴')
    elif r['main_b'] == '直播转化拉胯':
        r['pkg'] = assign_pkg(r, '达人专场加推')
    else:
        r['pkg'] = assign_pkg(r, '价盘重构与组合装毛利保护')

# 最后处理 P-B（按优先级得分降序配给可整改包）
pb_recs = sorted([r for r in RECS if r['tier'] == 'P-B'], key=lambda x: -x['prio_score'])
for r in pb_recs:
    if r['yellow_hits'] or r['pickup_48h_rate'] < 0.780:
        r['pkg'] = assign_pkg(r, '合规整改观察与仓配限流兜底')
    elif r['main_b'] in ('备货断货漏损', '仓配爆仓履约逾期'):
        r['pkg'] = assign_pkg(r, '预售备货绿色仓容补贴')
    elif r['main_b'] == '直播转化拉胯':
        r['pkg'] = assign_pkg(r, '达人专场加推')
    else:
        r['pkg'] = assign_pkg(r, '价盘重构与组合装毛利保护')

# 核算每家预算与双12预期净增量GMV (PRM-08)
for r in RECS:
    pinfo = PACKAGES[r['pkg']]
    r['alloc_budget'] = pinfo['cost']
    r['inc_base_gmv'] = r2(r['p_gmv'] * pinfo['alpha'])
    r['inc_fix_gmv'] = r2(r['l_total'] * pinfo['beta'])
    r['inc_net_gmv'] = r2(r['inc_base_gmv'] + r['inc_fix_gmv'])
    r['roi'] = r2(r['inc_net_gmv'] / r['alloc_budget']) if r['alloc_budget'] > 0 else 0.0
    r['action'] = pinfo['action']

total_alloc_budget = r2(sum(r['alloc_budget'] for r in RECS))
assert total_alloc_budget <= total_avail_budget, f'预算超支: {total_alloc_budget} > {total_avail_budget}'
for pk, cnt in slot_used.items():
    assert cnt <= PACKAGES[pk]['cap'], f'{pk} 超配额: {cnt} > {PACKAGES[pk]["cap"]}'

# 优先级排名（按 prio_score 降序，同分按 l_total 降序）
sorted_prio = sorted(RECS, key=lambda x: (-x['prio_score'], -x['l_total']))
for idx, r in enumerate(sorted_prio, 1):
    r['prio_rank'] = idx
    if r['tier'] == 'P-D':
        r['prio_band'] = 'P0-合规熔断处置'
    elif r['prio_score'] >= 50.0:
        r['prio_band'] = 'P1-高危急改'
    elif r['prio_score'] >= 30.0:
        r['prio_band'] = 'P2-重点扩量调优'
    else:
        r['prio_band'] = 'P3-领跑稳态优化'


# ============================================================
# 8. 生成统计汇总与 stats.json
# ============================================================
def group_agg(recs, key_fn):
    groups = {}
    for r in recs:
        k = key_fn(r)
        groups.setdefault(k, []).append(r)
    out = {}
    for k, rs in groups.items():
        bg = r2(sum(x['b_gmv'] for x in rs))
        pg = r2(sum(x['p_gmv'] for x in rs))
        bgp = r2(sum(x['b_gp'] for x in rs))
        pgp = r2(sum(x['p_gp'] for x in rs))
        plive = r2(sum(x['p_live'] for x in rs))
        oos = r2(sum(x['oos_loss_gmv'] for x in rs))
        s48 = sum(x['ship_48'] for x in rs)
        stot = sum(x['ship_tot'] for x in rs)
        ref = r2(sum(x['ref_total'] for x in rs))
        ltot = r2(sum(x['l_total'] for x in rs))
        abud = r2(sum(x['alloc_budget'] for x in rs))
        igmv = r2(sum(x['inc_net_gmv'] for x in rs))
        out[k] = dict(
            n=len(rs), b_gmv=bg, p_gmv=pg,
            burst_w=pg / bg,
            b_margin_w=bgp / bg, p_margin_w=pgp / pg,
            live_share_w=plive / pg,
            oos_loss_gmv=oos, oos_rate_w=oos / (pg + oos),
            pickup_48h_w=s48 / stot,
            ref_7d_rate_w=ref / pg,
            l1=r2(sum(x['l1'] for x in rs)),
            l2=r2(sum(x['l2'] for x in rs)),
            l3=r2(sum(x['l3'] for x in rs)),
            l4=r2(sum(x['l4'] for x in rs)),
            l_total=ltot,
            alloc_budget=abud,
            inc_net_gmv=igmv,
            roi=r2(igmv / abud) if abud > 0 else 0.0,
            mids=[x['mid'] for x in rs],
        )
    return out


tier_agg = group_agg(RECS, lambda r: r['tier'])
diag_agg = group_agg(RECS, lambda r: r['diag_type'])
cat_agg = group_agg(RECS, lambda r: r['cat'])
mainb_agg = group_agg(RECS, lambda r: r['main_b'])
pkg_agg = group_agg(RECS, lambda r: r['pkg'])

all_stats = group_agg(RECS, lambda r: 'ALL')['ALL']
stats = dict(
    scenario=dict(
        brand='棉朵BloomBaby', platform='棉朵BloomBaby严选开放平台',
        anchor_date=ANCHOR_DATE, base_window='2025-10-08~2025-10-21',
        promo_window='2025-11-08~2025-11-21', currency='CNY', n=len(RECS)
    ),
    pool_totals=dict(
        n=all_stats['n'],
        b_gmv=all_stats['b_gmv'], b_daily_gmv=r2(all_stats['b_gmv'] / DAYS_WIN),
        p_gmv=all_stats['p_gmv'], p_daily_gmv=r2(all_stats['p_gmv'] / DAYS_WIN),
        burst_w=round(all_stats['burst_w'], 2),
        b_margin_w_pct=round(all_stats['b_margin_w'] * 100, 1),
        p_margin_w_pct=round(all_stats['p_margin_w'] * 100, 1),
        live_share_w_pct=round(all_stats['live_share_w'] * 100, 1),
        oos_loss_gmv=all_stats['oos_loss_gmv'],
        oos_rate_w_pct=round(all_stats['oos_rate_w'] * 100, 1),
        pickup_48h_w_pct=round(all_stats['pickup_48h_w'] * 100, 1),
        ref_7d_rate_w_pct=round(all_stats['ref_7d_rate_w'] * 100, 1),
        l1_total=all_stats['l1'], l2_total=all_stats['l2'],
        l3_total=all_stats['l3'], l4_total=all_stats['l4'],
        l_total=all_stats['l_total'],
    ),
    tier_counts={k: tier_agg[k]['n'] for k in ['P-S', 'P-A', 'P-B', 'P-D']},
    tier_agg={k: dict(
        n=v['n'], b_gmv=v['b_gmv'], p_gmv=v['p_gmv'],
        burst_w=round(v['burst_w'], 2),
        pickup_48h_w_pct=round(v['pickup_48h_w'] * 100, 1),
        ref_7d_rate_w_pct=round(v['ref_7d_rate_w'] * 100, 1),
        oos_loss_gmv=v['oos_loss_gmv'], l_total=v['l_total'],
        alloc_budget=v['alloc_budget'], inc_net_gmv=v['inc_net_gmv'],
        mids=v['mids'],
    ) for k, v in tier_agg.items()},
    diag_counts={k: v['n'] for k, v in diag_agg.items()},
    diag_mids={k: v['mids'] for k, v in diag_agg.items()},
    main_bottleneck_counts={k: v['n'] for k, v in mainb_agg.items()},
    main_bottleneck_losses={k: v['l_total'] for k, v in mainb_agg.items()},
    compliance=dict(
        meltdown_n=len(pd_recs),
        meltdown_mids=[r['mid'] for r in pd_recs],
        meltdown_details={r['mid']: r['red_hits'] for r in pd_recs},
        yellow_n=sum(1 for r in RECS if r['comp_status'] == '黄牌预警'),
        yellow_mids=[r['mid'] for r in RECS if r['comp_status'] == '黄牌预警'],
        yellow_details={r['mid']: r['yellow_hits'] for r in RECS if r['comp_status'] == '黄牌预警'},
        released_slots=released_slots,
        released_budget=released_budget,
    ),
    reallocation=dict(
        released_budget=released_budget,
        platform_add_budget=PLATFORM_ADD_BUDGET,
        avail_budget=total_avail_budget,
        alloc_budget=total_alloc_budget,
        remaining_budget=r2(total_avail_budget - total_alloc_budget),
        inc_net_gmv_total=all_stats['inc_net_gmv'],
        overall_roi=all_stats['roi'],
        pkg_counts={k: slot_used[k] for k in PACKAGES},
        pkg_summary={k: dict(
            n=pkg_agg[k]['n'] if k in pkg_agg else 0,
            cap=PACKAGES[k]['cap'],
            budget=pkg_agg[k]['alloc_budget'] if k in pkg_agg else 0.0,
            inc_net_gmv=pkg_agg[k]['inc_net_gmv'] if k in pkg_agg else 0.0,
            roi=pkg_agg[k]['roi'] if k in pkg_agg else 0.0,
            mids=pkg_agg[k]['mids'] if k in pkg_agg else [],
        ) for k in PACKAGES},
    ),
    top5_priority=[dict(
        rank=r['prio_rank'], mid=r['mid'], name=r['name'], tier=r['tier'],
        main_b=r['main_b'], l_total=r['l_total'], prio_score=r['prio_score'], pkg=r['pkg']
    ) for r in sorted_prio[:5]],
    cat_summary={k: dict(
        n=v['n'], p_gmv=v['p_gmv'], burst_w=round(v['burst_w'], 2),
        pickup_48h_w_pct=round(v['pickup_48h_w'] * 100, 1),
        oos_loss_gmv=v['oos_loss_gmv'], l_total=v['l_total']
    ) for k, v in cat_agg.items()},
    merchants=[dict(
        mid=r['mid'], name=r['name'], cat=r['cat'], tier=r['tier'], diag_type=r['diag_type'],
        comp_status=r['comp_status'], main_b=r['main_b'], prio_rank=r['prio_rank'], prio_score=r['prio_score'],
        b_gmv=r['b_gmv'], p_gmv=r['p_gmv'], burst=round(r['burst'], 2),
        presale_cvr_pct=round(r['presale_cvr'] * 100, 1), live_share_pct=round(r['live_share'] * 100, 1),
        b_margin_pct=round(r['b_margin'] * 100, 1), p_margin_pct=round(r['p_margin'] * 100, 1),
        margin_diff_pp=round(r['margin_diff_pp'], 1),
        oos_loss_gmv=r['oos_loss_gmv'], oos_loss_rate_pct=round(r['oos_loss_rate'] * 100, 1),
        pickup_48h_pct=round(r['pickup_48h_rate'] * 100, 1), ref_7d_rate_pct=round(r['ref_7d_rate'] * 100, 1),
        l1=r['l1'], l2=r['l2'], l3=r['l3'], l4=r['l4'], l_total=r['l_total'],
        pkg=r['pkg'], alloc_budget=r['alloc_budget'], inc_net_gmv=r['inc_net_gmv'], roi=r['roi']
    ) for r in RECS]
)

with open(os.path.join(TMP, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)


# ============================================================
# 9. 生成多 Sheet 交付物：《双11大促商家分层诊断与双12坑位重配报告.xlsx》
# ============================================================
wb_out = openpyxl.Workbook()

# Sheet 1: 分层诊断总表
make_sheet(
    wb_out, '分层诊断总表',
    f'棉朵BloomBaby双11大促重点商家分层诊断总表（20家 · 基准{ANCHOR_DATE} · CNY）',
    ['说明：所有指标均由附件01~04原始日流水及计数底表按PRM-01~08复算；毛利变化(pp)=(大促毛利率-日常毛利率)×100。'],
    ['商家ID', '商家名称', '一级类目', '合作模式', '日常14天GMV', '日常日均GMV', '大促14天GMV', '大促日均GMV',
     '大促爆发系数', '预售转化率', '直播成交占比', '日常毛利率', '大促毛利率', '毛利变化(pp)',
     '爆款缺货损失GMV', '缺货损失率', '48h揽收准时率', '大促7天退款率', '最终分层', '诊断类型',
     '合规状态', '主瓶颈归因', '总瓶颈损失CNY', '优先级得分', '双12重配策略包', '双12扶持预算CNY', '双12预期净增量GMV'],
    [[r['mid'], r['name'], r['cat'], r['mode'], r['b_gmv'], r['b_daily_gmv'], r['p_gmv'], r['p_daily_gmv'],
      round(r['burst'], 2), r['presale_cvr'], r['live_share'], r['b_margin'], r['p_margin'], round(r['margin_diff_pp'], 1),
      r['oos_loss_gmv'], r['oos_loss_rate'], r['pickup_48h_rate'], r['ref_7d_rate'], r['tier'], r['diag_type'],
      r['comp_status'], r['main_b'], r['l_total'], r['prio_score'], r['pkg'], r['alloc_budget'], r['inc_net_gmv']]
     for r in RECS],
    [10, 22, 14, 12, 15, 14, 15, 14, 13, 12, 13, 12, 12, 13, 17, 12, 14, 14, 10, 24, 11, 18, 16, 12, 26, 16, 19],
    fmts={5: '#,##0.00', 6: '#,##0.00', 7: '#,##0.00', 8: '#,##0.00', 9: '0.00"x"',
          10: '0.0%', 11: '0.0%', 12: '0.0%', 13: '0.0%', 14: '+0.0;-0.0;0.0',
          15: '#,##0.00', 16: '0.0%', 17: '0.0%', 18: '0.0%', 23: '#,##0.00', 24: '0.0',
          26: '#,##0.00', 27: '#,##0.00'}
)

# Sheet 2: 分层与诊断汇总
tier_rows = []
for tk in ['P-S', 'P-A', 'P-B', 'P-D']:
    v = tier_agg[tk]
    tier_rows.append([
        tk, v['n'], f"{v['n']}/20={v['n']/20*100:.1f}%",
        v['b_gmv'], v['p_gmv'], round(v['burst_w'], 2), v['pickup_48h_w'], v['ref_7d_rate_w'],
        v['oos_loss_gmv'], v['l_total'], v['alloc_budget'], v['inc_net_gmv'], '、'.join(v['mids'])
    ])
tier_rows.append([
    '全池合计/加权', all_stats['n'], '20/20=100.0%',
    all_stats['b_gmv'], all_stats['p_gmv'], round(all_stats['burst_w'], 2), all_stats['pickup_48h_w'],
    all_stats['ref_7d_rate_w'], all_stats['oos_loss_gmv'], all_stats['l_total'],
    all_stats['alloc_budget'], all_stats['inc_net_gmv'], '全部20家'
])
ws_s2 = make_sheet(
    wb_out, '分层与诊断汇总',
    '大促四档分层及失速形态加权汇总表（PRM-02 / PRM-03 / PRM-07）',
    ['说明：加权口径严格按分子之和÷分母之和计算；比例均标注分母=20。'],
    ['分层/形态', '商家数', '占比(分母=20)', '日常14天GMV', '大促14天GMV', '加权爆发系数', '加权48h揽收率',
     '加权7天退款率', '缺货损失GMV合计', '总瓶颈损失额合计', '双12投入预算', '双12预期净增量GMV', '包含商家ID'],
    tier_rows,
    [24, 9, 16, 16, 16, 14, 15, 15, 17, 17, 15, 18, 42],
    fmts={4: '#,##0.00', 5: '#,##0.00', 6: '0.00"x"', 7: '0.0%', 8: '0.0%',
          9: '#,##0.00', 10: '#,##0.00', 11: '#,##0.00', 12: '#,##0.00'}
)
# 追加诊断形态分布子表
rr_s2 = ws_s2.max_row + 2
ws_s2.cell(row=rr_s2, column=1, value='按诊断形态透视（PRM-03 区分后端爆仓 vs 直播拉胯）').font = SECT_FONT
diag_hdrs = ['诊断形态', '商家数', '占比(分母=20)', '日常14天GMV', '大促14天GMV', '加权爆发系数',
             '加权48h揽收率', '加权7天退款率', '缺货损失GMV合计', '总瓶颈损失额合计', '包含商家ID']
for j, h in enumerate(diag_hdrs, 1):
    ws_s2.cell(row=rr_s2 + 1, column=j, value=h).border = THIN
style_header(ws_s2, rr_s2 + 1, len(diag_hdrs))
diag_order = ['高爆发高履约（健康领跑）', '高爆发轻度承压（扩容调优）', '前端卖爆但后端爆仓', '预售蓄水不足直播拉胯', '合规红线熔断']
for idx, dk in enumerate(diag_order):
    if dk not in diag_agg:
        continue
    v = diag_agg[dk]
    row_vals = [dk, v['n'], f"{v['n']}/20={v['n']/20*100:.1f}%", v['b_gmv'], v['p_gmv'],
                round(v['burst_w'], 2), v['pickup_48h_w'], v['ref_7d_rate_w'],
                v['oos_loss_gmv'], v['l_total'], '、'.join(v['mids'])]
    for j, val in enumerate(row_vals, 1):
        c = ws_s2.cell(row=rr_s2 + 2 + idx, column=j, value=val)
        c.border = THIN
        if j in (4, 5, 9, 10):
            c.number_format = '#,##0.00'
        elif j == 6:
            c.number_format = '0.00"x"'
        elif j in (7, 8):
            c.number_format = '0.0%'
wrap_all(ws_s2, min_row=2)

# Sheet 3: 瓶颈归因与优先级排序
ws_s3 = make_sheet(
    wb_out, '瓶颈归因与优先级排序',
    '四大瓶颈损失量化拆解与全池优先级降序榜（PRM-04）',
    ['说明：优先级得分 = 40×MIN(1,总损失/120万) + 40×MIN(1,损失占比/35%) + 紧迫加分(P-D=20/P-B=15/P-A=10/P-S=0)。'],
    ['优先级排名', '优先级档位', '商家ID', '商家名称', '最终分层', '主瓶颈归因', '次瓶颈归因',
     'L1_备货断货漏损', 'L2_仓配爆仓逾期', 'L3_满减价盘稀释', 'L4_直播转化拉胯',
     '总瓶颈损失额CNY', '瓶颈损失占比', '紧迫加分', '优先级得分'],
    [[r['prio_rank'], r['prio_band'], r['mid'], r['name'], r['tier'], r['main_b'], r['sec_b'],
      r['l1'], r['l2'], r['l3'], r['l4'], r['l_total'], r['loss_ratio'], r['urg'], r['prio_score']]
     for r in sorted_prio],
    [11, 16, 10, 22, 10, 18, 18, 17, 17, 17, 17, 18, 14, 10, 12],
    fmts={8: '#,##0.00', 9: '#,##0.00', 10: '#,##0.00', 11: '#,##0.00', 12: '#,##0.00', 13: '0.0%', 14: '0.0', 15: '0.0'}
)
rr_s3 = ws_s3.max_row + 2
ws_s3.cell(row=rr_s3, column=1, value='四大典型瓶颈全池分布与损失汇总').font = SECT_FONT
b_hdrs = ['主瓶颈类型', '命中为主瓶颈商家数', '占比(分母=20)', '该项分项损失全池总计CNY', '命中商家总瓶颈损失合计CNY', '占全池总损失比', '命中商家ID']
for j, h in enumerate(b_hdrs, 1):
    ws_s3.cell(row=rr_s3 + 1, column=j, value=h).border = THIN
style_header(ws_s3, rr_s3 + 1, len(b_hdrs))
b_col_map = {'备货断货漏损': 'l1', '仓配爆仓履约逾期': 'l2', '满减价盘稀释': 'l3', '直播转化拉胯': 'l4'}
for idx, bk in enumerate(['备货断货漏损', '仓配爆仓履约逾期', '满减价盘稀释', '直播转化拉胯']):
    v = mainb_agg.get(bk, dict(n=0, l_total=0.0, mids=[]))
    item_sum = r2(sum(r[b_col_map[bk]] for r in RECS))
    rvals = [bk, v['n'], f"{v['n']}/20={v['n']/20*100:.1f}%", item_sum, v['l_total'],
             f"{v['l_total']/all_stats['l_total']*100:.1f}%", '、'.join(v['mids'])]
    for j, val in enumerate(rvals, 1):
        c = ws_s3.cell(row=rr_s3 + 2 + idx, column=j, value=val)
        c.border = THIN
        if j in (4, 5):
            c.number_format = '#,##0.00'
wrap_all(ws_s3, min_row=2)

# Sheet 4: 合规熔断与黄牌预警清单
comp_sorted = sorted(RECS, key=lambda x: ({'一票熔断': 0, '黄牌预警': 1, '合规正常': 2}[x['comp_status']], x['mid']))
make_sheet(
    wb_out, '合规熔断与黄牌预警清单',
    '双11大促三大合规红线熔断与黄牌预警核查清单（PRM-05）',
    ['说明：命中H1/H2/H3任一红线即一票熔断降入P-D并收回原预锁双12坑位及预算；黄牌预警商家保留经营层但须限流自查。'],
    ['商家ID', '商家名称', '最终分层', '合规结论', '触发红线/黄牌明细', '前15天调价涨幅', '券后到手/30天最低',
     '价欺实锤投诉', '48h单号空转率', '空包异地首扫核实', '超卖强退数', '超卖强退率',
     '原预锁双12坑位', '释放预锁预算CNY', '稽核原始事件备注'],
    [[r['mid'], r['name'], r['tier'], r['comp_status'],
      '+'.join(r['red_hits']) if r['red_hits'] else ('+'.join(r['yellow_hits']) if r['yellow_hits'] else '无'),
      r['hike'], f"¥{r['deal_p']:.1f} / ¥{r['low_30']:.1f}", r['p_comp'], r['fake_rate'], r['fake_hollow'],
      r['oversell_cnt'], r['oversell_rate'], r['pre_slot'],
      r['pre_budget'] if r['tier'] == 'P-D' else 0.0, r['audit_note']]
     for r in comp_sorted],
    [10, 22, 10, 11, 24, 15, 18, 13, 14, 17, 12, 12, 16, 16, 48],
    fmts={6: '0.0%', 8: '#,##0', 9: '0.00%', 11: '#,##0', 12: '0.00%', 14: '#,##0.00'}
)

# Sheet 5: 双12坑位重配与预算测算
ws_s5 = make_sheet(
    wb_out, '双12坑位重配与预算测算',
    '双12资源池约束校验、重配策略包分配与预期净增量GMV测算（PRM-06 / PRM-08）',
    [f'资源约束校验：P-D释放预算 ¥{released_budget:,.2f} + 平台新增专项预算 ¥{PLATFORM_ADD_BUDGET:,.2f} = 可用总预算 ¥{total_avail_budget:,.2f}；实际分配 ¥{total_alloc_budget:,.2f}（结余 ¥{total_avail_budget-total_alloc_budget:,.2f}，校验通过）。'],
    ['商家ID', '商家名称', '最终分层', '合规状态', '主瓶颈归因', '原预锁坑位', '原预锁预算CNY',
     '双12重配策略包', '双12重配预算CNY', '基础拉升增量GMV', '瓶颈修复增量GMV', '双12预期净增量GMV', '单商ROI', '核心执行动作'],
    [[r['mid'], r['name'], r['tier'], r['comp_status'], r['main_b'], r['pre_slot'], r['pre_budget'],
      r['pkg'], r['alloc_budget'], r['inc_base_gmv'], r['inc_fix_gmv'], r['inc_net_gmv'], r['roi'], r['action']]
     for r in RECS],
    [10, 22, 10, 11, 18, 16, 15, 26, 16, 16, 16, 18, 10, 48],
    fmts={7: '#,##0.00', 9: '#,##0.00', 10: '#,##0.00', 11: '#,##0.00', 12: '#,##0.00', 13: '0.00'}
)
rr_s5 = ws_s5.max_row + 2
ws_s5.cell(row=rr_s5, column=1, value='策略包席位配额占用与投资回报汇总').font = SECT_FONT
p_hdrs = ['双12重配策略包', '单商成本CNY', '席位上限', '实际分配席位', '预算投入合计CNY', '预期净增量GMV合计CNY', '包级ROI', '分配商家ID']
for j, h in enumerate(p_hdrs, 1):
    ws_s5.cell(row=rr_s5 + 1, column=j, value=h).border = THIN
style_header(ws_s5, rr_s5 + 1, len(p_hdrs))
for idx, (pk, pinfo) in enumerate(PACKAGES.items()):
    pv = pkg_agg.get(pk, dict(n=0, alloc_budget=0.0, inc_net_gmv=0.0, roi=0.0, mids=[]))
    rvals = [pk, pinfo['cost'], pinfo['cap'], pv['n'], pv['alloc_budget'], pv['inc_net_gmv'], pv['roi'], '、'.join(pv['mids'])]
    for j, val in enumerate(rvals, 1):
        c = ws_s5.cell(row=rr_s5 + 2 + idx, column=j, value=val)
        c.border = THIN
        if j in (2, 5, 6):
            c.number_format = '#,##0.00'
        elif j == 7:
            c.number_format = '0.00'
wrap_all(ws_s5, min_row=2)

# Sheet 6: 核心汇总指标与类目透视
sum_rows = [
    ['评估基准时间', ANCHOR_DATE, '日常期 2025-10-08~10-21 vs 双11爆发期 2025-11-08~11-21（各14天）'],
    ['参战重点商家数', all_stats['n'], '家（棉朵BloomBaby严选开放平台核心大促重点商家池）'],
    ['日常14天总支付GMV', f"¥{all_stats['b_gmv']:,.2f}", f"日常日均 ¥{all_stats['b_gmv']/14:,.2f}"],
    ['双11爆发14天总支付GMV', f"¥{all_stats['p_gmv']:,.2f}", f"大促日均 ¥{all_stats['p_gmv']/14:,.2f}"],
    ['全池加权大促爆发系数', f"{all_stats['burst_w']:.2f}x", '加权口径 = 全池大促总GMV ÷ 全池日常总GMV'],
    ['全池加权毛利率变化', f"{all_stats['b_margin_w']*100:.1f}% → {all_stats['p_margin_w']*100:.1f}%", f"变化 {(all_stats['p_margin_w']-all_stats['b_margin_w'])*100:+.1f}pp"],
    ['全池加权48h揽收准时率', f"{all_stats['pickup_48h_w']*100:.1f}%", '加权口径 = Σ48h揽收单 ÷ Σ应发总单'],
    ['全池加权大促7天退款率', f"{all_stats['ref_7d_rate_w']*100:.1f}%", '截至2025-11-24累计退货与仅退款金额÷大促总GMV'],
    ['全池爆款缺货损失GMV', f"¥{all_stats['oos_loss_gmv']:,.2f}", f"加权缺货损失率 {all_stats['oos_rate_w']*100:.1f}%"],
    ['全池四大瓶颈总损失额', f"¥{all_stats['l_total']:,.2f}", f"L1断货 ¥{all_stats['l1']:,.2f} / L2爆仓 ¥{all_stats['l2']:,.2f} / L3价盘 ¥{all_stats['l3']:,.2f} / L4直播 ¥{all_stats['l4']:,.2f}"],
    ['四档分层分布', f"P-S {tier_agg['P-S']['n']} / P-A {tier_agg['P-A']['n']} / P-B {tier_agg['P-B']['n']} / P-D {tier_agg['P-D']['n']}", '合计20家（严格遵循先合规熔断再经营分层）'],
    ['合规熔断与黄牌预警', f"一票熔断 {len(pd_recs)} 家(P-D) / 黄牌预警 {stats['compliance']['yellow_n']} 家", f"释放坑位4席+释放原锁预算 ¥{released_budget:,.2f}"],
    ['双12重配预算池与使用', f"可用 ¥{total_avail_budget:,.2f} / 实配 ¥{total_alloc_budget:,.2f}", f"释放 ¥{released_budget:,.2f} + 新增 ¥{PLATFORM_ADD_BUDGET:,.2f}，结余 ¥{total_avail_budget-total_alloc_budget:,.2f}"],
    ['双12预期净增量GMV与ROI', f"¥{all_stats['inc_net_gmv']:,.2f}", f"全池综合补贴 ROI = {all_stats['roi']:.2f}x"],
]
ws_s6 = make_sheet(
    wb_out, '核心汇总指标与类目透视',
    '双11大促复盘与双12坑位重配核心KPI总览（CNY）',
    ['说明：所有核心指标均按PRM-01~08严格复算并可在本报告Sheet1~5逐笔追溯。'],
    ['核心指标名称', '汇总数值', '口径/明细说明'],
    sum_rows,
    [28, 36, 68]
)
rr_s6 = ws_s6.max_row + 2
ws_s6.cell(row=rr_s6, column=1, value='按母婴一级类目经营与履约加权透视').font = SECT_FONT
c_hdrs = ['一级类目', '商家数', '大促总GMV_CNY', '加权爆发系数', '加权48h揽收率', '加权7天退款率', '缺货损失GMV_CNY', '总瓶颈损失CNY', '双12预期净增量GMV']
for j, h in enumerate(c_hdrs, 1):
    ws_s6.cell(row=rr_s6 + 1, column=j, value=h).border = THIN
style_header(ws_s6, rr_s6 + 1, len(c_hdrs))
for idx, (ck, cv) in enumerate(sorted(cat_agg.items(), key=lambda kv: -kv[1]['p_gmv'])):
    rvals = [ck, cv['n'], cv['p_gmv'], round(cv['burst_w'], 2), cv['pickup_48h_w'], cv['ref_7d_rate_w'],
             cv['oos_loss_gmv'], cv['l_total'], cv['inc_net_gmv']]
    for j, val in enumerate(rvals, 1):
        c = ws_s6.cell(row=rr_s6 + 2 + idx, column=j, value=val)
        c.border = THIN
        if j in (3, 7, 8, 9):
            c.number_format = '#,##0.00'
        elif j == 4:
            c.number_format = '0.00"x"'
        elif j in (5, 6):
            c.number_format = '0.0%'
wrap_all(ws_s6, min_row=2)

dlv_name = '双11大促商家分层诊断与双12坑位重配报告.xlsx'
wb_out.save(os.path.join(DEL, dlv_name))
print('Deliverable written:', os.listdir(DEL))
print('Tier counts:', stats['tier_counts'])
print('Diag counts:', stats['diag_counts'])
print('Main bottlenecks:', stats['main_bottleneck_counts'])
print('Compliance:', stats['compliance'])
print('Reallocation:', json.dumps(stats['reallocation'], ensure_ascii=False))
print('Pool totals:', json.dumps(stats['pool_totals'], ensure_ascii=False))
