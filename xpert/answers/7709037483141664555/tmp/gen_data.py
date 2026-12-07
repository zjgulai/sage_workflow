#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037483141664555 制定采购谈判策略（P2 meta_hit=false, spec-pending）
场景：棉朵BloomBaby 2026年度国内核心包材与天然原料（食品级铂金硅胶 / 新疆有机长绒棉纱 / 高端礼盒环保纸塑包材）
年度阶梯降本与锁价谈判策略（CNY 13%增值税含税到仓口径）。
与同s3姊妹题 T7（7709037494034403108 跨境独家/半独家智能硬件ODM涨价博弈与二次开发权）实质区隔：
本题聚焦纯国内CNY多源配额竞争、大宗棉价对称联动公式、BATNA/ZOPA区间测算、Give-Get让步交换矩阵及FSC/GB/GOTS合规红线拦截。

产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式的6-Sheet台账xlsx + tmp/stats.json。
"""
import json
import os
import sys

import openpyxl
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037483141664555'
BASE_DATE = '2025-11-15'
SCOPE_NOTE = '2026国内包材与天然原料年度采购（CNY含13%增值税到杭州总仓口径，不含跨境USD/FOB/硬件ODM二次开发）'

# ============================================================
# 核心规则参数（固化于附件05，严禁隐藏参数）
# ============================================================
R_FIN = 0.048       # 资金年化成本率 4.8%（360天制）
R_HOLD = 0.080      # 库存持有年化费率 8.0%（含资金4.8%+仓储损耗3.2%）
BASE_PAY_DAYS = 45  # 基准账期：货到验收月结45天
MIN_MARGIN = 0.04   # 供应商保底合理净利率 4.0%（用于测算卖方底线价）
CAP_MAIN_SHARE = 0.70   # 单一供应商年度配额上限 70%（NEG-01）
CAP_NEW_SHARE = 0.30    # 已持证新准入备选首年配额上限 30%（NEG-01）
CAP_PENDING_TRIAL = 0.15  # 未闭环认证备选仅可条件试产上限 15%（NEG-06，0基线配额）

# 棉价联动参数（MAT-COT，NEG-05）
COT_P0 = 15200.0    # CC Index 3128B 2025-10 基准锚价（元/吨）
COT_DEADBAND = 0.04 # 免调缓冲带 ±4.0%
COT_WEIGHT = 0.65   # 原料占比传导系数 0.65
COT_CAP = 0.06      # 单季调价封顶 ±6.0%

# 硅胶与包材锁价监测参数（NEG-05）
DMC_P0 = 13800.0    # 华东有机硅DMC 2025-10 基准锚价（元/吨）
DMC_DEADBAND = 0.08
DMC_WEIGHT = 0.50
DMC_CAP = 0.05
PAPER_P0 = 4150.0   # 灰板纸 2025-10 基准锚价（元/吨）
PAPER_DEADBAND = 0.10

# ============================================================
# 1. 物料品类与2025/2026采购基准（附件01原始输入）
# ============================================================
MATERIALS = [
    dict(
        mat_id='MAT-SIL',
        name='食品级铂金硅胶模压组件',
        spec='液态铂金硫化硅胶（含防胀气奶嘴/吸管杯吸嘴模压件）',
        unit='套',
        qty=1800000,
        qty_display='180万套',
        base25_price=4.20,
        tgt_cut_pct=0.055,
        compliance='GB 4806.11-2023 + 铂金硫化迁移检测',
        lock_mode='半年锁价（H1/H2），DMC连续2月偏离13800元/吨超±8%方启动H2重议（传导0.50，封顶±5%）',
        skus=[
            ('BF-150', '防胀气奶瓶150ml（硅胶奶嘴+导气阀）', 680000, 1.0, 0.02, '天猫/京东/SH-S01'),
            ('BF-250', '防胀气奶瓶250ml（硅胶奶嘴+密封圈）', 620000, 1.0, 0.02, '天猫/京东/私域'),
            ('SC-250', '吸管杯250ml（食品级硅胶吸嘴+重力球套）', 500000, 1.0, 0.02, '天猫/京东/CD-S01'),
        ],
        pain_2025='2025年由SUP-S01独揽80%份额，对方2025-11借“催化铂金涨价”提出2026涨价至4.32元/套，忽视DMC现货同比下跌5.8%事实；单一依赖高，缺乏VMI缓冲。',
    ),
    dict(
        mat_id='MAT-COT',
        name='新疆有机长绒棉纱(40S/60S)',
        spec='GOTS认证新疆阿克苏长绒棉精梳有机坯纱（40S/60S折标吨）',
        unit='吨',
        qty=160,
        qty_display='160吨',
        base25_price=42500.00,
        tgt_cut_pct=0.040,
        compliance='GB 31701-2015 A类 + GOTS有机棉TC交易证书溯源',
        lock_mode='季度对称棉价联动（CC Index 3128B基准15200元/吨，±4%死区，超区传导0.65，单季封顶±6%）',
        skus=[
            ('SW-01', '防惊跳睡袋（40S双面有机棉坯纱）', 52.0, 0.00052, 0.04, '天猫/京东/私域'),
            ('BS-4P', '婴儿床品4件套（60S高支有机长绒棉纱）', 56.0, 0.00112, 0.03, '天猫/SH-S01/CD-S01'),
            ('MP-60', '隔尿床笠60×80（表层有机棉纱）', 28.0, 0.00035, 0.03, '京东/私域'),
            ('CM-Winter', '加厚连体睡衣NB（40S有机棉夹层纱）', 24.0, 0.00040, 0.04, '天猫/SH-S01'),
        ],
        pain_2025='2025年SUP-C01占75%且在Q3棉价波动时提出“涨价全额顺传、跌价不调”单边条款争议；新疆-杭州运输周期长且缺少在途垫库机制。',
    ),
    dict(
        mat_id='MAT-PKG',
        name='高端礼盒环保纸塑包材',
        spec='FSC认证1200g灰板精裱彩盒+植物纤维湿压环保内托套组',
        unit='套',
        qty=950000,
        qty_display='95万套',
        base25_price=11.80,
        tgt_cut_pct=0.060,
        compliance='GB/T 41218 + FSC-CoC森林监管链 + 植物纤维可降解检测',
        lock_mode='年度固定含税锁价（灰板纸±10%波动内供方全额吸收），叠加年度阶梯返利降本',
        skus=[
            ('BS-300+CM-50', '洗护护臀新生儿精装礼盒套组', 380000, 1.0, 0.015, '天猫/SH-S01/CD-S01'),
            ('NB-DB01+FW-80', '新生儿待产礼盒礼装外盒与内托', 320000, 1.0, 0.015, '京东/私域'),
            ('BF-150-GIFT', '防胀气奶瓶礼盒装（纸塑环保内托）', 250000, 1.0, 0.015, '天猫/京东/SH-S01'),
        ],
        pain_2025='2025年双11前SUP-P01与SUP-P02交期偏紧曾发急单加价；2026备选SUP-P03报出9.85元超低价但FSC链证尚在审核且低于合理成本，存在质量减配隐患。',
    ),
]
MAT_MAP = {m['mat_id']: m for m in MATERIALS}

# ============================================================
# 2. 9家国内候选供应商主数据与报价（附件02原始输入）
# ============================================================
SUPPLIERS = [
    # ---------- MAT-SIL (1,800,000 套) ----------
    dict(
        sup_id='SUP-S01', name='昆山硅研精密科技有限公司', mat_id='MAT-SIL',
        status='在供主供', share_2025=0.80, cap=2000000, city='江苏昆山',
        cert_status='已持全证', cert_detail='GB 4806.11-2023有效至2027-08；铂金硫化无迁移报告齐全',
        otif=0.975, ppm=180, esg_score=92,
        r1_price=4.32, r1_pay_days=30, r1_pre_pct=0.00,
        r1_clause='要求年度涨价+2.9%，要求月结30天，不承担VMI库与改模费',
        cost_raw=1.95, cost_proc=1.05, cost_log=0.38, cost_tax=0.30,  # sum = 3.68
        rebate_tiers=[(0, 0.000), (800000, 0.015), (1200000, 0.025)],
        # 2026推荐策略成交条件
        alloc_share=0.60, alloc_qty=1080000,
        tgt_quote=4.00, tgt_pay_days=30, tgt_pre_pct=0.00, vmi_days=10, free_tooling=32000.0,
        batna_role='主谈对象（Round1高于BATNA需压价）',
    ),
    dict(
        sup_id='SUP-S02', name='宁波科润高分子材料有限公司', mat_id='MAT-SIL',
        status='在供辅供', share_2025=0.20, cap=1600000, city='浙江宁波',
        cert_status='已持全证', cert_detail='GB 4806.11-2023有效至2027-05；通过2025二方审核',
        otif=0.950, ppm=260, esg_score=87,
        r1_price=4.06, r1_pay_days=45, r1_pre_pct=0.00,
        r1_clause='接受半年锁价框架，月结45天，产能可扩展至160万套',
        cost_raw=1.90, cost_proc=1.02, cost_log=0.39, cost_tax=0.29,  # sum = 3.60
        rebate_tiers=[(0, 0.000), (500000, 0.015), (900000, 0.025)],
        alloc_share=0.25, alloc_qty=450000,
        tgt_quote=3.96, tgt_pay_days=45, tgt_pre_pct=0.00, vmi_days=0, free_tooling=0.0,
        batna_role='BATNA核心承接方（70%=126万套）',
    ),
    dict(
        sup_id='SUP-S03', name='深圳安贝硅胶制品有限公司', mat_id='MAT-SIL',
        status='准入备选', share_2025=0.00, cap=1000000, city='广东深圳',
        cert_status='已持全证', cert_detail='GB 4806.11-2023及ISO13485医疗级洁净车间认证齐备',
        otif=0.940, ppm=290, esg_score=85,
        r1_price=3.92, r1_pay_days=60, r1_pre_pct=0.00,
        r1_clause='愿以月结60天换取首年导入配额，首年按NEG-01限额≤30%',
        cost_raw=1.86, cost_proc=0.99, cost_log=0.42, cost_tax=0.28,  # sum = 3.55
        rebate_tiers=[(0, 0.000), (250000, 0.010), (450000, 0.020)],
        alloc_share=0.15, alloc_qty=270000,
        tgt_quote=3.86, tgt_pay_days=60, tgt_pre_pct=0.00, vmi_days=0, free_tooling=0.0,
        batna_role='BATNA辅助承接方（30%=54万套）',
    ),

    # ---------- MAT-COT (160 吨) ----------
    dict(
        sup_id='SUP-C01', name='阿克苏天棉有机纺织有限公司', mat_id='MAT-COT',
        status='在供主供', share_2025=0.75, cap=180, city='新疆阿克苏',
        cert_status='已持全证', cert_detail='GB 31701 A类 + GOTS v7.0有机认证有效至2027-03',
        otif=0.960, ppm=210, esg_score=90,
        r1_price=42200.0, r1_pay_days=45, r1_pre_pct=0.00,
        r1_clause='附带单边条款：棉价涨超3%全额顺价上调，棉价下跌不调价（违背NEG-05）',
        cost_raw=24570.0, cost_proc=8200.0, cost_log=2130.0, cost_tax=2900.0,  # sum = 37800
        rebate_tiers=[(0, 0.000), (60, 0.015), (100, 0.025)],
        alloc_share=0.60, alloc_qty=96,
        tgt_quote=40800.0, tgt_pay_days=45, tgt_pre_pct=0.15, vmi_days=12, free_tooling=0.0,
        batna_role='主谈对象（需破除单边条款并压价入ZOPA）',
    ),
    dict(
        sup_id='SUP-C02', name='常州绿织生态纱业有限公司', mat_id='MAT-COT',
        status='在供辅供', share_2025=0.25, cap=130, city='江苏常州',
        cert_status='已持全证', cert_detail='GB 31701 A类 + GOTS + OEKO-TEX Standard 100 Class I',
        otif=0.945, ppm=240, esg_score=88,
        r1_price=41100.0, r1_pay_days=60, r1_pre_pct=0.00,
        r1_clause='原则同意对称棉价联动公式初稿，支持月结60天',
        cost_raw=24380.0, cost_proc=8150.0, cost_log=2100.0, cost_tax=2870.0,  # sum = 37500
        rebate_tiers=[(0, 0.000), (40, 0.015), (70, 0.025)],
        alloc_share=0.25, alloc_qty=40,
        tgt_quote=40500.0, tgt_pay_days=60, tgt_pre_pct=0.00, vmi_days=0, free_tooling=0.0,
        batna_role='BATNA核心承接方（70%=112吨）',
    ),
    dict(
        sup_id='SUP-C03', name='石河子丝路优棉新材料有限公司', mat_id='MAT-COT',
        status='准入备选', share_2025=0.00, cap=80, city='新疆石河子',
        cert_status='已持全证', cert_detail='GB 31701 A类 + GOTS有机TC溯源直开资质完备',
        otif=0.935, ppm=310, esg_score=83,
        r1_price=39900.0, r1_pay_days=30, r1_pre_pct=0.00,
        r1_clause='新入围新疆本地纺厂，愿配合对称调价公式，要求月结30天',
        cost_raw=24120.0, cost_proc=8020.0, cost_log=2120.0, cost_tax=2840.0,  # sum = 37100
        rebate_tiers=[(0, 0.000), (20, 0.010), (45, 0.020)],
        alloc_share=0.15, alloc_qty=24,
        tgt_quote=39600.0, tgt_pay_days=30, tgt_pre_pct=0.00, vmi_days=0, free_tooling=21000.0,
        batna_role='BATNA辅助承接方（30%=48吨）',
    ),

    # ---------- MAT-PKG (950,000 套) ----------
    dict(
        sup_id='SUP-P01', name='杭州悦印绿色包装股份有限公司', mat_id='MAT-PKG',
        status='在供主供', share_2025=0.70, cap=1100000, city='浙江杭州',
        cert_status='已持全证', cert_detail='FSC-CoC监管链 + GB/T 41218可降解内托检测报告齐备',
        otif=0.982, ppm=150, esg_score=94,
        r1_price=11.65, r1_pay_days=45, r1_pre_pct=0.00,
        r1_clause='杭州本地仓直供，接受年度固定价但要求≥60万套才享最高阶梯返利',
        cost_raw=5.85, cost_proc=2.85, cost_log=0.65, cost_tax=0.90,  # sum = 10.25
        rebate_tiers=[(0, 0.000), (350000, 0.015), (600000, 0.030)],
        alloc_share=0.65, alloc_qty=617500,
        tgt_quote=11.10, tgt_pay_days=45, tgt_pre_pct=0.10, vmi_days=10, free_tooling=42000.0,
        batna_role='主谈对象（通过65%锁量换3%最高阶梯与VMI）',
    ),
    dict(
        sup_id='SUP-P02', name='绍兴青禾环保纸塑科技有限公司', mat_id='MAT-PKG',
        status='在供辅供', share_2025=0.30, cap=1000000, city='浙江绍兴',
        cert_status='已持全证', cert_detail='FSC-CoC + GB/T 41218 + 纸塑高克重抗压认证完备',
        otif=0.960, ppm=220, esg_score=89,
        r1_price=11.20, r1_pay_days=60, r1_pre_pct=0.00,
        r1_clause='接受年度锁价与月结60天，湿压纸托模具已部分兼容',
        cost_raw=5.72, cost_proc=2.78, cost_log=0.67, cost_tax=0.88,  # sum = 10.05
        rebate_tiers=[(0, 0.000), (250000, 0.015), (450000, 0.025)],
        alloc_share=0.35, alloc_qty=332500,
        tgt_quote=10.95, tgt_pay_days=60, tgt_pre_pct=0.00, vmi_days=0, free_tooling=0.0,
        batna_role='BATNA核心承接方（70%=66.5万套）',
    ),
    dict(
        sup_id='SUP-P03', name='东莞森塑新包装制品有限公司', mat_id='MAT-PKG',
        status='待认证备选', share_2025=0.00, cap=500000, city='广东东莞',
        cert_status='认证审核中(未闭环)', cert_detail='FSC-CoC复审中预计2026-03取证；尚未取得植物纤维可降解复检报告',
        otif=0.000, ppm=0, esg_score=71,
        r1_price=9.85, r1_pay_days=30, r1_pre_pct=0.00,
        r1_clause='报9.85元超低价抢单但低于Should-Cost 10.10元，且FSC链证尚未闭环（触及NEG-06双红线）',
        cost_raw=5.68, cost_proc=2.82, cost_log=0.72, cost_tax=0.88,  # sum = 10.10
        rebate_tiers=[(0, 0.000), (150000, 0.010), (300000, 0.020)],
        alloc_share=0.00, alloc_qty=0,
        tgt_quote=10.50, tgt_pay_days=30, tgt_pre_pct=0.00, vmi_days=0, free_tooling=0.0,
        batna_role='NEG-06拦截对象：严禁纳入正式配额或BATNA锚价',
    ),
]
SUP_MAP = {s['sup_id']: s for s in SUPPLIERS}

# ============================================================
# 3. 切换成本与BATNA参数（附件04原始输入）
# ============================================================
BATNA_CONF = {
    'MAT-SIL': dict(
        plan_desc='停用SUP-S01，将180万套切换至SUP-S02(70%=126万套)+SUP-S03(30%=54万套)',
        legs=[
            ('SUP-S02', 0.70, 1260000, 4.06, 0.025, 45),
            ('SUP-S03', 0.30, 540000,  3.92, 0.020, 60),
        ],
        switch_items=[
            ('双模穴不锈钢/铂金模具复刻与移模费', 120000.0),
            ('GB 4806.11与全迁移第三方实验室复检费', 68000.0),
            ('BF-150/250/SC-250产线试模调试损耗', 52000.0),
            ('切换期45天双周安全缓冲库存持有增量', 48000.0),
        ],
        ramp_days=45,
        anchor_sup='SUP-S01',
    ),
    'MAT-COT': dict(
        plan_desc='停用SUP-C01，将160吨切换至SUP-C02(70%=112吨)+SUP-C03(30%=48吨)',
        legs=[
            ('SUP-C02', 0.70, 112, 41100.0, 0.025, 60),
            ('SUP-C03', 0.30, 48,  39900.0, 0.020, 30),
        ],
        switch_items=[
            ('SW-01/BS-4P织造版型打样与缩水率标定费', 45000.0),
            ('GB 31701 A类+GOTS TC批次溯源核验费', 35000.0),
            ('新疆-杭州14天长途切线缓冲库存成本', 80000.0),
        ],
        ramp_days=35,
        anchor_sup='SUP-C01',
    ),
    'MAT-PKG': dict(
        plan_desc='停用SUP-P01，将95万套切换至SUP-P02(70%=66.5万套)+华东已持证合规储备产线(30%=28.5万套@11.15元)；剔除未取证SUP-P03',
        legs=[
            ('SUP-P02', 0.70, 665000, 11.20, 0.025, 60),
            ('SUP-P-RES(华东合规储备厂)', 0.30, 285000, 11.15, 0.000, 45),
        ],
        switch_items=[
            ('3款礼盒精裱刀模版型与烫金工艺改模费', 135000.0),
            ('植物纤维湿压环保内托热压铝模重制费', 75000.0),
            ('FSC-CoC链路核验+运输跌落测试费', 28000.0),
            ('双仓切换期安全垫库仓储增量', 28000.0),
        ],
        ramp_days=40,
        anchor_sup='SUP-P01',
    ),
}

# ============================================================
# 4. 2024-01~2025-10 大宗原料月度指数（附件03原始输入）
# ============================================================
INDEX_MONTHS = [
    ('2024-01', 16420, 15980, 14850, 4320),
    ('2024-02', 16580, 16120, 14920, 4300),
    ('2024-03', 16890, 16350, 15200, 4280),
    ('2024-04', 16750, 16180, 14900, 4260),
    ('2024-05', 16320, 15740, 14550, 4230),
    ('2024-06', 15980, 15460, 14380, 4200),
    ('2024-07', 15640, 15120, 14200, 4180),
    ('2024-08', 15380, 14890, 14120, 4190),
    ('2024-09', 15520, 15040, 14500, 4240),
    ('2024-10', 15680, 15210, 14650, 4270),
    ('2024-11', 15590, 15140, 14480, 4250),
    ('2024-12', 15430, 14980, 14320, 4220),
    ('2025-01', 15310, 14860, 14180, 4200),
    ('2025-02', 15240, 14790, 14100, 4180),
    ('2025-03', 15180, 14720, 14020, 4170),
    ('2025-04', 15060, 14610, 13960, 4150),
    ('2025-05', 14990, 14550, 13880, 4140),
    ('2025-06', 15080, 14640, 13920, 4130),
    ('2025-07', 15290, 14850, 14050, 4160),
    ('2025-08', 15460, 15010, 14150, 4190),
    ('2025-09', 15340, 14910, 13940, 4170),
    ('2025-10', 15200, 14780, 13800, 4150),
]

COT_SCENARIOS = [
    ('S1-极端下行(-15%)', 12920.0),
    ('S2-温和下行(-10%)', 13680.0),
    ('S3-死区波动(+2%)',  15504.0),
    ('S4-温和上行(+6%)',  16112.0),
    ('S5-极端冲击(+15%)', 17480.0),
]

# ============================================================
# 核心复算引擎
# ============================================================
def should_cost_of(s):
    return round(s['cost_raw'] + s['cost_proc'] + s['cost_log'] + s['cost_tax'], 2)


def reservation_of(s):
    return round(should_cost_of(s) * (1.0 + MIN_MARGIN), 2)


def eff_pay_days(pay_days, pre_pct=0.0):
    return (1.0 - pre_pct) * pay_days - pre_pct * 30.0


def fin_factor(pay_days, pre_pct=0.0):
    d_eff = eff_pay_days(pay_days, pre_pct)
    return (BASE_PAY_DAYS - d_eff) / 360.0 * R_FIN


def get_rebate_rate(tiers, qty):
    rate = 0.0
    for min_q, r in tiers:
        if qty >= min_q:
            rate = r
    return rate


def compute_batna():
    out = {}
    for mat_id, cfg in BATNA_CONF.items():
        m = MAT_MAP[mat_id]
        raw_weighted = 0.0
        leg_rows = []
        for sup_label, share, q, quote, reb, pd in cfg['legs']:
            p_reb = quote * (1.0 - reb)
            ff = fin_factor(pd, 0.0)
            p_eff = p_reb * (1.0 + ff)
            raw_weighted += share * p_eff
            leg_rows.append(dict(sup=sup_label, share=share, qty=q, quote=quote,
                                 reb=reb, p_reb=p_reb, pay_days=pd, ff=ff, p_eff=p_eff))
        switch_total = sum(x[1] for x in cfg['switch_items'])
        switch_per_unit = round(switch_total / m['qty'], 4)
        raw_weighted_r = round(raw_weighted, 4)
        batna_eff = round(raw_weighted_r + switch_per_unit, 4)
        anchor = SUP_MAP[cfg['anchor_sup']]
        seller_res = reservation_of(anchor)
        zopa_width = round(batna_eff - seller_res, 4)
        out[mat_id] = dict(
            plan_desc=cfg['plan_desc'],
            legs=leg_rows,
            raw_weighted=raw_weighted_r,
            switch_total=switch_total,
            switch_per_unit=switch_per_unit,
            batna_eff=batna_eff,
            anchor_sup=cfg['anchor_sup'],
            anchor_r1=anchor['r1_price'],
            seller_res=seller_res,
            zopa_low=seller_res,
            zopa_high=batna_eff,
            zopa_width=zopa_width,
            r1_over_batna=round(anchor['r1_price'] - batna_eff, 4),
            ramp_days=cfg['ramp_days'],
        )
    return out


def compute_portfolio():
    mat_res = {}
    sup_res = []
    tot_base25 = 0.0
    tot_budget26 = 0.0
    tot_r1_counterfactual = 0.0
    tot_plan26 = 0.0
    tot_invoice26 = 0.0

    for m in MATERIALS:
        mid = m['mat_id']
        qty = m['qty']
        base25_spend = qty * m['base25_price']
        tgt_unit = round(m['base25_price'] * (1.0 - m['tgt_cut_pct']), 4)
        budget26_spend = round(qty * tgt_unit, 2)

        subs = [s for s in SUPPLIERS if s['mat_id'] == mid]
        mat_plan_spend = 0.0
        mat_invoice_spend = 0.0
        mat_r1_spend = 0.0

        for s in subs:
            sc = should_cost_of(s)
            res = reservation_of(s)
            # 2025份额按Round 1首轮报价反事实支出（不谈判基线）
            r1_q_2025 = qty * s['share_2025']
            r1_reb = get_rebate_rate(s['rebate_tiers'], r1_q_2025)
            r1_p_eff = s['r1_price'] * (1.0 - r1_reb) * (1.0 + fin_factor(s['r1_pay_days'], s['r1_pre_pct']))
            mat_r1_spend += r1_q_2025 * r1_p_eff

            # 2026推荐配额方案
            aq = s['alloc_qty']
            reb = get_rebate_rate(s['rebate_tiers'], aq)
            p_reb = s['tgt_quote'] * (1.0 - reb)
            d_eff = eff_pay_days(s['tgt_pay_days'], s['tgt_pre_pct'])
            ff = fin_factor(s['tgt_pay_days'], s['tgt_pre_pct'])
            p_eff = p_reb * (1.0 + ff)
            invoice_spend = aq * p_reb
            net_spend = aq * p_eff
            mat_invoice_spend += invoice_spend
            mat_plan_spend += net_spend

            # 异常低价与合规标记
            flags = []
            if not s['cert_status'].startswith('已持'):
                flags.append('NEG-06未取证禁用主供')
            if s['r1_price'] < sc:
                flags.append('NEG-06低于成本异常低价')
            if '单边' in s['r1_clause']:
                flags.append('NEG-05驳回单边条款')
            if s['share_2025'] > CAP_MAIN_SHARE:
                flags.append('NEG-01解除历史超70%垄断')

            sup_res.append(dict(
                sup_id=s['sup_id'], name=s['name'], mat_id=mid, status=s['status'],
                cert_status=s['cert_status'], cap=s['cap'],
                r1_price=s['r1_price'], should_cost=sc, seller_res=res,
                r1_margin_pct=(s['r1_price'] - sc) / sc,
                alloc_share=s['alloc_share'], alloc_qty=aq,
                tgt_quote=s['tgt_quote'], reb_rate=reb, p_reb=p_reb,
                tgt_pay_days=s['tgt_pay_days'], tgt_pre_pct=s['tgt_pre_pct'],
                d_eff=d_eff, fin_factor=ff, p_eff=p_eff,
                invoice_spend=invoice_spend, net_spend=net_spend,
                flags='；'.join(flags) if flags else '合规正常',
            ))

        sav_vs_base = base25_spend - mat_plan_spend
        sav_pct_base = sav_vs_base / base25_spend
        sav_vs_r1 = mat_r1_spend - mat_plan_spend
        beat_budget = budget26_spend - mat_plan_spend

        mat_res[mid] = dict(
            mat_id=mid, name=m['name'], unit=m['unit'], qty=qty,
            base25_price=m['base25_price'], tgt_unit=tgt_unit, tgt_cut_pct=m['tgt_cut_pct'],
            base25_spend=base25_spend, budget26_spend=budget26_spend,
            r1_counterfactual=mat_r1_spend,
            invoice26_spend=mat_invoice_spend, plan26_spend=mat_plan_spend,
            avg_invoice_unit=mat_invoice_spend / qty,
            avg_eff_unit=mat_plan_spend / qty,
            sav_vs_base=sav_vs_base, sav_pct_base=sav_pct_base,
            sav_vs_r1=sav_vs_r1, beat_budget=beat_budget,
        )
        tot_base25 += base25_spend
        tot_budget26 += budget26_spend
        tot_r1_counterfactual += mat_r1_spend
        tot_invoice26 += mat_invoice_spend
        tot_plan26 += mat_plan_spend

    totals = dict(
        base25_spend=tot_base25,
        budget26_spend=tot_budget26,
        r1_counterfactual=tot_r1_counterfactual,
        invoice26_spend=tot_invoice26,
        plan26_spend=tot_plan26,
        sav_vs_base=tot_base25 - tot_plan26,
        sav_pct_base=(tot_base25 - tot_plan26) / tot_base25,
        sav_vs_r1=tot_r1_counterfactual - tot_plan26,
        beat_budget=tot_budget26 - tot_plan26,
    )
    return mat_res, sup_res, totals


def compute_give_get(batna_data, sup_res):
    smap = {x['sup_id']: x for x in sup_res}
    # 6条让步交换方案，严格由附件参数算得
    pkgs = []

    # GG-01: SUP-S01 (108万套, p_reb=3.94, BATNA=4.0811)
    s1 = smap['SUP-S01']
    b1 = batna_data['MAT-SIL']['batna_eff']
    give1 = s1['invoice_spend'] * ((BASE_PAY_DAYS - s1['d_eff']) / 360.0 * R_FIN)  # 保留月结30天资金成本
    get1_price = (b1 - s1['p_reb']) * s1['alloc_qty']
    get1_vmi = s1['invoice_spend'] * (SUP_MAP['SUP-S01']['vmi_days'] / 360.0 * R_HOLD)
    get1_tool = SUP_MAP['SUP-S01']['free_tooling']
    pkgs.append(dict(
        gg_id='GG-01', mat_id='MAT-SIL', sup_id='SUP-S01',
        give_desc='授予60%主配额(108万套)+18月框协；放弃压延45天、保留月结30天',
        get_desc='从BATNA锚降价至4.00并兑现1.5%返利(折后3.94)；10天杭州仓VMI；免改模费',
        give_cost=give1,
        get_price=get1_price, get_vmi=get1_vmi, get_other=get1_tool,
        get_total=get1_price + get1_vmi + get1_tool,
        net_gain=get1_price + get1_vmi + get1_tool - give1,
    ))

    # GG-02: SUP-S03 (27万套, p_reb=3.8214, Round1=3.92, 月结60天)
    s3 = smap['SUP-S03']
    give2 = 12000.0  # 承担首轮第三方GB 4806.11联合抽检实验室费1.2万元
    get2_price = (s3['r1_price'] - s3['p_reb']) * s3['alloc_qty']
    get2_fin = s3['invoice_spend'] * ((s3['d_eff'] - BASE_PAY_DAYS) / 360.0 * R_FIN)  # 60天账期资金收益
    pkgs.append(dict(
        gg_id='GG-02', mat_id='MAT-SIL', sup_id='SUP-S03',
        give_desc='开放15%首年新准入配额(27万套跨25万门槛)+买方承担GB4806.11联检费1.2万',
        get_desc='报价由3.92降至3.86并享1.0%返利(3.8214)；维持月结60天现金流收益',
        give_cost=give2,
        get_price=get2_price, get_vmi=0.0, get_other=get2_fin,
        get_total=get2_price + get2_fin,
        net_gain=get2_price + get2_fin - give2,
    ))

    # GG-03: SUP-C01 (96吨, p_reb=40188, BATNA=40748.71, 15%预付30天+月结45天)
    c1 = smap['SUP-C01']
    bc = batna_data['MAT-COT']['batna_eff']
    give3 = c1['invoice_spend'] * ((BASE_PAY_DAYS - c1['d_eff']) / 360.0 * R_FIN)  # 15%预付资金占用
    get3_price = (bc - c1['p_reb']) * c1['alloc_qty']
    get3_vmi = c1['invoice_spend'] * (SUP_MAP['SUP-C01']['vmi_days'] / 360.0 * R_HOLD)  # 12天在途垫库
    pkgs.append(dict(
        gg_id='GG-03', mat_id='MAT-COT', sup_id='SUP-C01',
        give_desc='授予60%主配额(96吨)；提供15%季度锁棉预付定金(提前30天支付)',
        get_desc='撤回单边涨价并签NEG-05对称公式；从BATNA锚降至折后40188；12天在途垫库',
        give_cost=give3,
        get_price=get3_price, get_vmi=get3_vmi, get_other=0.0,
        get_total=get3_price + get3_vmi,
        net_gain=get3_price + get3_vmi - give3,
    ))

    # GG-04: SUP-C03 (24吨, p_reb=39204, Round1=39900, 月结30天)
    c3 = smap['SUP-C03']
    give4_fin = c3['invoice_spend'] * ((BASE_PAY_DAYS - c3['d_eff']) / 360.0 * R_FIN)
    give4_test = 15000.0  # GOTS TC溯源与A类复检费
    give4 = give4_fin + give4_test
    get4_price = (c3['r1_price'] - c3['p_reb']) * c3['alloc_qty']
    get4_trial = SUP_MAP['SUP-C03']['free_tooling']  # 免费试织纱免打样费2.1万元
    pkgs.append(dict(
        gg_id='GG-04', mat_id='MAT-COT', sup_id='SUP-C03',
        give_desc='保留月结30天现金流扶持+授予15%(24吨)+承担GOTS/A类首单复检1.5万',
        get_desc='报价由39900降至39600并享1.0%返利(39204)；免SW-01/BS-4P试织打样费2.1万',
        give_cost=give4,
        get_price=get4_price, get_vmi=0.0, get_other=get4_trial,
        get_total=get4_price + get4_trial,
        net_gain=get4_price + get4_trial - give4,
    ))

    # GG-05: SUP-P01 (61.75万套, p_reb=10.767, BATNA=11.2537, 10%预付+10天VMI)
    p1 = smap['SUP-P01']
    bp = batna_data['MAT-PKG']['batna_eff']
    give5 = p1['invoice_spend'] * ((BASE_PAY_DAYS - p1['d_eff']) / 360.0 * R_FIN)
    get5_price = (bp - p1['p_reb']) * p1['alloc_qty']
    get5_vmi = p1['invoice_spend'] * (SUP_MAP['SUP-P01']['vmi_days'] / 360.0 * R_HOLD)
    get5_tool = SUP_MAP['SUP-P01']['free_tooling']
    pkgs.append(dict(
        gg_id='GG-05', mat_id='MAT-PKG', sup_id='SUP-P01',
        give_desc='授予65%主配额(61.75万套跨60万门槛)+10%纸浆锁料预付(提前30天)',
        get_desc='从BATNA锚降至11.10并触达3.0%最高返利(10.767)；10天杭州仓VMI；免4.2万刀模费',
        give_cost=give5,
        get_price=get5_price, get_vmi=get5_vmi, get_other=get5_tool,
        get_total=get5_price + get5_vmi + get5_tool,
        net_gain=get5_price + get5_vmi + get5_tool - give5,
    ))

    # GG-06: SUP-P02 (33.25万套, p_reb=10.78575, Round1=11.20, 月结60天)
    p2 = smap['SUP-P02']
    give6 = 18000.0  # 承担双11礼盒防压跌落联合测试费
    get6_price = (p2['r1_price'] - p2['p_reb']) * p2['alloc_qty']
    get6_fin = p2['invoice_spend'] * ((p2['d_eff'] - BASE_PAY_DAYS) / 360.0 * R_FIN)
    pkgs.append(dict(
        gg_id='GG-06', mat_id='MAT-PKG', sup_id='SUP-P02',
        give_desc='配额由30%升至35%(33.25万套)+买方承担双11礼盒跌落联检费1.8万',
        get_desc='报价由11.20降至10.95并享1.5%返利(10.78575)；保持月结60天资金收益',
        give_cost=give6,
        get_price=get6_price, get_vmi=0.0, get_other=get6_fin,
        get_total=get6_price + get6_fin,
        net_gain=get6_price + get6_fin - give6,
    ))

    for g in pkgs:
        g['give_cost'] = round(g['give_cost'], 2)
        g['get_price'] = round(g['get_price'], 2)
        g['get_vmi'] = round(g['get_vmi'], 2)
        g['get_other'] = round(g['get_other'], 2)
        g['get_total'] = round(g['get_price'] + g['get_vmi'] + g['get_other'], 2)
        g['net_gain'] = round(g['get_total'] - g['give_cost'], 2)

    return pkgs


def compute_cotton_scenarios(mat_res):
    cot_inv = mat_res['MAT-COT']['invoice26_spend']
    cot_avg = mat_res['MAT-COT']['avg_invoice_unit']
    rows = []
    for label, pt in COT_SCENARIOS:
        r = (pt - COT_P0) / COT_P0
        if abs(r) <= COT_DEADBAND:
            adj = 0.0
            status = '死区免调(±4%内)'
        elif r > COT_DEADBAND:
            raw_adj = (r - COT_DEADBAND) * COT_WEIGHT
            adj = min(raw_adj, COT_CAP)
            status = '触发+6%封顶' if raw_adj > COT_CAP else '正向超区传导(×0.65)'
        else:
            raw_adj = (r + COT_DEADBAND) * COT_WEIGHT
            adj = max(raw_adj, -COT_CAP)
            status = '触发-6%封底' if raw_adj < -COT_CAP else '负向超区回吐(×0.65)'
        adj_unit = cot_avg * (1.0 + adj)
        adj_spend = cot_inv * (1.0 + adj)
        unhedged_spend = cot_inv * (1.0 + max(r, 0.0))  # 对比供方单边"涨全传、跌不调"方案
        avoided_risk = unhedged_spend - adj_spend
        rows.append(dict(
            scenario=label, index_val=pt, pct_chg=r, adj_pct=adj,
            status=status, adj_unit=adj_unit, adj_spend=adj_spend,
            diff_vs_p0=adj_spend - cot_inv, unhedged_spend=unhedged_spend,
            avoided_risk=avoided_risk,
            within_budget=(adj_spend <= mat_res['MAT-COT']['budget26_spend']),
        ))
    return rows


# ============================================================
# 辅助写表函数
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths, num_formats=None):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in rows:
        ws.append(r)
    if num_formats:
        for col_idx, fmt in num_formats.items():
            for row_idx in range(3, 3 + len(rows)):
                ws.cell(row=row_idx, column=col_idx).number_format = fmt
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 生成5份附件
# ============================================================
def generate_attachments(mat_res):
    # ---------- 附件01：2026年度包材原料采购需求与历史基准 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    req_rows = []
    for m in MATERIALS:
        mid = m['mat_id']
        mr = mat_res[mid]
        req_rows.append([
            mid, m['name'], m['spec'], m['unit'], m['qty'],
            m['base25_price'], mr['base25_spend'], m['tgt_cut_pct'],
            mr['tgt_unit'], mr['budget26_spend'], m['compliance'], m['lock_mode']
        ])
    write_table(
        wb, '采购需求与预算基准',
        f'棉朵BloomBaby 2026国内包材与天然原料采购需求与降本预算（基准日 {BASE_DATE} · CNY含13%VAT）',
        ['物料编码', '物料名称', '规格口径', '标准计量单位', '2026年需求量',
         '2025基准含税单价(元)', '2025基准采购额(元)', '2026预算降本目标',
         '2026预算目标均价(元)', '2026预算上限金额(元)', '强制合规标准', '锁价与调价原则'],
        req_rows, [12, 24, 34, 12, 14, 18, 18, 14, 18, 18, 30, 38],
        {5: '#,##0', 6: '#,##0.00', 7: '#,##0.00', 8: '0.0%', 9: '#,##0.000', 10: '#,##0.00'}
    )

    sku_rows = []
    for m in MATERIALS:
        for sku, sname, qty_sku, bom, scrap, ch in m['skus']:
            sku_rows.append([m['mat_id'], m['name'], sku, sname, m['unit'], qty_sku, bom, scrap, ch])
    write_table(
        wb, '分SKU物料消耗拆解',
        '各物料包对应棉朵BloomBaby主力SKU耗用明细（合计与需求基准一致）',
        ['物料编码', '物料名称', 'SKU编码', '商品名称', '标准单位', '2026折算物料需求量',
         '单件BOM耗用量', '工艺损耗率', '主销渠道与门店'],
        sku_rows, [12, 24, 16, 28, 10, 18, 16, 12, 24],
        {6: '#,##0.##', 7: '0.00000', 8: '0.0%'}
    )

    hist_rows = []
    for m in MATERIALS:
        hist_rows.append([m['mat_id'], m['name'], m['pain_2025'], SCOPE_NOTE])
    write_table(
        wb, '历史履约与口径说明',
        '2025年供应链痛点与2026采购需求统计口径',
        ['物料编码', '物料名称', '2025历史痛点与谈判背景', '业务口径说明'],
        hist_rows, [12, 24, 62, 48]
    )
    wb.save(os.path.join(ATT, '附件01_2026年度包材原料采购需求与历史基准.xlsx'))

    # ---------- 附件02：候选供应商报价与成本拆解明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    q_rows = []
    for s in SUPPLIERS:
        tier_str = '；'.join([f'≥{t[0]}:{t[1]*100:.1f}%' for t in s['rebate_tiers']])
        q_rows.append([
            s['sup_id'], s['name'], s['mat_id'], s['status'], s['city'],
            s['share_2025'], s['cap'], s['r1_price'],
            f"月结{s['r1_pay_days']}天", s['r1_pre_pct'],
            tier_str, s['cert_status'], s['r1_clause']
        ])
    write_table(
        wb, '供应商首轮报价与商务条件',
        '9家国内候选供应商首轮报价、阶梯返利档位与商务条件（13% VAT DDP到杭州总仓）',
        ['供应商编码', '供应商名称', '物料编码', '合作状态', '所在地',
         '2025份额', '年可供产能', '首轮含税报价(元)',
         '首轮账期', '首轮预付比例', '年量阶梯返利档位', '合规资质状态', '首轮附加条款与说明'],
        q_rows, [12, 28, 10, 12, 12, 10, 12, 16, 12, 12, 30, 18, 46],
        {6: '0.0%', 7: '#,##0', 8: '#,##0.00', 10: '0.0%'}
    )

    sc_rows = []
    for s in SUPPLIERS:
        sc = should_cost_of(s)
        res = reservation_of(s)
        sc_rows.append([
            s['sup_id'], s['name'], s['mat_id'], s['cost_raw'], s['cost_proc'],
            s['cost_log'], s['cost_tax'], sc, res, s['r1_price'],
            (s['r1_price'] - sc) / sc,
            '异常低价(<Should-Cost)' if s['r1_price'] < sc else '正常高于底线'
        ])
    write_table(
        wb, 'Should-Cost成本拆解',
        '供应商Should-Cost含税成本核验与卖方保底价测算（含4.0%行业最低保底净利）',
        ['供应商编码', '供应商名称', '物料编码', '直接原料成本(元)', '加工制造能耗(元)',
         '包装与国内运费(元)', '税管费用(元)', 'Should-Cost总成本(元)',
         '卖方保底价(成本×1.04)', '首轮报价(元)', '首轮报价毛利率', '成本合规预警'],
        sc_rows, [12, 26, 10, 16, 16, 18, 14, 18, 20, 14, 14, 22],
        {4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00', 7: '#,##0.00',
         8: '#,##0.00', 9: '#,##0.00', 10: '#,##0.00', 11: '0.00%'}
    )

    qual_rows = []
    for s in SUPPLIERS:
        qual_rows.append([
            s['sup_id'], s['name'], s['mat_id'], s['otif'], s['ppm'],
            s['esg_score'], s['cert_status'], s['cert_detail']
        ])
    write_table(
        wb, '质量认证与履约评分',
        '候选供应商历史OTIF履约率、缺陷PPM与强制合规认证状态',
        ['供应商编码', '供应商名称', '物料编码', 'OTIF准交率', '来料不良PPM',
         'ESG/二方审评分', '认证状态', '强制资质认证明细'],
        qual_rows, [12, 26, 10, 12, 12, 16, 18, 52],
        {4: '0.0%', 5: '#,##0'}
    )
    wb.save(os.path.join(ATT, '附件02_候选供应商报价与成本拆解明细.xlsx'))

    # ---------- 附件03：大宗原料市场指数与锁价情景参数 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    idx_rows = []
    for ym, cc, zce, dmc, pap in INDEX_MONTHS:
        idx_rows.append([ym, cc, zce, dmc, pap])
    write_table(
        wb, '2024-2025原料月度指数',
        '2024-01~2025-10 国内大宗原料价格指数月度走势（元/吨）',
        ['月份', 'CC Index 3128B(元/吨)', '郑棉主力期货(元/吨)', '华东有机硅DMC(元/吨)', '包装灰板纸均价(元/吨)'],
        idx_rows, [12, 22, 22, 22, 22],
        {2: '#,##0', 3: '#,##0', 4: '#,##0', 5: '#,##0'}
    )

    scn_rows = [
        ['MAT-COT', 'CC Index 3128B', COT_P0, COT_DEADBAND, COT_WEIGHT, COT_CAP,
         '季度对称联动：超出±4%缓冲带部分按0.65传导，单季封顶±6%', '严禁单边只涨不跌'],
        ['MAT-SIL', '华东有机硅DMC', DMC_P0, DMC_DEADBAND, DMC_WEIGHT, DMC_CAP,
         '半年锁价：仅DMC连续2月偏离13800超±8%方启动H2重议（传导0.50，封顶±5%）', '2025-10同比跌5.8%(14650→13800)'],
        ['MAT-PKG', '包装灰板纸均价', PAPER_P0, PAPER_DEADBAND, 0.00, 0.00,
         '年度固定含税锁价：±10%内供方全额吸收，通过年度阶梯返利降本', '不设季度指数联动'],
    ]
    write_table(
        wb, '锁价与指数联动参数',
        '三大品类大宗指数基准锚价、缓冲带与联动调价公式参数',
        ['物料编码', '对标指数', '2025-10基准锚P0(元/吨)', '免调缓冲带(±)',
         '原料占比传导系数', '单次调价封顶(±)', '调价公式规则', '特别风控要求'],
        scn_rows, [12, 20, 22, 16, 18, 16, 52, 34],
        {3: '#,##0', 4: '0.0%', 5: '0.00', 6: '0.0%'}
    )

    test_rows = [[lbl, pt, (pt - COT_P0) / COT_P0] for lbl, pt in COT_SCENARIOS]
    write_table(
        wb, '2026棉价压力测试情景',
        '2026年CC Index 3128B五档市场压力情景输入（基准 P0=15,200 元/吨）',
        ['情景名称', '假定季度指数均价(元/吨)', '相对基准P0涨跌幅'],
        test_rows, [22, 24, 20],
        {2: '#,##0', 3: '+0.0%;-0.0%;0.0%'}
    )
    wb.save(os.path.join(ATT, '附件03_大宗原料市场指数与锁价情景参数.xlsx'))

    # ---------- 附件04：切换成本认证周期与备选BATNA参数 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sw_rows = []
    for mid, cfg in BATNA_CONF.items():
        m = MAT_MAP[mid]
        tot = sum(x[1] for x in cfg['switch_items'])
        for item_name, cost_val in cfg['switch_items']:
            sw_rows.append([mid, m['name'], item_name, cost_val, tot, m['qty'], tot / m['qty'], cfg['ramp_days']])
    write_table(
        wb, '切换与认证成本明细',
        '主供应商谈崩触发BATNA切换的显性转换成本与认证爬坡周期明细（CNY）',
        ['物料编码', '物料名称', '切换成本分项', '分项金额(元)', '品类切换总成本(元)',
         '年度切换总需求量', '单位分摊切换成本(元)', '切换认证周期(天)'],
        sw_rows, [12, 24, 38, 14, 18, 16, 18, 16],
        {4: '#,##0.00', 5: '#,##0.00', 6: '#,##0', 7: '#,##0.0000', 8: '#,##0'}
    )

    bat_rows = []
    for mid, cfg in BATNA_CONF.items():
        for sup_label, share, q, quote, reb, pd in cfg['legs']:
            bat_rows.append([mid, cfg['plan_desc'], sup_label, share, q, quote, reb, f'月结{pd}天'])
    write_table(
        wb, 'BATNA备选承接方案',
        '各品类已持证合格备选BATNA组合参数（严禁纳入未取证SUP-P03）',
        ['物料编码', 'BATNA替代方案说明', '承接供应商', '切换配额占比',
         '切换承接量', '备选基准含税报价(元)', '适用阶梯返利率', '账期条件'],
        bat_rows, [12, 54, 24, 14, 14, 20, 16, 12],
        {4: '0.0%', 5: '#,##0', 6: '#,##0.00', 7: '0.0%'}
    )

    give_ref_rows = [
        ['年化资金成本率', R_FIN, '用于NEG-03账期与预付款资金成本折算（360天制）'],
        ['年化库存持有费率', R_HOLD, '用于测算供应商VMI安全库存/在途垫库为我方节省的仓储资金持有成本（含4.8%资金+3.2%仓储）'],
        ['基准账期(天)', BASE_PAY_DAYS, '货到验收后月结45天为统一直算资金基准'],
        ['SUP-S01免改模费估值(元)', 32000.0, 'BF-250/SC-250局部改模免收价值'],
        ['SUP-S03联检费投入(元)', 12000.0, '买方额外投入的GB 4806.11第三方抽检实验室费用'],
        ['SUP-C03免试织打样费估值(元)', 21000.0, '0.5吨试织有机长绒棉纱与打样费减免价值'],
        ['SUP-C03首单复检费投入(元)', 15000.0, '买方额外投入的GOTS TC溯源与GB 31701 A类复检费用'],
        ['SUP-P01免刀模版费估值(元)', 42000.0, '礼盒新年/套组改版刀模费减免价值'],
        ['SUP-P02跌落联检费投入(元)', 18000.0, '买方额外投入的双11礼盒抗压跌落联检费用'],
    ]
    write_table(
        wb, '让步交换估值基准',
        'Give-Get让步交换成本与收益统一估值基准（CNY）',
        ['参数名称', '参数数值', '口径说明'],
        give_ref_rows, [28, 16, 72],
        {2: '#,##0.###'}
    )
    wb.save(os.path.join(ATT, '附件04_切换成本认证周期与备选BATNA参数.xlsx'))

    # ---------- 附件05：谈判规则与策略边界口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['NEG-01', '多源配额与防垄断红线',
         '2026年度核心包材与原料严禁100%独供：任一在供主供应商年配额上限≤70%（推荐60%/25%/15%或65%/35%）；已持证新准入备选首年配额上限≤30%。',
         '破除2025年70%~80%过度集中风险'],
        ['NEG-02', 'ZOPA与BATNA计算口径',
         '卖方底线价=Should-Cost×(1+4.0%)；买方BATNA等效价=次优已认证组合加权含税净价+(切换总成本÷年总需求量)；ZOPA区间=[卖方底线价, 买方BATNA等效价]。',
         'ZOPA外报价须压入区间方可定标'],
        ['NEG-03', '资金账期与净TCO折现',
         '基准账期=月结45天，年化资金率r_fin=4.8%(360天制)；若含预付比例p(提前30天)，等效账期D_eff=(1-p)×账期天数-30×p；资金差异率=(45-D_eff)/360×4.8%；净有效单价=折后协议价×(1+资金差异率)。',
         '统一可比TCO口径，防止账期缩水吞噬降价'],
        ['NEG-04', '让步交换(Give-Get)等价原则',
         '严禁单边让步；每次Give(延长/保留短账期、预付定金、增配额、投入检测费)须绑定Get(降价/返利、VMI安全库存按8.0%年化省持有费、免刀模/打样费)，且净收益=Get总收益-Give总成本>0。',
         '所有交换项均须量化为CNY净收益'],
        ['NEG-05', '大宗原料联动与锁价机制',
         'MAT-COT强制采用对称棉价联动：以CC Index 3128B=15200元/吨为P0，设±4.0%死区，超区部分按0.65传导(r>0.04则(r-0.04)×0.65；r<-0.04则(r+0.04)×0.65)，单季封顶±6.0%，严禁只涨不跌单边条款；MAT-SIL半年锁价(DMC±8%死区/0.50/±5%)；MAT-PKG年度固定锁价(灰板±10%内供方吸收)。',
         '锁定上行风险并保障下行回吐权利'],
        ['NEG-06', '合规资质与低价异常红线',
         '未取得GB 4806.11/GB 31701 A类+GOTS/FSC-CoC强制认证者，严禁授予正式基线配额(>0%正式主单)或采信为BATNA锚价；报价低于Should-Cost(毛利<0%)触发异常低价减配预警，须剔除正式比价基准。',
         '精准拦截SUP-P03(9.85<10.10且FSC未闭环)'],
        ['NEG-07', '三轮谈判推进与BATNA触发',
         'Round1破冰去水分(揭露DMC跌5.8%与BATNA底牌)→Round2多源竞价与Give-Get交换→Round3锁约签章；审批权限：降本达标且在ZOPA内由采购经理批，突破预付/账期须供应链总监批；若R2结束仍超BATNA或拒签合规条款，T+5个工作日启动备选切线。',
         '确保BATNA具备可执行威慑力'],
        ['NEG-08', '币种与业务口径边界',
         '严格限定2026国内包材与天然原料采购策略（CNY人民币含13%增值税到杭州总仓口径）；不含跨境USD/EUR贸易术语、FOB/DDP海运、智能硬件ODM二次开发权及海外模具摊销。',
         '与跨境智能硬件ODM谈判严格区隔'],
    ]
    write_table(
        wb, '谈判策略规则总表',
        '棉朵BloomBaby 2026国内采购谈判规则与红线口径（NEG-01~08）',
        ['规则编号', '规则名称', '规则正文与数学口径', '管控目的'],
        rules, [12, 24, 108, 34]
    )

    params = [
        ['年化资金成本率 r_fin', '4.80%', 'NEG-03', '360天制，用于账期与预付款资金成本折算'],
        ['年化库存持有费率 r_hold', '8.00%', 'NEG-04', '含4.8%资金+3.2%仓储损耗，用于VMI/在途垫库收益测算'],
        ['基准账期 D_base', '45天', 'NEG-03', '货到验收后月结45天'],
        ['卖方保底净利率', '4.00%', 'NEG-02', '卖方底线价 = Should-Cost × 1.04'],
        ['单源年度配额上限', '70.0%', 'NEG-01', '防单一依赖，强制多源竞争'],
        ['已认证新准入上限', '30.0%', 'NEG-01', '首年新进供应商安全承接上限'],
        ['棉价基准 P0', '15,200元/吨', 'NEG-05', 'CC Index 3128B 2025-10 均值锚'],
        ['棉价免调死区', '±4.0%', 'NEG-05', '[14,592, 15,808] 元/吨区间内不调价'],
        ['棉价传导系数', '0.65', 'NEG-05', '超死区部分按65%传导至季度结算价'],
        ['棉价单季封顶', '±6.0%', 'NEG-05', '无论现货暴涨暴跌，单季调价幅度不超±6.0%'],
    ]
    write_table(
        wb, '参数阈值速查表',
        '谈判策略量化参数与阈值速查表',
        ['参数名称', '标准取值', '依据规则', '口径解释'],
        params, [26, 16, 12, 68]
    )
    wb.save(os.path.join(ATT, '附件05_谈判规则与策略边界口径.xlsx'))


# ============================================================
# 生成交付物：6-Sheet 含真实Excel公式的策略台账
# ============================================================
def generate_deliverable(batna_data, mat_res, sup_res, totals, gg_pkgs, cot_rows):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------- Sheet 1: 谈判策略总览（使用跨表SUMIFS/SUM/IF公式） ----------
    # 先规划好 Sheet 3（配额分配与降本测算）行号：3..11 共9家供应商（按MAT-SIL 3..5, MAT-COT 6..8, MAT-PKG 9..11）
    # Sheet 2（BATNA与ZOPA分析）总览表行号：3..5 共3个品类
    ws1 = wb.create_sheet('谈判策略总览')
    h1 = ['物料编码', '物料名称', '2026需求量', '单位', '2025基准采购额(元)', '2026预算上限(元)',
          '首轮按2025份额反事实支出(元)', '2026策略净有效采购额(元)', '策略加权净均价(元)',
          '较2025净降本(元)', '较2025降本率', '超额完成预算空间(元)', '达标判定', '核心谈判机制']
    write_title(ws1, '棉朵BloomBaby 2026国内包材与天然原料年度谈判策略总览（CNY含税到仓）', len(h1))
    ws1.append(h1)
    style_header(ws1, 2, len(h1))
    for idx, m in enumerate(MATERIALS):
        r = 3 + idx
        mid = m['mat_id']
        mr = mat_res[mid]
        ws1.append([
            mid,
            m['name'],
            m['qty'],
            m['unit'],
            mr['base25_spend'],
            mr['budget26_spend'],
            mr['r1_counterfactual'],
            f"=SUMIFS('配额分配与降本测算'!N3:N11,'配额分配与降本测算'!C3:C11,A{r})",
            f"=H{r}/C{r}",
            f"=E{r}-H{r}",
            f"=J{r}/E{r}",
            f"=F{r}-H{r}",
            f'=IF(H{r}<=F{r},"达标(优于预算)","超预算")',
            m['lock_mode']
        ])
    # 合计行 row 6 + 算术平均降本率验证 row 7
    ws1.append([
        'TOTAL', '三大核心物料合计', '-', '-',
        '=SUM(E3:E5)', '=SUM(F3:F5)', '=SUM(G3:G5)', '=SUM(H3:H5)', '-',
        '=E6-H6', '=J6/E6', '=F6-H6', '=IF(H6<=F6,"全部达标","需复核")',
        '="较R1不谈判基准再省 "&TEXT(G6-H6,"#,##0.00")&" 元"'
    ])
    ws1.append([
        'AVG_CHECK', '三品类简单算术平均降本率', '-', '-', '-', '-', '-', '-', '-', '-',
        '=AVERAGE(K3:K5)', '-', '均值校验', '三品类全部跑赢2026预算目标（SIL 6.41%/COT 5.90%/PKG 8.70%）'
    ])
    for col, fmt in [(3, '#,##0'), (5, '#,##0.00'), (6, '#,##0.00'), (7, '#,##0.00'),
                     (8, '#,##0.00'), (9, '#,##0.0000'), (10, '#,##0.00'),
                     (11, '0.00%'), (12, '#,##0.00')]:
        for row_i in range(3, 8):
            if row_i == 6 and col in (3, 9):
                continue
            if row_i == 7 and col != 11:
                continue
            ws1.cell(row=row_i, column=col).number_format = fmt
    autowidth(ws1, [12, 24, 14, 8, 18, 18, 22, 22, 18, 18, 12, 18, 16, 44])
    wrap_all(ws1, min_row=2)
    ws1.freeze_panes = 'A3'

    # ---------- Sheet 2: BATNA与ZOPA分析（带公式） ----------
    ws2 = wb.create_sheet('BATNA与ZOPA分析')
    h2 = ['物料编码', '主谈对象', '年需求量', '主谈Should-Cost(元)', '卖方底线价_ZOPA下限(元)',
          'BATNA纯加权采购价(元)', '切换总成本(元)', '单位切换摊销(元)', '买方BATNA上限_ZOPA上限(元)',
          'ZOPA区间宽度(元)', '主谈首轮报价(元)', '首轮超BATNA幅度(元)', '首轮ZOPA判定', 'BATNA替代方案说明']
    write_title(ws2, '三大物料BATNA替代成本与ZOPA谈判区间测算（NEG-02）', len(h2))
    ws2.append(h2)
    style_header(ws2, 2, len(h2))
    for idx, m in enumerate(MATERIALS):
        r = 3 + idx
        mid = m['mat_id']
        bd = batna_data[mid]
        anchor = SUP_MAP[bd['anchor_sup']]
        ws2.append([
            mid,
            f"{bd['anchor_sup']} {anchor['name']}",
            m['qty'],
            should_cost_of(anchor),
            f"=ROUND(D{r}*(1+{MIN_MARGIN}),2)",
            round(bd['raw_weighted'], 4),
            bd['switch_total'],
            f"=G{r}/C{r}",
            f"=F{r}+H{r}",
            f"=I{r}-E{r}",
            anchor['r1_price'],
            f"=K{r}-I{r}",
            f'=IF(K{r}>I{r},"超BATNA上限(须压价)",IF(K{r}<E{r},"低于底线","在ZOPA内"))',
            bd['plan_desc']
        ])
    for col, fmt in [(3, '#,##0'), (4, '#,##0.00'), (5, '#,##0.00'), (6, '#,##0.0000'),
                     (7, '#,##0.00'), (8, '#,##0.0000'), (9, '#,##0.0000'),
                     (10, '#,##0.0000'), (11, '#,##0.00'), (12, '#,##0.0000')]:
        for row_i in range(3, 6):
            ws2.cell(row=row_i, column=col).number_format = fmt
    autowidth(ws2, [12, 28, 12, 18, 20, 20, 16, 16, 22, 16, 16, 18, 20, 50])
    wrap_all(ws2, min_row=2)
    ws2.freeze_panes = 'A3'

    # ---------- Sheet 3: 配额分配与降本测算（核心明细表，9行供应商，全公式联动） ----------
    ws3 = wb.create_sheet('配额分配与降本测算')
    h3 = ['供应商编码', '供应商名称', '物料编码', '合作状态', '目标配额占比', '2026分配数量',
          '首轮报价(元)', '目标协议价(元)', '阶梯返利率', '折后协议价(元)',
          '协议账期(天)', '预付比例', '等效账期与资金系数', '2026策略净有效采购额(元)',
          '2026折后发票额(元)', '净有效单价(元)', '合规与风控判定']
    write_title(ws3, '2026多源配额分配、阶梯返利与资金折现净采购额测算（NEG-01/03/06）', len(h3))
    ws3.append(h3)
    style_header(ws3, 2, len(h3))
    for idx, sr in enumerate(sup_res):
        r = 3 + idx
        ws3.append([
            sr['sup_id'],
            sr['name'],
            sr['mat_id'],
            sr['status'],
            sr['alloc_share'],
            sr['alloc_qty'],
            sr['r1_price'],
            sr['tgt_quote'],
            sr['reb_rate'],
            f"=H{r}*(1-I{r})",
            sr['tgt_pay_days'],
            sr['tgt_pre_pct'],
            f"=({BASE_PAY_DAYS}-((1-L{r})*K{r}-30*L{r}))/360*{R_FIN}",
            f"=F{r}*P{r}",
            f"=F{r}*J{r}",
            f"=J{r}*(1+M{r})",
            sr['flags']
        ])
    # 汇总行 row 12
    ws3.append([
        'TOTAL', '9家供应商策略合计', 'ALL', '-',
        '=SUM(E3:E11)', '-', '-', '-', '-', '-', '-', '-', '-',
        '=SUM(N3:N11)', '=SUM(O3:O11)', '-', '主供≤65%/新准入≤15%/未取证0%合规'
    ])
    for col, fmt in [(5, '0.0%'), (6, '#,##0'), (7, '#,##0.00'), (8, '#,##0.00'),
                     (9, '0.0%'), (10, '#,##0.0000'), (11, '0'), (12, '0.0%'),
                     (13, '+0.00%;-0.00%;0.00%'), (14, '#,##0.00'), (15, '#,##0.00'),
                     (16, '#,##0.0000')]:
        for row_i in range(3, 13):
            if row_i == 12 and col not in (5, 14, 15):
                continue
            ws3.cell(row=row_i, column=col).number_format = fmt
    autowidth(ws3, [12, 26, 10, 12, 12, 14, 14, 14, 12, 14, 12, 10, 18, 22, 20, 16, 30])
    wrap_all(ws3, min_row=2)
    ws3.freeze_panes = 'A3'

    # ---------- Sheet 4: 棉价联动与锁价情景（全公式） ----------
    ws4 = wb.create_sheet('棉价联动与锁价情景')
    h4 = ['情景名称', 'CC Index 3128B(元/吨)', '相对基准P0涨跌幅', '对称公式调价幅度',
          '调价触发状态', '策略折后加权均价(元/吨)', '调价后年化发票额(元)',
          '较P0基准波动额(元)', '单边全传对比支出(元)', '对称机制规避风险(元)', '预算652.8万内判定']
    write_title(ws4, 'MAT-COT大宗棉价对称联动压力测试（P0=15200 · ±4%死区 · 0.65系数 · ±6%封顶）', len(h4))
    ws4.append(h4)
    style_header(ws4, 2, len(h4))
    cot_inv_formula = "SUMIFS('配额分配与降本测算'!O3:O11,'配额分配与降本测算'!C3:C11,\"MAT-COT\")"
    cot_budget = mat_res['MAT-COT']['budget26_spend']
    for idx, cr in enumerate(cot_rows):
        r = 3 + idx
        ws4.append([
            cr['scenario'],
            cr['index_val'],
            f"=(B{r}-{COT_P0})/{COT_P0}",
            f"=IF(ABS(C{r})<={COT_DEADBAND},0,IF(C{r}>{COT_DEADBAND},MIN((C{r}-{COT_DEADBAND})*{COT_WEIGHT},{COT_CAP}),MAX((C{r}+{COT_DEADBAND})*{COT_WEIGHT},-{COT_CAP})))",
            cr['status'],
            f"=({cot_inv_formula}/160)*(1+D{r})",
            f"={cot_inv_formula}*(1+D{r})",
            f"=G{r}-{cot_inv_formula}",
            f"={cot_inv_formula}*(1+MAX(C{r},0))",
            f"=I{r}-G{r}",
            f'=IF(G{r}<={cot_budget},"仍在652.8万预算内","触发超预算预警")'
        ])
    for col, fmt in [(2, '#,##0'), (3, '+0.0%;-0.0%;0.0%'), (4, '+0.00%;-0.00%;0.00%'),
                     (6, '#,##0.00'), (7, '#,##0.00'), (8, '+#,##0.00;-#,##0.00;0.00'),
                     (9, '#,##0.00'), (10, '#,##0.00')]:
        for row_i in range(3, 8):
            ws4.cell(row=row_i, column=col).number_format = fmt
    # 追加 MAT-SIL 与 MAT-PKG 锁价风控说明区（Row 9 起）
    ws4.append([])
    ws4.append(['补充机制', '对标指数', '基准锚价(元/吨)', '缓冲带与触发条件', '2025-10行情事实支撑', '封顶/吸收机制'])
    style_header(ws4, 9, 6)
    ws4.append(['MAT-SIL半年锁价', '华东有机硅DMC', DMC_P0, '±8.0%（连续2月超12696~14904方重议H2）',
                'DMC由2024-10的14650跌至2025-10的13800(-5.8%)，彻底驳回SUP-S01涨价借口',
                '传导0.50，H2重议封顶±5.0%'])
    ws4.append(['MAT-PKG年度锁价', '包装灰板纸均价', PAPER_P0, '±10.0%内由供方全额吸收',
                '灰板纸全年平稳于4130~4270元/吨区间，具备年度锁价条件',
                '不联动调价，靠阶梯返利(1.5%~3.0%)降本'])
    autowidth(ws4, [20, 20, 18, 18, 22, 22, 20, 18, 20, 18, 20])
    wrap_all(ws4, min_row=2)
    ws4.freeze_panes = 'A3'

    # ---------- Sheet 5: 让步交换与三轮脚本（Part A + Part B） ----------
    ws5 = wb.create_sheet('让步交换与三轮脚本')
    h5 = ['交换编号', '物料编码', '供应商编码', '我方让步(Give)', '对方回报(Get)',
          '我方让步成本(元)', '降价/返利收益(元)', 'VMI库存收益(元)', '免模/账期等其他收益(元)',
          '对方回报总收益(元)', '买方净收益(元)', '等价校验']
    write_title(ws5, 'Part A：Give-Get让步交换矩阵（全量化CNY等价校验，NEG-04）', len(h5))
    ws5.append(h5)
    style_header(ws5, 2, len(h5))
    for idx, g in enumerate(gg_pkgs):
        r = 3 + idx
        ws5.append([
            g['gg_id'], g['mat_id'], g['sup_id'], g['give_desc'], g['get_desc'],
            round(g['give_cost'], 2), round(g['get_price'], 2), round(g['get_vmi'], 2),
            round(g['get_other'], 2), f"=G{r}+H{r}+I{r}", f"=J{r}-F{r}",
            f'=IF(K{r}>0,"通过(净收益>0)","不通过")'
        ])
    ws5.append([
        'TOTAL', 'ALL', '6项交换合计', '-', '-',
        '=SUM(F3:F8)', '=SUM(G3:G8)', '=SUM(H3:H8)', '=SUM(I3:I8)',
        '=SUM(J3:J8)', '=SUM(K3:K8)', '=IF(K9>0,"全部正收益","")'
    ])
    for col, fmt in [(6, '#,##0.00'), (7, '#,##0.00'), (8, '#,##0.00'),
                     (9, '#,##0.00'), (10, '#,##0.00'), (11, '#,##0.00')]:
        for row_i in range(3, 10):
            ws5.cell(row=row_i, column=col).number_format = fmt

    ws5.append([])
    ws5.append(['Part B：三轮谈判推进路径、授权权限与BATNA触发线（NEG-07）', '', '', '', ''])
    ws5.merge_cells('A11:E11')
    style_header(ws5, 11, 5)
    playbook = [
        ['Round 1 破冰摸底与去水分', '采购专员/采购经理',
         '1) 向SUP-S01出示DMC同比跌5.8%(14650→13800)数据，否决4.32涨价诉求；2) 向SUP-C01书面驳回单边棉价条款；3) 向SUP-P01披露双源竞价与礼盒跌落标准',
         '压低供方锚定预期，迫使主供退出溢价区间', '若主供拒绝放弃单边/涨价前提，立即向备选发试产打样指令'],
        ['Round 2 配额竞价与Give-Get交换', '采购经理/供应链总监',
         '1) 亮出BATNA底牌(S02+S03=4.0811 / C02+C03=40748.7 / P02+储备=11.2537)；2) 落地GG-01~06条件互换(锁量/账期/预付换降价/VMI/免模)',
         '将主供价格拉入ZOPA核心区并锁定60%/65%配额与返利阶梯', '若R2结束报价仍>BATNA上限，T+5个工作日启动切线切换'],
        ['Round 3 收口锁约与风控签章', '供应链总监/法务财务',
         '1) 签署13%VAT含税年度/框协合同与对称调价附件；2) 明确VMI安全库存SLA与OTIF违约罚则；3) 对SUP-P03下发FSC整改观察函(0正式配额)',
         '完成70%/30%防垄断多源落盘，年净降本186.11万元', '未取证绝不放行主单，预留备选应急切源通道'],
    ]
    ws5.append(['谈判轮次', '审批/主导权限', '核心谈判动作与话术锚点', '阶段目标', 'BATNA触发/止损线'])
    style_header(ws5, 12, 5)
    for p in playbook:
        ws5.append(p)
    autowidth(ws5, [18, 16, 44, 34, 34, 16, 18, 16, 18, 18, 18, 16])
    wrap_all(ws5, min_row=2)
    ws5.freeze_panes = 'A3'

    # ---------- Sheet 6: 规则判例与口径说明 ----------
    ws6 = wb.create_sheet('规则判例与口径说明')
    h6 = ['类别', '编号/对象', '结论与关键数值', '规则依据与审计血缘']
    write_title(ws6, '核心规则判例、异常处理与指标口径字典', len(h6))
    ws6.append(h6)
    style_header(ws6, 2, len(h6))
    notes = [
        ['判例1-伪成本涨价揭穿', 'MAT-SIL / SUP-S01',
         'SUP-S01以铂金催化上涨为由报4.32元/套(+2.9%)，经查附件03华东DMC由14650跌至13800(-5.8%)且Should-Cost仅3.68元(卖方底线3.83元)，BATNA(S02 70%+S03 30%+0.16切换摊销)=4.0811元。R1报价超BATNA +0.2389元，强制压入ZOPA[3.83, 4.0811]并以60%配额+保留月结30天+10天VMI成交于4.00(折后3.94，净单价3.9479)。',
         'NEG-01/02/04/05；附件02/03/04'],
        ['判例2-单边条款驳回与对称联动', 'MAT-COT / SUP-C01',
         'SUP-C01报价42200元/吨且附“涨超3%全传、跌价不调”单边条款，触及NEG-05红线且超BATNA 40748.71元(+1451.29元)。通过15%季度锁棉预付+60%配额(96吨)换取其撤销单边条款，签署CC Index 3128B基准15200、±4%死区、0.65传导、±6%封顶对称公式，折后40188(净40248.28)。即便棉价+6%情景，总发票额647.78万仍低于652.80万预算上限。',
         'NEG-02/03/05；附件03/05'],
        ['判例3-未取证异常低价拦截', 'MAT-PKG / SUP-P03',
         'SUP-P03报9.85元/套看似全场最低，但1) 低于其自身Should-Cost 10.10元(毛利-2.48%<0%)；2) FSC-CoC复审至2026-03且缺可降解复检报告，触发NEG-06双红线。严禁将其纳入正式配额或BATNA锚价！MAT-PKG BATNA由已持证SUP-P02(70%)+华东合规储备厂(30%)+0.28切换摊销构成=11.2537元，正式配额为SUP-P01(65%)+SUP-P02(35%)，SUP-P03=0%。',
         'NEG-01/02/06；附件02/04/05'],
        ['判例4-破除2025单源过度集中', '全品类配额格局',
         '2025年SUP-S01(80%)/SUP-C01(75%)均超NEG-01的70%上限；2026统一调整为S01/S02/S03=60%/25%/15%、C01/C02/C03=60%/25%/15%、P01/P02/P03=65%/35%/0%，全员满足主供≤70%且已持证新准入≤30%。',
         'NEG-01；附件02/05'],
        ['口径1-净有效单价(TCO)', 'NEG-03 账期资金折现',
         'D_eff = (1 - 预付比例) × 账期天数 - 30 × 预付比例；资金差异率 = (45 - D_eff) / 360 × 4.8%；净有效单价 = 折后协议价 × (1 + 资金差异率)。',
         '附件05 NEG-03'],
        ['口径2-业务与币种边界', 'NEG-08 国内CNY口径',
         '全套数据限定2026国内包材与天然原料(CNY 13% VAT到杭州仓)，不涉及跨境USD/FOB/CIF、海运头程或智能硬件ODM二次开发权。',
         '附件05 NEG-08'],
    ]
    for n in notes:
        ws6.append(n)
    autowidth(ws6, [24, 24, 92, 26])
    wrap_all(ws6, min_row=2)
    ws6.freeze_panes = 'A3'

    wb.save(os.path.join(DEL, '2026国内包材与天然原料年度谈判策略台账.xlsx'))


def build_stats(batna_data, mat_res, sup_res, totals, gg_pkgs, cot_rows):
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026国内核心包材与天然原料年度阶梯降本与锁价谈判策略',
        base_date=BASE_DATE,
        caliber=SCOPE_NOTE,
        rules=dict(
            r_fin=R_FIN, r_hold=R_HOLD, base_pay_days=BASE_PAY_DAYS, min_margin=MIN_MARGIN,
            cap_main_share=CAP_MAIN_SHARE, cap_new_share=CAP_NEW_SHARE,
            cotton=dict(p0=COT_P0, deadband=COT_DEADBAND, weight=COT_WEIGHT, cap=COT_CAP),
            dmc=dict(p0=DMC_P0, deadband=DMC_DEADBAND, weight=DMC_WEIGHT, cap=DMC_CAP),
            paper=dict(p0=PAPER_P0, deadband=PAPER_DEADBAND),
        ),
        totals={k: round(v, 4) if 'pct' in k else round(v, 2) for k, v in totals.items()},
        materials={
            mid: {k: (round(v, 4) if isinstance(v, float) and ('unit' in k or 'pct' in k) else
                      (round(v, 2) if isinstance(v, float) else v))
                  for k, v in mr.items()}
            for mid, mr in mat_res.items()
        },
        batna={
            mid: dict(
                anchor_sup=bd['anchor_sup'],
                anchor_r1=round(bd['anchor_r1'], 2),
                seller_res=round(bd['seller_res'], 2),
                raw_weighted=round(bd['raw_weighted'], 4),
                switch_total=round(bd['switch_total'], 2),
                switch_per_unit=round(bd['switch_per_unit'], 4),
                batna_eff=round(bd['batna_eff'], 4),
                zopa_low=round(bd['zopa_low'], 2),
                zopa_high=round(bd['zopa_high'], 4),
                r1_over_batna=round(bd['r1_over_batna'], 4),
            )
            for mid, bd in batna_data.items()
        },
        suppliers={
            s['sup_id']: dict(
                mat_id=s['mat_id'],
                status=s['status'],
                cert_status=s['cert_status'],
                r1_price=round(s['r1_price'], 2),
                should_cost=round(s['should_cost'], 2),
                seller_res=round(s['seller_res'], 2),
                alloc_share=s['alloc_share'],
                alloc_qty=s['alloc_qty'],
                tgt_quote=round(s['tgt_quote'], 2),
                reb_rate=round(s['reb_rate'], 4),
                p_reb=round(s['p_reb'], 4),
                d_eff=round(s['d_eff'], 2),
                fin_factor=round(s['fin_factor'], 6),
                p_eff=round(s['p_eff'], 4),
                invoice_spend=round(s['invoice_spend'], 2),
                net_spend=round(s['net_spend'], 2),
                flags=s['flags'],
            )
            for s in sup_res
        },
        give_get={
            g['gg_id']: dict(
                mat_id=g['mat_id'],
                sup_id=g['sup_id'],
                give_cost=round(g['give_cost'], 2),
                get_price=round(g['get_price'], 2),
                get_vmi=round(g['get_vmi'], 2),
                get_other=round(g['get_other'], 2),
                get_total=round(g['get_total'], 2),
                net_gain=round(g['net_gain'], 2),
            )
            for g in gg_pkgs
        },
        give_get_totals=dict(
            give_cost=round(sum(g['give_cost'] for g in gg_pkgs), 2),
            get_total=round(sum(g['get_total'] for g in gg_pkgs), 2),
            net_gain=round(sum(g['net_gain'] for g in gg_pkgs), 2),
        ),
        cotton_scenarios={
            c['scenario']: dict(
                index_val=c['index_val'],
                pct_chg=round(c['pct_chg'], 4),
                adj_pct=round(c['adj_pct'], 4),
                adj_unit=round(c['adj_unit'], 2),
                adj_spend=round(c['adj_spend'], 2),
                diff_vs_p0=round(c['diff_vs_p0'], 2),
                unhedged_spend=round(c['unhedged_spend'], 2),
                avoided_risk=round(c['avoided_risk'], 2),
                within_budget=c['within_budget'],
            )
            for c in cot_rows
        },
    )


def main():
    batna_data = compute_batna()
    mat_res, sup_res, totals = compute_portfolio()
    generate_attachments(mat_res)
    gg_pkgs = compute_give_get(batna_data, sup_res)
    cot_rows = compute_cotton_scenarios(mat_res)
    generate_deliverable(batna_data, mat_res, sup_res, totals, gg_pkgs, cot_rows)
    stats = build_stats(batna_data, mat_res, sup_res, totals, gg_pkgs, cot_rows)

    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print('generated attachments=5 deliverables=1 stats=', sp)
    print('TOTALS:', json.dumps(stats['totals'], ensure_ascii=False))
    print('BATNA:', json.dumps(stats['batna'], ensure_ascii=False))
    print('GG_TOTALS:', json.dumps(stats['give_get_totals'], ensure_ascii=False))


if __name__ == '__main__':
    main()
