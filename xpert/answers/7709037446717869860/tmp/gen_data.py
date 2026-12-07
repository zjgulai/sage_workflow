#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037446717869860 | 配置品类资源预算（P2, meta_hit=false）
场景：2026 年度棉朵BloomBaby 集团 8 大核心品类三池资源预算配置
- 总预算：¥4,800.00 万 CNY（Pool A 备货采买池 2,610.00 万 + Pool B 营销广告池 1,500.00 万 + Pool C 新品研发认证池 690.00 万）
- 方法：分段递减边际净贡献 ROI 弹性优化（LP 唯一全局最优）vs 历史惯性比例放大方案
- 约束：BUD-01~08（三池独立封顶、单池保底/上限、前置合规认证门槛、高库龄风险上限及 25% 减值扣减、货-广联动配比 k_min/k_max 及 20% 错配扣减、战略角色倾斜）
- 敏感性：S0 基准最优、S1 预算紧缩 -10%、S2 预算扩盘 +10%、S3 流量通胀差异化冲击、S4 跨境汇率与头程海运承压
产出：attachments/ 5份 .xlsx + deliverables/ 1份多 Sheet 含公式 .xlsx + tmp/stats.json
"""
import json
import os
import sys

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from scipy.optimize import linprog

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import TITLE_FONT, autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037446717869860'
BRAND = '棉朵BloomBaby'
ENTITY = '棉朵（上海）母婴科技有限公司'
PLAN_DATE = '2025-11-25'
SNAPSHOT_DATE = '2025-10-31'

FX = {'USD': 7.10, 'EUR': 7.80, 'MXN': 0.41, 'CNY': 1.00}

POOL_NAMES = ['备货采买池', '营销广告池', '新品研发认证池']
POOL_CODES = ['Pool A', 'Pool B', 'Pool C']
POOLS_2025 = [2250.0, 1250.0, 500.0]
POOLS_2026 = [2610.0, 1500.0, 690.0]
TOTAL_2025 = sum(POOLS_2025)  # 4000.0
TOTAL_2026 = sum(POOLS_2026)  # 4800.0
INERTIA_MULT = [POOLS_2026[p] / POOLS_2025[p] for p in range(3)]  # [1.16, 1.20, 1.38]

# ============================================================
# 1. 原始业务主数据：8 大核心品类（全由 BRAND_BIBLE SKU 与渠道口径派生）
# ============================================================
CATEGORIES = [
    dict(
        cid='C01', name='出行耐用品', role='成长引擎类',
        skus='BB-1000轻便婴儿车 / BB-1100双人折叠车 / CS-200安全座椅 / MB-300新生儿提篮 / HT-01背带',
        channels_desc='Amazon US/DE/UK、Shopify独立站、北美合作店(LA-P01/NY-P01/SEA-P01)、天猫/京东、SH-S01/CD-S01',
        gm_rate=0.49, return_rate=0.042, age90_pct=0.082, inv_amt=312.0,
        growth_band='18%~25%', priority='T1核心扩张',
        a25=350.0, b25=180.0, c25=110.0,
        a25_split=(130.0, 220.0), b25_split=(75.0, 65.0, 40.0), c25_split=(45.0, 65.0),
        k_min=0.35, k_max=0.75, cert_min=140.0, risk_cap_a=9999.0,
        cert_note='欧盟ECE R129儿童安全座椅认证与北美ASTM/CPSC推车年度复检',
        channel_rev=[
            ('Amazon US', 'USD', 110.0),
            ('Shopify独立站', 'USD', 35.0),
            ('北美合作门店(LA-P01/NY-P01/SEA-P01)', 'USD', 25.0),
            ('Amazon DE/UK', 'EUR', 10.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('天猫官方旗舰店', 'CNY', 390.0),
            ('京东自营/POP', 'CNY', 214.0),
            ('线下旗舰店(SH-S01/CD-S01)', 'CNY', 110.0),
        ],
    ),
    dict(
        cid='C02', name='母婴日用耗材', role='流量现金牛',
        skus='NB-DB01日用纸尿裤 / NB-DB02夜用纸尿裤 / NB-Pull拉拉裤 / FW-80婴儿湿巾',
        channels_desc='天猫/京东、微信小程序私域、Amazon US/DE/UK、TikTok Shop US/UK、Mercado Libre MX',
        gm_rate=0.52, return_rate=0.018, age90_pct=0.054, inv_amt=285.0,
        growth_band='8%~14%', priority='T2现金流锚',
        a25=575.0, b25=290.0, c25=40.0,
        a25_split=(405.0, 170.0), b25_split=(145.0, 95.0, 50.0), c25_split=(25.0, 15.0),
        k_min=0.35, k_max=0.65, cert_min=0.0, risk_cap_a=9999.0,
        cert_note='常规材质升级与包装透气检测',
        channel_rev=[
            ('Amazon US', 'USD', 50.0),
            ('TikTok Shop US', 'USD', 30.0),
            ('Amazon DE/UK', 'EUR', 30.0),
            ('TikTok Shop UK', 'EUR', 15.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('天猫官方旗舰店', 'CNY', 1050.0),
            ('京东自营/POP', 'CNY', 760.0),
            ('微信小程序私域', 'CNY', 430.0),
        ],
    ),
    dict(
        cid='C03', name='智能喂养器具', role='利润支柱类',
        skus='BF-150/250防胀气奶瓶 / FM-02辅食料理机 / PT-03恒温水壶 / SC-250吸管杯',
        channels_desc='Amazon US/DE/UK、Shopify独立站、天猫/京东、微信小程序私域、SH-S01/CD-S01',
        gm_rate=0.52, return_rate=0.036, age90_pct=0.078, inv_amt=218.0,
        growth_band='16%~22%', priority='T1利润增长',
        a25=325.0, b25=190.0, c25=70.0,
        a25_split=(180.0, 145.0), b25_split=(80.0, 70.0, 40.0), c25_split=(42.0, 28.0),
        k_min=0.40, k_max=0.80, cert_min=0.0, risk_cap_a=9999.0,
        cert_note='食品接触级材质FDA/LFGB及小家电UL/CE安全认证',
        channel_rev=[
            ('Amazon US', 'USD', 35.0),
            ('Shopify独立站', 'USD', 15.0),
            ('Amazon DE/UK', 'EUR', 45.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('天猫官方旗舰店', 'CNY', 460.0),
            ('京东自营/POP', 'CNY', 293.0),
            ('微信小程序私域', 'CNY', 160.0),
        ],
    ),
    dict(
        cid='C04', name='婴童敏肌洗护', role='高毛利成长',
        skus='BS-300二类婴儿洗发沐浴 / CM-50护臀膏 / 敏肌舒缓润肤系列',
        channels_desc='微信小程序私域、天猫/京东、TikTok Shop US/UK、SH-S01/CD-S01',
        gm_rate=0.56, return_rate=0.022, age90_pct=0.065, inv_amt=156.0,
        growth_band='24%~32%', priority='T1高弹主攻',
        a25=200.0, b25=180.0, c25=60.0,
        a25_split=(150.0, 50.0), b25_split=(55.0, 75.0, 50.0), c25_split=(30.0, 30.0),
        k_min=0.50, k_max=0.80, cert_min=80.0, risk_cap_a=9999.0,
        cert_note='国内儿童化妆品小金盾特证功效评估与欧盟CPNP备案',
        channel_rev=[
            ('TikTok Shop US', 'USD', 20.0),
            ('Shopify独立站', 'USD', 10.0),
            ('TikTok Shop UK', 'EUR', 20.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('天猫官方旗舰店', 'CNY', 510.0),
            ('微信小程序私域', 'CNY', 440.0),
            ('京东自营/POP', 'CNY', 190.0),
            ('线下旗舰店(SH-S01/CD-S01)', 'CNY', 90.0),
        ],
    ),
    dict(
        cid='C05', name='有机棉家居床品', role='稳健均衡类',
        skus='BS-4P婴儿床品4件套 / CM-90护脊床垫 / MP-60隔尿床笠 / SW-01防惊跳睡袋 / NP-01床围',
        channels_desc='天猫/京东、Amazon US/DE/UK、Shopify独立站、SH-S01/CD-S01',
        gm_rate=0.50, return_rate=0.031, age90_pct=0.096, inv_amt=195.0,
        growth_band='10%~15%', priority='T2稳健底座',
        a25=275.0, b25=140.0, c25=40.0,
        a25_split=(165.0, 110.0), b25_split=(65.0, 45.0, 30.0), c25_split=(25.0, 15.0),
        k_min=0.35, k_max=0.70, cert_min=0.0, risk_cap_a=9999.0,
        cert_note='GOTS有机棉与OEKO-TEX Standard 100婴幼儿A类认证续期',
        channel_rev=[
            ('Amazon US', 'USD', 30.0),
            ('Shopify独立站', 'USD', 10.0),
            ('Amazon DE/UK', 'EUR', 25.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('天猫官方旗舰店', 'CNY', 380.0),
            ('京东自营/POP', 'CNY', 240.0),
            ('线下旗舰店(SH-S01/CD-S01)', 'CNY', 160.0),
        ],
    ),
    dict(
        cid='C06', name='早教感统玩具', role='季节脉冲类',
        skus='TK-100早教积木 / TK-Xmas圣诞主题积木 / SW-60婴儿感统球',
        channels_desc='Amazon US/DE/UK、TikTok Shop US、天猫/京东、北美合作店',
        gm_rate=0.49, return_rate=0.048, age90_pct=0.224, inv_amt=242.0,
        growth_band='0%~6%（控库存）', priority='T3脉冲控险',
        a25=200.0, b25=120.0, c25=50.0,
        a25_split=(90.0, 110.0), b25_split=(50.0, 45.0, 25.0), c25_split=(30.0, 20.0),
        k_min=0.35, k_max=0.75, cert_min=0.0, risk_cap_a=210.0,
        cert_note='EN71/ASTM F963玩具安全及小零件防吞咽测试',
        channel_rev=[
            ('Amazon US', 'USD', 45.0),
            ('TikTok Shop US', 'USD', 15.0),
            ('北美合作门店(LA-P01/NY-P01/SEA-P01)', 'USD', 10.0),
            ('Amazon DE/UK', 'EUR', 10.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('天猫官方旗舰店', 'CNY', 290.0),
            ('京东自营/POP', 'CNY', 214.0),
        ],
    ),
    dict(
        cid='C07', name='婴童健康监测', role='战略孵化类',
        skus='TP-02额温枪 / 智能体征贴与婴儿看护监测仪新品矩阵',
        channels_desc='Amazon US/DE/UK、Shopify独立站、京东自营、微信小程序私域',
        gm_rate=0.53, return_rate=0.029, age90_pct=0.045, inv_amt=98.0,
        growth_band='35%~45%', priority='T1孵化突破',
        a25=125.0, b25=50.0, c25=90.0,
        a25_split=(50.0, 75.0), b25_split=(20.0, 20.0, 10.0), c25_split=(40.0, 50.0),
        k_min=0.30, k_max=0.80, cert_min=150.0, risk_cap_a=9999.0,
        cert_note='国内二类医疗器械注册变更 + 欧盟CE MDR + 美国FDA 510(k)合规准入',
        channel_rev=[
            ('Amazon US', 'USD', 12.0),
            ('Shopify独立站', 'USD', 8.0),
            ('Amazon DE/UK', 'EUR', 15.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('京东自营/POP', 'CNY', 125.0),
            ('微信小程序私域', 'CNY', 75.0),
        ],
    ),
    dict(
        cid='C08', name='出行配件与季节服饰', role='效率收缩类',
        skus='BB-Rain婴儿车雨罩 / CM-Winter加厚连体睡衣NB / 季节配饰',
        channels_desc='天猫/京东清仓专区、TikTok Shop US/UK、O2O即时零售及门店搭售',
        gm_rate=0.44, return_rate=0.068, age90_pct=0.278, inv_amt=264.0,
        growth_band='-20%~-15%（压降出清）', priority='T4收缩压降',
        a25=200.0, b25=100.0, c25=40.0,
        a25_split=(130.0, 70.0), b25_split=(45.0, 35.0, 20.0), c25_split=(25.0, 15.0),
        k_min=0.25, k_max=0.60, cert_min=0.0, risk_cap_a=160.0,
        cert_note='仅保留基础纺织品GB31701质检，暂停新款开模',
        channel_rev=[
            ('Amazon US', 'USD', 20.0),
            ('TikTok Shop US', 'USD', 10.0),
            ('Amazon DE/UK', 'EUR', 15.0),
            ('Mercado Libre MX', 'MXN', 100.0),
            ('天猫官方旗舰店', 'CNY', 389.0),
            ('京东自营/POP', 'CNY', 200.0),
            ('微信小程序私域', 'CNY', 100.0),
        ],
    ),
]

CAT_IDS = [c['cid'] for c in CATEGORIES]
CAT_MAP = {c['cid']: c for c in CATEGORIES}

# 分段边际净贡献 ROI 参数表：(Floor, BP1, BP2, Cap, mROI_Base, mROI_T1, mROI_T2, mROI_T3)
TRANCHES = {
    'Pool A': {
        'C01': (320.0, 420.0, 500.0, 560.0, 0.92, 0.86, 0.68, 0.42),
        'C02': (480.0, 550.0, 630.0, 700.0, 0.78, 0.62, 0.38, 0.18),
        'C03': (280.0, 380.0, 460.0, 520.0, 0.98, 0.90, 0.72, 0.48),
        'C04': (200.0, 290.0, 350.0, 400.0, 1.05, 0.96, 0.78, 0.52),
        'C05': (240.0, 310.0, 360.0, 410.0, 0.82, 0.66, 0.54, 0.28),
        'C06': (150.0, 175.0, 195.0, 210.0, 0.74, 0.56, 0.34, 0.16),
        'C07': (120.0, 170.0, 220.0, 260.0, 0.88, 0.84, 0.64, 0.38),
        'C08': (110.0, 130.0, 145.0, 160.0, 0.55, 0.31, 0.15, 0.06),
    },
    'Pool B': {
        'C01': (160.0, 220.0, 270.0, 310.0, 1.15, 1.08, 0.82, 0.46),
        'C02': (220.0, 270.0, 320.0, 370.0, 0.85, 0.56, 0.28, 0.12),
        'C03': (160.0, 220.0, 270.0, 310.0, 1.24, 1.16, 0.88, 0.50),
        'C04': (160.0, 230.0, 280.0, 320.0, 1.40, 1.32, 1.04, 0.54),
        'C05': (110.0, 150.0, 190.0, 220.0, 0.94, 0.74, 0.62, 0.26),
        'C06': (90.0, 120.0, 145.0, 165.0, 0.88, 0.72, 0.42, 0.18),
        'C07': (50.0, 90.0, 130.0, 160.0, 1.12, 1.02, 0.76, 0.40),
        'C08': (50.0, 70.0, 90.0, 110.0, 0.60, 0.34, 0.16, 0.04),
    },
    'Pool C': {
        'C01': (140.0, 175.0, 205.0, 230.0, 1.35, 1.26, 0.96, 0.58),
        'C02': (30.0, 45.0, 60.0, 75.0, 0.72, 0.44, 0.22, 0.08),
        'C03': (60.0, 85.0, 110.0, 130.0, 1.28, 1.18, 0.88, 0.50),
        'C04': (80.0, 105.0, 130.0, 150.0, 1.45, 1.34, 1.02, 0.64),
        'C05': (35.0, 50.0, 65.0, 80.0, 0.86, 0.60, 0.38, 0.16),
        'C06': (35.0, 50.0, 65.0, 80.0, 0.80, 0.54, 0.32, 0.12),
        'C07': (150.0, 180.0, 210.0, 240.0, 1.52, 1.42, 1.12, 0.70),
        'C08': (15.0, 25.0, 35.0, 45.0, 0.45, 0.20, 0.10, 0.02),
    },
}

# 自下而上复算各品类 2025 GMV 与跨境占比
for c in CATEGORIES:
    gmv = 0.0
    cb_gmv = 0.0
    for _, cur, amt in c['channel_rev']:
        cny = round(amt * FX[cur], 2)
        gmv += cny
        if cur != 'CNY':
            cb_gmv += cny
    c['gmv25'] = round(gmv, 2)
    c['cb_gmv25'] = round(cb_gmv, 2)
    c['cross_pct'] = round(cb_gmv / gmv, 4)
    c['gp25'] = round(gmv * c['gm_rate'], 2)
    c['tot25'] = round(c['a25'] + c['b25'] + c['c25'], 2)
    c['a_in'] = round(c['a25'] * INERTIA_MULT[0], 2)
    c['b_in'] = round(c['b25'] * INERTIA_MULT[1], 2)
    c['c_in'] = round(c['c25'] * INERTIA_MULT[2], 2)
    c['tot_in'] = round(c['a_in'] + c['b_in'] + c['c_in'], 2)

assert abs(sum(c['a25'] for c in CATEGORIES) - POOLS_2025[0]) < 1e-6
assert abs(sum(c['b25'] for c in CATEGORIES) - POOLS_2025[1]) < 1e-6
assert abs(sum(c['c25'] for c in CATEGORIES) - POOLS_2025[2]) < 1e-6
assert abs(sum(c['a_in'] for c in CATEGORIES) - POOLS_2026[0]) < 1e-6
assert abs(sum(c['b_in'] for c in CATEGORIES) - POOLS_2026[1]) < 1e-6
assert abs(sum(c['c_in'] for c in CATEGORIES) - POOLS_2026[2]) < 1e-6


# ============================================================
# 2. 核心求解与复算引擎（分段边际 ROI 评价 + LP 全局优化 + 唯一性校验）
# ============================================================
def eval_tranche_alloc(x, tr):
    """给定总投入 x 与五段（Base/T1/T2/T3/OverCap）返回各段投入、毛贡献及合计。"""
    fl, b1, b2, cp, m0, m1, m2, m3 = tr
    t0 = min(x, fl)
    t1 = max(0.0, min(x, b1) - fl)
    t2 = max(0.0, min(x, b2) - b1)
    t3 = max(0.0, min(x, cp) - b2)
    t_over = max(0.0, x - cp)
    allocs = [t0, t1, t2, t3, t_over]
    mrois = [m0, m1, m2, m3, 0.0]
    contribs = [allocs[k] * mrois[k] for k in range(5)]
    return allocs, contribs, sum(contribs)


def evaluate_plan(alloc_dict, mult_a=None, mult_b=None, mult_c=None):
    """对任意 8×3 配置方案逐品类/逐池复算毛贡献、BUD-04/05/06/07 规则校验与扣减、最终净贡献。"""
    if mult_a is None:
        mult_a = [1.0] * 8
    if mult_b is None:
        mult_b = [1.0] * 8
    if mult_c is None:
        mult_c = [1.0] * 8
    mults = [mult_a, mult_b, mult_c]

    cat_rows = {}
    for i, c in enumerate(CATEGORIES):
        cid = c['cid']
        a, b, c_val = alloc_dict[cid]
        gross_pool = []
        tranche_detail = {}
        for p_idx, (pcode, val) in enumerate(zip(POOL_CODES, (a, b, c_val))):
            fl, b1, b2, cp, m0, m1, m2, m3 = TRANCHES[pcode][cid]
            adj_tr = (fl, b1, b2, cp,
                      m0 * mults[p_idx][i], m1 * mults[p_idx][i],
                      m2 * mults[p_idx][i], m3 * mults[p_idx][i])
            al, ct, g_sum = eval_tranche_alloc(val, adj_tr)
            gross_pool.append(g_sum)
            tranche_detail[pcode] = (al, ct, adj_tr)

        gross_cat = sum(gross_pool)
        # BUD-04 认证门槛
        p_bud04 = 35.0 if (c['cert_min'] > 0 and c_val < c['cert_min']) else 0.0
        # BUD-05 高库龄风险备货上限（25% 滞销跌价扣减）
        ex_a = max(0.0, a - c['risk_cap_a']) if c['risk_cap_a'] < 9999.0 else 0.0
        p_bud05 = ex_a * 0.25
        # BUD-06 货-广通道配比（超出 k_max * A 部分按 20% 扣减）
        ex_b = max(0.0, b - c['k_max'] * a)
        p_bud06 = ex_b * 0.20
        ba_ratio = b / a
        ba_ok = (c['k_min'] - 1e-6 <= ba_ratio <= c['k_max'] + 1e-6)
        tot_pen = p_bud04 + p_bud05 + p_bud06
        net_cat = gross_cat - tot_pen
        cat_rows[cid] = dict(
            a=a, b=b, c=c_val, total=a + b + c_val,
            gross_a=gross_pool[0], gross_b=gross_pool[1], gross_c=gross_pool[2],
            gross=gross_cat,
            p_bud04=p_bud04, p_bud05=p_bud05, p_bud06=p_bud06,
            pen=tot_pen, net=net_cat,
            roi=net_cat / (a + b + c_val),
            ba_ratio=ba_ratio, ba_ok=ba_ok,
            over_cap_total=sum(tranche_detail[p][0][4] for p in POOL_CODES),
            tranche_detail=tranche_detail,
        )

    tot_budget = sum(cat_rows[cid]['total'] for cid in CAT_IDS)
    pool_c_sum = sum(cat_rows[cid]['c'] for cid in CAT_IDS)
    strat_c_sum = sum(cat_rows[cid]['c'] for cid in ['C01', 'C04', 'C07'])
    strat_c_share = strat_c_sum / pool_c_sum
    c08_tot = cat_rows['C08']['total']
    c08_chg = (c08_tot - CAT_MAP['C08']['tot25']) / CAT_MAP['C08']['tot25']

    gross_total = sum(cat_rows[cid]['gross'] for cid in CAT_IDS)
    pen_total = sum(cat_rows[cid]['pen'] for cid in CAT_IDS)
    net_total = gross_total - pen_total
    return dict(
        cats=cat_rows,
        pool_sums=[sum(cat_rows[cid][k] for cid in CAT_IDS) for k in ('a', 'b', 'c')],
        total_budget=tot_budget,
        gross_total=gross_total,
        pen_bud04=sum(cat_rows[cid]['p_bud04'] for cid in CAT_IDS),
        pen_bud05=sum(cat_rows[cid]['p_bud05'] for cid in CAT_IDS),
        pen_bud06=sum(cat_rows[cid]['p_bud06'] for cid in CAT_IDS),
        pen_total=pen_total,
        net_total=net_total,
        net_roi=net_total / tot_budget,
        strat_c_sum=strat_c_sum,
        strat_c_share=strat_c_share,
        bud07a_ok=(strat_c_share >= 0.65 - 1e-6),
        c08_total=c08_tot,
        c08_yoy=c08_chg,
        bud07b_ok=(c08_tot <= CAT_MAP['C08']['tot25'] * 0.85 + 1e-6),
        over_cap_sum=sum(cat_rows[cid]['over_cap_total'] for cid in CAT_IDS),
    )


def solve_scenario(pool_caps, mult_a=None, mult_b=None, mult_c=None, check_unique=True):
    """通过线性规划求解满足 BUD-01~07 全硬约束的全球唯一最优分段配置方案。"""
    if mult_a is None:
        mult_a = [1.0] * 8
    if mult_b is None:
        mult_b = [1.0] * 8
    if mult_c is None:
        mult_c = [1.0] * 8
    mults = [mult_a, mult_b, mult_c]

    c_obj, bounds = [], []
    for p_idx, pcode in enumerate(POOL_CODES):
        for i, cid in enumerate(CAT_IDS):
            fl, b1, b2, cp, m0, m1, m2, m3 = TRANCHES[pcode][cid]
            caps = [fl, b1 - fl, b2 - b1, cp - b2]
            ms = [m * mults[p_idx][i] for m in (m0, m1, m2, m3)]
            for t in range(4):
                c_obj.append(-ms[t])
                bounds.append((fl, fl) if t == 0 else (0.0, caps[t]))

    def idx(p, i, t):
        return p * 32 + i * 4 + t

    A_eq, b_eq = [], []
    for p, cap in enumerate(pool_caps):
        row = [0.0] * 96
        for i in range(8):
            for t in range(4):
                row[idx(p, i, t)] = 1.0
        A_eq.append(row)
        b_eq.append(cap)

    A_ub, b_ub = [], []
    for i, c in enumerate(CATEGORIES):
        r_max, r_min = [0.0] * 96, [0.0] * 96
        for t in range(4):
            r_max[idx(1, i, t)] = 1.0
            r_max[idx(0, i, t)] = -c['k_max']
            r_min[idx(0, i, t)] = c['k_min']
            r_min[idx(1, i, t)] = -1.0
        A_ub.extend([r_max, r_min])
        b_ub.extend([0.0, 0.0])

    # BUD-07a: C01 + C04 + C07 in Pool C >= 65%
    rc = [0.0] * 96
    for i in (0, 3, 6):
        for t in range(4):
            rc[idx(2, i, t)] = -1.0
    A_ub.append(rc)
    b_ub.append(-0.65 * pool_caps[2])

    # BUD-07b: C08 total <= 85% of 2025 actual (289.0)
    rc8 = [0.0] * 96
    for p in range(3):
        for t in range(4):
            rc8[idx(p, 7, t)] = 1.0
    A_ub.append(rc8)
    b_ub.append(0.85 * CAT_MAP['C08']['tot25'])

    res = linprog(c_obj, A_ub=A_ub, b_ub=b_ub, A_eq=A_eq, b_eq=b_eq, bounds=bounds, method='highs')
    assert res.success, f'LP failed: {res.message}'
    opt_val = -res.fun

    alloc = {}
    for i, cid in enumerate(CAT_IDS):
        alloc[cid] = tuple(round(sum(res.x[idx(p, i, t)] for t in range(4)), 4) for p in range(3))

    non_uniq = 0
    if check_unique:
        A_ub2 = A_ub + [list(c_obj)]
        b_ub2 = b_ub + [-opt_val + 1e-7]
        for p in range(3):
            for i, cid in enumerate(CAT_IDS):
                for sgn in (1.0, -1.0):
                    ct = [0.0] * 96
                    for t in range(4):
                        ct[idx(p, i, t)] = sgn
                    r = linprog(ct, A_ub=A_ub2, b_ub=b_ub2, A_eq=A_eq, b_eq=b_eq, bounds=bounds, method='highs')
                    if abs(sgn * r.fun - alloc[cid][p]) > 1e-4:
                        non_uniq += 1
        assert non_uniq == 0, f'Non-unique LP solution detected ({non_uniq})'

    ev = evaluate_plan(alloc, mult_a, mult_b, mult_c)
    assert abs(ev['net_total'] - opt_val) < 1e-4
    assert ev['pen_total'] == 0.0 and ev['bud07a_ok'] and ev['bud07b_ok']
    return ev, alloc


# 定义基准与对比/压力情景参数（均显式落地在附件04中）
INERTIA_ALLOC = {c['cid']: (c['a_in'], c['b_in'], c['c_in']) for c in CATEGORIES}
INERTIA_EVAL = evaluate_plan(INERTIA_ALLOC)

SCENARIO_DEFS = [
    dict(
        sid='S0', name='基准最优情景',
        pools=POOLS_2026, mA=[1.0] * 8, mB=[1.0] * 8, mC=[1.0] * 8,
        rule_desc='2026总预算4,800万（2,610/1,500/690），基准边际ROI曲线与基准汇率锚',
    ),
    dict(
        sid='S1', name='预算紧缩-10%压力情景',
        pools=[2349.0, 1350.0, 621.0], mA=[1.0] * 8, mB=[1.0] * 8, mC=[1.0] * 8,
        rule_desc='三池同比例紧缩10%至4,320万（2,349/1,350/621），优先压减低mROI尾部档位，严保刚性底线',
    ),
    dict(
        sid='S2', name='预算扩盘+10%增量情景',
        pools=[2871.0, 1650.0, 759.0], mA=[1.0] * 8, mB=[1.0] * 8, mC=[1.0] * 8,
        rule_desc='三池同比例扩盘10%至5,280万（2,871/1,650/759），按未满额高弹性档位递延承接增量资金',
    ),
    dict(
        sid='S3', name='买量通胀差异化冲击情景',
        pools=POOLS_2026,
        mA=[1.0] * 8,
        mB=[0.90 if c['cid'] in ('C01', 'C03', 'C04', 'C07') else 0.70 for c in CATEGORIES],
        mC=[1.0] * 8,
        rule_desc='流量成本上升：高复购/强心智类(C01/C03/C04/C07)营销mROI×0.90，高流量依赖类(C02/C05/C06/C08)×0.70',
    ),
    dict(
        sid='S4', name='跨境汇率与头程承压情景',
        pools=POOLS_2026,
        mA=[round(1.0 - 0.45 * c['cross_pct'], 4) for c in CATEGORIES],
        mB=[1.0] * 8,
        mC=[round(1.0 - 0.30 * c['cross_pct'], 4) for c in CATEGORIES],
        rule_desc='汇率波动与海运涨价：Pool A mROI按(1-0.45×跨境占比)折减，Pool C按(1-0.30×跨境占比)折减',
    ),
]

SCENARIO_RESULTS = {}
for sc in SCENARIO_DEFS:
    ev, al = solve_scenario(sc['pools'], sc['mA'], sc['mB'], sc['mC'], check_unique=True)
    SCENARIO_RESULTS[sc['sid']] = (ev, al)

S0_EVAL, S0_ALLOC = SCENARIO_RESULTS['S0']


# ============================================================
# 3. Excel 辅助工具
# ============================================================
SUBHDR_FILL = PatternFill('solid', fgColor='EDF2FA')
TOTAL_FILL = PatternFill('solid', fgColor='F2F4F8')
TOTAL_FONT = Font(bold=True)


def write_table(wb, sheet_name, title, headers, rows, widths, num_formats=None, total_row_idx=None):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in rows:
        ws.append(r)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    if num_formats:
        for col_idx, fmt in num_formats.items():
            for row_idx in range(3, 3 + len(rows)):
                ws.cell(row=row_idx, column=col_idx).number_format = fmt
    if total_row_idx is not None:
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=total_row_idx, column=col_idx)
            c.font = TOTAL_FONT
            c.fill = TOTAL_FILL
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 4. 生成 5 份附件（全部原始输入 + 明细自下而上汇总）
# ============================================================
def generate_attachments():
    # ---------- 附件01：品类经营实绩与战略角色 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    s1_rows = []
    for c in CATEGORIES:
        s1_rows.append([
            c['cid'], c['name'], c['role'], c['skus'], c['channels_desc'],
            c['gmv25'], c['cb_gmv25'], c['cross_pct'], c['gm_rate'], c['gp25'],
            c['return_rate'], c['age90_pct'],
        ])
    tot_gmv = sum(c['gmv25'] for c in CATEGORIES)
    tot_cb = sum(c['cb_gmv25'] for c in CATEGORIES)
    tot_gp = sum(c['gp25'] for c in CATEGORIES)
    s1_rows.append([
        'TOTAL', '集团合计', '8大核心品类全口径', '全部26个核心SKU族', '全渠道矩阵',
        '=SUM(F3:F10)', '=SUM(G3:G10)', '=G11/F11', '=J11/F11', '=SUM(J3:J10)',
        '=AVERAGE(K3:K10)', '=AVERAGE(L3:L10)',
    ])
    write_table(
        wb, '2025经营实绩汇总',
        f'{BRAND} · 2025年度8大核心品类经营实绩与健康度快照（截点：{SNAPSHOT_DATE}，单位：CNY万元）',
        ['品类编码', '品类名称', '2026战略角色', '核心SKU族', '主销渠道矩阵',
         '2025预计GMV(万)', '跨境GMV(万)', '跨境营收占比', '综合毛利率', '2025毛利额(万)',
         '退货损耗率', '预测>90天库龄占比'],
        s1_rows,
        [10, 18, 14, 42, 42, 16, 14, 14, 12, 16, 12, 18],
        num_formats={6: '#,##0.00', 7: '#,##0.00', 8: '0.0%', 9: '0.0%', 10: '#,##0.00', 11: '0.0%', 12: '0.0%'},
        total_row_idx=11,
    )

    ch_rows = []
    for c in CATEGORIES:
        for ch_name, cur, amt in c['channel_rev']:
            rate = FX[cur]
            cny_val = round(amt * rate, 2)
            ch_rows.append([
                c['cid'], c['name'], ch_name, '跨境外币' if cur != 'CNY' else '国内CNY',
                cur, amt, rate, f'=F{len(ch_rows)+3}*G{len(ch_rows)+3}',
            ])
    ch_rows.append([
        'TOTAL', '全渠道折算合计', '-', '-', '-', '-', '-',
        f'=SUM(H3:H{len(ch_rows)+2})',
    ])
    write_table(
        wb, '分渠道分币种收入明细',
        f'2025年度分品类分渠道原币种收入与汇率折算明细（USD={FX["USD"]:.2f} / EUR={FX["EUR"]:.2f} / MXN={FX["MXN"]:.2f}）',
        ['品类编码', '品类名称', '销售渠道', '跨境属性', '结算币种', '原币金额(万)', '折算汇率', '折算CNY(万元)'],
        ch_rows,
        [10, 18, 32, 12, 10, 14, 12, 16],
        num_formats={6: '#,##0.00', 7: '0.00', 8: '#,##0.00'},
        total_row_idx=len(ch_rows) + 2,
    )

    role_rows = [
        [c['cid'], c['name'], c['role'], c['priority'], c['growth_band'],
         '是' if c['cid'] in ('C01', 'C04', 'C07') else '否',
         '是' if c['age90_pct'] > 0.15 else '否',
         c['cert_note']]
        for c in CATEGORIES
    ]
    write_table(
        wb, '战略角色与2026增速带',
        '2026年度品类战略角色定位、增速带与合规认证重点',
        ['品类编码', '品类名称', '战略角色', '资源优先级', '2026目标GMV增速带',
         '是否Pool C战略倾斜对象', '是否触发>15%高库龄红线', '2026研发与认证重点'],
        role_rows,
        [10, 18, 14, 14, 18, 22, 22, 48],
    )
    wb.save(os.path.join(ATT, '附件01_品类经营实绩与战略角色.xlsx'))

    # ---------- 附件02：历史资源消耗与惯性基线 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    h_rows = []
    for i, c in enumerate(CATEGORIES):
        r = i + 3
        h_rows.append([
            c['cid'], c['name'], c['role'],
            c['a25_split'][0], c['a25_split'][1], f'=D{r}+E{r}',
            c['b25_split'][0], c['b25_split'][1], c['b25_split'][2], f'=SUM(G{r}:I{r})',
            c['c25_split'][0], c['c25_split'][1], f'=K{r}+L{r}',
            f'=F{r}+J{r}+M{r}',
        ])
    h_rows.append([
        'TOTAL', '集团合计', '2025实耗总盘',
        '=SUM(D3:D10)', '=SUM(E3:E10)', '=SUM(F3:F10)',
        '=SUM(G3:G10)', '=SUM(H3:H10)', '=SUM(I3:I10)', '=SUM(J3:J10)',
        '=SUM(K3:K10)', '=SUM(L3:L10)', '=SUM(M3:M10)', '=SUM(N3:N10)',
    ])
    write_table(
        wb, '2025三池实耗明细',
        f'{BRAND} · 2025年度8大品类三池资源实耗明细（总额 ¥4,000.00 万 CNY）',
        ['品类编码', '品类名称', '战略角色',
         '备货_国内采买', '备货_跨境头程', '2025备货池合计',
         '营销_站内广告', '营销_社媒投流', '营销_达人种草', '2025营销池合计',
         '研发_开模与研发', '研发_合规认证', '2025研发认证池合计', '2025三池总消耗'],
        h_rows,
        [10, 18, 14, 14, 14, 16, 14, 14, 14, 16, 16, 14, 18, 18],
        num_formats={k: '#,##0.00' for k in range(4, 15)},
        total_row_idx=11,
    )

    in_rows = []
    for i, c in enumerate(CATEGORIES):
        r = i + 3
        in_rows.append([
            c['cid'], c['name'],
            c['a25'], round(c['a25'] / POOLS_2025[0], 6), f'=ROUND(C{r}*{INERTIA_MULT[0]:.2f},2)',
            c['b25'], round(c['b25'] / POOLS_2025[1], 6), f'=ROUND(F{r}*{INERTIA_MULT[1]:.2f},2)',
            c['c25'], round(c['c25'] / POOLS_2025[2], 6), f'=ROUND(I{r}*{INERTIA_MULT[2]:.2f},2)',
            f'=E{r}+H{r}+K{r}', f'=L{r}/$L$11',
        ])
    in_rows.append([
        'TOTAL', '2026集团总盘',
        '=SUM(C3:C10)', '=SUM(D3:D10)', '=SUM(E3:E10)',
        '=SUM(F3:F10)', '=SUM(G3:G10)', '=SUM(H3:H10)',
        '=SUM(I3:I10)', '=SUM(J3:J10)', '=SUM(K3:K10)',
        '=SUM(L3:L10)', '=SUM(M3:M10)',
    ])
    write_table(
        wb, '2026总预算与惯性方案',
        '2026年度三池总预算批复（¥4,800.00万）与历史惯性等比放大基准方案',
        ['品类编码', '品类名称',
         '2025备货', '2025备货占比', '2026惯性备货(×1.16)',
         '2025营销', '2025营销占比', '2026惯性营销(×1.20)',
         '2025研发认证', '2025研发占比', '2026惯性研发(×1.38)',
         '2026惯性总预算', '2026惯性占总预算比'],
        in_rows,
        [10, 18, 12, 12, 20, 12, 12, 20, 12, 12, 20, 16, 18],
        num_formats={3: '#,##0.00', 4: '0.00%', 5: '#,##0.00',
                     6: '#,##0.00', 7: '0.00%', 8: '#,##0.00',
                     9: '#,##0.00', 10: '0.00%', 11: '#,##0.00',
                     12: '#,##0.00', 13: '0.00%'},
        total_row_idx=11,
    )

    pool_rows = [
        ['Pool A', '备货采买池', 2250.0, 2610.0, '=D3-C3', '=(D3-C3)/C3', '2025实耗占比×1.16放大', '含国内采购与跨境头程，高库龄品类受BUD-05上限封顶'],
        ['Pool B', '营销广告池', 1250.0, 1500.0, '=D4-C4', '=(D4-C4)/C4', '2025实耗占比×1.20放大', '含站内PPC、内容种草与达人佣金，受BUD-06货-广配比约束'],
        ['Pool C', '新品研发认证池', 500.0, 690.0, '=D5-C5', '=(D5-C5)/C5', '2025实耗占比×1.38放大', '含开模/FDA/CE/R129/二类械认证，受BUD-04前置门槛与BUD-07倾斜约束'],
        ['TOTAL', '三池总预算', '=SUM(C3:C5)', '=SUM(D3:D5)', '=D6-C6', '=(D6-C6)/C6', '三池独立核算', '严格控制总预算硬封顶4,800.00万元，不得跨池挪用'],
    ]
    write_table(
        wb, '三池额度批复说明',
        '2026年度集团三池预算批复总额与池级增长率',
        ['池编码', '资源池名称', '2025实耗(万)', '2026批复(万)', '同比增量(万)', '同比增幅', '惯性放大倍数', '池级管控说明'],
        pool_rows,
        [10, 16, 14, 14, 14, 12, 22, 56],
        num_formats={3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00', 6: '0.00%'},
        total_row_idx=6,
    )
    wb.save(os.path.join(ATT, '附件02_历史资源消耗与惯性基线.xlsx'))

    # ---------- 附件03：边际ROI弹性曲线与分档收益表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    tr_rows = []
    tier_labels = ['Base保底档', 'Tier1高弹性档', 'Tier2中弹性档', 'Tier3尾档']
    for pcode, pname in zip(POOL_CODES, POOL_NAMES):
        for c in CATEGORIES:
            cid = c['cid']
            fl, b1, b2, cp, m0, m1, m2, m3 = TRANCHES[pcode][cid]
            bounds = [(0.0, fl), (fl, b1), (b1, b2), (b2, cp)]
            mrois = [m0, m1, m2, m3]
            for k in range(4):
                r = len(tr_rows) + 3
                lo, hi = bounds[k]
                tr_rows.append([
                    cid, c['name'], pcode, pname, tier_labels[k],
                    lo, hi, f'=G{r}-F{r}', mrois[k],
                    f'=H{r}*I{r}',
                    '刚性必保档' if k == 0 else ('核心增量弹性档' if k == 1 else ('次优均衡档' if k == 2 else '边际递减尾档')),
                ])
    write_table(
        wb, '三池边际ROI阶梯表',
        '2026年度8大品类×3大资源池分段递减边际净贡献ROI曲线（共24组×4档=96档）',
        ['品类编码', '品类名称', '池编码', '资源池', '档位名称',
         '档位下限(万)', '档位上限(万)', '档位容量(万)', '边际净贡献ROI(mROI)',
         '满档毛净贡献(万)', '档位说明'],
        tr_rows,
        [10, 18, 10, 16, 16, 14, 14, 14, 20, 18, 20],
        num_formats={6: '#,##0.00', 7: '#,##0.00', 8: '#,##0.00', 9: '0.00', 10: '#,##0.00'},
    )

    exp_rows = [
        ['Pool A 备货采买池', 'mROI = (品类综合加价倍率×售罄率×毛利净留存 - 履约仓储损耗) ÷ 采买成本',
         '在[0, Floor]刚性周转期内售罄率最高(96%+)，随后每扩档受尾货折价及FBA仓储占用费递增影响，mROI呈阶梯递减；超出BUD-05风险上限部分另扣25%跌价损失。'],
        ['Pool B 营销广告池', 'mROI = 品类边际广告ROAS × 净贡献毛利率 - 1.00',
         '已扣除广告费自身支出及履约变动成本：如C04敏肌洗护Tier1高弹性档ROAS约4.14×56%-1=1.32，而C02纸尿裤Tier3流量饱和档ROAS仅2.15×52%-1=0.12。'],
        ['Pool C 新品研发认证池', 'mROI = 年度化风险调整后增量毛利净现值 ÷ 研发及认证预算投入',
         '对C01(R129/ASTM)、C04(小金盾/CPNP)、C07(二类械/CE/FDA)前置准入认证赋予最高年度归属乘数(1.34~1.52)；C08仅维持基础质检，尾档mROI降至0.02。'],
        ['超上限溢出(OverCap)', '超出各池市场容量上限Cap部分 mROI = 0.00（无效冗余）',
         '当机械放大（如历史惯性方案）将预算推高至Cap之外时，超限资金无法转化为有效产出，计为0.00边际收益。'],
    ]
    write_table(
        wb, '边际弹性参数推导口径',
        '全口径边际净贡献系数（mROI）统一定义与跨池可比口径',
        ['资源池', '边际净贡献ROI公式', '业务机理与递减依据'],
        exp_rows,
        [22, 62, 78],
    )
    wb.save(os.path.join(ATT, '附件03_边际ROI弹性曲线与分档收益表.xlsx'))

    # ---------- 附件04：通道容量与风险约束底表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    fc_rows = []
    for c in CATEGORIES:
        cid = c['cid']
        fa, _, _, ca = TRANCHES['Pool A'][cid][:4]
        fb, _, _, cb = TRANCHES['Pool B'][cid][:4]
        fc, _, _, cc = TRANCHES['Pool C'][cid][:4]
        fc_rows.append([
            cid, c['name'], c['role'],
            fa, ca, fb, cb, fc, cc,
            f'=D{len(fc_rows)+3}+F{len(fc_rows)+3}+H{len(fc_rows)+3}',
            f'=E{len(fc_rows)+3}+G{len(fc_rows)+3}+I{len(fc_rows)+3}',
        ])
    fc_rows.append([
        'TOTAL', '集团约束边界合计', 'S1可用空间/S2承载容量校验',
        '=SUM(D3:D10)', '=SUM(E3:E10)', '=SUM(F3:F10)', '=SUM(G3:G10)',
        '=SUM(H3:H10)', '=SUM(I3:I10)', '=SUM(J3:J10)', '=SUM(K3:K10)',
    ])
    write_table(
        wb, '三池保底与上限参数表',
        '各品类三池刚性保底(Floor)与容量/风控上限(Cap)底表（单位：CNY万元）',
        ['品类编码', '品类名称', '战略角色',
         'Pool A保底', 'Pool A上限', 'Pool B保底', 'Pool B上限',
         'Pool C保底', 'Pool C上限', '品类最低保底合计', '品类上限合计'],
        fc_rows,
        [10, 18, 14, 12, 12, 12, 12, 12, 12, 18, 16],
        num_formats={k: '#,##0.00' for k in range(4, 12)},
        total_row_idx=11,
    )

    ch_thr_rows = [
        [c['cid'], c['name'], c['cert_min'], c['k_min'], c['k_max'],
         '是' if c['cid'] in ('C01', 'C04', 'C07') else '否',
         round(c['tot25'] * 0.85, 2) if c['cid'] == 'C08' else '无压降上限',
         c['cert_note']]
        for c in CATEGORIES
    ]
    write_table(
        wb, '合规认证与通道联动门槛',
        'BUD-04前置认证门槛、BUD-06货-广通道配比边界与BUD-07战略纪律参数',
        ['品类编码', '品类名称', 'Pool C认证最低门槛(万)', '货广配比下限k_min', '货广配比上限k_max',
         '计入Pool C≥65%战略倾斜', '总预算强制上限(BUD-07)', '合规认证与通道依据'],
        ch_thr_rows,
        [10, 18, 22, 18, 18, 22, 22, 48],
        num_formats={3: '#,##0.00', 4: '0.00', 5: '0.00'},
    )

    inv_rows = [
        [c['cid'], c['name'], c['inv_amt'], c['age90_pct'], c['return_rate'],
         '高风险(>15%红线)' if c['age90_pct'] > 0.15 else '正常(<15%)',
         c['risk_cap_a'] if c['risk_cap_a'] < 9999 else '按市场容量Cap',
         0.25 if c['risk_cap_a'] < 9999 else 0.0]
        for c in CATEGORIES
    ]
    write_table(
        wb, '库龄与退货风险台账',
        f'库存库龄风险快照（{SNAPSHOT_DATE}）与BUD-05备货风险封顶清单',
        ['品类编码', '品类名称', '期末库存成本(万)', '预测>90天库龄占比', '2025退货损耗率',
         '库龄风险等级', 'Pool A风险封顶(万)', '超限减值扣减率'],
        inv_rows,
        [10, 18, 18, 18, 16, 18, 20, 16],
        num_formats={3: '#,##0.00', 4: '0.0%', 5: '0.0%', 8: '0.0%'},
    )

    sc_rows = [
        [sc['sid'], sc['name'], sc['pools'][0], sc['pools'][1], sc['pools'][2],
         sum(sc['pools']), sc['rule_desc']]
        for sc in SCENARIO_DEFS
    ]
    write_table(
        wb, '敏感性压力情景参数表',
        '2026预算敏感性与压力测试情景参数定义（S0~S4）',
        ['情景编号', '情景名称', 'Pool A额度(万)', 'Pool B额度(万)', 'Pool C额度(万)', '集团总预算(万)', '参数冲击与重算规则'],
        sc_rows,
        [10, 24, 14, 14, 14, 16, 68],
        num_formats={3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00'},
    )
    wb.save(os.path.join(ATT, '附件04_通道容量与风险约束底表.xlsx'))

    # ---------- 附件05：预算配置规则与约束口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    bud_rules = [
        ['BUD-01', '三池独立与总额封顶',
         '2026集团年度总预算严格锁定¥4,800.00万CNY，下设Pool A备货采买池2,610.00万、Pool B营销广告池1,500.00万、Pool C新品研发认证池690.00万；三池独立核算、严禁跨池挪用。',
         '硬约束：∑A=2610, ∑B=1500, ∑C=690'],
        ['BUD-02', '分段边际ROI弹性模型',
         '每个(品类,池)预算拆分为Base保底档[0,Floor]、Tier1、Tier2、Tier3及超限溢出档OverCap(mROI=0)。各档实际投入×对应mROI之和为毛边际净贡献收益；扣减硬规则违约扣减后得最终净贡献收益；综合净ROI=最终净贡献÷总预算。',
         '按分段线性凹函数精确加总'],
        ['BUD-03', '保底优先与边际均衡原则',
         '优化方案须先满足全部品类的三池刚性Floor底线，再在池总额、容量Cap及跨池约束内求全局净贡献最大化（满足KKT边际均衡条件）。',
         '全局最优唯一解'],
        ['BUD-04', '新品研发认证前置门槛',
         '强合规类目C01出行耐用品(≥140万)、C04婴童敏肌洗护(≥80万)、C07婴童健康监测(≥150万)在Pool C必须达到认证最低门槛Cert_Min；任一方案未达标触发¥35.00万/类目的合规准入延期扣减。',
         '未达标扣减=35.00万/项'],
        ['BUD-05', '高库龄风险上限约束',
         '2025年末预测>90天库龄占比超过15.0%警戒线的品类（C06早教感统玩具22.4%、C08出行配件与季节服饰27.8%），其2026 Pool A分别硬封顶于210.00万与160.00万；超出部分按25%计提滞销清货减值扣减。',
         '超限扣减=超额×25%'],
        ['BUD-06', '货-广通道联动配比约束',
         '为防范无货空投或囤货缺流，各品类B(c)/A(c)须处于[k_min(c), k_max(c)]通道区间内；若某方案出现B(c)>k_max(c)×A(c)，超出备货承接上限的广告额按20%计提无效空耗与断货客诉扣减。',
         '超配扣减=超额×20%'],
        ['BUD-07', '战略角色倾斜与收缩纪律',
         '7a) 成长引擎/高毛利成长/战略孵化类(C01+C04+C07)合计占Pool C比例须≥65.0%（≥448.50万）；7b) 效率收缩类(C08)三池总预算较2025年实耗(340.00万)须压降≥15.0%（≤289.00万）。',
         '战略资源纪律硬门禁'],
        ['BUD-08', '惯性基准与敏感性测试口径',
         '历史惯性方案按2025各品类在三池实耗占比等比例放大（Pool A×1.16、Pool B×1.20、Pool C×1.38），在完全相同的曲线与BUD-04~06规则下评估；敏感性测试按附件04 S0~S4参数重算全局最优配置。',
         '零隐藏参数统一对照'],
    ]
    write_table(
        wb, '配置规则总表',
        '棉朵BloomBaby 2026品类预算配置规则与决策口径（BUD-01~08）',
        ['规则编号', '规则名称', '规则正文与计算口径', '校验/处罚标准'],
        bud_rules,
        [12, 24, 96, 30],
    )

    fx_rows = [
        ['USD/CNY', 7.10, 'Amazon US / Shopify独立站 / TikTok Shop US / 北美合作店(LA-P01/NY-P01/SEA-P01)', '统一汇率锚'],
        ['EUR/CNY', 7.80, 'Amazon DE / Amazon UK / TikTok Shop UK', '统一汇率锚'],
        ['MXN/CNY', 0.41, 'Mercado Libre MX（墨西哥站点）', '统一汇率锚'],
        ['CNY/CNY', 1.00, '天猫官方旗舰店 / 京东自营POP / 微信小程序私域 / 线下直营(SH-S01/CD-S01)', '集团报表本位币'],
    ]
    write_table(
        wb, '汇率与渠道口径',
        '集团全渠道币种折算与实体映射口径',
        ['币种对', '汇率锚', '覆盖渠道与合作门店', '口径说明'],
        fx_rows,
        [12, 10, 74, 24],
        num_formats={2: '0.00'},
    )

    dict_rows = [
        ['执行摘要', '是', '集团级总预算、三池配置、净贡献收益、综合净ROI、违约扣减与战略倾斜对比'],
        ['预算配置总表', '是', '8大品类×三池（2025实耗/2026惯性/2026优化）配置明细、毛贡献、扣减与最终净贡献'],
        ['分段边际ROI明细', '是', '24组×5段=120行（含OverCap溢出档）投入与贡献逐档核算，严格加总至总预算与总毛贡献'],
        ['约束校验与风险台账', '是', '逐品类BUD-04/05/06/07与集团级门禁动态公式校验（优化0违约 vs 惯性违约明细）'],
        ['敏感性与压力测试', '是', 'S0~S4五情景总指标对比与8品类跨情景调剂矩阵'],
        ['执行排期与口径说明', '是', 'Q1~Q4分季度释放节奏、阶段门禁与全套公式数据血缘'],
    ]
    write_table(
        wb, '交付物审计字段字典',
        '《2026品类三池资源预算配置与ROI测算台账.xlsx》结构与公式审计标准',
        ['工作表名称', '是否必填', '核心内容与公式链接要求'],
        dict_rows,
        [24, 12, 92],
    )
    wb.save(os.path.join(ATT, '附件05_预算配置规则与约束口径.xlsx'))


# ============================================================
# 5. 生成多 Sheet 含真实 Excel 公式的交付物工作簿
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 先按顺序创建全部 6 个 sheet，以便公式跨表引用精准无误
    ws_exec = wb.create_sheet('执行摘要')
    ws_main = wb.create_sheet('预算配置总表')
    ws_tr = wb.create_sheet('分段边际ROI明细')
    ws_chk = wb.create_sheet('约束校验与风险台账')
    ws_sen = wb.create_sheet('敏感性与压力测试')
    ws_cal = wb.create_sheet('执行排期与口径说明')

    # ----------------------------------------------------------
    # Sheet 2: 预算配置总表 (先定坐标映射!)
    # ----------------------------------------------------------
    # Cols (1..25):
    # 1:A 品类编码, 2:B 品类名称, 3:C 战略角色
    # 4:D 2025备货, 5:E 2025营销, 6:F 2025研发, 7:G 2025合计
    # 8:H 惯性备货, 9:I 惯性营销, 10:J 惯性研发, 11:K 惯性合计
    # 12:L 惯性毛贡献, 13:M 惯性规则扣减, 14:N 惯性最终净贡献
    # 15:O 优化备货, 16:P 优化营销, 17:Q 优化研发, 18:R 优化合计
    # 19:S 优化毛贡献, 20:T 优化规则扣减, 21:U 优化最终净贡献
    # 22:V 预算调剂差额, 23:W 优化同比2025, 24:X 净贡献增量, 25:Y 优化综合净ROI
    main_headers = [
        '品类编码', '品类名称', '战略角色',
        '2025备货', '2025营销', '2025研发认证', '2025合计',
        '惯性_备货池', '惯性_营销池', '惯性_研发认证池', '惯性_合计',
        '惯性_毛边际贡献', '惯性_规则扣减', '惯性_最终净贡献',
        '优化_备货池', '优化_营销池', '优化_研发认证池', '优化_合计',
        '优化_毛边际贡献', '优化_规则扣减', '优化_最终净贡献',
        '调剂差额(优-惯)', '优化较2025增幅', '净贡献增量(优-惯)', '优化综合净ROI',
    ]
    write_title(ws_main, f'{BRAND} · 2026年度8大核心品类三池预算配置总表（CNY万元）', len(main_headers))
    ws_main.append(main_headers)
    style_header(ws_main, 2, len(main_headers))

    for i, c in enumerate(CATEGORIES):
        r = i + 3
        cid = c['cid']
        opt_a, opt_b, opt_c = S0_ALLOC[cid]
        ws_main.append([
            cid, c['name'], c['role'],
            c['a25'], c['b25'], c['c25'], f'=SUM(D{r}:F{r})',
            c['a_in'], c['b_in'], c['c_in'], f'=SUM(H{r}:J{r})',
            f'=SUMIFS(分段边际ROI明细!$K$3:$K$122,分段边际ROI明细!$A$3:$A$122,A{r})',
            f'=约束校验与风险台账!M{r}',
            f'=L{r}-M{r}',
            opt_a, opt_b, opt_c, f'=SUM(O{r}:Q{r})',
            f'=SUMIFS(分段边际ROI明细!$N$3:$N$122,分段边际ROI明细!$A$3:$A$122,A{r})',
            f'=约束校验与风险台账!N{r}',
            f'=S{r}-T{r}',
            f'=R{r}-K{r}',
            f'=(R{r}-G{r})/G{r}',
            f'=U{r}-N{r}',
            f'=U{r}/R{r}',
        ])
    # Row 11: 合计
    ws_main.append([
        'TOTAL', '集团合计', '三池硬封顶=4,800.00万',
        '=SUM(D3:D10)', '=SUM(E3:E10)', '=SUM(F3:F10)', '=SUM(G3:G10)',
        '=SUM(H3:H10)', '=SUM(I3:I10)', '=SUM(J3:J10)', '=SUM(K3:K10)',
        '=SUM(L3:L10)', '=SUM(M3:M10)', '=SUM(N3:N10)',
        '=SUM(O3:O10)', '=SUM(P3:P10)', '=SUM(Q3:Q10)', '=SUM(R3:R10)',
        '=SUM(S3:S10)', '=SUM(T3:T10)', '=SUM(U3:U10)',
        '=R11-K11', '=(R11-G11)/G11', '=U11-N11', '=U11/R11',
    ])
    autowidth(ws_main, [10, 18, 14] + [14] * 22)
    wrap_all(ws_main, min_row=2)
    for col in range(4, 26):
        fmt = '0.0%' if col == 23 else ('0.0000' if col == 25 else '#,##0.00')
        for rr in range(3, 12):
            ws_main.cell(row=rr, column=col).number_format = fmt
    for col in range(1, 26):
        ws_main.cell(row=11, column=col).font = TOTAL_FONT
        ws_main.cell(row=11, column=col).fill = TOTAL_FILL
    ws_main.freeze_panes = 'D3'

    # ----------------------------------------------------------
    # Sheet 3: 分段边际ROI明细 (24 × 5 = 120 行, Rows 3..122, Total Row 123)
    # ----------------------------------------------------------
    tr_headers = [
        '品类编码', '品类名称', '资源池', '档位',
        '档位下限(万)', '档位上限(万)', '档位容量(万)', '边际净贡献ROI',
        '惯性_池配额', '惯性_本档投入', '惯性_本档毛贡献',
        '优化_池配额', '优化_本档投入', '优化_本档毛贡献',
        '优化档位入围状态',
    ]
    write_title(ws_tr, '分段递减边际净贡献ROI明细核算表（24组×5档=120行，含OverCap超限溢出档）', len(tr_headers))
    ws_tr.append(tr_headers)
    style_header(ws_tr, 2, len(tr_headers))

    pool_col_in = {'Pool A': 'H', 'Pool B': 'I', 'Pool C': 'J'}
    pool_col_opt = {'Pool A': 'O', 'Pool B': 'P', 'Pool C': 'Q'}
    tier_names = ['Base保底档', 'Tier1高弹性档', 'Tier2中弹性档', 'Tier3尾档', 'OverCap超上限溢出档']

    curr_row = 3
    for pcode, pname in zip(POOL_CODES, POOL_NAMES):
        for i, c in enumerate(CATEGORIES):
            cid = c['cid']
            cat_main_row = i + 3
            fl, b1, b2, cp, m0, m1, m2, m3 = TRANCHES[pcode][cid]
            bounds = [(0.0, fl), (fl, b1), (b1, b2), (b2, cp), (cp, 9999.0)]
            mrois = [m0, m1, m2, m3, 0.0]
            for k in range(5):
                lo, hi = bounds[k]
                in_ref = f'=预算配置总表!${pool_col_in[pcode]}${cat_main_row}'
                opt_ref = f'=预算配置总表!${pool_col_opt[pcode]}${cat_main_row}'
                ws_tr.append([
                    cid, c['name'], pname, tier_names[k],
                    lo, hi, f'=F{curr_row}-E{curr_row}', mrois[k],
                    in_ref,
                    f'=MAX(0,MIN(G{curr_row},I{curr_row}-E{curr_row}))',
                    f'=J{curr_row}*H{curr_row}',
                    opt_ref,
                    f'=MAX(0,MIN(G{curr_row},L{curr_row}-E{curr_row}))',
                    f'=M{curr_row}*H{curr_row}',
                    f'=IF(M{curr_row}=0,"未动用",IF(D{curr_row}="OverCap超上限溢出档","超限无效",IF(M{curr_row}<G{curr_row}-0.001,"边际均衡截断","满额配置")))',
                ])
                curr_row += 1
    assert curr_row == 123
    ws_tr.append([
        'TOTAL', '全三池120档合计', '-', '-', '-', '-', '-', '-', '-',
        '=SUM(J3:J122)', '=SUM(K3:K122)', '-',
        '=SUM(M3:M122)', '=SUM(N3:N122)', '投入严格加总=4,800.00万',
    ])
    autowidth(ws_tr, [10, 18, 16, 20, 14, 14, 14, 15, 14, 15, 16, 14, 15, 16, 18])
    wrap_all(ws_tr, min_row=2)
    for col in [5, 6, 7, 9, 10, 11, 12, 13, 14]:
        for rr in range(3, 124):
            ws_tr.cell(row=rr, column=col).number_format = '#,##0.00'
    for rr in range(3, 123):
        ws_tr.cell(row=rr, column=8).number_format = '0.00'
    for col in range(1, 16):
        ws_tr.cell(row=123, column=col).font = TOTAL_FONT
        ws_tr.cell(row=123, column=col).fill = TOTAL_FILL
    ws_tr.freeze_panes = 'E3'

    # ----------------------------------------------------------
    # Sheet 4: 约束校验与风险台账
    # ----------------------------------------------------------
    chk_headers = [
        '品类编码', '品类名称', '预测>90天库龄占比', 'Pool A风险上限',
        'Pool C认证门槛', '货广上限k_max', '货广下限k_min',
        '惯性_BUD04认证扣减', '惯性_BUD05库龄扣减', '惯性_BUD06错配扣减',
        '惯性_B/A配比', '惯性_合规状态', '惯性_扣减合计',
        '优化_扣减合计', '优化_B/A配比', '优化_货广判定', '优化_全规则状态',
    ]
    write_title(ws_chk, 'BUD-01~07 硬约束校验与风控扣减审计台账（公式动态判定）', len(chk_headers))
    ws_chk.append(chk_headers)
    style_header(ws_chk, 2, len(chk_headers))

    for i, c in enumerate(CATEGORIES):
        r = i + 3
        ws_chk.append([
            c['cid'], c['name'], c['age90_pct'], c['risk_cap_a'],
            c['cert_min'], c['k_max'], c['k_min'],
            f'=IF(E{r}>0,IF(预算配置总表!J{r}<E{r},35,0),0)',
            f'=IF(D{r}<9999,MAX(0,预算配置总表!H{r}-D{r})*0.25,0)',
            f'=MAX(0,预算配置总表!I{r}-F{r}*预算配置总表!H{r})*0.20',
            f'=预算配置总表!I{r}/预算配置总表!H{r}',
            f'=IF(M{r}>0,"违约","合规")',
            f'=H{r}+I{r}+J{r}',
            f'=IF(E{r}>0,IF(预算配置总表!Q{r}<E{r},35,0),0)+IF(D{r}<9999,MAX(0,预算配置总表!O{r}-D{r})*0.25,0)+MAX(0,预算配置总表!P{r}-F{r}*预算配置总表!O{r})*0.20',
            f'=预算配置总表!P{r}/预算配置总表!O{r}',
            f'=IF(AND(O{r}>=G{r}-0.0001,O{r}<=F{r}+0.0001),"合规","超限")',
            f'=IF(AND(N{r}=0,P{r}="合规"),"全部合规","存在违约")',
        ])
    ws_chk.append([
        'TOTAL', '品类硬规则扣减合计', '=AVERAGE(C3:C10)', '-', '-', '-', '-',
        '=SUM(H3:H10)', '=SUM(I3:I10)', '=SUM(J3:J10)', '-',
        '=COUNTIF(L3:L10,"违约")&"项违约"', '=SUM(M3:M10)',
        '=SUM(N3:N10)', '-', '=COUNTIF(P3:P10,"合规")&"/8合规"',
        '=IF(N11=0,"8/8全部合规","存在违约")',
    ])
    # 集团级门禁校验副表 (Row 13 Header, Rows 14..20)
    ws_chk.append([])
    ws_chk.cell(row=13, column=1, value='集团级预算与战略纪律门禁校验（BUD-01 / BUD-07）').font = TITLE_FONT
    ws_chk.append(['规则编号', '检验项', '目标/红线标准', '历史惯性方案实际值', '惯性判定', '弹性优化方案实际值', '优化判定'])
    style_header(ws_chk, 14, 7)
    gate_rows = [
        ['BUD-01a', 'Pool A 备货采买池总额', 2610.0, '=预算配置总表!H11', '=IF(ABS(D15-C15)<0.01,"合规","超限")', '=预算配置总表!O11', '=IF(ABS(F15-C15)<0.01,"合规","超限")'],
        ['BUD-01b', 'Pool B 营销广告池总额', 1500.0, '=预算配置总表!I11', '=IF(ABS(D16-C16)<0.01,"合规","超限")', '=预算配置总表!P11', '=IF(ABS(F16-C16)<0.01,"合规","超限")'],
        ['BUD-01c', 'Pool C 新品研发认证池总额', 690.0, '=预算配置总表!J11', '=IF(ABS(D17-C17)<0.01,"合规","超限")', '=预算配置总表!Q11', '=IF(ABS(F17-C17)<0.01,"合规","超限")'],
        ['BUD-01d', '集团三池总预算封顶', 4800.0, '=预算配置总表!K11', '=IF(ABS(D18-C18)<0.01,"合规","超限")', '=预算配置总表!R11', '=IF(ABS(F18-C18)<0.01,"合规","超限")'],
        ['BUD-07a', 'C01+C04+C07占Pool C比重(≥65%)', 0.65, '=(预算配置总表!J3+预算配置总表!J6+预算配置总表!J9)/预算配置总表!J11', '=IF(D19>=C19-0.0001,"合规","违约")', '=(预算配置总表!Q3+预算配置总表!Q6+预算配置总表!Q9)/预算配置总表!Q11', '=IF(F19>=C19-0.0001,"合规","违约")'],
        ['BUD-07b', '效率收缩类C08总预算上限(≤289万,压降≥15%)', 289.0, '=预算配置总表!K10', '=IF(D20<=C20+0.01,"合规","违约")', '=预算配置总表!R10', '=IF(F20<=C20+0.01,"合规","违约")'],
    ]
    for gr in gate_rows:
        ws_chk.append(gr)
    autowidth(ws_chk, [10, 22, 16, 16, 16, 14, 14, 18, 18, 18, 14, 14, 16, 16, 14, 16, 16])
    wrap_all(ws_chk, min_row=2)
    for col in [4, 5, 8, 9, 10, 13, 14]:
        for rr in range(3, 12):
            ws_chk.cell(row=rr, column=col).number_format = '#,##0.00'
    for col in [3, 6, 7, 11, 15]:
        for rr in range(3, 12):
            ws_chk.cell(row=rr, column=col).number_format = '0.0%' if col == 3 else '0.000'
    for col in range(1, 18):
        ws_chk.cell(row=11, column=col).font = TOTAL_FONT
        ws_chk.cell(row=11, column=col).fill = TOTAL_FILL
    for rr in [15, 16, 17, 18, 20]:
        for cc in [3, 4, 6]:
            ws_chk.cell(row=rr, column=cc).number_format = '#,##0.00'
    for cc in [3, 4, 6]:
        ws_chk.cell(row=19, column=cc).number_format = '0.0%'

    # ----------------------------------------------------------
    # Sheet 5: 敏感性与压力测试 (S0~S4)
    # ----------------------------------------------------------
    sen_headers = [
        '情景编号', '情景名称', 'Pool A(万)', 'Pool B(万)', 'Pool C(万)',
        '集团总预算(万)', '最终净贡献(万)', '综合净ROI',
        '较S0净贡献变动(万)', '较S0变动率', '重配机理与关键调度动作',
    ]
    write_title(ws_sen, '2026预算敏感性与压力测试（S0基准 vs S1~S4压力重优化）', len(sen_headers))
    ws_sen.append(sen_headers)
    style_header(ws_sen, 2, len(sen_headers))

    sc_notes = {
        'S0': '基准唯一最优解：Pool C战略占比71.0%，C08压降48.5%，0违约',
        'S1': '预算紧缩10%：高ROI的C04(735)几乎全额保盘，优先砍C05(-120)/C01(-124)/C07(-120)低弹性尾档，综合ROI反升至0.9848',
        'S2': '预算扩盘10%：增量480万集中涌入C04(+115)/C03(+104)/C02(+100)/C05(+80)/C01(+66)，C08锁定175万不放开',
        'S3': '流量通胀冲击：Pool B由流量敏感型C05(-10)/C06(-7.5)抽水+17.5万调增给高心智C03(270→287.5)，Pool A同步由C06转C02',
        'S4': '汇率海运冲击：高跨境C07削减75万(Pool A-50/Pool C-25)，分别转投低跨境韧性底座C02(+50)与C04(+25)',
    }
    for idx_s, sc in enumerate(SCENARIO_DEFS):
        sid = sc['sid']
        ev, _ = SCENARIO_RESULTS[sid]
        r = idx_s + 3
        pa, pb, pc = sc['pools']
        ws_sen.append([
            sid, sc['name'], pa, pb, pc,
            f'=SUM(C{r}:E{r})',
            round(ev['net_total'], 2),
            f'=G{r}/F{r}',
            f'=G{r}-$G$3',
            f'=I{r}/$G$3',
            sc_notes[sid],
        ])

    # Table 2 on Sheet 5: 8大品类跨情景总预算配置对比矩阵 (Row 10 Title, Row 11 Header, Rows 12..19, Total Row 20)
    ws_sen.append([])
    ws_sen.cell(row=10, column=1, value='8大品类跨情景总预算分配矩阵与弹性对比（CNY万元）').font = TITLE_FONT
    mat_headers = [
        '品类编码', '品类名称', 'S0基准(万)', 'S1紧缩-10%(万)', 'S2扩盘+10%(万)',
        'S3买量通胀(万)', 'S4汇率承压(万)', 'S1相对S0变动率', 'S2吸纳增量(万)', 'S3/S4对冲调剂摘要',
    ]
    ws_sen.append(mat_headers)
    style_header(ws_sen, 11, len(mat_headers))
    for i, c in enumerate(CATEGORIES):
        cid = c['cid']
        r = i + 12
        s0_t = round(sum(SCENARIO_RESULTS['S0'][1][cid]), 2)
        s1_t = round(sum(SCENARIO_RESULTS['S1'][1][cid]), 2)
        s2_t = round(sum(SCENARIO_RESULTS['S2'][1][cid]), 2)
        s3_t = round(sum(SCENARIO_RESULTS['S3'][1][cid]), 2)
        s4_t = round(sum(SCENARIO_RESULTS['S4'][1][cid]), 2)
        diff_note = []
        if abs(s3_t - s0_t) > 0.01:
            diff_note.append(f'S3:{s3_t - s0_t:+.1f}万')
        if abs(s4_t - s0_t) > 0.01:
            diff_note.append(f'S4:{s4_t - s0_t:+.1f}万')
        ws_sen.append([
            cid, c['name'], s0_t, s1_t, s2_t, s3_t, s4_t,
            f'=(D{r}-C{r})/C{r}',
            f'=E{r}-C{r}',
            '；'.join(diff_note) if diff_note else '全压力情景稳态保盘',
        ])
    ws_sen.append([
        'TOTAL', '集团合计',
        '=SUM(C12:C19)', '=SUM(D12:D19)', '=SUM(E12:E19)',
        '=SUM(F12:F19)', '=SUM(G12:G19)',
        '=(D20-C20)/C20', '=E20-C20', '各情景严格零误差封顶',
    ])
    autowidth(ws_sen, [10, 24, 14, 14, 14, 14, 16, 14, 16, 14, 52])
    wrap_all(ws_sen, min_row=2)
    for col in [3, 4, 5, 6, 7, 9]:
        for rr in range(3, 8):
            ws_sen.cell(row=rr, column=col).number_format = '#,##0.00'
    for rr in range(3, 8):
        ws_sen.cell(row=rr, column=8).number_format = '0.0000'
        ws_sen.cell(row=rr, column=10).number_format = '0.0%'
    for col in [3, 4, 5, 6, 7, 9]:
        for rr in range(12, 21):
            ws_sen.cell(row=rr, column=col).number_format = '#,##0.00'
    for rr in range(12, 21):
        ws_sen.cell(row=rr, column=8).number_format = '0.0%'
    for col in range(1, 11):
        ws_sen.cell(row=20, column=col).font = TOTAL_FONT
        ws_sen.cell(row=20, column=col).fill = TOTAL_FILL

    # ----------------------------------------------------------
    # Sheet 6: 执行排期与口径说明
    # ----------------------------------------------------------
    cal_headers = ['季度/口径项', '执行周期/规则编号', '三池预算释放节奏 / 公式定义', '阶段门禁(Gate)与数据源']
    write_title(ws_cal, '2026年度三池预算分季执行门禁与公式数据血缘说明', len(cal_headers))
    ws_cal.append(cal_headers)
    style_header(ws_cal, 2, len(cal_headers))
    cal_rows = [
        ['Q1 认证前置与春季备货', '2026-01~03', 'Pool A 22% / Pool B 18% / Pool C 45%（合计¥1,154.70万）：优先保障C01(R129/ASTM)、C07(二类械/CE/FDA)、C04(CPNP/小金盾)认证首付款落地。', 'Gate 1：未拿认证批件禁止放行Q2跨境增量备货'],
        ['Q2 618与Prime Day蓄水放量', '2026-04~06', 'Pool A 26% / Pool B 28% / Pool C 25%（合计¥1,271.10万）：C03/C04进入核心投放放量期，C02维持现金流大促防守。', 'Gate 2：核验B/A配比≤k_max且库存周转天数≤65天'],
        ['Q3 暑期调拨与库龄清检', '2026-07~09', 'Pool A 24% / Pool B 22% / Pool C 20%（合计¥1,094.40万）：C06/C08执行季末库龄清检，备货尾款与售罄率动态挂钩。', 'Gate 3：若C06/C08 >90天库龄反弹>15%，自动冻结Q4尾档'],
        ['Q4 黑五/双11/圣诞决战', '2026-10~12', 'Pool A 28% / Pool B 32% / Pool C 10%（合计¥1,279.80万）：向C01/C03/C04高ROI档位倾斜投放，严格守住C08收缩红线。', 'Gate 4：年度池总额零超支审计与下一年度基线回写'],
        ['边际净贡献ROI(mROI)', 'BUD-02', '每投入¥1预算带来的扣除采购/投流/折旧/履约成本后期望年度净毛利贡献；OverCap档mROI=0.00。', '附件03《三池边际ROI阶梯表》'],
        ['硬规则违约扣减', 'BUD-04/05/06', '认证未达标35万/项；高库龄超Risk_Cap部分按25%减值；B(c)>k_max×A(c)超配部分按20%计提空耗损失。', '附件04/05 + 交付物《约束校验与风险台账》'],
        ['统一汇率锚', '口径锚定', 'USD/CNY=7.10；EUR/CNY=7.80；MXN/CNY=0.41；集团全口径合并以CNY万元计价。', '附件01《分渠道分币种收入明细》& 附件05'],
        ['数据血缘总索引', '全链路可复算', '实绩GMV←附件01；2025实耗与惯性←附件02；96档mROI←附件03；边界与S1~S4参数←附件04；规则←附件05。', '全表由Python LP唯一解驱动并由Excel公式实时反算'],
    ]
    for r in cal_rows:
        ws_cal.append(r)
    autowidth(ws_cal, [26, 20, 74, 48])
    wrap_all(ws_cal, min_row=2)

    # ----------------------------------------------------------
    # Sheet 1: 执行摘要 (全部公式汇总)
    # ----------------------------------------------------------
    ex_headers = ['核心考核指标', '2025年实耗', '2026历史惯性方案', '2026边际ROI优化方案', '优化vs惯性差额', '提升幅度 / 门禁结论']
    write_title(ws_exec, f'{BRAND} · 2026年度品类三池资源预算配置执行摘要（总预算 ¥4,800.00万 CNY）', len(ex_headers))
    ws_exec.append(ex_headers)
    style_header(ws_exec, 2, len(ex_headers))

    exec_rows = [
        ['Pool A · 备货采买池总额(万)', '=预算配置总表!D11', '=预算配置总表!H11', '=预算配置总表!O11', '=D3-C3', '=IF(C3=0,0,E3/C3)'],
        ['Pool B · 营销广告池总额(万)', '=预算配置总表!E11', '=预算配置总表!I11', '=预算配置总表!P11', '=D4-C4', '=IF(C4=0,0,E4/C4)'],
        ['Pool C · 新品研发认证池总额(万)', '=预算配置总表!F11', '=预算配置总表!J11', '=预算配置总表!Q11', '=D5-C5', '=IF(C5=0,0,E5/C5)'],
        ['三池总预算合计(万)', '=SUM(B3:B5)', '=SUM(C3:C5)', '=SUM(D3:D5)', '=D6-C6', '=IF(D6=4800,"严格封顶4,800万","超限")'],
        ['毛边际净贡献收益(万)', '-', '=预算配置总表!L11', '=预算配置总表!S11', '=D7-C7', '=E7/C7'],
        ['硬规则违约/风险扣减总额(万)', '-', '=预算配置总表!M11', '=预算配置总表!T11', '=D8-C8', '="优化消除"&TEXT(C8,"0.00")&"万违约损失"'],
        ['最终净贡献收益(万)', '-', '=预算配置总表!N11', '=预算配置总表!U11', '=D9-C9', '=E9/C9'],
        ['综合预算净 ROI（最终净贡献÷总预算）', '-', '=C9/C6', '=D9/D6', '=D10-C10', '=E10/C10'],
        ['BUD-07a 战略倾斜类Pool C占比(≥65%)', '=(预算配置总表!F3+预算配置总表!F6+预算配置总表!F9)/B5', '=约束校验与风险台账!D19', '=约束校验与风险台账!F19', '=D11-C11', '=IF(D11>=0.65,"达标(≥65%)","不达标")'],
        ['BUD-07b 收缩类C08总预算额(≤289万)', '=预算配置总表!G10', '=预算配置总表!K10', '=预算配置总表!R10', '=D12-C12', '=IF(D12<=289,"达标(压降"&TEXT(-预算配置总表!W10*100,"0.0")&"%)","不达标")'],
    ]
    for r in exec_rows:
        ws_exec.append(r)

    ws_exec.append([])
    ws_exec.cell(row=14, column=1, value='预算调剂核心策略与增效来源拆解').font = TITLE_FONT
    ws_exec.append(['调剂主线', '涉及品类', '核心预算变化(优化 vs 惯性)', '业务逻辑与收益影响', '对应规则', '审计确认'])
    style_header(ws_exec, 15, 6)
    insight_rows = [
        ['高毛利/高弹性主攻加仓', 'C01出行 / C03喂养 / C04敏肌洗护 / C07健康监测',
         '合计配置 3,055.00 万（较惯性 +719.60 万，占总预算 63.65%）',
         'C04敏肌洗护营销与备货双加仓(+204.2万)并满额匹配k_max=0.80；C07研发认证由124.2万升至210万补足150万认证门槛。',
         'BUD-03/04/06/07', '已落地'],
        ['高库龄风险与长尾坚决压降', 'C06早教玩具 / C08配件与季节服饰',
         'C06压降至315.00万(-130.00万)，C08压降至175.00万(-232.20万)',
         '将惯性方案Pool A超 Risk_Cap 94.00万全部清零，直接避免23.50万滞销减值与20.20万低效OverCap浪费。',
         'BUD-05/07', '已落地'],
        ['流量现金牛精准控费稳盘', 'C02母婴日用耗材',
         '总预算由惯性1,070.20万压实至750.00万(-320.20万)',
         '剥离C02在Tier2/Tier3低边际回报档位(mROI 0.12~0.38)的冗余扩盘，聚焦500万高效备货与220万保底精准投流。',
         'BUD-02/03', '已落地'],
        ['增效结构双引擎拆解', '集团全盘汇总',
         '=E9',
         '="边际重配增益 "&TEXT(E7,"0.00")&"万 + 消除违约损失 "&TEXT(C8,"0.00")&"万 = 总净贡献提升 "&TEXT(E9,"0.00")&"万"',
         'BUD-01~08', '全公式可复算'],
    ]
    for r in insight_rows:
        ws_exec.append(r)

    autowidth(ws_exec, [34, 24, 24, 24, 20, 32])
    wrap_all(ws_exec, min_row=2)
    for rr in [3, 4, 5, 6, 7, 8, 9, 12]:
        for col in [2, 3, 4, 5]:
            if ws_exec.cell(row=rr, column=col).value != '-':
                ws_exec.cell(row=rr, column=col).number_format = '#,##0.00'
    for rr in [3, 4, 5, 7, 9]:
        ws_exec.cell(row=rr, column=6).number_format = '0.00%'
    for col in [3, 4, 5]:
        ws_exec.cell(row=10, column=col).number_format = '0.0000'
    ws_exec.cell(row=10, column=6).number_format = '0.00%'
    for col in [2, 3, 4, 5]:
        ws_exec.cell(row=11, column=col).number_format = '0.0%'
    for col in range(1, 7):
        ws_exec.cell(row=9, column=col).font = TOTAL_FONT
        ws_exec.cell(row=9, column=col).fill = TOTAL_FILL
    ws_exec.cell(row=19, column=3).number_format = '#,##0.00'
    ws_exec.freeze_panes = 'B3'

    out_path = os.path.join(DEL, '2026品类三池资源预算配置与ROI测算台账.xlsx')
    wb.save(out_path)
    return out_path


# ============================================================
# 6. 生成 stats.json 并自检全部数据与文件大小
# ============================================================
def build_stats():
    s0 = S0_EVAL
    inert = INERTIA_EVAL
    cat_stats = {}
    for c in CATEGORIES:
        cid = c['cid']
        cs0 = s0['cats'][cid]
        cin = inert['cats'][cid]
        cat_stats[cid] = dict(
            name=c['name'],
            role=c['role'],
            gmv25=c['gmv25'],
            cb_gmv25=c['cb_gmv25'],
            cross_pct=c['cross_pct'],
            age90_pct=c['age90_pct'],
            budget25=dict(a=c['a25'], b=c['b25'], c=c['c25'], total=c['tot25']),
            inertia=dict(
                a=cin['a'], b=cin['b'], c=cin['c'], total=cin['total'],
                gross=round(cin['gross'], 2), pen=round(cin['pen'], 2),
                p_bud04=round(cin['p_bud04'], 2), p_bud05=round(cin['p_bud05'], 2), p_bud06=round(cin['p_bud06'], 2),
                net=round(cin['net'], 2), roi=round(cin['roi'], 4),
                ba_ratio=round(cin['ba_ratio'], 4), over_cap=round(cin['over_cap_total'], 2),
            ),
            optimal=dict(
                a=cs0['a'], b=cs0['b'], c=cs0['c'], total=cs0['total'],
                gross=round(cs0['gross'], 2), pen=round(cs0['pen'], 2),
                net=round(cs0['net'], 2), roi=round(cs0['roi'], 4),
                ba_ratio=round(cs0['ba_ratio'], 4),
                diff_vs_inertia=round(cs0['total'] - cin['total'], 2),
                yoy_vs_2025=round((cs0['total'] - c['tot25']) / c['tot25'], 4),
                net_lift_vs_inertia=round(cs0['net'] - cin['net'], 2),
            ),
        )

    sen_stats = {}
    for sc in SCENARIO_DEFS:
        sid = sc['sid']
        ev, al = SCENARIO_RESULTS[sid]
        sen_stats[sid] = dict(
            name=sc['name'],
            pools=sc['pools'],
            total_budget=round(ev['total_budget'], 2),
            net_total=round(ev['net_total'], 2),
            net_roi=round(ev['net_roi'], 4),
            diff_vs_s0=round(ev['net_total'] - s0['net_total'], 2),
            pct_vs_s0=round((ev['net_total'] - s0['net_total']) / s0['net_total'], 4),
            allocs={cid: dict(a=round(al[cid][0], 2), b=round(al[cid][1], 2), c=round(al[cid][2], 2),
                              total=round(sum(al[cid]), 2)) for cid in CAT_IDS},
        )

    return dict(
        tid=TID,
        brand=BRAND,
        entity=ENTITY,
        plan_date=PLAN_DATE,
        snapshot_date=SNAPSHOT_DATE,
        fx=FX,
        gmv25_total=round(sum(c['gmv25'] for c in CATEGORIES), 2),
        pools_2025=dict(zip(POOL_CODES, POOLS_2025)) | {'total': TOTAL_2025},
        pools_2026=dict(zip(POOL_CODES, POOLS_2026)) | {'total': TOTAL_2026},
        inertia_summary=dict(
            gross_total=round(inert['gross_total'], 2),
            pen_bud04=round(inert['pen_bud04'], 2),
            pen_bud05=round(inert['pen_bud05'], 2),
            pen_bud06=round(inert['pen_bud06'], 2),
            pen_total=round(inert['pen_total'], 2),
            net_total=round(inert['net_total'], 2),
            net_roi=round(inert['net_roi'], 4),
            strat_c_share=round(inert['strat_c_share'], 4),
            c08_yoy=round(inert['c08_yoy'], 4),
            over_cap_sum=round(inert['over_cap_sum'], 2),
        ),
        optimal_summary=dict(
            gross_total=round(s0['gross_total'], 2),
            pen_total=round(s0['pen_total'], 2),
            net_total=round(s0['net_total'], 2),
            net_roi=round(s0['net_roi'], 4),
            strat_c_sum=round(s0['strat_c_sum'], 2),
            strat_c_share=round(s0['strat_c_share'], 4),
            c08_total=round(s0['c08_total'], 2),
            c08_yoy=round(s0['c08_yoy'], 4),
            gross_lift_vs_inertia=round(s0['gross_total'] - inert['gross_total'], 2),
            penalty_avoided=round(inert['pen_total'] - s0['pen_total'], 2),
            net_lift_vs_inertia=round(s0['net_total'] - inert['net_total'], 2),
            net_lift_pct=round((s0['net_total'] - inert['net_total']) / inert['net_total'], 4),
            roi_lift_pp=round((s0['net_roi'] - inert['net_roi']) * 100, 2),
        ),
        categories=cat_stats,
        scenarios=sen_stats,
    )


def main():
    generate_attachments()
    dlv = generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    # 校验全部文件 >= 3000B 且加总零误差
    for fn in sorted(os.listdir(ATT)):
        p = os.path.join(ATT, fn)
        sz = os.path.getsize(p)
        assert sz >= 3000, f'Attachment too small: {fn} = {sz}B'
        print(f'ATT {fn}: {sz}B')
    dsz = os.path.getsize(dlv)
    assert dsz >= 3000, f'Deliverable too small: {dsz}B'
    print(f'DLV {os.path.basename(dlv)}: {dsz}B')
    print('OPT net_total =', stats['optimal_summary']['net_total'],
          'ROI =', stats['optimal_summary']['net_roi'],
          'INERTIA net_total =', stats['inertia_summary']['net_total'],
          'ROI =', stats['inertia_summary']['net_roi'],
          'LIFT =', stats['optimal_summary']['net_lift_vs_inertia'])


if __name__ == '__main__':
    main()
