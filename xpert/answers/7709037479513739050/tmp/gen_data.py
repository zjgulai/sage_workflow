#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037479513739050 测算跨境税费影响（P2 meta_hit=false）
场景：棉朵BloomBaby 欧洲四站（DE/FR/IT/UK）VAT 差异税率 + IOSS/£135 阈值跳变 + 英国 PVA 递延现金流测算
时间锚点：2025-11-15（Q4 旺季欧洲税务架构与现金流优化复盘）
产出：attachments/ 5 份 xlsx + deliverables/ 1 份多 sheet 可审计台账 + tmp/stats.json
"""
import datetime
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

TID = '7709037479513739050'
ANCHOR_DATE = '2025-11-15'
DELIV_NAME = '欧洲站跨境税费与PVA现金流测算台账.xlsx'

# ============================================================
# 1. 政策与汇率基线参数（显式写入附件02与附件05）
# ============================================================
FX = {'EUR': 7.80, 'GBP': 9.15}  # EUR/CNY=7.80, GBP/CNY=9.15
SITE_CCY = {'DE': 'EUR', 'FR': 'EUR', 'IT': 'EUR', 'UK': 'GBP'}
SITES = ['DE', 'FR', 'IT', 'UK']

FLAT_VAT_ERR_RATE = 0.20          # 错误粗估对比基线：统一 20% VAT
MISJUDGE_MARGIN_PCT_THRESH = 1.0  # 误判阈值：|粗估毛利率 - 真实毛利率| >= 1.0 pct

# 跨境直发阈值与清关成本（附件03/05）
THRESH_VALUE = {'DE': 150.0, 'FR': 150.0, 'IT': 150.0, 'UK': 135.0}
FX_WARN_RATIO = 0.95              # 95%以上临近阈值预警（€142.50 / £128.25）
CLEARANCE_FEE = {'DE': 18.0, 'FR': 18.0, 'IT': 18.0, 'UK': 15.0}  # 商业清关代理费/票

# 英国 PVA 参数（附件04/05）
CAP_COST_ANNUAL = 0.08            # 企业年化资金成本率 8.0%
DAY_COUNT_BASE = 365              # 计息天数基准
TRAD_VAT_DAYS = 75                # 传统先缴后抵回笼占用周期（天）
PVA_VAT_DAYS = 0                  # 启用 PVA 递延占用周期（天）

# 税率分类矩阵：税务归类ID -> (归类名称, {DE, FR, IT, UK}, 政策说明)
TAX_CATS = {
    'TC-STD': ('常规母婴耐用品/百货', {'DE': 0.19, 'FR': 0.20, 'IT': 0.22, 'UK': 0.20},
               '四国均适用标准税率：DE 19% / FR 20% / IT 22% / UK 20%'),
    'TC-FOOD': ('指定婴童辅食', {'DE': 0.07, 'FR': 0.055, 'IT': 0.10, 'UK': 0.00},
                '欧盟适用食品优惠税率(DE 7%/FR 5.5%/IT 10%)；英国基本婴童食品零税率(0%)'),
    'TC-FORMULA': ('婴幼儿配方奶粉', {'DE': 0.07, 'FR': 0.055, 'IT': 0.10, 'UK': 0.00},
                   '欧盟适用食品优惠税率(DE 7%/FR 5.5%/IT 10%)；英国配方奶粉零税率(0%)'),
    'TC-DIAPER': ('指定婴童纸尿裤', {'DE': 0.19, 'FR': 0.20, 'IT': 0.10, 'UK': 0.20},
                  '意大利对指定基础款婴童纸尿裤适用 10% 优惠税率；DE/FR/UK 适用标准税率'),
    'TC-SEAT': ('汽车安全座椅(整椅)', {'DE': 0.19, 'FR': 0.20, 'IT': 0.22, 'UK': 0.05},
                '英国对儿童汽车安全座椅适用 5% 优惠税率；DE/FR/IT 按标准税率'),
    'TC-SEAT-ACC': ('指定安全座椅配件', {'DE': 0.19, 'FR': 0.20, 'IT': 0.10, 'UK': 0.20},
                    '意大利指定安全座椅支撑及配件适用 10%；英国单独配件不享受整椅 5%，仍为 20%'),
    'TC-APPAREL': ('婴童服饰与睡袋', {'DE': 0.19, 'FR': 0.20, 'IT': 0.22, 'UK': 0.00},
                   '英国婴童服装及带袖防惊跳睡袋适用 0% 零税率；DE/FR/IT 按标准税率'),
}

# ============================================================
# 2. 14 个棉朵BloomBaby 欧洲核心 SKU 原始主数据（附件01/02）
# ============================================================
SKUS = [
    dict(sku='BB-1000', name='轻便婴儿车', cat1='出行', cat2='婴儿车', tax_cat='TC-STD',
         cost_cny=610.0, head_eu_cny=108.0, head_uk_cny=118.0,
         cif_eur=92.00, cif_gbp=79.50, comm=0.15, splittable='否',
         eu_duty=0.027, uk_duty=0.020,
         prices=dict(DE=229.00, FR=235.00, IT=239.00, UK=199.00),
         fba=dict(DE=16.50, FR=17.80, IT=18.20, UK=14.80),
         vol=dict(DE=180, FR=120, IT=95, UK=160)),
    dict(sku='CS-200', name='提篮式安全座椅', cat1='出行', cat2='安全座椅', tax_cat='TC-SEAT',
         cost_cny=412.0, head_eu_cny=72.0, head_uk_cny=78.0,
         cif_eur=62.00, cif_gbp=53.50, comm=0.15, splittable='否',
         eu_duty=0.027, uk_duty=0.020,
         prices=dict(DE=169.00, FR=172.00, IT=175.00, UK=149.00),
         fba=dict(DE=13.20, FR=14.10, IT=14.50, UK=11.60),
         vol=dict(DE=210, FR=140, IT=110, UK=240)),
    dict(sku='CS-201', name='安全座椅ISOFIX配件包', cat1='出行', cat2='安全座椅配件', tax_cat='TC-SEAT-ACC',
         cost_cny=128.0, head_eu_cny=24.0, head_uk_cny=26.0,
         cif_eur=19.50, cif_gbp=16.80, comm=0.15, splittable='是',
         eu_duty=0.037, uk_duty=0.030,
         prices=dict(DE=59.99, FR=61.99, IT=59.99, UK=52.99),
         fba=dict(DE=6.20, FR=6.80, IT=6.90, UK=5.40),
         vol=dict(DE=260, FR=180, IT=230, UK=190)),
    dict(sku='MB-300', name='新生儿便携提篮', cat1='出行', cat2='提篮', tax_cat='TC-STD',
         cost_cny=320.0, head_eu_cny=58.0, head_uk_cny=62.0,
         cif_eur=48.50, cif_gbp=41.80, comm=0.15, splittable='否',
         eu_duty=0.037, uk_duty=0.030,
         prices=dict(DE=145.00, FR=149.00, IT=152.00, UK=138.00),
         fba=dict(DE=11.40, FR=12.20, IT=12.60, UK=9.90),
         vol=dict(DE=150, FR=105, IT=85, UK=135)),
    dict(sku='NB-DB01', name='纸尿裤日用NB', cat1='消耗品', cat2='纸尿裤', tax_cat='TC-DIAPER',
         cost_cny=22.8, head_eu_cny=5.2, head_uk_cny=5.6,
         cif_eur=3.60, cif_gbp=3.10, comm=0.12, splittable='是',
         eu_duty=0.045, uk_duty=0.040,
         prices=dict(DE=14.99, FR=15.49, IT=14.99, UK=12.99),
         fba=dict(DE=4.15, FR=4.55, IT=4.45, UK=3.65),
         vol=dict(DE=1850, FR=1320, IT=1680, UK=1540)),
    dict(sku='FW-80', name='婴儿湿巾80抽(3包组)', cat1='消耗品', cat2='湿巾', tax_cat='TC-STD',
         cost_cny=23.5, head_eu_cny=5.8, head_uk_cny=6.2,
         cif_eur=3.75, cif_gbp=3.25, comm=0.12, splittable='是',
         eu_duty=0.065, uk_duty=0.060,
         prices=dict(DE=13.99, FR=14.49, IT=14.99, UK=12.49),
         fba=dict(DE=4.20, FR=4.60, IT=4.70, UK=3.70),
         vol=dict(DE=1420, FR=980, IT=1120, UK=1180)),
    dict(sku='FD-01', name='婴幼儿有机果泥辅食(12袋)', cat1='食品', cat2='婴童辅食', tax_cat='TC-FOOD',
         cost_cny=48.0, head_eu_cny=11.0, head_uk_cny=12.0,
         cif_eur=7.55, cif_gbp=6.55, comm=0.10, splittable='是',
         eu_duty=0.080, uk_duty=0.060,
         prices=dict(DE=24.99, FR=24.99, IT=25.99, UK=21.99),
         fba=dict(DE=4.60, FR=4.95, IT=5.10, UK=4.10),
         vol=dict(DE=960, FR=840, IT=720, UK=690)),
    dict(sku='FD-02', name='婴幼儿配方奶粉一段800g', cat1='食品', cat2='婴幼儿奶粉', tax_cat='TC-FORMULA',
         cost_cny=84.0, head_eu_cny=16.0, head_uk_cny=17.5,
         cif_eur=12.80, cif_gbp=11.10, comm=0.10, splittable='是',
         eu_duty=0.075, uk_duty=0.060,
         prices=dict(DE=36.99, FR=36.99, IT=38.99, UK=31.99),
         fba=dict(DE=5.10, FR=5.40, IT=5.60, UK=4.45),
         vol=dict(DE=1100, FR=920, IT=1050, UK=880)),
    dict(sku='BF-150', name='防胀气奶瓶150ml(双支装)', cat1='喂养', cat2='奶瓶', tax_cat='TC-STD',
         cost_cny=34.0, head_eu_cny=6.5, head_uk_cny=7.0,
         cif_eur=5.20, cif_gbp=4.50, comm=0.15, splittable='是',
         eu_duty=0.047, uk_duty=0.040,
         prices=dict(DE=19.99, FR=20.99, IT=21.49, UK=17.99),
         fba=dict(DE=4.10, FR=4.45, IT=4.55, UK=3.60),
         vol=dict(DE=890, FR=640, IT=530, UK=760)),
    dict(sku='FM-02', name='辅食料理机', cat1='喂养', cat2='辅食电器', tax_cat='TC-STD',
         cost_cny=282.0, head_eu_cny=36.0, head_uk_cny=40.0,
         cif_eur=40.80, cif_gbp=35.40, comm=0.15, splittable='是',
         eu_duty=0.032, uk_duty=0.025,
         prices=dict(DE=129.00, FR=135.00, IT=139.00, UK=115.00),
         fba=dict(DE=7.80, FR=8.40, IT=8.60, UK=6.80),
         vol=dict(DE=430, FR=310, IT=280, UK=390)),
    dict(sku='BS-300', name='二类婴儿洗发沐浴露300ml', cat1='洗护', cat2='洗护', tax_cat='TC-STD',
         cost_cny=22.0, head_eu_cny=5.5, head_uk_cny=6.0,
         cif_eur=3.55, cif_gbp=3.05, comm=0.15, splittable='是',
         eu_duty=0.065, uk_duty=0.060,
         prices=dict(DE=14.99, FR=15.49, IT=15.99, UK=13.49),
         fba=dict(DE=3.95, FR=4.30, IT=4.40, UK=3.50),
         vol=dict(DE=1150, FR=820, IT=690, UK=940)),
    dict(sku='BS-4P', name='婴儿床品4件套', cat1='家居', cat2='床品', tax_cat='TC-STD',
         cost_cny=88.0, head_eu_cny=18.0, head_uk_cny=20.0,
         cif_eur=13.60, cif_gbp=11.80, comm=0.15, splittable='是',
         eu_duty=0.120, uk_duty=0.120,
         prices=dict(DE=54.99, FR=56.99, IT=58.99, UK=48.99),
         fba=dict(DE=6.40, FR=6.90, IT=7.10, UK=5.60),
         vol=dict(DE=520, FR=380, IT=340, UK=460)),
    dict(sku='SW-01', name='防惊跳睡袋', cat1='服饰睡袋', cat2='婴童睡袋', tax_cat='TC-APPAREL',
         cost_cny=55.5, head_eu_cny=10.5, head_uk_cny=11.5,
         cif_eur=8.45, cif_gbp=7.30, comm=0.15, splittable='是',
         eu_duty=0.120, uk_duty=0.120,
         prices=dict(DE=34.99, FR=35.99, IT=36.99, UK=29.99),
         fba=dict(DE=4.60, FR=4.95, IT=5.10, UK=4.05),
         vol=dict(DE=670, FR=490, IT=420, UK=810)),
    dict(sku='CM-Winter', name='加厚连体睡衣NB', cat1='服饰睡袋', cat2='婴童服饰', tax_cat='TC-APPAREL',
         cost_cny=42.0, head_eu_cny=8.5, head_uk_cny=9.2,
         cif_eur=6.50, cif_gbp=5.60, comm=0.15, splittable='是',
         eu_duty=0.120, uk_duty=0.120,
         prices=dict(DE=29.99, FR=30.99, IT=31.99, UK=24.99),
         fba=dict(DE=4.25, FR=4.60, IT=4.75, UK=3.75),
         vol=dict(DE=590, FR=430, IT=370, UK=740)),
]
SKU_MAP = {s['sku']: s for s in SKUS}

CHANNEL_FEE_RATE = {'Shopify独立站': 0.025, 'Amazon FBM直发': 0.15}  # 独立站支付费2.5% / FBM平台佣金15%


# ============================================================
# 3. Model 2 原始直发测试订单数据（12 票，附件03）
#    口径：独立站/FBM 含税包邮成交（买家实付 = 商品含税总价）
#    商品不含税货值 = sum(qty * unit_gross / (1 + vat_rate))
# ============================================================
DIRECT_ORDERS = [
    # 1. 安全低值：DE 纸尿裤 4 包
    dict(oid='DS-01', site='DE', channel='Shopify独立站', order_mode='常规复购多件',
         items=[('NB-DB01', 4)], freight_local=9.50, split_extra_local=0.0,
         note='常规消耗品，远低于 €150 阈值'),
    # 2. 安全低值：FR 奶瓶 2 套 + 湿巾 2 组
    dict(oid='DS-02', site='FR', channel='Shopify独立站', order_mode='常规混合多件',
         items=[('BF-150', 2), ('FW-80', 2)], freight_local=10.50, split_extra_local=0.0,
         note='常规喂养消耗组合，远低于 €150'),
    # 3. 安全低值：UK 婴儿睡袋 2 件（0% 零税率）
    dict(oid='DS-03', site='UK', channel='Shopify独立站', order_mode='零税率服饰多件',
         items=[('SW-01', 2)], freight_local=8.50, split_extra_local=0.0,
         note='UK 0% 零税率服饰，且低于 £135 免关税免代理费'),
    # 4. 临界预警（略低于阈值）：DE 单台辅食机 + 奶瓶 + 辅食果泥 (€148.56, 99.0% of €150!)
    dict(oid='DS-04', site='DE', channel='Shopify独立站', order_mode='临近阈值预警',
         items=[('FM-02', 1), ('BF-150', 1), ('FD-01', 1)], freight_local=14.50, split_extra_local=9.00,
         note='€148.56 处于 €150 的 99.0% 警戒区，汇率或加购极易触发跳变'),
    # 5. 临界刚过线（可拆单）：DE 便携提篮 + 奶瓶 + 洗护 (€151.24 > €150, 拆为提篮包+洗护包均≤€150)
    dict(oid='DS-05', site='DE', channel='Amazon FBM直发', order_mode='临界超线可拆单',
         items=[('MB-300', 1), ('BF-150', 1), ('BS-300', 1)], freight_local=24.00, split_extra_local=9.50,
         note='仅超 €150 阈值 €1.24，IOSS 失效多付 €18 代理费+关税+税上税，拆为2包可净省'),
    # 6. 临界超线（可拆单）：UK 辅食机 + 婴儿床品 4 件套 (£136.66 > £135!)
    dict(oid='DS-06', site='UK', channel='Shopify独立站', order_mode='临界超线可拆单',
         items=[('FM-02', 1), ('BS-4P', 1)], freight_local=15.00, split_extra_local=8.50,
         note='仅超 £135 阈值 £1.66，£15 清关代理费+关税+VAT税基扩大立即击穿利润'),
    # 7. 高客单多件组合（可拆单）：FR 2 台辅食料理机 (€225.00 > €150)
    dict(oid='DS-07', site='FR', channel='Shopify独立站', order_mode='高客单同品多件',
         items=[('FM-02', 2)], freight_local=20.00, split_extra_local=11.00,
         note='双台辅食机 €225.00 > €150，拆两票分别走 IOSS 避开清关代理费与关税'),
    # 8. 单件安全座椅跨站反差：DE €142.02 <= €150 (可走IOSS)
    dict(oid='DS-08', site='DE', channel='Amazon FBM直发', order_mode='单件安全座椅(EU合规)',
         items=[('CS-200', 1)], freight_local=32.00, split_extra_local=0.0,
         note='DE 安全座椅不含税货值 €142.02 ≤ €150，可走 IOSS 免关税'),
    # 9. 单件安全座椅 UK 超 £135（不可拆单 → 切本地仓）
    dict(oid='DS-09', site='UK', channel='Amazon FBM直发', order_mode='单件高客单不可拆单',
         items=[('CS-200', 1)], freight_local=30.00, split_extra_local=0.0,
         note='UK 含税£149因仅5% VAT反算货值高达£141.90 > £135！单件不可拆，须切UK FBA'),
    # 10. 单件高客单婴儿车 DE 超 €150（不可拆单 → 切本地仓）
    dict(oid='DS-10', site='DE', channel='Shopify独立站', order_mode='单件大件不可拆单',
         items=[('BB-1000', 1)], freight_local=52.00, split_extra_local=0.0,
         note='婴儿车单件 €192.44 > €150 不可拆单，商业清关+高空运直发吞噬毛利，必须切本地仓'),
    # 11. 单件高客单婴儿车 UK 超 £135（不可拆单 → 切本地仓）
    dict(oid='DS-11', site='UK', channel='Shopify独立站', order_mode='单件大件不可拆单',
         items=[('BB-1000', 1)], freight_local=46.00, split_extra_local=0.0,
         note='婴儿车单件 £165.83 > £135 不可拆单，且英国 20% VAT 含运费关税放大税基，须切UK仓'),
    # 12. 混合多件 IT 超线（低税率囤货组合 €160.85 > €150，可拆单）
    dict(oid='DS-12', site='IT', channel='Shopify独立站', order_mode='低税率囤货多件超线',
         items=[('NB-DB01', 4), ('FD-02', 3)], freight_local=18.00, split_extra_local=9.50,
         note='IT 10% 优惠税率囤货包 €160.85 > €150，拆两单直发可免 €18 代理费与进口关税'),
]

# ============================================================
# 4. Model 3 原始英国 Q4 FBA 补货批次数据（8 批，附件04）
# ============================================================
UK_BATCHES = [
    dict(bid='UK-B01', clear_date='2025-09-20', sku='NB-DB01', qty=4200,
         ship_mode='海运整柜FCL', note='早期纸尿裤备货，12-04满75天回笼'),
    dict(bid='UK-B02', clear_date='2025-10-12', sku='BB-1000', qty=360,
         ship_mode='海运整柜FCL', note='黑五大件婴儿车主力备货'),
    dict(bid='UK-B03', clear_date='2025-10-24', sku='FM-02', qty=750,
         ship_mode='海运拼箱LCL', note='辅食电器Q4补货'),
    dict(bid='UK-B04', clear_date='2025-11-02', sku='CS-200', qty=520,
         ship_mode='海运整柜FCL', note='安全座椅5%低税率，VAT占比较低但关税不递延'),
    dict(bid='UK-B05', clear_date='2025-11-10', sku='BF-150', qty=2400,
         ship_mode='空派快线', note='奶瓶双11后应急补货'),
    dict(bid='UK-B06', clear_date='2025-11-18', sku='SW-01', qty=1400,
         ship_mode='海运拼箱LCL', note='睡袋0%零税率边界：进口VAT=£0，无PVA递延红利'),
    dict(bid='UK-B07', clear_date='2025-11-28', sku='BS-4P', qty=1100,
         ship_mode='海运整柜FCL', note='婴儿床品20%标准税率（非0%服饰），与SW-01形成边界对照'),
    dict(bid='UK-B08', clear_date='2025-12-08', sku='BS-300', qty=2800,
         ship_mode='海运拼箱LCL', note='洗护圣诞季补货；清关时UK-B01已于12-04回笼'),
]


# ============================================================
# 5. 核心计算引擎（所有 derived 指标由此统一推导）
# ============================================================
def vat_rate_of(tax_cat, site):
    return TAX_CATS[tax_cat][1][site]


def duty_rate_of(sku_dict, site):
    return sku_dict['uk_duty'] if site == 'UK' else sku_dict['eu_duty']


def cif_local_of(sku_dict, site):
    return sku_dict['cif_gbp'] if site == 'UK' else sku_dict['cif_eur']


def head_cny_of(sku_dict, site):
    return sku_dict['head_uk_cny'] if site == 'UK' else sku_dict['head_eu_cny']


def compute_model1():
    rows = []
    for s in SKUS:
        for site in SITES:
            ccy = SITE_CCY[site]
            fx = FX[ccy]
            gross = s['prices'][site]
            vat_r = vat_rate_of(s['tax_cat'], site)
            duty_r = duty_rate_of(s, site)
            cif_loc = cif_local_of(s, site)
            fba_loc = s['fba'][site]
            vol = s['vol'][site]

            # 真实口径
            ex_vat_loc = gross / (1.0 + vat_r)
            vat_loc = gross - ex_vat_loc
            vat_share_gross = vat_r / (1.0 + vat_r)
            comm_loc = gross * s['comm']
            proceeds_loc = ex_vat_loc - comm_loc - fba_loc
            ex_vat_cny = ex_vat_loc * fx
            vat_cny = vat_loc * fx
            proceeds_cny = proceeds_loc * fx

            duty_cny = cif_loc * duty_r * fx
            total_cost_cny = s['cost_cny'] + head_cny_of(s, site) + duty_cny
            profit_cny = proceeds_cny - total_cost_cny
            margin = profit_cny / ex_vat_cny

            # 错误 20% 统一粗估对照组
            flat_ex_vat_loc = gross / (1.0 + FLAT_VAT_ERR_RATE)
            flat_vat_loc = gross - flat_ex_vat_loc
            flat_proceeds_loc = flat_ex_vat_loc - comm_loc - fba_loc
            flat_ex_vat_cny = flat_ex_vat_loc * fx
            flat_proceeds_cny = flat_proceeds_loc * fx
            flat_profit_cny = flat_proceeds_cny - total_cost_cny
            flat_margin = flat_profit_cny / flat_ex_vat_cny

            margin_bias_pct = (flat_margin - margin) * 100.0
            profit_bias_cny = flat_profit_cny - profit_cny
            monthly_profit_bias_cny = profit_bias_cny * vol
            monthly_net_rev_cny = ex_vat_cny * vol
            monthly_vat_cny = vat_cny * vol
            monthly_profit_cny = profit_cny * vol

            if margin_bias_pct >= MISJUDGE_MARGIN_PCT_THRESH:
                flag = '虚高毛利预警'
            elif margin_bias_pct <= -MISJUDGE_MARGIN_PCT_THRESH:
                flag = '虚低毛利错杀'
            else:
                flag = '偏差可控'

            rows.append(dict(
                sku=s['sku'], name=s['name'], cat1=s['cat1'], cat2=s['cat2'],
                tax_cat=s['tax_cat'], site=site, ccy=ccy, fx=fx,
                gross=gross, vat_rate=vat_r, duty_rate=duty_r, comm_rate=s['comm'],
                ex_vat_loc=round(ex_vat_loc, 2), vat_loc=round(vat_loc, 2),
                vat_share_pct=round(vat_share_gross * 100.0, 2),
                comm_loc=round(comm_loc, 2), fba_loc=fba_loc,
                proceeds_loc=round(proceeds_loc, 2),
                ex_vat_cny=round(ex_vat_cny, 2), vat_cny=round(vat_cny, 2),
                proceeds_cny=round(proceeds_cny, 2),
                duty_cny=round(duty_cny, 2), total_cost_cny=round(total_cost_cny, 2),
                profit_cny=round(profit_cny, 2), margin_pct=round(margin * 100.0, 2),
                flat_ex_vat_loc=round(flat_ex_vat_loc, 2),
                flat_vat_loc=round(flat_vat_loc, 2),
                flat_proceeds_cny=round(flat_proceeds_cny, 2),
                flat_profit_cny=round(flat_profit_cny, 2),
                flat_margin_pct=round(flat_margin * 100.0, 2),
                margin_bias_pct=round(margin_bias_pct, 2),
                profit_bias_cny=round(profit_bias_cny, 2),
                vol=vol,
                monthly_net_rev_cny=round(monthly_net_rev_cny, 2),
                monthly_vat_cny=round(monthly_vat_cny, 2),
                monthly_profit_cny=round(monthly_profit_cny, 2),
                monthly_profit_bias_cny=round(monthly_profit_bias_cny, 2),
                flag=flag,
            ))
    return rows


def compute_model2(m1_rows):
    m1_idx = {(r['sku'], r['site']): r for r in m1_rows}
    orders_out = []
    lines_out = []

    for o in DIRECT_ORDERS:
        site = o['site']
        ccy = SITE_CCY[site]
        fx = FX[ccy]
        thresh = THRESH_VALUE[site]
        clr_fee_cfg = CLEARANCE_FEE[site]

        # 计算商品明细
        gross_total = 0.0
        goods_ex_vat_total = 0.0
        proc_cost_cny_total = 0.0
        local_fba_profit_cny_total = 0.0
        all_splittable = True
        item_calcs = []

        for sku_code, qty in o['items']:
            s = SKU_MAP[sku_code]
            unit_gross = s['prices'][site]
            vr = vat_rate_of(s['tax_cat'], site)
            dr = duty_rate_of(s, site)
            unit_ex_vat = unit_gross / (1.0 + vr)
            line_gross = unit_gross * qty
            line_ex_vat = unit_ex_vat * qty
            line_proc_cny = s['cost_cny'] * qty
            if s['splittable'] != '是':
                all_splittable = False

            m1r = m1_idx[(sku_code, site)]
            local_fba_profit_cny_total += m1r['profit_cny'] * qty

            gross_total += line_gross
            goods_ex_vat_total += line_ex_vat
            proc_cost_cny_total += line_proc_cny
            item_calcs.append(dict(
                oid=o['oid'], site=site, ccy=ccy, sku=sku_code, name=s['name'],
                qty=qty, unit_gross=unit_gross, vat_rate=vr, duty_rate=dr,
                unit_ex_vat=unit_ex_vat, line_gross=line_gross,
                line_ex_vat=line_ex_vat, line_proc_cny=line_proc_cny,
                splittable=s['splittable'],
            ))

        # 拆单可行性：订单件数>=2 且 每种SKU单件不含VAT货值<=阈值（可拆为多个<=阈值包裹）
        total_qty = sum(it['qty'] for it in item_calcs)
        can_split = (total_qty >= 2) and all(it['unit_ex_vat'] <= thresh for it in item_calcs)
        ch_fee_rate = CHANNEL_FEE_RATE[o['channel']]
        ch_fee_local = gross_total * ch_fee_rate

        # 分摊直发国际运费到商品行（按不含税货值占比）
        freight = o['freight_local']
        ioss_vat_total = 0.0
        post_duty_total = 0.0
        post_vat_total = 0.0

        for it in item_calcs:
            share = it['line_ex_vat'] / goods_ex_vat_total
            alloc_freight = freight * share
            # IOSS/低值口岸仅收商品成交价 VAT，免关税与代理费
            line_ioss_vat = it['line_ex_vat'] * it['vat_rate']
            # 超阈值：关税按 (货值 + 分摊运费) × 关税率；进口VAT按 (货值 + 分摊运费 + 关税) × VAT率
            line_duty = (it['line_ex_vat'] + alloc_freight) * it['duty_rate']
            line_post_vat = (it['line_ex_vat'] + alloc_freight + line_duty) * it['vat_rate']

            ioss_vat_total += line_ioss_vat
            post_duty_total += line_duty
            post_vat_total += line_post_vat

            lines_out.append(dict(
                oid=o['oid'], site=site, ccy=ccy, sku=it['sku'], name=it['name'],
                qty=it['qty'], unit_gross=round(it['unit_gross'], 2),
                vat_rate=it['vat_rate'], duty_rate=it['duty_rate'],
                line_gross=round(it['line_gross'], 2),
                line_ex_vat=round(it['line_ex_vat'], 2),
                alloc_freight=round(alloc_freight, 2),
                line_ioss_vat=round(line_ioss_vat, 2),
                line_duty=round(line_duty, 2),
                line_post_vat=round(line_post_vat, 2),
                line_proc_cny=round(it['line_proc_cny'], 2),
            ))

        breached = goods_ex_vat_total > thresh
        thresh_ratio = goods_ex_vat_total / thresh
        near_warn = (not breached) and (thresh_ratio >= FX_WARN_RATIO)

        # 实际执行税费与成本
        actual_vat = post_vat_total if breached else ioss_vat_total
        actual_duty = post_duty_total if breached else 0.0
        actual_clr = clr_fee_cfg if breached else 0.0
        actual_tax_fee = actual_vat + actual_duty + actual_clr

        # 假设维持IOSS（免关税与代理费且运费不计VAT税基）下的基线税费
        baseline_tax_fee = ioss_vat_total
        # 阶跃跳变增量 = 关税 + 代理费 + (超线VAT - 基线VAT)
        jump_local = (post_duty_total + clr_fee_cfg + (post_vat_total - ioss_vat_total))
        actual_jump_local = jump_local if breached else 0.0

        # 毛利测算（CNY）：买家付含税成交额，卖家承担实际VAT/关税/代理费/渠道费/直发运费/采购成本
        net_sales_after_tax_loc = gross_total - actual_tax_fee - ch_fee_local
        direct_profit_loc = net_sales_after_tax_loc - freight - (proc_cost_cny_total / fx)
        direct_profit_cny = direct_profit_loc * fx
        direct_margin_pct = direct_profit_loc / goods_ex_vat_total * 100.0

        # 假设未触发跳变时的理论 IOSS 毛利
        ioss_profit_loc = (gross_total - ioss_vat_total - ch_fee_local) - freight - (proc_cost_cny_total / fx)
        ioss_profit_cny = ioss_profit_loc * fx
        ioss_margin_pct = ioss_profit_loc / goods_ex_vat_total * 100.0
        margin_erosion_pct = ioss_margin_pct - direct_margin_pct  # 正数表示被税费跳变吞噬的 pct
        profit_erosion_cny = ioss_profit_cny - direct_profit_cny

        # 拆单净收益 & 决策判定
        split_extra = o['split_extra_local']
        if breached:
            if can_split and split_extra > 0 and jump_local > split_extra:
                split_net_save_loc = jump_local - split_extra
                split_net_save_cny = split_net_save_loc * fx
                decision = '临界拆单(走IOSS)'
            else:
                split_net_save_loc = 0.0
                split_net_save_cny = 0.0
                decision = '本地仓切仓(FBA)'
        elif near_warn:
            split_net_save_loc = 0.0
            split_net_save_cny = 0.0
            decision = '临近阈值汇率预警'
        else:
            split_net_save_loc = 0.0
            split_net_save_cny = 0.0
            decision = '维持直发(IOSS/低值)'

        orders_out.append(dict(
            oid=o['oid'], site=site, ccy=ccy, fx=fx, channel=o['channel'],
            order_mode=o['order_mode'],
            sku_summary=' + '.join(f"{sku}×{q}" for sku, q in o['items']),
            gross_total=round(gross_total, 2),
            goods_ex_vat=round(goods_ex_vat_total, 2),
            thresh=thresh,
            thresh_ratio_pct=round(thresh_ratio * 100.0, 2),
            breached='是' if breached else '否',
            freight_local=round(freight, 2),
            ioss_vat_local=round(ioss_vat_total, 2),
            post_duty_local=round(post_duty_total, 2),
            post_clr_local=round(clr_fee_cfg, 2),
            post_vat_local=round(post_vat_total, 2),
            actual_tax_fee_local=round(actual_tax_fee, 2),
            hypo_jump_local=round(jump_local, 2),
            actual_jump_local=round(actual_jump_local, 2),
            actual_jump_cny=round(actual_jump_local * fx, 2),
            proc_cost_cny=round(proc_cost_cny_total, 2),
            ioss_profit_cny=round(ioss_profit_cny, 2),
            ioss_margin_pct=round(ioss_margin_pct, 2),
            direct_profit_cny=round(direct_profit_cny, 2),
            direct_margin_pct=round(direct_margin_pct, 2),
            profit_erosion_cny=round(profit_erosion_cny, 2),
            margin_erosion_pct=round(margin_erosion_pct, 2),
            can_split='是' if can_split else '否',
            split_extra_local=round(split_extra, 2),
            split_net_save_local=round(split_net_save_loc, 2),
            split_net_save_cny=round(split_net_save_cny, 2),
            local_fba_profit_cny=round(local_fba_profit_cny_total, 2),
            fba_vs_direct_gain_cny=round(local_fba_profit_cny_total - direct_profit_cny, 2),
            decision=decision,
            note=o['note'],
        ))
    return orders_out, lines_out


def compute_model3():
    fx_gbp = FX['GBP']
    batches = []
    events = []

    for b in UK_BATCHES:
        s = SKU_MAP[b['sku']]
        cif_unit = s['cif_gbp']
        cif_total = round(cif_unit * b['qty'], 2)
        duty_r = duty_rate_of(s, 'UK')
        vat_r = vat_rate_of(s['tax_cat'], 'UK')

        duty_gbp = round(cif_total * duty_r, 2)
        vat_base_gbp = cif_total + duty_gbp
        import_vat_gbp = round(vat_base_gbp * vat_r, 2)
        import_vat_cny = round(import_vat_gbp * fx_gbp, 2)
        duty_cny = round(duty_gbp * fx_gbp, 2)

        # 传统先缴后抵 75 天利息 vs PVA 0 天利息
        trad_interest_gbp = round(import_vat_gbp * CAP_COST_ANNUAL * (TRAD_VAT_DAYS / DAY_COUNT_BASE), 2)
        trad_interest_cny = round(trad_interest_gbp * fx_gbp, 2)
        pva_interest_gbp = 0.0
        saving_gbp = trad_interest_gbp - pva_interest_gbp
        saving_cny = trad_interest_cny

        cd = datetime.date.fromisoformat(b['clear_date'])
        rec_date = cd + datetime.timedelta(days=TRAD_VAT_DAYS)

        if vat_r == 0.0:
            pva_flag = '零税率无递延红利(0%)'
        elif vat_r < 0.20:
            pva_flag = f'低税率适度红利({int(vat_r*100)}%)'
        else:
            pva_flag = '高递延红利(20%)'

        batches.append(dict(
            bid=b['bid'], clear_date=b['clear_date'], recover_date=rec_date.isoformat(),
            sku=b['sku'], name=s['name'], tax_cat=s['tax_cat'], qty=b['qty'],
            ship_mode=b['ship_mode'],
            cif_unit_gbp=cif_unit, cif_total_gbp=cif_total,
            duty_rate=duty_r, duty_gbp=duty_gbp, duty_cny=duty_cny,
            vat_rate=vat_r, vat_base_gbp=round(vat_base_gbp, 2),
            import_vat_gbp=import_vat_gbp, import_vat_cny=import_vat_cny,
            trad_days=TRAD_VAT_DAYS, pva_days=PVA_VAT_DAYS,
            trad_interest_gbp=trad_interest_gbp, trad_interest_cny=trad_interest_cny,
            saving_gbp=round(saving_gbp, 2), saving_cny=round(saving_cny, 2),
            pva_flag=pva_flag, note=b['note'],
        ))

        if import_vat_gbp > 0:
            events.append((cd, '缴付占用', b['bid'], b['sku'], import_vat_gbp))
            events.append((rec_date, '退抵回笼', b['bid'], b['sku'], -import_vat_gbp))

    # 精确模拟在途资金占用时间轴（按日期汇总净变化再累加）
    by_date = {}
    for dt, kind, bid, sku, amt in events:
        by_date.setdefault(dt, []).append((kind, bid, sku, amt))

    timeline = []
    running = 0.0
    peak_gbp = 0.0
    peak_date = ''
    peak_active_batches = []
    active_set = set()

    for dt in sorted(by_date.keys()):
        day_items = by_date[dt]
        delta = sum(x[3] for x in day_items)
        for kind, bid, sku, amt in day_items:
            if kind == '缴付占用':
                active_set.add(bid)
            else:
                active_set.discard(bid)
        running = round(running + delta, 2)
        if running > peak_gbp:
            peak_gbp = running
            peak_date = dt.isoformat()
            peak_active_batches = sorted(active_set)
        desc = '；'.join(f"{k}:{bid}({sku}) {amt:+.2f} GBP" for k, bid, sku, amt in day_items)
        timeline.append(dict(
            date=dt.isoformat(),
            delta_gbp=round(delta, 2),
            concurrent_gbp=running,
            concurrent_cny=round(running * fx_gbp, 2),
            active_batches=','.join(sorted(active_set)) if active_set else '无',
            pva_concurrent_gbp=0.0,
            event_desc=desc,
        ))

    return batches, timeline, dict(
        peak_gbp=round(peak_gbp, 2),
        peak_cny=round(peak_gbp * fx_gbp, 2),
        peak_date=peak_date,
        peak_active_batches=peak_active_batches,
    )


# ============================================================
# 6. Excel 写入辅助
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r_idx, row in enumerate(rows, 3):
        for c_idx, val in enumerate(row, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    wrap_all(ws, min_row=2)
    autowidth(ws, widths)
    return ws


def build_attachments(m1_rows, m2_orders, m2_lines):
    # ---------- 附件01 欧洲14SKU基础售价成本与品类税率归类 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s_rows = []
    for s in SKUS:
        tname = TAX_CATS[s['tax_cat']][0]
        s_rows.append([
            s['sku'], s['name'], s['cat1'], s['cat2'], s['tax_cat'], tname,
            s['cost_cny'], s['head_eu_cny'], s['head_uk_cny'],
            s['cif_eur'], s['cif_gbp'], f"{s['comm']*100:.0f}%", s['splittable'],
        ])
    write_table(
        wb, 'SKU基础与成本', '棉朵BloomBaby 欧洲14核心SKU基础成本与税率归类（基准日2025-11-15）',
        ['SKU编码', '商品名称', '一级类目', '二级类目', '税务归类ID', '税务归类名称',
         '采购净成本(CNY)', '欧盟头程(CNY)', '英国头程(CNY)',
         '申报CIF(EUR)', '申报CIF(GBP)', '平台佣金率', '直发是否可拆单'],
        s_rows, [12, 24, 10, 14, 13, 20, 14, 14, 14, 13, 13, 11, 14],
    )

    site_rows = []
    for s in SKUS:
        for site in SITES:
            ccy = SITE_CCY[site]
            site_rows.append([
                site, ccy, s['sku'], s['name'], s['tax_cat'],
                s['prices'][site], s['fba'][site], s['vol'][site],
                '20%（旧错误粗估基线）',
            ])
    write_table(
        wb, '四站点售价与FBA费明细', '14 SKU × 4站点(DE/FR/IT/UK)含税售价、FBA尾程费与近30天销量',
        ['站点', '币种', 'SKU编码', '商品名称', '税务归类ID',
         '含税售价(当地币)', 'FBA尾程费(当地币)', '近30天销量(件)', '历史粗估对比口径'],
        site_rows, [8, 8, 12, 24, 13, 16, 16, 14, 22],
    )

    write_table(
        wb, '口径说明', '附件01字段口径说明',
        ['字段', '说明'], [
            ['含税售价', 'Amazon EU/UK 前台展示的含消费国 VAT 零售标价（EUR/GBP）'],
            ['采购净成本', '已扣13%国内出口退税后的出厂不含税净采购成本（CNY/件）'],
            ['头程运费', '至欧盟(DE/FR/IT)及英国(UK)FBA仓的干线海运/铁路分摊头程（CNY/件）'],
            ['申报CIF', '进口清关单件完税申报货值，作为FBA关税及UK PVA进口VAT计算基数'],
            ['平台佣金率', 'Amazon站点佣金按含税售价计提；具体适用VAT税率请按税务归类ID查附件02'],
            ['历史粗估口径', '运营历史按全站点统一20% VAT粗估，未区分UK 0%/5%及EU 5.5%/7%/10%/22%'],
        ], [18, 92],
    )
    wb.save(os.path.join(ATT, '附件01_欧洲14SKU基础售价成本与品类税率归类.xlsx'))

    # ---------- 附件02 欧盟与英国VAT差异税率与汇率政策表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    vat_rows = []
    for tc, (tname, rates, desc) in TAX_CATS.items():
        vat_rows.append([
            tc, tname,
            f"{rates['DE']*100:.1f}%", f"{rates['FR']*100:.1f}%",
            f"{rates['IT']*100:.1f}%", f"{rates['UK']*100:.1f}%", desc,
        ])
    write_table(
        wb, 'VAT差异税率矩阵', '欧洲四国(DE/FR/IT/UK)分品类VAT法定适用税率矩阵（2025-11-15生效）',
        ['税务归类ID', '归类名称', 'DE税率', 'FR税率', 'IT税率', 'UK税率', '适用边界说明'],
        vat_rows, [14, 22, 10, 10, 10, 10, 64],
    )

    duty_rows = []
    for s in SKUS:
        duty_rows.append([
            s['sku'], s['name'], s['tax_cat'],
            f"{s['eu_duty']*100:.1f}%", f"{s['uk_duty']*100:.1f}%",
            '≤€150免税 / >€150按CIF征', '≤£135免税 / >£135按CIF征',
        ])
    write_table(
        wb, '进口关税率表', '欧盟TARIC与英国UKGT分SKU最惠国(MFN)进口关税率',
        ['SKU编码', '商品名称', '税务归类ID', 'EU关税率', 'UK关税率', 'EU直发征税口径', 'UK直发征税口径'],
        duty_rows, [12, 24, 13, 11, 11, 26, 26],
    )

    write_table(
        wb, '汇率与资金政策参数', '汇率基线与资金成本参数表（2025-11-15）',
        ['参数名称', '取值', '单位/口径', '适用范围'], [
            ['EUR/CNY 政策汇率', 7.80, 'CNY per EUR', 'DE/FR/IT 站点统一折算人民币基线'],
            ['GBP/CNY 政策汇率', 9.15, 'CNY per GBP', 'UK 站点统一折算人民币基线'],
            ['历史粗估对比VAT税率', '20.0%', '统一假设税率', '用于识别虚高/虚低毛利误判SKU'],
            ['误判毛利偏差阈值', '1.0 pct', '|粗估净毛利率 - 真实净毛利率|', '≥+1.0pct判虚高预警；≤-1.0pct判虚低错杀'],
            ['企业年化资金成本率', '8.0%', '年化利率(按365天计息)', '英国 PVA 递延现金流利息节省测算'],
            ['传统口岸VAT回笼周期', 75, '自然日', '先缴后抵至季度退抵到账占用周期'],
            ['PVA递延VAT占用周期', 0, '自然日', 'VAT报表中销项与进项同步记账无现金流垫付'],
        ], [24, 14, 24, 56],
    )
    wb.save(os.path.join(ATT, '附件02_欧盟与英国VAT差异税率与汇率政策表.xlsx'))

    # ---------- 附件03 跨境直发订单与€150_£135阈值测试明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ord_rows = []
    for o in DIRECT_ORDERS:
        ccy = SITE_CCY[o['site']]
        sku_str = ' + '.join(f"{sku}×{q}" for sku, q in o['items'])
        gross = sum(SKU_MAP[sku]['prices'][o['site']] * q for sku, q in o['items'])
        ord_rows.append([
            o['oid'], o['site'], ccy, o['channel'], o['order_mode'], sku_str,
            round(gross, 2), o['freight_local'], o['split_extra_local'], o['note'],
        ])
    write_table(
        wb, '直发测试订单汇总', '跨境直发（独立站/FBM）12票阈值测试订单原始输入表',
        ['订单号', '目的国', '币种', '直发渠道', '测试场景类型', '商品组合',
         '买家含税实付(当地币)', '跨境直发运费(当地币)', '拆单增补运费(当地币)', '测试备注'],
        ord_rows, [10, 8, 8, 16, 18, 28, 18, 18, 18, 48],
    )

    line_rows = []
    for o in DIRECT_ORDERS:
        site = o['site']
        ccy = SITE_CCY[site]
        for sku_code, qty in o['items']:
            s = SKU_MAP[sku_code]
            line_rows.append([
                o['oid'], site, ccy, sku_code, s['name'], s['tax_cat'], qty,
                s['prices'][site], round(s['prices'][site] * qty, 2),
                s['cost_cny'], round(s['cost_cny'] * qty, 2), s['splittable'],
            ])
    write_table(
        wb, '直发订单商品明细', '直发测试订单逐行商品明细（按不含税货值汇总判定阈值）',
        ['订单号', '目的国', '币种', 'SKU编码', '商品名称', '税务归类ID', '数量',
         '含税单价(当地币)', '含税小计(当地币)', '单件采购净成本(CNY)', '行采购成本合计(CNY)', '是否可拆单'],
        line_rows, [10, 8, 8, 12, 24, 13, 8, 15, 15, 18, 18, 12],
    )

    write_table(
        wb, '直发清关阈值政策', 'EU €150 (IOSS) 与 UK £135 直发清关规则、代理费及渠道费率表',
        ['适用区域', '法定阈值(不含VAT货值)', '临界预警下限(95%)', '商业清关代理费', '渠道交易费率', '≤阈值口径', '>阈值口径'], [
            ['EU (DE/FR/IT)', '€150.00', '€142.50', '€18.00 / 票',
             'Shopify 2.5% / FBM 15.0%',
             'IOSS电子清关：免关税、免代理费；VAT=不含VAT货值×VAT率',
             'IOSS失效转商业清关：关税=(货值+运费)×关税率；代理费€18；VAT=(货值+运费+关税)×VAT率'],
            ['UK', '£135.00', '£128.25', '£15.00 / 票',
             'Shopify 2.5% / FBM 15.0%',
             '低值代扣通道：免关税、免代理费；VAT=不含VAT货值×VAT率',
             '转商业清关：关税=(货值+运费)×关税率；代理费£15；VAT=(货值+运费+关税)×VAT率'],
        ], [16, 20, 18, 16, 24, 42, 54],
    )
    wb.save(os.path.join(ATT, '附件03_跨境直发订单与€150_£135阈值测试明细.xlsx'))

    # ---------- 附件04 英国FBA补货清关货值与PVA资金占用明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    b_rows = []
    for b in UK_BATCHES:
        s = SKU_MAP[b['sku']]
        cif_tot = round(s['cif_gbp'] * b['qty'], 2)
        b_rows.append([
            b['bid'], b['clear_date'], b['sku'], s['name'], s['tax_cat'], b['qty'],
            s['cif_gbp'], cif_tot, b['ship_mode'], TRAD_VAT_DAYS, PVA_VAT_DAYS, b['note'],
        ])
    write_table(
        wb, 'UK补货批次明细', '英国站 Q4 8批次 FBA 补货清关申报货值与 PVA 测试明细',
        ['批次号', '预计清关日期', 'SKU编码', '商品名称', '税务归类ID', '补货数量(件)',
         '单件CIF(GBP)', '批次CIF总货值(GBP)', '头程物流方式', '传统先缴后抵天数', 'PVA递延天数', '批次说明'],
        b_rows, [10, 13, 12, 24, 13, 12, 13, 16, 14, 16, 14, 48],
    )

    write_table(
        wb, 'PVA政策与资金成本参数', '英国 PVA（Postponed VAT Accounting）递延政策说明',
        ['项目', '口径/数值', '业务说明'], [
            ['PVA 适用范围', '英国进口VAT递延记账', '适用于所有进口至英国本土仓/FBA的商业补货批次'],
            ['进口VAT税基', '批次CIF总货值 + 英国进口关税', '与英国海关C79/PVA月度账单口径一致'],
            ['进口关税边界', 'PVA 仅递延 VAT，不递延关税', '英国进口关税仍需按批次在清关时点通过递延账户或货代缴纳'],
            ['零税率SKU边界', 'UK 0% 零税率 SKU 进口VAT=£0', '零税率商品本身无进口VAT现金流垫付，因此PVA递延利息红利=£0'],
            ['资金成本与天数', '年化8.0% / 365天基准；传统75天 vs PVA 0天', '财务利息节省 = 进口VAT × 8.0% × 75 ÷ 365'],
            ['峰值占用口径', '按清关日+75天回笼时间轴逐日累计在途未抵扣VAT', '用于测算传统模式下Q4实际峰值现金流压力'],
        ], [18, 36, 60],
    )
    wb.save(os.path.join(ATT, '附件04_英国FBA补货清关货值与PVA资金占用明细.xlsx'))

    # ---------- 附件05 欧洲跨境税费与PVA现金流测算口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['TAX-EU-01', '汇率统一基线', 'EUR/CNY=7.80、GBP/CNY=9.15（2025-11-15基准）；所有跨站人民币对比及汇总统一按此汇率折算。', '附件02'],
        ['TAX-EU-02', '含税价反算VAT与净收', '不含税售价=含税售价÷(1+适用VAT率)；销项VAT=含税售价-不含税售价；平台佣金=含税售价×佣金率；到手净收入=不含税售价-平台佣金-FBA尾程费。', '附件01/02'],
        ['TAX-EU-03', '全成本与净毛利率', 'FBA单件全成本(CNY)=采购净成本+对应区域头程+(申报CIF×站点关税率×汇率)；单件净利(CNY)=到手净收入(CNY)-单件全成本(CNY)；销售净毛利率=单件净利(CNY)÷不含税售价(CNY)。', '附件01/02'],
        ['TAX-EU-04', '20%粗估误判识别', '对照组按统一20% VAT重算不含税售价与净毛利率。毛利率偏差=粗估净毛利率-真实净毛利率。偏差≥+1.0pct判「虚高毛利预警」(IT 22%)；偏差≤-1.0pct判「虚低毛利错杀」(UK 0%/5%及EU优惠税率)；否则判「偏差可控」(DE 19%/FR/UK 20%)。', '附件01/02'],
        ['TAX-IOSS-01', '直发阈值判定基准', 'EU IOSS 阈值=€150.00，UK 低值阈值=£135.00，均以包裹内商品合计不含VAT货值为准(不含单独列明国际运费)；处于[95%,100%]阈值区间(€142.50~€150/£128.25~£135)触发汇率预警。', '附件03'],
        ['TAX-IOSS-02', '阈值前后税费计算', '≤阈值：免关税、免代理费，IOSS VAT=Σ(行不含VAT货值×行VAT率)；>阈值：关税=Σ[(行货值+分摊运费)×关税率]，清关代理费EU €18/UK £15，进口VAT=Σ[(行货值+分摊运费+关税)×行VAT率]，运费按行不含VAT货值比例分摊。', '附件02/03'],
        ['TAX-IOSS-03', '阶跃跳变与毛利吞噬', '单位/单票税费跳变=关税+代理费+(超线进口VAT-IOSS基线VAT)；在含税包邮直发下由卖家承担，直发净利(CNY)=[(含税实付-实际总税费-含税实付×渠道费率-直发运费)×汇率]-采购总成本(CNY)，其中Shopify独立站支付通道费2.5%、Amazon FBM直发佣金15.0%。', '附件03'],
        ['TAX-IOSS-04', '拆单与切仓决策树', '未超线且<95%→「维持直发(IOSS/低值)」；[95%,100%]→「临近阈值汇率预警」；已超线且订单件数≥2且每单品不含VAT货值均≤阈值(可拆包压回阈值内)且(跳变税费>拆单增补运费)→「临界拆单(走IOSS)」；否则(单件即超阈值不可拆)→「本地仓切仓(FBA)」。', '附件01/03'],
        ['TAX-PVA-01', 'UK进口VAT计算', '英国补货批次进口关税=批次CIF总货值×UK关税率；进口VAT=(批次CIF总货值+进口关税)×UK适用VAT率。', '附件02/04'],
        ['TAX-PVA-02', 'PVA利息节省公式', '传统先缴后抵占用75天，PVA占用0天；单批财务利息节省(GBP)=进口VAT×8.0%×(75÷365)，按9.15折算CNY。', '附件02/04'],
        ['TAX-PVA-03', '峰值在途资金占用', '按各批次清关日(+进口VAT)与清关日+75天(-进口VAT)构造逐日时间轴，取Q4在途未抵扣进口VAT余额最大值作为传统模式现金流峰值占用额。', '附件04'],
        ['TAX-PVA-04', '零税率与关税边界', 'UK 0%零税率SKU(SW-01睡袋/CM-Winter服饰/食品奶粉)进口VAT=£0，无PVA递延红利；且PVA仅递延进口VAT，不递延进口关税，关税仍须当期缴纳。', '附件02/04'],
    ]
    write_table(
        wb, '测算规则总表', '欧洲跨境税费与PVA现金流测算规则总表（TAX-EU / TAX-IOSS / TAX-PVA）',
        ['规则编号', '规则名称', '规则公式与执行口径', '依据附件'], rules, [14, 22, 92, 14],
    )

    write_table(
        wb, '异常与决策判定标准', '三类核心模型异常标签与业务判定矩阵',
        ['所属模型', '判定标签', '触发条件', '建议动作'], [
            ['VAT税负误判', '虚高毛利预警', '粗估净毛利率 - 真实净毛利率 ≥ +1.0 pct', '立即调高售价或重核促销折扣底线（重点IT 22% SKU）'],
            ['VAT税负误判', '虚低毛利错杀', '粗估净毛利率 - 真实净毛利率 ≤ -1.0 pct', '释放真实毛利空间用于投放/促销让利（UK 0%/5%、EU优惠税率）'],
            ['VAT税负误判', '偏差可控', '|粗估净毛利率 - 真实净毛利率| < 1.0 pct', '维持常规核价，定期校对汇率与佣金'],
            ['直发阈值跳变', '临界拆单(走IOSS)', '货值>阈值、可拆单、且跳变税费>拆单增补运费', '独立站/ERP配置自动拆包规则，将单票货值压回≤€150/£135'],
            ['直发阈值跳变', '本地仓切仓(FBA)', '货值>阈值且单件不可拆单（或拆单不划算）', '停用直发，切入DE/UK FBA本地仓履约'],
            ['直发阈值跳变', '临近阈值汇率预警', '货值处于[95%,100%]阈值区间', '设置结账上限拦截或预留5%汇率缓冲避免误触发清关'],
            ['英国PVA递延', '零税率无递延红利(0%)', 'UK适用VAT税率=0%', '正常清关零税申报，重点优化12%服装关税而非PVA'],
            ['英国PVA递延', '高递延红利(20%)/适度红利(5%)', 'UK适用VAT税率=20%或5%', '全部切换PVA月度账单同步抵扣，释放75天占用现金流'],
        ], [16, 22, 42, 54],
    )

    write_table(
        wb, '台账字段字典', '交付物可审计台账字段与血缘字典',
        ['工作表', '关键字段', '数据来源与复算依据'], [
            ['执行摘要与核心结论', '各站点汇总/误判统计/直发结论/PVA总省息', '由其余明细表动态聚合'],
            ['VAT差异与净收入测算', '56行SKU×站点税前售价/VAT/净收/全成本/净毛利/偏差', '附件01+附件02+TAX-EU-01~04'],
            ['20%粗估误判与跨站对比', '误判预警清单与跨品类/跨站点同价带对标', '由VAT差异表筛选与交叉对比'],
            ['直发阈值€150_£135跳变测算', '12票直发货值/跳变税费/毛利吞噬/拆单收益/切仓对比', '附件03+附件02+TAX-IOSS-01~04'],
            ['英国PVA递延现金流测算', '8批UK补货CIF/关税/进口VAT/利息节省/边界标记', '附件04+附件02+TAX-PVA-01~04'],
            ['PVA在途占用峰值时间轴', '9-20至翌年2-11逐事件在途占用余额与峰值标记', '附件04+TAX-PVA-03'],
        ], [24, 42, 50],
    )
    wb.save(os.path.join(ATT, '附件05_欧洲跨境税费与PVA现金流测算口径.xlsx'))


# ============================================================
# 7. 交付物：欧洲站跨境税费与PVA现金流测算台账.xlsx（7 sheet）
# ============================================================
def build_deliverable(m1_rows, m2_orders, m2_lines, m3_batches, m3_timeline, m3_peak):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 聚合指标供摘要表使用
    site_stats = {}
    for site in SITES:
        sub = [r for r in m1_rows if r['site'] == site]
        rev_cny = sum(r['monthly_net_rev_cny'] for r in sub)
        vat_cny = sum(r['monthly_vat_cny'] for r in sub)
        prof_cny = sum(r['monthly_profit_cny'] for r in sub)
        bias_cny = sum(r['monthly_profit_bias_cny'] for r in sub)
        over_n = sum(1 for r in sub if r['flag'] == '虚高毛利预警')
        under_n = sum(1 for r in sub if r['flag'] == '虚低毛利错杀')
        site_stats[site] = dict(
            rev_cny=round(rev_cny, 2), vat_cny=round(vat_cny, 2),
            prof_cny=round(prof_cny, 2), bias_cny=round(bias_cny, 2),
            over_n=over_n, under_n=under_n,
        )

    tot_rev = sum(v['rev_cny'] for v in site_stats.values())
    tot_vat = sum(v['vat_cny'] for v in site_stats.values())
    tot_prof = sum(v['prof_cny'] for v in site_stats.values())
    tot_bias = sum(v['bias_cny'] for v in site_stats.values())

    breach_orders = [o for o in m2_orders if o['breached'] == '是']
    split_orders = [o for o in m2_orders if o['decision'] == '临界拆单(走IOSS)']
    fba_switch_orders = [o for o in m2_orders if o['decision'] == '本地仓切仓(FBA)']
    warn_orders = [o for o in m2_orders if o['decision'] == '临近阈值汇率预警']
    keep_orders = [o for o in m2_orders if o['decision'] == '维持直发(IOSS/低值)']

    tot_uk_cif = round(sum(b['cif_total_gbp'] for b in m3_batches), 2)
    tot_uk_duty = round(sum(b['duty_gbp'] for b in m3_batches), 2)
    tot_uk_vat_gbp = round(sum(b['import_vat_gbp'] for b in m3_batches), 2)
    tot_uk_vat_cny = round(sum(b['import_vat_cny'] for b in m3_batches), 2)
    tot_sav_gbp = round(sum(b['saving_gbp'] for b in m3_batches), 2)
    tot_sav_cny = round(sum(b['saving_cny'] for b in m3_batches), 2)

    # Sheet 1: 执行摘要与核心结论
    exec_rows = [
        ['一、欧洲四站VAT差异与净收入', '月度不含税净销售额合计(CNY)', f"{tot_rev:,.2f}", '14 SKU × 4站点(56行)按真实VAT反算，EUR=7.80 / GBP=9.15'],
        ['一、欧洲四站VAT差异与净收入', '月度销项VAT税额合计(CNY)', f"{tot_vat:,.2f}", 'DE/FR/IT/UK 差异税率实缴销项税'],
        ['一、欧洲四站VAT差异与净收入', '月度税后净利合计(CNY)', f"{tot_prof:,.2f}", '已扣平台佣金、FBA尾程、采购、头程及进口关税'],
        ['一、欧洲四站VAT差异与净收入', '20%粗估误判SKU×站点数', f"虚高{sum(v['over_n'] for v in site_stats.values())}条 / 虚低{sum(v['under_n'] for v in site_stats.values())}条",
         f"月度净利净偏差合计 {tot_bias:+,.2f} CNY（正=虚高，负=错杀；DE 19%偏差<1pct可控）"],
        ['二、直发€150/£135阈值跳变', '12票测试订单分布', f"超阈值{len(breach_orders)}票 / 预警{len(warn_orders)}票 / 安全{len(keep_orders)}票",
         f"决策分布：临界拆单{len(split_orders)}票、本地仓切仓{len(fba_switch_orders)}票、预警{len(warn_orders)}票、维持直发{len(keep_orders)}票"],
        ['二、直发€150/£135阈值跳变', '超线6票直发额外税费跳变合计(CNY)', f"{sum(o['actual_jump_cny'] for o in breach_orders):,.2f}",
         f"含关税+清关代理费(€18/£15)+VAT税基扩张；可拆单3票净省 {sum(o['split_net_save_cny'] for o in split_orders):,.2f} CNY"],
        ['二、直发€150/£135阈值跳变', '不可拆大件切FBA净利增益(CNY)', f"{sum(o['fba_vs_direct_gain_cny'] for o in fba_switch_orders):+,.2f}",
         'DS-09(UK CS-200) / DS-10(DE BB-1000) / DS-11(UK BB-1000) 切换FBA相比直发DDP显著增利'],
        ['三、英国PVA递延现金流', 'Q4 8批次补货CIF总货值(GBP)', f"{tot_uk_cif:,.2f}", f"进口关税合计 £{tot_uk_duty:,.2f}（不享受PVA递延）"],
        ['三、英国PVA递延现金流', 'Q4累计进口VAT总额', f"£{tot_uk_vat_gbp:,.2f} (¥{tot_uk_vat_cny:,.2f})", '含20%标准5批、5%低税率1批(CS-200)、0%零税率2批(SW-01/含边界校验)'],
        ['三、英国PVA递延现金流', '传统模式峰值在途占用额', f"£{m3_peak['peak_gbp']:,.2f} (¥{m3_peak['peak_cny']:,.2f})",
         f"峰值日 {m3_peak['peak_date']}，在途批：{','.join(m3_peak['peak_active_batches'])}；启用PVA后峰值降至 £0"],
        ['三、英国PVA递延现金流', 'Q4财务利息节省合计(8.0%/年·75天)', f"£{tot_sav_gbp:,.2f} (¥{tot_sav_cny:,.2f})", 'UK-B06(SW-01 0%睡袋)进口VAT=£0，PVA节省=£0边界判定成立'],
    ]
    for site in SITES:
        st = site_stats[site]
        exec_rows.append([
            f'分站点汇总-{site}', f'{site}月度净销/VAT/净利(CNY)',
            f"{st['rev_cny']:,.0f} / {st['vat_cny']:,.0f} / {st['prof_cny']:,.0f}",
            f"20%粗估月度净利偏差 {st['bias_cny']:+,.2f} CNY（虚高{st['over_n']}条，虚低{st['under_n']}条）"
        ])
    write_table(
        wb, '执行摘要与核心结论', '棉朵BloomBaby 欧洲四站跨境税费与PVA现金流测算执行摘要（2025-11-15）',
        ['模块', '核心指标', '测算结果', '口径与业务结论'], exec_rows, [24, 30, 28, 68],
    )

    # Sheet 2: VAT差异与净收入测算 (56 rows)
    m1_table = []
    for r in m1_rows:
        m1_table.append([
            r['site'], r['ccy'], r['sku'], r['name'], r['tax_cat'], r['gross'],
            f"{r['vat_rate']*100:.1f}%", r['ex_vat_loc'], r['vat_loc'], f"{r['vat_share_pct']:.2f}%",
            r['comm_loc'], r['fba_loc'], r['proceeds_loc'], r['proceeds_cny'],
            r['duty_cny'], r['total_cost_cny'], r['profit_cny'], f"{r['margin_pct']:.2f}%",
            f"{r['flat_margin_pct']:.2f}%", f"{r['margin_bias_pct']:+.2f}pct",
            r['profit_bias_cny'], r['vol'], r['monthly_profit_bias_cny'], r['flag'],
        ])
    write_table(
        wb, 'VAT差异与净收入测算', '14 SKU × 4站点含税价反算净收入、VAT税负与20%粗估偏差明细（共56行）',
        ['站点', '币种', 'SKU编码', '商品名称', '税务归类', '含税售价', '真实VAT率',
         '不含税售价(当地)', 'VAT税额(当地)', 'VAT占含税价%', '平台佣金(当地)', 'FBA费(当地)',
         '到手净收(当地)', '到手净收(CNY)', '进口关税(CNY)', '全成本(CNY)', '单件净利(CNY)',
         '真实净毛利率', '20%粗估净毛利率', '毛利率偏差', '单件净利偏差(CNY)',
         '月销量', '月度净利偏差(CNY)', '误判标记'],
        m1_table, [7, 7, 11, 22, 13, 10, 10, 14, 12, 12, 12, 11, 13, 13, 12, 12, 12, 12, 14, 12, 14, 9, 15, 14],
    )

    # Sheet 3: 20%粗估误判与跨站对比
    mis_rows = []
    for r in m1_rows:
        if r['flag'] != '偏差可控':
            reason = ('IT标准税率22%>20%导致20%粗估少扣VAT，虚高净收与毛利'
                      if r['flag'] == '虚高毛利预警'
                      else f"{r['site']}适用{r['vat_rate']*100:.1f}%优惠/零税率<20%，20%粗估多扣VAT导致错杀毛利")
            mis_rows.append([
                r['flag'], r['site'], r['sku'], r['name'], r['gross'],
                f"{r['vat_rate']*100:.1f}%", f"{r['margin_pct']:.2f}%", f"{r['flat_margin_pct']:.2f}%",
                f"{r['margin_bias_pct']:+.2f}pct", f"{r['profit_bias_cny']:+.2f}",
                r['vol'], f"{r['monthly_profit_bias_cny']:+,.2f}", reason,
            ])
    write_table(
        wb, '20%粗估误判与跨站对比', '20%统一粗估导致的误判SKU×站点预警清单（|偏差|≥1.0pct）',
        ['误判类型', '站点', 'SKU编码', '商品名称', '含税售价', '真实VAT率',
         '真实净毛利率', '20%粗估毛利率', '毛利率偏差', '单件净利偏差(CNY)',
         '月销量', '月度利润偏差(CNY)', '成因与业务动作'],
        mis_rows, [14, 7, 11, 22, 10, 10, 12, 13, 11, 15, 9, 16, 48],
    )

    # Sheet 4: 直发阈值€150_£135跳变测算
    m2_table = []
    for o in m2_orders:
        m2_table.append([
            o['oid'], o['site'], o['ccy'], o['channel'], o['sku_summary'],
            o['gross_total'], o['goods_ex_vat'], o['thresh'], f"{o['thresh_ratio_pct']:.1f}%",
            o['breached'], o['freight_local'], o['ioss_vat_local'],
            o['post_duty_local'] if o['breached'] == '是' else 0.0,
            o['post_clr_local'] if o['breached'] == '是' else 0.0,
            o['post_vat_local'] if o['breached'] == '是' else o['ioss_vat_local'],
            o['actual_jump_local'], o['actual_jump_cny'],
            f"{o['ioss_margin_pct']:.2f}%", f"{o['direct_margin_pct']:.2f}%",
            f"{o['margin_erosion_pct']:+.2f}pct", o['direct_profit_cny'],
            o['can_split'], o['split_extra_local'], o['split_net_save_cny'],
            o['local_fba_profit_cny'], o['fba_vs_direct_gain_cny'], o['decision'],
        ])
    write_table(
        wb, '直发阈值€150_£135跳变测算', '12票跨境直发订单 €150(EU IOSS) / £135(UK) 阈值跳变与拆单/切仓决策表',
        ['订单号', '目的国', '币种', '渠道', '商品组合', '含税实付', '不含VAT货值',
         '法定阈值', '阈值占比', '是否超线', '直发运费', '基线IOSS VAT',
         '实缴关税', '商业清关费', '实缴VAT', '税费跳变(当地)', '税费跳变(CNY)',
         '基线IOSS毛利率', '实际直发毛利率', '毛利吞噬pct', '实际直发净利(CNY)',
         '可拆单', '拆单增补运费', '拆单净收益(CNY)', '本地FBA净利(CNY)', '切FBA增益(CNY)', '最终决策'],
        m2_table, [9, 7, 7, 15, 24, 10, 12, 10, 10, 9, 10, 12, 10, 11, 10, 13, 13, 13, 13, 12, 14, 8, 12, 13, 14, 13, 18],
    )

    # Sheet 5: 英国PVA递延现金流测算
    m3_table = []
    for b in m3_batches:
        m3_table.append([
            b['bid'], b['clear_date'], b['recover_date'], b['sku'], b['name'], b['qty'],
            b['cif_total_gbp'], f"{b['duty_rate']*100:.1f}%", b['duty_gbp'],
            f"{b['vat_rate']*100:.1f}%", b['vat_base_gbp'], b['import_vat_gbp'], b['import_vat_cny'],
            b['trad_days'], b['pva_days'], b['trad_interest_gbp'], b['saving_gbp'], b['saving_cny'],
            b['pva_flag'], b['note'],
        ])
    write_table(
        wb, '英国PVA递延现金流测算', '英国站 Q4 8批次补货进口VAT占用与PVA递延利息节省台账（8.0%/年·75天）',
        ['批次号', '清关日期', '传统回笼日期', 'SKU编码', '商品名称', '补货件数',
         'CIF总货值(GBP)', 'UK关税率', '进口关税(GBP)', 'UK VAT率', '进口VAT税基(GBP)',
         '进口VAT(GBP)', '进口VAT(CNY)', '传统占用天', 'PVA占用天',
         '传统利息成本(GBP)', 'PVA省息(GBP)', 'PVA省息(CNY)', '递延红利判定', '边界与备注'],
        m3_table, [10, 12, 12, 11, 22, 10, 14, 10, 12, 10, 15, 13, 13, 11, 10, 15, 12, 12, 22, 42],
    )

    # Sheet 6: PVA在途占用峰值时间轴
    tl_table = []
    for t in m3_timeline:
        is_pk = '【Q4峰值】' if t['date'] == m3_peak['peak_date'] else '—'
        tl_table.append([
            t['date'], t['delta_gbp'], t['concurrent_gbp'], t['concurrent_cny'],
            t['active_batches'], t['pva_concurrent_gbp'], is_pk, t['event_desc'],
        ])
    write_table(
        wb, 'PVA在途占用峰值时间轴', '传统先缴后抵75天现金流在途占用时间轴 vs PVA 0占用对比',
        ['事件日期', '当日净变动(GBP)', '传统模式在途占用(GBP)', '传统模式在途占用(CNY)',
         '在途未回笼批次', 'PVA在途占用(GBP)', '峰值标记', '当日清关/回笼明细'],
        tl_table, [12, 15, 18, 18, 30, 15, 12, 56],
    )

    # Sheet 7: 口径与规则核验
    cal_rows = [
        ['TAX-EU-01', '政策汇率', f"EUR/CNY={FX['EUR']:.2f}, GBP/CNY={FX['GBP']:.2f}", '已执行(56/56行及直发/PVA全部对齐)'],
        ['TAX-EU-02/03', '含税价反算与净毛利', '不含税价=含税价/(1+VAT率)；到手净收=不含税价-含税价×佣金率-FBA费；全成本=采购+头程+关税', '已执行(56/56行复算)'],
        ['TAX-EU-04', '20%粗估误判', f"阈值±1.0pct：虚高{sum(v['over_n'] for v in site_stats.values())}条(全IT 22%)，虚低{sum(v['under_n'] for v in site_stats.values())}条(UK 0%/5%及EU优惠税率)", '已核验'],
        ['TAX-IOSS-01~04', '€150/£135阈值跳变', f"12票直发：超线{len(breach_orders)}票(拆单{len(split_orders)}票、切FBA{len(fba_switch_orders)}票)，预警{len(warn_orders)}票，安全{len(keep_orders)}票", '已核验'],
        ['TAX-PVA-01~04', '英国PVA现金流与边界', f"8批累计进口VAT £{tot_uk_vat_gbp:,.2f}，传统峰值£{m3_peak['peak_gbp']:,.2f}(于{m3_peak['peak_date']})，Q4省息£{tot_sav_gbp:,.2f}(¥{tot_sav_cny:,.2f})；0%SKU无红利且关税不递延", '已核验'],
        ['数据血缘', '端到端可复算链路', '附件01(SKU与售价) + 附件02(VAT/关税/汇率) + 附件03(12直发订单) + 附件04(8 UK补货批) + 附件05(12条规则)', '100%可复算'],
    ]
    write_table(
        wb, '口径与规则核验', '测算口径与规则执行核验清单',
        ['规则编号', '核验项', '核心口径与复算结果', '核验状态'], cal_rows, [16, 22, 86, 28],
    )

    wb.save(os.path.join(DEL, DELIV_NAME))


def build_stats(m1_rows, m2_orders, m3_batches, m3_peak):
    site_summary = {}
    for site in SITES:
        sub = [r for r in m1_rows if r['site'] == site]
        site_summary[site] = dict(
            sku_count=len(sub),
            monthly_net_rev_cny=round(sum(r['monthly_net_rev_cny'] for r in sub), 2),
            monthly_vat_cny=round(sum(r['monthly_vat_cny'] for r in sub), 2),
            monthly_profit_cny=round(sum(r['monthly_profit_cny'] for r in sub), 2),
            monthly_profit_bias_cny=round(sum(r['monthly_profit_bias_cny'] for r in sub), 2),
            overestimated_count=sum(1 for r in sub if r['flag'] == '虚高毛利预警'),
            underestimated_count=sum(1 for r in sub if r['flag'] == '虚低毛利错杀'),
            controlled_count=sum(1 for r in sub if r['flag'] == '偏差可控'),
        )

    over_list = [f"{r['sku']}@{r['site']}" for r in m1_rows if r['flag'] == '虚高毛利预警']
    under_list = [f"{r['sku']}@{r['site']}" for r in m1_rows if r['flag'] == '虚低毛利错杀']

    breach = [o for o in m2_orders if o['breached'] == '是']
    split_list = [o for o in m2_orders if o['decision'] == '临界拆单(走IOSS)']
    fba_list = [o for o in m2_orders if o['decision'] == '本地仓切仓(FBA)']
    warn_list = [o for o in m2_orders if o['decision'] == '临近阈值汇率预警']
    keep_list = [o for o in m2_orders if o['decision'] == '维持直发(IOSS/低值)']

    zero_batches = [b for b in m3_batches if b['vat_rate'] == 0.0]
    reduced_batches = [b for b in m3_batches if 0.0 < b['vat_rate'] < 0.20]
    std_batches = [b for b in m3_batches if b['vat_rate'] >= 0.20]

    return dict(
        tid=TID,
        anchor_date=ANCHOR_DATE,
        fx=FX,
        skus_count=len(SKUS),
        sku_site_rows=len(m1_rows),
        model1_vat_structure=dict(
            site_summary=site_summary,
            total_monthly_net_rev_cny=round(sum(v['monthly_net_rev_cny'] for v in site_summary.values()), 2),
            total_monthly_vat_cny=round(sum(v['monthly_vat_cny'] for v in site_summary.values()), 2),
            total_monthly_profit_cny=round(sum(v['monthly_profit_cny'] for v in site_summary.values()), 2),
            total_monthly_profit_bias_cny=round(sum(v['monthly_profit_bias_cny'] for v in site_summary.values()), 2),
            overestimated_count=len(over_list),
            underestimated_count=len(under_list),
            overestimated_items=over_list,
            underestimated_items=under_list,
            rows=m1_rows,
        ),
        model2_ioss_uk_threshold=dict(
            order_count=len(m2_orders),
            breach_count=len(breach),
            split_oids=[o['oid'] for o in split_list],
            fba_switch_oids=[o['oid'] for o in fba_list],
            warn_oids=[o['oid'] for o in warn_list],
            keep_oids=[o['oid'] for o in keep_list],
            total_jump_cny=round(sum(o['actual_jump_cny'] for o in breach), 2),
            total_erosion_cny=round(sum(o['profit_erosion_cny'] for o in breach), 2),
            total_split_save_cny=round(sum(o['split_net_save_cny'] for o in split_list), 2),
            total_fba_gain_cny=round(sum(o['fba_vs_direct_gain_cny'] for o in fba_list), 2),
            orders=m2_orders,
        ),
        model3_uk_pva=dict(
            batch_count=len(m3_batches),
            cap_cost_annual=CAP_COST_ANNUAL,
            trad_days=TRAD_VAT_DAYS,
            total_cif_gbp=round(sum(b['cif_total_gbp'] for b in m3_batches), 2),
            total_duty_gbp=round(sum(b['duty_gbp'] for b in m3_batches), 2),
            total_duty_cny=round(sum(b['duty_cny'] for b in m3_batches), 2),
            total_import_vat_gbp=round(sum(b['import_vat_gbp'] for b in m3_batches), 2),
            total_import_vat_cny=round(sum(b['import_vat_cny'] for b in m3_batches), 2),
            peak_concurrent_gbp=m3_peak['peak_gbp'],
            peak_concurrent_cny=m3_peak['peak_cny'],
            peak_date=m3_peak['peak_date'],
            peak_active_batches=m3_peak['peak_active_batches'],
            total_saving_gbp=round(sum(b['saving_gbp'] for b in m3_batches), 2),
            total_saving_cny=round(sum(b['saving_cny'] for b in m3_batches), 2),
            zero_rate_batches=[b['bid'] for b in zero_batches],
            reduced_rate_batches=[b['bid'] for b in reduced_batches],
            standard_rate_batches=[b['bid'] for b in std_batches],
            batches=m3_batches,
        ),
    )


def main():
    m1_rows = compute_model1()
    m2_orders, m2_lines = compute_model2(m1_rows)
    m3_batches, m3_timeline, m3_peak = compute_model3()

    build_attachments(m1_rows, m2_orders, m2_lines)
    build_deliverable(m1_rows, m2_orders, m2_lines, m3_batches, m3_timeline, m3_peak)
    stats = build_stats(m1_rows, m2_orders, m3_batches, m3_peak)

    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print('=== Model 1: Site Summary ===')
    for site, st in stats['model1_vat_structure']['site_summary'].items():
        print(site, st)
    print('Overestimated:', stats['model1_vat_structure']['overestimated_count'],
          stats['model1_vat_structure']['overestimated_items'])
    print('Underestimated:', stats['model1_vat_structure']['underestimated_count'],
          stats['model1_vat_structure']['underestimated_items'])
    print('=== Model 2: Direct-Ship Threshold ===')
    for o in m2_orders:
        print(o['oid'], o['site'], o['sku_summary'], 'exVAT=', o['goods_ex_vat'],
              'thresh=', o['thresh'], 'jump_loc=', o['actual_jump_local'],
              'erosion_cny=', o['profit_erosion_cny'], 'split_save_cny=', o['split_net_save_cny'],
              'fba_gain=', o['fba_vs_direct_gain_cny'], '->', o['decision'])
    print('=== Model 3: UK PVA ===')
    for b in m3_batches:
        print(b['bid'], b['clear_date'], b['sku'], f"vat={b['vat_rate']*100:.0f}%",
              'cif=', b['cif_total_gbp'], 'duty=', b['duty_gbp'],
              'vat_gbp=', b['import_vat_gbp'], 'sav_gbp=', b['saving_gbp'], 'sav_cny=', b['saving_cny'])
    print('Peak:', m3_peak, 'Total VAT GBP:', stats['model3_uk_pva']['total_import_vat_gbp'],
          'Total Saving GBP/CNY:', stats['model3_uk_pva']['total_saving_gbp'], stats['model3_uk_pva']['total_saving_cny'])


if __name__ == '__main__':
    main()
