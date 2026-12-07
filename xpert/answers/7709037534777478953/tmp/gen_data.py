#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037534777478953 测算采购总拥有成本（P2 meta_hit=false）
场景：棉朵BloomBaby 2026跨境北美（Amazon US / Shopify独立站 / 合作店 LA-P01·NY-P01·SEA-P01）
与欧洲（Amazon DE / Amazon UK）3大主力品类（BB-1000轻便婴儿车 / FM-02辅食料理机 / BS-4P婴儿床品4件套）
5家备选供应商（SUP-01宁波甬星 / SUP-02东莞广合 / SUP-03波兰莱茵 / SUP-04越南越芽 / SUP-05南通柔棉）
全链路采购TCO测算（C1采购基准价 + C2头程海空运 + C3目的国关税与合规 + C4质检不良返工 + C5账期资金占用 + C6认证模具摊销），
USD主口径 + USD/CNY=7.10 / EUR/CNY=7.80 汇率与运价敏感性分析。
产出：attachments/ 5份 + deliverables/ 1份（6个Sheet，含真实Excel公式）+ tmp/stats.json。
"""
import json
import math
import os
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037534777478953'
SCENARIO_DATE = '2026-01-01'

# ============================================================
# 1. 全局财务与合规红线参数（与附件04/05一致）
# ============================================================
FX_USD_CNY = 7.10
FX_EUR_CNY = 7.80
WACC = 0.065
DAYS_YEAR = 365
AIR_VOL_FACTOR = 167
MAX_SINGLE_SHARE = 0.70
DEFECT_REDLINE = 0.035
CERT_WAIT_REDLINE = 60
ENHANCED_INSP_THRESHOLD = 0.025
INSP_STD_FEE = 320.0
INSP_ENH_FEE = 480.0

# ============================================================
# 2. 3大主力品类 & 7大终端渠道规划（源自SKU总表裁剪并扩展KD装箱口径）
# ============================================================
CATEGORIES = [
    dict(
        sku='BB-1000', name='轻便婴儿车', cat='出行', hs='8715.00.00',
        wt=9.8, gross_cbm=0.420, cbm=0.140, msrp=199.00, gm_tgt=0.48,
        batch=1000, scrap=0.40, rework=5.50,
        note='2026采用KD折叠双台套箱，海运计费体积由整车0.420CBM压缩至0.140CBM/台',
    ),
    dict(
        sku='FM-02', name='辅食料理机', cat='喂养', hs='8509.40.00',
        wt=1.4, gross_cbm=0.008, cbm=0.008, msrp=69.00, gm_tgt=0.50,
        batch=2500, scrap=0.75, rework=3.20,
        note='含食品接触与小家电安规；实重1.4kg高于体积重1.34kg，空运按实重计费',
    ),
    dict(
        sku='BS-4P', name='婴儿床品4件套', cat='家居', hs='6302.31.00',
        wt=1.1, gross_cbm=0.020, cbm=0.020, msrp=39.90, gm_tgt=0.51,
        batch=3200, scrap=0.50, rework=2.60,
        note='有机棉四件套；体积重3.34kg高于实重1.1kg，空运按体积重计费',
    ),
]
CAT_MAP = {c['sku']: c for c in CATEGORIES}
CAT_ORDER = [c['sku'] for c in CATEGORIES]
DEST_ORDER = ['US', 'DE', 'UK']

CHANNEL_DEMAND = [
    # BB-1000 (12,000: US 8,000 / DE 2,400 / UK 1,600)
    dict(sku='BB-1000', channel='Amazon US', dest='US', qty=5000, last_mile=2.40, hub='FBA美西ONT8/美东ABE8仓分拨入库'),
    dict(sku='BB-1000', channel='Shopify 独立站', dest='US', qty=1800, last_mile=2.10, hub='美西3PL自营仓上架打托'),
    dict(sku='BB-1000', channel='LA-P01', dest='US', qty=500, last_mile=1.20, hub='洛杉矶合作门店短驳卡派'),
    dict(sku='BB-1000', channel='NY-P01', dest='US', qty=400, last_mile=4.60, hub='纽约合作门店跨州干线卡派'),
    dict(sku='BB-1000', channel='SEA-P01', dest='US', qty=300, last_mile=2.90, hub='西雅图合作门店美西干线卡派'),
    dict(sku='BB-1000', channel='Amazon DE', dest='DE', qty=2400, last_mile=1.90, hub='FBA德国仓入库贴标'),
    dict(sku='BB-1000', channel='Amazon UK', dest='UK', qty=1600, last_mile=2.10, hub='FBA英国仓入库贴标'),
    # FM-02 (30,000: US 19,000 / DE 6,800 / UK 4,200)
    dict(sku='FM-02', channel='Amazon US', dest='US', qty=12500, last_mile=0.55, hub='FBA美西ONT8/美东ABE8仓分拨入库'),
    dict(sku='FM-02', channel='Shopify 独立站', dest='US', qty=4100, last_mile=0.48, hub='美西3PL自营仓上架打托'),
    dict(sku='FM-02', channel='LA-P01', dest='US', qty=900, last_mile=0.30, hub='洛杉矶合作门店短驳卡派'),
    dict(sku='FM-02', channel='NY-P01', dest='US', qty=900, last_mile=0.95, hub='纽约合作门店跨州干线卡派'),
    dict(sku='FM-02', channel='SEA-P01', dest='US', qty=600, last_mile=0.65, hub='西雅图合作门店美西干线卡派'),
    dict(sku='FM-02', channel='Amazon DE', dest='DE', qty=6800, last_mile=0.45, hub='FBA德国仓入库贴标'),
    dict(sku='FM-02', channel='Amazon UK', dest='UK', qty=4200, last_mile=0.50, hub='FBA英国仓入库贴标'),
    # BS-4P (40,000: US 25,000 / DE 9,000 / UK 6,000)
    dict(sku='BS-4P', channel='Amazon US', dest='US', qty=16000, last_mile=0.62, hub='FBA美西ONT8/美东ABE8仓分拨入库'),
    dict(sku='BS-4P', channel='Shopify 独立站', dest='US', qty=6000, last_mile=0.55, hub='美西3PL自营仓上架打托'),
    dict(sku='BS-4P', channel='LA-P01', dest='US', qty=1200, last_mile=0.35, hub='洛杉矶合作门店短驳卡派'),
    dict(sku='BS-4P', channel='NY-P01', dest='US', qty=1000, last_mile=1.05, hub='纽约合作门店跨州干线卡派'),
    dict(sku='BS-4P', channel='SEA-P01', dest='US', qty=800, last_mile=0.72, hub='西雅图合作门店美西干线卡派'),
    dict(sku='BS-4P', channel='Amazon DE', dest='DE', qty=9000, last_mile=0.50, hub='FBA德国仓入库贴标'),
    dict(sku='BS-4P', channel='Amazon UK', dest='UK', qty=6000, last_mile=0.55, hub='FBA英国仓入库贴标'),
]

DEMAND_BY_SKU_DEST = {}
for row in CHANNEL_DEMAND:
    key = (row['sku'], row['dest'])
    DEMAND_BY_SKU_DEST[key] = DEMAND_BY_SKU_DEST.get(key, 0) + row['qty']
DEMAND_GLOBAL = {sku: sum(DEMAND_BY_SKU_DEST[(sku, d)] for d in DEST_ORDER) for sku in CAT_ORDER}
DEMAND_EU = {sku: DEMAND_BY_SKU_DEST[(sku, 'DE')] + DEMAND_BY_SKU_DEST[(sku, 'UK')] for sku in CAT_ORDER}

# ============================================================
# 3. 5家备选供应商档案与10条报价明细
# ============================================================
SUPPLIERS = [
    dict(
        sup='SUP-01', name='宁波甬星婴童车业有限公司', origin='CN-宁波', country='CN',
        main_curr='CNY', rating='B-', status='观察/部分冻结',
        note='报价低廉但EXW杂费高、交期波动大；FM-02近12月不良率4.20%超红线且缺CE/LFGB，触发一票淘汰',
    ),
    dict(
        sup='SUP-02', name='东莞广合母婴供应链集团', origin='CN-东莞', country='CN',
        main_curr='USD', rating='A+', status='核心优选',
        note='华南成熟ODM大厂，Net 60账期极优且不良率低于0.8%；BB-1000可用产能8,400台(恰达70%上限)',
    ),
    dict(
        sup='SUP-03', name='波兰莱茵婴童实业 RheinKind Sp. z o.o.', origin='PL-罗兹', country='PL',
        main_curr='EUR', rating='A', status='欧洲近岸备选',
        note='欧盟境内近岸制造，EUR报价，对DE/UK零关税且卡派4-6天直达；运价上涨或EUR走弱时具反转优势',
    ),
    dict(
        sup='SUP-04', name='越南海防越芽制造厂 VietBloom Co., Ltd.', origin='VN-海防', country='VN',
        main_curr='USD', rating='A-', status='北美关税避险主力',
        note='越南原产地豁免美国对华301附加关税，在FM-02/BS-4P美国通道优势显著，但头程略贵且不良率1.7%-1.9%',
    ),
    dict(
        sup='SUP-05', name='南通柔棉家纺科技有限公司', origin='CN-南通', country='CN',
        main_curr='CNY', rating='A', status='家纺CIF锁价主力',
        note='有机棉家纺专精厂，签订2026年度CIF目的港海运锁价协议(CNY结算)，欧洲通道TCO最优且对冲运价暴涨',
    ),
]
SUP_MAP = {s['sup']: s for s in SUPPLIERS}

PROPOSALS = [
    # BB-1000 (4家)
    dict(
        qid='Q01', sku='BB-1000', sup='SUP-01', origin='CN-宁波', curr='CNY', inco='EXW',
        quotes={'US': 540.00, 'DE': 540.00, 'UK': 540.00}, orig_add=2.40,
        lead=38, otd=0.880, batches=14, sampled=2800, defects=81,
        p1=0.40, p2=0.60, p3=0.00, cred=0,
        cert_status='缺失ASTM F833/EN1888需新测', cert_wait=45,
        cert_us=18000.0, cert_eu=22000.0, mold=36000.0,
        moq=800, cap=9000, cif_locked='否',
    ),
    dict(
        qid='Q02', sku='BB-1000', sup='SUP-02', origin='CN-东莞', curr='USD', inco='FOB',
        quotes={'US': 81.50, 'DE': 81.50, 'UK': 81.50}, orig_add=0.00,
        lead=22, otd=0.975, batches=24, sampled=4800, defects=38,
        p1=0.20, p2=0.00, p3=0.80, cred=60,
        cert_status='已持基础报告仅需年度复检', cert_wait=15,
        cert_us=4000.0, cert_eu=5000.0, mold=12000.0,
        moq=1000, cap=8400, cif_locked='否',
    ),
    dict(
        qid='Q03', sku='BB-1000', sup='SUP-03', origin='PL-罗兹', curr='EUR', inco='FCA',
        quotes={'US': 89.50, 'DE': 89.50, 'UK': 89.50}, orig_add=1.20,
        lead=18, otd=0.970, batches=16, sampled=3200, defects=29,
        p1=0.30, p2=0.00, p3=0.70, cred=30,
        cert_status='已持EN1888；US需补CPSC测试', cert_wait=35,
        cert_us=15000.0, cert_eu=4000.0, mold=15000.0,
        moq=600, cap=7200, cif_locked='否',
    ),
    dict(
        qid='Q04', sku='BB-1000', sup='SUP-04', origin='VN-海防', curr='USD', inco='FOB',
        quotes={'US': 87.50, 'DE': 87.50, 'UK': 87.50}, orig_add=0.00,
        lead=26, otd=0.940, batches=15, sampled=3000, defects=57,
        p1=0.30, p2=0.50, p3=0.20, cred=15,
        cert_status='需补充2026全套合规备案', cert_wait=30,
        cert_us=8000.0, cert_eu=9000.0, mold=18000.0,
        moq=800, cap=8400, cif_locked='否',
    ),
    # FM-02 (3家, SUP-01 触发TCO-08质量与合规双重否决)
    dict(
        qid='Q05', sku='FM-02', sup='SUP-01', origin='CN-宁波', curr='CNY', inco='FOB',
        quotes={'US': 158.00, 'DE': 158.00, 'UK': 158.00}, orig_add=0.00,
        lead=32, otd=0.910, batches=12, sampled=3000, defects=126,
        p1=0.40, p2=0.60, p3=0.00, cred=0,
        cert_status='缺CE-EMC/LFGB，认证排队75天>60天红线', cert_wait=75,
        cert_us=12000.0, cert_eu=16000.0, mold=24000.0,
        moq=2000, cap=0, cif_locked='否',
    ),
    dict(
        qid='Q06', sku='FM-02', sup='SUP-02', origin='CN-东莞', curr='USD', inco='FOB',
        quotes={'US': 23.80, 'DE': 23.80, 'UK': 23.80}, orig_add=0.00,
        lead=20, otd=0.975, batches=28, sampled=7000, defects=49,
        p1=0.20, p2=0.00, p3=0.80, cred=60,
        cert_status='已持FCC/UL/CE/LFGB仅需年审', cert_wait=15,
        cert_us=3000.0, cert_eu=4000.0, mold=9000.0,
        moq=2500, cap=21000, cif_locked='否',
    ),
    dict(
        qid='Q07', sku='FM-02', sup='SUP-04', origin='VN-海防', curr='USD', inco='FOB',
        quotes={'US': 25.40, 'DE': 25.40, 'UK': 25.40}, orig_add=0.00,
        lead=24, otd=0.945, batches=18, sampled=4500, defects=81,
        p1=0.30, p2=0.50, p3=0.20, cred=15,
        cert_status='已持FDA/FCC/CE部分项，仅补款测', cert_wait=25,
        cert_us=5000.0, cert_eu=6000.0, mold=12000.0,
        moq=2500, cap=21000, cif_locked='否',
    ),
    # BS-4P (3家, SUP-05 为CNY CIF年度锁运价合约)
    dict(
        qid='Q08', sku='BS-4P', sup='SUP-03', origin='PL-罗兹', curr='EUR', inco='FCA',
        quotes={'US': 13.80, 'DE': 13.80, 'UK': 13.80}, orig_add=0.35,
        lead=16, otd=0.975, batches=14, sampled=3500, defects=28,
        p1=0.30, p2=0.00, p3=0.70, cred=30,
        cert_status='已持OEKO-TEX Standard 100；US补CPSIA', cert_wait=25,
        cert_us=4500.0, cert_eu=1500.0, mold=1800.0,
        moq=1500, cap=18000, cif_locked='否',
    ),
    dict(
        qid='Q09', sku='BS-4P', sup='SUP-04', origin='VN-海防', curr='USD', inco='FOB',
        quotes={'US': 10.80, 'DE': 10.80, 'UK': 10.80}, orig_add=0.00,
        lead=22, otd=0.945, batches=16, sampled=4000, defects=68,
        p1=0.30, p2=0.50, p3=0.20, cred=15,
        cert_status='需补CPSIA/OEKO-TEX分色检测', cert_wait=20,
        cert_us=2500.0, cert_eu=3000.0, mold=2400.0,
        moq=3000, cap=26000, cif_locked='否',
    ),
    dict(
        qid='Q10', sku='BS-4P', sup='SUP-05', origin='CN-南通', curr='CNY', inco='CIF',
        quotes={'US': 92.00, 'DE': 91.00, 'UK': 92.50}, orig_add=0.00,
        lead=21, otd=0.965, batches=20, sampled=5000, defects=55,
        p1=0.25, p2=0.25, p3=0.50, cred=30,
        cert_status='已持GOTS/OEKO-TEX及CPSIA，仅换标年审', cert_wait=12,
        cert_us=1800.0, cert_eu=2000.0, mold=1600.0,
        moq=3000, cap=28000, cif_locked='是',
    ),
]
PROP_MAP = {(p['sku'], p['sup']): p for p in PROPOSALS}

# ============================================================
# 4. 物流干线与目的国税费（源自附件03）
# ============================================================
FREIGHT_RATES = {
    ('CN-宁波', 'US'): dict(mode='海运FCL', sea_cbm=105.0, air_kg=5.40, sea_days=28, air_days=5, port_cbm=12.0, port_u=0.35),
    ('CN-宁波', 'DE'): dict(mode='海运FCL', sea_cbm=115.0, air_kg=5.80, sea_days=34, air_days=6, port_cbm=12.0, port_u=0.35),
    ('CN-宁波', 'UK'): dict(mode='海运FCL', sea_cbm=122.0, air_kg=5.95, sea_days=36, air_days=6, port_cbm=12.0, port_u=0.35),
    ('CN-东莞', 'US'): dict(mode='海运FCL', sea_cbm=98.0, air_kg=5.20, sea_days=26, air_days=5, port_cbm=12.0, port_u=0.35),
    ('CN-东莞', 'DE'): dict(mode='海运FCL', sea_cbm=108.0, air_kg=5.60, sea_days=32, air_days=6, port_cbm=12.0, port_u=0.35),
    ('CN-东莞', 'UK'): dict(mode='海运FCL', sea_cbm=115.0, air_kg=5.75, sea_days=34, air_days=6, port_cbm=12.0, port_u=0.35),
    ('CN-南通', 'US'): dict(mode='海运FCL', sea_cbm=102.0, air_kg=5.35, sea_days=28, air_days=5, port_cbm=12.0, port_u=0.35),
    ('CN-南通', 'DE'): dict(mode='海运FCL', sea_cbm=110.0, air_kg=5.70, sea_days=33, air_days=6, port_cbm=12.0, port_u=0.35),
    ('CN-南通', 'UK'): dict(mode='海运FCL', sea_cbm=118.0, air_kg=5.85, sea_days=35, air_days=6, port_cbm=12.0, port_u=0.35),
    ('VN-海防', 'US'): dict(mode='海运FCL', sea_cbm=118.0, air_kg=5.65, sea_days=31, air_days=6, port_cbm=12.0, port_u=0.35),
    ('VN-海防', 'DE'): dict(mode='海运FCL', sea_cbm=125.0, air_kg=5.95, sea_days=36, air_days=7, port_cbm=12.0, port_u=0.35),
    ('VN-海防', 'UK'): dict(mode='海运FCL', sea_cbm=132.0, air_kg=6.10, sea_days=38, air_days=7, port_cbm=12.0, port_u=0.35),
    ('PL-罗兹', 'US'): dict(mode='跨大西洋海运', sea_cbm=155.0, air_kg=6.20, sea_days=24, air_days=5, port_cbm=12.0, port_u=0.35),
    ('PL-罗兹', 'DE'): dict(mode='欧盟近岸卡派', sea_cbm=28.0, air_kg=2.80, sea_days=4, air_days=2, port_cbm=0.0, port_u=0.35),
    ('PL-罗兹', 'UK'): dict(mode='英欧短途海陆联运', sea_cbm=42.0, air_kg=3.20, sea_days=6, air_days=2, port_cbm=4.0, port_u=0.35),
}

DUTY_RATES = {
    ('BB-1000', 'CN', 'US'): dict(mfn=0.000, ex301=0.075, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('BB-1000', 'CN', 'DE'): dict(mfn=0.027, ex301=0.000, mpf=0.0000, epr=0.65, vat=0.19, vat_days=45),
    ('BB-1000', 'CN', 'UK'): dict(mfn=0.027, ex301=0.000, mpf=0.0000, epr=0.55, vat=0.20, vat_days=60),
    ('BB-1000', 'VN', 'US'): dict(mfn=0.000, ex301=0.000, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('BB-1000', 'VN', 'DE'): dict(mfn=0.027, ex301=0.000, mpf=0.0000, epr=0.65, vat=0.19, vat_days=45),
    ('BB-1000', 'VN', 'UK'): dict(mfn=0.027, ex301=0.000, mpf=0.0000, epr=0.55, vat=0.20, vat_days=60),
    ('BB-1000', 'PL', 'US'): dict(mfn=0.000, ex301=0.000, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('BB-1000', 'PL', 'DE'): dict(mfn=0.000, ex301=0.000, mpf=0.0000, epr=0.65, vat=0.19, vat_days=45),
    ('BB-1000', 'PL', 'UK'): dict(mfn=0.000, ex301=0.000, mpf=0.0000, epr=0.55, vat=0.20, vat_days=60),

    ('FM-02', 'CN', 'US'): dict(mfn=0.042, ex301=0.250, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('FM-02', 'CN', 'DE'): dict(mfn=0.022, ex301=0.000, mpf=0.0000, epr=0.32, vat=0.19, vat_days=45),
    ('FM-02', 'CN', 'UK'): dict(mfn=0.020, ex301=0.000, mpf=0.0000, epr=0.28, vat=0.20, vat_days=60),
    ('FM-02', 'VN', 'US'): dict(mfn=0.042, ex301=0.000, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('FM-02', 'VN', 'DE'): dict(mfn=0.022, ex301=0.000, mpf=0.0000, epr=0.32, vat=0.19, vat_days=45),
    ('FM-02', 'VN', 'UK'): dict(mfn=0.020, ex301=0.000, mpf=0.0000, epr=0.28, vat=0.20, vat_days=60),

    ('BS-4P', 'CN', 'US'): dict(mfn=0.114, ex301=0.250, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('BS-4P', 'CN', 'DE'): dict(mfn=0.120, ex301=0.000, mpf=0.0000, epr=0.18, vat=0.19, vat_days=45),
    ('BS-4P', 'CN', 'UK'): dict(mfn=0.120, ex301=0.000, mpf=0.0000, epr=0.15, vat=0.20, vat_days=60),
    ('BS-4P', 'VN', 'US'): dict(mfn=0.114, ex301=0.000, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('BS-4P', 'VN', 'DE'): dict(mfn=0.120, ex301=0.000, mpf=0.0000, epr=0.18, vat=0.19, vat_days=45),
    ('BS-4P', 'VN', 'UK'): dict(mfn=0.120, ex301=0.000, mpf=0.0000, epr=0.15, vat=0.20, vat_days=60),
    ('BS-4P', 'PL', 'US'): dict(mfn=0.114, ex301=0.000, mpf=0.0047, epr=0.00, vat=0.00, vat_days=0),
    ('BS-4P', 'PL', 'DE'): dict(mfn=0.000, ex301=0.000, mpf=0.0000, epr=0.18, vat=0.19, vat_days=45),
    ('BS-4P', 'PL', 'UK'): dict(mfn=0.000, ex301=0.000, mpf=0.0000, epr=0.15, vat=0.20, vat_days=60),
}

SCENARIOS = [
    ('E0', '基准汇率与基准运价', 7.10, 7.80, 1.00),
    ('E1', '人民币升值(USD/CNY=6.80)', 6.80, 7.80, 1.00),
    ('E2', '人民币贬值(USD/CNY=7.40)', 7.40, 7.80, 1.00),
    ('E3', '欧元走弱(EUR/CNY=7.50)', 7.10, 7.50, 1.00),
    ('E4', '欧元走强(EUR/CNY=8.10)', 7.10, 8.10, 1.00),
    ('F-15', '海运运价回落(-15%)', 7.10, 7.80, 0.85),
    ('F+25', '旺季运价上涨(+25%)', 7.10, 7.80, 1.25),
    ('F+50', '极端拥堵运价(+50%)', 7.10, 7.80, 1.50),
]

# ============================================================
# 5. 核心TCO计算引擎（所有派生指标自下而上从原始数据计算；xround对齐Excel ROUND四舍五入）
# ============================================================
def xround(val, nd=2):
    p = 10 ** nd
    if val >= 0:
        return math.floor(val * p + 0.5 + 1e-12) / p
    return -math.floor(-val * p + 0.5 + 1e-12) / p


def defect_rate_of(p):
    return p['defects'] / p['sampled']


def air_ratio_of(otd):
    if otd >= 0.96:
        return 0.0
    if otd >= 0.92:
        return 0.05
    return 0.12


def is_eligible(p):
    return defect_rate_of(p) <= DEFECT_REDLINE and p['cert_wait'] <= CERT_WAIT_REDLINE and p['cap'] > 0


def calc_unit(p, dest, fx_u=FX_USD_CNY, fx_e=FX_EUR_CNY, f_mult=1.0):
    ci = CAT_MAP[p['sku']]
    fr = FREIGHT_RATES[(p['origin'], dest)]
    orig_c = SUP_MAP[p['sup']]['country']
    dr = DUTY_RATES[(p['sku'], orig_c, dest)]

    q_orig = p['quotes'][dest]
    if p['curr'] == 'USD':
        q_usd = xround(q_orig, 2)
    elif p['curr'] == 'CNY':
        q_usd = xround(q_orig / fx_u, 2)
    else:
        q_usd = xround(q_orig * fx_e / fx_u, 2)
    c1 = xround(q_usd + p['orig_add'], 2)

    sea_base_0 = xround(ci['cbm'] * fr['sea_cbm'], 2)
    sea_base = xround(ci['cbm'] * fr['sea_cbm'] * f_mult, 2)
    sea_cost = 0.0 if p['inco'] == 'CIF' else sea_base
    air_wt = max(ci['wt'], xround(ci['cbm'] * AIR_VOL_FACTOR, 2))
    air_r = air_ratio_of(p['otd'])
    air_cost = xround(air_wt * fr['air_kg'], 2)
    if p['inco'] == 'CIF':
        linehaul = xround(air_r * max(0.0, air_cost - sea_base_0), 2)
    else:
        linehaul = xround((1.0 - air_r) * sea_cost + air_r * air_cost, 2)
    port_fee = xround(ci['cbm'] * fr['port_cbm'] + fr['port_u'], 2)
    c2 = xround(linehaul + port_fee, 2)
    tr_days = xround((1.0 - air_r) * fr['sea_days'] + air_r * fr['air_days'], 1)

    if dest == 'US':
        cv = xround(c1 - sea_base_0, 2) if p['inco'] == 'CIF' else c1
    else:
        cv = c1 if p['inco'] == 'CIF' else xround(c1 + sea_base, 2)
    duty_rate = xround(dr['mfn'] + dr['ex301'] + dr['mpf'], 4)
    duty_amt = xround(cv * duty_rate, 2)
    c3 = xround(duty_amt + dr['epr'], 2)
    vat_amt = 0.0 if dest == 'US' else xround((cv + duty_amt) * dr['vat'], 2)

    def_rate = xround(defect_rate_of(p), 4)
    insp_batch = INSP_ENH_FEE if def_rate >= ENHANCED_INSP_THRESHOLD else INSP_STD_FEE
    insp_u = xround(insp_batch / ci['batch'], 2)
    fail_u = xround(def_rate * ((c1 + c2 + c3) * ci['scrap'] + ci['rework']), 2)
    c4 = xround(insp_u + fail_u, 2)

    fin_days = xround(p['p1'] * (p['lead'] + tr_days) + p['p2'] * tr_days - p['p3'] * p['cred'], 2)
    c5 = xround(c1 * (fin_days / DAYS_YEAR) * WACC + vat_amt * (dr['vat_days'] / DAYS_YEAR) * WACC, 2)

    m_dem = DEMAND_BY_SKU_DEST[(p['sku'], 'US')] if dest == 'US' else DEMAND_EU[p['sku']]
    m_cert = p['cert_us'] if dest == 'US' else p['cert_eu']
    cert_u = xround(m_cert / m_dem, 2)
    mold_u = xround(p['mold'] / DEMAND_GLOBAL[p['sku']], 2)
    c6 = xround(cert_u + mold_u, 2)

    var_tco = xround(c1 + c2 + c3 + c4 + c5, 2)
    tco = xround(c1 + c2 + c3 + c4 + c5 + c6, 2)
    elig = is_eligible(p)
    status = '合格' if elig else ('淘汰-质量/合规红线' if defect_rate_of(p) > DEFECT_REDLINE or p['cert_wait'] > CERT_WAIT_REDLINE else '淘汰-无可用产能')

    return dict(
        sku=p['sku'], sup=p['sup'], dest=dest, qid=p['qid'],
        q_orig=q_orig, q_usd=q_usd, c1=c1,
        sea_base_0=sea_base_0, sea_base=sea_base, sea_cost=sea_cost,
        air_wt=air_wt, air_r=air_r, air_cost=air_cost, linehaul=linehaul, port_fee=port_fee, c2=c2,
        tr_days=tr_days, cv=cv, duty_rate=duty_rate, duty_amt=duty_amt, epr=dr['epr'], c3=c3,
        vat_amt=vat_amt, def_rate=def_rate, insp_batch=insp_batch, insp_u=insp_u, fail_u=fail_u, c4=c4,
        fin_days=fin_days, c5=c5, cert_u=cert_u, mold_u=mold_u, c6=c6,
        var_tco=var_tco, tco=tco, tco_cny=xround(tco * fx_u, 2),
        elig=elig, status=status,
    )


def compute_all_rows(fx_u=FX_USD_CNY, fx_e=FX_EUR_CNY, f_mult=1.0):
    rows = []
    idx = 1
    for p in PROPOSALS:
        for dest in DEST_ORDER:
            r = calc_unit(p, dest, fx_u=fx_u, fx_e=fx_e, f_mult=f_mult)
            r['tid_row'] = f'T{idx:02d}'
            rows.append(r)
            idx += 1
    for sku in CAT_ORDER:
        for dest in DEST_ORDER:
            elig_rows = sorted(
                [r for r in rows if r['sku'] == sku and r['dest'] == dest and r['elig']],
                key=lambda x: x['tco'],
            )
            for rk, r in enumerate(elig_rows, 1):
                r['rank'] = rk
            for r in rows:
                if r['sku'] == sku and r['dest'] == dest and not r['elig']:
                    r['rank'] = '淘汰'
    return rows


BASE_ROWS = compute_all_rows()
BASE_MAP = {(r['sku'], r['sup'], r['dest']): r for r in BASE_ROWS}


def build_allocations(rows_map):
    alloc_a = {}
    for sku in CAT_ORDER:
        elig_sups = sorted(
            set(r['sup'] for r in rows_map.values() if r['sku'] == sku and r['elig']),
            key=lambda s: rows_map[(sku, s, 'US')]['q_usd'],
        )
        s_nom = elig_sups[0]
        for dest in DEST_ORDER:
            alloc_a[(sku, s_nom, dest)] = DEMAND_BY_SKU_DEST[(sku, dest)]

    alloc_b = {}
    for sku in CAT_ORDER:
        for dest in DEST_ORDER:
            best = min(
                [r for r in rows_map.values() if r['sku'] == sku and r['dest'] == dest and r['elig']],
                key=lambda r: r['tco'],
            )
            alloc_b[(sku, best['sup'], dest)] = DEMAND_BY_SKU_DEST[(sku, dest)]

    alloc_c = {}
    slots_c = []
    for sku in CAT_ORDER:
        for dest in DEST_ORDER:
            ranked = sorted(
                [r for r in rows_map.values() if r['sku'] == sku and r['dest'] == dest and r['elig']],
                key=lambda r: r['tco'],
            )
            dem = DEMAND_BY_SKU_DEST[(sku, dest)]
            q1 = int(xround(dem * 0.70, 0))
            q2 = dem - q1
            s1, s2 = ranked[0]['sup'], ranked[1]['sup']
            alloc_c[(sku, s1, dest)] = q1
            alloc_c[(sku, s2, dest)] = q2
            w_tco = xround(0.70 * ranked[0]['tco'] + 0.30 * ranked[1]['tco'], 2)
            slots_c.append(dict(
                sku=sku, dest=dest, dem=dem,
                s1=s1, q1=q1, tco1=ranked[0]['tco'], var1=ranked[0]['var_tco'],
                s2=s2, q2=q2, tco2=ranked[1]['tco'], var2=ranked[1]['var_tco'],
                w_tco=w_tco,
            ))
    return alloc_a, alloc_b, alloc_c, slots_c


def spend_of(alloc, rows_map):
    var_tot = 0.0
    used_cat, used_us, used_eu = set(), set(), set()
    for (sku, sup, dest), q in alloc.items():
        if q <= 0:
            continue
        var_tot += xround(q * rows_map[(sku, sup, dest)]['var_tco'], 2)
        used_cat.add((sku, sup))
        if dest == 'US':
            used_us.add((sku, sup))
        else:
            used_eu.add((sku, sup))
    fixed_tot = 0.0
    for (sku, sup) in used_cat:
        p = PROP_MAP[(sku, sup)]
        fixed_tot += p['mold']
        if (sku, sup) in used_us:
            fixed_tot += p['cert_us']
        if (sku, sup) in used_eu:
            fixed_tot += p['cert_eu']
    return xround(var_tot, 2), xround(fixed_tot, 2), xround(var_tot + fixed_tot, 2)


ALLOC_A, ALLOC_B, ALLOC_C, SLOTS_C = build_allocations(BASE_MAP)
SPEND_A = spend_of(ALLOC_A, BASE_MAP)
SPEND_B = spend_of(ALLOC_B, BASE_MAP)
SPEND_C = spend_of(ALLOC_C, BASE_MAP)
SLOT_C_MAP = {(s['sku'], s['dest']): s for s in SLOTS_C}

for p in PROPOSALS:
    sku, sup = p['sku'], p['sup']
    q_tot = sum(ALLOC_C.get((sku, sup, d), 0) for d in DEST_ORDER)
    assert q_tot == 0 or (p['moq'] <= q_tot <= p['cap']), f'MOQ/Cap breach: {sku} {sup} {q_tot}'

CHANNEL_RESULTS = []
for row in CHANNEL_DEMAND:
    sku, dest = row['sku'], row['dest']
    ci = CAT_MAP[sku]
    w_tco = SLOT_C_MAP[(sku, dest)]['w_tco']
    landed = xround(w_tco + row['last_mile'], 2)
    gm_amt = xround(ci['msrp'] - landed, 2)
    gm_pct = xround(gm_amt / ci['msrp'], 4)
    passed = gm_pct >= ci['gm_tgt']
    CHANNEL_RESULTS.append(dict(
        sku=sku, name=ci['name'], channel=row['channel'], dest=dest, qty=row['qty'],
        msrp=ci['msrp'], gm_tgt=ci['gm_tgt'], w_tco=w_tco, last_mile=row['last_mile'],
        landed=landed, total_landed=xround(row['qty'] * landed, 2),
        gm_amt=gm_amt, gm_pct=gm_pct, gap_pct=xround(gm_pct - ci['gm_tgt'], 4),
        passed=passed,
    ))


# ============================================================
# 6. 精确行号追踪写入器（彻底消除openpyxl空白行偏移隐患）
# ============================================================
class SheetWriter:
    def __init__(self, ws):
        self.ws = ws
        self.r = 0

    def title(self, text, ncol):
        self.r += 1
        c = self.ws.cell(row=self.r, column=1, value=text)
        c.font = TITLE_FONT
        if ncol > 1:
            self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=ncol)
        return self.r

    def subtitle(self, text, ncol=1):
        self.r += 1
        c = self.ws.cell(row=self.r, column=1, value=text)
        c.font = Font(bold=True, size=11)
        if ncol > 1:
            self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=ncol)
        return self.r

    def blank(self):
        self.r += 1
        return self.r

    def header(self, headers):
        self.r += 1
        for idx, val in enumerate(headers, 1):
            cell = self.ws.cell(row=self.r, column=idx, value=val)
            cell.font = HDR_FONT
            cell.fill = HDR_FILL
            cell.alignment = WRAP
        return self.r

    def row(self, values, bold=False, fill_hex=None):
        self.r += 1
        fill = PatternFill('solid', fgColor=fill_hex) if fill_hex else None
        fnt = Font(bold=True) if bold else None
        for idx, val in enumerate(values, 1):
            cell = self.ws.cell(row=self.r, column=idx, value=val)
            cell.alignment = WRAP
            if fnt:
                cell.font = fnt
            if fill:
                cell.fill = fill
        return self.r


def write_table(wb, sheet_name, title, headers, rows, widths, freeze='A3'):
    ws = wb.create_sheet(sheet_name)
    sw = SheetWriter(ws)
    sw.title(title, len(headers))
    sw.header(headers)
    for r in rows:
        sw.row(r)
    autowidth(ws, widths)
    ws.freeze_panes = freeze
    return ws


# ============================================================
# 7. 生成5份附件（attachments/）
# ============================================================
def generate_attachments():
    # ---------- 附件01 2026采购需求与全渠道销量规划 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sku_rows = [
        [c['sku'], c['name'], c['cat'], c['hs'], c['wt'], c['gross_cbm'], c['cbm'],
         c['msrp'], f"{c['gm_tgt']*100:.0f}%", c['batch'], f"{c['scrap']*100:.0f}%",
         c['rework'], DEMAND_GLOBAL[c['sku']], c['note']]
        for c in CATEGORIES
    ]
    write_table(
        wb, '品类SKU主数据',
        f'棉朵BloomBaby 2026跨境采购三大主力品类SKU主数据（基准日期：{SCENARIO_DATE}）',
        ['SKU编码', '商品名称', '一级类目', 'HS编码', '单件实重(kg)', '展示毛体积(CBM)',
         '海运计费体积(CBM)', '建议零售价(USD)', '毛利率目标', '标准验货批次(件)',
         '不可修复报废率', '海外仓单件返工处理费(USD)', '2026全球采购需求(件)', '包装与物流口径说明'],
        sku_rows, [10, 14, 10, 13, 13, 15, 16, 15, 12, 16, 14, 24, 18, 48],
    )
    ch_rows = [
        [r['sku'], CAT_MAP[r['sku']]['name'], r['channel'], r['dest'], r['qty'],
         r['last_mile'], f"{CAT_MAP[r['sku']]['gm_tgt']*100:.0f}%", r['hub']]
        for r in CHANNEL_DEMAND
    ]
    write_table(
        wb, '分渠道年度需求明细',
        '2026年度全渠道采购需求与目的国境内尾程分拨费（3品类×7大渠道=21行）',
        ['SKU编码', '商品名称', '终端渠道', '目的国', '2026需求量(件)',
         '境内尾程分拨费(USD/件)', '目标毛利率', '入仓/分拨路径说明'],
        ch_rows, [10, 14, 16, 10, 15, 22, 12, 38],
    )
    dest_rows = []
    for sku in CAT_ORDER:
        for dest in DEST_ORDER:
            dest_rows.append([
                sku, CAT_MAP[sku]['name'], dest, DEMAND_BY_SKU_DEST[(sku, dest)],
                DEMAND_EU[sku] if dest != 'US' else DEMAND_BY_SKU_DEST[(sku, 'US')],
                DEMAND_GLOBAL[sku],
            ])
    write_table(
        wb, '目的国需求汇总',
        '按SKU×目的国汇总需求（供关税与认证模具摊销分母使用）',
        ['SKU编码', '商品名称', '目的国', '目的国需求量(件)', '区域认证分摊基数(US/EU合计)', '全球品类需求(件)'],
        dest_rows, [10, 14, 10, 18, 28, 18],
    )
    write_table(
        wb, '口径说明',
        '采购需求与全渠道销量规划口径说明',
        ['口径项', '说明'],
        [
            ['时间窗口', '2026年度全渠道采购计划（2026-01-01~2026-12-31），基准货币USD。'],
            ['渠道范围', '北美通道含Amazon US、Shopify独立站及3家北美合作门店（LA-P01、NY-P01、SEA-P01）；欧洲通道含Amazon DE与Amazon UK。'],
            ['北美入仓口径', '北美5大渠道统一由美西主港清关入境（构成采购到仓TCO），再按各渠道境内干线卡派/FBA分拨入库费测算终端落地成本。'],
            ['KD装箱体积', 'BB-1000在SKU总表中未折叠展示体积为0.420CBM，2026跨洋海运统一采用KD折叠双台套箱方案，海运计费体积为0.140CBM/台。'],
            ['毛利率目标', '沿用棉朵BloomBaby商品中心目标毛利率：BB-1000=48%、FM-02=50%、BS-4P=51%，毛利率=(建议零售价-全渠道落地成本)/建议零售价。'],
        ],
        [18, 96],
    )
    wb.save(os.path.join(ATT, '附件01_2026采购需求与全渠道销量规划.xlsx'))

    # ---------- 附件02 供应商报价与商务条款明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sup_rows = [
        [s['sup'], s['name'], s['origin'], s['country'], s['main_curr'], s['rating'], s['status'], s['note']]
        for s in SUPPLIERS
    ]
    write_table(
        wb, '供应商基础档案',
        '5家备选供应商基础档案与生产基地信息',
        ['供应商ID', '供应商名称', '起运地', '原产地国', '主报价币种', '信用评级', '合作状态', '核心画像与风控提示'],
        sup_rows, [12, 34, 12, 10, 12, 10, 16, 60],
    )
    q_rows = [
        [p['qid'], p['sku'], CAT_MAP[p['sku']]['name'], p['sup'], SUP_MAP[p['sup']]['name'],
         p['origin'], p['inco'], p['curr'], p['quotes']['US'], p['quotes']['DE'], p['quotes']['UK'],
         p['orig_add'], p['moq'], p['cap'], p['lead'], f"{p['otd']*100:.1f}%",
         f"{p['p1']*100:.0f}%", f"{p['p2']*100:.0f}%", f"{p['p3']*100:.0f}%", p['cred'], p['cif_locked']]
        for p in PROPOSALS
    ]
    write_table(
        wb, '分品类报价与商务条款',
        '3大品类×5家供应商10条有效/候选报价与商务条款明细（含多币种与EXW/FOB/FCA/CIF）',
        ['报价ID', 'SKU编码', '商品名称', '供应商ID', '供应商名称', '起运地', '贸易术语', '报价币种',
         'US报价(原币)', 'DE报价(原币)', 'UK报价(原币)', '离岸段补齐费(USD/件)', 'MOQ(件)',
         '2026可用产能(件)', '生产交期(天)', '准交率OTD', '预付比例', '发货款比例',
         '到仓尾款比例', '尾款账期(天)', 'CIF运价锁价'],
        q_rows, [8, 10, 14, 10, 28, 10, 10, 10, 13, 13, 13, 19, 10, 16, 12, 11, 10, 11, 13, 13, 12],
    )
    cert_rows = [
        [p['qid'], p['sku'], p['sup'], p['cert_status'], p['cert_wait'],
         p['cert_us'], p['cert_eu'], p['mold'], p['cert_us'] + p['cert_eu'] + p['mold']]
        for p in PROPOSALS
    ]
    write_table(
        wb, '认证检测与模具投入',
        '2026年度合规认证检测与专用模具/工装固定投入清单（USD口径）',
        ['报价ID', 'SKU编码', '供应商ID', '合规证书现状与缺口', '认证预计周期(天)',
         'US专属认证费(USD)', 'EU专属认证费(USD)', '专用模具/工装费(USD)', '固定投入合计(USD)'],
        cert_rows, [8, 10, 10, 42, 16, 18, 18, 20, 18],
    )
    write_table(
        wb, '口径说明',
        '供应商报价与商务条款口径说明',
        ['口径项', '说明'],
        [
            ['多币种折算', f'基准汇率：USD/CNY = {FX_USD_CNY:.2f}、EUR/CNY = {FX_EUR_CNY:.2f}（即 EUR/USD = EUR/CNY ÷ USD/CNY）。'],
            ['离岸段补齐', 'EXW与FCA报价未包含工厂至起运港集港拖车与出口报关杂费，按离岸段补齐费补齐至FOB等价口径后测算。'],
            ['CIF锁价规则', 'SUP-05为BS-4P签订年度海运锁价CIF合约（已包含基准海运至目的港），故不重复计海运费且免疫现货海运波动。'],
            ['产能与冻结核验', 'FM-02 SUP-01因质量不良率4.20%>3.50%红线且认证等待75天>60天红线，2026可用产能核定为0（一票否决）。'],
            ['账期基准日', '以货物到达目的仓验收日为T=0：预付款占用(交期+在途)天，发货款占用(在途)天，到仓后尾款信用天数扣减占款。'],
        ],
        [18, 96],
    )
    wb.save(os.path.join(ATT, '附件02_供应商报价与商务条款明细.xlsx'))

    # ---------- 附件03 跨境头程物流与目的国税费表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fr_rows = [
        [orig, dest, f['mode'], f['sea_cbm'], f['air_kg'], f['sea_days'],
         f['air_days'], f['port_cbm'], f['port_u']]
        for (orig, dest), f in FREIGHT_RATES.items()
    ]
    write_table(
        wb, '头程海空运与港杂费率',
        '分起运地×目的国跨境头程干线海陆/空运及目的港清关入仓费率表',
        ['起运地', '目的国', '干线运输模式', '基准海运/干线运价(USD/CBM)', '空运加急运价(USD/kg)',
         '干线在途(天)', '空运在途(天)', '目的港按方拆箱费(USD/CBM)', '目的港按件入仓费(USD/件)'],
        fr_rows, [12, 10, 18, 24, 20, 14, 14, 24, 24],
    )
    write_table(
        wb, '空运触发比例阶梯',
        '供应商OTD准交率触发紧急空运补货比例及空运计费重规则',
        ['准交率OTD区间', '紧急空运补货占比', '干线在途加权公式', '空运计费重口径'],
        [
            ['OTD ≥ 96.0%', '0%', '100%海运/干线在途天数', f'MAX(单件实重kg, 海运计费体积CBM × {AIR_VOL_FACTOR})'],
            ['92.0% ≤ OTD < 96.0%', '5%', '95%干线在途 + 5%空运在途', f'MAX(单件实重kg, 海运计费体积CBM × {AIR_VOL_FACTOR})'],
            ['OTD < 92.0%', '12%', '88%干线在途 + 12%空运在途', f'MAX(单件实重kg, 海运计费体积CBM × {AIR_VOL_FACTOR})'],
        ],
        [24, 18, 30, 52],
    )
    dt_rows = []
    for (sku, orig_c, dest), d in DUTY_RATES.items():
        tot_r = d['mfn'] + d['ex301'] + d['mpf']
        cv_rule = 'FOB等值完税价' if dest == 'US' else 'CIF等值完税价'
        vat_note = '不适用(US无联邦VAT)' if dest == 'US' else f"可全额抵扣(回笼{d['vat_days']}天计入C5资金成本)"
        dt_rows.append([
            sku, CAT_MAP[sku]['hs'], orig_c, dest, f"{d['mfn']*100:.1f}%",
            f"{d['ex301']*100:.1f}%", f"{d['mpf']*100:.2f}%", f"{tot_r*100:.2f}%",
            cv_rule, d['epr'], f"{d['vat']*100:.0f}%", d['vat_days'], vat_note,
        ])
    write_table(
        wb, '目的国关税与VAT规则',
        '分SKU×原产地国×目的国进口关税、301附加税、EPR合规费与VAT抵扣规则表',
        ['SKU编码', 'HS编码', '原产地国', '目的国', 'MFN基础税率', 'US特别附加税(301)',
         'MPF/HMF附加费率', '综合关税率', '完税价格口径', 'EPR/WEEE合规费(USD/件)',
         '进口VAT税率', 'VAT回笼周期(天)', 'VAT财务口径说明'],
        dt_rows, [10, 12, 10, 8, 12, 18, 16, 12, 16, 22, 12, 16, 40],
    )
    write_table(
        wb, '口径说明',
        '头程物流与目的国税费口径说明',
        ['口径项', '说明'],
        [
            ['US vs EU完税价格', '美国海关按FOB等值价征收从价关税（CIF报价需扣减基准海运费得出FOB完税价）；德国/英国海关按CIF等值价征收关税（FOB/EXW/FCA需加基准海运/干线费得出CIF完税价）。'],
            ['MPF/HMF附加', '美国海运清关按FOB货值加征0.3464% MPF与0.125% HMF合计0.47%从价杂费；德国/英国为0。'],
            ['CIF加急空运差额', 'CIF报价已含基准海运费，若因OTD触发紧急空运，仅对空运比例部分计入MAX(0, 基准空运费 - 基准海运费)溢价差额。'],
            ['VAT与EPR边界', 'DE(19%)/UK(20%)可抵扣进口VAT不直接计入C3损益，仅按(CIF完税价+关税)×VAT税率算得垫资金额，并在C5计提45天/60天资金占用利息；DE/UK按件EPR合规费计入C3。'],
        ],
        [18, 96],
    )
    wb.save(os.path.join(ATT, '附件03_跨境头程物流与目的国税费表.xlsx'))

    # ---------- 附件04 质检履约记录与财务敏感性参数 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    qc_rows = []
    for p in PROPOSALS:
        ci = CAT_MAP[p['sku']]
        dr = defect_rate_of(p)
        insp_b = INSP_ENH_FEE if dr >= ENHANCED_INSP_THRESHOLD else INSP_STD_FEE
        red = '触发冻结红线(>3.5%)' if dr > DEFECT_REDLINE else ('加强抽检(≥2.5%)' if dr >= ENHANCED_INSP_THRESHOLD else '正常')
        qc_rows.append([
            p['qid'], p['sku'], p['sup'], p['batches'], p['sampled'], p['defects'],
            f"{dr*100:.2f}%", f"{ci['scrap']*100:.0f}%", ci['rework'], ci['batch'],
            insp_b, red,
        ])
    write_table(
        wb, '近12月质检履约台账',
        '2025-01~2025-12历史质检抽样与不良处置台账（全品类5供应商10报价）',
        ['报价ID', 'SKU编码', '供应商ID', '抽检批次数', '累计抽检件数', '不良退换件数',
         '实测不良率', '不可修复报废率', '海外仓返工处置费(USD/件)', '标准采购批次(件)',
         '单批第三方验货费(USD)', '质量红线判定'],
        qc_rows, [8, 10, 10, 12, 14, 14, 12, 15, 22, 16, 20, 22],
    )
    fin_rows = [
        ['USD/CNY基准汇率', FX_USD_CNY, '人民币兑美元基准汇率（2026预算锚）'],
        ['EUR/CNY基准汇率', FX_EUR_CNY, '欧元兑人民币基准汇率（EUR/USD = 7.80/7.10 ≈ 1.0986）'],
        ['年化资金成本率(WACC)', f'{WACC*100:.2f}%', '供应链贸易融资及营运资金年化机会成本，按365天折算'],
        ['质量不良率淘汰红线', f'{DEFECT_REDLINE*100:.2f}%', '实测不良率超过3.50%触发质量冻结与一票淘汰'],
        ['加强验货触发阈值', f'{ENHANCED_INSP_THRESHOLD*100:.2f}%', '不良率≥2.50%时第三方验货费由$320/批升至$480/批'],
        ['准入认证等待上限', f'{CERT_WAIT_REDLINE}天', '缺失目的国强制认证且补证周期>60天无法赶上Q1备货，一票否决'],
        ['单一供应商分配上限', f'{MAX_SINGLE_SHARE*100:.0f}%', '为防范断供风险，各市场单品实行70%主供+30%副供双源配比'],
        ['DE/UK VAT退税回笼期', '45天 / 60天', '欧洲进口VAT全额抵扣期间产生的营运资金垫付天数'],
    ]
    write_table(
        wb, '财务与资金参数',
        '供应链财务资金成本、汇率锚及采购准入红线参数',
        ['参数名称', '设定值', '业务口径与依据'], fin_rows, [24, 16, 72],
    )
    sc_rows = [[code, desc, fx_u, fx_e, round(fx_e / fx_u, 4), f"{fm*100:.0f}%",
                '测试CNY/EUR汇率与海运运价变动下的TCO及排名反转']
               for code, desc, fx_u, fx_e, fm in SCENARIOS]
    write_table(
        wb, '汇率与运价敏感性情景',
        '汇率与海运运价敏感性测试标准情景矩阵（含二维交叉测试轴）',
        ['情景编号', '情景名称', 'USD/CNY', 'EUR/CNY', '隐含EUR/USD', '海运运价倍率', '测试目的'],
        sc_rows, [10, 26, 12, 12, 14, 14, 48],
    )
    write_table(
        wb, '口径说明',
        '质检与财务敏感性参数口径说明',
        ['口径项', '说明'],
        [
            ['C4质量不良公式', 'C4 = ROUND(单批第三方验货费/标准采购批次, 2) + ROUND(实测不良率 × ((C1+C2+C3)×不可修复报废率 + 单件海外仓返工处置费), 2)。'],
            ['C5资金占用公式', '货款净占款天数 = 预付比例×(生产交期+加权在途) + 发货款比例×加权在途 - 到仓尾款比例×尾款账期；C5 = ROUND(C1×(净占款天数/365)×6.50% + VAT金额×(VAT回笼天数/365)×6.50%, 2)。'],
            ['运价敏感性边界', '海运运价倍率仅作用于非CIF锁价线路的基准海运段及EU海关CIF完税基数；SUP-05年度CIF锁价与空运加急费率维持合同价不变。'],
        ],
        [18, 96],
    )
    wb.save(os.path.join(ATT, '附件04_质检履约记录与财务敏感性参数.xlsx'))

    # ---------- 附件05 TCO测算规则与合规口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['TCO-01', '主口径与汇率锚', f'全链路TCO统一以USD为主口径核算；基准汇率USD/CNY={FX_USD_CNY:.2f}、EUR/CNY={FX_EUR_CNY:.2f}（EUR/USD=EUR/CNY÷USD/CNY）。C1至C6六大分项各自保留两位小数(ROUND 2)，单位基准TCO = SUM(C1:C6)。', '严禁各分项口径混用'],
        ['TCO-02', '采购基准价与术语拉齐', '原币报价按TCO-01折算USD后保留两位小数，加上离岸段补齐费(EXW/FCA集港报关费；FOB/CIF为0)得C1采购基准价。', '消除EXW/FOB/CIF可比性失真'],
        ['TCO-03', '头程海空运与清关杂费', f'基准海运费=ROUND(CBM×海运单价,2)（CIF报价海运段=0）；空运计费重=MAX(实重, ROUND(CBM×{AIR_VOL_FACTOR},2))；OTD≥96%空运0%、[92%,96%)空运5%、<92%空运12%；目的港清关入仓费=ROUND(CBM×按方拆箱费+按件入仓费,2)；C2=加权干线运费+目的港清关入仓费。', '避免漏算高体积空运成本'],
        ['TCO-04', '目的国关税与VAT口径', 'US按FOB等值完税价(CIF需扣减基准海运)计征(MFN+301+MPF/HMF)；DE/UK按CIF等值完税价(FOB/EXW/FCA须加基准海运)计征关税并加收EPR合规费得C3；DE(19%)/UK(20%)可抵扣进口VAT不计入C3损益，仅作备查并按45/60天垫资计入C5。', 'US FOB vs EU CIF完税差异'],
        ['TCO-05', '质检不良与返工损耗', f'实测不良率=不良退换件数÷累计抽检件数；不良率≥{ENHANCED_INSP_THRESHOLD*100:.1f}%触发加强验货(${INSP_ENH_FEE:.0f}/批，否则${INSP_STD_FEE:.0f}/批)；C4=验货摊销+ROUND(不良率×((C1+C2+C3)×报废率+返工处置费),2)。', '把隐性质量损失显性化'],
        ['TCO-06', '账期与在途资金占用', f'以货物入仓验收日为T=0、年化资金成本率{WACC*100:.2f}%/365天计算货款净占款利息（Net 60到仓尾款产生负向资金收益冲减TCO）并叠加DE/UK VAT垫资利息，保留两位小数得C5。', '长账期优势量化'],
        ['TCO-07', '认证与模具摊销', '单位基准测算C6=ROUND(市场专属认证费÷该品类市场需求量,2)+ROUND(专用模具费÷该品类全球需求量,2)；双源组合总支出核算须注意固定投入按获授标供应商100%实付，不随70%/30%份额缩减。', '区分单件摊销与组合现金实付'],
        ['TCO-08', '质量与合规红线淘汰', f'满足任一红线即一票否决（不可授标）：①实测不良率>{DEFECT_REDLINE*100:.1f}%；②缺失目的国强制认证且补证周期>{CERT_WAIT_REDLINE}天；③2026可用产能=0。', '严防低价劣质品准入'],
        ['TCO-09', '双源授标与保供原则', f'合格报价按目的国单位基准TCO升序排名，各(品类×目的国)槽位按主供{MAX_SINGLE_SHARE*100:.0f}%+副供{(1-MAX_SINGLE_SHARE)*100:.0f}%分配，须校验各供应商跨区总分配量满足MOQ≤分配量≤年度产能上限，并与名义最低价直采方案对比降本额。', '兼顾TCO最优与供应链韧性'],
        ['TCO-10', '汇率运价敏感性与留痕', '测算8大单因素情景及(USD/CNY×运价)、(EUR/CNY×运价)二维交叉矩阵，识别排名反转临界点及全渠道落地毛利率达标情况，交付物全部使用真实Excel公式可独立复算。', '支撑合同锁价与动态切换'],
    ]
    write_table(
        wb, 'TCO规则总表',
        '棉朵BloomBaby 2026跨境采购TCO测算核心规则总表（TCO-01~TCO-10）',
        ['规则编号', '规则名称', '计算逻辑与决策正文', '业务目的'],
        rules, [10, 22, 92, 26],
    )
    write_table(
        wb, '术语与空运映射表',
        '贸易术语(EXW/FOB/FCA/CIF)计算开关与空运比例映射表',
        ['维度', '判定条件', 'C1离岸补齐', 'C2基准海运段', 'US完税价格基数', 'EU完税价格基数'],
        [
            ['EXW', '工厂交货', '+离岸补齐费', '+CBM×海运单价', 'C1', 'C1+基准海运'],
            ['FCA', '货交承运人', '+离岸补齐费', '+CBM×海运/干线单价', 'C1', 'C1+基准干线'],
            ['FOB', '装运港船上交货', '0', '+CBM×海运单价', 'C1', 'C1+基准海运'],
            ['CIF', '含海运目的港交货', '0', '0(已含海运;仅算空运溢价差)', 'C1-基准海运', 'C1'],
        ],
        [10, 22, 16, 26, 18, 18],
    )
    write_table(
        wb, '红线与边界案例字典',
        '质量合规一票否决阈值与典型反面教材边界说明',
        ['案例标识', '触发规则', '原始指标', '处置结果与审计意义'],
        [
            ['FM-02 × SUP-01', 'TCO-08双重红线', 'FOB CNY 158($22.25)全场最低，但不良率4.20%>3.50%，缺CE/LFGB需75天>60天', '一票淘汰（可用产能置0），防止仅看最低报价引入批量售后召回风险'],
            ['BB-1000 × SUP-01', 'TCO-02/03/05/07综合陷阱', 'EXW CNY 540($76.06)最低，但EXW补齐+12%体积重空运+2.90%不良+高额模具认证摊销', '虽未超3.50%红线但US/DE/UK单位TCO高达$122.61~$126.69，全场最贵'],
            ['BB-1000全渠道毛利', 'SKU总表目标毛利校验', '48%目标毛利对应成本上限$103.48；全链路含尾程落地成本$107.22~$113.31', '7个渠道均低于48%目标(43.06%~46.12%)，提示必须针对性谈降FOB或再压缩体积'],
            ['固定投入不可切分', 'TCO-07组合实付校验', '双源70/30分配导致每家获授标供应商均需全额支付模具与认证现金投入', f'组合变动TCO+实付固定现金合计${SPEND_C[2]:,.2f}，防止单价简单乘销量低估双源固定开支'],
        ],
        [20, 22, 46, 56],
    )
    write_table(
        wb, '交付物结构与留痕字典',
        '交付物《2026跨境采购全链路TCO测算与寻源决策台账.xlsx》结构标准（6 Sheet）',
        ['Sheet序号', '工作表名称', '核心内容与公式要求'],
        [
            ['Sheet 1', '决策总览与方案对比', 'KPI总览、方案A/B/C年度总支出对比、9槽位最优双源授标汇总、5供应商综合评估（全公式汇总）'],
            ['Sheet 2', '全链路TCO测算明细', '30行(10报价×3目的国)全链路C1~C6逐项测算底稿、准入状态与市场内排名（全公式联动）'],
            ['Sheet 3', '双源授标与固定成本核验', '9槽位方案A/B/C逐槽位测算、10条报价MOQ/产能核验与固定认证模具100%现金实付勾稽'],
            ['Sheet 4', '全渠道落地成本与毛利分析', '3品类×7渠道(Amazon US/Shopify/LA-P01/NY-P01/SEA-P01/Amazon DE/UK)21行落地TCO与毛利率达标核验'],
            ['Sheet 5', '汇率与运价敏感性分析', '8大情景单位TCO与排名反转判定、USD/CNY×运价与EUR/CNY×运价双维矩阵、临界反转点与底层明细公式'],
            ['Sheet 6', '参数基准与口径字典', '汇率锚/WACC/红线阈值/税费规则单源参数区（供Sheet 1~5跨表引用）及指标血缘字典'],
        ],
        [12, 28, 80],
    )
    wb.save(os.path.join(ATT, '附件05_TCO测算规则与合规口径.xlsx'))


# ============================================================
# 8. 生成交付工作簿（6个Sheet，全部计算使用真实Excel公式且无任何超长公式）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws1 = wb.create_sheet('决策总览与方案对比')
    ws2 = wb.create_sheet('全链路TCO测算明细')
    ws3 = wb.create_sheet('双源授标与固定成本核验')
    ws4 = wb.create_sheet('全渠道落地成本与毛利分析')
    ws5 = wb.create_sheet('汇率与运价敏感性分析')
    ws6 = wb.create_sheet('参数基准与口径字典')

    S6 = "'参数基准与口径字典'"
    S2 = "'全链路TCO测算明细'"
    S3 = "'双源授标与固定成本核验'"
    S4 = "'全渠道落地成本与毛利分析'"

    # --------------------------------------------------------
    # Sheet 6: 参数基准与口径字典
    # --------------------------------------------------------
    sw6 = SheetWriter(ws6)
    sw6.title('全链路采购TCO核心基准参数与数据血缘字典', 4)
    sw6.header(['参数编号', '参数名称', '参数值', '口径说明与来源'])
    params6 = [
        ['P01', 'USD/CNY基准汇率', FX_USD_CNY, '附件04/TCO-01：人民币兑美元基准汇率'],
        ['P02', 'EUR/CNY基准汇率', FX_EUR_CNY, '附件04/TCO-01：欧元兑人民币基准汇率'],
        ['P03', '隐含EUR/USD汇率', '=C4/C3', '自动推导 = EUR/CNY ÷ USD/CNY'],
        ['P04', '年化资金成本率(WACC)', WACC, '附件04/TCO-06：按365天折算'],
        ['P05', '每年计息天数', DAYS_YEAR, '附件04/TCO-06：标准365天'],
        ['P06', '空运体积重换算系数', AIR_VOL_FACTOR, '附件03/TCO-03：1 CBM = 167 kg'],
        ['P07', '质量不良率淘汰红线', DEFECT_REDLINE, '附件04/TCO-08：实测不良率>3.5%淘汰'],
        ['P08', '加强验货触发阈值', ENHANCED_INSP_THRESHOLD, '附件04/TCO-05：不良率≥2.5%按$480/批'],
        ['P09', '标准第三方验货费(USD/批)', INSP_STD_FEE, '附件04/TCO-05'],
        ['P10', '加强第三方验货费(USD/批)', INSP_ENH_FEE, '附件04/TCO-05'],
        ['P11', '准入认证等待红线(天)', CERT_WAIT_REDLINE, '附件04/TCO-08：补证周期>60天淘汰'],
        ['P12', '单一供应商最高配比', MAX_SINGLE_SHARE, '附件04/TCO-09：70%主供+30%副供'],
        ['P13', '默认海运运价倍率', 1.00, '基准情景倍率100%'],
    ]
    param_rows = {}
    for pr in params6:
        rn = sw6.row(pr)
        param_rows[pr[0]] = rn
    ws6.cell(row=param_rows['P03'], column=3).number_format = '0.0000'
    for pk in ('P04', 'P07', 'P08', 'P12', 'P13'):
        ws6.cell(row=param_rows[pk], column=3).number_format = '0.00%' if pk in ('P04', 'P07', 'P08') else '0%'

    C_FXU = f'{S6}!$C${param_rows["P01"]}'
    C_FXE = f'{S6}!$C${param_rows["P02"]}'
    C_WACC = f'{S6}!$C${param_rows["P04"]}'
    C_DAYS = f'{S6}!$C${param_rows["P05"]}'
    C_VOLF = f'{S6}!$C${param_rows["P06"]}'
    C_DEFR = f'{S6}!$C${param_rows["P07"]}'
    C_ENHT = f'{S6}!$C${param_rows["P08"]}'
    C_ISTD = f'{S6}!$C${param_rows["P09"]}'
    C_IENH = f'{S6}!$C${param_rows["P10"]}'
    C_CWAT = f'{S6}!$C${param_rows["P11"]}'
    C_FMULT = f'{S6}!$C${param_rows["P13"]}'

    sw6.blank()
    sw6.header(['指标项', '计算公式逻辑', '依据规则', '数据源文件'])
    for dr in [
        ['C1 采购基准价', 'ROUND(原币折算USD,2) + 离岸段补齐费(EXW/FCA)', 'TCO-01/02', '附件02'],
        ['C2 头程海空运与清关', '非CIF按(1-空运比)×海运+空运比×空运；CIF仅计空运超额差价；加目的港清关入仓费', 'TCO-03', '附件01/02/03'],
        ['C3 目的国关税与合规', 'US按FOB等值×(MFN+301+MPF)；DE/UK按CIF等值×MFN+EPR费(VAT不入损益)', 'TCO-04', '附件03'],
        ['C4 质检不良与返工', '第三方验货摊销 + 实测不良率×((C1+C2+C3)×报废率 + 单件返工处置费)', 'TCO-05', '附件01/04'],
        ['C5 账期与资金占用', 'C1×净占款天数/365×6.5% + 可抵扣VAT×回笼天数/365×6.5%（T=0为到仓日）', 'TCO-06', '附件02/03/04'],
        ['C6 认证模具摊销', '市场专属认证费÷市场年度需求 + 专用模具费÷品类全球年度需求', 'TCO-07', '附件01/02'],
        ['组合总支出核算', 'SUM(数量×单位可变TCO) + 获授标供应商100%实付固定认证模具费', 'TCO-07/09', 'Sheet 3'],
    ]:
        sw6.row(dr)
    autowidth(ws6, [24, 58, 16, 20])
    ws6.freeze_panes = 'A3'

    # --------------------------------------------------------
    # Sheet 2: 全链路TCO测算明细（30行：T01~T30）
    # --------------------------------------------------------
    s2_headers = [
        '测算ID', 'SKU编码', '目的国', '供应商ID', '起运地', '贸易术语', '报价币种',
        '原币单价', '离岸补齐USD', '实重kg', '体积CBM', '批次件数', '报废率', '返工费USD',
        '生产交期天', 'OTD准交率', '预付比', '发货款比', '尾款比', '账期天',
        '实测不良率', '认证周期天', '可用产能件', '干线运价/CBM', '空运单价/kg',
        '干线天', '空运天', '目的港方费', '目的港件费', '综合关税率', 'EPR费USD',
        'VAT税率', 'VAT回笼天', '市场认证费USD', '模具费USD', '市场需求件', '全球需求件',
        '折算USD单价', 'C1采购基准价', '基准海运费', '空运计费重', '空运比例', '基准空运费',
        'C2头程物流', '加权在途天', '完税价格', 'C3关税合规', '可抵扣VAT',
        'C4质检不良', '净占款天数', 'C5账期资金', 'C6认证模具',
        '单位基准TCO', '单位可变TCO', '折合CNY_TCO', '准入状态', '市场内排名', '排名查找键',
    ]
    ncol_s2 = len(s2_headers)
    COL = {h: get_column_letter(i + 1) for i, h in enumerate(s2_headers)}

    sw2 = SheetWriter(ws2)
    sw2.title('2026跨境采购全链路TCO测算明细底稿（3品类×5供应商=10报价×3目的国=30行，USD主口径）', ncol_s2)
    sw2.header(s2_headers)

    row_lookup_s2 = {}
    t_counter = 1
    for p in PROPOSALS:
        ci = CAT_MAP[p['sku']]
        orig_c = SUP_MAP[p['sup']]['country']
        for dest in DEST_ORDER:
            fr = FREIGHT_RATES[(p['origin'], dest)]
            dr = DUTY_RATES[(p['sku'], orig_c, dest)]
            m_dem = DEMAND_BY_SKU_DEST[(p['sku'], 'US')] if dest == 'US' else DEMAND_EU[p['sku']]
            m_cert = p['cert_us'] if dest == 'US' else p['cert_eu']
            duty_tot = round(dr['mfn'] + dr['ex301'] + dr['mpf'], 4)
            def_r = round(p['defects'] / p['sampled'], 4)

            rr = sw2.r + 1
            cB, cC = COL['SKU编码'], COL['目的国']
            cF, cG, cH, cI = COL['贸易术语'], COL['报价币种'], COL['原币单价'], COL['离岸补齐USD']
            cJ, cK, cL, cM, cN = COL['实重kg'], COL['体积CBM'], COL['批次件数'], COL['报废率'], COL['返工费USD']
            cO, cP, cQ, cR, cS, cT = COL['生产交期天'], COL['OTD准交率'], COL['预付比'], COL['发货款比'], COL['尾款比'], COL['账期天']
            cU, cV, cW = COL['实测不良率'], COL['认证周期天'], COL['可用产能件']
            cX, cY, cZ, cAA = COL['干线运价/CBM'], COL['空运单价/kg'], COL['干线天'], COL['空运天']
            cAB, cAC = COL['目的港方费'], COL['目的港件费']
            cAD, cAE, cAF, cAG = COL['综合关税率'], COL['EPR费USD'], COL['VAT税率'], COL['VAT回笼天']
            cAH, cAI, cAJ, cAK = COL['市场认证费USD'], COL['模具费USD'], COL['市场需求件'], COL['全球需求件']

            cAL, cAM, cAN, cAO = COL['折算USD单价'], COL['C1采购基准价'], COL['基准海运费'], COL['空运计费重']
            cAP, cAQ, cAR, cAS = COL['空运比例'], COL['基准空运费'], COL['C2头程物流'], COL['加权在途天']
            cAT, cAU, cAV, cAW = COL['完税价格'], COL['C3关税合规'], COL['可抵扣VAT'], COL['C4质检不良']
            cAX, cAY, cAZ, cBA = COL['净占款天数'], COL['C5账期资金'], COL['C6认证模具'], COL['单位基准TCO']
            cBB, cBD, cBE = COL['单位可变TCO'], COL['准入状态'], COL['市场内排名']

            f_qusd = f'=ROUND(IF({cG}{rr}="USD",{cH}{rr},IF({cG}{rr}="CNY",{cH}{rr}/{C_FXU},{cH}{rr}*{C_FXE}/{C_FXU})),2)'
            f_c1 = f'=ROUND({cAL}{rr}+{cI}{rr},2)'
            f_seab = f'=ROUND({cK}{rr}*{cX}{rr}*{C_FMULT},2)'
            f_airw = f'=MAX({cJ}{rr},ROUND({cK}{rr}*{C_VOLF},2))'
            f_airr = f'=IF({cP}{rr}>=0.96,0,IF({cP}{rr}>=0.92,0.05,0.12))'
            f_airc = f'=ROUND({cAO}{rr}*{cY}{rr},2)'
            f_c2 = (
                f'=ROUND(IF({cF}{rr}="CIF",ROUND({cAP}{rr}*MAX(0,{cAQ}{rr}-ROUND({cK}{rr}*{cX}{rr},2)),2),'
                f'ROUND((1-{cAP}{rr})*{cAN}{rr}+{cAP}{rr}*{cAQ}{rr},2))+ROUND({cK}{rr}*{cAB}{rr}+{cAC}{rr},2),2)'
            )
            f_trd = f'=ROUND((1-{cAP}{rr})*{cZ}{rr}+{cAP}{rr}*{cAA}{rr},1)'
            f_cv = f'=ROUND(IF({cC}{rr}="US",IF({cF}{rr}="CIF",{cAM}{rr}-ROUND({cK}{rr}*{cX}{rr},2),{cAM}{rr}),IF({cF}{rr}="CIF",{cAM}{rr},{cAM}{rr}+{cAN}{rr})),2)'
            f_c3 = f'=ROUND(ROUND({cAT}{rr}*{cAD}{rr},2)+{cAE}{rr},2)'
            f_vat = f'=IF({cC}{rr}="US",0,ROUND(({cAT}{rr}+ROUND({cAT}{rr}*{cAD}{rr},2))*{cAF}{rr},2))'
            f_c4 = f'=ROUND(ROUND(IF({cU}{rr}>={C_ENHT},{C_IENH},{C_ISTD})/{cL}{rr},2)+ROUND({cU}{rr}*(({cAM}{rr}+{cAR}{rr}+{cAU}{rr})*{cM}{rr}+{cN}{rr}),2),2)'
            f_find = f'=ROUND({cQ}{rr}*({cO}{rr}+{cAS}{rr})+{cR}{rr}*{cAS}{rr}-{cS}{rr}*{cT}{rr},2)'
            f_c5 = f'=ROUND({cAM}{rr}*({cAX}{rr}/{C_DAYS})*{C_WACC}+{cAV}{rr}*({cAG}{rr}/{C_DAYS})*{C_WACC},2)'
            f_c6 = f'=ROUND(ROUND({cAH}{rr}/{cAJ}{rr},2)+ROUND({cAI}{rr}/{cAK}{rr},2),2)'
            f_tco = f'=ROUND({cAM}{rr}+{cAR}{rr}+{cAU}{rr}+{cAW}{rr}+{cAY}{rr}+{cAZ}{rr},2)'
            f_var = f'=ROUND({cAM}{rr}+{cAR}{rr}+{cAU}{rr}+{cAW}{rr}+{cAY}{rr},2)'
            f_cny = f'=ROUND({cBA}{rr}*{C_FXU},2)'
            f_stat = f'=IF(OR({cU}{rr}>{C_DEFR},{cV}{rr}>{C_CWAT}),"淘汰-质量/合规红线",IF({cW}{rr}<=0,"淘汰-无可用产能","合格"))'
            f_rank = f'=IF({cBD}{rr}<>"合格","淘汰",COUNTIFS(${cB}$3:${cB}$32,{cB}{rr},${cC}$3:${cC}$32,{cC}{rr},${cBD}$3:${cBD}$32,"合格",${cBA}$3:${cBA}$32,"<"&{cBA}{rr})+1)'
            f_key = f'={cB}{rr}&"|"&{cC}{rr}&"|"&{cBE}{rr}'

            sw2.row([
                f'T{t_counter:02d}', p['sku'], dest, p['sup'], p['origin'], p['inco'], p['curr'],
                p['quotes'][dest], p['orig_add'], ci['wt'], ci['cbm'], ci['batch'], ci['scrap'], ci['rework'],
                p['lead'], p['otd'], p['p1'], p['p2'], p['p3'], p['cred'],
                def_r, p['cert_wait'], p['cap'], fr['sea_cbm'], fr['air_kg'],
                fr['sea_days'], fr['air_days'], fr['port_cbm'], fr['port_u'], duty_tot, dr['epr'],
                dr['vat'], dr['vat_days'], m_cert, p['mold'], m_dem, DEMAND_GLOBAL[p['sku']],
                f_qusd, f_c1, f_seab, f_airw, f_airr, f_airc,
                f_c2, f_trd, f_cv, f_c3, f_vat,
                f_c4, f_find, f_c5, f_c6,
                f_tco, f_var, f_cny, f_stat, f_rank, f_key,
            ])
            row_lookup_s2[(p['sku'], p['sup'], dest)] = rr
            t_counter += 1

    for rr in range(3, 33):
        for col_n in ['OTD准交率', '预付比', '发货款比', '尾款比', '实测不良率', '综合关税率', 'VAT税率', '空运比例']:
            ws2[f'{COL[col_n]}{rr}'].number_format = '0.00%'
        for col_n in ['折算USD单价', 'C1采购基准价', 'C2头程物流', 'C3关税合规', 'C4质检不良', 'C5账期资金', 'C6认证模具', '单位基准TCO', '单位可变TCO', '折合CNY_TCO']:
            ws2[f'{COL[col_n]}{rr}'].number_format = '0.00'
    autowidth(ws2, [8] * 7 + [11] * (ncol_s2 - 7))
    ws2.freeze_panes = 'E3'

    # --------------------------------------------------------
    # Sheet 3: 双源授标与固定成本核验
    # --------------------------------------------------------
    s3_headers = [
        'SKU编码', '目的国', '年度需求量',
        '方案A直采供应商', '方案A单位可变TCO', '方案A变动总额',
        '方案B单源最优', '方案B单位可变TCO', '方案B变动总额',
        '方案C主供(70%)', '主供分配量', '主供单位可变TCO', '主供基准TCO',
        '方案C副供(30%)', '副供分配量', '副供单位可变TCO', '副供基准TCO',
        '方案C加权基准TCO', '方案C变动总额',
    ]
    sw3 = SheetWriter(ws3)
    sw3.title('双源授标方案测算与固定认证模具现金核验（9槽位 × 3方案 + 10报价MOQ/产能校验）', len(s3_headers))
    sw3.header(s3_headers)

    c_sku2 = COL['SKU编码']
    c_dst2 = COL['目的国']
    c_sup2 = COL['供应商ID']
    c_var2 = COL['单位可变TCO']
    c_tco2 = COL['单位基准TCO']
    c_key2 = COL['排名查找键']

    s3_slot_rows = {}
    s3_slot_start = sw3.r + 1
    for s in SLOTS_C:
        sku, dest = s['sku'], s['dest']
        elig_a = sorted(
            set(r['sup'] for r in BASE_ROWS if r['sku'] == sku and r['elig']),
            key=lambda sp: BASE_MAP[(sku, sp, 'US')]['q_usd'],
        )[0]
        rr = sw3.r + 1
        f_var_a = f'=SUMIFS({S2}!${c_var2}$3:${c_var2}$32,{S2}!${c_sku2}$3:${c_sku2}$32,A{rr},{S2}!${c_dst2}$3:${c_dst2}$32,B{rr},{S2}!${c_sup2}$3:${c_sup2}$32,D{rr})'
        f_tot_a = f'=ROUND(C{rr}*E{rr},2)'
        f_sup_b = f'=INDEX({S2}!${c_sup2}$3:${c_sup2}$32,MATCH(A{rr}&"|"&B{rr}&"|1",{S2}!${c_key2}$3:${c_key2}$32,0))'
        f_var_b = f'=SUMIFS({S2}!${c_var2}$3:${c_var2}$32,{S2}!${c_sku2}$3:${c_sku2}$32,A{rr},{S2}!${c_dst2}$3:${c_dst2}$32,B{rr},{S2}!${c_sup2}$3:${c_sup2}$32,G{rr})'
        f_tot_b = f'=ROUND(C{rr}*H{rr},2)'
        f_s1 = f'=INDEX({S2}!${c_sup2}$3:${c_sup2}$32,MATCH(A{rr}&"|"&B{rr}&"|1",{S2}!${c_key2}$3:${c_key2}$32,0))'
        f_q1 = f'=ROUND(C{rr}*0.7,0)'
        f_v1 = f'=SUMIFS({S2}!${c_var2}$3:${c_var2}$32,{S2}!${c_sku2}$3:${c_sku2}$32,A{rr},{S2}!${c_dst2}$3:${c_dst2}$32,B{rr},{S2}!${c_sup2}$3:${c_sup2}$32,J{rr})'
        f_t1 = f'=SUMIFS({S2}!${c_tco2}$3:${c_tco2}$32,{S2}!${c_sku2}$3:${c_sku2}$32,A{rr},{S2}!${c_dst2}$3:${c_dst2}$32,B{rr},{S2}!${c_sup2}$3:${c_sup2}$32,J{rr})'
        f_s2 = f'=INDEX({S2}!${c_sup2}$3:${c_sup2}$32,MATCH(A{rr}&"|"&B{rr}&"|2",{S2}!${c_key2}$3:${c_key2}$32,0))'
        f_q2 = f'=C{rr}-K{rr}'
        f_v2 = f'=SUMIFS({S2}!${c_var2}$3:${c_var2}$32,{S2}!${c_sku2}$3:${c_sku2}$32,A{rr},{S2}!${c_dst2}$3:${c_dst2}$32,B{rr},{S2}!${c_sup2}$3:${c_sup2}$32,N{rr})'
        f_t2 = f'=SUMIFS({S2}!${c_tco2}$3:${c_tco2}$32,{S2}!${c_sku2}$3:${c_sku2}$32,A{rr},{S2}!${c_dst2}$3:${c_dst2}$32,B{rr},{S2}!${c_sup2}$3:${c_sup2}$32,N{rr})'
        f_wtco = f'=ROUND(0.7*M{rr}+0.3*Q{rr},2)'
        f_totc = f'=ROUND(K{rr}*L{rr}+O{rr}*P{rr},2)'

        sw3.row([
            sku, dest, s['dem'],
            elig_a, f_var_a, f_tot_a,
            f_sup_b, f_var_b, f_tot_b,
            f_s1, f_q1, f_v1, f_t1,
            f_s2, f_q2, f_v2, f_t2,
            f_wtco, f_totc,
        ])
        s3_slot_rows[(sku, dest)] = rr
    s3_slot_end = sw3.r

    r_slot_tot = sw3.row([
        '变动成本小计', 'ALL', f'=SUM(C{s3_slot_start}:C{s3_slot_end})',
        '-', '-', f'=SUM(F{s3_slot_start}:F{s3_slot_end})',
        '-', '-', f'=SUM(I{s3_slot_start}:I{s3_slot_end})',
        '-', f'=SUM(K{s3_slot_start}:K{s3_slot_end})', '-', '-',
        '-', f'=SUM(O{s3_slot_start}:O{s3_slot_end})', '-', '-',
        '-', f'=SUM(S{s3_slot_start}:S{s3_slot_end})',
    ], bold=True, fill_hex='F2F4F8')

    sw3.blank()
    sw3.subtitle('表3B：10条报价年度分配量、MOQ/产能校验与固定认证模具100%现金实付核算')
    h3b = [
        '报价ID', 'SKU编码', '供应商ID', 'MOQ', '年度可用产能',
        'US认证费USD', 'EU认证费USD', '模具费USD',
        '方案A分配量', '方案A实付固定USD',
        '方案B分配量', '方案B实付固定USD',
        '方案C分配量', '方案C US量', '方案C EU量', '方案C实付固定USD',
        'MOQ与产能校验',
    ]
    sw3.header(h3b)
    r3b_start = sw3.r + 1
    for p in PROPOSALS:
        rr = sw3.r + 1
        f_qa = f'=SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$D$3:$D$11,C{rr})'
        f_fa = (
            f'=IF(I{rr}>0,H{rr},0)'
            f'+IF(SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$B$3:$B$11,"US",$D$3:$D$11,C{rr})>0,F{rr},0)'
            f'+IF((SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$B$3:$B$11,"DE",$D$3:$D$11,C{rr})+SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$B$3:$B$11,"UK",$D$3:$D$11,C{rr}))>0,G{rr},0)'
        )
        f_qb = f'=SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$G$3:$G$11,C{rr})'
        f_fb = (
            f'=IF(K{rr}>0,H{rr},0)'
            f'+IF(SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$B$3:$B$11,"US",$G$3:$G$11,C{rr})>0,F{rr},0)'
            f'+IF((SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$B$3:$B$11,"DE",$G$3:$G$11,C{rr})+SUMIFS($C$3:$C$11,$A$3:$A$11,B{rr},$B$3:$B$11,"UK",$G$3:$G$11,C{rr}))>0,G{rr},0)'
        )
        f_qc_us = f'=SUMIFS($K$3:$K$11,$A$3:$A$11,B{rr},$B$3:$B$11,"US",$J$3:$J$11,C{rr})+SUMIFS($O$3:$O$11,$A$3:$A$11,B{rr},$B$3:$B$11,"US",$N$3:$N$11,C{rr})'
        f_qc_eu = (
            f'=SUMIFS($K$3:$K$11,$A$3:$A$11,B{rr},$B$3:$B$11,"DE",$J$3:$J$11,C{rr})+SUMIFS($O$3:$O$11,$A$3:$A$11,B{rr},$B$3:$B$11,"DE",$N$3:$N$11,C{rr})'
            f'+SUMIFS($K$3:$K$11,$A$3:$A$11,B{rr},$B$3:$B$11,"UK",$J$3:$J$11,C{rr})+SUMIFS($O$3:$O$11,$A$3:$A$11,B{rr},$B$3:$B$11,"UK",$N$3:$N$11,C{rr})'
        )
        f_qc = f'=N{rr}+O{rr}'
        f_fc = f'=IF(M{rr}>0,H{rr},0)+IF(N{rr}>0,F{rr},0)+IF(O{rr}>0,G{rr},0)'
        f_chk = f'=IF(M{rr}=0,IF(E{rr}=0,"已淘汰-未授标","备选未中标"),IF(AND(M{rr}>=D{rr},M{rr}<=E{rr}),"通过(满足MOQ与产能)","超限预警"))'
        sw3.row([
            p['qid'], p['sku'], p['sup'], p['moq'], p['cap'],
            p['cert_us'], p['cert_eu'], p['mold'],
            f_qa, f_fa, f_qb, f_fb, f_qc, f_qc_us, f_qc_eu, f_fc, f_chk,
        ])
    r3b_end = sw3.r
    r_fix_tot = sw3.row([
        '固定支出小计', '-', '-', '-', '-',
        f'=SUM(F{r3b_start}:F{r3b_end})', f'=SUM(G{r3b_start}:G{r3b_end})', f'=SUM(H{r3b_start}:H{r3b_end})',
        f'=SUM(I{r3b_start}:I{r3b_end})', f'=SUM(J{r3b_start}:J{r3b_end})',
        f'=SUM(K{r3b_start}:K{r3b_end})', f'=SUM(L{r3b_start}:L{r3b_end})',
        f'=SUM(M{r3b_start}:M{r3b_end})', f'=SUM(N{r3b_start}:N{r3b_end})', f'=SUM(O{r3b_start}:O{r3b_end})',
        f'=SUM(P{r3b_start}:P{r3b_end})', '100%合规',
    ], bold=True, fill_hex='F2F4F8')

    sw3.blank()
    sw3.header(['方案名称', '变动成本总额USD', '固定认证模具实付USD', '年度采购总支出USD', '折合CNY万元', '较方案A降本USD', '较方案A降本%'])
    r_3c_a = sw3.r + 1
    sw3.row(['方案A：合格名义最低报价直采(100%单源)', f'=F{r_slot_tot}', f'=J{r_fix_tot}', f'=B{r_3c_a}+C{r_3c_a}', f'=ROUND(D{r_3c_a}*{C_FXU}/10000,2)', 0, 0])
    r_3c_b = sw3.r + 1
    sw3.row(['方案B：纯TCO最优无约束单源(违背70%红线)', f'=I{r_slot_tot}', f'=L{r_fix_tot}', f'=B{r_3c_b}+C{r_3c_b}', f'=ROUND(D{r_3c_b}*{C_FXU}/10000,2)', f'=D{r_3c_a}-D{r_3c_b}', f'=F{r_3c_b}/D{r_3c_a}'])
    r_3c_c = sw3.r + 1
    sw3.row(['方案C：推荐合规双源70%/30%组合(满足MOQ/产能)', f'=S{r_slot_tot}', f'=P{r_fix_tot}', f'=B{r_3c_c}+C{r_3c_c}', f'=ROUND(D{r_3c_c}*{C_FXU}/10000,2)', f'=D{r_3c_a}-D{r_3c_c}', f'=F{r_3c_c}/D{r_3c_a}'])
    for r_i in (r_3c_a, r_3c_b, r_3c_c):
        for c_i in (2, 3, 4, 5, 6):
            ws3.cell(row=r_i, column=c_i).number_format = '#,##0.00'
        ws3.cell(row=r_i, column=7).number_format = '0.00%'
    autowidth(ws3, [16] + [15] * (len(s3_headers) - 1))
    ws3.freeze_panes = 'C3'

    # --------------------------------------------------------
    # Sheet 4: 全渠道落地成本与毛利分析（21行）
    # --------------------------------------------------------
    s4_headers = [
        'SKU编码', '商品名称', '终端渠道', '目的国', '2026需求量',
        '建议零售价USD', '目标毛利率', '目的国加权采购TCO', '境内尾程分拨费',
        '全渠道落地单价USD', '全渠道落地总额USD', '单件毛利额USD', '实算毛利率',
        '毛利偏差(pct)', '达标判定',
    ]
    sw4 = SheetWriter(ws4)
    sw4.title('2026全渠道落地成本与毛利率达标核验（3品类×7渠道=21行，基于方案C双源加权采购TCO）', len(s4_headers))
    sw4.header(s4_headers)

    r4_start = sw4.r + 1
    for row in CHANNEL_DEMAND:
        sku, ch, dest, qty, lm = row['sku'], row['channel'], row['dest'], row['qty'], row['last_mile']
        ci = CAT_MAP[sku]
        s3_r = s3_slot_rows[(sku, dest)]
        rr = sw4.r + 1
        sw4.row([
            sku, ci['name'], ch, dest, qty, ci['msrp'], ci['gm_tgt'],
            f'={S3}!R{s3_r}', lm, f'=ROUND(H{rr}+I{rr},2)', f'=ROUND(E{rr}*J{rr},2)',
            f'=ROUND(F{rr}-J{rr},2)', f'=(F{rr}-J{rr})/F{rr}', f'=M{rr}-G{rr}',
            f'=IF(M{rr}>=G{rr},"达标","低于目标")',
        ])
        ws4.cell(row=rr, column=7).number_format = '0.0%'
        ws4.cell(row=rr, column=13).number_format = '0.00%'
        ws4.cell(row=rr, column=14).number_format = '+0.00%;-0.00%;0.00%'
        ws4.cell(row=rr, column=11).number_format = '#,##0.00'
    r4_end = sw4.r
    r4_tot = sw4.r + 1
    sw4.row([
        '合计/达标汇总', '-', '7大渠道×3品类', 'ALL', f'=SUM(E{r4_start}:E{r4_end})',
        '-', '-', f'=SUMPRODUCT(E{r4_start}:E{r4_end},H{r4_start}:H{r4_end})/E{r4_tot}',
        f'=SUMPRODUCT(E{r4_start}:E{r4_end},I{r4_start}:I{r4_end})/E{r4_tot}',
        f'=K{r4_tot}/E{r4_tot}', f'=SUM(K{r4_start}:K{r4_end})', '-', '-', '-',
        f'=COUNTIF(O{r4_start}:O{r4_end},"达标")&"/"&COUNTA(O{r4_start}:O{r4_end})&"达标"',
    ], bold=True, fill_hex='F2F4F8')
    ws4.cell(row=r4_tot, column=11).number_format = '#,##0.00'

    sw4.blank()
    sw4.header(['全渠道采购与方案C总支出勾稽项目', '金额USD', '说明'])
    r4_rec_1 = sw4.row(['1. 全渠道加权基准采购TCO总额(SUMPRODUCT)', f'=ROUND(SUMPRODUCT(E{r4_start}:E{r4_end},H{r4_start}:H{r4_end}),2)', '按C6基准摊销分摊计算'])
    r4_rec_2 = sw4.row(['2. 方案C年度实付采购总支出(Sheet 3)', f'={S3}!D{r_3c_c}', '变动TCO + 双源获授标供应商100%固定认证模具实付'])
    r4_rec_3 = sw4.row(['3. 双源固定认证模具不可切分复投溢价(2-1)', f'=ROUND(B{r4_rec_2}-B{r4_rec_1},2)', '因双源30%副供须独立开模与认证产生的固定实付净增'])
    r4_rec_4 = sw4.row(['4. 境内尾程分拨总费用', f'=ROUND(SUMPRODUCT(E{r4_start}:E{r4_end},I{r4_start}:I{r4_end}),2)', 'Amazon US/Shopify/LA-P01/NY-P01/SEA-P01/DE/UK尾程入仓'])
    r4_rec_5 = sw4.row(['5. 方案C全链路含尾程现金总支出(2+4)', f'=ROUND(B{r4_rec_2}+B{r4_rec_4},2)', '2026全渠道采购+境内入仓实付预算总额'])
    for r_i in (r4_rec_1, r4_rec_2, r4_rec_3, r4_rec_4, r4_rec_5):
        ws4.cell(row=r_i, column=2).number_format = '#,##0.00'
    autowidth(ws4, [14, 16, 18, 10, 14, 14, 12, 18, 16, 18, 18, 14, 12, 14, 16])
    ws4.freeze_panes = 'D3'

    # --------------------------------------------------------
    # Sheet 5: 汇率与运价敏感性分析（采用垂直标准化底稿表5E，确保全部公式<350字符）
    # --------------------------------------------------------
    sw5 = SheetWriter(ws5)
    sw5.title('汇率(USD/CNY & EUR/CNY)与海运运价双维敏感性分析及排名反转识别', 15)
    sw5.header(['情景编号', '情景描述', 'USD/CNY', 'EUR/CNY', '海运倍率', '方案C变动成本USD', '方案C固定实付USD', '方案C总支出USD', '较基准E0变动USD', '较基准E0变动%', 'BB-1000 DE胜出', 'BB-1000 UK胜出'])
    r5a_start = sw5.r + 1
    for code, desc, fx_u, fx_e, fm in SCENARIOS:
        sw5.row([code, desc, fx_u, fx_e, fm, None, None, None, None, None, None, None])
    r5a_end = sw5.r

    # 5B: 重点竞标对决单位基准TCO在8情景下的明细对比
    sw5.blank()
    sw5.subtitle('表5B：重点竞标供应商分情景单位基准TCO(USD)与排序反转明细')
    h5b = ['SKU', '目的国', '供应商ID', '情景E0基准'] + [sc[0] for sc in SCENARIOS[1:]] + ['情景最高-最低差']
    r5b_hdr = sw5.header(h5b)
    contested = [
        ('BB-1000', 'US', 'SUP-02'), ('BB-1000', 'US', 'SUP-04'), ('BB-1000', 'US', 'SUP-01'),
        ('BB-1000', 'DE', 'SUP-02'), ('BB-1000', 'DE', 'SUP-03'),
        ('BB-1000', 'UK', 'SUP-02'), ('BB-1000', 'UK', 'SUP-03'),
        ('FM-02', 'US', 'SUP-04'), ('FM-02', 'US', 'SUP-02'),
        ('FM-02', 'DE', 'SUP-02'), ('FM-02', 'DE', 'SUP-04'),
        ('BS-4P', 'US', 'SUP-04'), ('BS-4P', 'US', 'SUP-05'),
        ('BS-4P', 'DE', 'SUP-05'), ('BS-4P', 'DE', 'SUP-03'), ('BS-4P', 'DE', 'SUP-04'),
        ('BS-4P', 'UK', 'SUP-05'), ('BS-4P', 'UK', 'SUP-03'),
    ]
    r5b_start = sw5.r + 1
    for sku, dest, sup in contested:
        rr_b = sw5.row([sku, dest, sup] + [None] * (len(SCENARIOS) + 1))
        for c_i in range(4, 13):
            ws5.cell(row=rr_b, column=c_i).number_format = '0.00'
    r5b_end = sw5.r

    # 5C: 二维交叉敏感性矩阵
    sw5.blank()
    sw5.subtitle('表5C：双维交叉敏感性矩阵（左：USD/CNY×运价方案C总支出；右：EUR/CNY×运价下BB-1000 DE胜出与单位TCO）')
    r5c_hdr = sw5.header(['USD/CNY \\ 海运倍率', 0.85, 1.00, 1.25, 1.50, '', 'EUR/CNY \\ 海运倍率(DE)', 0.85, 1.00, 1.25, 1.50, '说明'])
    for col_m in (2, 3, 4, 5, 8, 9, 10, 11):
        ws5.cell(row=r5c_hdr, column=col_m).number_format = '0%'
    fx_u_list = [6.80, 7.10, 7.40]
    fx_e_list = [7.50, 7.80, 8.10]
    r5c_rows = []
    for i in range(3):
        rr_c = sw5.row([fx_u_list[i], None, None, None, None, '', fx_e_list[i], None, None, None, None, 'DE海运+25%或EUR≤7.57即反转为SUP-03'])
        r5c_rows.append(rr_c)

    # 5D: 临界反转点与动态切换测算
    sw5.blank()
    r5d_hdr = sw5.header(['反转/临界维度', '涉及市场与品类', '临界阈值', '动态切换方案(已签约双源调配)收益与结论', '', '', '', '', '', '', '', ''])
    ws5.merge_cells(start_row=r5d_hdr, start_column=4, end_row=r5d_hdr, end_column=12)
    for txt in [
        ['运价临界反转(DE)', 'BB-1000 德国DE', '+25% (海运$135/CBM)', '海运涨+25%时SUP-03($108.32)反超SUP-02($108.36)；+50%时将DE+UK配比由70/30反转为SUP-03 70%可再省$3,430.40(零新增开模费)'],
        ['运价临界反转(UK)', 'BB-1000 英国UK', '+42% (海运$163.3/CBM)', '海运涨+42%时波兰SUP-03($112.33)反超东莞SUP-02($112.42)'],
        ['汇率临界反转(EUR)', 'BB-1000 DE / UK', 'EUR/CNY=7.57(DE) / 7.45(UK)', '基准运价下若EUR/CNY跌破7.57，波兰SUP-03在德国反转胜出；跌破7.45英国同步反转'],
        ['关税屏蔽稳健性', 'FM-02 / BS-4P US', '301附加关税25%', '即使USD/CNY贬值至7.40，越南SUP-04在US依然稳居第1(BS-4P $16.53 vs $17.33；FM-02 $29.69 vs $32.71)'],
    ]:
        rr_d = sw5.row(txt + [''] * 8)
        ws5.merge_cells(start_row=rr_d, start_column=4, end_row=rr_d, end_column=12)

    # 5E: 垂直标准化敏感性测算底稿（情景参数组 × 关键组合 = 分步短公式）
    sw5.blank()
    sw5.subtitle('表5E：敏感性全分量分步测算底稿（各情景与2D网格点逐项短公式，供表5A/5B/5C汇总引用）')
    h5e = ['情景键', 'SKU', '目的国', '供应商ID', '方案C分配量', 'USD/CNY', 'EUR/CNY', '海运倍率',
           'C1采购价', 'C2头程物流', '完税价格', 'C3关税合规', '可抵扣VAT', 'C4质检不良', 'C5账期资金',
           'C6认证模具', '单位可变TCO', '单位基准TCO', '组合变动支出USD']
    sw5.header(h5e)

    # 构造不重复的情景参数键集合
    scen_keys = []
    seen_params = set()
    for code, _, fx_u, fx_e, fm in SCENARIOS:
        k = (round(fx_u, 2), round(fx_e, 2), round(fm, 2))
        scen_keys.append((code, fx_u, fx_e, fm))
        seen_params.add(k)
    for fx_u in fx_u_list:
        for fm in (0.85, 1.00, 1.25, 1.50):
            k = (round(fx_u, 2), round(FX_EUR_CNY, 2), round(fm, 2))
            if k not in seen_params:
                scen_keys.append((f'U{fx_u:.2f}_F{int(fm*100)}', fx_u, FX_EUR_CNY, fm))
                seen_params.add(k)
    for fx_e in fx_e_list:
        for fm in (0.85, 1.00, 1.25, 1.50):
            k = (round(FX_USD_CNY, 2), round(fx_e, 2), round(fm, 2))
            if k not in seen_params:
                scen_keys.append((f'E{fx_e:.2f}_F{int(fm*100)}', FX_USD_CNY, fx_e, fm))
                seen_params.add(k)

    # 映射任何(fx_u, fx_e, fm) -> scen_key字符串
    param_to_key = {(round(fx_u, 2), round(fx_e, 2), round(fm, 2)): sk for sk, fx_u, fx_e, fm in scen_keys}

    # 需要测算的(SKU, dest, sup)列表：合并contested(18个)与方案C全18个槽位角色(去重共20个组合)
    eval_items = []
    seen_items = set()
    for s in SLOTS_C:
        for sup_id, qty_v in [(s['s1'], s['q1']), (s['s2'], s['q2'])]:
            eval_items.append((s['sku'], s['dest'], sup_id, qty_v))
            seen_items.add((s['sku'], s['dest'], sup_id))
    for sku, dest, sup_id in contested:
        if (sku, dest, sup_id) not in seen_items:
            eval_items.append((sku, dest, sup_id, 0))
            seen_items.add((sku, dest, sup_id))

    r5e_start = sw5.r + 1
    for sk, fx_u, fx_e, fm in scen_keys:
        for sku, dest, sup_id, qty_v in eval_items:
            r2 = row_lookup_s2[(sku, sup_id, dest)]
            rr = sw5.r + 1
            q_orig = f'{S2}!{COL["原币单价"]}{r2}'
            curr = f'{S2}!{COL["报价币种"]}{r2}'
            inco = f'{S2}!{COL["贸易术语"]}{r2}'
            oadd = f'{S2}!{COL["离岸补齐USD"]}{r2}'
            wt = f'{S2}!{COL["实重kg"]}{r2}'
            cbm = f'{S2}!{COL["体积CBM"]}{r2}'
            batch = f'{S2}!{COL["批次件数"]}{r2}'
            scrap = f'{S2}!{COL["报废率"]}{r2}'
            rework = f'{S2}!{COL["返工费USD"]}{r2}'
            lead = f'{S2}!{COL["生产交期天"]}{r2}'
            otd = f'{S2}!{COL["OTD准交率"]}{r2}'
            p1 = f'{S2}!{COL["预付比"]}{r2}'
            p2 = f'{S2}!{COL["发货款比"]}{r2}'
            p3 = f'{S2}!{COL["尾款比"]}{r2}'
            cred = f'{S2}!{COL["账期天"]}{r2}'
            defr = f'{S2}!{COL["实测不良率"]}{r2}'
            sear = f'{S2}!{COL["干线运价/CBM"]}{r2}'
            airr = f'{S2}!{COL["空运单价/kg"]}{r2}'
            trd = f'{S2}!{COL["加权在途天"]}{r2}'
            pcbm = f'{S2}!{COL["目的港方费"]}{r2}'
            pu = f'{S2}!{COL["目的港件费"]}{r2}'
            duty_r = f'{S2}!{COL["综合关税率"]}{r2}'
            epr = f'{S2}!{COL["EPR费USD"]}{r2}'
            vat_r = f'{S2}!{COL["VAT税率"]}{r2}'
            vat_d = f'{S2}!{COL["VAT回笼天"]}{r2}'
            c6_ref = f'{S2}!{COL["C6认证模具"]}{r2}'

            f_c1 = f'=ROUND(IF({curr}="USD",{q_orig},IF({curr}="CNY",{q_orig}/F{rr},{q_orig}*G{rr}/F{rr})),2)+{oadd}'
            f_c2 = (
                f'=ROUND(IF({inco}="CIF",ROUND(IF({otd}>=0.96,0,IF({otd}>=0.92,0.05,0.12))*MAX(0,ROUND(MAX({wt},ROUND({cbm}*{C_VOLF},2))*{airr},2)-ROUND({cbm}*{sear},2)),2),'
                f'ROUND((1-IF({otd}>=0.96,0,IF({otd}>=0.92,0.05,0.12)))*ROUND({cbm}*{sear}*H{rr},2)+IF({otd}>=0.96,0,IF({otd}>=0.92,0.05,0.12))*ROUND(MAX({wt},ROUND({cbm}*{C_VOLF},2))*{airr},2),2))'
                f'+ROUND({cbm}*{pcbm}+{pu},2),2)'
            )
            f_cv = f'=ROUND(IF(C{rr}="US",IF({inco}="CIF",I{rr}-ROUND({cbm}*{sear},2),I{rr}),IF({inco}="CIF",I{rr},I{rr}+ROUND({cbm}*{sear}*H{rr},2))),2)'
            f_c3 = f'=ROUND(ROUND(K{rr}*{duty_r},2)+{epr},2)'
            f_vat = f'=IF(C{rr}="US",0,ROUND((K{rr}+ROUND(K{rr}*{duty_r},2))*{vat_r},2))'
            f_c4 = f'=ROUND(ROUND(IF({defr}>={C_ENHT},{C_IENH},{C_ISTD})/{batch},2)+ROUND({defr}*((I{rr}+J{rr}+L{rr})*{scrap}+{rework}),2),2)'
            f_c5 = f'=ROUND(I{rr}*(({p1}*({lead}+{trd})+{p2}*{trd}-{p3}*{cred})/{C_DAYS})*{C_WACC}+M{rr}*({vat_d}/{C_DAYS})*{C_WACC},2)'
            f_c6 = f'={c6_ref}'
            f_var = f'=ROUND(I{rr}+J{rr}+L{rr}+N{rr}+O{rr},2)'
            f_tco = f'=ROUND(Q{rr}+P{rr},2)'
            f_amt = f'=ROUND(E{rr}*Q{rr},2)'
            sw5.row([sk, sku, dest, sup_id, qty_v, fx_u, fx_e, fm, f_c1, f_c2, f_cv, f_c3, f_vat, f_c4, f_c5, f_c6, f_var, f_tco, f_amt])
    r5e_end = sw5.r

    # 回填表5A公式（SUMIFS引用表5E，公式极短！）
    for idx_sc in range(len(SCENARIOS)):
        rr_a = r5a_start + idx_sc
        ws5.cell(row=rr_a, column=5).number_format = '0%'
        ws5.cell(row=rr_a, column=6, value=f'=ROUND(SUMIFS($S${r5e_start}:$S${r5e_end},$A${r5e_start}:$A${r5e_end},A{rr_a}),2)').number_format = '#,##0.00'
        ws5.cell(row=rr_a, column=7, value=f'={S3}!P{r_fix_tot}').number_format = '#,##0.00'
        ws5.cell(row=rr_a, column=8, value=f'=F{rr_a}+G{rr_a}').number_format = '#,##0.00'
        ws5.cell(row=rr_a, column=9, value=f'=H{rr_a}-$H${r5a_start}').number_format = '#,##0.00'
        ws5.cell(row=rr_a, column=10, value=f'=I{rr_a}/$H${r5a_start}').number_format = '+0.00%;-0.00%;0.00%'
        r_de_s02, r_de_s03 = r5b_start + 3, r5b_start + 4
        r_uk_s02, r_uk_s03 = r5b_start + 5, r5b_start + 6
        col_b_sc = get_column_letter(4 + idx_sc)
        ws5.cell(row=rr_a, column=11, value=f'=IF({col_b_sc}{r_de_s03}<{col_b_sc}{r_de_s02},"SUP-03(反转)","SUP-02")')
        ws5.cell(row=rr_a, column=12, value=f'=IF({col_b_sc}{r_uk_s03}<{col_b_sc}{r_uk_s02},"SUP-03(反转)","SUP-02")')

    # 回填表5B公式（SUMIFS引用表5E单位基准TCO R列）
    for idx_b, (sku, dest, sup) in enumerate(contested):
        rr_b = r5b_start + idx_b
        for idx_sc in range(len(SCENARIOS)):
            r_sc = r5a_start + idx_sc
            ws5.cell(
                row=rr_b, column=4 + idx_sc,
                value=f'=SUMIFS($R${r5e_start}:$R${r5e_end},$A${r5e_start}:$A${r5e_end},$A${r_sc},$B${r5e_start}:$B${r5e_end},$A{rr_b},$C${r5e_start}:$C${r5e_end},$B{rr_b},$D${r5e_start}:$D${r5e_end},$C{rr_b})',
            ).number_format = '0.00'
        ws5.cell(row=rr_b, column=4 + len(SCENARIOS), value=f'=ROUND(MAX(D{rr_b}:K{rr_b})-MIN(D{rr_b}:K{rr_b}),2)').number_format = '0.00'

    # 回填表5C二维矩阵公式
    for i_u in range(3):
        rr_c = r5c_rows[i_u]
        fx_u_v = fx_u_list[i_u]
        fx_e_v = fx_e_list[i_u]
        for j_f, fm in enumerate((0.85, 1.00, 1.25, 1.50)):
            sk_u = param_to_key[(round(fx_u_v, 2), round(FX_EUR_CNY, 2), round(fm, 2))]
            c_cell = ws5.cell(
                row=rr_c, column=2 + j_f,
                value=f'=ROUND(SUMIFS($S${r5e_start}:$S${r5e_end},$A${r5e_start}:$A${r5e_end},"{sk_u}")+{S3}!$P${r_fix_tot},2)',
            )
            c_cell.number_format = '#,##0.00'
            sk_e = param_to_key[(round(FX_USD_CNY, 2), round(fx_e_v, 2), round(fm, 2))]
            q_s3 = f'SUMIFS($R${r5e_start}:$R${r5e_end},$A${r5e_start}:$A${r5e_end},"{sk_e}",$B${r5e_start}:$B${r5e_end},"BB-1000",$C${r5e_start}:$C${r5e_end},"DE",$D${r5e_start}:$D${r5e_end},"SUP-03")'
            q_s2 = f'SUMIFS($R${r5e_start}:$R${r5e_end},$A${r5e_start}:$A${r5e_end},"{sk_e}",$B${r5e_start}:$B${r5e_end},"BB-1000",$C${r5e_start}:$C${r5e_end},"DE",$D${r5e_start}:$D${r5e_end},"SUP-02")'
            ws5.cell(row=rr_c, column=8 + j_f, value=f'=IF({q_s3}<{q_s2},"SUP-03($"&TEXT({q_s3},"0.00")&")","SUP-02($"&TEXT({q_s2},"0.00")&")")')

    autowidth(ws5, [18, 24, 12, 12, 12, 18, 18, 18, 16, 14, 16, 26] + [13] * (len(h5e) - 12))
    ws5.freeze_panes = 'C3'

    # --------------------------------------------------------
    # Sheet 1: 决策总览与方案对比（置于首位，所有引用100%对齐真实行号）
    # --------------------------------------------------------
    sw1 = SheetWriter(ws1)
    sw1.title('棉朵BloomBaby 2026跨境采购全链路TCO测算与寻源决策总览', 9)
    sw1.header(['核心决策KPI', '测算结果', '口径/对比基准与说明', '', '三大采购方案对比', '年度总支出USD', '较方案A节省USD', '降本比例', '合规状态'])

    kpi_rows = [
        ['2026全球采购总需求', f'={S3}!C{r_slot_tot}', '3品类×7大终端渠道(北美52,000+欧洲30,000)', '', '方案A：名义最低单价直采', f'={S3}!D{r_3c_a}', 0, 0, '单源断供与高TCO陷阱'],
        ['方案C推荐年度总支出(USD)', f'={S3}!D{r_3c_c}', '变动TCO + 双源获授标供应商100%固定认证模具实付', '', '方案B：纯TCO最优无约束单源', f'={S3}!D{r_3c_b}', f'={S3}!F{r_3c_b}', f'={S3}!G{r_3c_b}', '违背70%单源上限红线'],
        ['方案C折合人民币(CNY万元)', f'={S3}!E{r_3c_c}', f'按USD/CNY={FX_USD_CNY:.2f}折算', '', '方案C：推荐70/30合规双源组合', f'={S3}!D{r_3c_c}', f'={S3}!F{r_3c_c}', f'={S3}!G{r_3c_c}', '全部满足MOQ与产能上限'],
        ['较名义最低直采净降本(USD)', f'={S3}!F{r_3c_c}', '方案A - 方案C（剔除EXW/关税/空运/不良隐性陷阱）', '', '双源韧性溢价(方案C - 方案B)', '=F5-F4', '-', '=F6/F4', '换取双源保供与产能安全'],
        ['全渠道含尾程落地总额(USD)', f'={S4}!B{r4_rec_5}', '方案C采购总支出 + 7大渠道境内尾程分拨费', '', '其中：变动成本溢价', f'={S3}!B{r_3c_c}-{S3}!B{r_3c_b}', '-', '-', '30%副供单位价差'],
        ['全渠道毛利率达标情况', f'={S4}!O{r4_tot}', 'FM-02(7/7)与BS-4P(7/7)全达标；BB-1000(0/7)待降本', '', '其中：固定开模认证复投', f'={S3}!C{r_3c_c}-{S3}!C{r_3c_b}', '-', '-', '双源独立开模/认证'],
    ]
    for idx_k, kr in enumerate(kpi_rows):
        rr = sw1.row(kr)
        if idx_k == 0:
            ws1.cell(row=rr, column=2).number_format = '#,##0'
        elif idx_k < 5:
            ws1.cell(row=rr, column=2).number_format = '#,##0.00'
        ws1.cell(row=rr, column=6).number_format = '#,##0.00'
        if idx_k in (0, 1, 2):
            ws1.cell(row=rr, column=7).number_format = '#,##0.00'
            ws1.cell(row=rr, column=8).number_format = '0.00%'
        elif idx_k == 3:
            ws1.cell(row=rr, column=8).number_format = '0.00%'

    sw1.blank()
    sw1.subtitle('表1B：3品类×3目的国(9槽位)合规双源70%/30%授标清单与降本贡献')
    sw1.header(['SKU编码', '目的国', '需求量', '主供(70%)', '主供单位TCO', '副供(30%)', '副供单位TCO', '加权基准TCO', '较方案A变动节省USD'])
    for s in SLOTS_C:
        s3_r = s3_slot_rows[(s['sku'], s['dest'])]
        rr = sw1.row([
            s['sku'], s['dest'], f'={S3}!C{s3_r}',
            f'={S3}!J{s3_r}', f'={S3}!M{s3_r}',
            f'={S3}!N{s3_r}', f'={S3}!Q{s3_r}',
            f'={S3}!R{s3_r}', f'={S3}!F{s3_r}-{S3}!S{s3_r}',
        ])
        for c_i in (5, 7, 8, 9):
            ws1.cell(row=rr, column=c_i).number_format = '#,##0.00'

    sw1.blank()
    sw1.subtitle('表1C：5家备选供应商综合评价、授标总量与角色定位')
    sw1.header(['供应商ID', '供应商名称', '起运地', '报价品类数', '方案C总授标量(件)', '方案C变动TCO总额USD', '实付固定认证模具USD', '综合角色与谈判要点', '合作状态'])
    for s in SUPPLIERS:
        sid = s['sup']
        n_q = sum(1 for p in PROPOSALS if p['sup'] == sid)
        rr = sw1.r + 1
        f_qty = f'=SUMIFS({S3}!$M${r3b_start}:$M${r3b_end},{S3}!$C${r3b_start}:$C${r3b_end},A{rr})'
        f_var = (
            f'=ROUND(SUMPRODUCT(({S3}!$J$3:$J$11=A{rr})*{S3}!$K$3:$K$11,{S3}!$L$3:$L$11)'
            f'+SUMPRODUCT(({S3}!$N$3:$N$11=A{rr})*{S3}!$O$3:$O$11,{S3}!$P$3:$P$11),2)'
        )
        f_fix = f'=SUMIFS({S3}!$P${r3b_start}:$P${r3b_end},{S3}!$C${r3b_start}:$C${r3b_end},A{rr})'
        sw1.row([sid, s['name'], s['origin'], n_q, f_qty, f_var, f_fix, s['note'], s['status']])
        ws1.cell(row=rr, column=5).number_format = '#,##0'
        ws1.cell(row=rr, column=6).number_format = '#,##0.00'
        ws1.cell(row=rr, column=7).number_format = '#,##0.00'
    autowidth(ws1, [24, 24, 34, 6, 26, 20, 18, 38, 22])
    ws1.freeze_panes = 'A3'

    out_path = os.path.join(DEL, '2026跨境采购全链路TCO测算与寻源决策台账.xlsx')
    wb.save(out_path)

    # 校验全部公式长度均远小于Excel 8192字符上限
    max_len = 0
    for name in wb.sheetnames:
        ws = wb[name]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    max_len = max(max_len, len(cell.value))
                    assert cell.value.count('(') == cell.value.count(')'), f'Unbalanced parens in {name}!{cell.coordinate}'
    assert max_len < 3000, f'Formula too long: {max_len}'
    return out_path, max_len


# ============================================================
# 9. 生成stats.json
# ============================================================
def build_stats():
    scen_stats = {}
    for code, desc, fx_u, fx_e, fm in SCENARIOS:
        rmap = {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(fx_u=fx_u, fx_e=fx_e, f_mult=fm)}
        sp_c = spend_of(ALLOC_C, rmap)
        bb_de_s02 = rmap[('BB-1000', 'SUP-02', 'DE')]['tco']
        bb_de_s03 = rmap[('BB-1000', 'SUP-03', 'DE')]['tco']
        bb_uk_s02 = rmap[('BB-1000', 'SUP-02', 'UK')]['tco']
        bb_uk_s03 = rmap[('BB-1000', 'SUP-03', 'UK')]['tco']
        bs_us_s04 = rmap[('BS-4P', 'SUP-04', 'US')]['tco']
        bs_us_s05 = rmap[('BS-4P', 'SUP-05', 'US')]['tco']
        scen_stats[code] = dict(
            desc=desc, fx_usd_cny=fx_u, fx_eur_cny=fx_e, freight_mult=fm,
            scheme_c_var=sp_c[0], scheme_c_fixed=sp_c[1], scheme_c_total=sp_c[2],
            diff_vs_e0=xround(sp_c[2] - SPEND_C[2], 2),
            bb_de_sup02=bb_de_s02, bb_de_sup03=bb_de_s03,
            bb_de_winner='SUP-03' if bb_de_s03 < bb_de_s02 else 'SUP-02',
            bb_uk_sup02=bb_uk_s02, bb_uk_sup03=bb_uk_s03,
            bb_uk_winner='SUP-03' if bb_uk_s03 < bb_uk_s02 else 'SUP-02',
            bs_us_sup04=bs_us_s04, bs_us_sup05=bs_us_s05,
        )

    r50 = {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(f_mult=1.50)}
    _, _, _, slots_50 = build_allocations(r50)
    alloc_50_dyn = {}
    for s in slots_50:
        alloc_50_dyn[(s['sku'], s['s1'], s['dest'])] = s['q1']
        alloc_50_dyn[(s['sku'], s['s2'], s['dest'])] = s['q2']
    sp_50_dyn = spend_of(alloc_50_dyn, r50)

    de_fr_cross = next(m - 100 for m in range(100, 200) if
                       {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(f_mult=m / 100.0)}[('BB-1000', 'SUP-03', 'DE')]['tco']
                       < {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(f_mult=m / 100.0)}[('BB-1000', 'SUP-02', 'DE')]['tco'])
    uk_fr_cross = next(m - 100 for m in range(100, 200) if
                       {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(f_mult=m / 100.0)}[('BB-1000', 'SUP-03', 'UK')]['tco']
                       < {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(f_mult=m / 100.0)}[('BB-1000', 'SUP-02', 'UK')]['tco'])
    de_eur_cross = next(round(e / 100.0, 2) for e in range(780, 700, -1) if
                        {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(fx_e=e / 100.0)}[('BB-1000', 'SUP-03', 'DE')]['tco']
                        < {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(fx_e=e / 100.0)}[('BB-1000', 'SUP-02', 'DE')]['tco'])
    uk_eur_cross = next(round(e / 100.0, 2) for e in range(780, 700, -1) if
                        {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(fx_e=e / 100.0)}[('BB-1000', 'SUP-03', 'UK')]['tco']
                        < {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(fx_e=e / 100.0)}[('BB-1000', 'SUP-02', 'UK')]['tco'])

    mat_2d = {}
    for fx_u in (6.80, 7.10, 7.40):
        mat_2d[f'{fx_u:.2f}'] = {}
        for fm in (0.85, 1.00, 1.25, 1.50):
            rm = {(r['sku'], r['sup'], r['dest']): r for r in compute_all_rows(fx_u=fx_u, f_mult=fm)}
            mat_2d[f'{fx_u:.2f}'][f'{int(fm*100)}%'] = spend_of(ALLOC_C, rm)[2]

    sup_summary = {}
    for s in SUPPLIERS:
        sid = s['sup']
        qty_c = sum(q for (sk, sp, ds), q in ALLOC_C.items() if sp == sid)
        var_c = xround(sum(q * BASE_MAP[(sk, sp, ds)]['var_tco'] for (sk, sp, ds), q in ALLOC_C.items() if sp == sid), 2)
        fix_c = 0.0
        for p in PROPOSALS:
            if p['sup'] != sid:
                continue
            sk = p['sku']
            q_sk = sum(ALLOC_C.get((sk, sid, d), 0) for d in DEST_ORDER)
            if q_sk > 0:
                fix_c += p['mold']
                if ALLOC_C.get((sk, sid, 'US'), 0) > 0:
                    fix_c += p['cert_us']
                if ALLOC_C.get((sk, sid, 'DE'), 0) + ALLOC_C.get((sk, sid, 'UK'), 0) > 0:
                    fix_c += p['cert_eu']
        sup_summary[sid] = dict(name=s['name'], origin=s['origin'], qty_c=qty_c, var_c=xround(var_c, 2), fixed_c=xround(fix_c, 2), tot_c=xround(var_c + fix_c, 2))

    base_weighted_tot = xround(sum(r['qty'] * r['w_tco'] for r in CHANNEL_RESULTS), 2)
    last_mile_tot = xround(sum(r['qty'] * r['last_mile'] for r in CHANNEL_RESULTS), 2)
    ch_passed = sum(1 for r in CHANNEL_RESULTS if r['passed'])
    ch_total = len(CHANNEL_RESULTS)

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026跨境北美与欧洲3大品类5家备选供应商全链路采购TCO测算',
        fx_base=dict(usd_cny=FX_USD_CNY, eur_cny=FX_EUR_CNY, eur_usd=xround(FX_EUR_CNY / FX_USD_CNY, 4)),
        wacc=WACC,
        demand=dict(
            global_total=sum(DEMAND_GLOBAL.values()),
            us_total=sum(DEMAND_BY_SKU_DEST[(s, 'US')] for s in CAT_ORDER),
            eu_total=sum(DEMAND_EU.values()),
            by_sku=DEMAND_GLOBAL,
            by_sku_dest={f'{k[0]}_{k[1]}': v for k, v in DEMAND_BY_SKU_DEST.items()},
        ),
        disqualified=[f"{r['sku']}_{r['sup']}" for r in BASE_ROWS if not r['elig'] and r['dest'] == 'US'],
        unit_tco={f"{r['sku']}_{r['sup']}_{r['dest']}": dict(
            c1=r['c1'], c2=r['c2'], c3=r['c3'], c4=r['c4'], c5=r['c5'], c6=r['c6'],
            var_tco=r['var_tco'], tco=r['tco'], tco_cny=r['tco_cny'], rank=r['rank'], status=r['status'],
        ) for r in BASE_ROWS},
        schemes=dict(
            A_naive_lowest=dict(var=SPEND_A[0], fixed=SPEND_A[1], total=SPEND_A[2], cny_wan=xround(SPEND_A[2] * FX_USD_CNY / 10000, 2)),
            B_single_best=dict(var=SPEND_B[0], fixed=SPEND_B[1], total=SPEND_B[2], cny_wan=xround(SPEND_B[2] * FX_USD_CNY / 10000, 2),
                               save_vs_a=xround(SPEND_A[2] - SPEND_B[2], 2)),
            C_dual_70_30=dict(var=SPEND_C[0], fixed=SPEND_C[1], total=SPEND_C[2], cny_wan=xround(SPEND_C[2] * FX_USD_CNY / 10000, 2),
                              save_vs_a=xround(SPEND_A[2] - SPEND_C[2], 2),
                              save_pct_vs_a=xround((SPEND_A[2] - SPEND_C[2]) / SPEND_A[2] * 100, 2),
                              dual_premium_vs_b=xround(SPEND_C[2] - SPEND_B[2], 2),
                              dual_var_premium=xround(SPEND_C[0] - SPEND_B[0], 2),
                              dual_fixed_premium=xround(SPEND_C[1] - SPEND_B[1], 2)),
        ),
        slots_c={f"{s['sku']}_{s['dest']}": s for s in SLOTS_C},
        suppliers=sup_summary,
        channels=dict(
            passed_count=ch_passed, total_count=ch_total,
            base_weighted_tot=base_weighted_tot,
            fixed_dilution_adj=xround(SPEND_C[2] - base_weighted_tot, 2),
            last_mile_tot=last_mile_tot,
            grand_cash_total=xround(SPEND_C[2] + last_mile_tot, 2),
            items=CHANNEL_RESULTS,
        ),
        sensitivity=dict(
            scenarios=scen_stats,
            freight_50_dynamic_total=sp_50_dyn[2],
            freight_50_switch_saving=xround(scen_stats['F+50']['scheme_c_total'] - sp_50_dyn[2], 2),
            crossovers=dict(
                bb_de_freight_pct=f'+{de_fr_cross}%',
                bb_uk_freight_pct=f'+{uk_fr_cross}%',
                bb_de_eur_cny=de_eur_cross,
                bb_uk_eur_cny=uk_eur_cross,
            ),
            matrix_2d_usd_freight=mat_2d,
        ),
    )
    return stats


def main():
    generate_attachments()
    dlv_path, max_len = generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print(f'Generated 5 attachments, 1 deliverable ({os.path.basename(dlv_path)}, max_formula_len={max_len}), stats.json')


if __name__ == '__main__':
    main()
