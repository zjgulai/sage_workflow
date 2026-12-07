#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037494033764132 归集可变经营成本（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2025-12-02 跨境五站点（Amazon US / Amazon DE / Amazon UK /
# TikTok Shop US / Mercado Libre MX）多币种（USD/EUR/GBP/MXN→CNY）20个站点×SKU单元
# 2025-11黑五周期 8类常规可变经营成本归集、海外固定期间费用严格剔除、
# 与三大偶发非经常性异常成本（FBA 365天+超龄仓储附加费/不可售集中弃置销毁费/断货应急空派溢价）双口径隔离。
# 与同s3姊妹题T5（7709037446130323241）强制差异化：T5聚焦国内五渠道纯CNY大促固变拆分，
# 本题聚焦跨境五站点多币种折算、代扣VAT/IVA剔除与退税净COGS、三类偶发异常成本双口径隔离与UE畸变分析。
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

TID = '7709037494033764132'
ANCHOR_DATE = '2025-12-02'
PERIOD = '2025-11-01~2025-11-30'

FX_RATES = {
    'USD': 7.10,
    'EUR': 7.80,
    'GBP': 9.15,
    'MXN': 0.41,
    'CNY': 1.00,
}

SITE_META = {
    'Amazon US': dict(
        region='北美', cur='USD', vat_rate=0.00, import_vat_rate=0.00,
        comm_rate=0.15, fx_fee_rate=0.0045, plat_deduct=True,
        fulfill_mode='FBA（平台仓）',
        tax_note='美国站挂牌价为不含消费税净价，平台在买家结账时价外代收代缴州消费税（不计入商家营收或成本）',
    ),
    'Amazon DE': dict(
        region='欧洲', cur='EUR', vat_rate=0.19, import_vat_rate=0.19,
        comm_rate=0.15, fx_fee_rate=0.0045, plat_deduct=True,
        fulfill_mode='FBA（德国泛欧仓）',
        tax_note='德国站消费者含税价内含19%标准VAT，由平台代扣代缴；净营收=含税成交/(1+19%)，进口可抵扣VAT单独列示不入成本',
    ),
    'Amazon UK': dict(
        region='欧洲', cur='GBP', vat_rate=0.20, import_vat_rate=0.20,
        comm_rate=0.15, fx_fee_rate=0.0045, plat_deduct=True,
        fulfill_mode='FBA（英国本地仓）',
        tax_note='英国站消费者含税价内含20%标准VAT，由平台代扣代缴；净营收=含税成交/(1+20%)，进口可抵扣VAT单独列示不入成本',
    ),
    'TikTok Shop US': dict(
        region='北美', cur='USD', vat_rate=0.00, import_vat_rate=0.00,
        comm_rate=0.06, fx_fee_rate=0.0045, plat_deduct=False,
        fulfill_mode='US 3PL 第三方海外仓',
        tax_note='TikTok美区挂牌价不含州消费税（平台价外代扣）；尾程与仓储由3PL海外仓直付，不在TikTok平台回款内扣减',
    ),
    'Mercado Libre MX': dict(
        region='拉美', cur='MXN', vat_rate=0.16, import_vat_rate=0.16,
        comm_rate=0.175, fx_fee_rate=0.0060, plat_deduct=True,
        fulfill_mode='Mercado Envíos Full（官方仓）',
        tax_note='墨西哥站消费者含税价内含16% IVA，由平台代扣代缴；净营收=含税成交/(1+16%)，进口可抵扣IVA单独列示不入成本',
    ),
}

SITE_ORDER = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'Mercado Libre MX']

# 20 个站点×SKU 单元原始输入明细：
# 字段：uid, site, sku, name, cat, gross_price_local, gross_units, return_units, restock_rate,
#       pur_tax_incl_cny, export_rebate_rate, ocean_units, air_units, ocean_usd, air_usd,
#       duty_unit_local, clear_unit_local, cif_declare_unit_local, lastmile_unit_local,
#       avg_inv_units, unit_vol_m3, storage_rate_m3_local, ads_onsite_local, ads_offsite_local,
#       reverse_unit_local, ab_aged_local, ab_disposal_local, ab_note
RAW_UNITS = [
    dict(uid='U01', site='Amazon US', sku='BB-1000', name='轻便婴儿车', cat='出行',
         gross_price=199.00, gross_units=950, return_units=50, restock_rate=0.50,
         pur_cny=610.20, rebate_rate=0.13, ocean_units=770, air_units=180, ocean_usd=14.00, air_usd=38.00,
         duty_unit=11.00, clear_unit=1.80, cif_unit=86.00, lastmile_unit=22.50,
         avg_inv=180, vol_m3=0.42, storage_rate=55.0, ads_on=12500.00, ads_off=2500.00,
         reverse_unit=18.00, ab_aged=0.00, ab_disp=0.00,
         ab_note='黑五断货应急空派180台（实付$38.00/台 vs 标准海运$14.00/台，溢价$24.00/台）'),
    dict(uid='U02', site='Amazon US', sku='FM-02', name='辅食料理机', cat='喂养',
         gross_price=69.00, gross_units=1680, return_units=80, restock_rate=0.45,
         pur_cny=169.50, rebate_rate=0.13, ocean_units=1680, air_units=0, ocean_usd=3.50, air_usd=3.50,
         duty_unit=4.20, clear_unit=0.80, cif_unit=24.00, lastmile_unit=8.20,
         avg_inv=900, vol_m3=0.008, storage_rate=55.0, ads_on=12200.00, ads_off=2800.00,
         reverse_unit=7.50, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U03', site='Amazon US', sku='NB-DB01', name='纸尿裤日用NB', cat='消耗品',
         gross_price=11.90, gross_units=6200, return_units=200, restock_rate=0.00,
         pur_cny=22.60, rebate_rate=0.13, ocean_units=6200, air_units=0, ocean_usd=0.65, air_usd=0.65,
         duty_unit=0.40, clear_unit=0.15, cif_unit=3.20, lastmile_unit=3.20,
         avg_inv=3500, vol_m3=0.004, storage_rate=55.0, ads_on=7800.00, ads_off=1600.00,
         reverse_unit=2.50, ab_aged=0.00, ab_disp=1380.00,
         ab_note='集中销毁前期压损外箱的不可售库存1200包（FBA移除销毁费$1,380）'),
    dict(uid='U04', site='Amazon US', sku='SW-01', name='防惊跳睡袋', cat='家居',
         gross_price=29.00, gross_units=310, return_units=30, restock_rate=0.40,
         pur_cny=56.50, rebate_rate=0.09, ocean_units=310, air_units=0, ocean_usd=1.10, air_usd=1.10,
         duty_unit=2.20, clear_unit=0.40, cif_unit=7.80, lastmile_unit=4.30,
         avg_inv=320, vol_m3=0.008, storage_rate=55.0, ads_on=980.00, ads_off=220.00,
         reverse_unit=3.50, ab_aged=1680.00, ab_disp=1180.00,
         ab_note='季节滞销老库存触发FBA 365天+超龄附加费$1,680 + 过季不可售件集中移除销毁$1,180'),
    dict(uid='U05', site='Amazon DE', sku='CS-200', name='提篮式安全座椅', cat='出行',
         gross_price=154.70, gross_units=640, return_units=40, restock_rate=0.50,
         pur_cny=418.10, rebate_rate=0.13, ocean_units=640, air_units=0, ocean_usd=9.50, air_usd=9.50,
         duty_unit=6.50, clear_unit=1.50, cif_unit=56.00, lastmile_unit=13.80,
         avg_inv=320, vol_m3=0.28, storage_rate=48.0, ads_on=7200.00, ads_off=1800.00,
         reverse_unit=11.00, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U06', site='Amazon DE', sku='BS-4P', name='婴儿床品4件套', cat='家居',
         gross_price=47.60, gross_units=1150, return_units=50, restock_rate=0.50,
         pur_cny=79.10, rebate_rate=0.09, ocean_units=1150, air_units=0, ocean_usd=2.20, air_usd=2.20,
         duty_unit=3.20, clear_unit=0.60, cif_unit=11.00, lastmile_unit=4.90,
         avg_inv=650, vol_m3=0.02, storage_rate=48.0, ads_on=5200.00, ads_off=1400.00,
         reverse_unit=4.50, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U07', site='Amazon DE', sku='TK-100', name='早教积木100pcs', cat='玩具',
         gross_price=28.56, gross_units=950, return_units=50, restock_rate=0.60,
         pur_cny=45.20, rebate_rate=0.09, ocean_units=950, air_units=0, ocean_usd=1.20, air_usd=1.20,
         duty_unit=1.10, clear_unit=0.35, cif_unit=6.50, lastmile_unit=3.60,
         avg_inv=850, vol_m3=0.01, storage_rate=48.0, ads_on=2900.00, ads_off=700.00,
         reverse_unit=3.00, ab_aged=1350.00, ab_disp=0.00,
         ab_note='德站早期高备货积压触发FBA 365天+超龄仓储附加费€1,350'),
    dict(uid='U08', site='Amazon DE', sku='BF-250', name='防胀气奶瓶250ml', cat='喂养',
         gross_price=11.90, gross_units=2580, return_units=80, restock_rate=0.00,
         pur_cny=19.21, rebate_rate=0.13, ocean_units=2580, air_units=0, ocean_usd=0.35, air_usd=0.35,
         duty_unit=0.45, clear_unit=0.15, cif_unit=2.80, lastmile_unit=2.45,
         avg_inv=1400, vol_m3=0.001, storage_rate=48.0, ads_on=3100.00, ads_off=650.00,
         reverse_unit=1.80, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U09', site='Amazon UK', sku='MB-300', name='新生儿提篮', cat='出行',
         gross_price=114.00, gross_units=480, return_units=30, restock_rate=0.50,
         pur_cny=316.40, rebate_rate=0.13, ocean_units=320, air_units=160, ocean_usd=7.50, air_usd=23.50,
         duty_unit=4.80, clear_unit=1.20, cif_unit=39.00, lastmile_unit=9.80,
         avg_inv=140, vol_m3=0.22, storage_rate=42.0, ads_on=4200.00, ads_off=1000.00,
         reverse_unit=8.50, ab_aged=0.00, ab_disp=0.00,
         ab_note='海运绕行延误断货应急空派160台（实付$23.50/台 vs 标准海运$7.50/台，溢价$16.00/台）'),
    dict(uid='U10', site='Amazon UK', sku='CM-90', name='护脊婴儿床垫90×190', cat='家居',
         gross_price=108.00, gross_units=520, return_units=20, restock_rate=0.40,
         pur_cny=271.20, rebate_rate=0.09, ocean_units=520, air_units=0, ocean_usd=8.20, air_usd=8.20,
         duty_unit=4.20, clear_unit=1.10, cif_unit=34.00, lastmile_unit=11.50,
         avg_inv=240, vol_m3=0.25, storage_rate=42.0, ads_on=4300.00, ads_off=1000.00,
         reverse_unit=10.00, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U11', site='Amazon UK', sku='PT-03', name='恒温水壶1.5L', cat='喂养',
         gross_price=36.00, gross_units=840, return_units=40, restock_rate=0.40,
         pur_cny=62.15, rebate_rate=0.13, ocean_units=840, air_units=0, ocean_usd=1.40, air_usd=1.40,
         duty_unit=1.30, clear_unit=0.40, cif_unit=8.40, lastmile_unit=3.80,
         avg_inv=500, vol_m3=0.01, storage_rate=42.0, ads_on=3100.00, ads_off=800.00,
         reverse_unit=3.20, ab_aged=0.00, ab_disp=960.00,
         ab_note='旧版英规插头不可售退货积压批次集中移除销毁£960'),
    dict(uid='U12', site='Amazon UK', sku='BS-300', name='二类婴儿洗发沐浴', cat='洗护',
         gross_price=10.80, gross_units=1960, return_units=60, restock_rate=0.00,
         pur_cny=15.82, rebate_rate=0.13, ocean_units=1960, air_units=0, ocean_usd=0.40, air_usd=0.40,
         duty_unit=0.38, clear_unit=0.12, cif_unit=2.20, lastmile_unit=2.20,
         avg_inv=1100, vol_m3=0.002, storage_rate=42.0, ads_on=2300.00, ads_off=550.00,
         reverse_unit=1.60, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U13', site='TikTok Shop US', sku='SC-250', name='吸管杯250ml', cat='喂养',
         gross_price=14.90, gross_units=3650, return_units=150, restock_rate=0.00,
         pur_cny=21.47, rebate_rate=0.13, ocean_units=3650, air_units=0, ocean_usd=0.45, air_usd=0.45,
         duty_unit=0.75, clear_unit=0.15, cif_unit=3.20, lastmile_unit=3.50,
         avg_inv=2000, vol_m3=0.002, storage_rate=36.0, ads_on=11200.00, ads_off=2800.00,
         reverse_unit=2.60, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U14', site='TikTok Shop US', sku='FW-80', name='婴儿湿巾80抽', cat='消耗品',
         gross_price=5.90, gross_units=4160, return_units=160, restock_rate=0.00,
         pur_cny=9.04, rebate_rate=0.13, ocean_units=4160, air_units=0, ocean_usd=0.30, air_usd=0.30,
         duty_unit=0.28, clear_unit=0.12, cif_unit=1.10, lastmile_unit=3.10,
         avg_inv=2400, vol_m3=0.002, storage_rate=36.0, ads_on=5200.00, ads_off=1200.00,
         reverse_unit=2.00, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常（低客单结构性负贡献对照）'),
    dict(uid='U15', site='TikTok Shop US', sku='TK-Xmas', name='圣诞主题积木', cat='玩具',
         gross_price=34.90, gross_units=1480, return_units=80, restock_rate=0.60,
         pur_cny=67.80, rebate_rate=0.09, ocean_units=80, air_units=1400, ocean_usd=1.40, air_usd=7.80,
         duty_unit=1.60, clear_unit=0.30, cif_unit=8.90, lastmile_unit=4.60,
         avg_inv=220, vol_m3=0.012, storage_rate=36.0, ads_on=10500.00, ads_off=2500.00,
         reverse_unit=3.80, ab_aged=0.00, ab_disp=0.00,
         ab_note='短视频爆单断货应急空派1400盒（实付$7.80/盒 vs 标准海运$1.40/盒，溢价$6.40/盒）'),
    dict(uid='U16', site='TikTok Shop US', sku='CM-50', name='护臀膏50ml', cat='洗护',
         gross_price=9.90, gross_units=2280, return_units=80, restock_rate=0.00,
         pur_cny=11.30, rebate_rate=0.13, ocean_units=2280, air_units=0, ocean_usd=0.30, air_usd=0.30,
         duty_unit=0.40, clear_unit=0.12, cif_unit=1.60, lastmile_unit=2.95,
         avg_inv=1200, vol_m3=0.001, storage_rate=36.0, ads_on=4800.00, ads_off=1100.00,
         reverse_unit=2.10, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U17', site='Mercado Libre MX', sku='NB-Pull', name='拉拉裤NB', cat='消耗品',
         gross_price=290.00, gross_units=3120, return_units=120, restock_rate=0.00,
         pur_cny=28.25, rebate_rate=0.13, ocean_units=3120, air_units=0, ocean_usd=0.70, air_usd=0.70,
         duty_unit=14.00, clear_unit=3.50, cif_unit=80.00, lastmile_unit=54.00,
         avg_inv=1800, vol_m3=0.005, storage_rate=760.0, ads_on=82000.00, ads_off=18000.00,
         reverse_unit=38.00, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U18', site='Mercado Libre MX', sku='SW-60', name='婴儿感统球60cm', cat='玩具',
         gross_price=406.00, gross_units=950, return_units=50, restock_rate=0.50,
         pur_cny=33.90, rebate_rate=0.09, ocean_units=950, air_units=0, ocean_usd=0.90, air_usd=0.90,
         duty_unit=22.00, clear_unit=5.00, cif_unit=96.00, lastmile_unit=65.00,
         avg_inv=700, vol_m3=0.008, storage_rate=760.0, ads_on=38000.00, ads_off=9000.00,
         reverse_unit=45.00, ab_aged=0.00, ab_disp=29000.00,
         ab_note='墨站Full仓积压破损不可售件集中弃置销毁MXN 29,000'),
    dict(uid='U19', site='Mercado Libre MX', sku='HT-01', name='婴儿背带', cat='出行',
         gross_price=754.00, gross_units=740, return_units=40, restock_rate=0.50,
         pur_cny=67.80, rebate_rate=0.09, ocean_units=740, air_units=0, ocean_usd=1.50, air_usd=1.50,
         duty_unit=42.00, clear_unit=8.00, cif_unit=185.00, lastmile_unit=78.00,
         avg_inv=450, vol_m3=0.008, storage_rate=760.0, ads_on=56000.00, ads_off=14000.00,
         reverse_unit=55.00, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
    dict(uid='U20', site='Mercado Libre MX', sku='MP-60', name='隔尿床笠60×80', cat='家居',
         gross_price=232.00, gross_units=1460, return_units=60, restock_rate=0.40,
         pur_cny=20.34, rebate_rate=0.09, ocean_units=1460, air_units=0, ocean_usd=0.60, air_usd=0.60,
         duty_unit=12.00, clear_unit=3.00, cif_unit=56.00, lastmile_unit=48.00,
         avg_inv=900, vol_m3=0.006, storage_rate=760.0, ads_on=32000.00, ads_off=8000.00,
         reverse_unit=35.00, ab_aged=0.00, ab_disp=0.00, ab_note='无偶发异常'),
]

# 海外固定期间费用台账（10笔，涵盖4大类，全部严格剔除）
FIXED_OVERHEAD = [
    dict(fid='FXD-01', cat='北美/欧洲远程办公室固定薪酬',
         desc='美国洛杉矶远程办公室2名全职运营与仓配专员11月固定底薪及社保',
         entity='Amazon US / TikTok Shop US', cur='USD', amt=12800.00),
    dict(fid='FXD-02', cat='北美/欧洲远程办公室固定薪酬',
         desc='德国慕尼黑与伦敦远程运营及合规专员11月固定底薪及社保',
         entity='Amazon DE / Amazon UK', cur='EUR', amt=8400.00),
    dict(fid='FXD-03', cat='北美/欧洲远程办公室固定薪酬',
         desc='墨西哥城远程西语客服与本地对接专员11月固定底薪',
         entity='Mercado Libre MX', cur='MXN', amt=58000.00),
    dict(fid='FXD-04', cat='海外ERP与多站点SaaS订阅年费',
         desc='跨境ERP系统多仓订单同步与财务关账模块年费（11月固定摊销1/12）',
         entity='全站点共享', cur='CNY', amt=18600.00),
    dict(fid='FXD-05', cat='海外ERP与多站点SaaS订阅年费',
         desc='海外选品监控、关键词分析与多站点BI SaaS订阅月费',
         entity='Amazon / TikTok', cur='USD', amt=2400.00),
    dict(fid='FXD-06', cat='海外ERP与多站点SaaS订阅年费',
         desc='欧盟/英国/墨西哥VAT自动合规申报税务SaaS系统月度固定费',
         entity='DE / UK / MX', cur='EUR', amt=1500.00),
    dict(fid='FXD-07', cat='商标与欧代/美代合规认证年费',
         desc='美国站CPC/ASTM儿童安全检测认证及美代授权年费（11月固定摊销）',
         entity='Amazon US / TikTok Shop US', cur='USD', amt=3200.00),
    dict(fid='FXD-08', cat='商标与欧代/美代合规认证年费',
         desc='欧代/英代授权代理、CE/UKCA/WEEE与商标续费年费（11月固定摊销）',
         entity='Amazon DE / Amazon UK', cur='GBP', amt=2100.00),
    dict(fid='FXD-09', cat='固定视频创意制作费',
         desc='黑五品牌主视觉及婴儿车/安全座椅海外棚拍TVC外包固定制作费',
         entity='全站点共享', cur='USD', amt=6500.00),
    dict(fid='FXD-10', cat='固定视频创意制作费',
         desc='TikTok/Mercado Libre 西英双语基础视频模板固定买断制作费',
         entity='TTS-US / ML-MX', cur='CNY', amt=24500.00),
]


def evaluate_unit(u):
    s = SITE_META[u['site']]
    cur = s['cur']
    fx = FX_RATES[cur]
    net_units = u['gross_units'] - u['return_units']
    net_price_local = round(u['gross_price'] / (1.0 + s['vat_rate']), 2)
    gross_gmv_local = round(u['gross_units'] * u['gross_price'], 2)
    net_rev_local = round(net_units * net_price_local, 2)
    # 含税实现销售（净销售件数×含税单价）对应的代扣VAT/IVA
    net_sales_incl_vat_local = round(net_units * u['gross_price'], 2)
    vat_withheld_local = round(net_sales_incl_vat_local - net_rev_local, 2)
    vat_withheld_cny = round(vat_withheld_local * fx, 2)
    net_rev_cny = round(net_rev_local * fx, 2)
    net_price_cny = round(net_price_local * fx, 2)

    # ① 出口退税净采购 COGS（CNY）
    unit_net_cogs = round(u['pur_cny'] / 1.13 * (1.0 + 0.13 - u['rebate_rate']), 2)
    c1_cogs = round(net_units * unit_net_cogs, 2)

    # ② 常规跨境头程分摊（USD→CNY）
    c2_usd = round(u['gross_units'] * u['ocean_usd'], 2)
    c2_headhaul = round(c2_usd * FX_RATES['USD'], 2)

    # ③ 目的港进口关税与清关杂费（原币→CNY）；可抵扣进口VAT/IVA仅备查不入成本
    duty_local = round(u['gross_units'] * u['duty_unit'], 2)
    clear_local = round(u['gross_units'] * u['clear_unit'], 2)
    c3_local = round(duty_local + clear_local, 2)
    c3_customs = round(c3_local * fx, 2)
    import_vat_deduct_local = round(u['gross_units'] * u['cif_unit'] * s['import_vat_rate'], 2)
    import_vat_deduct_cny = round(import_vat_deduct_local * fx, 2)

    # ⑤ 本地尾程配送费（按总发货件数发生）
    c5_local = round(u['gross_units'] * u['lastmile_unit'], 2)
    c5_lastmile = round(c5_local * fx, 2)

    # ⑥ 常规在库月度仓储费
    c6_local = round(u['avg_inv'] * u['vol_m3'] * u['storage_rate'], 2)
    c6_storage = round(c6_local * fx, 2)

    # ⑦ 站内站外效果广告
    ads_on_cny = round(u['ads_on'] * fx, 2)
    ads_off_cny = round(u['ads_off'] * fx, 2)
    c7_ads = round(ads_on_cny + ads_off_cny, 2)

    # ④ 平台成交佣金及跨境结汇手续费（剔除代扣VAT/IVA及退货后净收口径）
    comm_local = round(net_rev_local * s['comm_rate'], 2)
    plat_deduct_local = round(
        comm_local + u['ads_on'] + (c5_local + c6_local if s['plat_deduct'] else 0.0), 2
    )
    payout_base_local = round(net_rev_local - plat_deduct_local, 2)
    fx_fee_local = round(payout_base_local * s['fx_fee_rate'], 2)
    c4_local = round(comm_local + fx_fee_local, 2)
    c4_comm_fx = round(c4_local * fx, 2)

    # ⑧ 常规售后退货折损（不可售货值损失 + 逆向运费及质检费）
    restock_units = round(u['return_units'] * u['restock_rate'])
    scrap_units = u['return_units'] - restock_units
    scrap_cogs_cny = round(scrap_units * unit_net_cogs, 2)
    reverse_local = round(u['return_units'] * u['reverse_unit'], 2)
    reverse_cny = round(reverse_local * fx, 2)
    c8_returns = round(scrap_cogs_cny + reverse_cny, 2)

    # 稳态可变成本合计
    steady_cny = round(c1_cogs + c2_headhaul + c3_customs + c4_comm_fx +
                       c5_lastmile + c6_storage + c7_ads + c8_returns, 2)
    steady_unit_vc = round(steady_cny / net_units, 2)
    steady_vc_ratio = round(steady_cny / net_rev_cny * 100, 2)
    steady_ue_margin = round(100.0 - steady_vc_ratio, 2)

    # 偶发非经常性异常成本（3大类）
    ab_air_usd = round(u['air_units'] * (u['air_usd'] - u['ocean_usd']), 2)
    ab_air_cny = round(ab_air_usd * FX_RATES['USD'], 2)
    ab_aged_cny = round(u['ab_aged'] * fx, 2)
    ab_disp_cny = round(u['ab_disp'] * fx, 2)
    abnormal_cny = round(ab_air_cny + ab_aged_cny + ab_disp_cny, 2)

    # 含偶发异常（As-Reported）口径
    as_rep_cny = round(steady_cny + abnormal_cny, 2)
    as_rep_unit_vc = round(as_rep_cny / net_units, 2)
    as_rep_vc_ratio = round(as_rep_cny / net_rev_cny * 100, 2)
    as_rep_ue_margin = round(100.0 - as_rep_vc_ratio, 2)

    unit_distortion_cny = round(as_rep_unit_vc - steady_unit_vc, 2)
    ratio_distortion_pp = round(abnormal_cny / net_rev_cny * 100, 2)
    pseudo_loss = (steady_ue_margin > 0) and (as_rep_ue_margin < 0)
    structural_loss = (steady_ue_margin < 0) and (abnormal_cny == 0)

    return dict(
        uid=u['uid'], site=u['site'], region=s['region'], cur=cur, fx=fx,
        sku=u['sku'], name=u['name'], cat=u['cat'],
        gross_units=u['gross_units'], return_units=u['return_units'], net_units=net_units,
        restock_units=restock_units, scrap_units=scrap_units,
        gross_price=u['gross_price'], vat_rate=s['vat_rate'], net_price_local=net_price_local,
        net_price_cny=net_price_cny, gross_gmv_local=gross_gmv_local,
        net_rev_local=net_rev_local, net_rev_cny=net_rev_cny,
        vat_withheld_local=vat_withheld_local, vat_withheld_cny=vat_withheld_cny,
        import_vat_deduct_local=import_vat_deduct_local, import_vat_deduct_cny=import_vat_deduct_cny,
        unit_net_cogs=unit_net_cogs,
        c1=c1_cogs, c2_usd=c2_usd, c2=c2_headhaul,
        duty_local=duty_local, clear_local=clear_local, c3_local=c3_local, c3=c3_customs,
        comm_local=comm_local, plat_deduct_local=plat_deduct_local, payout_base_local=payout_base_local,
        fx_fee_local=fx_fee_local, c4_local=c4_local, c4=c4_comm_fx,
        c5_local=c5_local, c5=c5_lastmile, c6_local=c6_local, c6=c6_storage,
        ads_on_cny=ads_on_cny, ads_off_cny=ads_off_cny, c7=c7_ads,
        scrap_cogs_cny=scrap_cogs_cny, reverse_local=reverse_local, reverse_cny=reverse_cny, c8=c8_returns,
        steady_cny=steady_cny, steady_unit_vc=steady_unit_vc,
        steady_vc_ratio=steady_vc_ratio, steady_ue_margin=steady_ue_margin,
        ab_air_usd=ab_air_usd, ab_air_cny=ab_air_cny,
        ab_aged_local=u['ab_aged'], ab_aged_cny=ab_aged_cny,
        ab_disp_local=u['ab_disp'], ab_disp_cny=ab_disp_cny,
        abnormal_cny=abnormal_cny,
        as_rep_cny=as_rep_cny, as_rep_unit_vc=as_rep_unit_vc,
        as_rep_vc_ratio=as_rep_vc_ratio, as_rep_ue_margin=as_rep_ue_margin,
        unit_distortion_cny=unit_distortion_cny, ratio_distortion_pp=ratio_distortion_pp,
        pseudo_loss=pseudo_loss, structural_loss=structural_loss,
        ab_note=u['ab_note'],
    )


EVAL_UNITS = [evaluate_unit(u) for u in RAW_UNITS]
EVAL_MAP = {e['uid']: e for e in EVAL_UNITS}

FIXED_EVAL = [
    dict(**f, fx=FX_RATES[f['cur']], amt_cny=round(f['amt'] * FX_RATES[f['cur']], 2))
    for f in FIXED_OVERHEAD
]

ABNORMAL_VOUCHERS = []
ab_idx = 1
for u, e in zip(RAW_UNITS, EVAL_UNITS):
    if e['ab_air_cny'] > 0:
        ABNORMAL_VOUCHERS.append(dict(
            ab_id=f'AB-{ab_idx:02d}', uid=u['uid'], site=u['site'], sku=u['sku'], name=u['name'],
            ab_type='断货应急空派替代海运加急溢价',
            reason=f"空派{u['air_units']}件（实付${u['air_usd']:.2f}/件 - 标准海运${u['ocean_usd']:.2f}/件 = 溢价${u['air_usd']-u['ocean_usd']:.2f}/件；海运基数已留存②头程）",
            cur='USD', amt_local=e['ab_air_usd'], fx=FX_RATES['USD'], amt_cny=e['ab_air_cny'],
        ))
        ab_idx += 1
    if e['ab_aged_cny'] > 0:
        aged_reason = (f"季节滞销老库存触发FBA 365天+超龄附加费${e['ab_aged_local']:,.0f}"
                       if u['uid'] == 'U04' else u['ab_note'])
        ABNORMAL_VOUCHERS.append(dict(
            ab_id=f'AB-{ab_idx:02d}', uid=u['uid'], site=u['site'], sku=u['sku'], name=u['name'],
            ab_type='FBA 365天+超龄仓储附加费',
            reason=aged_reason,
            cur=e['cur'], amt_local=e['ab_aged_local'], fx=e['fx'], amt_cny=e['ab_aged_cny'],
        ))
        ab_idx += 1
    if e['ab_disp_cny'] > 0:
        disp_reason = (f"过季不可售库存集中移除销毁${e['ab_disp_local']:,.0f}"
                       if u['uid'] == 'U04' else u['ab_note'])
        ABNORMAL_VOUCHERS.append(dict(
            ab_id=f'AB-{ab_idx:02d}', uid=u['uid'], site=u['site'], sku=u['sku'], name=u['name'],
            ab_type='不可售库存集中弃置/移除销毁费',
            reason=disp_reason,
            cur=e['cur'], amt_local=e['ab_disp_local'], fx=e['fx'], amt_cny=e['ab_disp_cny'],
        ))
        ab_idx += 1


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


def generate_attachments():
    # ---------- 附件01_跨境站点SKU销售与采购成本表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s1_rows = []
    for u, e in zip(RAW_UNITS, EVAL_UNITS):
        s1_rows.append([
            e['uid'], e['site'], e['region'], e['cur'], e['sku'], e['name'], e['cat'],
            e['gross_price'], f"{e['vat_rate']*100:.0f}%", e['net_price_local'],
            e['gross_units'], e['return_units'], e['net_units'],
            e['gross_gmv_local'], e['vat_withheld_local'], e['net_rev_local'],
            u['pur_cny'], '13%', f"{u['rebate_rate']*100:.0f}%", e['unit_net_cogs'],
        ])
    write_table(
        wb, '站点SKU销售与采购',
        f'棉朵BloomBaby 跨境五站点 20个SKU单元销售流水与出口退税采购表（{PERIOD}）',
        ['单元ID', '站点', '区域', '币种', 'SKU编码', '商品名称', '类目',
         '含税销售单价(原币)', '代扣VAT/IVA税率', '剔税净收单价(原币)',
         '总发货件数', '常规退货件数', '净销售件数',
         '含税成交GMV(原币)', '代扣VAT/IVA税额(原币,不入账)', '净收营收(原币)',
         '国内含税采购单价(CNY)', '进项增值税率', '出口退税率', '单位退税净采购成本(CNY)'],
        s1_rows, [8, 18, 8, 6, 10, 18, 8, 14, 12, 14, 10, 10, 10, 16, 18, 14, 16, 10, 10, 18]
    )
    site_rows = []
    for sn in SITE_ORDER:
        m = SITE_META[sn]
        site_rows.append([sn, m['region'], m['cur'], FX_RATES[m['cur']],
                          f"{m['vat_rate']*100:.0f}%", f"{m['comm_rate']*100:.1f}%",
                          f"{m['fx_fee_rate']*100:.2f}%", m['fulfill_mode'], m['tax_note']])
    write_table(
        wb, '汇率与站点税率基准',
        f'跨境五站点货币汇率与税率佣金基准（关账日 {ANCHOR_DATE}）',
        ['站点', '区域', '结算币种', '基准汇率(兑CNY)', '销售代扣VAT/IVA税率',
         '平台成交佣金率', '跨境结汇费率', '履约模式', '税费口径说明'],
        site_rows, [18, 8, 10, 14, 16, 14, 14, 24, 60]
    )
    write_table(
        wb, '口径说明', '销售分母与出口退税采购口径',
        ['项目', '口径公式与说明'], [
            ['净销售件数(分母)', '净销售件数 = 总发货件数 - 常规退货件数；作为全部单均成本与单均净售价的统一分母'],
            ['剔除代扣VAT/IVA', '德国19%、英国20%、墨西哥16%含税价需剔税得净收单价 = 含税单价 / (1 + 税率)；美国两站挂牌价本身不含消费税，平台价外代扣州消费税不入账；代扣VAT/IVA严禁计入成本或营收'],
            ['出口退税净采购COGS', '单位退税净采购成本(CNY) = 国内含税采购单价 / (1 + 13%) × (1 + 13% - 出口退税率)；①类成本仅按净销售件数归集（避免与⑧类不可售退货货值重复计算）'],
        ], [22, 98]
    )
    wb.save(os.path.join(ATT, '附件01_跨境站点SKU销售与采购成本表.xlsx'))

    # ---------- 附件02_头程关税仓储与尾程履约明细.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hh_rows = []
    for u, e in zip(RAW_UNITS, EVAL_UNITS):
        hh_rows.append([
            e['uid'], e['site'], e['sku'], u['ocean_units'], u['air_units'], u['gross_units'],
            u['ocean_usd'], u['air_usd'], e['c2_usd'], e['ab_air_usd'],
            FX_RATES['USD'], e['c2'], e['ab_air_cny'],
        ])
    write_table(
        wb, '头程与空派溢价明细',
        f'跨境头程分摊与断货应急空派溢价明细（头程统一按USD结算，汇率7.10，{PERIOD}）',
        ['单元ID', '站点', 'SKU编码', '标准海运发运件数', '应急空派件数', '总发货件数',
         '标准海运单价(USD)', '应急空派实付单价(USD)', '②常规头程总额(USD)',
         '异常空派溢价(USD)', 'USD/CNY汇率', '②常规头程(CNY)', '异常_空派加急溢价(CNY)'],
        hh_rows, [8, 18, 10, 14, 12, 10, 14, 16, 16, 14, 10, 14, 18]
    )
    dc_rows = []
    for u, e in zip(RAW_UNITS, EVAL_UNITS):
        dc_rows.append([
            e['uid'], e['site'], e['sku'], e['cur'], u['gross_units'],
            u['duty_unit'], u['clear_unit'], e['c3_local'],
            u['cif_unit'], f"{SITE_META[u['site']]['import_vat_rate']*100:.0f}%",
            e['import_vat_deduct_local'], u['lastmile_unit'], e['c5_local'],
            SITE_META[u['site']]['fulfill_mode'],
        ])
    write_table(
        wb, '关税清关与尾程履约',
        f'目的港进口关税、清关杂费(MPF/HMF)、可抵扣进口VAT及本地尾程配送明细（{PERIOD}）',
        ['单元ID', '站点', 'SKU编码', '币种', '总发货件数',
         '单件进口关税(原币)', '单件MPF/HMF及清关费(原币)', '③关税及清关总额(原币)',
         '单件CIF报关价(原币)', '进口VAT/IVA税率', '可抵扣进口VAT/IVA(原币,不入成本)',
         '单件本地尾程费(原币)', '⑤尾程配送总额(原币)', '履约模式'],
        dc_rows, [8, 18, 10, 6, 10, 14, 18, 16, 14, 12, 22, 14, 16, 22]
    )
    wh_rows = []
    for u, e in zip(RAW_UNITS, EVAL_UNITS):
        wh_rows.append([
            e['uid'], e['site'], e['sku'], e['cur'], u['avg_inv'], u['vol_m3'],
            round(u['avg_inv'] * u['vol_m3'], 3), u['storage_rate'], e['c6_local'],
            e['ab_aged_local'], e['ab_disp_local'], e['ab_note'],
        ])
    write_table(
        wb, '常规仓储与异常库龄销毁',
        f'常规月度仓储费与FBA超龄附加费/不可售集中弃置销毁明细（{PERIOD}）',
        ['单元ID', '站点', 'SKU编码', '币种', '平均在库件数', '单件体积(m³)',
         '在库总体积(m³)', '常规仓储费率(原币/m³)', '⑥常规月度仓储费(原币)',
         '异常_365天+超龄附加费(原币)', '异常_不可售集中弃置销毁费(原币)', '异常发生原因说明'],
        wh_rows, [8, 18, 10, 6, 12, 12, 12, 16, 16, 18, 20, 48]
    )
    write_table(
        wb, '口径说明', '头程关税仓储与尾程履约口径',
        ['项目', '口径公式与说明'], [
            ['空派加急拆分规则', '断货应急空派总支出 = 标准海运基数(空派件数×标准海运单价，留存②常规头程) + 空派加急溢价(空派件数×(空派单价-海运单价)，隔离至偶发异常池)'],
            ['进口关税与可抵扣VAT', '③类成本 = 总发货件数 × (单件进口关税 + 单件MPF/HMF清关杂费) × 汇率；德国/英国/墨西哥进口环节缴纳的可抵扣VAT/IVA用于后续进项抵扣，严禁计入成本'],
            ['尾程配送口径', '⑤类尾程按总发货件数发生（含后续退货件已消耗的出库配送费），= 总发货件数 × 单件本地尾程费 × 汇率'],
            ['仓储与超龄/销毁隔离', '⑥类常规仓储 = 平均在库件数 × 单件体积 × 常规月度费率 × 汇率；FBA 365天+超龄附加费与不可售集中弃置销毁费严禁混入⑥类常规仓储，须单列至偶发异常成本池'],
        ], [22, 98]
    )
    wb.save(os.path.join(ATT, '附件02_头程关税仓储与尾程履约明细.xlsx'))

    # ---------- 附件03_效果广告投放与海外固定期间费用.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ad_rows = []
    ad_seq = 1
    for u, e in zip(RAW_UNITS, EVAL_UNITS):
        cur = e['cur']
        fx = e['fx']
        plat_in = ('Amazon SP/SB站内广告' if 'Amazon' in u['site']
                   else ('TikTok Ads 站内投流' if 'TikTok' in u['site'] else 'Mercado Ads 站内广告'))
        plat_out = '站外归因效果广告(Google/Meta DPA)'
        ad_rows.append([
            f'AD-{ad_seq:02d}', u['uid'], u['site'], u['sku'], plat_in,
            '站内扣款(计入平台回款扣减)', cur, u['ads_on'], fx, e['ads_on_cny'], '是-计入⑦效果广告'
        ])
        ad_seq += 1
        ad_rows.append([
            f'AD-{ad_seq:02d}', u['uid'], u['site'], u['sku'], plat_out,
            '站外信用卡/机构户直付', cur, u['ads_off'], fx, e['ads_off_cny'], '是-计入⑦效果广告'
        ])
        ad_seq += 1
    write_table(
        wb, '效果广告投放明细',
        f'站内与站外效果广告投放明细（40笔，归属20个站点×SKU单元，{PERIOD}）',
        ['广告单据号', '单元ID', '站点', 'SKU编码', '广告平台/渠道', '结算方式',
         '币种', '原币投放金额', '基准汇率', '折算CNY', '是否计入可变成本'],
        ad_rows, [12, 8, 18, 10, 26, 22, 6, 14, 10, 14, 18]
    )
    fxd_rows = []
    for f in FIXED_EVAL:
        fxd_rows.append([
            f['fid'], f['cat'], f['desc'], f['entity'], f['cur'],
            f['amt'], f['fx'], f['amt_cny'], '海外固定期间费用', '否-严格剔除'
        ])
    write_table(
        wb, '海外固定期间费用台账',
        f'海外固定期间费用明细（10笔，涵盖4大类固定开销，须从可变成本池严格剔除，{PERIOD}）',
        ['费用编号', '费用大类', '费用明细说明', '发生主体/站点', '币种',
         '原币金额', '基准汇率', '折算CNY', '成本性质', '是否计入可变成本'],
        fxd_rows, [10, 26, 44, 22, 6, 12, 10, 14, 16, 14]
    )
    fx_rows = [
        ['USD', '美元', 7.10, 'Amazon US / TikTok Shop US 及全站点国际头程结算'],
        ['EUR', '欧元', 7.80, 'Amazon DE 站内收付及欧洲办公室部分开销'],
        ['GBP', '英镑', 9.15, 'Amazon UK 站内收付及英代认证开销'],
        ['MXN', '墨西哥比索', 0.41, 'Mercado Libre MX 站内收付及墨城客服开销'],
        ['CNY', '人民币', 1.00, '国内采购含税成本、ERP摊销及部分物料制作费'],
    ]
    write_table(
        wb, '多币种汇率基准',
        f'2025-11 黑五关账统一静态汇率基准表（锚点 {ANCHOR_DATE}）',
        ['币种代码', '货币名称', '基准汇率(兑CNY)', '适用业务范围'],
        fx_rows, [10, 14, 16, 62]
    )
    write_table(
        wb, '口径说明', '效果广告与固定期间费用界定口径',
        ['项目', '口径公式与说明'], [
            ['⑦类效果广告边界', '仅包含按曝光/点击/转化投放并可归因至具体站点×SKU的站内广告（SP/TikTok Ads/Mercado Ads）及站外归因效果广告（Google/Meta DPA）'],
            ['固定视频创意制作费剔除', '黑五TVC棚拍、模特买断与双语通用素材模板制作费（FXD-09/FXD-10）属不随单量线性变动的固定营销制作费，严禁混入⑦类效果广告'],
            ['海外固定期间费用剔除', '北美/欧洲/墨西哥远程办公室固定底薪社保、海外ERP与多站点SaaS订阅年费分摊、商标与欧代/美代合规认证年费分摊均属固定期间费用，全额从可变成本池剔除并计算剔除率'],
        ], [24, 96]
    )
    wb.save(os.path.join(ATT, '附件03_效果广告投放与海外固定期间费用.xlsx'))

    # ---------- 附件04_平台佣金结汇与常规退货售后表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    cm_rows = []
    for u, e in zip(RAW_UNITS, EVAL_UNITS):
        s = SITE_META[u['site']]
        cm_rows.append([
            e['uid'], e['site'], e['sku'], e['cur'], e['net_rev_local'],
            f"{s['comm_rate']*100:.1f}%", e['comm_local'],
            e['plat_deduct_local'], e['payout_base_local'],
            f"{s['fx_fee_rate']*100:.2f}%", e['fx_fee_local'],
            e['c4_local'], e['c4'],
        ])
    write_table(
        wb, '平台佣金与结汇明细',
        f'平台成交佣金及跨境结汇手续费明细（剔除代扣VAT/IVA及退货净收口径，{PERIOD}）',
        ['单元ID', '站点', 'SKU编码', '币种', '净收营收(剔税及退货,原币)',
         '成交佣金率', '平台成交佣金(原币)', '站内常规扣款合计(原币)',
         '可结汇净回款基数(原币)', '结汇费率', '跨境结汇手续费(原币)',
         '④佣金及结汇合计(原币)', '④佣金及结汇合计(CNY)'],
        cm_rows, [8, 18, 10, 6, 18, 10, 14, 16, 18, 10, 16, 16, 16]
    )
    rt_rows = []
    for u, e in zip(RAW_UNITS, EVAL_UNITS):
        rt_rows.append([
            e['uid'], e['site'], e['sku'], e['cur'], e['return_units'],
            f"{u['restock_rate']*100:.0f}%", e['restock_units'], e['scrap_units'],
            e['unit_net_cogs'], e['scrap_cogs_cny'],
            u['reverse_unit'], e['reverse_local'], e['reverse_cny'], e['c8'],
        ])
    write_table(
        wb, '常规售后退货折损明细',
        f'常规售后退货不可售货值折损与逆向物流质检明细（{PERIOD}）',
        ['单元ID', '站点', 'SKU编码', '币种', '常规退货件数',
         '可二次上架率', '可二次上架件数', '不可售折损件数',
         '单位退税净采购成本(CNY)', '不可售退货货值损失(CNY)',
         '单件逆向及质检重包费(原币)', '逆向及质检费(原币)', '逆向及质检费(CNY)', '⑧常规退货折损合计(CNY)'],
        rt_rows, [8, 18, 10, 6, 12, 12, 12, 12, 16, 18, 18, 14, 14, 18]
    )
    ab_rows = [
        [a['ab_id'], a['uid'], a['site'], a['sku'], a['name'], a['ab_type'],
         a['reason'], a['cur'], a['amt_local'], a['fx'], a['amt_cny']]
        for a in ABNORMAL_VOUCHERS
    ]
    write_table(
        wb, '偶发异常成本汇总核对',
        f"偶发非经常性异常成本凭证汇总（{len(ABNORMAL_VOUCHERS)}笔，涉及{len({a['uid'] for a in ABNORMAL_VOUCHERS})}个站点×SKU单元，与附件02勾稽一致）",
        ['异常编号', '单元ID', '站点', 'SKU编码', '商品名称', '偶发异常类别',
         '发生原因及拆分口径', '币种', '原币异常额', '汇率', '折算CNY'],
        ab_rows, [10, 8, 18, 10, 16, 26, 52, 6, 12, 8, 14]
    )
    write_table(
        wb, '口径说明', '佣金结汇与退货折损口径',
        ['项目', '口径公式与说明'], [
            ['④平台佣金及结汇口径', '平台成交佣金 = 净收营收(剔VAT/IVA及退货) × 站点佣金率；站内扣款合计 = 成交佣金 + 站内广告 + (站内尾程+站内常规仓储，TikTok US 3PL仓直付故不含后两项)；可结汇净回款基数 = 净收营收 - 站内扣款合计；结汇手续费 = 可结汇净回款基数 × 结汇费率'],
            ['⑧常规退货折损口径', '退货件拆分为「可二次上架件数（回冲库存不计货值损失）」与「不可售折损件数（= 退货件数 - 可二次上架件数）」；消耗品/洗护/喂养贴口类可二次上架率为0%；⑧成本 = 不可售折损件数 × 单位退税净采购成本(CNY) + 全部退货件数 × 单件逆向及质检重包费 × 汇率'],
            ['防重复计算声明', '①类出口退税净COGS仅按净销售件数核算，不可售退货件数对应货值唯一归入⑧类退货折损，两者严禁重叠计算'],
        ], [24, 96]
    )
    wb.save(os.path.join(ATT, '附件04_平台佣金结汇与常规退货售后表.xlsx'))

    # ---------- 附件05_跨境可变成本归集规则与异常隔离口径.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['CBV-01', '多币种与净收分母口径',
         '基准汇率（2025-12-02关账，周期2025-11）：USD/CNY=7.10、EUR/CNY=7.80、GBP/CNY=9.15、MXN/CNY=0.41、CNY/CNY=1.00。德国19%、英国20%、墨西哥16%含税价先剔税：净收单价=含税单价/(1+VAT/IVA税率)；美国两站挂牌价不含州消费税。单均分母统一=净销售件数（总发货件数-常规退货件数）。',
         '原币汇总保留2位小数后按基准汇率折CNY保留2位小数'],
        ['CBV-02', '出口退税净COGS与防重算',
         '①出口退税净采购COGS：单位退税净采购成本(CNY)=国内含税采购单价/(1+13%)×(1+13%-出口退税率)。①类仅按净销售件数归集；退货中不可售折损件数对应采购货值唯一归入⑧类常规售后退货折损，防止同一货值被①和⑧重复计入。',
         '退税率按品类9%或13%执行，见附件01'],
        ['CBV-03', '跨境物流关税与佣金结汇口径',
         '②常规头程=总发货件数×标准海运单价(USD)×7.10；③目的港关税清关=总发货件数×(进口关税+MPF/HMF清关费)×汇率（德国/英国/墨西哥进口可抵扣VAT/IVA属流转税进项抵扣，严禁计入成本）；④平台佣金及结汇=(净收营收×佣金率 + 可结汇净回款基数×结汇费率)×汇率，其中可结汇净回款基数=净收营收-成交佣金-站内广告-(站内尾程+站内常规仓储，TTS-US除外)。',
         '代扣销售VAT/IVA严禁入成本或营收'],
        ['CBV-04', '尾程仓储广告与退货折损口径',
         '⑤本地尾程=总发货件数×单件本地尾程费×汇率；⑥常规仓储=平均在库件数×单件体积(m³)×常规月度费率×汇率；⑦效果广告=(站内广告+站外归因效果广告)×汇率；⑧常规退货折损=不可售折损件数×单位退税净采购成本 + 常规退货件数×单件逆向及质检费×汇率。',
         '消费/洗护/喂养类可二次上架率=0%'],
        ['CBV-05', '海外固定期间费用严格剔除',
         '以下4类海外固定期间费用严禁分摊入商品可变成本：①北美/欧洲/墨西哥远程办公室固定薪酬；②海外ERP与多站点SaaS订阅年费月度摊销；③商标与欧代/美代合规认证年费月度摊销；④固定视频创意制作费（TVC棚拍/通用素材包买断）。须单独列账核算剔除金额及占总账支出的剔除率。',
         '剔除率=剔除固定期间费用/跨境总账支出全口径'],
        ['CBV-06', '偶发非经常性异常成本双口径隔离',
         '显式识别并剥离三大偶发异常成本：①FBA 365天+超龄仓储附加费；②不可售库存集中弃置/移除销毁费；③断货应急空派替代海运的加急溢价。同步输出「常规稳态单均可变成本（Steady-State）」与「含偶发异常单均可变成本（As-Reported）」。',
         '用于防止偶发费用误导SKU停售决策'],
        ['CBV-07', '空派溢价与畸变幅度量化',
         '断货应急空派仅将「实付空派单价-标准海运单价」差额×空派件数计入偶发异常池，标准海运单价×全部发货件数仍留存②常规头程；UE畸变幅度按两项指标量化：单均畸变(元/单)=含异常单均-稳态单均；可变成本率畸变(pp)=含异常可变成本率-稳态可变成本率（等价于UE贡献率低估pp）。',
         '区分「偶发异常致伪亏损」与「稳态结构性负贡献」'],
        ['CBV-08', '台账交付与可审计勾稽要求',
         '交付《跨境可变经营成本归集与异常隔离台账.xlsx》（6工作表：全盘总账与固变隔离/分站点汇总对比/20单元8类成本明细/双口径对比与畸变分析/偶发异常与固定费用剥离/经营判例与口径说明），确保全盘总账=稳态可变+偶发异常+剔除固定期间费用，各层级加总与附件01~04闭环一致。',
         '容差不超过0.01元或0.01pp分位四舍五入误差'],
    ]
    write_table(wb, '归集与隔离规则总表', '跨境可变成本归集与异常隔离规则 CBV-01~08',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules, [12, 24, 96, 30])

    cdict = [
        ['①', '出口退税净采购COGS', '附件01', 'CNY', '净销售件数 × [含税采购/(1+13%) × (1+13%-退税率)]', '线性可变', '常规稳态池', '只按净销售件数计，不可售退货货值归⑧防重复'],
        ['②', '跨境头程分摊', '附件02', 'USD→CNY', '总发货件数 × 标准海运单价(USD) × 7.10', '线性可变', '常规稳态池', '空派超额溢价剥离至异常池，海运基数保留于此'],
        ['③', '目的港进口关税与清关杂费', '附件02', '站点原币→CNY', '总发货件数 × (单件关税 + MPF/HMF清关费) × 汇率', '线性可变', '常规稳态池', '可抵扣进口VAT/IVA仅备查不入成本'],
        ['④', '平台佣金及跨境结汇费', '附件04', '站点原币→CNY', '(净收营收×佣金率 + 可结汇净回款基数×结汇费率) × 汇率', '线性可变', '常规稳态池', '基数须剔除代扣VAT/IVA及退货退款'],
        ['⑤', '本地尾程配送费', '附件02', '站点原币→CNY', '总发货件数 × 单件本地尾程配送费 × 汇率', '线性可变', '常规稳态池', '含已出库但后续发生退货件消耗的尾程费'],
        ['⑥', '常规在库月度仓储费', '附件02', '站点原币→CNY', '平均在库件数 × 单件体积(m³) × 常规月度费率 × 汇率', '半变动', '常规稳态池', '严禁混入365天+超龄附加费及集中弃置销毁费'],
        ['⑦', '站内站外效果广告', '附件03', '站点原币→CNY', '(站内SP/TikTok/ML Ads + 站外归因效果广告) × 汇率', '变动投放', '常规稳态池', '严禁混入固定视频TVC及模板制作费'],
        ['⑧', '常规售后退货折损', '附件04', 'CNY+原币→CNY', '不可售退货件数×退税净COGS + 退货件数×逆向质检费×汇率', '线性可变', '常规稳态池', '可二次上架件数回冲库存不计货值损失'],
    ]
    write_table(wb, '8类可变成本映射字典', '8类常规可变经营成本归集映射与防错字典',
                ['序号', '成本大类', '数据来源', '币种口径', '标准计算公式', '成本习性', '口径归属', '关键防错要点'],
                cdict, [6, 22, 10, 14, 52, 10, 12, 40])

    matrix = [
        ['偶发异常', 'FBA 365天+超龄仓储附加费', '附件02/04', '剥离至偶发异常池', '计入As-Reported，从Steady-State剔除；归因长库龄管理而非月度履约成本'],
        ['偶发异常', '不可售库存集中弃置/移除销毁费', '附件02/04', '剥离至偶发异常池', '计入As-Reported，从Steady-State剔除；属历史积压批量清理，区别于⑧常规月度退货折损'],
        ['偶发异常', '断货应急空派替代海运加急溢价', '附件02/04', '仅溢价剥离至异常池', '海运等值基数留存②常规头程，仅(空派-海运)差额×空派件数计入偶发异常'],
        ['固定期间费用', '北美/欧洲/墨西哥远程办公室固定薪酬', '附件03', '全额剔除', '不随月度单量变动，严禁摊入商品UE可变成本'],
        ['固定期间费用', '海外ERP与多站点SaaS订阅年费分摊', '附件03', '全额剔除', '系统基础底座固定订阅费，严禁摊入商品UE可变成本'],
        ['固定期间费用', '商标与欧代/美代合规认证年费分摊', '附件03', '全额剔除', '市场准入固定合规开销，严禁摊入商品UE可变成本'],
        ['固定期间费用', '固定视频创意制作费', '附件03', '全额剔除', '品牌TVC棚拍及通用模板买断费，严禁混入⑦效果广告'],
        ['流转税剔除', '平台代扣销售端VAT/IVA/州消费税', '附件01', '价外/价内剥离', '代收代缴过路税，不入净营收亦不入经营成本'],
        ['流转税剔除', '海关可抵扣进口VAT/IVA', '附件02', '进项抵扣不入成本', '可全额抵扣销项税，严禁混入③进口关税成本'],
    ]
    write_table(wb, '偶发异常与固定费用判定矩阵', '偶发异常成本、固定期间费用与流转税判定矩阵',
                ['分类大类', '具体项目', '来源附件', '处理规则', '会计与UE判定依据'],
                matrix, [14, 34, 12, 20, 62])

    write_table(wb, '台账交付留痕字典', '《跨境可变经营成本归集与异常隔离台账》工作表结构规范',
                ['工作表', '必填要素', '审计勾稽要求'], [
                    ['全盘总账与固变隔离', '全盘净销售件数/净营收/8类稳态池/3类偶发池/含异常池/4类固定剔除池/固定剔除率/代扣及进口VAT备查', '总账支出全口径 = 含异常可变成本 + 剔除固定期间费用'],
                    ['分站点汇总对比', '5站点逐站净件数/净营收/8类稳态池/偶发异常/双口径单均/双口径可变成本率/UE贡献率/畸变(元/单与pp)', '5站点加总严格等于全盘总账'],
                    ['20单元8类成本明细', 'U01~U20逐单元净件数/净营收/①~⑧逐项CNY/稳态合计/稳态单均/稳态可变成本率/稳态UE贡献率', '20单元加总严格等于分站点与全盘稳态池'],
                    ['双口径对比与畸变分析', 'U01~U20稳态单均 vs 含异常单均/单均畸变(元/单)/双口径可变成本率与UE贡献率/畸变(pp)/诊断标签', '揭示伪亏损反转(U04/U15) vs 稳态结构性负贡献(U14)'],
                    ['偶发异常与固定费用剥离', f"AB-01~{len(ABNORMAL_VOUCHERS):02d}逐笔异常明细与整改建议 + FXD-01~{len(FIXED_EVAL):02d}逐笔固定期间费用明细与剔除合计", '原币×汇率=折算CNY，与附件02/03/04 100%闭环'],
                    ['经营判例与口径说明', '至少5个核心经营判例深度解析 + CBV-01~08规则索引与数据血缘', '结论均附具体数值与依据路径'],
                ], [24, 62, 54])
    wb.save(os.path.join(ATT, '附件05_跨境可变成本归集规则与异常隔离口径.xlsx'))


def summarize_group(items):
    net_units = sum(e['net_units'] for e in items)
    gross_units = sum(e['gross_units'] for e in items)
    return_units = sum(e['return_units'] for e in items)
    net_rev_cny = round(sum(e['net_rev_cny'] for e in items), 2)
    vat_withheld_cny = round(sum(e['vat_withheld_cny'] for e in items), 2)
    import_vat_cny = round(sum(e['import_vat_deduct_cny'] for e in items), 2)
    c1 = round(sum(e['c1'] for e in items), 2)
    c2 = round(sum(e['c2'] for e in items), 2)
    c3 = round(sum(e['c3'] for e in items), 2)
    c4 = round(sum(e['c4'] for e in items), 2)
    c5 = round(sum(e['c5'] for e in items), 2)
    c6 = round(sum(e['c6'] for e in items), 2)
    c7 = round(sum(e['c7'] for e in items), 2)
    c8 = round(sum(e['c8'] for e in items), 2)
    steady = round(c1 + c2 + c3 + c4 + c5 + c6 + c7 + c8, 2)
    ab_air = round(sum(e['ab_air_cny'] for e in items), 2)
    ab_aged = round(sum(e['ab_aged_cny'] for e in items), 2)
    ab_disp = round(sum(e['ab_disp_cny'] for e in items), 2)
    abnormal = round(ab_air + ab_aged + ab_disp, 2)
    as_rep = round(steady + abnormal, 2)
    st_unit = round(steady / net_units, 2)
    ar_unit = round(as_rep / net_units, 2)
    dist_unit = round(ar_unit - st_unit, 2)
    st_ratio = round(steady / net_rev_cny * 100, 2)
    ar_ratio = round(as_rep / net_rev_cny * 100, 2)
    dist_pp = round(abnormal / net_rev_cny * 100, 2)
    return dict(
        gross_units=gross_units, return_units=return_units, net_units=net_units,
        net_rev_cny=net_rev_cny, vat_withheld_cny=vat_withheld_cny, import_vat_cny=import_vat_cny,
        c1=c1, c2=c2, c3=c3, c4=c4, c5=c5, c6=c6, c7=c7, c8=c8,
        steady_cny=steady, ab_air_cny=ab_air, ab_aged_cny=ab_aged, ab_disp_cny=ab_disp,
        abnormal_cny=abnormal, as_rep_cny=as_rep,
        steady_unit_vc=st_unit, as_rep_unit_vc=ar_unit, unit_distortion_cny=dist_unit,
        steady_vc_ratio=st_ratio, as_rep_vc_ratio=ar_ratio,
        steady_ue_margin=round(100.0 - st_ratio, 2),
        as_rep_ue_margin=round(100.0 - ar_ratio, 2),
        ratio_distortion_pp=dist_pp,
    )


ALL_SUM = summarize_group(EVAL_UNITS)
SITE_SUM = {sn: summarize_group([e for e in EVAL_UNITS if e['site'] == sn]) for sn in SITE_ORDER}
FIXED_TOTAL_CNY = round(sum(f['amt_cny'] for f in FIXED_EVAL), 2)
FIXED_BY_CAT = {}
for f in FIXED_EVAL:
    FIXED_BY_CAT[f['cat']] = round(FIXED_BY_CAT.get(f['cat'], 0.0) + f['amt_cny'], 2)
TOTAL_LEDGER_CNY = round(ALL_SUM['as_rep_cny'] + FIXED_TOTAL_CNY, 2)
FIXED_EXCL_RATE = round(FIXED_TOTAL_CNY / TOTAL_LEDGER_CNY * 100, 2)


def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 全盘总账与固变隔离
    s1 = [
        ['基础规模', '总发货件数（件）', ALL_SUM['gross_units'], '-', '-', '20个站点×SKU单元总发货量'],
        ['基础规模', '常规退货件数（件）', ALL_SUM['return_units'], '-', '-', '常规月度售后退货总量'],
        ['基础规模', '净销售件数（统一单均分母）', ALL_SUM['net_units'], '-', '-', '总发货件数 - 常规退货件数'],
        ['收入与税基', '净收营收（剔VAT/IVA及退货，CNY）', ALL_SUM['net_rev_cny'], round(ALL_SUM['net_rev_cny'] / ALL_SUM['net_units'], 2), '100.00%', '全盘UE净收入基数'],
        ['8类稳态可变', '① 出口退税净采购COGS', ALL_SUM['c1'], round(ALL_SUM['c1'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c1']/ALL_SUM['net_rev_cny']*100:.2f}%", '按净销售件数归集，含9%/13%退税差异'],
        ['8类稳态可变', '② 跨境头程分摊（海运基数）', ALL_SUM['c2'], round(ALL_SUM['c2'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c2']/ALL_SUM['net_rev_cny']*100:.2f}%", '含空派批次对应标准海运基数'],
        ['8类稳态可变', '③ 目的港进口关税与清关杂费', ALL_SUM['c3'], round(ALL_SUM['c3'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c3']/ALL_SUM['net_rev_cny']*100:.2f}%", '含MPF/HMF，不含可抵扣进口VAT/IVA'],
        ['8类稳态可变', '④ 平台佣金及跨境结汇手续费', ALL_SUM['c4'], round(ALL_SUM['c4'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c4']/ALL_SUM['net_rev_cny']*100:.2f}%", '剔除代扣VAT/IVA及退货后净收口径'],
        ['8类稳态可变', '⑤ 本地尾程配送费', ALL_SUM['c5'], round(ALL_SUM['c5'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c5']/ALL_SUM['net_rev_cny']*100:.2f}%", 'FBA/3PL/Full按发货件数发生'],
        ['8类稳态可变', '⑥ 常规在库月度仓储费', ALL_SUM['c6'], round(ALL_SUM['c6'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c6']/ALL_SUM['net_rev_cny']*100:.2f}%", '常规库容月租，已剥离365天+超龄附加费'],
        ['8类稳态可变', '⑦ 站内站外效果广告', ALL_SUM['c7'], round(ALL_SUM['c7'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c7']/ALL_SUM['net_rev_cny']*100:.2f}%", 'SP/TikTok/ML Ads+站外归因，不含固定TVC制作'],
        ['8类稳态可变', '⑧ 常规售后退货折损', ALL_SUM['c8'], round(ALL_SUM['c8'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['c8']/ALL_SUM['net_rev_cny']*100:.2f}%", '不可售退货货值损失+逆向质检费'],
        ['稳态汇总', '常规稳态可变经营成本合计（Steady-State）', ALL_SUM['steady_cny'], ALL_SUM['steady_unit_vc'], f"{ALL_SUM['steady_vc_ratio']:.2f}%", f"稳态UE边际贡献率={ALL_SUM['steady_ue_margin']:.2f}%"],
        ['偶发异常隔离', '异常A｜FBA 365天+超龄仓储附加费', ALL_SUM['ab_aged_cny'], round(ALL_SUM['ab_aged_cny'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['ab_aged_cny']/ALL_SUM['net_rev_cny']*100:.2f}%", 'U04/U07两笔超龄库龄附加费'],
        ['偶发异常隔离', '异常B｜不可售库存集中弃置/移除销毁费', ALL_SUM['ab_disp_cny'], round(ALL_SUM['ab_disp_cny'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['ab_disp_cny']/ALL_SUM['net_rev_cny']*100:.2f}%", 'U03/U04/U11/U18四笔集中弃置清理费'],
        ['偶发异常隔离', '异常C｜断货应急空派替代海运加急溢价', ALL_SUM['ab_air_cny'], round(ALL_SUM['ab_air_cny'] / ALL_SUM['net_units'], 2), f"{ALL_SUM['ab_air_cny']/ALL_SUM['net_rev_cny']*100:.2f}%", 'U01/U09/U15三笔空派减海运溢价'],
        ['偶发异常合计', f"偶发非经常性异常成本小计（{len(ABNORMAL_VOUCHERS)}笔/{len({a['uid'] for a in ABNORMAL_VOUCHERS})}单元）", ALL_SUM['abnormal_cny'], ALL_SUM['unit_distortion_cny'], f"+{ALL_SUM['ratio_distortion_pp']:.2f}pp", '造成全盘单均畸变与UE毛利低估幅度'],
        ['含异常汇总', '含偶发异常可变成本合计（As-Reported）', ALL_SUM['as_rep_cny'], ALL_SUM['as_rep_unit_vc'], f"{ALL_SUM['as_rep_vc_ratio']:.2f}%", f"账面UE边际贡献率={ALL_SUM['as_rep_ue_margin']:.2f}%"],
        ['固定期间剔除', '海外固定期间费用合计（4大类10笔严格剔除）', FIXED_TOTAL_CNY, '-', f"占总账{FIXED_EXCL_RATE:.2f}%", '远程薪酬/ERP SaaS/合规认证/固定视频制作'],
        ['总账勾稽', '跨境总账支出全口径（含异常可变+剔除固定）', TOTAL_LEDGER_CNY, '-', '100.00%', f"固定期间费用剔除率={FIXED_EXCL_RATE:.2f}%"],
        ['流转税剔除备查', '销售端代扣VAT/IVA税额（DE/UK/MX，不入账）', ALL_SUM['vat_withheld_cny'], '-', '-', '已从含税GMV剔除，非经营成本'],
        ['流转税剔除备查', '进口环节可抵扣VAT/IVA（DE/UK/MX，不入成本）', ALL_SUM['import_vat_cny'], '-', '-', '进项可抵扣流转税，不计入③关税'],
    ]
    write_table(wb, '全盘总账与固变隔离',
                f'棉朵BloomBaby 跨境五站点全盘可变成本归集、固变隔离与总账勾稽（{PERIOD}）',
                ['层级模块', '核算项目', '金额/数值(CNY或件)', '单均(CNY/净售件)', '占净营收比/率', '口径与审计说明'],
                s1, [16, 38, 18, 16, 16, 52])

    # Sheet 2: 分站点汇总对比
    s2 = []
    for sn in SITE_ORDER:
        g = SITE_SUM[sn]
        s2.append([
            sn, SITE_META[sn]['cur'], g['net_units'], g['net_rev_cny'],
            g['c1'], g['c2'], g['c3'], g['c4'], g['c5'], g['c6'], g['c7'], g['c8'],
            g['steady_cny'], g['abnormal_cny'], g['as_rep_cny'],
            g['steady_unit_vc'], g['as_rep_unit_vc'], g['unit_distortion_cny'],
            f"{g['steady_vc_ratio']:.2f}%", f"{g['as_rep_vc_ratio']:.2f}%", f"+{g['ratio_distortion_pp']:.2f}pp",
            f"{g['steady_ue_margin']:.2f}%", f"{g['as_rep_ue_margin']:.2f}%",
        ])
    g = ALL_SUM
    s2.append([
        '全盘合计(5站点)', 'CNY汇总', g['net_units'], g['net_rev_cny'],
        g['c1'], g['c2'], g['c3'], g['c4'], g['c5'], g['c6'], g['c7'], g['c8'],
        g['steady_cny'], g['abnormal_cny'], g['as_rep_cny'],
        g['steady_unit_vc'], g['as_rep_unit_vc'], g['unit_distortion_cny'],
        f"{g['steady_vc_ratio']:.2f}%", f"{g['as_rep_vc_ratio']:.2f}%", f"+{g['ratio_distortion_pp']:.2f}pp",
        f"{g['steady_ue_margin']:.2f}%", f"{g['as_rep_ue_margin']:.2f}%",
    ])
    write_table(wb, '分站点汇总对比',
                f'跨境五站点 8类稳态可变成本与偶发异常双口径汇总对比（{PERIOD}，单位CNY）',
                ['站点', '原币', '净销售件数', '净收营收(CNY)',
                 '①退税净COGS', '②常规头程', '③关税清关', '④佣金结汇',
                 '⑤本地尾程', '⑥常规仓储', '⑦效果广告', '⑧退货折损',
                 '稳态可变合计', '偶发异常合计', '含异常合计',
                 '稳态单均', '含异常单均', '单均畸变(元/单)',
                 '稳态可变成本率', '含异常可变成本率', '成本率畸变(pp)',
                 '稳态UE贡献率', '含异常UE贡献率'],
                s2, [18, 8, 10, 14, 12, 12, 12, 12, 12, 12, 12, 12, 14, 14, 14, 10, 10, 14, 14, 14, 14, 14, 14])

    # Sheet 3: 20单元8类成本明细
    s3 = []
    for e in EVAL_UNITS:
        s3.append([
            e['uid'], e['site'], e['sku'], e['name'], e['cur'],
            e['net_units'], e['net_price_cny'], e['net_rev_cny'],
            e['c1'], e['c2'], e['c3'], e['c4'], e['c5'], e['c6'], e['c7'], e['c8'],
            e['steady_cny'], e['steady_unit_vc'],
            f"{e['steady_vc_ratio']:.2f}%", f"{e['steady_ue_margin']:.2f}%",
        ])
    write_table(wb, '20单元8类成本明细',
                f'20个站点×SKU单元 8类常规稳态可变成本归集明细（CNY，{PERIOD}）',
                ['单元ID', '站点', 'SKU编码', '商品名称', '原币',
                 '净销售件数', '单均净售价(CNY)', '净收营收(CNY)',
                 '①退税净COGS', '②常规头程', '③关税清关', '④佣金结汇',
                 '⑤本地尾程', '⑥常规仓储', '⑦效果广告', '⑧退货折损',
                 '稳态可变合计(CNY)', '稳态单均(CNY)', '稳态可变成本率', '稳态UE贡献率'],
                s3, [8, 18, 10, 16, 6, 10, 14, 14, 12, 12, 12, 12, 12, 12, 12, 12, 16, 14, 14, 14])

    # Sheet 4: 双口径对比与畸变分析
    s4 = []
    ranked = sorted(EVAL_UNITS, key=lambda x: (-x['ratio_distortion_pp'], -x['unit_distortion_cny'], x['uid']))
    for idx, e in enumerate(ranked, 1):
        if e['pseudo_loss']:
            diag = '偶发异常致伪亏损反转（稳态正→账面负，严禁误杀）'
        elif e['structural_loss']:
            diag = '无异常之结构性稳态负贡献（低客单履约投流倒挂，须捆绑/提门槛）'
        elif e['abnormal_cny'] > 0:
            diag = '受偶发异常显著侵蚀但仍维持正贡献（须专项治理库龄/坏件/断货）'
        elif e['steady_ue_margin'] < 6.0:
            diag = '无异常低利警戒单元（稳态UE贡献率<6%）'
        else:
            diag = '稳态健康主力单元（无偶发异常扰动）'
        s4.append([
            idx, e['uid'], e['site'], e['sku'], e['name'], e['net_units'],
            e['net_price_cny'], e['steady_unit_vc'], e['abnormal_cny'],
            e['as_rep_unit_vc'], e['unit_distortion_cny'],
            f"{e['steady_vc_ratio']:.2f}%", f"{e['as_rep_vc_ratio']:.2f}%",
            f"+{e['ratio_distortion_pp']:.2f}pp",
            f"{e['steady_ue_margin']:.2f}%", f"{e['as_rep_ue_margin']:.2f}%", diag,
        ])
    write_table(wb, '双口径对比与畸变分析',
                f'20单元「常规稳态 Steady-State」vs「含偶发异常 As-Reported」双口径对比（按畸变pp降序）',
                ['畸变排名', '单元ID', '站点', 'SKU编码', '商品名称', '净销售件数',
                 '单均净售价(CNY)', '稳态单均可变(CNY)', '偶发异常总额(CNY)',
                 '含异常单均可变(CNY)', '单均畸变(元/单)',
                 '稳态可变成本率', '含异常可变成本率', 'UE畸变幅度(pp)',
                 '稳态UE贡献率', '含异常UE贡献率', '经营诊断与决策结论'],
                s4, [8, 8, 18, 10, 16, 10, 14, 14, 16, 16, 14, 14, 14, 14, 14, 14, 48])

    # Sheet 5: 偶发异常与固定费用剥离
    s5 = []
    for a in ABNORMAL_VOUCHERS:
        e = EVAL_MAP[a['uid']]
        s5.append([
            '偶发异常剥离', a['ab_id'], a['uid'], f"{a['site']} | {a['sku']}", a['ab_type'],
            a['cur'], a['amt_local'], a['fx'], a['amt_cny'],
            round(a['amt_cny'] / e['net_units'], 2),
            f"+{a['amt_cny']/e['net_rev_cny']*100:.2f}pp", a['reason'],
        ])
    s5.append([
        '偶发异常小计', 'AB-合计', f"{len({a['uid'] for a in ABNORMAL_VOUCHERS})}单元", f"{len(ABNORMAL_VOUCHERS)}笔偶发异常合计", '3类偶发异常汇总',
        'CNY折算', '-', '-', ALL_SUM['abnormal_cny'],
        ALL_SUM['unit_distortion_cny'], f"+{ALL_SUM['ratio_distortion_pp']:.2f}pp",
        f"空派溢价¥{ALL_SUM['ab_air_cny']:.2f} + 集中弃置销毁¥{ALL_SUM['ab_disp_cny']:.2f} + 超龄附加费¥{ALL_SUM['ab_aged_cny']:.2f}",
    ])
    for f in FIXED_EVAL:
        s5.append([
            '固定期间剔除', f['fid'], '-', f['entity'], f['cat'],
            f['cur'], f['amt'], f['fx'], f['amt_cny'], '-', '-', f['desc'],
        ])
    s5.append([
        '固定期间小计', 'FXD-合计', '全站点', f"{len(FIXED_EVAL)}笔固定费用合计", '4大类固定期间费用汇总',
        'CNY折算', '-', '-', FIXED_TOTAL_CNY, '-', f"占总账{FIXED_EXCL_RATE:.2f}%",
        f"远程薪酬¥{FIXED_BY_CAT['北美/欧洲远程办公室固定薪酬']:.2f} + ERP/SaaS¥{FIXED_BY_CAT['海外ERP与多站点SaaS订阅年费']:.2f} + 合规认证¥{FIXED_BY_CAT['商标与欧代/美代合规认证年费']:.2f} + 固定视频¥{FIXED_BY_CAT['固定视频创意制作费']:.2f}",
    ])
    write_table(wb, '偶发异常与固定费用剥离',
                f"偶发异常成本明细（AB-01~{len(ABNORMAL_VOUCHERS):02d}）与海外固定期间费用剔除清单（FXD-01~{len(FIXED_EVAL):02d}）",
                ['剥离类型', '凭证编号', '单元ID', '站点/对象', '费用/异常类别',
                 '币种', '原币金额', '汇率', '折算CNY', '单均影响(元/单)', '成本率影响', '发生原因与剥离依据'],
                s5, [14, 10, 8, 24, 28, 8, 12, 8, 14, 14, 14, 56])

    # Sheet 6: 经营判例与口径说明
    u04_raw = next(u for u in RAW_UNITS if u['uid'] == 'U04')
    u15_raw = next(u for u in RAW_UNITS if u['uid'] == 'U15')
    u15_ocean_base_usd = round(u15_raw['air_units'] * u15_raw['ocean_usd'], 2)
    u15_ocean_base_cny = round(u15_ocean_base_usd * FX_RATES['USD'], 2)
    s6 = [
        ['判例1｜伪亏损误杀纠偏（U04 AMZ-US SW-01）',
         f"U04防惊跳睡袋稳态单均可变¥{EVAL_MAP['U04']['steady_unit_vc']:.2f} vs 单均净售价¥{EVAL_MAP['U04']['net_price_cny']:.2f}，稳态UE边际贡献率+{EVAL_MAP['U04']['steady_ue_margin']:.2f}%（结构盈利）。但因叠加FBA 365天+超龄附加费${u04_raw['ab_aged']:,.0f}（¥{EVAL_MAP['U04']['ab_aged_cny']:,.2f}）与过季集中弃置销毁${u04_raw['ab_disp']:,.0f}（¥{EVAL_MAP['U04']['ab_disp_cny']:,.2f}），{EVAL_MAP['U04']['net_units']}净件承受¥{EVAL_MAP['U04']['abnormal_cny']:,.2f}异常冲击，单均畸变+¥{EVAL_MAP['U04']['unit_distortion_cny']:.2f}/单、成本率拉高+{EVAL_MAP['U04']['ratio_distortion_pp']:.2f}pp，账面UE贡献率反转为{EVAL_MAP['U04']['as_rep_ue_margin']:.2f}%。决策：不得停售误杀，改为季节性库龄红线预警与Q3提前清仓。"],
        ['判例2｜爆单空派加急致伪亏损（U15 TTS-US TK-Xmas）',
         f"U15圣诞主题积木黑五短视频爆单触发{u15_raw['air_units']:,}件应急空派，总空派溢价${EVAL_MAP['U15']['ab_air_usd']:,.0f}（¥{EVAL_MAP['U15']['ab_air_cny']:,.2f}）将稳态单均¥{EVAL_MAP['U15']['steady_unit_vc']:.2f}推高至含异常¥{EVAL_MAP['U15']['as_rep_unit_vc']:.2f}（+¥{EVAL_MAP['U15']['unit_distortion_cny']:.2f}/单、+{EVAL_MAP['U15']['ratio_distortion_pp']:.2f}pp），UE贡献率由+{EVAL_MAP['U15']['steady_ue_margin']:.2f}%翻负至{EVAL_MAP['U15']['as_rep_ue_margin']:.2f}%。按CBV-07将标准海运基数${u15_ocean_base_usd:,.0f}（¥{u15_ocean_base_cny:,.2f}）留存②常规头程，仅溢价部分隔离，证明其为供应链断货补救问题而非定价问题。"],
        ['判例3｜结构性稳态负贡献对照（U14 TTS-US FW-80）',
         f"U14婴儿湿巾80抽偶发异常=¥0.00（0.00pp畸变），但其稳态单均已达¥{EVAL_MAP['U14']['steady_unit_vc']:.2f}，远超单均净售价¥{EVAL_MAP['U14']['net_price_cny']:.2f}（稳态UE贡献率{EVAL_MAP['U14']['steady_ue_margin']:.2f}%，{EVAL_MAP['U14']['net_units']:,}件月亏¥{EVAL_MAP['U14']['steady_cny'] - EVAL_MAP['U14']['net_rev_cny']:,.2f}）。根因在于3PL尾程¥{EVAL_MAP['U14']['c5'] / EVAL_MAP['U14']['net_units']:.2f}/单（占净售价{EVAL_MAP['U14']['c5'] / EVAL_MAP['U14']['net_rev_cny'] * 100:.1f}%）+TikTok投流¥{EVAL_MAP['U14']['c7'] / EVAL_MAP['U14']['net_units']:.2f}/单导致低客单独立履约倒挂。决策：停止独立单包售卖，改为3连包/6连包组合装或凑单加购款。"],
        ['判例4｜应急空派半剥离 vs 全剥离纠偏（U01 / U09 / U15）',
         f"U01（AMZ-US BB-1000）、U09（AMZ-UK MB-300）、U15三单元合计空派{sum(u['air_units'] for u in RAW_UNITS):,}件，若错将全额空派运费（含海运基数）全部剔除，将低估②常规头程¥{sum(u['air_units'] * u['ocean_usd'] for u in RAW_UNITS) * FX_RATES['USD']:,.2f}。按CBV-07仅剥离加急溢价部分¥{ALL_SUM['ab_air_cny']:,.2f}，确保②类头程与全量发货件数匹配。"],
        ['判例5｜流转税剔除与退货货值防重算（DE/UK/MX & 耗材0回库）',
         f"德国19%/英国20%/墨西哥16%销售端代扣VAT/IVA合计¥{ALL_SUM['vat_withheld_cny']:.2f}及进口环节可抵扣VAT/IVA合计¥{ALL_SUM['import_vat_cny']:.2f}均不得计入营收或成本；①类仅按净销售件数归集退税净COGS（含9%/13%退税差），耗材/洗护/喂养类不可二次上架退货货值唯一归入⑧类退货折损，避免双重扣减。"],
        [f'判例6｜海外固定期间费用严格剔除（4大类¥{FIXED_TOTAL_CNY:,.2f}）',
         f"北美/欧洲/墨城远程办公室底薪¥{FIXED_BY_CAT['北美/欧洲远程办公室固定薪酬']:.2f}、海外ERP与SaaS年费摊销¥{FIXED_BY_CAT['海外ERP与多站点SaaS订阅年费']:.2f}、商标欧代美代合规认证¥{FIXED_BY_CAT['商标与欧代/美代合规认证年费']:.2f}、固定视频创意制作费¥{FIXED_BY_CAT['固定视频创意制作费']:.2f}合计¥{FIXED_TOTAL_CNY:.2f}，占跨境总账支出¥{TOTAL_LEDGER_CNY:.2f}的{FIXED_EXCL_RATE:.2f}%，已严格从可变成本池剔除。"],
        ['口径与数据血缘说明',
         '依据CBV-01~08规则：销售与退税采购←附件01；头程/关税/尾程/常规仓储/超龄销毁←附件02；效果广告与固定期间费用←附件03；佣金/结汇/退货折损/异常核对←附件04；全部分摊与隔离公式←附件05。'],
    ]
    write_table(wb, '经营判例与口径说明', '跨境可变经营成本核心判例与CBV-01~08数据血缘',
                ['判例/口径项', '分析结论、数值验证与经营决策'], s6, [34, 110])

    wb.save(os.path.join(DEL, '跨境可变经营成本归集与异常隔离台账.xlsx'))


def build_stats():
    pseudo_units = [e['uid'] for e in EVAL_UNITS if e['pseudo_loss']]
    struct_units = [e['uid'] for e in EVAL_UNITS if e['structural_loss']]
    ab_units = [e['uid'] for e in EVAL_UNITS if e['abnormal_cny'] > 0]
    ranked = sorted(EVAL_UNITS, key=lambda x: (-x['ratio_distortion_pp'], -x['unit_distortion_cny'], x['uid']))
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby跨境五站点多币种可变经营成本归集与偶发异常成本隔离',
        anchor_date=ANCHOR_DATE,
        period=PERIOD,
        fx_rates=FX_RATES,
        unit_count=len(EVAL_UNITS),
        site_count=len(SITE_ORDER),
        all_summary=ALL_SUM,
        site_summary=SITE_SUM,
        fixed_overhead=dict(
            total_cny=FIXED_TOTAL_CNY,
            by_category=FIXED_BY_CAT,
            total_ledger_cny=TOTAL_LEDGER_CNY,
            exclusion_rate_pct=FIXED_EXCL_RATE,
            items=[dict(fid=f['fid'], cat=f['cat'], cur=f['cur'], amt=f['amt'], amt_cny=f['amt_cny'])
                   for f in FIXED_EVAL],
        ),
        abnormal_summary=dict(
            voucher_count=len(ABNORMAL_VOUCHERS),
            affected_unit_count=len(ab_units),
            affected_units=ab_units,
            total_cny=ALL_SUM['abnormal_cny'],
            by_type=dict(
                aged_365_cny=ALL_SUM['ab_aged_cny'],
                disposal_bulk_cny=ALL_SUM['ab_disp_cny'],
                air_expedite_cny=ALL_SUM['ab_air_cny'],
            ),
            vouchers=ABNORMAL_VOUCHERS,
        ),
        pseudo_loss_units=pseudo_units,
        structural_loss_units=struct_units,
        top_distortion_ranking=[e['uid'] for e in ranked if e['abnormal_cny'] > 0],
        units={e['uid']: e for e in EVAL_UNITS},
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('ALL:', json.dumps(ALL_SUM, ensure_ascii=False))
    print('FIXED:', FIXED_TOTAL_CNY, 'LEDGER:', TOTAL_LEDGER_CNY, 'EXCL_RATE:', FIXED_EXCL_RATE)
    print('ABNORMAL:', stats['abnormal_summary']['by_type'], 'affected=', stats['abnormal_summary']['affected_units'])
    print('PSEUDO_LOSS:', stats['pseudo_loss_units'], 'STRUCTURAL_LOSS:', stats['structural_loss_units'])
    for e in EVAL_UNITS:
        if e['abnormal_cny'] > 0 or e['structural_loss']:
            print(e['uid'], e['site'], e['sku'],
                  'stU=', e['steady_unit_vc'], 'arU=', e['as_rep_unit_vc'],
                  'dist=', e['unit_distortion_cny'], f"+{e['ratio_distortion_pp']}pp",
                  'stUE=', f"{e['steady_ue_margin']}%", 'arUE=', f"{e['as_rep_ue_margin']}%")


if __name__ == '__main__':
    main()
