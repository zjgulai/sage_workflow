#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037455093387051 计算单笔订单贡献（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2025-11-16 复盘双11期间（11-08~11-15）国内五大渠道
# （天猫/京东/抖音/拼多多/小程序）24笔典型抽样订单的三级贡献毛利瀑布
# （CM1→CM2→CM3）、负贡献四大根因归因及两项止血政策仿真测算。纯 CNY 口径。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
from decimal import Decimal, ROUND_HALF_UP
import json
import math
import os
import sys

import openpyxl
from openpyxl.styles import PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037455093387051'
REVIEW_DATE = '2025-11-16'
SAMPLE_WINDOW = '2025-11-08 ~ 2025-11-15'
CURRENCY = 'CNY'

WARN_FILL = PatternFill('solid', fgColor='FCE4D6')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def write_table(wb, sheet_name, title, headers, rows, widths, freeze='A3'):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = freeze
    for row in ws.iter_rows(min_row=3):
        for c in row:
            if isinstance(c.value, float):
                c.number_format = '#,##0.00'
    return ws


# ============================================================
# 主档参数：SKU主数据 / 渠道费率 / 云仓与快递费率 / 达人专场
# ============================================================
# (品名, 品类, 采购COGS_CNY, 吊牌价_CNY, 单重_kg, 是否大件, 是否赠品)
SKU_MASTER = {
    'NB-DB01': ('纸尿裤日用NB', '消耗品', 34.00, 58.00, 0.90, '否', '否'),
    'NB-Pull': ('拉拉裤NB', '消耗品', 38.00, 68.00, 1.00, '否', '否'),
    'FW-80': ('婴儿湿巾80抽', '消耗品', 8.50, 15.00, 0.35, '否', '否'),
    'BF-150': ('防胀气奶瓶150ml', '喂养', 28.00, 59.00, 0.25, '否', '否'),
    'BF-250': ('防胀气奶瓶250ml', '喂养', 32.00, 69.00, 0.30, '否', '否'),
    'SC-250': ('吸管杯250ml', '喂养', 36.00, 79.00, 0.30, '否', '否'),
    'FM-02': ('辅食料理机', '喂养', 132.00, 239.00, 1.40, '否', '否'),
    'BS-4P': ('婴儿床品4件套', '家居', 118.00, 219.00, 1.10, '否', '否'),
    'MP-60': ('隔尿床笠60×80', '家居', 33.00, 69.00, 0.50, '否', '否'),
    'BS-300': ('婴儿洗发沐浴300ml', '洗护', 29.00, 55.00, 0.40, '否', '否'),
    'CM-50': ('护臀膏50ml', '洗护', 9.80, 39.00, 0.15, '否', '否'),
    'TK-100': ('早教积木100pcs', '玩具', 76.00, 149.00, 0.80, '否', '否'),
    'SW-60': ('婴儿感统球60cm', '玩具', 62.00, 119.00, 0.60, '否', '否'),
    'BB-1000': ('轻便婴儿车', '出行', 595.00, 799.00, 9.80, '是', '否'),
    'CS-200': ('提篮式安全座椅', '出行', 420.00, 599.00, 5.20, '是', '否'),
    'CM-90': ('护脊婴儿床垫90×190', '家居', 345.00, 499.00, 7.50, '是', '否'),
    'GIFT-WT10': ('便携湿巾10抽(赠)', '赠品', 2.20, 0.00, 0.05, '否', '是'),
    'GIFT-BIB': ('纯棉口水巾(赠)', '赠品', 3.50, 0.00, 0.05, '否', '是'),
    'GIFT-BAG': ('妈咪收纳袋(赠)', '赠品', 6.50, 0.00, 0.10, '否', '是'),
}

# 渠道费率：(佣金率, 支付费率, 运费险单均元, 逆向损毁分摊率, 首重1kg常规快递元)
CHANNEL_RATES = {
    '天猫': dict(comm=0.050, pay=0.006, ins=1.80, rev_rate=0.015, base_freight=5.00),
    '京东': dict(comm=0.060, pay=0.006, ins=1.60, rev_rate=0.012, base_freight=5.50),
    '抖音': dict(comm=0.050, pay=0.006, ins=2.20, rev_rate=0.025, base_freight=5.00),
    '拼多多': dict(comm=0.025, pay=0.006, ins=1.20, rev_rate=0.018, base_freight=4.20),
    '小程序': dict(comm=0.000, pay=0.006, ins=0.80, rev_rate=0.008, base_freight=5.00),
}

# 云仓包材档位
WAREHOUSE_TIERS = [
    ('轻量小件包', '非大件且发货净重<1.5kg', 0.15, 2.20, 1.30, 3.50),
    ('标准多件包', '非大件且1.5kg≤发货净重<5.0kg', 0.30, 3.00, 2.20, 5.20),
    ('大件重货包', '含大件SKU或发货净重≥5.0kg', 0.80, 6.50, 5.50, 12.00),
]

# 达人专场坑位与佣金台账
KOL_SESSIONS = {
    'KOL-01': dict(name='母婴育儿KOL小鹿妈', channel='抖音', rate=0.20, fixed_pit=12000.00, orders=600),
    'KOL-02': dict(name='测评博主柚子爸', channel='抖音', rate=0.18, fixed_pit=6000.00, orders=400),
    'KOL-03': dict(name='抖音主播乐乐甄选', channel='抖音', rate=0.25, fixed_pit=15000.00, orders=500),
}

# 止血政策参数（显式写入附件05 CM-07/08）
POLICY_FREE_SHIP_OLD = 39.00
POLICY_FREE_SHIP_NEW = 69.00
POLICY_A1_SPLIT = 48.00
POLICY_A1_FREIGHT = 8.00
POLICY_A2_SKU = 'CM-50'
POLICY_A2_PRICE = 29.00
POLICY_B2_FREIGHT_CAP = 20.00


# ============================================================
# 24笔双11典型抽样订单原始数据
# items: [(sku, qty_shipped, qty_returned, list_unit_price_override_or_None)]
# ============================================================
ORDERS = [
    # ---------- 根因1：低客单包邮履约穿透（O01~O05，其中O01~O04可由政策a修复/减亏，O05为仅退款全损特例） ----------
    dict(oid='O01', so='SO-2511-001', date='2025-11-08', ch='拼多多', mode='平台大促活动',
         prov='浙江', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=9.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=2.00, ad_ch='多多全站推广', ad_type='站内人群拉新', kol_id=None,
         items=[('FW-80', 3, 0, None), ('GIFT-WT10', 1, 0, None)],
         note='低价湿巾3包无门槛包邮，商家让利后实付¥36.00，续重2kg包邮穿底'),
    dict(oid='O02', so='SO-2511-002', date='2025-11-09', ch='抖音', mode='店铺自播',
         prov='江苏', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=16.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=3.00, ad_ch='巨量千川', ad_type='直播间随单加热', kol_id=None,
         items=[('NB-DB01', 1, 0, None), ('GIFT-WT10', 1, 0, None)],
         note='引流单包纸尿裤满39包邮实付¥42.00，2kg履约费+佣金击穿毛利'),
    dict(oid='O03', so='SO-2511-003', date='2025-11-10', ch='京东', mode='品牌官方店',
         prov='广东', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=12.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=4.00, ad_ch='京准通', ad_type='直投点击归因', kol_id=None,
         items=[('NB-Pull', 1, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='单包拉拉裤实付¥56.00跨过¥39包邮门槛，未达¥69经济保本线导致CM2穿底'),
    dict(oid='O04', so='SO-2511-004', date='2025-11-10', ch='天猫', mode='品牌官方店',
         prov='湖北', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=9.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=3.50, ad_ch='万相台无界', ad_type='直投点击归因', kol_id=None,
         items=[('NB-DB01', 1, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='单包纸尿裤实付¥49.00刚过¥39免邮线，赠品+2kg快递令CM2亏损'),
    dict(oid='O05', so='SO-2511-005', date='2025-11-11', ch='抖音', mode='店铺自播',
         prov='广东', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=11.00,
         buyer_freight=0.00, status='仅退款', refund_deduct=44.00, rev_actual_loss=0.00,
         ad_cost=6.00, ad_ch='巨量千川', ad_type='直投点击归因', kol_id=None,
         items=[('BS-300', 1, 0, None), ('GIFT-WT10', 1, 0, None)],
         note='低客单洗护已出库发货后买家仅退款全额退回¥44，货品与正向履约全损'),

    # ---------- 根因2：叠券折上折穿底（O06~O08，均实付≥¥69且同时使用跨店满减商家承担+店铺券） ----------
    dict(oid='O06', so='SO-2511-006', date='2025-11-11', ch='天猫', mode='平台大促活动',
         prov='上海', remote='否', plat_sub=15.00, merch_cross=35.00, shop_coupon=45.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=12.00, ad_ch='万相台无界', ad_type='直投点击归因', kol_id=None,
         items=[('FM-02', 1, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='辅食机叠加跨店满减与大额店铺券让利¥80（33.5%），击穿CM2'),
    dict(oid='O07', so='SO-2511-007', date='2025-11-11', ch='京东', mode='平台大促活动',
         prov='北京', remote='否', plat_sub=20.00, merch_cross=40.00, shop_coupon=65.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=10.00, ad_ch='京准通', ad_type='站内人群拉新', kol_id=None,
         items=[('BS-4P', 1, 0, None), ('MP-60', 1, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='床品组合叠加跨店满减+店铺券商家让利¥105（36.5%），直接穿底'),
    dict(oid='O08', so='SO-2511-008', date='2025-11-12', ch='抖音', mode='店铺自播',
         prov='江苏', remote='否', plat_sub=18.00, merch_cross=42.00, shop_coupon=72.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=14.00, ad_ch='巨量千川', ad_type='直播间随单加热', kol_id=None,
         items=[('TK-100', 2, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='积木2件叠加跨店立减+直播间店铺券商家让利¥114（38.3%），CM2转负'),

    # ---------- 根因3：偏远地区/大件超重续重失控（O09~O11） ----------
    dict(oid='O09', so='SO-2511-009', date='2025-11-11', ch='天猫', mode='品牌官方店',
         prov='新疆', remote='是', plat_sub=20.00, merch_cross=70.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=18.00, ad_ch='万相台无界', ad_type='直投点击归因', kol_id=None,
         items=[('BB-1000', 1, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='发往新疆11kg轻便婴儿车偏远+大件快递费高达¥116，单单失血'),
    dict(oid='O10', so='SO-2511-010', date='2025-11-12', ch='京东', mode='品牌官方店',
         prov='青海', remote='是', plat_sub=10.00, merch_cross=36.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=8.00, ad_ch='京准通', ad_type='站内人群拉新', kol_id=None,
         items=[('NB-Pull', 4, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='发往青海4包拉拉裤净重达5kg计费重，偏远续重+超重附加费¥68吞噬毛利'),
    dict(oid='O11', so='SO-2511-011', date='2025-11-13', ch='拼多多', mode='平台大促活动',
         prov='四川', remote='否', plat_sub=10.00, merch_cross=90.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=3.00, ad_ch='多多全站推广', ad_type='直投点击归因', kol_id=None,
         items=[('CM-90', 1, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='非偏远四川大件护脊床垫9kg计费重，常规续重+大件附加¥32.20压垮CM2'),

    # ---------- 根因4：高佣金+高投流倒挂（O12~O15，CM2>0 但 CM3<0） ----------
    dict(oid='O12', so='SO-2511-012', date='2025-11-11', ch='抖音', mode='达人专场',
         prov='浙江', remote='否', plat_sub=10.00, merch_cross=30.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=24.00, ad_ch='巨量千川', ad_type='达人直播加热', kol_id='KOL-03',
         items=[('FM-02', 1, 0, None), ('SC-250', 1, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='高毛利喂养组CM2为+76.77元，但25%达佣+¥30坑位分摊+¥24投流致CM3倒挂'),
    dict(oid='O13', so='SO-2511-013', date='2025-11-12', ch='抖音', mode='达人专场',
         prov='广东', remote='否', plat_sub=0.00, merch_cross=24.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=18.00, ad_ch='巨量千川', ad_type='达人直播加热', kol_id='KOL-01',
         items=[('BS-4P', 1, 0, None), ('BS-300', 1, 0, None), ('GIFT-WT10', 1, 0, None)],
         note='20%纯佣+¥20坑位分摊+¥18千川投流合计¥88超出CM2(+66.15)'),
    dict(oid='O14', so='SO-2511-014', date='2025-11-13', ch='天猫', mode='品牌官方店',
         prov='江苏', remote='否', plat_sub=0.00, merch_cross=20.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=82.00, ad_ch='万相台无界', ad_type='直投点击归因', kol_id=None,
         items=[('TK-100', 1, 0, None), ('SC-250', 1, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='无达人分佣但站内直通车高竞价投流¥82/单，直接吃光+65.43元CM2'),
    dict(oid='O15', so='SO-2511-015', date='2025-11-14', ch='京东', mode='品牌官方店',
         prov='浙江', remote='否', plat_sub=0.00, merch_cross=39.00, shop_coupon=0.00,
         buyer_freight=0.00, status='部分退货', refund_deduct=60.00, rev_actual_loss=14.00,
         ad_cost=58.00, ad_ch='京准通', ad_type='直投点击归因', kol_id=None,
         items=[('BF-250', 1, 1, None), ('SC-250', 1, 0, None), ('TK-100', 1, 0, None), ('GIFT-WT10', 1, 0, None)],
         note='3件发1件退货（退BF-250扣减¥60），逆向整新¥14+不可退投流¥58导致CM3倒挂'),

    # ---------- 正向贡献标杆单（O16~O24，9单，CM2>0 且 CM3>0） ----------
    dict(oid='O16', so='SO-2511-016', date='2025-11-08', ch='小程序', mode='私域复购',
         prov='浙江', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=20.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=0.00, ad_ch='无投流', ad_type='自然复购无投流', kol_id=None,
         items=[('NB-Pull', 2, 0, None), ('FW-80', 2, 0, None), ('CM-50', 2, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='小程序老客多件连带囤货，零投流零佣金仅0.6%支付费，CM3高贡献标杆'),
    dict(oid='O17', so='SO-2511-017', date='2025-11-09', ch='小程序', mode='私域复购',
         prov='上海', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=15.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=5.00, ad_ch='微信朋友圈', ad_type='站内人群拉新', kol_id=None,
         items=[('FM-02', 1, 0, None), ('BF-250', 1, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='私域高客单喂养套装，极低费率+低投流撬动高单笔净贡献'),
    dict(oid='O18', so='SO-2511-018', date='2025-11-10', ch='小程序', mode='私域复购',
         prov='广东', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=18.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=0.00, ad_ch='无投流', ad_type='自然复购无投流', kol_id=None,
         items=[('BS-4P', 1, 0, None), ('BS-300', 1, 0, None), ('CM-50', 1, 0, None), ('GIFT-WT10', 1, 0, None)],
         note='私域洗护+床品多件复购，单笔CM3超¥100'),
    dict(oid='O19', so='SO-2511-019', date='2025-11-11', ch='小程序', mode='私域复购',
         prov='江苏', remote='否', plat_sub=0.00, merch_cross=0.00, shop_coupon=10.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=4.00, ad_ch='微信朋友圈', ad_type='站内人群拉新', kol_id=None,
         items=[('TK-100', 1, 0, None), ('SW-60', 1, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='私域玩具组合自然转化，高毛利低履约正贡献标杆'),
    dict(oid='O20', so='SO-2511-020', date='2025-11-11', ch='天猫', mode='品牌官方店',
         prov='江苏', remote='否', plat_sub=20.00, merch_cross=25.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=18.00, ad_ch='万相台无界', ad_type='直投点击归因', kol_id=None,
         items=[('FM-02', 1, 0, None), ('BF-250', 1, 0, None), ('SC-250', 1, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='天猫喂养3件套，合理投流+无叠券失控，有效稀释单均履约'),
    dict(oid='O21', so='SO-2511-021', date='2025-11-12', ch='京东', mode='品牌官方店',
         prov='上海', remote='否', plat_sub=15.00, merch_cross=20.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=16.00, ad_ch='京准通', ad_type='直投点击归因', kol_id=None,
         items=[('BS-4P', 1, 0, None), ('MP-60', 1, 0, None), ('CM-50', 1, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='京东家居+洗护连带3件套，单笔净贡献稳健'),
    dict(oid='O22', so='SO-2511-022', date='2025-11-13', ch='抖音', mode='达人专场',
         prov='广东', remote='否', plat_sub=10.00, merch_cross=20.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=15.00, ad_ch='巨量千川', ad_type='达人直播加热', kol_id='KOL-02',
         items=[('FM-02', 1, 0, None), ('TK-100', 1, 0, None), ('CM-50', 1, 0, None), ('GIFT-BAG', 1, 0, None)],
         note='达人高客单3件套正向标杆（18%佣金+¥15坑位分摊），证明多件连带可跑正达播CM3'),
    dict(oid='O23', so='SO-2511-023', date='2025-11-14', ch='拼多多', mode='品牌官方店',
         prov='浙江', remote='否', plat_sub=18.00, merch_cross=15.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=8.00, ad_ch='多多全站推广', ad_type='站内人群拉新', kol_id=None,
         items=[('NB-Pull', 2, 0, None), ('FW-80', 2, 0, None), ('BF-250', 1, 0, None), ('GIFT-WT10', 1, 0, None)],
         note='拼多多多件耗材+喂养组合单，平台补贴回补+极低佣金支撑正贡献'),
    dict(oid='O24', so='SO-2511-024', date='2025-11-15', ch='抖音', mode='店铺自播',
         prov='北京', remote='否', plat_sub=12.00, merch_cross=22.00, shop_coupon=0.00,
         buyer_freight=0.00, status='正常签收', refund_deduct=0.00, rev_actual_loss=0.00,
         ad_cost=14.00, ad_ch='巨量千川', ad_type='直播间随单加热', kol_id=None,
         items=[('SW-60', 1, 0, None), ('TK-100', 1, 0, None), ('CM-50', 1, 0, None), ('GIFT-BIB', 1, 0, None)],
         note='抖音自播玩具+洗护高毛利连带组合，CM2与CM3均稳健为正'),
]


# ============================================================
# 计算引擎：严格按附件05 CM-01~08 从底层明细重算全部数值
# ============================================================
def compute_fulfillment(items, ch, remote, rev_actual_loss):
    """按商品发货明细与附件03费率计算云仓包材、包裹重量与快递费。"""
    has_big = any(SKU_MASTER[sku][5] == '是' for sku, q_ship, _, _ in items if q_ship > 0)
    net_wt = sum(SKU_MASTER[sku][4] * q_ship for sku, q_ship, _, _ in items)
    if has_big or net_wt >= 5.0:
        tier_name, _, pack_wt, op_fee, mat_fee, wh_fee = WAREHOUSE_TIERS[2]
    elif net_wt >= 1.5:
        tier_name, _, pack_wt, op_fee, mat_fee, wh_fee = WAREHOUSE_TIERS[1]
    else:
        tier_name, _, pack_wt, op_fee, mat_fee, wh_fee = WAREHOUSE_TIERS[0]
    gross_wt = r2(net_wt + pack_wt)
    bill_wt = max(1, math.ceil(gross_wt))
    extra_kg = max(0, bill_wt - 1)

    if remote == '是':
        base_f = 18.00
        cont_f = r2(extra_kg * 8.00)
        oversize_f = 18.00 if (has_big or bill_wt >= 5) else 0.00
    else:
        base_f = CHANNEL_RATES[ch]['base_freight']
        cont_f = r2(extra_kg * 2.00)
        oversize_f = 12.00 if (has_big or bill_wt >= 5) else 0.00
    freight_total = r2(base_f + cont_f + oversize_f)
    return dict(
        has_big=has_big, net_wt=r2(net_wt), tier=tier_name, pack_wt=pack_wt,
        gross_wt=gross_wt, bill_wt=bill_wt, wh_op=op_fee, wh_mat=mat_fee, wh_fee=wh_fee,
        base_f=base_f, cont_f=cont_f, oversize_f=oversize_f, freight_total=freight_total,
        rev_actual_loss=r2(rev_actual_loss),
    )


def evaluate_order(o):
    items = o['items']
    list_total = r2(sum(
        (p_ovr if p_ovr is not None else SKU_MASTER[sku][3]) * q_ship
        for sku, q_ship, _, p_ovr in items if SKU_MASTER[sku][6] == '否'
    ))
    buyer_goods_paid = r2(list_total - o['plat_sub'] - o['merch_cross'] - o['shop_coupon'])
    assert buyer_goods_paid >= 0, f"{o['oid']} negative buyer_goods_paid"

    # CM-01 有效净收入还原
    eff_plat_sub = 0.00 if o['status'] in ('仅退款', '全额退货') else o['plat_sub']
    eff_goods_rev = r2(buyer_goods_paid + eff_plat_sub - o['refund_deduct'])
    eff_net_rev = r2(eff_goods_rev + o['buyer_freight'])

    # CM-02 货品COGS与随单赠品成本
    goods_cogs = r2(sum(
        SKU_MASTER[sku][2] * (q_ship - q_ret)
        for sku, q_ship, q_ret, _ in items if SKU_MASTER[sku][6] == '否'
    ))
    gift_cost = r2(sum(
        SKU_MASTER[sku][2] * q_ship
        for sku, q_ship, _, _ in items if SKU_MASTER[sku][6] == '是'
    ))
    cm1 = r2(eff_net_rev - goods_cogs - gift_cost)

    # CM-03 履约后贡献毛利
    cr = CHANNEL_RATES[o['ch']]
    comm_pay_fee = r2(eff_goods_rev * (cr['comm'] + cr['pay']))
    fulf = compute_fulfillment(items, o['ch'], o['remote'], o['rev_actual_loss'])
    ins_rev_fee = r2(cr['ins'] + eff_goods_rev * cr['rev_rate'] + o['rev_actual_loss'])
    cm2 = r2(cm1 - comm_pay_fee - fulf['wh_fee'] - fulf['freight_total'] - ins_rev_fee)

    # CM-04 广告达佣后净贡献毛利
    kol_comm = 0.00
    kol_pit = 0.00
    if o['kol_id']:
        ks = KOL_SESSIONS[o['kol_id']]
        kol_comm = r2(eff_goods_rev * ks['rate'])
        kol_pit = r2(ks['fixed_pit'] / ks['orders'])
    kol_total = r2(kol_comm + kol_pit)
    cm3 = r2(cm2 - o['ad_cost'] - kol_total)

    # CM-05 盈亏分级与四大根因判定
    if cm2 < 0:
        pnl_tier = '严重失血单(CM2<0)'
    elif cm3 < 0:
        pnl_tier = '营销倒挂单(CM2≥0但CM3<0)'
    else:
        pnl_tier = '正向贡献标杆单(CM3≥0)'

    merch_disc_rate = (o['merch_cross'] + o['shop_coupon']) / list_total if list_total else 0.0
    if cm3 >= 0:
        root_cause = '正向标杆(无亏损)'
    elif cm2 < 0 and o['merch_cross'] > 0 and o['shop_coupon'] > 0 and merch_disc_rate >= 0.25:
        root_cause = '叠券折上折穿底'
    elif cm2 < 0 and (o['remote'] == '是' or fulf['bill_wt'] >= 5) and fulf['freight_total'] >= 28.0:
        root_cause = '偏远地区/大件超重续重失控'
    elif cm2 < 0 and list_total < 69.0 and o['remote'] == '否':
        root_cause = '低客单包邮履约穿透'
    else:
        root_cause = '高佣金+高投流倒挂'

    return dict(
        oid=o['oid'], so=o['so'], date=o['date'], ch=o['ch'], mode=o['mode'],
         prov=o['prov'], remote=o['remote'], status=o['status'],
        list_total=list_total, plat_sub=o['plat_sub'], eff_plat_sub=eff_plat_sub,
        merch_cross=o['merch_cross'], shop_coupon=o['shop_coupon'],
        merch_disc_rate=r2(merch_disc_rate * 100),
        buyer_goods_paid=buyer_goods_paid, buyer_freight=o['buyer_freight'],
        refund_deduct=o['refund_deduct'], eff_goods_rev=eff_goods_rev, eff_net_rev=eff_net_rev,
        goods_cogs=goods_cogs, gift_cost=gift_cost, cm1=cm1,
        comm_pay_fee=comm_pay_fee, wh_fee=fulf['wh_fee'], freight_total=fulf['freight_total'],
        ins_rev_fee=ins_rev_fee, cm2=cm2,
        ad_cost=o['ad_cost'], kol_comm=kol_comm, kol_pit=kol_pit, kol_total=kol_total,
        cm3=cm3, pnl_tier=pnl_tier, root_cause=root_cause,
        fulf=fulf, note=o['note'],
    )


def simulate_order(o, base, apply_a=True, apply_b=True):
    """按CM-07/08顺序仿真：先政策b（叠券熔断+偏远超重封顶），再政策a（免邮门槛¥69）。"""
    items = list(o['items'])
    shop_coupon = o['shop_coupon']
    buyer_freight = o['buyer_freight']
    rules_hit = []

    # 政策(b)-1：取消店铺券与跨店满减叠加
    if apply_b and o['merch_cross'] > 0 and o['shop_coupon'] > 0:
        shop_coupon = 0.00
        rules_hit.append('B1叠券熔断')

    list_total = base['list_total']
    buyer_goods_paid = r2(list_total - o['plat_sub'] - o['merch_cross'] - shop_coupon)
    eff_plat_sub = base['eff_plat_sub']
    eff_goods_rev = r2(buyer_goods_paid + eff_plat_sub - o['refund_deduct'])
    goods_cogs = base['goods_cogs']
    gift_cost = base['gift_cost']

    # 政策(a)：免邮门槛由¥39提至¥69（仅针对正常签收且改造前买家未付运费且商品实付<¥69的订单）
    if apply_a and o['status'] == '正常签收' and buyer_freight == 0.00 and buyer_goods_paid < POLICY_FREE_SHIP_NEW:
        if buyer_goods_paid < POLICY_A1_SPLIT:
            buyer_freight = POLICY_A1_FREIGHT
            rules_hit.append('A1加收¥8运费')
        else:
            # 触发凑单增量：加购1件 CM-50（凑单价¥29.00，COGS ¥9.80）
            items = items + [(POLICY_A2_SKU, 1, 0, POLICY_A2_PRICE)]
            buyer_goods_paid = r2(buyer_goods_paid + POLICY_A2_PRICE)
            eff_goods_rev = r2(eff_goods_rev + POLICY_A2_PRICE)
            goods_cogs = r2(goods_cogs + SKU_MASTER[POLICY_A2_SKU][2])
            rules_hit.append('A2凑单CM-50(+¥29)')

    eff_net_rev = r2(eff_goods_rev + buyer_freight)
    cm1 = r2(eff_net_rev - goods_cogs - gift_cost)

    cr = CHANNEL_RATES[o['ch']]
    comm_pay_fee = r2(eff_goods_rev * (cr['comm'] + cr['pay']))
    fulf = compute_fulfillment(items, o['ch'], o['remote'], o['rev_actual_loss'])
    freight_total = fulf['freight_total']

    # 政策(b)-2：偏远/大件超重快递总费封顶¥20.00
    if apply_b and (o['remote'] == '是' or fulf['has_big'] or fulf['bill_wt'] >= 5) and freight_total > POLICY_B2_FREIGHT_CAP:
        freight_total = POLICY_B2_FREIGHT_CAP
        rules_hit.append('B2偏远超重封顶¥20')

    ins_rev_fee = r2(cr['ins'] + eff_goods_rev * cr['rev_rate'] + o['rev_actual_loss'])
    cm2 = r2(cm1 - comm_pay_fee - fulf['wh_fee'] - freight_total - ins_rev_fee)

    kol_comm = r2(eff_goods_rev * KOL_SESSIONS[o['kol_id']]['rate']) if o['kol_id'] else 0.00
    kol_pit = base['kol_pit']
    kol_total = r2(kol_comm + kol_pit)
    cm3 = r2(cm2 - o['ad_cost'] - kol_total)

    if cm2 < 0:
        pnl_tier = '严重失血单(CM2<0)'
    elif cm3 < 0:
        pnl_tier = '营销倒挂单(CM2≥0但CM3<0)'
    else:
        pnl_tier = '正向贡献标杆单(CM3≥0)'

    return dict(
        eff_goods_rev=eff_goods_rev, eff_net_rev=eff_net_rev, goods_cogs=goods_cogs,
        cm1=cm1, comm_pay_fee=comm_pay_fee, wh_fee=fulf['wh_fee'],
        freight_total=freight_total, ins_rev_fee=ins_rev_fee, cm2=cm2,
        kol_total=kol_total, cm3=cm3, pnl_tier=pnl_tier,
        rules='+'.join(rules_hit) if rules_hit else '未触发',
        cm2_delta=r2(cm2 - base['cm2']), cm3_delta=r2(cm3 - base['cm3']),
    )


BASE = {o['oid']: evaluate_order(o) for o in ORDERS}
SIM_A = {o['oid']: simulate_order(o, BASE[o['oid']], apply_a=True, apply_b=False) for o in ORDERS}
SIM_B = {o['oid']: simulate_order(o, BASE[o['oid']], apply_a=False, apply_b=True) for o in ORDERS}
SIM_AB = {o['oid']: simulate_order(o, BASE[o['oid']], apply_a=True, apply_b=True) for o in ORDERS}


# ============================================================
# 生成5份附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 双11抽样订单交易与补贴明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = []
    for o in ORDERS:
        b = BASE[o['oid']]
        summary = ' + '.join(
            f"{SKU_MASTER[sku][0]}×{q}" for sku, q, _, _ in o['items'] if SKU_MASTER[sku][6] == '否'
        )
        m_rows.append([
            o['oid'], o['so'], o['date'], o['ch'], o['mode'], o['prov'], o['remote'],
            b['list_total'], o['plat_sub'], o['merch_cross'], o['shop_coupon'],
            b['buyer_goods_paid'], o['buyer_freight'], o['status'], o['refund_deduct'],
            summary, o['note']
        ])
    write_table(wb, '抽样订单主表', f'双11抽样订单交易与补贴主表（{SAMPLE_WINDOW}，24单，CNY）',
                ['订单标记', '订单号', '下单日期', '销售渠道', '成交模式', '收货省份', '是否偏远',
                 '商品标价总额(元)', '跨店满减-平台出资(元)', '跨店满减-商家承担(元)',
                 '店铺优惠券让利(元)', '买家实付货款(元)', '买家另付运费(元)', '售后状态',
                 '退款扣减金额(元)', '主品明细摘要', '抽样特征说明'],
                m_rows, [8, 14, 12, 10, 14, 10, 10, 16, 18, 18, 16, 16, 16, 12, 16, 30, 44])

    item_rows = []
    for o in ORDERS:
        for idx, (sku, q_ship, q_ret, p_ovr) in enumerate(o['items'], 1):
            m = SKU_MASTER[sku]
            p_unit = p_ovr if p_ovr is not None else m[3]
            item_rows.append([
                o['oid'], o['so'], idx, '随单赠品' if m[6] == '是' else '主销商品',
                sku, m[0], m[1], q_ship, q_ret, q_ship - q_ret, p_unit, m[4], m[5]
            ])
    write_table(wb, '订单商品与赠品明细', '24笔订单商品及随单赠品发退明细（关联附件02取COGS）',
                ['订单标记', '订单号', '行号', '行类型', 'SKU编码', '商品名称', '品类',
                 '发出数量', '退货数量', '净留存数量', '标价单价(元)', '单件重量(kg)', '是否大件'],
                item_rows, [8, 14, 6, 12, 12, 22, 10, 10, 10, 10, 12, 12, 10])

    write_table(wb, '口径说明', '订单交易与补贴归属口径',
                ['字段/项目', '口径说明'], [
                    ['买家实付货款', '商品标价总额 - 跨店满减(平台出资) - 跨店满减(商家承担) - 店铺优惠券让利'],
                    ['跨店满减补贴归属', '平台出资部分为平台回补收入（正常/部分退保留，仅退款/全额退冲回为0）；商家承担部分直接扣减成交价'],
                    ['退款扣减金额', '仅退款/部分退货对买家实付货款的扣减额；其中仅退款全额退回后有效商品净收入归0'],
                    ['部分退货处理', 'O15发3退1（退BF-250），扣减其对应货款¥60并冲回其COGS，逆向拆包整新实损归入CM2'],
                    ['纯CNY口径', '抽样订单均为国内五大渠道，全部金额以人民币CNY结算，无汇率折算'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件01_双11抽样订单交易与补贴明细.xlsx'))

    # ---------- 附件02 商品成本与渠道费率主档 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sku_rows = [
        [sku, v[0], v[1], v[2], v[3], v[4], v[5], v[6],
         'Policy A2指定凑单品（凑单活动价¥29.00）' if sku == 'CM-50' else '—']
        for sku, v in SKU_MASTER.items()
    ]
    write_table(wb, 'SKU成本与重量主档', '棉朵BloomBaby国内在售SKU采购成本（COGS）与物理规格主档（CNY）',
                ['SKU编码', '商品名称', '品类', '单件采购COGS(元)', '吊牌零售价(元)',
                 '单件重量(kg)', '是否大件(≥3kg)', '是否随单赠品', '备注'],
                sku_rows, [12, 22, 10, 16, 14, 12, 14, 14, 36])

    ch_rows = [
        [ch, f"{v['comm']*100:.1f}%", f"{v['pay']*100:.1f}%", f"{(v['comm']+v['pay'])*100:.1f}%",
         '有效商品净收入(不含买家运费)', v['ins'], f"{v['rev_rate']*100:.1f}%", v['base_freight']]
        for ch, v in CHANNEL_RATES.items()
    ]
    write_table(wb, '渠道交易佣金与支付费率', '五大国内渠道佣金、支付费、运费险及逆向分摊率',
                ['销售渠道', '平台佣金率', '支付通道费率', '合计交易费率', '计费基数口径',
                 '运费险单均保费(元)', '逆向损毁分摊率', '常规首重1kg快递(元)'],
                ch_rows, [12, 12, 14, 14, 28, 18, 16, 20])

    write_table(wb, '口径说明', '商品COGS与渠道交易费率口径',
                ['项目', '说明'], [
                    ['采购COGS口径', '含税到仓采购成本（CNY）；主销品按净留存数量计提，随单赠品按发出数量全额计提'],
                    ['交易佣金与支付费', '按有效商品净收入×(平台佣金率+支付通道费率)计算；买家另付运费不计提佣金'],
                    ['运费险与逆向分摊', '单笔=渠道运费险单均保费 + 有效商品净收入×渠道逆向损毁分摊率 + 实际退货专项整新损耗'],
                    ['凑单包SKU设定', 'CM-50护臀膏50ml作为政策(a)凑单加购SKU，活动凑单价¥29.00，COGS ¥9.80，重0.15kg'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件02_商品成本与渠道费率主档.xlsx'))

    # ---------- 附件03 履约物流与云仓包材账单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    wh_rows = [[t[0], t[1], t[2], t[3], t[4], t[5]] for t in WAREHOUSE_TIERS]
    write_table(wb, '云仓包材与操作费率表', '云仓出库操作及包材费档位表（CNY）',
                ['包材档位', '判定条件', '包材重量(kg)', '出库操作费(元)', '包材耗材费(元)', '合计操作包材费(元)'],
                wh_rows, [14, 34, 14, 14, 14, 18])

    fr_rows = [
        ['常规非偏远', '拼多多', '4.20（首重≤1kg）', '2.00/kg（向上取整）', '12.00/单（含大件SKU或计费重≥5kg）'],
        ['常规非偏远', '天猫/抖音/小程序', '5.00（首重≤1kg）', '2.00/kg（向上取整）', '12.00/单（含大件SKU或计费重≥5kg）'],
        ['常规非偏远', '京东', '5.50（首重≤1kg）', '2.00/kg（向上取整）', '12.00/单（含大件SKU或计费重≥5kg）'],
        ['偏远地区(新/藏/青/蒙/甘/宁)', '全渠道统一协议', '18.00（首重≤1kg）', '8.00/kg（向上取整）', '18.00/单（含大件SKU或计费重≥5kg）'],
    ]
    write_table(wb, '快递与偏远大件费率表', '快递首续重及偏远/大件附加费率协议（CNY）',
                ['区域类型', '适用渠道', '首重快递费(元)', '超1kg续重费率(元)', '大件超重附加费(元)'],
                fr_rows, [26, 20, 20, 22, 34])

    bill_rows = []
    for o in ORDERS:
        b = BASE[o['oid']]
        f = b['fulf']
        bill_rows.append([
            o['oid'], o['so'], o['ch'], o['prov'], o['remote'],
            '是' if f['has_big'] else '否', f['net_wt'], f['tier'], f['pack_wt'],
            f['gross_wt'], f['bill_wt'], f['wh_fee'], f['base_f'], f['cont_f'],
            f['oversize_f'], f['freight_total'], f['rev_actual_loss']
        ])
    write_table(wb, '24单履约物流与逆向实绩明细', '24笔抽样订单实际履约计费明细（可直接复算）',
                ['订单标记', '订单号', '渠道', '省份', '是否偏远', '是否含大件',
                 '发出净重(kg)', '包材档位', '包材重(kg)', '发货总重(kg)', '计费重量(kg)',
                 '云仓操作包材费(元)', '首重快递费(元)', '续重加价(元)', '偏远/大件附加(元)',
                 '快递总费用(元)', '退货专项逆向实损(元)'],
                bill_rows, [8, 14, 10, 8, 10, 10, 12, 12, 10, 12, 12, 16, 14, 12, 16, 14, 18])
    wb.save(os.path.join(ATT, '附件03_履约物流与云仓包材账单.xlsx'))

    # ---------- 附件04 广告投流与达人分佣归因明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ad_rows = [[o['oid'], o['so'], o['ch'], o['ad_ch'], o['ad_type'], o['ad_cost'], o['note']] for o in ORDERS]
    write_table(wb, '随单广告投流归因明细', '24笔订单随单归因付费广告投流明细（CNY）',
                ['订单标记', '订单号', '渠道', '主归因投放平台', '归因类型', '随单归因投流广告费(元)', '备注'],
                ad_rows, [8, 14, 10, 16, 16, 20, 48])

    kol_pool_rows = [
        [kid, v['name'], v['channel'], f"{v['rate']*100:.0f}%", '有效商品净收入',
         v['fixed_pit'], v['orders'], r2(v['fixed_pit'] / v['orders'])]
        for kid, v in KOL_SESSIONS.items()
    ]
    write_table(wb, '达人专场坑位与佣金台账', '双11合作达人专场纯佣金率及固定坑位单均分摊计算表',
                ['达人场次ID', '达人昵称', '合作渠道', '纯佣金率', '佣金结算基数',
                 '固定坑位费总额(元)', '该场次核销总订单数(单)', '单均坑位费分摊(元)'],
                kol_pool_rows, [12, 22, 10, 10, 16, 18, 22, 18])

    kol_ord_rows = []
    for o in ORDERS:
        b = BASE[o['oid']]
        if o['kol_id']:
            ks = KOL_SESSIONS[o['kol_id']]
            kol_ord_rows.append([
                o['oid'], o['so'], '是', o['kol_id'], ks['name'],
                f"{ks['rate']*100:.0f}%", b['kol_comm'], b['kol_pit'], b['kol_total']
            ])
        else:
            kol_ord_rows.append([o['oid'], o['so'], '否', '无', '—', '0%', 0.00, 0.00, 0.00])
    write_table(wb, '订单达人归因明细', '24笔订单达人带货归因及分佣明细（含坑位单均分摊）',
                ['订单标记', '订单号', '是否达人带货', '达人场次ID', '达人昵称',
                 '纯佣金率', '达人纯佣金(元)', '单均坑位分摊(元)', '达人分佣合计(元)'],
                kol_ord_rows, [8, 14, 14, 12, 22, 10, 14, 16, 16])
    wb.save(os.path.join(ATT, '附件04_广告投流与达人分佣归因明细.xlsx'))

    # ---------- 附件05 单笔贡献核算规则与止血仿真口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['CM-01', '有效净收入还原规则',
         '买家实付货款=商品标价总额-跨店满减(平台出资)-跨店满减(商家承担)-店铺优惠券让利；平台出资补贴正常签收回补收入，仅退款/全额退货冲回为0；有效商品净收入=买家实付货款+有效平台补贴回补-退款扣减金额；单笔有效净收入=有效商品净收入+买家另付运费。',
         '区分平台补贴回补与商家让利，避免收入错算'],
        ['CM-02', 'CM1商品贡献毛利口径',
         'CM1 = 单笔有效净收入 - 货品COGS - 随单赠品成本。其中正常签收及已发货仅退款单按实际发出主品数量×附件02采购COGS计提；部分退货单(O15)仅保留净留存未退件COGS，随单赠品按发出全额计提。',
         '反映商品与赠品直接毛利空间'],
        ['CM-03', 'CM2履约后贡献毛利口径',
         'CM2 = CM1 - 平台交易佣金与支付费 - 云仓出库操作及包材费 - 基础快递及偏远/大件续重加价 - 运费险与逆向退货损毁分摊。平台佣金与支付费按有效商品净收入×渠道合计费率计提（买家运费不计佣金）；运费险与逆向分摊=渠道单均运费险+有效商品净收入×逆向损毁分摊率+退货专项整新实损。',
         '衡量履约交付后单笔是否产生正毛利'],
        ['CM-04', 'CM3广告达佣后净贡献口径',
         'CM3 = CM2 - 随单归因投流广告费 - 达人带货分佣（含固定坑位单均分摊）。达人分佣=有效商品净收入×纯佣金率+(固定坑位费总额÷该场次核销总订单数)；非达人订单均为0。',
         '单笔订单真实可变净贡献底线'],
        ['CM-05', '负贡献分级与四大根因判定',
         '亏损分级：CM2<0为严重失血单；CM2≥0且CM3<0为营销倒挂单；CM3≥0为正向贡献标杆单。四大根因互斥判定顺序：(1)CM2<0且同时使用商家跨店满减>0与店铺券>0且商家总让利率≥25%→叠券折上折穿底；(2)CM2<0且(偏远=是或计费重≥5kg)且快递总费≥¥28→偏远地区/大件超重续重失控；(3)CM2<0且标价<¥69非偏远→低客单包邮履约穿透；(4)CM2≥0且CM3<0→高佣金+高投流倒挂。',
         '唯一互斥归因，杜绝交叉歧义'],
        ['CM-06', '固变成本边界与剔除口径',
         '单笔贡献模型严格剔除品牌总部研发、行政管理、仓储固定月租及全职客服运营底薪等期间固定费用；仅将可直接随单归因或具备明确核销单量分母的达人专场坑位费按单均分摊计入CM3。',
         '与月度账目固变拆分形成严谨边界'],
        ['CM-07', '止血政策(a)：免邮门槛¥39→¥69仿真',
         '取消低客单无门槛包邮特例，免邮门槛由¥39提至¥69。仅对正常签收、改造前买家运费为0且(政策b后)买家实付货款<¥69的订单触发：(A1)实付<¥48.00的单价敏感引流单，加收¥8.00买家运费（直接计入有效净收入，不计佣金）；(A2)实付∈[¥48.00, ¥69.00)的刚需耗材单，触发凑单加购1件CM-50护臀膏（凑单价¥29.00，COGS ¥9.80，重0.15kg，不新增广告与达佣），按对应渠道重算净收入、COGS、佣金、逆向分摊及包裹重量快递费。已发货仅退款单(O05)不纳入免邮改善。',
         '分价格段确定性分流，可逐单复算'],
        ['CM-08', '止血政策(b)：禁叠券与偏远超重封顶仿真',
         '(B1)取消店铺券与跨店满减叠加：同时使用商家跨店满减>0与店铺优惠券>0的订单，禁用店铺券（店铺券归0，保留跨店满减平台补贴与商家承担），收回金额等额增厚有效商品净收入并同步扣减增量佣金支付费与逆向分摊。(B2)偏远超重补差封顶：对偏远地区或大件超重（计费重≥5kg或含大件）快递总费>¥20.00的订单，通过大件经济专线及买家超额补差，将商家承担快递总费用封顶为¥20.00/单。组合测算顺序：先执行政策(b)，再判定政策(a)。',
         '先算政策(b)再判政策(a)，无耦合歧义'],
    ]
    write_table(wb, '核算与仿真规则总表', '单笔订单贡献毛利核算与止血政策仿真规则（CM-01~08）',
                ['规则编号', '规则名称', '规则正文与计算公式', '管理意图'],
                rules, [10, 26, 92, 28])

    params = [
        ['免邮门槛（改造前）', '¥39.00（低客单引流品部分限时无门槛包邮）', 'CM-07'],
        ['免邮门槛（改造后）', '¥69.00（正常签收且买家实付货款未达标触发）', 'CM-07'],
        ['路径A1/A2分界点', '买家实付货款 < ¥48.00 → A1加收¥8.00买家运费；[¥48.00, ¥69.00) → A2触发凑单', 'CM-07'],
        ['A2凑单加购包', 'SKU=CM-50（护臀膏50ml），凑单价=¥29.00，COGS=¥9.80，单重=0.15kg', 'CM-07'],
        ['叠券熔断触发阈值', '商家跨店满减>0 且 店铺优惠券>0 → 店铺优惠券归0', 'CM-08(B1)'],
        ['偏远/大件快递封顶', '商家承担快递总费上限 ¥20.00/单（改造后=min(原快递总费, 20.00)）', 'CM-08(B2)'],
        ['计费重量取整规则', '计费重量(kg) = max(1, ceil(发出商品净重 + 包材重量))', '附件03'],
        ['纯CNY币种', '全部金额以人民币元(CNY)四舍五入保留2位小数(ROUND_HALF_UP)', '全局'],
    ]
    write_table(wb, '止血参数与边界表', '仿真模型关键参数字典',
                ['参数名称', '设定值与判定公式', '关联规则'], params, [24, 72, 16])
    wb.save(os.path.join(ATT, '附件05_单笔贡献核算规则与止血仿真口径.xlsx'))


# ============================================================
# 统计汇总与交付物生成
# ============================================================
def summarize_metrics(sim_map=None):
    rows = []
    for o in ORDERS:
        b = BASE[o['oid']]
        rows.append(sim_map[o['oid']] if sim_map else b)
    n = len(rows)
    tot_goods_rev = r2(sum(x['eff_goods_rev'] for x in rows))
    tot_net_rev = r2(sum(x['eff_net_rev'] for x in rows))
    tot_cm1 = r2(sum(x['cm1'] for x in rows))
    tot_cm2 = r2(sum(x['cm2'] for x in rows))
    tot_cm3 = r2(sum(x['cm3'] for x in rows))
    cnt_cm2_neg = sum(1 for x in rows if x['cm2'] < 0)
    cnt_cm3_only_neg = sum(1 for x in rows if x['cm2'] >= 0 and x['cm3'] < 0)
    cnt_loss = sum(1 for x in rows if x['cm3'] < 0)
    cnt_pos = sum(1 for x in rows if x['cm3'] >= 0)
    return dict(
        orders=n,
        tot_goods_rev=tot_goods_rev, tot_net_rev=tot_net_rev,
        tot_cm1=tot_cm1, tot_cm2=tot_cm2, tot_cm3=tot_cm3,
        avg_net_rev=r2(tot_net_rev / n), avg_cm1=r2(tot_cm1 / n),
        avg_cm2=r2(tot_cm2 / n), avg_cm3=r2(tot_cm3 / n),
        cnt_cm2_neg=cnt_cm2_neg, cnt_cm3_only_neg=cnt_cm3_only_neg,
        cnt_loss=cnt_loss, cnt_pos=cnt_pos,
        loss_pct=r2(cnt_loss / n * 100),
    )


def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    base_s = summarize_metrics(None)
    a_s = summarize_metrics(SIM_A)
    b_s = summarize_metrics(SIM_B)
    ab_s = summarize_metrics(SIM_AB)

    # 1. 执行摘要与核心结论
    sum_rows = [
        ['基准期(改造前)', base_s['orders'], base_s['tot_net_rev'], base_s['tot_cm1'], base_s['tot_cm2'], base_s['tot_cm3'],
         base_s['avg_cm2'], base_s['avg_cm3'], base_s['cnt_cm2_neg'], base_s['cnt_cm3_only_neg'],
         base_s['cnt_loss'], f"{base_s['loss_pct']:.1f}%", 0.00, 0.00, '0.0pp'],
        ['政策(a)免邮提至¥69', a_s['orders'], a_s['tot_net_rev'], a_s['tot_cm1'], a_s['tot_cm2'], a_s['tot_cm3'],
         a_s['avg_cm2'], a_s['avg_cm3'], a_s['cnt_cm2_neg'], a_s['cnt_cm3_only_neg'],
         a_s['cnt_loss'], f"{a_s['loss_pct']:.1f}%",
         r2(a_s['tot_cm2'] - base_s['tot_cm2']), r2(a_s['tot_cm3'] - base_s['tot_cm3']),
         f"{r2(a_s['loss_pct'] - base_s['loss_pct']):+.1f}pp"],
        ['政策(b)禁叠券+运费封顶', b_s['orders'], b_s['tot_net_rev'], b_s['tot_cm1'], b_s['tot_cm2'], b_s['tot_cm3'],
         b_s['avg_cm2'], b_s['avg_cm3'], b_s['cnt_cm2_neg'], b_s['cnt_cm3_only_neg'],
         b_s['cnt_loss'], f"{b_s['loss_pct']:.1f}%",
         r2(b_s['tot_cm2'] - base_s['tot_cm2']), r2(b_s['tot_cm3'] - base_s['tot_cm3']),
         f"{r2(b_s['loss_pct'] - base_s['loss_pct']):+.1f}pp"],
        ['组合政策(a+b)改造后', ab_s['orders'], ab_s['tot_net_rev'], ab_s['tot_cm1'], ab_s['tot_cm2'], ab_s['tot_cm3'],
         ab_s['avg_cm2'], ab_s['avg_cm3'], ab_s['cnt_cm2_neg'], ab_s['cnt_cm3_only_neg'],
         ab_s['cnt_loss'], f"{ab_s['loss_pct']:.1f}%",
         r2(ab_s['tot_cm2'] - base_s['tot_cm2']), r2(ab_s['tot_cm3'] - base_s['tot_cm3']),
         f"{r2(ab_s['loss_pct'] - base_s['loss_pct']):+.1f}pp"],
    ]
    write_table(wb, '执行摘要与核心结论', f'双11抽样24笔订单三级贡献毛利与止血仿真总览（{REVIEW_DATE} · CNY）',
                ['情景', '订单数', '有效净收入合计', 'CM1合计', 'CM2合计', 'CM3合计',
                 '单均CM2', '单均CM3', 'CM2<0单数', 'CM2≥0且CM3<0单数',
                 '总亏钱单数', '亏钱单占比', 'CM2修复合计', 'CM3修复合计', '亏钱占比变化(pp)'],
                sum_rows, [22, 8, 16, 14, 14, 14, 12, 12, 12, 18, 12, 12, 14, 14, 16])

    # 追加分渠道汇总到同一 sheet 下方
    ws_sum = wb['执行摘要与核心结论']
    ws_sum.append([])
    ws_sum.append(['分渠道基准表现对比', '订单数', '有效净收入合计', 'CM1合计', 'CM2合计', 'CM3合计',
                   '单均CM2', '单均CM3', '负贡献单数', '负贡献占比', '渠道核心问题与标杆特征'])
    style_header(ws_sum, ws_sum.max_row, 11)
    for ch in ['天猫', '京东', '抖音', '拼多多', '小程序']:
        c_rows = [BASE[o['oid']] for o in ORDERS if o['ch'] == ch]
        cn = len(c_rows)
        c_net = r2(sum(x['eff_net_rev'] for x in c_rows))
        c_cm1 = r2(sum(x['cm1'] for x in c_rows))
        c_cm2 = r2(sum(x['cm2'] for x in c_rows))
        c_cm3 = r2(sum(x['cm3'] for x in c_rows))
        c_loss = sum(1 for x in c_rows if x['cm3'] < 0)
        ws_sum.append([ch, cn, c_net, c_cm1, c_cm2, c_cm3, r2(c_cm2 / cn), r2(c_cm3 / cn),
                       c_loss, f"{c_loss/cn*100:.1f}%",
                       '低佣私域零/微投流全部正向' if ch == '小程序' else '含负贡献诊断样本'])
    wrap_all(ws_sum, min_row=2)

    # 2. 24单三级贡献瀑布明细
    wf_rows = []
    for o in ORDERS:
        b = BASE[o['oid']]
        wf_rows.append([
            b['oid'], b['so'], b['ch'], b['mode'], b['prov'], b['remote'], b['status'],
            b['list_total'], b['eff_plat_sub'], b['merch_cross'], b['shop_coupon'],
            b['buyer_goods_paid'], b['buyer_freight'], b['refund_deduct'], b['eff_net_rev'],
            b['goods_cogs'], b['gift_cost'], b['cm1'],
            b['comm_pay_fee'], b['wh_fee'], b['freight_total'], b['ins_rev_fee'], b['cm2'],
            b['ad_cost'], b['kol_comm'], b['kol_pit'], b['kol_total'], b['cm3'],
            b['pnl_tier'], b['root_cause']
        ])
    # 合计与单均行
    all_b = [BASE[o['oid']] for o in ORDERS]
    wf_rows.append([
        '合计', '24单总计', '全渠道', '-', '-', '-', '-',
        r2(sum(x['list_total'] for x in all_b)), r2(sum(x['eff_plat_sub'] for x in all_b)),
        r2(sum(x['merch_cross'] for x in all_b)), r2(sum(x['shop_coupon'] for x in all_b)),
        r2(sum(x['buyer_goods_paid'] for x in all_b)), r2(sum(x['buyer_freight'] for x in all_b)),
        r2(sum(x['refund_deduct'] for x in all_b)), base_s['tot_net_rev'],
        r2(sum(x['goods_cogs'] for x in all_b)), r2(sum(x['gift_cost'] for x in all_b)), base_s['tot_cm1'],
        r2(sum(x['comm_pay_fee'] for x in all_b)), r2(sum(x['wh_fee'] for x in all_b)),
        r2(sum(x['freight_total'] for x in all_b)), r2(sum(x['ins_rev_fee'] for x in all_b)), base_s['tot_cm2'],
        r2(sum(x['ad_cost'] for x in all_b)), r2(sum(x['kol_comm'] for x in all_b)),
        r2(sum(x['kol_pit'] for x in all_b)), r2(sum(x['kol_total'] for x in all_b)), base_s['tot_cm3'],
        f"负贡献{base_s['cnt_loss']}单", '-'
    ])
    wf_rows.append([
        '单均', '24单均值', '全渠道', '-', '-', '-', '-',
        r2(sum(x['list_total'] for x in all_b) / 24), r2(sum(x['eff_plat_sub'] for x in all_b) / 24),
        r2(sum(x['merch_cross'] for x in all_b) / 24), r2(sum(x['shop_coupon'] for x in all_b) / 24),
        r2(sum(x['buyer_goods_paid'] for x in all_b) / 24), r2(sum(x['buyer_freight'] for x in all_b) / 24),
        r2(sum(x['refund_deduct'] for x in all_b) / 24), base_s['avg_net_rev'],
        r2(sum(x['goods_cogs'] for x in all_b) / 24), r2(sum(x['gift_cost'] for x in all_b) / 24), base_s['avg_cm1'],
        r2(sum(x['comm_pay_fee'] for x in all_b) / 24), r2(sum(x['wh_fee'] for x in all_b) / 24),
        r2(sum(x['freight_total'] for x in all_b) / 24), r2(sum(x['ins_rev_fee'] for x in all_b) / 24), base_s['avg_cm2'],
        r2(sum(x['ad_cost'] for x in all_b) / 24), r2(sum(x['kol_comm'] for x in all_b) / 24),
        r2(sum(x['kol_pit'] for x in all_b) / 24), r2(sum(x['kol_total'] for x in all_b) / 24), base_s['avg_cm3'],
        f"负贡献率{base_s['loss_pct']:.1f}%", '-'
    ])
    ws_wf = write_table(wb, '24单三级贡献瀑布明细', '24笔订单三级贡献毛利瀑布逐单台账（CM1→CM2→CM3，CNY）',
                        ['订单标记', '订单号', '渠道', '成交模式', '省份', '偏远', '售后状态',
                         '标价总额', '有效平台补贴', '商家满减', '店铺券', '买家实付货款',
                         '买家运费', '退款扣减', '有效净收入', '货品COGS', '赠品成本', 'CM1',
                         '佣金支付费', '云仓包材费', '快递总费', '运费险及逆向', 'CM2',
                         '投流广告费', '达人纯佣金', '坑位分摊', '达人分佣合计', 'CM3',
                         '盈亏分级', '根因归类'],
                        wf_rows, [8, 13, 8, 12, 8, 6, 10, 10, 12, 10, 10, 12, 10, 10, 12, 10, 10, 10,
                                  12, 12, 10, 12, 10, 12, 12, 10, 12, 10, 22, 24])
    for r_idx in range(3, 27):
        if ws_wf.cell(r_idx, 28).value < 0:
            ws_wf.cell(r_idx, 28).fill = WARN_FILL
        else:
            ws_wf.cell(r_idx, 28).fill = OK_FILL

    # 3. 负贡献诊断与四大根因归类
    rc_order = ['低客单包邮履约穿透', '叠券折上折穿底', '偏远地区/大件超重续重失控', '高佣金+高投流倒挂']
    rc_rows = []
    for rc in rc_order:
        sub = [BASE[o['oid']] for o in ORDERS if BASE[o['oid']]['root_cause'] == rc]
        rc_cm2 = r2(sum(x['cm2'] for x in sub))
        rc_cm3 = r2(sum(x['cm3'] for x in sub))
        rc_rows.append([
            rc, len(sub), f"{len(sub)/base_s['cnt_loss']*100:.1f}%",
            f"{len(sub)/24*100:.1f}%", rc_cm2, rc_cm3, r2(rc_cm3 / len(sub)),
            '、'.join(x['oid'] for x in sub)
        ])
    write_table(wb, '负贡献诊断与四大根因归类', '负贡献订单四大根因结构汇总与逐单诊断',
                ['根因类别', '订单数', '占负贡献单比', '占24单比', 'CM2合计(元)', 'CM3合计(元)',
                 '单均CM3(元)', '涉及订单清单'],
                rc_rows, [26, 8, 14, 12, 14, 14, 14, 24])
    ws_rc = wb['负贡献诊断与四大根因归类']
    ws_rc.append([])
    ws_rc.append(['订单标记', '渠道', '盈亏分级', '根因类别', '有效净收入', 'CM1', 'CM2', 'CM3', '核心穿底机制与治理建议'])
    style_header(ws_rc, ws_rc.max_row, 9)
    for o in ORDERS:
        b = BASE[o['oid']]
        if b['cm3'] < 0:
            ws_rc.append([b['oid'], b['ch'], b['pnl_tier'], b['root_cause'],
                          b['eff_net_rev'], b['cm1'], b['cm2'], b['cm3'], b['note']])
    wrap_all(ws_rc, min_row=2)

    # 4. 止血政策仿真对比测算
    sim_rows = []
    for o in ORDERS:
        b = BASE[o['oid']]
        sa = SIM_A[o['oid']]
        sb = SIM_B[o['oid']]
        sab = SIM_AB[o['oid']]
        trans = '未触发维持' if sab['rules'] == '未触发' else (
            f"{b['pnl_tier']}→{sab['pnl_tier']}"
        )
        sim_rows.append([
            o['oid'], o['ch'], b['root_cause'], sab['rules'],
            b['eff_net_rev'], sab['eff_net_rev'],
            b['cm2'], sa['cm2'], sb['cm2'], sab['cm2'], sab['cm2_delta'],
            b['cm3'], sa['cm3'], sb['cm3'], sab['cm3'], sab['cm3_delta'],
            trans
        ])
    sim_rows.append([
        '合计', '24单', '-', '全量汇总',
        base_s['tot_net_rev'], ab_s['tot_net_rev'],
        base_s['tot_cm2'], a_s['tot_cm2'], b_s['tot_cm2'], ab_s['tot_cm2'],
        r2(ab_s['tot_cm2'] - base_s['tot_cm2']),
        base_s['tot_cm3'], a_s['tot_cm3'], b_s['tot_cm3'], ab_s['tot_cm3'],
        r2(ab_s['tot_cm3'] - base_s['tot_cm3']),
        f"亏钱单{base_s['cnt_loss']}→{ab_s['cnt_loss']}单({r2(ab_s['loss_pct']-base_s['loss_pct']):+.1f}pp)"
    ])
    sim_rows.append([
        '单均', '24单', '-', '单均对比',
        base_s['avg_net_rev'], ab_s['avg_net_rev'],
        base_s['avg_cm2'], a_s['avg_cm2'], b_s['avg_cm2'], ab_s['avg_cm2'],
        r2(ab_s['avg_cm2'] - base_s['avg_cm2']),
        base_s['avg_cm3'], a_s['avg_cm3'], b_s['avg_cm3'], ab_s['avg_cm3'],
        r2(ab_s['avg_cm3'] - base_s['avg_cm3']),
        f"占比{base_s['loss_pct']:.1f}%→{ab_s['loss_pct']:.1f}%"
    ])
    write_table(wb, '止血政策仿真对比测算', '两项止血政策（单施与组合）逐单复算与CM2/CM3修复效果对比',
                ['订单标记', '渠道', '原根因归类', '组合命中政策', '原有效净收入', '改后有效净收入',
                 '原CM2', '仅政策a CM2', '仅政策b CM2', '组合后CM2', 'CM2修复额',
                 '原CM3', '仅政策a CM3', '仅政策b CM3', '组合后CM3', 'CM3修复额', '状态跃迁'],
                sim_rows, [8, 8, 22, 22, 12, 12, 10, 12, 12, 12, 12, 10, 12, 12, 12, 12, 32])

    # 5. 判例与边界审计说明
    case_notes = [
        ['O01/O02', '低客单包邮(A1加收运费)', '实付¥36/¥42均低于¥48分界，改造后加收¥8买家运费；O01翻正至+¥1.63，O02收窄至-¥5.30仍负，提示低毛利单包纸尿裤需取消单卖。'],
        ['O03/O04', '低客单包邮(A2触发凑单)', '实付¥56/¥49落入[¥48,¥69)区间，触发加购1件CM-50护臀膏(¥29/COGS¥9.80)，包裹重量仍在2kg不升档，CM3分别翻正至+¥10.47/+¥9.36。'],
        ['O05', '已发货仅退款全损边界', '抖音自播洗发沐浴实付¥44已出库后仅退款，有效净收入=0而货品COGS与履约已消耗，CM2=-41.90/CM3=-47.90；两项免邮政策均无法挽回此类售后全损，需从品控与退款拦截治理。'],
        ['O06/O07/O08', '叠券折上折穿底(B1熔断)', '商家同时承担跨店满减与店铺大额券导致让利率达33.5%~38.3%，禁用店铺券后3单CM2/CM3全部高幅翻正（单均修复+¥55.97）。'],
        ['O09/O10/O11', '偏远超重三形态(B2封顶)', '覆盖新疆大件婴儿车(11kg/¥116)、青海多包耗材超重(5kg/¥68)、四川非偏远大件床垫(9kg/¥32.20)；快递封顶¥20后共省¥156.20，3单CM2与CM3全部翻正。'],
        ['O12/O13 vs O22', '达人分销倒挂 vs 正向标杆', 'O12(KOL-03 25%+¥30坑位+¥24投流)与O13(KOL-01 20%+¥20+¥18)尽管CM2为正但CM3倒挂；O22(KOL-02)通过高客单3件连带实现CM3稳健为正，证明达播选品必须强制捆绑高毛利套装。'],
        ['O14/O15', '纯投流倒挂与部分退货', 'O14无达人分佣仅因直通车¥82/单高投流导致CM3=-16.57；O15发3退1退回BF-250扣减¥60并产生¥14整新折损，而¥58京准通广告不可退导致CM3=-16.25。'],
        ['O16~O24', '高毛利连带多件标杆', '小程序4单及天猫/京东/抖音/拼多多多件组合通过凑单稀释单均包材运费、压低投流比，9单贡献稳健正CM3，为品类组合定价提供对标基准。'],
    ]
    write_table(wb, '判例与边界审计说明', '重点边界订单、特殊场景处理与运营动作建议',
                ['涉及订单', '判例类型', '审计要点与运营治理建议'], case_notes, [16, 26, 98])

    # 6. 口径规则与数据血缘
    cal_rows = [
        ['有效净收入(CM-01)', '有效商品净收入=实付货款+有效平台补贴回补-退款扣减；单笔有效净收入=有效商品净收入+买家另付运费', '附件01/05'],
        ['CM1(CM-02)', '有效净收入 - 货品COGS(净留存件) - 随单赠品成本(发出件)', '附件01/02/05'],
        ['CM2(CM-03)', 'CM1 - 有效商品净收入×(佣金+支付费率) - 云仓包材费 - 快递及偏远大件费 - (运费险+逆向分摊+退货实损)', '附件02/03/05'],
        ['CM3(CM-04)', 'CM2 - 随单归因投流广告费 - (有效商品净收入×达人纯佣金率 + 坑位费总额÷核销订单数)', '附件04/05'],
        ['成本边界(CM-06)', '剔除总部研发/行政/仓租/底薪等期间固定费用；仅纳随单变动成本与可量化分摊之达人坑位费', '附件05'],
        ['政策(a)仿真(CM-07)', '正常签收且买家运费=0且实付<¥69：<¥48加收¥8运费；[¥48,¥69)触发加购CM-50(¥29/COGS¥9.80)', '附件02/05'],
        ['政策(b)仿真(CM-08)', '同时跨店满减与店铺券则店铺券归0；偏远/大件超重快递总费封顶¥20.00/单；先(b)后(a)', '附件03/05'],
    ]
    write_table(wb, '口径规则与数据血缘', '三级贡献毛利与仿真口径及数据血缘追溯',
                ['口径项', '精确公式与边界', '依据来源'], cal_rows, [22, 86, 18])

    wb.save(os.path.join(DEL, '双11单笔订单贡献毛利与止血仿真台账.xlsx'))


def build_stats():
    base_s = summarize_metrics(None)
    a_s = summarize_metrics(SIM_A)
    b_s = summarize_metrics(SIM_B)
    ab_s = summarize_metrics(SIM_AB)

    rc_order = ['低客单包邮履约穿透', '叠券折上折穿底', '偏远地区/大件超重续重失控', '高佣金+高投流倒挂']
    rc_summary = {}
    for rc in rc_order:
        sub = [BASE[o['oid']] for o in ORDERS if BASE[o['oid']]['root_cause'] == rc]
        rc_summary[rc] = dict(
            count=len(sub),
            orders=[x['oid'] for x in sub],
            sum_cm2=r2(sum(x['cm2'] for x in sub)),
            sum_cm3=r2(sum(x['cm3'] for x in sub)),
            avg_cm3=r2(sum(x['cm3'] for x in sub) / len(sub)),
        )

    ch_summary = {}
    for ch in ['天猫', '京东', '抖音', '拼多多', '小程序']:
        sub = [BASE[o['oid']] for o in ORDERS if o['ch'] == ch]
        ch_summary[ch] = dict(
            count=len(sub),
            sum_net_rev=r2(sum(x['eff_net_rev'] for x in sub)),
            sum_cm1=r2(sum(x['cm1'] for x in sub)),
            sum_cm2=r2(sum(x['cm2'] for x in sub)),
            sum_cm3=r2(sum(x['cm3'] for x in sub)),
            neg_count=sum(1 for x in sub if x['cm3'] < 0),
        )

    return dict(
        tid=TID,
        review_date=REVIEW_DATE,
        sample_window=SAMPLE_WINDOW,
        currency=CURRENCY,
        baseline=base_s,
        policy_a=dict(
            summary=a_s,
            cm2_gain=r2(a_s['tot_cm2'] - base_s['tot_cm2']),
            cm3_gain=r2(a_s['tot_cm3'] - base_s['tot_cm3']),
            avg_cm2_gain=r2(a_s['avg_cm2'] - base_s['avg_cm2']),
            avg_cm3_gain=r2(a_s['avg_cm3'] - base_s['avg_cm3']),
            loss_pp_delta=r2(a_s['loss_pct'] - base_s['loss_pct']),
            triggered=[o['oid'] for o in ORDERS if SIM_A[o['oid']]['rules'] != '未触发'],
        ),
        policy_b=dict(
            summary=b_s,
            cm2_gain=r2(b_s['tot_cm2'] - base_s['tot_cm2']),
            cm3_gain=r2(b_s['tot_cm3'] - base_s['tot_cm3']),
            avg_cm2_gain=r2(b_s['avg_cm2'] - base_s['avg_cm2']),
            avg_cm3_gain=r2(b_s['avg_cm3'] - base_s['avg_cm3']),
            loss_pp_delta=r2(b_s['loss_pct'] - base_s['loss_pct']),
            triggered=[o['oid'] for o in ORDERS if SIM_B[o['oid']]['rules'] != '未触发'],
        ),
        policy_ab=dict(
            summary=ab_s,
            cm2_gain=r2(ab_s['tot_cm2'] - base_s['tot_cm2']),
            cm3_gain=r2(ab_s['tot_cm3'] - base_s['tot_cm3']),
            avg_cm2_gain=r2(ab_s['avg_cm2'] - base_s['avg_cm2']),
            avg_cm3_gain=r2(ab_s['avg_cm3'] - base_s['avg_cm3']),
            loss_pp_delta=r2(ab_s['loss_pct'] - base_s['loss_pct']),
            triggered=[o['oid'] for o in ORDERS if SIM_AB[o['oid']]['rules'] != '未触发'],
        ),
        root_causes=rc_summary,
        channels=ch_summary,
        orders={
            o['oid']: dict(
                ch=o['ch'], mode=o['mode'], prov=o['prov'], remote=o['remote'], status=o['status'],
                list_total=BASE[o['oid']]['list_total'],
                eff_goods_rev=BASE[o['oid']]['eff_goods_rev'],
                eff_net_rev=BASE[o['oid']]['eff_net_rev'],
                goods_cogs=BASE[o['oid']]['goods_cogs'],
                gift_cost=BASE[o['oid']]['gift_cost'],
                cm1=BASE[o['oid']]['cm1'],
                comm_pay_fee=BASE[o['oid']]['comm_pay_fee'],
                wh_fee=BASE[o['oid']]['wh_fee'],
                freight_total=BASE[o['oid']]['freight_total'],
                ins_rev_fee=BASE[o['oid']]['ins_rev_fee'],
                cm2=BASE[o['oid']]['cm2'],
                ad_cost=BASE[o['oid']]['ad_cost'],
                kol_total=BASE[o['oid']]['kol_total'],
                cm3=BASE[o['oid']]['cm3'],
                pnl_tier=BASE[o['oid']]['pnl_tier'],
                root_cause=BASE[o['oid']]['root_cause'],
                sim_ab_rules=SIM_AB[o['oid']]['rules'],
                sim_ab_net_rev=SIM_AB[o['oid']]['eff_net_rev'],
                sim_ab_cm2=SIM_AB[o['oid']]['cm2'],
                sim_ab_cm3=SIM_AB[o['oid']]['cm3'],
                sim_ab_cm2_delta=SIM_AB[o['oid']]['cm2_delta'],
                sim_ab_cm3_delta=SIM_AB[o['oid']]['cm3_delta'],
            )
            for o in ORDERS
        },
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('BASELINE:', json.dumps(stats['baseline'], ensure_ascii=False))
    print('POLICY_A:', json.dumps({k: v for k, v in stats['policy_a'].items() if k != 'summary'}, ensure_ascii=False), stats['policy_a']['summary']['tot_cm3'])
    print('POLICY_B:', json.dumps({k: v for k, v in stats['policy_b'].items() if k != 'summary'}, ensure_ascii=False), stats['policy_b']['summary']['tot_cm3'])
    print('POLICY_AB:', json.dumps({k: v for k, v in stats['policy_ab'].items() if k != 'summary'}, ensure_ascii=False), stats['policy_ab']['summary']['tot_cm3'])
    for o in ORDERS:
        b = BASE[o['oid']]
        s = SIM_AB[o['oid']]
        print(f"{o['oid']} {o['ch']:3s} rev={b['eff_net_rev']:6.2f} CM1={b['cm1']:6.2f} CM2={b['cm2']:6.2f} CM3={b['cm3']:6.2f} | {b['root_cause']} | AB->{s['rules']} CM2={s['cm2']:6.2f} CM3={s['cm3']:6.2f}")


if __name__ == '__main__':
    main()
