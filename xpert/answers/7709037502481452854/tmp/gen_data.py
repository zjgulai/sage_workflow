#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037502481452854 采集目标市场价格（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2026东南亚站筹备前测（基准日 2025-11-20），
# 采集SG/MY/TH三国 Shopee/Lazada 8个拟首发核心SKU在双11大促(2025-11-11)
# 与常规日销(2025-11-18~20)双窗口共42条采价明细，完成券补贴/运费拆解、
# 四类脏数据清洗、包装单位归一化、三币种CNY折算、本土仓vs跨境仓分层、
# 高毛利本土仓空隙识别与需补采缺口输出。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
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

TID = '7709037502481452854'
ANCHOR_DATE = '2025-11-20'
PROMO_DATE = '2025-11-11'
REGULAR_WINDOW = '2025-11-18~2025-11-20'

# ============================================================
# 规则参数（SEA-01~08，全部同步写入附件03/附件05）
# ============================================================
FX_RATES = {
    'SGD': 5.32,
    'MYR': 1.62,
    'THB': 0.208,
}

# 运费与免邮门槛（国家, 平台, 履约仓）-> (免邮门槛本币, 未达基础运费本币)
FREIGHT_RULES = {
    ('SG', 'Shopee', '本土仓'): (15.00, 1.99),
    ('SG', 'Shopee', '跨境仓'): (15.00, 1.49),
    ('SG', 'Lazada', '本土仓'): (18.00, 2.20),
    ('SG', 'Lazada', '跨境仓'): (18.00, 1.80),
    ('MY', 'Shopee', '本土仓'): (15.00, 4.90),
    ('MY', 'Shopee', '跨境仓'): (15.00, 4.50),
    ('MY', 'Lazada', '本土仓'): (20.00, 5.20),
    ('MY', 'Lazada', '跨境仓'): (20.00, 4.80),
    ('TH', 'Shopee', '本土仓'): (149.00, 29.00),
    ('TH', 'Shopee', '跨境仓'): (149.00, 35.00),
    ('TH', 'Lazada', '本土仓'): (199.00, 32.00),
    ('TH', 'Lazada', '跨境仓'): (199.00, 38.00),
}

# 券规则字典：券编号 -> (承担方, 币种, 门槛, 类型, 面额或比例, 封顶, 说明)
VOUCHERS = {
    'SV-NONE': ('无', 'ALL', 0.0, '无', 0.0, 0.0, '无店铺优惠券'),
    'SV-SG-1': ('商家', 'SGD', 0.0, '定额', 1.00, 1.00, '新加坡店铺无门槛立减1.00 SGD'),
    'SV-SG-2': ('商家', 'SGD', 15.00, '定额', 2.00, 2.00, '新加坡店铺满15.00减2.00 SGD'),
    'SV-SG-3OFF35': ('商家', 'SGD', 35.00, '定额', 3.00, 3.00, '新加坡店铺满35.00减3.00 SGD'),
    'SV-MY-2': ('商家', 'MYR', 18.00, '定额', 2.00, 2.00, '马来店铺满18.00减2.00 MYR'),
    'SV-MY-3OFF30': ('商家', 'MYR', 30.00, '定额', 3.00, 3.00, '马来店铺满30.00减3.00 MYR'),
    'SV-MY-4OFF50': ('商家', 'MYR', 50.00, '定额', 4.00, 4.00, '马来店铺满50.00减4.00 MYR'),
    'SV-TH-20OFF250': ('商家', 'THB', 250.00, '定额', 20.00, 20.00, '泰国店铺满250.00减20.00 THB（未达门槛单件不折让）'),
    'SV-TH-30OFF250': ('商家', 'THB', 250.00, '定额', 30.00, 30.00, '泰国店铺满250.00减30.00 THB（未达门槛单件不折让）'),
    'PV-NONE': ('无', 'ALL', 0.0, '无', 0.0, 0.0, '无平台补贴券'),
    'PV-SG-5P': ('平台', 'SGD', 10.00, '比例', 0.05, 2.00, '新加坡日常平台5%金币返现（满10可用，封顶2.00 SGD）'),
    'PV-SG11-15P-CAP4': ('平台', 'SGD', 8.00, '比例', 0.15, 4.00, '新加坡双11平台15%大促补贴券（满8可用，封顶4.00 SGD）'),
    'PV-MY-5P': ('平台', 'MYR', 20.00, '比例', 0.05, 5.00, '马来日常平台5%金币返现（满20可用，封顶5.00 MYR）'),
    'PV-MY11-12P-CAP8': ('平台', 'MYR', 18.00, '比例', 0.12, 8.00, '马来双11平台12%大促补贴券（满18可用，封顶8.00 MYR）'),
    'PV-TH11-15P-CAP60': ('平台', 'THB', 200.00, '比例', 0.15, 60.00, '泰国双11平台15%大促补贴券（满200可用，封顶60.00 THB）'),
}

SPEC_MIN_RATIO = 0.25
SPEC_MAX_RATIO = 4.00
ZOMBIE_PRICE_RATIO = 1.50
ZOMBIE_SALES_MAX = 3
LOCAL_PREMIUM_THRESHOLD = 0.20   # SEA-08 本土仓溢价 >= 20%
PROMO_DEPTH_MAX = 0.15           # SEA-08 大促折扣深度 <= 15%
MALL_COUNT_MAX = 1               # SEA-08 本土官方旗舰Mall数 <= 1

# ============================================================
# 主数据1：8个棉朵BloomBaby拟首发核心SKU
# ============================================================
SKUS = [
    dict(sku='NB-DB01', name='纸尿裤日用NB', cat1='消耗品', cat2='纸尿裤',
         std_qty=54, std_unit='片', std_desc='54片/包（常规日用包）',
         planned=['SG', 'MY'], note='支持多片箱装按片折算，低于13.5片试用装属误配剔除'),
    dict(sku='NB-Pull', name='拉拉裤NB', cat1='消耗品', cat2='纸尿裤',
         std_qty=44, std_unit='片', std_desc='44片/包（标准拉拉裤）',
         planned=['MY', 'TH'], note='支持双包组合装折算，低于11片试用装属误配剔除'),
    dict(sku='FW-80', name='婴儿湿巾80抽', cat1='消耗品', cat2='湿巾',
         std_qty=240, std_unit='抽', std_desc='240抽/组（80抽×3包家庭装）',
         planned=['SG', 'TH'], note='支持单包80抽与6包480抽折算，20抽便携装(<60抽)属误配剔除'),
    dict(sku='BF-150', name='防胀气奶瓶150ml', cat1='喂养', cat2='奶瓶',
         std_qty=150, std_unit='ml', std_desc='150ml/支（单支标准装）',
         planned=['MY', 'TH'], note='支持300ml双支装折算，按容量ml线性归一化'),
    dict(sku='SC-250', name='吸管杯250ml', cat1='喂养', cat2='学饮杯',
         std_qty=250, std_unit='ml', std_desc='250ml/只（单只标准装）',
         planned=['SG', 'TH'], note='按标准容量250ml对齐'),
    dict(sku='BS-300', name='二类婴儿洗发沐浴', cat1='洗护', cat2='洗护',
         std_qty=300, std_unit='ml', std_desc='300ml/瓶（标准按压瓶）',
         planned=['SG', 'MY'], note='支持500ml大瓶按ml折算，低于75ml旅行装属误配剔除'),
    dict(sku='CM-50', name='护臀膏50ml', cat1='洗护', cat2='护肤',
         std_qty=50, std_unit='ml', std_desc='50ml/支（标准软管装）',
         planned=['MY', 'TH'], note='10ml体验小样(<12.5ml)属误配剔除'),
    dict(sku='TK-100', name='早教积木100pcs', cat1='玩具', cat2='益智玩具',
         std_qty=100, std_unit='pcs', std_desc='100pcs/盒（标准启蒙桶装）',
         planned=['TH', 'MY'], note='按颗粒数100pcs标准桶对齐'),
]
SKU_MAP = {s['sku']: s for s in SKUS}

# ============================================================
# 主数据2：竞品店铺档案（附件04）
# ============================================================
STORES = [
    dict(id='ST-SG-01', name='BloomCare SG Official', country='SG', platform='Shopee',
         stype='品牌授权优选', wh='本土仓', rating=4.9, followers=28500, months=34, orders30=1840, flag='正常'),
    dict(id='ST-SG-02', name='LittleNest SG Mall', country='SG', platform='Shopee',
         stype='官方旗舰Mall', wh='本土仓', rating=4.9, followers=64200, months=48, orders30=3210, flag='正常'),
    dict(id='ST-SG-03', name='BabyMart SG Store', country='SG', platform='Lazada',
         stype='品牌授权优选', wh='本土仓', rating=4.8, followers=19800, months=26, orders30=1420, flag='正常'),
    dict(id='ST-SG-04', name='CloudBaby Direct SG', country='SG', platform='Shopee',
         stype='普通跨境铺货', wh='跨境仓', rating=4.7, followers=11200, months=18, orders30=960, flag='正常'),
    dict(id='ST-SG-05', name='Shenzhen Mom Export', country='SG', platform='Lazada',
         stype='普通跨境铺货', wh='跨境仓', rating=4.6, followers=8400, months=15, orders30=680, flag='正常'),
    dict(id='ST-SG-06', name='MiniFlash SG Deals', country='SG', platform='Shopee',
         stype='普通跨境铺货', wh='本土仓', rating=4.5, followers=4300, months=9, orders30=410, flag='低价秒杀引流店铺'),
    dict(id='ST-SG-07', name='Dormant Baby Hub SG', country='SG', platform='Shopee',
         stype='普通跨境铺货', wh='跨境仓', rating=4.2, followers=620, months=7, orders30=12, flag='僵尸零销高标店铺'),
    dict(id='ST-MY-01', name='KiddyWorld MY Mall', country='MY', platform='Shopee',
         stype='官方旗舰Mall', wh='本土仓', rating=4.9, followers=89000, months=52, orders30=5400, flag='正常'),
    dict(id='ST-MY-02', name='MamaClub MY Mall', country='MY', platform='Lazada',
         stype='官方旗舰Mall', wh='本土仓', rating=4.9, followers=72000, months=44, orders30=4100, flag='正常'),
    dict(id='ST-MY-03', name='SweetTot MY Local', country='MY', platform='Shopee',
         stype='品牌授权优选', wh='本土仓', rating=4.8, followers=31400, months=29, orders30=2150, flag='正常'),
    dict(id='ST-MY-04', name='PureBaby MY Store', country='MY', platform='Lazada',
         stype='品牌授权优选', wh='本土仓', rating=4.8, followers=24600, months=24, orders30=1690, flag='正常'),
    dict(id='ST-MY-05', name='Guangzhou Kids CB', country='MY', platform='Lazada',
         stype='普通跨境铺货', wh='跨境仓', rating=4.7, followers=14500, months=21, orders30=1240, flag='正常'),
    dict(id='ST-MY-06', name='Yiwu Baby Export MY', country='MY', platform='Shopee',
         stype='普通跨境铺货', wh='跨境仓', rating=4.6, followers=9800, months=16, orders30=870, flag='正常'),
    dict(id='ST-MY-07', name='GhostPrice MY Shop', country='MY', platform='Lazada',
         stype='普通跨境铺货', wh='本土仓', rating=4.3, followers=950, months=6, orders30=19, flag='刷单虚高标价风险'),
    dict(id='ST-MY-C2C', name='ResellCorner_99', country='MY', platform='Shopee',
         stype='个人C2C卖家', wh='本土仓', rating=4.4, followers=310, months=4, orders30=25, flag='非授权个人C2C店铺'),
    dict(id='ST-TH-01', name='BaanDek TH Preferred', country='TH', platform='Shopee',
         stype='品牌授权优选', wh='本土仓', rating=4.9, followers=42800, months=36, orders30=2890, flag='正常'),
    dict(id='ST-TH-02', name='SmileBaby TH Hub', country='TH', platform='Lazada',
         stype='品牌授权优选', wh='本土仓', rating=4.8, followers=35600, months=31, orders30=2340, flag='正常'),
    dict(id='ST-TH-03', name='Bangkok Toy & Care', country='TH', platform='Shopee',
         stype='品牌授权优选', wh='本土仓', rating=4.8, followers=27900, months=27, orders30=1760, flag='正常'),
    dict(id='ST-TH-04', name='SinoThai Baby Direct', country='TH', platform='Lazada',
         stype='普通跨境铺货', wh='跨境仓', rating=4.7, followers=12900, months=19, orders30=1030, flag='正常'),
    dict(id='ST-TH-05', name='HuaNan Mom Express', country='TH', platform='Shopee',
         stype='普通跨境铺货', wh='跨境仓', rating=4.6, followers=7600, months=14, orders30=640, flag='正常'),
    dict(id='ST-TH-06', name='FlashHook TH Outlet', country='TH', platform='Lazada',
         stype='普通跨境铺货', wh='本土仓', rating=4.5, followers=5100, months=10, orders30=390, flag='低价秒杀引流店铺'),
]
STORE_MAP = {s['id']: s for s in STORES}

# ============================================================
# 主数据3：42条原始采价明细（附件02）
# ============================================================
RAW_RECORDS = [
    # --- NB-DB01 (6条：5有效 + 1 CLEAN-01) ---
    dict(rec='REC-01', date='2025-11-18', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-02', wh='本土仓', sku='NB-DB01', title='UltraThin Baby Diapers NB 54pcs Local Ready',
         act_qty=54, unit='片', disp=21.90, sv='SV-SG-2', pv='PV-SG-5P', free='是', limit=0, tag='日常常销', sales30=420, status='在售'),
    dict(rec='REC-02', date='2025-11-19', win='日常', country='SG', platform='Lazada', cur='SGD',
         store='ST-SG-03', wh='本土仓', sku='NB-DB01', title='SoftCare NB Diapers Carton 108pcs (2 Packs)',
         act_qty=108, unit='片', disp=41.80, sv='SV-SG-3OFF35', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=295, status='在售'),
    dict(rec='REC-03', date='2025-11-11', win='大促', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-02', wh='本土仓', sku='NB-DB01', title='UltraThin Baby Diapers NB 54pcs 11.11 Deal',
         act_qty=54, unit='片', disp=19.90, sv='SV-SG-2', pv='PV-SG11-15P-CAP4', free='是', limit=0, tag='11.11大促', sales30=610, status='在售'),
    dict(rec='REC-04', date='2025-11-18', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-04', wh='跨境仓', sku='NB-DB01', title='Breathable NB Diaper 54pcs Ship from CN',
         act_qty=54, unit='片', disp=15.50, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=180, status='在售'),
    dict(rec='REC-05', date='2025-11-11', win='大促', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-04', wh='跨境仓', sku='NB-DB01', title='Breathable NB Diaper 54pcs 11.11 Cross-border',
         act_qty=54, unit='片', disp=13.50, sv='SV-SG-1', pv='PV-SG11-15P-CAP4', free='否', limit=0, tag='11.11大促', sales30=240, status='在售'),
    dict(rec='REC-06', date='2025-11-11', win='大促', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-06', wh='本土仓', sku='NB-DB01', title='[FLASH] NB Diaper 54pcs First 10 Buyers Only',
         act_qty=54, unit='片', disp=6.90, sv='SV-NONE', pv='PV-NONE', free='是', limit=1, tag='限前10件秒杀', sales30=35, status='在售'),

    # --- NB-Pull (5条：4有效 + 1 CLEAN-02) ---
    dict(rec='REC-07', date='2025-11-18', win='日常', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-01', wh='本土仓', sku='NB-Pull', title='KiddyWorld Pull-Up Pants NB 44pcs Mall',
         act_qty=44, unit='片', disp=45.90, sv='SV-MY-3OFF30', pv='PV-MY-5P', free='是', limit=0, tag='日常常销', sales30=510, status='在售'),
    dict(rec='REC-08', date='2025-11-11', win='大促', country='MY', platform='Lazada', cur='MYR',
         store='ST-MY-02', wh='本土仓', sku='NB-Pull', title='MamaClub Pull-Up Pants NB 44pcs 11.11 Mall',
         act_qty=44, unit='片', disp=42.90, sv='SV-MY-3OFF30', pv='PV-MY11-12P-CAP8', free='是', limit=0, tag='11.11大促', sales30=680, status='在售'),
    dict(rec='REC-09', date='2025-11-19', win='日常', country='MY', platform='Lazada', cur='MYR',
         store='ST-MY-05', wh='跨境仓', sku='NB-Pull', title='SoftPull NB Pants Twin Pack 88pcs Direct',
         act_qty=88, unit='片', disp=68.00, sv='SV-MY-4OFF50', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=210, status='在售'),
    dict(rec='REC-10', date='2025-11-11', win='大促', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-06', wh='跨境仓', sku='NB-Pull', title='SoftPull NB Pants 44pcs 11.11 Direct CN',
         act_qty=44, unit='片', disp=29.90, sv='SV-MY-2', pv='PV-MY11-12P-CAP8', free='是', limit=0, tag='11.11大促', sales30=275, status='在售'),
    dict(rec='REC-11', date='2025-11-18', win='日常', country='MY', platform='Lazada', cur='MYR',
         store='ST-MY-07', wh='本土仓', sku='NB-Pull', title='Premium NB Pull-Up 44pcs Exclusive Flag',
         act_qty=44, unit='片', disp=118.00, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=1, status='在售'),

    # --- FW-80 (6条：4有效 + 1 CLEAN-03 + 1 CLEAN-01) ---
    dict(rec='REC-12', date='2025-11-19', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-01', wh='本土仓', sku='FW-80', title='PureWater Baby Wipes 80s x 3 Packs (240pcs)',
         act_qty=240, unit='抽', disp=13.90, sv='SV-NONE', pv='PV-SG-5P', free='是', limit=0, tag='日常常销', sales30=390, status='在售'),
    dict(rec='REC-13', date='2025-11-18', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-04', wh='跨境仓', sku='FW-80', title='Gentle Baby Wipes Value Box 80s x 6 (480pcs)',
         act_qty=480, unit='抽', disp=21.00, sv='SV-SG-2', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=220, status='在售'),
    dict(rec='REC-14', date='2025-11-11', win='大促', country='SG', platform='Lazada', cur='SGD',
         store='ST-SG-05', wh='跨境仓', sku='FW-80', title='Gentle Baby Wipes 80s x 3 (240pcs) 11.11',
         act_qty=240, unit='抽', disp=9.80, sv='SV-SG-1', pv='PV-SG11-15P-CAP4', free='是', limit=0, tag='11.11大促', sales30=310, status='在售'),
    dict(rec='REC-15', date='2025-11-19', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-04', wh='跨境仓', sku='FW-80', title='Baby Wipes Pocket Travel Pack 20pcs Mini',
         act_qty=20, unit='抽', disp=3.20, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=150, status='在售'),
    dict(rec='REC-16', date='2025-11-20', win='日常', country='TH', platform='Shopee', cur='THB',
         store='ST-TH-01', wh='本土仓', sku='FW-80', title='Organic Baby Wipes 80x3 Packs 240pcs Ready TH',
         act_qty=240, unit='抽', disp=229.00, sv='SV-TH-30OFF250', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=330, status='在售'),
    dict(rec='REC-17', date='2025-11-11', win='大促', country='TH', platform='Lazada', cur='THB',
         store='ST-TH-06', wh='本土仓', sku='FW-80', title='[11.11 FLASH] Baby Wipes 240pcs Limit 1',
         act_qty=240, unit='抽', disp=59.00, sv='SV-NONE', pv='PV-NONE', free='是', limit=1, tag='限时秒杀引流', sales30=48, status='在售'),

    # --- BF-150 (5条：5有效) ---
    dict(rec='REC-18', date='2025-11-18', win='日常', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-03', wh='本土仓', sku='BF-150', title='Anti-Colic PPSU Feeding Bottle 150ml Local',
         act_qty=150, unit='ml', disp=39.90, sv='SV-MY-3OFF30', pv='PV-MY-5P', free='是', limit=0, tag='日常常销', sales30=260, status='在售'),
    dict(rec='REC-19', date='2025-11-11', win='大促', country='MY', platform='Lazada', cur='MYR',
         store='ST-MY-04', wh='本土仓', sku='BF-150', title='Anti-Colic PPSU Bottle 150ml 11.11 Local',
         act_qty=150, unit='ml', disp=36.90, sv='SV-MY-3OFF30', pv='PV-MY11-12P-CAP8', free='是', limit=0, tag='11.11大促', sales30=340, status='在售'),
    dict(rec='REC-20', date='2025-11-19', win='日常', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-06', wh='跨境仓', sku='BF-150', title='Wide-Neck Anti-Colic Bottle 150ml Twin (300ml)',
         act_qty=300, unit='ml', disp=58.00, sv='SV-MY-4OFF50', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=145, status='在售'),
    dict(rec='REC-21', date='2025-11-11', win='大促', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-06', wh='跨境仓', sku='BF-150', title='Wide-Neck Anti-Colic Bottle 150ml 11.11 CN',
         act_qty=150, unit='ml', disp=21.90, sv='SV-NONE', pv='PV-MY11-12P-CAP8', free='是', limit=0, tag='11.11大促', sales30=190, status='在售'),
    dict(rec='REC-22', date='2025-11-20', win='日常', country='TH', platform='Lazada', cur='THB',
         store='ST-TH-02', wh='本土仓', sku='BF-150', title='Newborn Anti-Colic Bottle 150ml TH Stock',
         act_qty=150, unit='ml', disp=245.00, sv='SV-TH-20OFF250', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=165, status='在售'),

    # --- SC-250 (5条：4有效 + 1 CLEAN-04) ---
    dict(rec='REC-23', date='2025-10-25', win='日常', country='SG', platform='Lazada', cur='SGD',
         store='ST-SG-03', wh='本土仓', sku='SC-250', title='Weighted Straw Cup 250ml SG Local (Old Snap)',
         act_qty=250, unit='ml', disp=18.50, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=22, status='缺货'),
    dict(rec='REC-24', date='2025-11-19', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-04', wh='跨境仓', sku='SC-250', title='LeakProof Straw Sippy Cup 250ml Cross-border',
         act_qty=250, unit='ml', disp=13.80, sv='SV-NONE', pv='PV-NONE', free='否', limit=0, tag='日常常销', sales30=175, status='在售'),
    dict(rec='REC-25', date='2025-11-11', win='大促', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-04', wh='跨境仓', sku='SC-250', title='LeakProof Straw Sippy Cup 250ml 11.11 Deal',
         act_qty=250, unit='ml', disp=11.80, sv='SV-SG-1', pv='PV-SG11-15P-CAP4', free='否', limit=0, tag='11.11大促', sales30=230, status='在售'),
    dict(rec='REC-26', date='2025-11-18', win='日常', country='TH', platform='Shopee', cur='THB',
         store='ST-TH-01', wh='本土仓', sku='SC-250', title='Toddler Straw Training Cup 250ml TH Ready',
         act_qty=250, unit='ml', disp=289.00, sv='SV-TH-20OFF250', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=240, status='在售'),
    dict(rec='REC-27', date='2025-11-11', win='大促', country='TH', platform='Lazada', cur='THB',
         store='ST-TH-02', wh='本土仓', sku='SC-250', title='Toddler Straw Training Cup 250ml 11.11',
         act_qty=250, unit='ml', disp=259.00, sv='SV-TH-20OFF250', pv='PV-TH11-15P-CAP60', free='是', limit=0, tag='11.11大促', sales30=310, status='在售'),

    # --- BS-300 (5条：4有效 + 1 CLEAN-02) ---
    dict(rec='REC-28', date='2025-11-19', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-01', wh='本土仓', sku='BS-300', title='Tear-Free Baby Hair & Body Wash 300ml SG',
         act_qty=300, unit='ml', disp=16.90, sv='SV-SG-1', pv='PV-SG-5P', free='是', limit=0, tag='日常常销', sales30=290, status='在售'),
    dict(rec='REC-29', date='2025-11-11', win='大促', country='SG', platform='Lazada', cur='SGD',
         store='ST-SG-03', wh='本土仓', sku='BS-300', title='Tear-Free Baby Hair & Body Wash 300ml 11.11',
         act_qty=300, unit='ml', disp=15.50, sv='SV-SG-1', pv='PV-SG11-15P-CAP4', free='是', limit=0, tag='11.11大促', sales30=380, status='在售'),
    dict(rec='REC-30', date='2025-11-20', win='日常', country='SG', platform='Lazada', cur='SGD',
         store='ST-SG-05', wh='跨境仓', sku='BS-300', title='Mild Amino Baby Wash Value 500ml Direct',
         act_qty=500, unit='ml', disp=19.50, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=155, status='在售'),
    dict(rec='REC-31', date='2025-11-11', win='大促', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-04', wh='跨境仓', sku='BS-300', title='Mild Amino Baby Wash 300ml 11.11 CN',
         act_qty=300, unit='ml', disp=10.20, sv='SV-NONE', pv='PV-SG11-15P-CAP4', free='是', limit=0, tag='11.11大促', sales30=205, status='在售'),
    dict(rec='REC-32', date='2025-11-19', win='日常', country='SG', platform='Shopee', cur='SGD',
         store='ST-SG-07', wh='跨境仓', sku='BS-300', title='Organic Wash 300ml Anchor Listing (No Sales)',
         act_qty=300, unit='ml', disp=34.00, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=0, status='在售'),

    # --- CM-50 (5条：4有效 + 1 CLEAN-03) ---
    dict(rec='REC-33', date='2025-11-18', win='日常', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-03', wh='本土仓', sku='CM-50', title='Zinc Oxide Diaper Rash Cream 50ml Local',
         act_qty=50, unit='ml', disp=24.90, sv='SV-MY-2', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=315, status='在售'),
    dict(rec='REC-34', date='2025-11-11', win='大促', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-03', wh='本土仓', sku='CM-50', title='Zinc Oxide Diaper Rash Cream 50ml 11.11',
         act_qty=50, unit='ml', disp=21.90, sv='SV-MY-2', pv='PV-MY11-12P-CAP8', free='是', limit=0, tag='11.11大促', sales30=430, status='在售'),
    dict(rec='REC-35', date='2025-11-19', win='日常', country='MY', platform='Lazada', cur='MYR',
         store='ST-MY-05', wh='跨境仓', sku='CM-50', title='Soothing Diaper Cream 50ml CN Direct',
         act_qty=50, unit='ml', disp=16.50, sv='SV-NONE', pv='PV-NONE', free='否', limit=0, tag='日常常销', sales30=135, status='在售'),
    dict(rec='REC-36', date='2025-11-20', win='日常', country='TH', platform='Lazada', cur='THB',
         store='ST-TH-04', wh='跨境仓', sku='CM-50', title='Gentle Rash Balm 50ml Cross-border TH',
         act_qty=50, unit='ml', disp=145.00, sv='SV-NONE', pv='PV-NONE', free='否', limit=0, tag='日常常销', sales30=92, status='在售'),
    dict(rec='REC-37', date='2025-11-20', win='日常', country='TH', platform='Shopee', cur='THB',
         store='ST-TH-01', wh='本土仓', sku='CM-50', title='Diaper Cream Trial Sachet 10ml Mini',
         act_qty=10, unit='ml', disp=65.00, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=120, status='在售'),

    # --- TK-100 (5条：4有效 + 1 CLEAN-04) ---
    dict(rec='REC-38', date='2025-11-18', win='日常', country='TH', platform='Shopee', cur='THB',
         store='ST-TH-03', wh='本土仓', sku='TK-100', title='Wooden Sensory Blocks 100pcs Box TH Ready',
         act_qty=100, unit='pcs', disp=590.00, sv='SV-TH-30OFF250', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=195, status='在售'),
    dict(rec='REC-39', date='2025-11-11', win='大促', country='TH', platform='Shopee', cur='THB',
         store='ST-TH-03', wh='本土仓', sku='TK-100', title='Wooden Sensory Blocks 100pcs Box 11.11',
         act_qty=100, unit='pcs', disp=519.00, sv='SV-TH-30OFF250', pv='PV-TH11-15P-CAP60', free='是', limit=0, tag='11.11大促', sales30=270, status='在售'),
    dict(rec='REC-40', date='2025-11-19', win='日常', country='TH', platform='Lazada', cur='THB',
         store='ST-TH-04', wh='跨境仓', sku='TK-100', title='Early Learning Blocks 100pcs Direct Ship',
         act_qty=100, unit='pcs', disp=439.00, sv='SV-TH-20OFF250', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=115, status='在售'),
    dict(rec='REC-41', date='2025-11-11', win='大促', country='TH', platform='Shopee', cur='THB',
         store='ST-TH-05', wh='跨境仓', sku='TK-100', title='Early Learning Blocks 100pcs 11.11 Direct',
         act_qty=100, unit='pcs', disp=389.00, sv='SV-TH-20OFF250', pv='PV-TH11-15P-CAP60', free='是', limit=0, tag='11.11大促', sales30=165, status='在售'),
    dict(rec='REC-42', date='2025-11-18', win='日常', country='MY', platform='Shopee', cur='MYR',
         store='ST-MY-C2C', wh='本土仓', sku='TK-100', title='Used/Pre-loved Wooden Blocks 100pcs C2C',
         act_qty=100, unit='pcs', disp=72.00, sv='SV-NONE', pv='PV-NONE', free='是', limit=0, tag='日常常销', sales30=14, status='在售'),
]


# ============================================================
# 计算引擎
# ============================================================
def percentile_inc(values, p):
    """Excel PERCENTILE.INC 线性插值口径：pos = p * (n - 1)。"""
    if not values:
        return None
    s = sorted(values)
    n = len(s)
    if n == 1:
        return round(s[0], 2)
    pos = p * (n - 1)
    lo = int(math.floor(pos))
    hi = int(math.ceil(pos))
    val = s[lo] + (pos - lo) * (s[hi] - s[lo])
    return round(val, 2)


def calc_voucher(vcode, base_amt):
    _, _, thresh, vtype, val, cap, _ = VOUCHERS[vcode]
    if vtype == '无' or base_amt < thresh:
        return 0.0, ('未达门槛不抵扣' if vtype != '无' and base_amt < thresh else '无')
    if vtype == '定额':
        return round(val, 2), f'达门槛≥{thresh:.0f}减{val:.2f}'
    amt = min(base_amt * val, cap)
    return round(amt, 2), f'达门槛≥{thresh:.0f}享{val*100:.0f}%(封顶{cap:.2f})'


def calc_freight(r):
    thresh, base_fee = FREIGHT_RULES[(r['country'], r['platform'], r['wh'])]
    if r['free'] == '是' or r['disp'] >= thresh:
        return 0.0, ('页面包邮' if r['free'] == '是' else f'满{thresh:.0f}免邮')
    return round(base_fee, 2), f'未满{thresh:.0f}补基础运费{base_fee:.2f}'


def evaluate_records():
    rows = []
    # 第一遍：计算基础金额与初步硬规则清洗（CLEAN-01/03/04）
    for r in RAW_RECORDS:
        sk = SKU_MAP[r['sku']]
        st = STORE_MAP[r['store']]
        fx = FX_RATES[r['cur']]

        sv_amt, sv_note = calc_voucher(r['sv'], r['disp'])
        fr_amt, fr_note = calc_freight(r)
        seller_net_local = round(r['disp'] - sv_amt + fr_amt, 2)

        merch_after_sv = round(r['disp'] - sv_amt, 2)
        pv_amt, pv_note = calc_voucher(r['pv'], merch_after_sv)
        buyer_landed_local = round(max(0.0, seller_net_local - pv_amt), 2)

        spec_ratio = r['act_qty'] / sk['std_qty']
        pack_mult = sk['std_qty'] / r['act_qty']

        seller_net_local_std = round(seller_net_local * pack_mult, 2)
        buyer_landed_local_std = round(buyer_landed_local * pack_mult, 2)
        seller_net_cny_std = round(seller_net_local_std * fx, 2)
        buyer_landed_cny_std = round(buyer_landed_local_std * fx, 2)

        clean_code = None
        clean_reason = ''
        if r['limit'] == 1 or '秒杀' in r['tag']:
            clean_code = 'CLEAN-01'
            clean_reason = f"限购{r['limit']}件/秒杀引流({r['tag']})，非规模可成交常态价"
        elif spec_ratio < SPEC_MIN_RATIO or spec_ratio > SPEC_MAX_RATIO:
            clean_code = 'CLEAN-03'
            clean_reason = f"实售{r['act_qty']}{r['unit']} vs 标准{sk['std_qty']}{sk['std_unit']}（比值{spec_ratio:.3f}∉[0.25,4.0]）跨规格误配"
        elif r['date'] < PROMO_DATE or r['status'] == '缺货' or st['stype'] == '个人C2C卖家':
            reasons = []
            if r['date'] < PROMO_DATE:
                reasons.append(f"快照日期{r['date']}<{PROMO_DATE}过期")
            if r['status'] == '缺货':
                reasons.append('状态缺货')
            if st['stype'] == '个人C2C卖家':
                reasons.append('个人C2C非正规店铺')
            clean_code = 'CLEAN-04'
            clean_reason = '；'.join(reasons)

        rows.append(dict(
            **r,
            sku_name=sk['name'],
            std_qty=sk['std_qty'],
            std_unit=sk['std_unit'],
            store_name=st['name'],
            store_type=st['stype'],
            fx=fx,
            sv_amt=sv_amt,
            sv_note=sv_note,
            fr_amt=fr_amt,
            fr_note=fr_note,
            seller_net_local=seller_net_local,
            pv_amt=pv_amt,
            pv_note=pv_note,
            buyer_landed_local=buyer_landed_local,
            spec_ratio=round(spec_ratio, 4),
            pack_mult=round(pack_mult, 4),
            seller_net_local_std=seller_net_local_std,
            buyer_landed_local_std=buyer_landed_local_std,
            seller_net_cny_std=seller_net_cny_std,
            buyer_landed_cny_std=buyer_landed_cny_std,
            clean_code=clean_code,
            clean_reason=clean_reason,
            anchor_cny=None,
        ))

    # 第二遍：计算各SKU销量≥10高销候选锚价，执行CLEAN-02无成交/刷单虚高剔除
    for s in SKUS:
        sku = s['sku']
        cands = [x['seller_net_cny_std'] for x in rows
                 if x['sku'] == sku and x['clean_code'] is None and x['sales30'] >= 10]
        if not cands:
            cands = [x['seller_net_cny_std'] for x in rows if x['sku'] == sku and x['clean_code'] is None]
        anchor = percentile_inc(cands, 0.5)
        for x in rows:
            if x['sku'] == sku:
                x['anchor_cny'] = anchor
                if x['clean_code'] is None:
                    if x['sales30'] == 0 or (x['sales30'] <= ZOMBIE_SALES_MAX and anchor and x['seller_net_cny_std'] > anchor * ZOMBIE_PRICE_RATIO):
                        x['clean_code'] = 'CLEAN-02'
                        if x['sales30'] == 0:
                            x['clean_reason'] = f"近30天销量=0（无成交僵尸标价），标准化净价{x['seller_net_cny_std']:.2f} vs 锚价{anchor:.2f}元"
                        else:
                            x['clean_reason'] = f"近30天销量={x['sales30']}≤{ZOMBIE_SALES_MAX}且净价{x['seller_net_cny_std']:.2f}>锚价{anchor:.2f}×1.50（刷单虚高）"

    for x in rows:
        x['valid'] = (x['clean_code'] is None)
        if x['valid']:
            x['clean_status'] = '保留有效'
            x['clean_reason'] = '通过SEA-04全部校验'
        else:
            x['clean_status'] = f"剔除({x['clean_code']})"
    return rows


RECORDS = evaluate_records()
VALID = [r for r in RECORDS if r['valid']]
DIRTY = [r for r in RECORDS if not r['valid']]


def mean_val(xs):
    return round(sum(xs) / len(xs), 2) if xs else None


def build_sku_summary():
    out = []
    for s in SKUS:
        sku = s['sku']
        reg = [r for r in VALID if r['sku'] == sku and r['win'] == '日常']
        pro = [r for r in VALID if r['sku'] == sku and r['win'] == '大促']
        reg_s = [r['seller_net_cny_std'] for r in reg]
        pro_s = [r['seller_net_cny_std'] for r in pro]
        pro_b = [r['buyer_landed_cny_std'] for r in pro]

        # 配对大促折扣深度：按同(国家, 履约仓)配对求均值后平均，无同仓配对则标N/A
        paired_depths = []
        sub_depths = []
        for country in ['SG', 'MY', 'TH']:
            for wh in ['本土仓', '跨境仓']:
                rc = [r['seller_net_cny_std'] for r in reg if r['country'] == country and r['wh'] == wh]
                pc = [r['seller_net_cny_std'] for r in pro if r['country'] == country and r['wh'] == wh]
                if rc and pc:
                    rm, pm = sum(rc) / len(rc), sum(pc) / len(pc)
                    paired_depths.append((rm - pm) / rm * 100.0)
        for r in pro:
            if r['seller_net_cny_std'] > 0:
                sub_depths.append((r['seller_net_cny_std'] - r['buyer_landed_cny_std']) / r['seller_net_cny_std'] * 100.0)

        tot_valid = len(reg) + len(pro)
        if tot_valid >= 4 and len(reg) >= 2 and len(pro) >= 2:
            conf = '高置信'
        elif len(reg) >= 1 and len(pro) >= 1:
            conf = '中置信'
        else:
            conf = '低置信'

        out.append(dict(
            sku=sku,
            name=s['name'],
            cat1=s['cat1'],
            std_desc=s['std_desc'],
            planned='/'.join(s['planned']),
            reg_n=len(reg),
            reg_p25=percentile_inc(reg_s, 0.25),
            reg_p50=percentile_inc(reg_s, 0.50),
            reg_p75=percentile_inc(reg_s, 0.75),
            reg_min=round(min(reg_s), 2) if reg_s else None,
            reg_max=round(max(reg_s), 2) if reg_s else None,
            pro_n=len(pro),
            pro_p25=percentile_inc(pro_s, 0.25),
            pro_p50=percentile_inc(pro_s, 0.50),
            pro_p75=percentile_inc(pro_s, 0.75),
            pro_buyer_p50=percentile_inc(pro_b, 0.50),
            paired_promo_depth_pct=round(sum(paired_depths) / len(paired_depths), 1) if paired_depths else None,
            platform_sub_depth_pct=round(sum(sub_depths) / len(sub_depths), 1) if sub_depths else 0.0,
            total_valid=tot_valid,
            confidence=conf,
        ))
    return out


def build_country_wh_summary():
    out = []
    for country in ['SG', 'MY', 'TH']:
        for wh in ['本土仓', '跨境仓']:
            reg = [r for r in VALID if r['country'] == country and r['wh'] == wh and r['win'] == '日常']
            pro = [r for r in VALID if r['country'] == country and r['wh'] == wh and r['win'] == '大促']
            reg_s = [r['seller_net_cny_std'] for r in reg]
            pro_s = [r['seller_net_cny_std'] for r in pro]
            pro_b = [r['buyer_landed_cny_std'] for r in pro]

            # 配对SKU折扣深度（避免跨SKU结构偏差）
            paired = []
            for s in SKUS:
                rc = [r['seller_net_cny_std'] for r in reg if r['sku'] == s['sku']]
                pc = [r['seller_net_cny_std'] for r in pro if r['sku'] == s['sku']]
                if rc and pc:
                    rm, pm = sum(rc) / len(rc), sum(pc) / len(pc)
                    paired.append((rm - pm) / rm * 100.0)

            mall_stores = sorted({r['store'] for r in reg + pro if r['store_type'] == '官方旗舰Mall'})

            # 本土仓相对同国跨境仓配对溢价率（仅在本土仓行计算）
            prem_pct = None
            if wh == '本土仓':
                prems = []
                for s in SKUS:
                    rl = [r['seller_net_cny_std'] for r in VALID
                          if r['country'] == country and r['wh'] == '本土仓' and r['win'] == '日常' and r['sku'] == s['sku']]
                    rcb = [r['seller_net_cny_std'] for r in VALID
                           if r['country'] == country and r['wh'] == '跨境仓' and r['win'] == '日常' and r['sku'] == s['sku']]
                    if rl and rcb:
                        l_p50 = percentile_inc(rl, 0.5)
                        cb_p50 = percentile_inc(rcb, 0.5)
                        prems.append((l_p50 - cb_p50) / cb_p50 * 100.0)
                if prems:
                    prem_pct = round(sum(prems) / len(prems), 1)

            out.append(dict(
                country=country,
                wh=wh,
                reg_n=len(reg),
                reg_p25=percentile_inc(reg_s, 0.25),
                reg_p50=percentile_inc(reg_s, 0.50),
                reg_p75=percentile_inc(reg_s, 0.75),
                pro_n=len(pro),
                pro_p25=percentile_inc(pro_s, 0.25),
                pro_p50=percentile_inc(pro_s, 0.50),
                pro_p75=percentile_inc(pro_s, 0.75),
                pro_buyer_p50=percentile_inc(pro_b, 0.50),
                paired_cnt=len(paired),
                paired_promo_depth_pct=round(sum(paired) / len(paired), 1) if paired else None,
                local_premium_pct=prem_pct,
                mall_count=len(mall_stores),
                mall_stores=mall_stores,
            ))
    return out


def build_local_gaps():
    """SEA-08 高毛利本土仓空隙识别（按SKU×国家逐对核验）。"""
    out = []
    for s in SKUS:
        sku = s['sku']
        for country in s['planned']:
            loc_reg = [r for r in VALID if r['sku'] == sku and r['country'] == country and r['wh'] == '本土仓' and r['win'] == '日常']
            loc_pro = [r for r in VALID if r['sku'] == sku and r['country'] == country and r['wh'] == '本土仓' and r['win'] == '大促']
            cb_reg = [r for r in VALID if r['sku'] == sku and r['country'] == country and r['wh'] == '跨境仓' and r['win'] == '日常']
            if not loc_reg or not cb_reg:
                continue
            loc_p50 = percentile_inc([r['seller_net_cny_std'] for r in loc_reg], 0.5)
            cb_p50 = percentile_inc([r['seller_net_cny_std'] for r in cb_reg], 0.5)
            prem_pct = round((loc_p50 - cb_p50) / cb_p50 * 100.0, 1)
            loc_pro_p50 = percentile_inc([r['seller_net_cny_std'] for r in loc_pro], 0.5) if loc_pro else None
            promo_depth = round((loc_p50 - loc_pro_p50) / loc_p50 * 100.0, 1) if loc_pro_p50 is not None else None
            mall_cnt = len({r['store'] for r in loc_reg + loc_pro if r['store_type'] == '官方旗舰Mall'})

            if prem_pct >= LOCAL_PREMIUM_THRESHOLD * 100 and mall_cnt <= MALL_COUNT_MAX:
                if promo_depth is not None and promo_depth <= PROMO_DEPTH_MAX * 100:
                    verdict = '命中高毛利本土仓空隙'
                    action = '优先布局本土海外仓/Mall官店，按本土P50锚定高毛利定价带'
                elif promo_depth is None:
                    verdict = '高溢价本土仓待验证(缺大促)'
                    action = '本土溢价显著但缺本土大促折扣验证，补采大促后定档'
                else:
                    verdict = '未命中(大促折扣过深)'
                    action = '大促降幅>15%，本土价格战偏烈'
            elif mall_cnt > MALL_COUNT_MAX:
                verdict = '未命中(本土官店已饱和)'
                action = f'虽溢价{prem_pct:.1f}%但已有{mall_cnt}家官方Mall卡位，避开正面硬刚'
            else:
                verdict = '未命中(本土溢价不足20%)'
                action = '跨境运费推高跨境基准或价差偏薄，暂不建议重投入本土备货'

            out.append(dict(
                sku=sku,
                name=s['name'],
                country=country,
                loc_reg_p50=loc_p50,
                cb_reg_p50=cb_p50,
                premium_pct=prem_pct,
                loc_pro_p50=loc_pro_p50,
                promo_depth_pct=promo_depth,
                mall_count=mall_cnt,
                verdict=verdict,
                action=action,
            ))
    return out


def build_rescrape_gaps():
    """SEA-07 需补采样本缺口清单（覆盖所有16个拟首发SKU×国家组合）。"""
    out = []
    for s in SKUS:
        sku = s['sku']
        for country in s['planned']:
            all_sc = [r for r in RECORDS if r['sku'] == sku and r['country'] == country]
            val_sc = [r for r in VALID if r['sku'] == sku and r['country'] == country]
            dirty_sc = [r for r in DIRTY if r['sku'] == sku and r['country'] == country]
            reg_n = sum(1 for r in val_sc if r['win'] == '日常')
            pro_n = sum(1 for r in val_sc if r['win'] == '大促')
            loc_n = sum(1 for r in val_sc if r['wh'] == '本土仓')
            cb_n = sum(1 for r in val_sc if r['wh'] == '跨境仓')

            reasons = []
            if len(val_sc) < 2:
                reasons.append(f'有效样本仅{len(val_sc)}条(<2)')
            if pro_n == 0:
                reasons.append('缺失大促窗口样本')
            if reg_n == 0:
                reasons.append('缺失日常窗口样本')
            if loc_n == 0:
                reasons.append('缺失本土仓样本')
            if dirty_sc:
                dtags = ','.join(f"{d['rec']}({d['clean_code']})" for d in dirty_sc)
                reasons.append(f'原始样本被清洗剔除:{dtags}')

            if len(val_sc) < 2 or pro_n == 0 or reg_n == 0 or loc_n == 0:
                priority = 'P0-紧急补采' if len(val_sc) == 0 else ('P1-缺口补采' if len(val_sc) < 2 or pro_n == 0 else 'P2-补齐本土仓')
                out.append(dict(
                    sku=sku,
                    name=s['name'],
                    country=country,
                    raw_n=len(all_sc),
                    valid_n=len(val_sc),
                    reg_n=reg_n,
                    pro_n=pro_n,
                    loc_n=loc_n,
                    cb_n=cb_n,
                    priority=priority,
                    gap_reason='；'.join(reasons),
                ))
    return out


SKU_SUM = build_sku_summary()
CWH_SUM = build_country_wh_summary()
LOCAL_GAPS = build_local_gaps()
RESCRAPE_GAPS = build_rescrape_gaps()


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
# 5份附件生成
# ============================================================
def generate_attachments():
    # 附件01：东南亚拟首发SKU与规格口径表
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sku_rows = [[s['sku'], s['name'], s['cat1'], s['cat2'], s['std_qty'], s['std_unit'],
                 s['std_desc'], '/'.join(s['planned']), s['note']] for s in SKUS]
    write_table(wb, '拟首发SKU主数据', f'棉朵BloomBaby 2026东南亚站拟首发8核心SKU清单（基准日{ANCHOR_DATE}）',
                ['SKU编码', '商品名称', '一级类目', '二级类目', '标准规格数量', '标准单位',
                 '标准包装描述', '拟首发目标站点', '规格换算边界说明'],
                sku_rows, [12, 20, 10, 12, 14, 10, 28, 16, 46])
    write_table(wb, '规格换算与误配口径', '包装规格归一化与跨规格误配剔除口径（SEA-05 / CLEAN-03）',
                ['规则项目', '公式/阈值', '说明'], [
                    ['标准化乘数', 'Pack_Multiplier = 标准规格数量 ÷ 竞品实售规格数量', '如NB-DB01标准54片，竞品售108片箱装则乘数=0.50'],
                    ['有效比值区间', '实售规格数量 ÷ 标准规格数量 ∈ [0.25, 4.00]', '覆盖常见单包/双包/3包/6包及300ml→500ml大瓶规格'],
                    ['跨规格误配剔除', '比值 < 0.25 或 > 4.00 判定为 CLEAN-03 并剔除', '如20抽便携湿巾对240抽家庭装(0.083)、10ml试用品对50ml正装(0.20)'],
                    ['拟首发目标网格', '8个SKU × 各2个拟首发国家 = 16个SKU-国家网格', '用于SEA-07补采缺口核查'],
                ], [18, 48, 52])
    wb.save(os.path.join(ATT, '附件01_东南亚拟首发SKU与规格口径表.xlsx'))

    # 附件02：东南亚三国双平台采价明细（42条）
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    raw_rows = [[r['rec'], r['date'], r['win'], r['country'], r['platform'], r['cur'],
                 r['store'], r['wh'], r['sku'], r['title'], r['act_qty'], r['unit'],
                 r['disp'], r['sv'], r['pv'], r['free'], r['limit'], r['tag'],
                 r['sales30'], r['status']] for r in RECORDS]
    write_table(wb, '原始采价明细', f'东南亚SG/MY/TH Shopee与Lazada双窗口采价明细（共{len(RECORDS)}条）',
                ['采价编号', '采集日期', '时间窗口', '国家', '平台', '币种', '店铺ID', '履约仓类型',
                 'SKU编码', '竞品标题摘要', '实售规格数量', '规格单位', '页面展示价(本币)',
                 '店铺券编号', '平台券编号', '含免邮标签', '限购件数', '活动标签', '近30天销量', '在售状态'],
                raw_rows, [10, 12, 8, 8, 10, 8, 12, 10, 10, 38, 12, 8, 14, 15, 18, 10, 10, 14, 12, 10])
    write_table(wb, '采价字段口径', '采价明细字段与双时间窗口定义（SEA-01）',
                ['字段', '口径说明'], [
                    ['时间窗口', f'大促={PROMO_DATE}（双11峰值日）；日常={REGULAR_WINDOW}（大促回落稳态期）；严禁跨窗口混算'],
                    ['页面展示价', 'Shopee/Lazada 商品SKU页当前展示单件/单组标价（未扣店铺券与平台券，未含额外运费）'],
                    ['店铺券编号', '商家自担优惠券编号，对应附件03商家券规则表；未达使用门槛时单件折让记为0'],
                    ['平台券编号', '平台出资补贴券/Coins返现编号，对应附件03平台券规则表；仅从消费者到手价扣除，不压低卖家净价'],
                    ['含免邮标签', '「是」表示商家包邮或平台免邮券直接覆盖，单件运费补齐=0；「否」需按附件03免邮门槛核验'],
                    ['限购件数/活动标签', '限购1件或标明限前N件秒杀的样本触发CLEAN-01引流价剔除'],
                ], [18, 88])
    wb.save(os.path.join(ATT, '附件02_东南亚三国双平台采价明细.xlsx'))

    # 附件03：东南亚三币种汇率与券补贴运费规则表
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fx_rows = [
        ['SGD', '新加坡元', 'CNY', FX_RATES['SGD'], '2025-11跨境结算基准均值', 'Seller_Net_CNY_Std = round(Seller_Net_Local_Std × 5.32, 2)'],
        ['MYR', '马来西亚林吉特', 'CNY', FX_RATES['MYR'], '2025-11跨境结算基准均值', 'Seller_Net_CNY_Std = round(Seller_Net_Local_Std × 1.62, 2)'],
        ['THB', '泰铢', 'CNY', FX_RATES['THB'], '2025-11跨境结算基准均值', 'Seller_Net_CNY_Std = round(Seller_Net_Local_Std × 0.208, 2)'],
    ]
    write_table(wb, '基准汇率表', '东南亚三币种→CNY统一基准汇率（SEA-02）',
                ['源币种', '币种名称', '目标币种', '基准汇率', '生效期', '折算公式'],
                fx_rows, [10, 16, 10, 12, 24, 56])
    v_rows = [[k, v[0], v[1], v[2], v[3], v[4], v[5],
               '是（计入卖家净价扣减）' if v[0] == '商家' else ('否（仅消费者到手价扣减）' if v[0] == '平台' else '不适用'),
               v[6]] for k, v in VOUCHERS.items()]
    write_table(wb, '平台与店铺券规则表', '商家店铺券 vs 平台补贴券拆分规则（SEA-03）',
                ['券编号', '承担方', '币种', '使用门槛(本币)', '折扣类型', '面额或比例',
                 '封顶金额(本币)', '是否压低卖家净价', '执行说明'],
                v_rows, [18, 10, 8, 14, 10, 12, 14, 22, 48])
    fr_rows = [[k[0], k[1], k[2], v[0], v[1],
                f'若含免邮标签=是 或 页面展示价≥{v[0]:.2f}则加0，否则加{v[1]:.2f}']
               for k, v in FREIGHT_RULES.items()]
    write_table(wb, '免邮门槛与基础运费表', '分国家×平台×履约仓免邮门槛与基础运费（SEA-03）',
                ['国家', '平台', '履约仓类型', '免邮门槛(本币)', '未达基础运费(本币)', '运费归一化公式'],
                fr_rows, [8, 10, 12, 16, 18, 56])
    wb.save(os.path.join(ATT, '附件03_东南亚三币种汇率与券补贴运费规则表.xlsx'))

    # 附件04：竞品店铺类型履约仓与销量快照表
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    st_rows = [[s['id'], s['name'], s['country'], s['platform'], s['stype'], s['wh'],
                s['rating'], s['followers'], s['months'], s['orders30'], s['flag']] for s in STORES]
    write_table(wb, '竞品店铺档案与快照', f'东南亚SG/MY/TH监测竞品店铺档案（共{len(STORES)}家）',
                ['店铺ID', '店铺名称', '国家', '平台', '店铺类型', '默认履约仓',
                 '店铺评分', '粉丝数', '开店时长(月)', '近30天店铺总单量', '风险标记'],
                st_rows, [12, 24, 8, 10, 16, 12, 10, 10, 14, 16, 22])
    write_table(wb, '店铺分级与合规口径', '店铺类型分级与风险剔除口径（SEA-04 / SEA-08）',
                ['店铺类型', '合规/采价处理', '业务含义'], [
                    ['官方旗舰Mall', '保留有效；计入SEA-08本土Mall供给密度', 'Shopee Mall / LazMall 官方旗舰或品牌直营店，高品牌背书与高毛利锚'],
                    ['品牌授权优选', '保留有效；属常规正规竞争参照', 'Preferred / 本地授权经销商，主要承担本土仓常规铺货与活动'],
                    ['普通跨境铺货', '保留有效；跨境仓直发主阵地', '中国内地跨境直邮店铺，时效7-15天，常以低标价竞争'],
                    ['个人C2C卖家', '触发CLEAN-04剔除', '个人闲置/无正规资质卖家，价格随机性强不可作为品牌首发定价参照'],
                ], [18, 32, 62])
    wb.save(os.path.join(ATT, '附件04_竞品店铺类型履约仓与销量快照表.xlsx'))

    # 附件05：东南亚双价带采价清洗与分层口径
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['SEA-01', '双窗口严格分离', f'大促窗口={PROMO_DATE}，日常窗口={REGULAR_WINDOW}。两个窗口必须独立建档与分位数统计，严禁把大促秒杀底价混入日常定价锚。', '双轨输出'],
        ['SEA-02', '三币种基准汇率', f'统一折算CNY：SGD×{FX_RATES["SGD"]}、MYR×{FX_RATES["MYR"]}、THB×{FX_RATES["THB"]}；先在本币下完成规格归一化保留2位小数，再乘汇率保留2位小数。', '总部横向对齐'],
        ['SEA-03', '券补贴拆分与运费归集', '卖家净价=页面展示价-有效店铺券+单件运费补齐（平台券不从卖家净价扣除）；消费者到手价=max(0, 卖家净价-有效平台券)。店铺券与平台券均须满足门槛方生效。', '防止错把平台补贴当卖家降价'],
        ['SEA-04', '四类脏数据清洗', '依次剔除CLEAN-01限购秒杀、CLEAN-03跨规格误配、CLEAN-04过期/缺货/个人C2C店；再以SKU高销(销量≥10)样本中位数为锚剔除CLEAN-02无成交/刷单虚高价。', '全流程可审计'],
        ['SEA-05', '包装规格归一化', '标准化乘数=标准规格数量÷实售规格数量；有效规格比值∈[0.25, 4.00]；标准化本币净价=round(卖家净价×标准化乘数, 2)。', '同规格对齐'],
        ['SEA-06', '双价带分位与大促深度', '分位数采用Excel PERCENTILE.INC线性插值(pos=p×(n-1))输出P25/P50/P75；大促平均折扣深度按同(SKU,国家,履约仓)配对求均值对比，避免跨SKU结构偏差。', '配对口径'],
        ['SEA-07', '置信度与补采缺口', '按SKU评估：有效≥4且日常≥2且大促≥2为高置信；双窗口均有样本但任一窗口仅1条(或总2~3条)为中置信；其余低置信。对16个拟首发SKU×国家网格，有效<2或缺失大促/日常/本土仓均列入补采清单。', '覆盖缺口'],
        ['SEA-08', '高毛利本土仓空隙', '同时满足：(1)本土仓日常P50较跨境仓日常P50溢价率≥20.0%；(2)本土有效官方旗舰Mall数≤1；(3)本土大促配对折扣深度≤15.0%（缺本土大促则标待验证）。', '本土化选品卡位'],
    ]
    write_table(wb, '采价清洗与分层规则总表', '东南亚双价带采价清洗与分层规则 SEA-01~08',
                ['规则编号', '规则名称', '规则正文', '执行目的'], rules, [12, 22, 92, 26])
    write_table(wb, '脏数据清洗阈值速查', 'SEA-04 四类脏数据判定阈值明细',
                ['清洗代码', '异常类型', '精确判定阈值', '处置动作'], [
                    ['CLEAN-01', '限购秒杀引流价', '限购件数==1 或 活动标签含「秒杀」', '剔除（不计入P25/P50/P75）'],
                    ['CLEAN-02', '刷单虚高/僵尸价', '近30天销量==0 或 (近30天销量≤3 且 标准化CNY净价 > 同SKU高销锚价×1.50)', '剔除（高销锚=销量≥10有效样本中位）'],
                    ['CLEAN-03', '跨包装规格误配', '实售规格数量÷标准规格数量 < 0.25 或 > 4.00', '剔除（避免试用装/小样扭曲单价）'],
                    ['CLEAN-04', '过期/缺货/非正规店', f'采集日期<{PROMO_DATE} 或 在售状态==缺货 或 店铺类型==个人C2C卖家', '剔除（防过期与非标干扰）'],
                ], [12, 18, 68, 34])
    write_table(wb, '置信度与空隙判定阈值', 'SEA-07 置信度/补采 与 SEA-08 本土仓空隙阈值',
                ['判定模块', '等级/结果', '精确判定条件'], [
                    ['SKU置信度', '高置信', '该SKU有效样本数 ≥ 4 且 日常有效 ≥ 2 且 大促有效 ≥ 2'],
                    ['SKU置信度', '中置信', '该SKU日常与大促双窗口均 ≥ 1 但未达高置信条件（如某窗口仅1条单点支撑）'],
                    ['SKU置信度', '低置信', '该SKU有效样本数 ≤ 1 或 缺失任一时间窗口'],
                    ['补采缺口', 'P0-紧急补采', '拟首发(SKU,国家)组合有效样本数 == 0'],
                    ['补采缺口', 'P1-缺口补采', '拟首发(SKU,国家)组合有效样本数 == 1 或 缺失大促/日常窗口'],
                    ['补采缺口', 'P2-补齐本土仓', '拟首发(SKU,国家)组合有效≥2但缺失本土仓样本'],
                    ['本土仓空隙', '命中高毛利空隙', '本土溢价率≥20.0% 且 本土官方Mall≤1家 且 本土大促折扣深度≤15.0%'],
                    ['本土仓空隙', '高溢价待验证', '本土溢价率≥20.0% 且 本土官方Mall≤1家，但缺失本土大促对比样本'],
                ], [16, 18, 72])
    write_table(wb, '台账留痕字段字典', '可审计台账必备字段字典',
                ['字段', '必填', '说明'], [
                    ['采价编号/时间窗口', '是', '对应附件02唯一编号与日常/大促双轨分类'],
                    ['店铺券/平台券扣减', '是', '严格区分商家让利与平台补贴，注明门槛未达状态'],
                    ['运费补齐金额', '是', '未达免邮门槛按附件03补足单件基础运费'],
                    ['标准化乘数与CNY价', '是', '统一折算标准规格并按SGD5.32/MYR1.62/THB0.208转CNY'],
                    ['清洗状态与命中代码', '是', '保留有效 / 剔除(CLEAN-01~04)及精确原因'],
                    ['双价带P25/P50/P75', '是', '按日常与大促分轨道输出，严禁混算'],
                    ['空隙与补采结论', '是', '按SEA-07/SEA-08输出判定路径'],
                ], [22, 10, 74])
    wb.save(os.path.join(ATT, '附件05_东南亚双价带采价清洗与分层口径.xlsx'))


# ============================================================
# 交付物：东南亚市场双价带采价与清洗台账（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 清洗与还原明细（42行全留痕）
    s1_rows = [[
        r['rec'], r['date'], r['win'], r['country'], r['platform'], r['wh'], r['sku'],
        r['store'], r['store_type'], r['act_qty'], r['std_qty'], r['pack_mult'],
        r['cur'], r['disp'], r['sv_amt'], r['fr_amt'], r['seller_net_local'],
        r['pv_amt'], r['buyer_landed_local'], r['seller_net_local_std'],
        r['seller_net_cny_std'], r['buyer_landed_cny_std'],
        r['clean_status'], r['clean_reason']
    ] for r in RECORDS]
    write_table(wb, '清洗与还原明细', f'42条采价记录清洗、拆券、补邮、规格归一化与CNY还原明细（有效{len(VALID)}/剔除{len(DIRTY)}）',
                ['采价编号', '采集日期', '时间窗口', '国家', '平台', '履约仓', 'SKU编码',
                 '店铺ID', '店铺类型', '实售规格', '标准规格', '规格乘数',
                 '币种', '页面展示价', '店铺券扣减', '运费补齐', '卖家净价(本币)',
                 '平台券补贴', '消费者到手(本币)', '标准化卖家净价(本币)',
                 '标准化卖家净价(CNY)', '标准化到手价(CNY)', '清洗状态', '判定依据'],
                s1_rows, [10, 12, 8, 6, 8, 8, 10, 11, 14, 9, 9, 9, 6, 10, 10, 9, 13, 10, 14, 15, 15, 14, 16, 48])

    # Sheet 2: 双窗口SKU价带对比
    s2_rows = []
    for row in SKU_SUM:
        s2_rows.append([
            row['sku'], row['name'], row['cat1'], row['std_desc'], row['planned'],
            row['reg_n'], row['reg_p25'], row['reg_p50'], row['reg_p75'],
            row['pro_n'], row['pro_p25'], row['pro_p50'], row['pro_p75'],
            row['pro_buyer_p50'],
            f"{row['paired_promo_depth_pct']:.1f}%" if row['paired_promo_depth_pct'] is not None else '无配对',
            f"{row['platform_sub_depth_pct']:.1f}%",
            row['total_valid'], row['confidence']
        ])
    write_table(wb, '双窗口SKU价带对比', '8核心SKU日常锚价 vs 双11大促价带对比（CNY标准化卖家净价口径，P25/P50/P75）',
                ['SKU编码', '商品名称', '类目', '标准规格', '拟首发站点',
                 '日常有效数', '日常P25(CNY)', '日常P50(CNY)', '日常P75(CNY)',
                 '大促有效数', '大促P25(CNY)', '大促P50(CNY)', '大促P75(CNY)',
                 '大促消费者到手P50', '配对大促折扣深度', '大促平台补贴深度', '有效合计', '置信度评级'],
                s2_rows, [10, 18, 9, 24, 12, 10, 12, 12, 12, 10, 12, 12, 12, 15, 14, 14, 9, 11])

    # Sheet 3: 国家与履约仓分层
    s3_rows = []
    for row in CWH_SUM:
        s3_rows.append([
            row['country'], row['wh'],
            row['reg_n'], row['reg_p25'], row['reg_p50'], row['reg_p75'],
            row['pro_n'], row['pro_p25'], row['pro_p50'], row['pro_p75'],
            row['pro_buyer_p50'], row['paired_cnt'],
            f"{row['paired_promo_depth_pct']:.1f}%" if row['paired_promo_depth_pct'] is not None else '无配对',
            f"{row['local_premium_pct']:.1f}%" if row['local_premium_pct'] is not None else '—',
            row['mall_count']
        ])
    write_table(wb, '国家与履约仓分层', 'SG/MY/TH × 本土仓/跨境仓 双价带分布、配对大促深度与本土溢价',
                ['国家', '履约仓类型', '日常有效数', '日常P25(CNY)', '日常P50(CNY)', '日常P75(CNY)',
                 '大促有效数', '大促P25(CNY)', '大促P50(CNY)', '大促P75(CNY)',
                 '大促消费者到手P50', '同SKU配对数', '配对大促折扣深度', '本土仓日常溢价率', '本土Mall竞品数'],
                s3_rows, [8, 12, 10, 12, 12, 12, 10, 12, 12, 12, 15, 11, 15, 15, 14])

    # Sheet 4: 高毛利本土仓空隙与缺口
    gap_rows = []
    for g in LOCAL_GAPS:
        gap_rows.append([
            '本土仓空隙评估', g['sku'], g['name'], g['country'],
            f"本土日常P50={g['loc_reg_p50']:.2f} vs 跨境日常P50={g['cb_reg_p50']:.2f}（溢价+{g['premium_pct']:.1f}%）",
            f"大促折扣={g['promo_depth_pct']:.1f}%" if g['promo_depth_pct'] is not None else '缺本土大促样本',
            f"本土Mall数={g['mall_count']}",
            g['verdict'], g['action']
        ])
    for r in RESCRAPE_GAPS:
        gap_rows.append([
            '样本缺口补采', r['sku'], r['name'], r['country'],
            f"原始{r['raw_n']}条→有效{r['valid_n']}条（日常{r['reg_n']}/大促{r['pro_n']}）",
            f"本土仓{r['loc_n']}条/跨境仓{r['cb_n']}条",
            r['priority'],
            '列入补采清单', r['gap_reason']
        ])
    write_table(wb, '高毛利本土仓空隙与缺口', 'SEA-08 高毛利本土仓空隙识别 & SEA-07 需补采样本缺口清单',
                ['评估模块', 'SKU编码', '商品名称', '国家', '核心价格/样本对比', '大促/仓别情况',
                 'Mall数/优先级', '判定结果', '处置建议/缺口原因'],
                gap_rows, [16, 10, 18, 8, 42, 20, 15, 22, 48])

    # Sheet 5: 异常清洗与边界判例
    case_rows = []
    for d in DIRTY:
        case_rows.append([d['rec'], d['clean_code'], d['sku'], d['country'], d['win'],
                          f"{d['disp']} {d['cur']}", f"{d['seller_net_cny_std']:.2f} CNY", d['clean_reason']])
    # 追加4条关键边界判例（保留有效但含特殊规则处理）
    case_rows.append(['REC-16', '边界-券门槛未达', 'FW-80', 'TH', '日常', '229.00 THB', '47.63 CNY',
                      '店铺券SV-TH-30OFF250需满250 THB可用，单价229未达门槛，按SEA-03单件店铺券扣减=0（避免虚低至199 THB）'])
    case_rows.append(['REC-22', '边界-券门槛未达', 'BF-150', 'TH', '日常', '245.00 THB', '50.96 CNY',
                      '店铺券SV-TH-20OFF250需满250 THB可用，单价245未达门槛，单件店铺券扣减=0'])
    case_rows.append(['REC-35', '边界-运费反超消差', 'CM-50', 'MY', '日常', '16.50 MYR', '34.51 CNY',
                      '未达Lazada MY跨境20MYR免邮门槛，补齐运费4.80 MYR后折算34.51 CNY，使MY本土溢价缩窄至7.5%(<20%)'])
    case_rows.append(['REC-03/08等', '边界-平台券剥离', '全大促保留样本', 'SG/MY/TH', '大促', '多笔', '平台券单独列示',
                      '双11平台12%-15%补贴券由平台出资，仅计入消费者到手价而不计入卖家净价压低，保障卖家定价锚不失真'])
    write_table(wb, '异常清洗与边界判例', '8条脏数据剔除记录 + 4类边界判定说明',
                ['采价编号', '清洗/判例代码', 'SKU', '国家', '窗口', '页面展示价', '标准化卖家净价', '规则判定详情'],
                case_rows, [12, 16, 12, 10, 8, 14, 16, 72])

    # Sheet 6: 口径与规则核验
    cal_rows = [
        ['SEA-01', '双窗口分离', f'大促({PROMO_DATE})与日常({REGULAR_WINDOW})完全隔离统计；大促有效{sum(1 for r in VALID if r["win"]=="大促")}条，日常有效{sum(1 for r in VALID if r["win"]=="日常")}条'],
        ['SEA-02', '三币种汇率', f'SGD={FX_RATES["SGD"]}, MYR={FX_RATES["MYR"]}, THB={FX_RATES["THB"]}，与附件03一致'],
        ['SEA-03', '券与运费拆分', '商家券扣减卖家净价；平台券仅扣减消费者到手价；未达门槛店铺券记0；未免邮且未达门槛加基础运费'],
        ['SEA-04', '脏数据清洗', f'42条原始采价中保留有效{len(VALID)}条，剔除{len(DIRTY)}条（CLEAN-01×2 / CLEAN-02×2 / CLEAN-03×2 / CLEAN-04×2）'],
        ['SEA-05', '包装规格归一化', '乘数=标准规格÷实售规格，[0.25, 4.00]外剔除；覆盖108片/88片/480抽/300ml/500ml多规格对齐'],
        ['SEA-06', '分位数与配对折扣', 'P25/P50/P75采用PERCENTILE.INC线性插值；大促折扣按同SKU×国家×履约仓配对计算'],
        ['SEA-07', '置信度与补采', f'8个SKU中高置信{sum(1 for x in SKU_SUM if x["confidence"]=="高置信")}个、中置信{sum(1 for x in SKU_SUM if x["confidence"]=="中置信")}个；16个拟首发网格中识别出{len(RESCRAPE_GAPS)}个需补采缺口'],
        ['SEA-08', '高毛利本土仓空隙', f'命中{sum(1 for g in LOCAL_GAPS if g["verdict"]=="命中高毛利本土仓空隙")}个空隙（NB-DB01 SG/BS-300 SG/BF-150 MY/TK-100 TH）+ 1个待大促验证（FW-80 SG）'],
        ['数据血缘', '端到端可复算', 'SKU与网格←附件01；原始采价←附件02；汇率/券/运费←附件03；店铺类型←附件04；清洗与空隙口径←附件05'],
    ]
    write_table(wb, '口径与规则核验', 'SEA-01~08 执行核验与数据血缘说明',
                ['规则/口径', '名称', '核验结论与血缘说明'], cal_rows, [14, 20, 92])

    wb.save(os.path.join(DEL, '东南亚市场双价带采价与清洗台账.xlsx'))


def build_stats():
    dirty_by_code = {}
    for code in ['CLEAN-01', 'CLEAN-02', 'CLEAN-03', 'CLEAN-04']:
        dirty_by_code[code] = [r['rec'] for r in DIRTY if r['clean_code'] == code]

    valid_reg = [r for r in VALID if r['win'] == '日常']
    valid_pro = [r for r in VALID if r['win'] == '大促']

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 东南亚新市场(SG/MY/TH)双11-双12大促与日常双价带采集',
        anchor_date=ANCHOR_DATE,
        windows=dict(promo=PROMO_DATE, regular=REGULAR_WINDOW),
        fx_rates=FX_RATES,
        counts=dict(
            raw_total=len(RECORDS),
            valid_total=len(VALID),
            valid_regular=len(valid_reg),
            valid_promo=len(valid_pro),
            dirty_total=len(DIRTY),
            dirty_by_code=dirty_by_code,
            skus=len(SKUS),
            stores=len(STORES),
            planned_grid=sum(len(s['planned']) for s in SKUS),
        ),
        sku_summary=SKU_SUM,
        country_wh_summary=CWH_SUM,
        local_gaps=LOCAL_GAPS,
        rescrape_gaps=RESCRAPE_GAPS,
        boundary_records={
            r['rec']: dict(
                sku=r['sku'], country=r['country'], win=r['win'], wh=r['wh'],
                disp=r['disp'], cur=r['cur'], sv_amt=r['sv_amt'], fr_amt=r['fr_amt'],
                pv_amt=r['pv_amt'], seller_net_local=r['seller_net_local'],
                buyer_landed_local=r['buyer_landed_local'],
                pack_mult=r['pack_mult'],
                seller_net_cny_std=r['seller_net_cny_std'],
                buyer_landed_cny_std=r['buyer_landed_cny_std'],
                clean_status=r['clean_status'],
                clean_reason=r['clean_reason'],
            ) for r in RECORDS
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
    print('raw=', stats['counts']['raw_total'],
          'valid=', stats['counts']['valid_total'],
          '(reg=', stats['counts']['valid_regular'], 'pro=', stats['counts']['valid_promo'], ')',
          'dirty=', stats['counts']['dirty_total'], stats['counts']['dirty_by_code'])
    print('\n--- SKU SUMMARY ---')
    for s in SKU_SUM:
        print(s['sku'], s['name'], 'reg(n/p25/p50/p75)=', s['reg_n'], s['reg_p25'], s['reg_p50'], s['reg_p75'],
              'pro(n/p25/p50/p75/buyer50)=', s['pro_n'], s['pro_p25'], s['pro_p50'], s['pro_p75'], s['pro_buyer_p50'],
              'depth%=', s['paired_promo_depth_pct'], 'sub%=', s['platform_sub_depth_pct'], s['confidence'])
    print('\n--- COUNTRY x WH ---')
    for c in CWH_SUM:
        print(c['country'], c['wh'], 'reg(n/p25/p50/p75)=', c['reg_n'], c['reg_p25'], c['reg_p50'], c['reg_p75'],
              'pro(n/p25/p50/p75/buyer50)=', c['pro_n'], c['pro_p25'], c['pro_p50'], c['pro_p75'], c['pro_buyer_p50'],
              'depth%=', c['paired_promo_depth_pct'], 'prem%=', c['local_premium_pct'], 'mall=', c['mall_count'])
    print('\n--- LOCAL GAPS ---')
    for g in LOCAL_GAPS:
        print(g['sku'], g['country'], 'loc=', g['loc_reg_p50'], 'cb=', g['cb_reg_p50'],
              'prem%=', g['premium_pct'], 'promo%=', g['promo_depth_pct'], 'mall=', g['mall_count'], '->', g['verdict'])
    print('\n--- RESCRAPE GAPS ---')
    for r in RESCRAPE_GAPS:
        print(r['sku'], r['country'], 'raw/val=', r['raw_n'], r['valid_n'], r['priority'], r['gap_reason'])


if __name__ == '__main__':
    main()
