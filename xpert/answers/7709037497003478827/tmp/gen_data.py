#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037497003478827 采集目标市场价格（P2 meta_hit=false）
# 场景：棉朵BloomBaby欧洲四国（DE/FR/IT/UK）含税价跨站采集与本地货币/VAT剔除净价对标。
# 基准日：2025-11-14（有效采价窗 2025-11-08 ~ 2025-11-14，泛欧定价对齐前跨站比价复盘）。
# 覆盖：10个棉朵BloomBaby母婴SKU × 44条欧洲Amazon及本土母婴垂类站原始采集样本。
# 与T2（北美纯USD日销/隐性券清洗）、T7（东南亚SG/MY/TH三币种大促双价带）完全差异化。
# 产出：attachments/ 5份xlsx + deliverables/ 1份xlsx + tmp/stats.json。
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

TID = '7709037497003478827'
BENCH_DATE = '2025-11-14'
WINDOW_START = '2025-11-08'  # 近7日有效采价窗口下界（含）
ARBITRAGE_THRESHOLD = 0.12   # 跨国净价差 >12% 触发窜货套利预警
MIN_COUNTRY_SAMPLES = 3      # 国家/SKU有效样本不足(<3条)阈值

# 汇率政策（2025-11-14锁定，来源：EUR/CNY=7.80，GBP/CNY=9.15 -> GBP/EUR=1.1731）
FX_CNY = {'EUR': 7.8000, 'GBP': 9.1500}
FX_TO_EUR = {'EUR': 1.0000, 'GBP': 1.1731}

COUNTRIES = ['DE', 'FR', 'IT', 'UK']

# 国家 × VAT分类标签 税率表（显式固化于附件03与附件05）
VAT_RATES = {
    ('DE', '标准母婴用品'): 0.19,
    ('DE', '安全座椅'): 0.19,
    ('DE', '婴童睡袋服饰'): 0.19,
    ('DE', '婴幼儿辅食'): 0.07,
    ('FR', '标准母婴用品'): 0.20,
    ('FR', '安全座椅'): 0.20,
    ('FR', '婴童睡袋服饰'): 0.20,
    ('FR', '婴幼儿辅食'): 0.055,
    ('IT', '标准母婴用品'): 0.22,
    ('IT', '安全座椅'): 0.22,
    ('IT', '婴童睡袋服饰'): 0.22,
    ('IT', '婴幼儿辅食'): 0.10,
    ('UK', '标准母婴用品'): 0.20,
    ('UK', '安全座椅'): 0.05,
    ('UK', '婴童睡袋服饰'): 0.00,
    ('UK', '婴幼儿辅食'): 0.00,
}

# 10个棉朵BloomBaby欧洲对标SKU主数据
SKUS = [
    dict(sku='NB-DB01', name='纸尿裤日用NB', cat1='消耗品', vat_cat='标准母婴用品',
         base_pack='44片/包', base_qty=44, pack_unit='片',
         std_unit='每100片', std_base=100, pan_eu='是'),
    dict(sku='FW-80', name='婴儿湿巾80抽', cat1='消耗品', vat_cat='标准母婴用品',
         base_pack='80抽/包', base_qty=80, pack_unit='抽',
         std_unit='每100抽', std_base=100, pan_eu='是'),
    dict(sku='BF-150', name='防胀气奶瓶150ml', cat1='喂养', vat_cat='标准母婴用品',
         base_pack='1支/盒', base_qty=1, pack_unit='支',
         std_unit='每支', std_base=1, pan_eu='是'),
    dict(sku='FM-02', name='辅食料理机', cat1='喂养', vat_cat='标准母婴用品',
         base_pack='1台/套', base_qty=1, pack_unit='台',
         std_unit='每台', std_base=1, pan_eu='否'),
    dict(sku='BS-300', name='二类婴儿洗发沐浴', cat1='洗护', vat_cat='标准母婴用品',
         base_pack='300ml/瓶', base_qty=300, pack_unit='ml',
         std_unit='每100ml', std_base=100, pan_eu='是'),
    dict(sku='CM-50', name='护臀膏50ml', cat1='洗护', vat_cat='标准母婴用品',
         base_pack='50ml/支', base_qty=50, pack_unit='ml',
         std_unit='每100ml', std_base=100, pan_eu='是'),
    dict(sku='CS-200', name='提篮式安全座椅', cat1='出行装备', vat_cat='安全座椅',
         base_pack='1台/件', base_qty=1, pack_unit='台',
         std_unit='每台', std_base=1, pan_eu='是'),
    dict(sku='BB-1000', name='轻便婴儿车', cat1='出行装备', vat_cat='标准母婴用品',
         base_pack='1台/件', base_qty=1, pack_unit='台',
         std_unit='每台', std_base=1, pan_eu='否'),
    dict(sku='SW-01', name='防惊跳睡袋', cat1='家居', vat_cat='婴童睡袋服饰',
         base_pack='1件/条', base_qty=1, pack_unit='件',
         std_unit='每件', std_base=1, pan_eu='是'),
    dict(sku='FC-400', name='婴幼儿有机高铁米粉400g', cat1='辅食', vat_cat='婴幼儿辅食',
         base_pack='400g/盒', base_qty=400, pack_unit='g',
         std_unit='每100g', std_base=100, pan_eu='是'),
]
SKU_MAP = {s['sku']: s for s in SKUS}

SITES = [
    ('Amazon DE', '综合电商平台', 'DE', 'EUR', '核心主站'),
    ('Windeln.de', '本土母婴垂类站', 'DE', 'EUR', '垂类重点站'),
    ('BabyOne.de', '本土母婴垂类站', 'DE', 'EUR', '垂类重点站'),
    ('Amazon FR', '综合电商平台', 'FR', 'EUR', '核心主站'),
    ('Vertbaudet.fr', '本土母婴垂类站', 'FR', 'EUR', '垂类重点站'),
    ('Aubert.fr', '本土母婴垂类站', 'FR', 'EUR', '垂类重点站'),
    ('Amazon IT', '综合电商平台', 'IT', 'EUR', '核心主站'),
    ('Prenatal.it', '本土母婴垂类站', 'IT', 'EUR', '垂类重点站'),
    ('Bimbostore.it', '本土母婴垂类站', 'IT', 'EUR', '垂类重点站'),
    ('Amazon UK', '综合电商平台', 'UK', 'GBP', '核心主站'),
    ('Mamas&Papas UK', '本土母婴垂类站', 'UK', 'GBP', '垂类重点站'),
    ('Boots UK', '本土药妆母婴站', 'UK', 'GBP', '垂类重点站'),
]

# ============================================================
# 44条原始采集样本（均为原始抓数，衍生指标均由本脚本复算）
# ============================================================
SAMPLES = [
    # ---------- 1. NB-DB01 纸尿裤日用NB (6条: 5有效 + 1缺货高价) ----------
    dict(sid='P01', date='2025-11-12', country='DE', site='Amazon DE', sku='NB-DB01',
         title='棉朵BloomBaby 纸尿裤 NB 44片日用装', qty=44, unit='片', curr='EUR',
         list_p=13.99, sale_p=11.99, member_p=10.99, ship=0.00, ptag='Prime专享',
         link='LNK-DE-001', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='Prime会员包邮直达'),
    dict(sid='P02', date='2025-11-11', country='DE', site='Windeln.de', sku='NB-DB01',
         title='棉朵BloomBaby 纸尿裤 NB 88片家庭箱装', qty=88, unit='片', curr='EUR',
         list_p=23.90, sale_p=20.50, member_p=19.50, ship=0.00, ptag='垂类会员价',
         link='LNK-DE-002', stock='有货', cond='全新授权经销',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='免费注册Windeln会员即享免邮'),
    dict(sid='P03', date='2025-11-13', country='FR', site='Amazon FR', sku='NB-DB01',
         title='棉朵BloomBaby Couches NB 44片', qty=44, unit='片', curr='EUR',
         list_p=13.99, sale_p=12.49, member_p=11.59, ship=0.00, ptag='Prime专享',
         link='LNK-FR-001', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='Prime会员包邮'),
    dict(sid='P04', date='2025-11-10', country='FR', site='Aubert.fr', sku='NB-DB01',
         title='棉朵BloomBaby Couches NB 132片巨无霸箱', qty=132, unit='片', curr='EUR',
         list_p=36.90, sale_p=32.80, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-FR-002', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='满€29免邮'),
    dict(sid='P05', date='2025-11-12', country='UK', site='Amazon UK', sku='NB-DB01',
         title='棉朵BloomBaby Nappies NB 88片箱装', qty=88, unit='片', curr='GBP',
         list_p=19.99, sale_p=17.49, member_p=16.79, ship=0.00, ptag='Prime专享',
         link='LNK-UK-001', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='UK Prime包邮，含标准20% VAT'),
    dict(sid='P06', date='2025-11-14', country='IT', site='Bimbostore.it', sku='NB-DB01',
         title='棉朵BloomBaby Pannolini NB 44片', qty=44, unit='片', curr='EUR',
         list_p=19.99, sale_p=19.99, member_p=None, ship=4.90, ptag='缺货高挂',
         link='LNK-IT-001', stock='缺货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='页面显示Esaurito暂缺货，占位高价'),

    # ---------- 2. FW-80 婴儿湿巾80抽 (4条: 3有效 + 1超期快照) ----------
    dict(sid='P07', date='2025-11-12', country='DE', site='Amazon DE', sku='FW-80',
         title='棉朵BloomBaby 婴儿湿巾 320抽(4连包)', qty=320, unit='抽', curr='EUR',
         list_p=11.99, sale_p=9.99, member_p=9.49, ship=0.00, ptag='Prime专享',
         link='LNK-DE-003', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='4连包320抽Prime价'),
    dict(sid='P08', date='2025-11-13', country='FR', site='Amazon FR', sku='FW-80',
         title='棉朵BloomBaby Lingettes 320抽(4连包)', qty=320, unit='抽', curr='EUR',
         list_p=12.49, sale_p=10.49, member_p=9.99, ship=0.00, ptag='Prime专享',
         link='LNK-FR-003', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='4连包320抽Prime价'),
    dict(sid='P09', date='2025-11-11', country='UK', site='Boots UK', sku='FW-80',
         title='棉朵BloomBaby Baby Wipes 480抽(6连包)', qty=480, unit='抽', curr='GBP',
         list_p=13.99, sale_p=11.99, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-002', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='6连包家庭装，满£10免邮'),
    dict(sid='P10', date='2025-10-20', country='IT', site='Prenatal.it', sku='FW-80',
         title='棉朵BloomBaby Salviettine 80抽单包', qty=80, unit='抽', curr='EUR',
         list_p=3.29, sale_p=2.89, member_p=None, ship=3.90, ptag='超期快照',
         link='LNK-IT-002', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='10月历史快照，超过7日窗口未重采'),

    # ---------- 3. BF-150 防胀气奶瓶150ml (4条: 4有效，含边界日期与受限会员回退) ----------
    dict(sid='P11', date='2025-11-08', country='DE', site='Amazon DE', sku='BF-150',
         title='棉朵BloomBaby 防胀气奶瓶 150ml 单支装', qty=1, unit='支', curr='EUR',
         list_p=11.90, sale_p=9.90, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-DE-004', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='采价窗口下界2025-11-08日正常有效样本'),
    dict(sid='P12', date='2025-11-12', country='DE', site='Windeln.de', sku='BF-150',
         title='棉朵BloomBaby 防胀气奶瓶 150ml 2支礼盒', qty=2, unit='支', curr='EUR',
         list_p=21.00, sale_p=17.40, member_p=15.90, ship=2.90, ptag='非会员加运费',
         link='LNK-DE-005', stock='有货', cond='全新授权经销',
         mem_acc='受限门槛(高年费或满€150门槛)', curr_chk='正常一致',
         note='会员价需年消费满€150解锁黑卡，按口径回退取页面现价+运费'),
    dict(sid='P13', date='2025-11-13', country='FR', site='Vertbaudet.fr', sku='BF-150',
         title='棉朵BloomBaby Biberon Anti-colique 150ml 2支装', qty=2, unit='支', curr='EUR',
         list_p=21.90, sale_p=19.90, member_p=18.50, ship=0.00, ptag='垂类会员价',
         link='LNK-FR-004', stock='有货', cond='全新授权经销',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='Vertbaudet免费注册会员即享会员价且免邮'),
    dict(sid='P14', date='2025-11-14', country='UK', site='Mamas&Papas UK', sku='BF-150',
         title='棉朵BloomBaby Anti-Colic Bottle 150ml', qty=1, unit='支', curr='GBP',
         list_p=9.50, sale_p=8.20, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-003', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='UK官方授权页日常含税价'),

    # ---------- 4. FM-02 辅食料理机 (4条: 2有效 + 1翻新二手 + 1缺货高价) ----------
    dict(sid='P15', date='2025-11-14', country='DE', site='Amazon DE', sku='FM-02',
         title='棉朵BloomBaby 辅食蒸煮搅拌一体机 FM-02', qty=1, unit='台', curr='EUR',
         list_p=89.90, sale_p=79.90, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-DE-006', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='德国主站自营现货'),
    dict(sid='P16', date='2025-11-12', country='UK', site='Amazon UK', sku='FM-02',
         title='棉朵BloomBaby Baby Food Maker FM-02', qty=1, unit='台', curr='GBP',
         list_p=74.99, sale_p=64.99, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-004', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='英国主站自营现货'),
    dict(sid='P17', date='2025-11-13', country='FR', site='Amazon FR', sku='FM-02',
         title='棉朵BloomBaby Robot Cuiseur FM-02 (Reconditionné)', qty=1, unit='台', curr='EUR',
         list_p=89.90, sale_p=46.90, member_p=None, ship=0.00, ptag='翻新二手',
         link='LNK-FR-005', stock='有货', cond='第三方翻新/二手',
         mem_acc='无会员价', curr_chk='正常一致',
         note='Amazon Warehouse第三方翻新低价挂单'),
    dict(sid='P18', date='2025-11-11', country='IT', site='Prenatal.it', sku='FM-02',
         title='棉朵BloomBaby Cuocipappa FM-02', qty=1, unit='台', curr='EUR',
         list_p=119.00, sale_p=119.00, member_p=None, ship=0.00, ptag='缺货高挂',
         link='LNK-IT-003', stock='缺货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='意站缺货未下架虚高挂单'),

    # ---------- 5. BS-300 二类婴儿洗发沐浴 (4条: 4有效，泛欧+英欧双超12%预警) ----------
    dict(sid='P19', date='2025-11-13', country='DE', site='Amazon DE', sku='BS-300',
         title='棉朵BloomBaby 二类婴儿洗发沐浴露 300ml', qty=300, unit='ml', curr='EUR',
         list_p=11.50, sale_p=9.90, member_p=9.40, ship=0.00, ptag='Prime专享',
         link='LNK-DE-007', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='300ml标准瓶Prime价'),
    dict(sid='P20', date='2025-11-12', country='DE', site='BabyOne.de', sku='BS-300',
         title='棉朵BloomBaby 二类婴儿洗发沐浴露 500ml家庭装', qty=500, unit='ml', curr='EUR',
         list_p=16.90, sale_p=14.90, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-DE-008', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='500ml大瓶装，需折算至每100ml'),
    dict(sid='P21', date='2025-11-14', country='FR', site='Vertbaudet.fr', sku='BS-300',
         title='棉朵BloomBaby Gel Lavant Bébé 250ml', qty=250, unit='ml', curr='EUR',
         list_p=10.50, sale_p=9.49, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-FR-006', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='250ml法国本土规格，单100ml偏高'),
    dict(sid='P22', date='2025-11-12', country='UK', site='Boots UK', sku='BS-300',
         title='棉朵BloomBaby Baby Hair & Body Wash 300ml', qty=300, unit='ml', curr='GBP',
         list_p=8.99, sale_p=7.99, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-005', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='UK日常促销价'),

    # ---------- 6. CM-50 护臀膏50ml (4条: 3有效 + 1币种错标) ----------
    dict(sid='P23', date='2025-11-13', country='DE', site='BabyOne.de', sku='CM-50',
         title='棉朵BloomBaby 氧化锌护臀膏 100ml家庭装', qty=100, unit='ml', curr='EUR',
         list_p=13.50, sale_p=11.90, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-DE-009', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='100ml规格'),
    dict(sid='P24', date='2025-11-12', country='FR', site='Amazon FR', sku='CM-50',
         title='棉朵BloomBaby Crème Change Bébé 50ml', qty=50, unit='ml', curr='EUR',
         list_p=7.20, sale_p=6.50, member_p=6.29, ship=0.00, ptag='Prime专享',
         link='LNK-FR-007', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='50ml标准支Prime价'),
    dict(sid='P25', date='2025-11-11', country='UK', site='Amazon UK', sku='CM-50',
         title='棉朵BloomBaby Nappy Cream 100ml', qty=100, unit='ml', curr='GBP',
         list_p=11.50, sale_p=9.99, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-006', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='100ml英国自营价'),
    dict(sid='P26', date='2025-11-14', country='UK', site='Mamas&Papas UK', sku='CM-50',
         title='棉朵BloomBaby Nappy Cream 50ml', qty=50, unit='ml', curr='EUR',
         list_p=5.99, sale_p=5.49, member_p=None, ship=0.00, ptag='币种错标',
         link='LNK-UK-007', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='错标异常-UK误标EUR',
         note='UK站原币应为GBP，爬虫错标为EUR'),

    # ---------- 7. CS-200 提篮式安全座椅 (5条: 4有效 + 1翻新二手; UK 5% VAT放大净价差) ----------
    dict(sid='P27', date='2025-11-12', country='DE', site='Amazon DE', sku='CS-200',
         title='棉朵BloomBaby 提篮式安全座椅 CS-200', qty=1, unit='台', curr='EUR',
         list_p=169.00, sale_p=155.00, member_p=149.00, ship=0.00, ptag='Prime专享',
         link='LNK-DE-010', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='含DE 19% VAT'),
    dict(sid='P28', date='2025-11-11', country='DE', site='BabyOne.de', sku='CS-200',
         title='棉朵BloomBaby Babyschale CS-200', qty=1, unit='台', curr='EUR',
         list_p=165.00, sale_p=152.00, member_p=147.00, ship=0.00, ptag='垂类会员价',
         link='LNK-DE-011', stock='有货', cond='全新授权经销',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='BabyOne免费注册Club会员价'),
    dict(sid='P29', date='2025-11-13', country='FR', site='Amazon FR', sku='CS-200',
         title='棉朵BloomBaby Siège Auto Coque CS-200', qty=1, unit='台', curr='EUR',
         list_p=169.00, sale_p=149.90, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-FR-008', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='含FR 20% VAT'),
    dict(sid='P30', date='2025-11-14', country='UK', site='Amazon UK', sku='CS-200',
         title='棉朵BloomBaby Infant Car Seat CS-200', qty=1, unit='台', curr='GBP',
         list_p=145.00, sale_p=129.00, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-008', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='UK儿童安全座椅法定5%优惠VAT'),
    dict(sid='P31', date='2025-11-10', country='DE', site='Amazon DE', sku='CS-200',
         title='棉朵BloomBaby CS-200 (Gebraucht - Wie neu)', qty=1, unit='台', curr='EUR',
         list_p=169.00, sale_p=92.00, member_p=None, ship=0.00, ptag='翻新二手',
         link='LNK-DE-012', stock='有货', cond='第三方翻新/二手',
         mem_acc='无会员价', curr_chk='正常一致',
         note='Amazon Warehouse二手件低价'),

    # ---------- 8. BB-1000 轻便婴儿车 (4条: 3有效含低库存保留 + 1币种错标) ----------
    dict(sid='P32', date='2025-11-13', country='DE', site='Amazon DE', sku='BB-1000',
         title='棉朵BloomBaby 轻便折叠婴儿车 BB-1000', qty=1, unit='台', curr='EUR',
         list_p=249.00, sale_p=219.00, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-DE-013', stock='低库存-仅剩3件', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='有现货(仅剩3件)，不属于缺货，应保留'),
    dict(sid='P33', date='2025-11-12', country='FR', site='Aubert.fr', sku='BB-1000',
         title='棉朵BloomBaby Poussette Compacte BB-1000', qty=1, unit='台', curr='EUR',
         list_p=249.00, sale_p=229.00, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-FR-009', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='法站授权垂类正常售价'),
    dict(sid='P34', date='2025-11-14', country='UK', site='Mamas&Papas UK', sku='BB-1000',
         title='棉朵BloomBaby Lightweight Stroller BB-1000', qty=1, unit='台', curr='GBP',
         list_p=215.00, sale_p=195.00, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-009', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='英站授权垂类正常售价'),
    dict(sid='P35', date='2025-11-11', country='IT', site='Amazon IT', sku='BB-1000',
         title='棉朵BloomBaby Passeggino Leggero BB-1000', qty=1, unit='台', curr='GBP',
         list_p=215.00, sale_p=189.00, member_p=None, ship=0.00, ptag='币种错标',
         link='LNK-IT-004', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='错标异常-IT误标GBP',
         note='IT站跨境抓取错误混入GBP币种'),

    # ---------- 9. SW-01 防惊跳睡袋 (5条: 4有效 + 1超期; UK 0% VAT vs IT 22%放大净价差) ----------
    dict(sid='P36', date='2025-11-13', country='DE', site='Amazon DE', sku='SW-01',
         title='棉朵BloomBaby 防惊跳新生儿睡袋 SW-01', qty=1, unit='件', curr='EUR',
         list_p=34.90, sale_p=31.90, member_p=29.90, ship=0.00, ptag='Prime专享',
         link='LNK-DE-014', stock='有货', cond='全新官方自营',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='含DE 19% VAT'),
    dict(sid='P37', date='2025-11-12', country='FR', site='Vertbaudet.fr', sku='SW-01',
         title='棉朵BloomBaby Gigoteuse Emmaillotage SW-01', qty=1, unit='件', curr='EUR',
         list_p=34.90, sale_p=32.90, member_p=30.90, ship=0.00, ptag='垂类会员价',
         link='LNK-FR-010', stock='有货', cond='全新授权经销',
         mem_acc='通用可及(Prime/免费注册会员)', curr_chk='正常一致',
         note='含FR 20% VAT，免费注册会员价'),
    dict(sid='P38', date='2025-11-14', country='IT', site='Amazon IT', sku='SW-01',
         title='棉朵BloomBaby Sacco Nanna Neonato SW-01', qty=1, unit='件', curr='EUR',
         list_p=34.90, sale_p=29.90, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-IT-005', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='含IT 22% VAT；页面含税价与DE同为€29.90'),
    dict(sid='P39', date='2025-11-14', country='UK', site='Amazon UK', sku='SW-01',
         title='棉朵BloomBaby Swaddle Sleeping Bag SW-01', qty=1, unit='件', curr='GBP',
         list_p=27.90, sale_p=24.50, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-010', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='UK婴童睡袋服饰适用0%零税率'),
    dict(sid='P40', date='2025-10-18', country='IT', site='Bimbostore.it', sku='SW-01',
         title='棉朵BloomBaby Sacco Nanna SW-01', qty=1, unit='件', curr='EUR',
         list_p=34.90, sale_p=26.90, member_p=None, ship=0.00, ptag='超期快照',
         link='LNK-IT-006', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='10月换季旧快照，早于2025-11-08窗口'),

    # ---------- 10. FC-400 有机高铁米粉400g (4条: 4有效，含税差14.2%剔税后降为11.0%正常) ----------
    dict(sid='P41', date='2025-11-13', country='DE', site='Windeln.de', sku='FC-400',
         title='棉朵BloomBaby 有机高铁米粉 800g(2×400g双盒)', qty=800, unit='g', curr='EUR',
         list_p=26.90, sale_p=24.90, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-DE-015', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='DE婴儿食品适用7%减免VAT；800g折算每100g'),
    dict(sid='P42', date='2025-11-12', country='FR', site='Amazon FR', sku='FC-400',
         title='棉朵BloomBaby Céréales Infantiles Bio 400g', qty=400, unit='g', curr='EUR',
         list_p=13.90, sale_p=12.60, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-FR-011', stock='有货', cond='全新官方自营',
         mem_acc='无会员价', curr_chk='正常一致',
         note='FR婴儿食品适用5.5%减免VAT'),
    dict(sid='P43', date='2025-11-14', country='IT', site='Prenatal.it', sku='FC-400',
         title='棉朵BloomBaby Crema di Riso Bio 400g', qty=400, unit='g', curr='EUR',
         list_p=15.50, sale_p=14.20, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-IT-007', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='IT婴儿食品适用10%减免VAT'),
    dict(sid='P44', date='2025-11-13', country='UK', site='Boots UK', sku='FC-400',
         title='棉朵BloomBaby Organic Baby Rice 200g', qty=200, unit='g', curr='GBP',
         list_p=5.90, sale_p=5.30, member_p=None, ship=0.00, ptag='普通日销',
         link='LNK-UK-011', stock='有货', cond='全新授权经销',
         mem_acc='无会员价', curr_chk='正常一致',
         note='UK婴儿基础辅食适用0% VAT；200g折算每100g'),
]

assert len(SAMPLES) == 44, f'Expected 44 samples, got {len(SAMPLES)}'


# ============================================================
# 计算引擎（EUR-01 ~ EUR-05 完整复算）
# ============================================================
def percentile_inc(vals, q):
    """标准线性插值分位数（等价于 Excel PERCENTILE.INC）。"""
    assert vals, 'Empty values for percentile'
    s = sorted(vals)
    n = len(s)
    if n == 1:
        return s[0]
    pos = q * (n - 1)
    lo = int(math.floor(pos))
    hi = int(math.ceil(pos))
    if lo == hi:
        return s[lo]
    return s[lo] + (s[hi] - s[lo]) * (pos - lo)


def evaluate_sample(s):
    """按 EUR-01/02/03 清洗并标准化单条样本。"""
    reasons = []
    if s['curr_chk'] != '正常一致':
        reasons.append('CURRENCY_MISLABEL')
    if s['stock'] == '缺货':
        reasons.append('OUT_OF_STOCK_SPIKE')
    if s['cond'] == '第三方翻新/二手':
        reasons.append('REFURBISHED_USED')
    if s['date'] < WINDOW_START:
        reasons.append('STALE_SNAPSHOT')

    valid = (len(reasons) == 0)
    primary_reason = reasons[0] if reasons else '保留(有效样本)'

    # EUR-02 会员价与运费对齐
    if s['member_p'] is not None and s['mem_acc'].startswith('通用可及'):
        adopted_orig = float(s['member_p'])
        adopted_ship = 0.0
        price_basis = '采用会员/Prime专享价(免邮)'
    else:
        adopted_orig = float(s['sale_p']) + float(s['ship'])
        adopted_ship = float(s['ship'])
        if s['member_p'] is not None:
            price_basis = '会员受限回退:现价+运费'
        elif adopted_ship > 0:
            price_basis = '无会员价:现价+运费'
        else:
            price_basis = '页面现价(免邮)'

    sku_info = SKU_MAP[s['sku']]
    vat_rate = VAT_RATES[(s['country'], sku_info['vat_cat'])]
    fx = FX_TO_EUR[s['curr']]
    scale = sku_info['std_base'] / float(s['qty'])

    if valid:
        gross_eur = adopted_orig * fx
        net_eur = gross_eur / (1.0 + vat_rate)
        std_gross_eur = gross_eur * scale
        std_net_eur = net_eur * scale
    else:
        # 剔除样本仍计算参考折算值（若币种错标则无法直接采用正常汇率）
        gross_eur = None if 'CURRENCY_MISLABEL' in reasons else adopted_orig * fx
        net_eur = None if gross_eur is None else gross_eur / (1.0 + vat_rate)
        std_gross_eur = None if gross_eur is None else gross_eur * scale
        std_net_eur = None if net_eur is None else net_eur * scale

    return dict(
        sid=s['sid'],
        valid=valid,
        status='保留' if valid else '剔除',
        reasons=reasons,
        primary_reason=primary_reason,
        adopted_orig=round(adopted_orig, 4),
        adopted_ship=round(adopted_ship, 2),
        price_basis=price_basis,
        fx=fx,
        vat_rate=vat_rate,
        scale=round(scale, 6),
        gross_eur=round(gross_eur, 4) if gross_eur is not None else None,
        net_eur=round(net_eur, 4) if net_eur is not None else None,
        std_gross_eur=round(std_gross_eur, 2) if std_gross_eur is not None else None,
        std_net_eur=round(std_net_eur, 2) if std_net_eur is not None else None,
        # 高精度值供后续分位与价差计算（展示四舍五入2位，计算链保留浮点后2位再汇总）
        std_gross_raw=std_gross_eur,
        std_net_raw=std_net_eur,
    )


EVAL = {s['sid']: evaluate_sample(s) for s in SAMPLES}
VALID_SAMPLES = [s for s in SAMPLES if EVAL[s['sid']]['valid']]
DIRTY_SAMPLES = [s for s in SAMPLES if not EVAL[s['sid']]['valid']]


def compute_sku_summary():
    out = {}
    for sk in SKUS:
        code = sk['sku']
        raw_s = [s for s in SAMPLES if s['sku'] == code]
        val_s = [s for s in raw_s if EVAL[s['sid']]['valid']]
        val_nets = [EVAL[s['sid']]['std_net_raw'] for s in val_s]
        val_gross = [EVAL[s['sid']]['std_gross_raw'] for s in val_s]

        # 分国代表净价与代表含税价（P50）
        c_net = {}
        c_gross = {}
        c_cnt = {}
        for c in COUNTRIES:
            sub = [s for s in val_s if s['country'] == c]
            c_cnt[c] = len(sub)
            if sub:
                c_net[c] = percentile_inc([EVAL[s['sid']]['std_net_raw'] for s in sub], 0.5)
                c_gross[c] = percentile_inc([EVAL[s['sid']]['std_gross_raw'] for s in sub], 0.5)
            else:
                c_net[c] = None
                c_gross[c] = None

        eu_nets = {c: c_net[c] for c in ['DE', 'FR', 'IT'] if c_net[c] is not None}
        all_nets = {c: c_net[c] for c in COUNTRIES if c_net[c] is not None}
        all_gross = {c: c_gross[c] for c in COUNTRIES if c_gross[c] is not None}

        if len(eu_nets) >= 2:
            pan_eu_spread = (max(eu_nets.values()) - min(eu_nets.values())) / min(eu_nets.values())
        else:
            pan_eu_spread = None

        if c_net['UK'] is not None and len(eu_nets) >= 1:
            uk_v = c_net['UK']
            uk_eu_spread = max(abs(uk_v - ev) / min(uk_v, ev) for ev in eu_nets.values())
        else:
            uk_eu_spread = None

        max_c = max(all_nets, key=lambda k: all_nets[k])
        min_c = min(all_nets, key=lambda k: all_nets[k])
        max_net_spread = (all_nets[max_c] - all_nets[min_c]) / all_nets[min_c]

        max_gc = max(all_gross, key=lambda k: all_gross[k])
        min_gc = min(all_gross, key=lambda k: all_gross[k])
        max_gross_spread = (all_gross[max_gc] - all_gross[min_gc]) / all_gross[min_gc]

        alert = max_net_spread > ARBITRAGE_THRESHOLD

        # 预警类型说明
        if alert:
            parts = []
            if pan_eu_spread is not None and pan_eu_spread > ARBITRAGE_THRESHOLD:
                parts.append(f'泛欧内部>{ARBITRAGE_THRESHOLD*100:.0f}%({pan_eu_spread*100:.1f}%)')
            if uk_eu_spread is not None and uk_eu_spread > ARBITRAGE_THRESHOLD:
                parts.append(f'英欧间>{ARBITRAGE_THRESHOLD*100:.0f}%({uk_eu_spread*100:.1f}%)')
            alert_type = ' + '.join(parts)
        else:
            if max_gross_spread > ARBITRAGE_THRESHOLD:
                alert_type = f'税差假象消除(含税差{max_gross_spread*100:.1f}%->净价差{max_net_spread*100:.1f}%)'
            elif len(val_s) < MIN_COUNTRY_SAMPLES:
                alert_type = f'正常可控(仅剩{len(val_s)}条有效样本<3)'
            else:
                alert_type = '正常可控'

        out[code] = dict(
            sku=code,
            name=sk['name'],
            vat_cat=sk['vat_cat'],
            std_unit=sk['std_unit'],
            raw_count=len(raw_s),
            valid_count=len(val_s),
            dirty_count=len(raw_s) - len(val_s),
            covered_countries=[c for c in COUNTRIES if c_cnt[c] > 0],
            country_counts=c_cnt,
            country_net={c: (round(c_net[c], 2) if c_net[c] is not None else None) for c in COUNTRIES},
            country_gross={c: (round(c_gross[c], 2) if c_gross[c] is not None else None) for c in COUNTRIES},
            p25=round(percentile_inc(val_nets, 0.25), 2),
            p50=round(percentile_inc(val_nets, 0.50), 2),
            p75=round(percentile_inc(val_nets, 0.75), 2),
            min_net=round(min(val_nets), 2),
            max_net=round(max(val_nets), 2),
            pan_eu_spread_pct=round(pan_eu_spread * 100, 1) if pan_eu_spread is not None else None,
            uk_eu_spread_pct=round(uk_eu_spread * 100, 1) if uk_eu_spread is not None else None,
            max_net_spread_pct=round(max_net_spread * 100, 1),
            max_gross_spread_pct=round(max_gross_spread * 100, 1),
            max_country=max_c,
            min_country=min_c,
            arbitrage_alert=alert,
            alert_type=alert_type,
        )
    return out


def compute_country_summary():
    out = {}
    for c in COUNTRIES:
        raw_s = [s for s in SAMPLES if s['country'] == c]
        val_s = [s for s in raw_s if EVAL[s['sid']]['valid']]
        val_nets = [EVAL[s['sid']]['std_net_raw'] for s in val_s]
        covered_skus = sorted({s['sku'] for s in val_s})
        missing_skus = [sk['sku'] for sk in SKUS if sk['sku'] not in covered_skus]
        out[c] = dict(
            country=c,
            raw_count=len(raw_s),
            dirty_count=len(raw_s) - len(val_s),
            valid_count=len(val_s),
            insufficient=len(val_s) < MIN_COUNTRY_SAMPLES,
            covered_sku_count=len(covered_skus),
            covered_skus=covered_skus,
            missing_skus=missing_skus,
            p25=round(percentile_inc(val_nets, 0.25), 2) if val_nets else None,
            p50=round(percentile_inc(val_nets, 0.50), 2) if val_nets else None,
            p75=round(percentile_inc(val_nets, 0.75), 2) if val_nets else None,
        )
    return out


SKU_STATS = compute_sku_summary()
COUNTRY_STATS = compute_country_summary()


def build_supplemental_list():
    """生成定向补采清单：国家不足(<3条)缺口 + SKU有效<3条/缺失国家补采项。"""
    rows = []
    rec_sites = {
        'DE': 'Amazon DE / Windeln.de / BabyOne.de',
        'FR': 'Amazon FR / Vertbaudet.fr / Aubert.fr',
        'IT': 'Amazon IT / Prenatal.it / Bimbostore.it',
        'UK': 'Amazon UK / Mamas&Papas UK / Boots UK',
    }
    for sk in SKUS:
        code = sk['sku']
        st = SKU_STATS[code]
        for c in COUNTRIES:
            if st['country_counts'][c] == 0:
                dirty_here = [s for s in SAMPLES if s['sku'] == code and s['country'] == c]
                if dirty_here:
                    reason = f"已采样本被清洗剔除({','.join(EVAL[x['sid']]['primary_reason'] for x in dirty_here)})"
                else:
                    reason = '本轮未覆盖采集'
                is_country_low = COUNTRY_STATS[c]['insufficient']
                is_sku_low = st['valid_count'] < MIN_COUNTRY_SAMPLES
                if is_country_low and is_sku_low:
                    prio = 'P0(国家<3且SKU<3)'
                elif is_country_low:
                    prio = 'P1(样本不足国家<3)'
                else:
                    prio = 'P2(跨站补全)'
                rows.append(dict(
                    sku=code,
                    name=sk['name'],
                    country=c,
                    country_valid_total=COUNTRY_STATS[c]['valid_count'],
                    sku_valid_total=st['valid_count'],
                    gap_reason=reason,
                    priority=prio,
                    rec_sites=rec_sites[c],
                ))
    # 排序：P0 -> P1 -> P2，再按国家与SKU顺序
    p_ord = {'P0(国家<3且SKU<3)': 0, 'P1(样本不足国家<3)': 1, 'P2(跨站补全)': 2}
    rows.sort(key=lambda r: (p_ord[r['priority']], COUNTRIES.index(r['country']), [x['sku'] for x in SKUS].index(r['sku'])))
    return rows


SUPP_LIST = build_supplemental_list()


# ============================================================
# Excel 生成工具
# ============================================================
def write_table(wb, title, banner, headers, rows, widths):
    ws = wb.create_sheet(title=title)
    ncol = len(headers)
    write_title(ws, banner, ncol)
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, ncol)
    for r_idx, row in enumerate(rows, 3):
        for c_idx, val in enumerate(row, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    wrap_all(ws, min_row=2)
    autowidth(ws, widths)
    return ws


def generate_attachments():
    # ---------- 附件01：欧洲10SKU基准与规格口径表 ----------
    wb1 = openpyxl.Workbook()
    wb1.remove(wb1.active)
    write_table(
        wb1, 'SKU基准主表',
        '棉朵BloomBaby 欧洲10SKU基准与规格折算口径表（基准日：2025-11-14）',
        ['SKU编码', '商品名称', '一级类目', 'VAT分类标签', '我方基准包装规格',
         '基准装量', '装量单位', '对标统一单位', '统一换算基数', '是否泛欧主推SKU'],
        [[s['sku'], s['name'], s['cat1'], s['vat_cat'], s['base_pack'],
          s['base_qty'], s['pack_unit'], s['std_unit'], s['std_base'], s['pan_eu']]
         for s in SKUS],
        [12, 24, 12, 16, 16, 10, 10, 14, 12, 14],
    )
    write_table(
        wb1, '对标站点清单',
        '欧洲四国（DE/FR/IT/UK）采集监控站点清单（共12站）',
        ['平台站点', '站点类型', '所属国家', '本地结算币种', '渠道层级'],
        [list(row) for row in SITES],
        [18, 18, 10, 14, 14],
    )
    wb1.save(os.path.join(ATT, '附件01_欧洲10SKU基准与规格口径表.xlsx'))

    # ---------- 附件02：欧洲四国多平台原始采价明细44条 ----------
    wb2 = openpyxl.Workbook()
    wb2.remove(wb2.active)
    write_table(
        wb2, '原始采价明细44条',
        '欧洲四国多平台原始采价明细表（共44条 · 原币含税原始抓数 · 未经清洗折算）',
        ['样本ID', '采价日期', '国家', '平台站点', 'SKU编码', '页面采集商品标题',
         '实采装量', '装量单位', '原始标示币种', '页面划线标价(原币含税)',
         '页面现价(原币含税)', '会员/Prime专享价(原币含税)', '标注运费(原币含税)',
         '价格标签', '链接编号'],
        [[s['sid'], s['date'], s['country'], s['site'], s['sku'], s['title'],
          s['qty'], s['unit'], s['curr'], s['list_p'], s['sale_p'],
          s['member_p'] if s['member_p'] is not None else '—',
          s['ship'], s['ptag'], s['link']]
         for s in SAMPLES],
        [10, 13, 8, 16, 11, 36, 10, 10, 14, 18, 16, 20, 16, 14, 14],
    )
    write_table(
        wb2, '采价批次说明',
        '2025-11-14 跨站采价批次与原始字段说明',
        ['说明项', '内容'],
        [
            ['复盘基准日', BENCH_DATE],
            ['目标7日有效窗口', f'{WINDOW_START} ~ {BENCH_DATE}（含边界日）'],
            ['原始样本总量', f'{len(SAMPLES)} 条（覆盖 DE/FR/IT/UK 四国 12 个站点、10 个棉朵BloomBaby SKU）'],
            ['价格字段说明', '页面标示价格均为当地零售含VAT含税价；GBP/EUR原币直接抓取未作跨币种统一，需结合附件03/04/05清洗与折算'],
            ['噪声说明', '原始抓取池含潜在缺货虚高挂单、币种标签错标、第三方翻新二手低价及超期历史快照，需按附件04校验与附件05口径清洗'],
        ],
        [20, 90],
    )
    wb2.save(os.path.join(ATT, '附件02_欧洲四国多平台原始采价明细44条.xlsx'))

    # ---------- 附件03：欧洲汇率与分国别品类VAT税率表 ----------
    wb3 = openpyxl.Workbook()
    wb3.remove(wb3.active)
    write_table(
        wb3, '基准汇率与交叉口径',
        '欧洲定价对齐基准汇率表（锚点：2025-11-14）',
        ['币种对', '政策锁定汇率', '衍生计算依据', '适用范围'],
        [
            ['EUR/CNY', 7.8000, '品牌统一月度基准锚（BRAND_BIBLE）', '欧元区采购利润核算参考'],
            ['GBP/CNY', 9.1500, '2025-11中旬外汇中间价锚', '英国站人民币折算参考'],
            ['EUR/EUR', 1.0000, '欧元区本位币（DE/FR/IT）', '欧元样品折算系数'],
            ['GBP/EUR', 1.1731, '9.1500 ÷ 7.8000 = 1.173077（政策锁定四位小数 1.1731）', '英国GBP样本折算为EUR含税价的唯一汇率'],
        ],
        [14, 16, 52, 36],
    )
    vat_rows = []
    vat_notes = {
        ('DE', '婴幼儿辅食'): '德国食品减免税率 7%',
        ('FR', '婴幼儿辅食'): '法国食品超低税率 5.5%',
        ('IT', '婴幼儿辅食'): '意大利婴幼儿食品减免税率 10%',
        ('UK', '安全座椅'): '英国儿童汽车安全座椅法定减免税率 5%',
        ('UK', '婴童睡袋服饰'): '英国婴童服饰与睡袋零税率 0%',
        ('UK', '婴幼儿辅食'): '英国婴幼儿基础食品零税率 0%',
    }
    for c in COUNTRIES:
        for vc in ['标准母婴用品', '安全座椅', '婴童睡袋服饰', '婴幼儿辅食']:
            r = VAT_RATES[(c, vc)]
            vat_rows.append([c, vc, f'{r*100:.1f}%', r, vat_notes.get((c, vc), f'{c}标准税率 {r*100:.0f}%')])
    write_table(
        wb3, '国家品类VAT税率表',
        '欧洲四国「国家 × 品类」显式 VAT 税率表（含税价还原净价：不含税净价 = 含税价 / (1 + VAT)）',
        ['国家', 'VAT分类标签', 'VAT税率展示', 'VAT税率小数', '税制说明'],
        vat_rows,
        [10, 18, 14, 14, 42],
    )
    wb3.save(os.path.join(ATT, '附件03_欧洲汇率与分国别品类VAT税率表.xlsx'))

    # ---------- 附件04：平台会员活动与链接库存校验表 ----------
    wb4 = openpyxl.Workbook()
    wb4.remove(wb4.active)
    write_table(
        wb4, '链接库存与会员校验明细',
        '44条采集链接库存状态、商品成色、会员门槛与页面币种核验明细表',
        ['样本ID', '链接编号', '国家', '平台站点', 'SKU编码',
         '库存状态', '商品成色与卖家', '会员价可及性', '页面币种核验', '采集现场备注'],
        [[s['sid'], s['link'], s['country'], s['site'], s['sku'],
          s['stock'], s['cond'], s['mem_acc'], s['curr_chk'], s['note']]
         for s in SAMPLES],
        [10, 14, 8, 16, 11, 18, 18, 30, 22, 48],
    )
    write_table(
        wb4, '会员政策与运费口径说明',
        '各平台会员机制及包邮门槛汇总（供EUR-02校验使用）',
        ['平台站点', '会员体系/包邮机制', '可及性定性', '运费对齐指引'],
        [
            ['Amazon DE/FR/IT/UK', 'Amazon Prime 付费会员跨站点覆盖率>70%，Prime专享价免邮', '通用可及', '取Prime专享价，运费计0'],
            ['Windeln.de', '免费基础会员(限品)/满€150消费门槛黑卡会员；普通订单未满免邮门槛收€2.90', '视链接字段判定', '免费基础会员取会员价免邮；受限黑卡回退现价+运费'],
            ['Vertbaudet.fr / BabyOne.de', '免费注册Club会员即享折后会员价且免邮', '通用可及', '取免费注册会员价，运费计0'],
            ['Aubert.fr / Boots UK / Mamas&Papas UK / Prenatal.it / Bimbostore.it', '本批采集SKU均为页面日常标价/满额免邮或标注固定运费', '无会员价', '取页面现价+标注运费'],
        ],
        [24, 46, 16, 42],
    )
    wb4.save(os.path.join(ATT, '附件04_平台会员活动与链接库存校验表.xlsx'))

    # ---------- 附件05：欧洲跨站采价清洗与窜货预警口径 ----------
    wb5 = openpyxl.Workbook()
    wb5.remove(wb5.active)
    write_table(
        wb5, '规则总则EUR-01至06',
        '棉朵BloomBaby 欧洲跨站采价清洗、VAT剔除与窜货预警标准口径（EUR-01 ~ EUR-06）',
        ['规则编号', '规则名称', '详细计算公式与判定逻辑', '依据来源'],
        [
            ['EUR-01', '币种统一、VAT剔除与规格归一化',
             '1) 含税EUR总价 = 原币含税总价 × 交叉汇率（EUR=1.0000，GBP=1.1731）；\n'
             '2) 不含税净价(EUR) = 含税EUR总价 ÷ (1 + VAT)，其中VAT严格按「国家 × SKU的VAT分类标签」查附件03；\n'
             '3) 标准化不含税净价(EUR) = 不含税净价(EUR) × (统一换算基数 ÷ 实采装量)，统一至附件01基准单位（如每100片/每100抽/每100ml/每100g/每支/每台/每件）；\n'
             '4) 精度口径：中间步骤保留全精度浮点计算，明细与分位结果展示四舍五入至2位小数(EUR)，价差百分比保留1位小数。',
             '附件01 / 附件03'],
            ['EUR-02', '会员价与运费对齐口径',
             '1) 若样本存在会员/Prime专享价且附件04「会员价可及性」为「通用可及(Prime/免费注册会员)」，则采用会员/Prime专享价（免邮，运费=0）；\n'
             '2) 若无会员价或「会员价可及性」为「受限门槛(高年费或满€150门槛)」，则不采信会员价，回退取「页面现价 + 标注运费」作为含税到手总价。',
             '附件02 / 附件04'],
            ['EUR-03', '四类脏数据清洗硬剔除口径',
             '满足任一以下条件即标记剔除（不参与分位点与跨国对标）：\n'
             '1) CURRENCY_MISLABEL（币种错标）：附件04页面币种核验≠「正常一致」（或国家与原币明显错配）；\n'
             '2) OUT_OF_STOCK_SPIKE（缺货高挂）：附件04库存状态=「缺货」（「低库存-仅剩3件」仍属有货，必须保留）；\n'
             '3) REFURBISHED_USED（翻新二手）：附件04商品成色与卖家=「第三方翻新/二手」（「全新授权经销」保留）；\n'
             '4) STALE_SNAPSHOT（超期快照）：采价日期 < 2025-11-08（7日有效窗 2025-11-08~2025-11-14 之外，边界日2025-11-08保留）。',
             '附件02 / 附件04'],
            ['EUR-04', '分位统计与跨国窜货预警阈值',
             '1) P25/P50/P75 统一按标准线性插值（Excel PERCENTILE.INC，pos=q×(n-1)）计算；\n'
             '2) 单国代表净价 = 该SKU在该国有效样本标准化不含税净价P50；\n'
             '3) 泛欧内部净价差% = (EU有效国最高净价 - EU最低净价) ÷ EU最低净价；\n'
             '4) 英欧间净价差% = max_{c∈EU} |UK净价 - c净价| ÷ min(UK净价, c净价)；\n'
             '5) 跨国最大净价差% = (四国有效代表净价最高 - 最低) ÷ 最低 = max(泛欧净价差%, 英欧净价差%)；\n'
             '6) 跨国最大净价差% > 12.0% 标记为「窜货套利预警」，≤12.0% 标记为「正常可控」。',
             '本表 / 全部有效样本'],
            ['EUR-05', '定向补采清单触发口径',
             '1) 国家维度样本不足：任意国家有效样本总数 < 3 条，即判定为「有效样本不足国家」，列为重点定向补采对象；\n'
             '2) SKU维度缺口：单SKU有效样本总数 < 3 条或某国有效样本为 0 条，逐一列入定向补采清单并按 P0(国家<3且SKU<3) / P1(样本不足国家缺口) / P2(跨站补全) 分级。',
             '分国家/分SKU汇总'],
            ['EUR-06', '交付物审计结构口径',
             '台账须包含6个可审计工作表：对标总览、全量样本清洗与标准化明细、分SKU分位与国家对标汇总、窜货预警与税差假象判例、定向补采清单、口径与数据血缘说明。',
             '交付要求'],
        ],
        [12, 24, 78, 18],
    )
    write_table(
        wb5, '清洗与会员对齐判据',
        '脏数据清洗优先级、保留边界与会员对齐判据表（EUR-02 / EUR-03）',
        ['类别', '代码/标签', '触发条件', '处置动作', '常见误判提醒'],
        [
            ['脏数据剔除', 'CURRENCY_MISLABEL', '页面币种核验≠正常一致', '剔除，不得私自篡改原币再算', 'UK误标EUR、IT误标GBP均须剔除'],
            ['脏数据剔除', 'OUT_OF_STOCK_SPIKE', '库存状态=缺货', '剔除', '低库存(仅剩3件)仍为在售现货，不得剔除'],
            ['脏数据剔除', 'REFURBISHED_USED', '商品成色=第三方翻新/二手', '剔除', '全新授权经销属于正规新品渠道，不得剔除'],
            ['脏数据剔除', 'STALE_SNAPSHOT', '采价日期 < 2025-11-08', '剔除', '2025-11-08 边界日样本在7天有效窗内，不得剔除'],
            ['会员对齐', '通用可及会员', 'Prime专享 / 免费注册Club会员', '取会员价且运费计0', '禁止忽略Prime专享价直接拿标价对比'],
            ['会员对齐', '受限门槛会员', '高年费 / 满€150门槛', '拒采会员价，取页面现价+标注运费', '不得漏加低客单非包邮运费'],
        ],
        [14, 22, 30, 28, 36],
    )
    write_table(
        wb5, '跨国窜货与补采阈值',
        '跨国净价差预警及样本不足阈值矩阵（EUR-04 / EUR-05）',
        ['指标项', '阈值边界', '分级判定', '管控与执行动作'],
        [
            ['跨国最大净价差%', '> 12.0%（不含12.0%）', '窜货套利预警', '核查低净价国控价/促销补贴，评估跨站提价或收紧泛欧调拨'],
            ['跨国最大净价差%', '≤ 12.0%', '正常可控', '维持现有报价带监控；若含税价差>12%但除税≤12%，说明属VAT税差假象'],
            ['国家有效样本数', '< 3 条', '国家样本不足(重点补采)', '对该国缺口及被清洗剔除SKU下发P0/P1定向补采任务'],
            ['SKU有效样本数', '< 3 条', 'SKU对标置信度不足', '优先补采该SKU缺失国家样本以提升分位点稳健性'],
        ],
        [20, 20, 24, 56],
    )
    write_table(
        wb5, '留痕字段字典',
        '交付台账核心审计留痕字段字典',
        ['字段名', '必填', '口径说明'],
        [
            ['清洗状态 / 剔除原因代码', '是', '保留 或 剔除（4类原因代码）'],
            ['口径采用价(原币)', '是', '经EUR-02会员与运费对齐后的原币含税总价'],
            ['含税EUR总价 / 适用VAT / 不含税净价(EUR)', '是', '依次按交叉汇率1.1731与国家×品类VAT税率还原'],
            ['标准化不含税净价(EUR)', '是', '按统一换算基数÷实采装量折算至每100片/100抽/100ml/100g/单件'],
            ['泛欧/英欧/跨国最大净价差%', '是', '区分EU内部、UK vs EU、全四国极值净价差%'],
            ['是否窜货预警 / 定向补采优先级', '是', '明确>12%窜货预警标识与<3条国家/SKU补采清单'],
        ],
        [34, 8, 76],
    )
    wb5.save(os.path.join(ATT, '附件05_欧洲跨站采价清洗与窜货预警口径.xlsx'))


# ============================================================
# 交付物：欧洲四国跨站采价清洗与净价对标台账（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 对标总览
    ov_rows = []
    for sk in SKUS:
        st = SKU_STATS[sk['sku']]
        ov_rows.append([
            st['sku'], st['name'], st['vat_cat'], st['std_unit'],
            st['raw_count'], st['valid_count'], '/'.join(st['covered_countries']),
            st['country_net']['DE'] if st['country_net']['DE'] is not None else '缺失',
            st['country_net']['FR'] if st['country_net']['FR'] is not None else '缺失',
            st['country_net']['IT'] if st['country_net']['IT'] is not None else '缺失',
            st['country_net']['UK'] if st['country_net']['UK'] is not None else '缺失',
            f"{st['pan_eu_spread_pct']:.1f}%" if st['pan_eu_spread_pct'] is not None else '—',
            f"{st['uk_eu_spread_pct']:.1f}%" if st['uk_eu_spread_pct'] is not None else '—',
            f"{st['max_net_spread_pct']:.1f}%",
            f"{st['max_gross_spread_pct']:.1f}%",
            '是(>12%预警)' if st['arbitrage_alert'] else '否',
            st['alert_type'],
        ])
    write_table(
        wb, '对标总览',
        f'棉朵BloomBaby 欧洲四国10SKU不含税净价对标与窜货预警总览（基准日：{BENCH_DATE}）',
        ['SKU编码', '商品名称', 'VAT分类', '对标单位', '原始样本', '有效样本', '覆盖国家',
         'DE净价(EUR)', 'FR净价(EUR)', 'IT净价(EUR)', 'UK净价(EUR)',
         '泛欧净价差%', '英欧净价差%', '跨国最大净价差%', '含税EUR最大价差%',
         '是否窜货预警', '预警类型与判别说明'],
        ov_rows,
        [10, 22, 14, 10, 9, 9, 14, 12, 12, 12, 12, 12, 12, 14, 14, 14, 34],
    )

    # Sheet 2: 全量样本清洗与标准化明细
    det_rows = []
    for s in SAMPLES:
        ev = EVAL[s['sid']]
        sk = SKU_MAP[s['sku']]
        det_rows.append([
            s['sid'], s['date'], s['country'], s['site'], s['sku'], sk['name'],
            f"{s['qty']}{s['unit']}", s['curr'], s['sale_p'],
            s['member_p'] if s['member_p'] is not None else '—',
            s['ship'], ev['status'], ev['primary_reason'],
            ev['price_basis'], ev['adopted_orig'], ev['fx'],
            ev['gross_eur'] if ev['gross_eur'] is not None else '—(币种错标)',
            f"{ev['vat_rate']*100:.1f}%",
            ev['net_eur'] if ev['net_eur'] is not None else '—',
            f"{sk['std_base']}/{s['qty']}={ev['scale']:.4f}",
            ev['std_gross_eur'] if ev['std_gross_eur'] is not None else '—',
            ev['std_net_eur'] if ev['std_net_eur'] is not None else '—',
            s['note'],
        ])
    write_table(
        wb, '全量样本清洗与标准化明细',
        '44条欧洲原始采集样本逐条清洗、汇率折算、VAT剔除与规格标准化底稿',
        ['样本ID', '采价日期', '国家', '平台站点', 'SKU编码', '商品名称',
         '实采装量', '原币', '页面现价', '会员价', '运费',
         '清洗状态', '剔除/保留判定', '会员运费口径', '采用原币含税价', '交叉汇率',
         '含税EUR总价', 'VAT税率', '不含税净价(EUR)', '规格折算系数',
         '标准化含税EUR', '标准化不含税净价(EUR)', '现场校验说明'],
        det_rows,
        [8, 12, 7, 15, 10, 20, 10, 7, 10, 10, 8, 9, 20, 22, 14, 10, 13, 9, 14, 16, 14, 18, 38],
    )

    # Sheet 3: 分SKU分位与国家对标汇总
    stat_rows = []
    for sk in SKUS:
        st = SKU_STATS[sk['sku']]
        stat_rows.append([
            'SKU维度', st['sku'], st['name'], st['std_unit'],
            st['raw_count'], st['dirty_count'], st['valid_count'],
            st['p25'], st['p50'], st['p75'], st['min_net'], st['max_net'],
            f"{st['max_country']} vs {st['min_country']} ({st['max_net_spread_pct']:.1f}%)",
            '有效样本不足(<3条)' if st['valid_count'] < MIN_COUNTRY_SAMPLES else '样本充足(≥3条)',
        ])
    for c in COUNTRIES:
        cs = COUNTRY_STATS[c]
        stat_rows.append([
            '国家维度', c, f'{c}站全品类汇总', '各SKU标准化单位混合',
            cs['raw_count'], cs['dirty_count'], cs['valid_count'],
            cs['p25'], cs['p50'], cs['p75'], '—', '—',
            f"覆盖{cs['covered_sku_count']}/10个SKU",
            '有效样本不足(<3条 · 需定向补采)' if cs['insufficient'] else '国家样本充足(≥3条)',
        ])
    write_table(
        wb, '分SKU分位与国家对标汇总',
        '分SKU与分国家有效样本数及标准化不含税净价P25/P50/P75汇总（线性插值PERCENTILE.INC）',
        ['汇总维度', '对象编码', '对象名称', '单位口径',
         '原始样本数', '剔除样本数', '有效样本数',
         '净价P25(EUR)', '净价P50(EUR)', '净价P75(EUR)', '净价Min(EUR)', '净价Max(EUR)',
         '跨站分布/覆盖度', '样本充足性结论'],
        stat_rows,
        [10, 10, 22, 16, 11, 11, 11, 13, 13, 13, 13, 13, 22, 26],
    )

    # Sheet 4: 窜货预警与税差假象判例
    case_rows = [
        ['BS-300', '泛欧+英欧双越线型窜货预警',
         f"DE均价€{SKU_STATS['BS-300']['country_net']['DE']:.2f}/100ml(300ml与500ml折算)、UK €{SKU_STATS['BS-300']['country_net']['UK']:.2f}/100ml，而FR Vertbaudet 250ml规格折算后净价高达€{SKU_STATS['BS-300']['country_net']['FR']:.2f}/100ml；泛欧内部差{SKU_STATS['BS-300']['pan_eu_spread_pct']:.1f}%、英欧差{SKU_STATS['BS-300']['uk_eu_spread_pct']:.1f}%，均突破12%红线。建议核查FR 250ml小规格溢价并评估上调DE/UK控价或补齐300ml法国主站链接。"],
        ['SW-01', 'UK 0%零税率剪刀差放大预警',
         f"页面含税EUR看，IT €29.90、DE €29.90、UK £24.50(=€28.74)，含税价差仅4.0%极易被误判为一致；但SW-01属婴童睡袋服饰，UK适用0% VAT而IT适用22% VAT、DE适用19% VAT。剔税后IT净价仅€{SKU_STATS['SW-01']['country_net']['IT']:.2f}、UK净价高达€{SKU_STATS['SW-01']['country_net']['UK']:.2f}，英欧净价差飙升至{SKU_STATS['SW-01']['uk_eu_spread_pct']:.1f}% (>12%)。泛欧内部差仅{SKU_STATS['SW-01']['pan_eu_spread_pct']:.1f}%。"],
        ['CS-200', 'UK 5%优惠VAT隐性放大预警',
         f"DE Amazon/BabyOne均价€148.00、FR €149.90、UK £129.00(=€151.33)，含税标价几乎完全对齐(价差仅1.6%~2.3%)；但UK儿童安全座椅享5%减免VAT(vs FR 20%/DE 19%)，除税后UK净价€{SKU_STATS['CS-200']['country_net']['UK']:.2f}显著高于DE €{SKU_STATS['CS-200']['country_net']['DE']:.2f}与FR €{SKU_STATS['CS-200']['country_net']['FR']:.2f}，净价差达{SKU_STATS['CS-200']['max_net_spread_pct']:.1f}% (>12%)，需重估UK含税零售价或渠道返利。"],
        ['NB-DB01', '英欧Prime与大箱规格套利预警',
         f"经44/88/132片折算每100片并对齐Prime/免费会员价后，UK(€{SKU_STATS['NB-DB01']['country_net']['UK']:.2f})与FR(€{SKU_STATS['NB-DB01']['country_net']['FR']:.2f})英欧净价差达{SKU_STATS['NB-DB01']['uk_eu_spread_pct']:.1f}% (>12%)，而泛欧内部(DE €{SKU_STATS['NB-DB01']['country_net']['DE']:.2f} vs FR)仅差{SKU_STATS['NB-DB01']['pan_eu_spread_pct']:.1f}%。需管控UK大箱装低价跨境回流欧洲大陆。"],
        ['FC-400', 'VAT减免税差假象消除(不误警)',
         f"800g/400g/200g折算每100g后，IT含税€3.55/100g表面高出DE(€3.11)及UK(€3.11)达14.2%(>12%)；但辅食在IT税率10%、DE 7%、FR 5.5%、UK 0%，剔税后净价分别为IT €{SKU_STATS['FC-400']['country_net']['IT']:.2f}、UK €{SKU_STATS['FC-400']['country_net']['UK']:.2f}、FR €{SKU_STATS['FC-400']['country_net']['FR']:.2f}、DE €{SKU_STATS['FC-400']['country_net']['DE']:.2f}，最大净价差降至{SKU_STATS['FC-400']['max_net_spread_pct']:.1f}% (≤12%)，成功避免税差误警。"],
        ['FM-02', '脏数据清洗防假破价+样本<3提示',
         f"FR Amazon翻新低价€46.90(REFURBISHED_USED)与IT Prenatal缺货高价€119.00(OUT_OF_STOCK_SPIKE)被剔除；若未清洗则将制造>150%虚假价差。清洗后仅剩DE(€{SKU_STATS['FM-02']['country_net']['DE']:.2f})与UK(€{SKU_STATS['FM-02']['country_net']['UK']:.2f})共2条有效样本(<3条)，净价差仅{SKU_STATS['FM-02']['max_net_spread_pct']:.1f}%，并列入P0优先补采。"],
        ['BF-150 / BB-1000 / CM-50', '会员回退与边界保留校验判例',
         "P11(2025-11-08)落于7天有效窗边界保留；P12 Windeln €15.90属满€150受限会员价不予采信，回退€17.40+€2.90运费=€20.30(€8.53/支)；P32 BB-1000低库存仅剩3件属有货现货保留；P26 UK错标EUR与P35 IT错标GBP均按CURRENCY_MISLABEL剔除。"],
    ]
    write_table(
        wb, '窜货预警与税差假象判例',
        '跨国窜货预警SKU拆解、VAT税差假象消除与清洗边界判例说明',
        ['SKU/样本', '判例类型', '复算依据与业务处置建议'],
        case_rows,
        [20, 30, 105],
    )

    # Sheet 5: 定向补采清单
    supp_rows = [
        [r['priority'], r['country'], r['country_valid_total'], r['sku'], r['name'],
         r['sku_valid_total'], r['gap_reason'], r['rec_sites']]
        for r in SUPP_LIST
    ]
    write_table(
        wb, '定向补采清单',
        f"有效样本不足(<3条)国家及缺失国家定向补采清单（IT仅{COUNTRY_STATS['IT']['valid_count']}条有效<3；共{len(SUPP_LIST)}项补采任务）",
        ['补采优先级', '目标国家', '该国当前有效样本总数', 'SKU编码', '商品名称',
         '该SKU全欧有效样本数', '缺口原因(未采或被清洗剔除)', '建议补采站点'],
        supp_rows,
        [20, 10, 18, 11, 22, 18, 44, 34],
    )

    # Sheet 6: 口径与数据血缘说明
    cal_rows = [
        ['汇率政策', 'EUR/CNY=7.8000、GBP/CNY=9.1500 -> 交叉汇率 GBP/EUR=1.1731（EUR/EUR=1.0000）', '附件03 / EUR-01'],
        ['VAT剔除公式', '不含税净价(EUR) = 含税EUR总价 ÷ (1 + VAT)；DE(19%/7%辅食)、FR(20%/5.5%辅食)、IT(22%/10%辅食)、UK(20%/5%座椅/0%睡袋辅食)', '附件03 / EUR-01'],
        ['装量规格折算', '标准化不含税净价 = 不含税净价 × (统一换算基数 ÷ 实采装量)，对齐至每100片/100抽/100ml/100g/单支/单台/单件', '附件01 / EUR-01'],
        ['会员与运费口径', '通用可及(Prime/免费注册会员)取会员价且运费=0；受限门槛或无会员价取「页面现价+标注运费」', '附件04 / EUR-02'],
        ['脏数据清洗', '四类硬剔除：币种错标(2条)、缺货高挂(2条)、翻新二手(2条)、2025-11-08前超期快照(2条)；低库存3件与边界日保留', '附件02/04 / EUR-03'],
        ['分位与窜货阈值', 'P25/P50/P75按PERCENTILE.INC线性插值；单国代表价=P50；跨国最大净价差%>12.0%触发窜货预警', 'EUR-04'],
        ['定向补采触发', '国家有效样本<3条(IT=2条)或SKU有效样本<3条(FM-02=2条)/单国缺失(共10项缺口)触发分级补采', 'EUR-05'],
        ['数据血缘', 'SKU与单位←附件01；44条原始抓数←附件02；汇率与VAT←附件03；库存/成色/会员/币种核验←附件04；规则←附件05', '本台账'],
    ]
    write_table(
        wb, '口径与数据血缘说明',
        '欧洲跨站采价清洗与净价对标模型口径及数据血缘',
        ['口径项', '公式/定义', '依据来源'],
        cal_rows,
        [20, 88, 22],
    )

    wb.save(os.path.join(DEL, '欧洲四国跨站采价清洗与净价对标台账.xlsx'))


def build_stats():
    dirty_by_reason = {}
    for s in DIRTY_SAMPLES:
        r = EVAL[s['sid']]['primary_reason']
        dirty_by_reason.setdefault(r, []).append(s['sid'])

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby欧洲四国含税价跨站采集与本地货币/VAT剔除净价对标',
        bench_date=BENCH_DATE,
        valid_window=f'{WINDOW_START}~{BENCH_DATE}',
        fx=dict(eur_cny=FX_CNY['EUR'], gbp_cny=FX_CNY['GBP'], gbp_to_eur=FX_TO_EUR['GBP']),
        arbitrage_threshold_pct=round(ARBITRAGE_THRESHOLD * 100, 1),
        min_sample_threshold=MIN_COUNTRY_SAMPLES,
        counts=dict(
            sku_count=len(SKUS),
            raw_samples=len(SAMPLES),
            valid_samples=len(VALID_SAMPLES),
            dirty_samples=len(DIRTY_SAMPLES),
            dirty_by_reason=dirty_by_reason,
            arbitrage_skus=[sk['sku'] for sk in SKUS if SKU_STATS[sk['sku']]['arbitrage_alert']],
            normal_skus=[sk['sku'] for sk in SKUS if not SKU_STATS[sk['sku']]['arbitrage_alert']],
            insufficient_countries=[c for c in COUNTRIES if COUNTRY_STATS[c]['insufficient']],
            insufficient_skus=[sk['sku'] for sk in SKUS if SKU_STATS[sk['sku']]['valid_count'] < MIN_COUNTRY_SAMPLES],
            supplemental_tasks=len(SUPP_LIST),
        ),
        country_summary=COUNTRY_STATS,
        sku_summary=SKU_STATS,
        sample_eval={
            s['sid']: dict(
                sku=s['sku'], country=s['country'], site=s['site'],
                date=s['date'], valid=EVAL[s['sid']]['valid'],
                reason=EVAL[s['sid']]['primary_reason'],
                price_basis=EVAL[s['sid']]['price_basis'],
                adopted_orig=EVAL[s['sid']]['adopted_orig'],
                vat_rate=EVAL[s['sid']]['vat_rate'],
                std_gross_eur=EVAL[s['sid']]['std_gross_eur'],
                std_net_eur=EVAL[s['sid']]['std_net_eur'],
            )
            for s in SAMPLES
        },
        supplemental_list=SUPP_LIST,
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
    print('counts:', json.dumps(stats['counts'], ensure_ascii=False))
    for c in COUNTRIES:
        cs = COUNTRY_STATS[c]
        print(f"Country {c}: raw={cs['raw_count']} dirty={cs['dirty_count']} valid={cs['valid_count']} "
              f"P25/P50/P75={cs['p25']}/{cs['p50']}/{cs['p75']} insuf={cs['insufficient']}")
    for sk in SKUS:
        st = SKU_STATS[sk['sku']]
        print(f"SKU {st['sku']} ({st['name']}): valid={st['valid_count']}/{st['raw_count']} "
              f"P25/P50/P75={st['p25']}/{st['p50']}/{st['p75']} "
              f"nets={st['country_net']} panEU={st['pan_eu_spread_pct']}% ukEU={st['uk_eu_spread_pct']}% "
              f"maxNet={st['max_net_spread_pct']}% maxGross={st['max_gross_spread_pct']}% alert={st['arbitrage_alert']}")


if __name__ == '__main__':
    main()
