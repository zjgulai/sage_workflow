#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057255528238898 · 搜索与站内流量运营工作流/筛选商品目标关键词
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import os, sys, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave56_common as W

style_sheet = W.style_sheet
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 1. SKU 投放基线（附件01） ============
# sku, acos_cap%, budget$, kw_cap, vol_gate, cvr_bench(cat2)
SKUS = [
 ('NB-DB01','纸尿裤日用NB','消耗品/纸尿裤','成熟期',9.90,0.30,5200,12,800,0.22),
 ('NB-DB02','纸尿裤夜用NB+','消耗品/纸尿裤','成熟期',11.90,0.30,4800,12,800,0.22),
 ('NB-Pull','拉拉裤NB','消耗品/纸尿裤','成熟期',12.90,0.30,4600,12,800,0.22),
 ('FW-80','婴儿湿巾80抽','消耗品/湿巾','成熟期',4.90,0.32,3900,12,800,0.24),
 ('BF-150','防胀气奶瓶150ml','喂养/奶瓶','成长期',8.90,0.32,3100,10,300,0.15),
 ('SC-250','吸管杯250ml','喂养/学饮杯','成长期',12.90,0.32,2900,10,300,0.16),
 ('BS-4P','婴儿床品4件套','家居/床品','成熟期',39.90,0.35,3600,12,800,0.10),
 ('CM-90','护脊婴儿床垫90×190','家居/床垫','成长期',99.00,0.30,3400,10,300,0.09),
 ('BS-300','二类婴儿洗发沐浴','洗护/洗护','成熟期',8.90,0.30,4100,12,800,0.18),
 ('TK-100','早教积木100pcs','玩具/益智玩具','成熟期',24.90,0.30,3300,12,800,0.13),
 ('SW-60','婴儿感统球60cm','玩具/感统玩具','成熟期',19.90,0.30,2800,12,800,0.14),
 ('BB-1000','轻便婴儿车','出行/婴儿车','成长期',199.00,0.28,6200,10,300,0.06),
]
SKU = {s[0]: dict(name=s[1], cat=s[2], lc=s[3], price=s[4], acos=s[5], budget=s[6],
                kwcap=s[7], volgate=s[8], cvr=s[9]) for s in SKUS}

# ============ 2. 关键词候选池 ============
# (kw, tag[A-E], vol, comp, cpc, cvr|None, season, src, first_seen)
KWS = {
'NB-DB01': [
 ('newborn diapers size 1','A',24000,72,0.62,0.21,1.00,'关键词工具','2025-09-12'),
 ('NB diapers 40 count','A',18500,68,0.58,0.24,1.00,'关键词工具','2025-09-05'),
 ('newborn baby diapers','A',15200,75,0.71,0.19,1.00,'自动广告STR','2025-10-02'),
 ('size 1 diapers newborn','A',12800,70,0.55,0.22,1.00,'竞品反查','2025-09-20'),
 ('diapers for newborn babies','A',9800,66,0.60,0.20,1.00,'关键词工具','2025-09-18'),
 ('overnight diapers NB size','B',6200,58,0.48,0.25,0.90,'自动广告STR','2025-09-08'),
 ('daytime diapers newborn 40ct','B',5400,55,0.52,0.23,1.00,'人工补充','2025-10-11'),
 ('gentle diapers for sensitive skin','B',4800,61,0.66,0.18,1.00,'关键词工具','2025-09-25'),
 ('fragrance free newborn diapers','B',3900,52,0.44,0.26,1.00,'人工补充','2025-09-15'),
 ('diapers with wetness indicator','B',3100,57,0.50,0.21,0.95,'自动广告STR','2025-10-05'),
 ('soft cotton feel diapers NB','B',2600,49,0.41,0.24,1.00,'关键词工具','2025-09-28'),
 ('diapers for blowouts protection','B',2200,54,0.47,0.19,0.90,'人工补充','2025-10-08'),
 ('newborn essentials kit','C',6800,71,0.62,0.15,1.00,'关键词工具','2025-09-10'),
 ('baby shower gift set diapers','C',4500,63,0.64,0.10,0.80,'人工补充','2025-10-01'),
 ('hospital bag newborn must haves','C',5200,59,0.57,0.11,1.00,'关键词工具','2025-09-22'),
 ('first time mom newborn checklist','C',3100,56,0.53,0.09,1.00,'人工补充','2025-10-14'),
 ('pampers newborn diapers','D',33000,82,1.10,0.28,1.00,'竞品反查','2025-09-03'),
 ('huggies NB diapers','D',27500,79,0.95,0.26,1.00,'自动广告STR','2025-09-07'),
 ('pampers swaddlers size 1','D',19800,77,0.88,0.25,1.00,'关键词工具','2025-09-11'),
 ('adult diapers large size','E',41000,69,0.58,0.15,1.00,'自动广告STR','2025-09-06'),
 ('diaper rash cream zinc','E',8900,51,0.39,0.18,0.90,'关键词工具','2025-10-03'),
 ('reusable cloth diapers','E',12600,64,0.61,0.17,0.85,'人工补充','2025-09-19'),
 ('baby nasal aspirator electric','E',2100,60,0.48,0.19,0.90,'关键词工具','2025-10-10'),
 ('NB diapers quilted soft','B',700,58,0.45,None,1.00,'人工补充','2025-10-12'),
],
'NB-DB02': [
 ('overnight diapers NB plus','A',9800,66,0.72,0.23,1.00,'关键词工具','2025-09-09'),
 ('night time diapers newborn','A',8400,63,0.68,0.21,1.00,'自动广告STR','2025-09-14'),
 ('NB+ overnight diapers 36ct','A',5200,58,0.61,0.25,1.00,'人工补充','2025-10-06'),
 ('diapers for nighttime leaks','A',4600,60,0.74,0.19,0.95,'关键词工具','2025-09-24'),
 ('extra absorbency overnight diapers','B',4100,55,0.59,0.24,1.00,'自动广告STR','2025-09-16'),
 ('12 hour leak protection diapers','B',3800,57,0.63,0.22,0.95,'关键词工具','2025-10-09'),
 ('diapers with wetness indicator overnight','B',2900,52,0.51,0.26,1.00,'人工补充','2025-09-21'),
 ('soft overnight diapers sensitive skin','B',2400,49,0.47,0.23,1.00,'关键词工具','2025-10-02'),
 ('sleep training baby essentials','C',5600,62,0.66,0.14,0.90,'关键词工具','2025-09-12'),
 ('newborn night routine must haves','C',3300,54,0.58,0.12,1.00,'人工补充','2025-10-10'),
 ('pampers overnight diapers','D',15200,80,0.92,0.27,1.00,'竞品反查','2025-09-04'),
 ('huggies overnites','D',8900,74,0.78,0.24,1.00,'自动广告STR','2025-09-17'),
 ('adult overnight diapers','E',9800,67,0.64,0.16,1.00,'自动广告STR','2025-09-08'),
 ('diaper pail liners refill','E',5600,53,0.42,0.19,0.85,'关键词工具','2025-10-07'),
 ('bamboo fiber diapers NB','B',2400,61,0.55,None,1.00,'人工补充','2025-10-12'),
],
'NB-Pull': [
 ('pull up diapers newborn','A',11200,70,0.78,0.22,1.00,'关键词工具','2025-09-10'),
 ('NB pull ups diapers','A',9600,67,0.72,0.24,1.00,'自动广告STR','2025-09-13'),
 ('newborn pull up diapers 30ct','A',7800,62,0.69,0.21,1.00,'关键词工具','2025-09-22'),
 ('training pants for newborns','A',5400,65,0.81,0.18,0.95,'人工补充','2025-10-03'),
 ('leak proof pull ups NB','B',4700,58,0.63,0.25,1.00,'关键词工具','2025-09-15'),
 ('gentle pull ups for sensitive skin','B',3900,55,0.60,0.23,1.00,'人工补充','2025-09-27'),
 ('pull ups with wetness indicator','B',3300,53,0.57,0.26,0.95,'自动广告STR','2025-10-05'),
 ('overnight pull ups newborn','B',2800,50,0.52,0.24,0.90,'关键词工具','2025-09-19'),
 ('potty training starter kit baby','C',6200,69,0.74,0.14,0.85,'关键词工具','2025-09-11'),
 ('baby essentials gift set','C',4100,60,0.65,0.11,1.00,'人工补充','2025-10-08'),
 ('pampers easy ups newborn','D',18600,83,1.05,0.26,1.00,'竞品反查','2025-09-05'),
 ('huggies little movers NB','D',12400,78,0.88,0.25,1.00,'自动广告STR','2025-09-18'),
 ('pampers splashers swim pants','D',7400,76,0.82,0.21,0.40,'关键词工具','2025-10-01'),
 ('adult pull ups diapers','E',13500,68,0.66,0.17,1.00,'自动广告STR','2025-09-07'),
 ('cloth diaper inserts reusable','E',6800,57,0.48,0.18,0.90,'关键词工具','2025-10-09'),
 ('swim diapers for babies','E',8900,72,0.70,0.15,0.35,'人工补充','2025-09-23'),
 ('diaper genie disposal system','E',9800,56,0.55,0.14,0.90,'关键词工具','2025-09-16'),
 ('NB pull ups ultra absorbent','B',1800,54,0.60,None,1.00,'人工补充','2025-10-13'),
],
'FW-80': [
 ('baby wipes 80 count','A',15600,74,0.92,0.26,1.00,'关键词工具','2025-09-08'),
 ('unscented baby wipes bulk','A',12400,71,0.85,0.24,1.00,'自动广告STR','2025-09-12'),
 ('baby wipes sensitive skin','A',18900,76,0.98,0.25,1.00,'关键词工具','2025-09-15'),
 ('hypoallergenic baby wipes','A',14200,73,0.88,0.23,0.95,'人工补充','2025-09-20'),
 ('newborn baby wipes gentle','A',9800,69,0.61,0.24,1.00,'自动广告STR','2025-10-02'),
 ('organic baby wipes','A',11400,70,0.35,0.25,1.00,'关键词工具','2025-09-18'),
 ('fragrance free baby wipes 80ct','B',6800,57,0.33,0.27,1.00,'人工补充','2025-09-25'),
 ('sensitive skin baby wipes no alcohol','B',5900,55,0.31,0.28,1.00,'关键词工具','2025-09-28'),
 ('baby wipes for diaper rash prevention','B',4400,52,0.29,0.25,0.95,'人工补充','2025-10-04'),
 ('thick baby wipes for messy eaters','B',3800,49,0.27,0.24,1.00,'自动广告STR','2025-09-21'),
 ('baby wipes refill pack','B',5200,58,0.34,0.26,0.90,'关键词工具','2025-10-06'),
 ('alcohol free baby wipes','B',4700,53,0.30,0.27,1.00,'人工补充','2025-09-16'),
 ('newborn care gift set','C',4900,59,0.36,0.15,1.00,'关键词工具','2025-09-13'),
 ('baby essentials for new parents','C',8100,66,0.45,0.13,1.00,'关键词工具','2025-10-09'),
 ('baby shower gift basket','C',5600,61,0.41,0.12,0.85,'人工补充','2025-09-26'),
 ('waterwipes sensitive 12 pack','D',24500,81,0.95,0.30,1.00,'竞品反查','2025-09-04'),
 ('pampers sensitive wipes','D',13200,77,0.72,0.28,1.00,'自动广告STR','2025-09-11'),
 ('huggies natural care wipes','D',9800,75,0.68,0.26,1.00,'关键词工具','2025-09-19'),
 ('makeup remover wipes adult','E',15200,62,0.48,0.18,1.00,'自动广告STR','2025-09-09'),
 ('pet grooming wipes','E',7800,55,0.36,0.14,0.90,'关键词工具','2025-10-07'),
 ('disinfecting wipes bulk','E',11400,59,0.44,0.19,1.00,'人工补充','2025-09-23'),
 ('hand sanitizer wipes travel','E',6400,51,0.39,0.16,0.80,'关键词工具','2025-10-12'),
 ('baby wipes for eczema','B',720,50,0.28,0.26,1.00,'人工补充','2025-10-14'),
 ('sensitive wipes baby no fragrance','B',1500,82,0.30,0.27,1.00,'人工补充','2025-10-13'),
],
'BF-150': [
 ('anti colic baby bottles 150ml','A',5400,68,0.78,0.18,1.00,'关键词工具','2025-09-10'),
 ('glass baby bottles anti colic','A',4800,65,0.72,0.17,0.95,'自动广告STR','2025-09-14'),
 ('newborn baby bottles slow flow','A',6100,70,0.85,0.16,1.00,'关键词工具','2025-09-08'),
 ('baby bottles for breastfed babies','A',3900,62,0.66,0.19,1.00,'人工补充','2025-10-01'),
 ('anti colic bottles newborn','A',4200,64,0.41,0.18,1.00,'竞品反查','2025-09-22'),
 ('vented baby bottles no drip','B',3600,56,0.38,0.21,1.00,'关键词工具','2025-09-15'),
 ('wide neck baby bottles 150ml','B',3100,54,0.35,0.20,0.95,'人工补充','2025-09-27'),
 ('baby bottles with soft silicone nipple','B',2900,51,0.33,0.22,1.00,'关键词工具','2025-10-03'),
 ('drip free baby bottles','B',2400,48,0.30,0.23,1.00,'自动广告STR','2025-09-18'),
 ('baby bottles dishwasher safe','B',2700,52,0.36,0.19,0.90,'关键词工具','2025-10-05'),
 ('colic relief baby bottles','B',2000,50,0.34,0.21,1.00,'人工补充','2025-09-25'),
 ('newborn feeding essentials kit','C',4400,60,0.40,0.10,1.00,'关键词工具','2025-09-11'),
 ('baby shower gift bottle set','C',3300,57,0.42,0.11,0.85,'人工补充','2025-10-07'),
 ('first time mom feeding guide','C',3800,59,0.44,0.08,1.00,'关键词工具','2025-09-20'),
 ('pigeon anti colic bottle','D',8900,76,0.68,0.25,1.00,'竞品反查','2025-09-05'),
 ('tommee tippee bottles','D',7200,74,0.62,0.24,1.00,'自动广告STR','2025-09-12'),
 ('avent baby bottles','D',9600,79,0.75,0.26,1.00,'关键词工具','2025-09-09'),
 ('nanobebe baby bottles','D',5400,73,0.58,0.23,1.00,'人工补充','2025-10-10'),
 ('baby doll clothes set','E',6800,54,0.46,0.10,1.00,'关键词工具','2025-09-16'),
 ('sports water bottle 32oz','E',21400,63,0.61,0.12,1.00,'自动广告STR','2025-09-07'),
 ('wine glasses stemless set','E',12800,58,0.52,0.13,0.95,'人工补充','2025-10-04'),
 ('bottle opener kitchen gadget','E',4200,49,0.38,0.15,0.80,'关键词工具','2025-09-24'),
],
'SC-250': [
 ('sippy cup for toddlers 250ml','A',3800,66,0.74,0.17,1.00,'关键词工具','2025-09-11'),
 ('spoutless sippy cup kids','A',4200,68,0.81,0.16,1.00,'自动广告STR','2025-09-15'),
 ('leak proof straw cup toddler','A',3500,64,0.69,0.18,0.95,'关键词工具','2025-09-20'),
 ('kids straw cup 250ml','A',2900,60,0.58,0.19,1.00,'人工补充','2025-10-02'),
 ('360 degree rotating straw cup','B',2400,52,0.44,0.21,1.00,'关键词工具','2025-09-18'),
 ('straw cup with handles toddler','B',2100,50,0.41,0.22,1.00,'人工补充','2025-09-26'),
 ('straw cup for 1 year old','B',1900,48,0.39,0.20,0.90,'关键词工具','2025-10-05'),
 ('straw training cup no spill','B',1700,46,0.37,0.23,1.00,'自动广告STR','2025-09-23'),
 ('weighted straw cup toddler','B',1400,44,0.35,0.24,0.85,'人工补充','2025-10-08'),
 ('toddler essentials gift set','C',5200,62,0.57,0.11,1.00,'关键词工具','2025-09-12'),
 ('first birthday gift ideas toddler','C',4100,59,0.54,0.10,0.90,'人工补充','2025-10-01'),
 ('toddler meal prep essentials','C',4600,61,0.60,0.09,1.00,'关键词工具','2025-09-19'),
 ('munchkin miracle 360 cup','D',6800,75,0.72,0.25,1.00,'竞品反查','2025-09-06'),
 ('nuk learner cup','D',5400,72,0.66,0.23,1.00,'自动广告STR','2025-09-13'),
 ('camelbak kids straw bottle','D',6100,73,0.69,0.24,1.00,'关键词工具','2025-09-10'),
 ('nuk simple learner cup','D',3900,70,0.60,0.22,1.00,'人工补充','2025-10-09'),
 ('coffee tumbler straw 40oz','E',15600,61,0.67,0.10,1.00,'自动广告STR','2025-09-08'),
 ('sports water bottle straw','E',18900,64,0.71,0.09,1.00,'关键词工具','2025-09-14'),
 ('baby doll stroller toy','E',8900,55,0.49,0.12,0.80,'人工补充','2025-10-06'),
 ('travel mug insulated steel','E',11200,57,0.62,0.11,1.00,'关键词工具','2025-09-17'),
 ('straw cup for 6 month old','A',260,45,0.35,0.21,1.00,'人工补充','2025-10-12'),
 ('leak proof sippy cup toddler','A',3200,81,0.60,0.18,1.00,'关键词工具','2025-10-10'),
],
'BS-4P': [
 ('baby crib bedding set','A',9800,71,1.25,0.11,1.00,'关键词工具','2025-09-09'),
 ('crib sheets baby 4 piece set','A',8400,68,1.12,0.12,1.00,'自动广告STR','2025-09-14'),
 ('baby bedding sets for girls','A',6200,66,1.05,0.10,1.00,'关键词工具','2025-09-19'),
 ('neutral baby crib bedding','A',5100,63,0.98,0.11,0.95,'人工补充','2025-10-02'),
 ('crib bedding set unisex grey','A',4300,61,0.92,0.12,1.00,'关键词工具','2025-09-24'),
 ('100 cotton baby crib sheets','B',4600,58,0.82,0.13,1.00,'人工补充','2025-09-16'),
 ('fitted crib sheets with elastic','B',3900,55,0.74,0.14,1.00,'关键词工具','2025-09-28'),
 ('crib bumper set safe','B',3300,57,0.79,0.12,0.90,'人工补充','2025-10-05'),
 ('crib skirt dust ruffle','B',2900,52,0.68,0.13,1.00,'关键词工具','2025-09-21'),
 ('crib bedding for sensitive skin','B',2500,50,0.65,0.15,1.00,'人工补充','2025-10-08'),
 ('crib sheet deep pocket','B',2100,48,0.60,0.14,0.85,'关键词工具','2025-09-26'),
 ('baby nursery essentials gift','C',5800,64,0.95,0.07,1.00,'关键词工具','2025-09-11'),
 ('newborn baby shower gifts','C',7200,69,1.18,0.06,0.90,'人工补充','2025-10-03'),
 ('baby registry must haves','C',4400,60,0.88,0.08,1.00,'关键词工具','2025-09-18'),
 ('nursery decor for baby girl','C',5600,62,0.91,0.07,0.80,'人工补充','2025-10-09'),
 ('carter baby bedding set','D',11200,77,1.45,0.13,1.00,'竞品反查','2025-09-05'),
 ('aden anais crib sheets','D',7800,74,1.32,0.14,1.00,'自动广告STR','2025-09-12'),
 ('mickey mouse crib bedding','D',9600,76,1.38,0.12,1.00,'关键词工具','2025-09-16'),
 ('cloud b crib bedding','D',5400,72,1.20,0.15,1.00,'人工补充','2025-10-07'),
 ('adult bedding king size','E',14500,67,1.02,0.09,1.00,'自动广告STR','2025-09-08'),
 ('dog bed orthopedic large','E',9800,59,0.71,0.10,0.90,'关键词工具','2025-10-01'),
 ('weighted blanket for adults','E',12600,62,0.85,0.11,1.00,'人工补充','2025-09-23'),
 ('crib tent canopy mesh','E',4800,55,0.62,0.13,0.70,'关键词工具','2025-10-10'),
],
'CM-90': [
 ('crib mattress baby 90x190','A',3600,69,2.45,0.10,1.00,'关键词工具','2025-09-10'),
 ('infant crib mattress breathable','A',3100,66,2.30,0.11,0.95,'自动广告STR','2025-09-15'),
 ('baby mattress for crib standard size','A',2800,63,2.10,0.09,1.00,'关键词工具','2025-09-20'),
 ('newborn crib mattress firm','A',2400,60,1.95,0.10,1.00,'人工补充','2025-10-02'),
 ('breathable crib mattress baby','B',2200,57,1.75,0.12,1.00,'关键词工具','2025-09-17'),
 ('hypoallergenic baby mattress','B',1900,54,1.60,0.13,1.00,'人工补充','2025-09-26'),
 ('dual sided crib mattress infant toddler','B',1700,51,1.45,0.11,0.90,'关键词工具','2025-10-04'),
 ('organic cotton crib mattress','B',1500,49,1.38,0.12,0.85,'人工补充','2025-09-24'),
 ('baby nursery setup guide essentials','C',3400,62,1.85,0.06,1.00,'关键词工具','2025-09-11'),
 ('newborn sleeping essentials','C',2900,58,1.70,0.07,0.95,'人工补充','2025-10-06'),
 ('baby registry top picks','C',2600,55,1.55,0.05,1.00,'关键词工具','2025-09-19'),
 ('newton baby crib mattress','D',4800,76,2.85,0.14,1.00,'竞品反查','2025-09-04'),
 ('halo sleep mattress','D',3900,73,2.60,0.15,1.00,'自动广告STR','2025-09-13'),
 ('graco crib mattress','D',4400,75,2.70,0.13,1.00,'关键词工具','2025-09-08'),
 ('dream on me crib mattress','D',3200,71,2.40,0.12,1.00,'人工补充','2025-10-09'),
 ('mattress topper queen size','E',11200,61,1.90,0.08,1.00,'自动广告STR','2025-09-09'),
 ('dog crate mattress medium','E',6800,56,1.40,0.09,0.90,'关键词工具','2025-10-03'),
 ('floor mattress camping','E',8900,58,1.60,0.07,1.00,'人工补充','2025-09-16'),
 ('air mattress twin size','E',12400,59,1.75,0.08,0.95,'关键词工具','2025-10-07'),
 ('crib mattress organic wool','B',480,53,1.60,0.12,1.00,'人工补充','2025-10-12'),
],
'BS-300': [
 ('baby shampoo and body wash','A',9800,72,0.85,0.20,1.00,'关键词工具','2025-09-10'),
 ('tear free baby wash','A',8400,69,0.78,0.21,1.00,'自动广告STR','2025-09-14'),
 ('2 in 1 baby shampoo wash','A',7200,67,0.71,0.22,1.00,'关键词工具','2025-09-19'),
 ('newborn baby wash gentle','A',6100,65,0.66,0.23,1.00,'人工补充','2025-10-01'),
 ('fragrance free baby shampoo','A',5400,63,0.58,0.24,0.95,'关键词工具','2025-09-23'),
 ('organic baby wash shampoo','A',4600,62,0.45,0.25,1.00,'竞品反查','2025-09-16'),
 ('sensitive skin baby wash no tears','B',3800,56,0.40,0.27,1.00,'关键词工具','2025-09-18'),
 ('baby wash for eczema prone skin','B',3200,54,0.37,0.28,0.95,'人工补充','2025-09-27'),
 ('hypoallergenic baby shampoo wash','B',2900,52,0.35,0.26,1.00,'关键词工具','2025-10-03'),
 ('baby wash no sulfates paraben free','B',2500,50,0.33,0.29,1.00,'人工补充','2025-09-21'),
 ('calming baby wash chamomile','B',2200,48,0.31,0.25,0.90,'关键词工具','2025-10-06'),
 ('baby wash refill pouch','B',1900,46,0.29,0.24,0.85,'自动广告STR','2025-09-25'),
 ('newborn bath time essentials','C',4400,60,0.44,0.12,1.00,'关键词工具','2025-09-12'),
 ('baby spa gift set','C',3100,56,0.40,0.13,0.90,'人工补充','2025-10-08'),
 ('newborn skincare routine guide','C',3700,58,0.46,0.10,1.00,'关键词工具','2025-09-19'),
 ('dove baby wash','D',14200,78,0.82,0.26,1.00,'竞品反查','2025-09-05'),
 ('aveeno baby wash','D',9800,75,0.71,0.27,1.00,'自动广告STR','2025-09-11'),
 ('mustela baby wash','D',6200,72,0.64,0.28,1.00,'关键词工具','2025-09-17'),
 ('johnson baby shampoo','D',11500,79,0.88,0.25,1.00,'人工补充','2025-10-02'),
 ('adult dandruff shampoo','E',13400,57,0.52,0.13,1.00,'自动广告STR','2025-09-08'),
 ('dog shampoo oatmeal','E',8900,54,0.41,0.15,0.90,'关键词工具','2025-10-04'),
 ('body wash for men','E',16800,60,0.63,0.11,1.00,'人工补充','2025-09-15'),
 ('face wash cleanser foaming','E',9400,52,0.44,0.14,1.00,'关键词工具','2025-10-09'),
],
'TK-100': [
 ('wooden blocks for toddlers','A',6800,67,0.82,0.15,1.00,'关键词工具','2025-09-10'),
 ('building blocks for kids 3+','A',5400,64,0.75,0.16,1.00,'自动广告STR','2025-09-14'),
 ('educational toys for toddlers blocks','A',4900,62,0.71,0.17,0.95,'关键词工具','2025-09-19'),
 ('100 piece building blocks kids','A',4200,60,0.68,0.15,1.00,'人工补充','2025-10-02'),
 ('montessori toys for toddlers','A',5800,66,0.79,0.14,1.00,'关键词工具','2025-09-16'),
 ('non toxic wooden blocks baby safe','B',3600,55,0.58,0.19,1.00,'人工补充','2025-09-22'),
 ('large building blocks for babies','B',3100,53,0.54,0.20,1.00,'关键词工具','2025-09-27'),
 ('wooden stacking blocks toddler','B',2800,51,0.50,0.21,0.90,'自动广告STR','2025-10-04'),
 ('color sorting blocks preschool','B',2400,49,0.46,0.22,1.00,'人工补充','2025-09-18'),
 ('storage bin included blocks set','B',2000,47,0.43,0.20,0.85,'关键词工具','2025-10-07'),
 ('stem toys for toddlers gift','C',5200,63,0.69,0.09,1.00,'关键词工具','2025-09-11'),
 ('first learning toys for baby','C',4100,59,0.61,0.10,0.90,'人工补充','2025-10-03'),
 ('christmas toys for toddlers','C',8900,70,0.88,0.11,1.00,'自动广告STR','2025-09-05'),
 ('baby shower educational gifts','C',3300,56,0.55,0.08,1.00,'关键词工具','2025-10-08'),
 ('toddler birthday gift ideas','C',4800,61,0.66,0.09,0.85,'人工补充','2025-09-25'),
 ('melissa and doug blocks','D',7400,76,0.95,0.22,1.00,'竞品反查','2025-09-06'),
 ('lego duplo compatible blocks','D',9800,79,1.05,0.24,1.00,'自动广告STR','2025-09-10'),
 ('hape blocks alternative','D',4600,73,0.88,0.21,1.00,'关键词工具','2025-10-01'),
 ('magna tiles building set','D',6200,75,0.92,0.23,1.00,'人工补充','2025-09-21'),
 ('magnetic tiles neon','E',11500,68,0.84,0.13,1.00,'自动广告STR','2025-09-08'),
 ('foam play blocks baby','E',7800,62,0.66,0.12,0.80,'关键词工具','2025-10-05'),
 ('building bricks city set','E',13400,66,0.89,0.14,1.00,'人工补充','2025-09-15'),
 ('puzzle mat foam kids','E',5600,57,0.59,0.13,0.90,'关键词工具','2025-10-10'),
 ('montessori practical life toys','A',2100,83,0.72,0.16,1.00,'关键词工具','2025-10-11'),
],
'SW-60': [
 ('baby sensory ball 60cm','A',2800,62,0.58,0.16,1.00,'关键词工具','2025-09-12'),
 ('sensory play ball for infants','A',2400,59,0.52,0.18,1.00,'自动广告STR','2025-09-17'),
 ('tummy time sensory ball baby','A',2100,56,0.48,0.19,1.00,'关键词工具','2025-09-22'),
 ('inflatable sensory ball baby','A',1900,54,0.45,0.17,0.90,'人工补充','2025-10-01'),
 ('baby play ball with sounds','A',1700,52,0.42,0.20,1.00,'关键词工具','2025-09-26'),
 ('weighted sensory ball for babies','B',1500,50,0.40,0.21,1.00,'人工补充','2025-09-28'),
 ('non toxic baby play ball','B',1400,48,0.38,0.22,1.00,'关键词工具','2025-10-03'),
 ('sensory ball for autism baby','B',1600,51,0.41,0.19,0.95,'人工补充','2025-10-06'),
 ('multi texture baby ball','B',1200,46,0.36,0.23,1.00,'关键词工具','2025-09-20'),
 ('baby play gym essentials','C',4200,61,0.55,0.10,1.00,'关键词工具','2025-09-11'),
 ('newborn development toys set','C',3600,58,0.50,0.09,0.90,'人工补充','2025-10-04'),
 ('sensory bin fillers for babies','C',3100,55,0.46,0.11,1.00,'关键词工具','2025-09-18'),
 ('swim play ball for babies','C',2800,57,0.44,0.12,0.30,'人工补充','2025-10-08'),
 ('sensory ball for water table','C',2400,55,0.42,0.13,0.35,'关键词工具','2025-09-25'),
 ('baby shower sensory gifts','C',3900,60,0.53,0.09,1.00,'关键词工具','2025-10-09'),
 ('sassy developmental ball','D',3900,72,0.66,0.25,1.00,'竞品反查','2025-09-05'),
 ('edushape ball set','D',3100,70,0.61,0.24,1.00,'自动广告STR','2025-09-13'),
 ('fisher price ball baby','D',4400,74,0.71,0.23,1.00,'关键词工具','2025-09-08'),
 ('exercise ball for adults 65cm','E',19800,63,0.73,0.08,1.00,'自动广告STR','2025-09-09'),
 ('yoga ball with pump','E',12400,59,0.64,0.09,1.00,'关键词工具','2025-10-02'),
 ('dog chew ball large','E',8900,54,0.51,0.12,0.90,'人工补充','2025-09-16'),
 ('massage ball set for feet','E',6800,52,0.47,0.10,1.00,'关键词工具','2025-10-07'),
],
'BB-1000': [
 ('lightweight stroller for travel','A',6600,71,2.85,0.075,1.00,'关键词工具','2025-09-10'),
 ('compact baby stroller one hand fold','A',5800,68,2.60,0.080,1.00,'自动广告STR','2025-09-15'),
 ('travel stroller for airplane','A',7200,74,3.05,0.070,0.95,'关键词工具','2025-09-20'),
 ('umbrella stroller lightweight','A',4900,65,2.30,0.085,1.00,'人工补充','2025-10-02'),
 ('baby stroller under 20 lbs','A',4100,62,2.10,0.090,1.00,'关键词工具','2025-09-24'),
 ('foldable stroller newborn','A',5400,69,2.55,0.078,1.00,'自动广告STR','2025-09-17'),
 ('stroller with big canopy UPF50','B',3800,58,1.85,0.095,1.00,'人工补充','2025-09-26'),
 ('stroller with storage basket','B',3500,56,1.75,0.098,1.00,'关键词工具','2025-10-04'),
 ('one hand fold stroller travel','B',3200,54,1.65,0.10,0.95,'人工补充','2025-09-21'),
 ('stroller with adjustable handlebar','B',2900,52,1.55,0.09,1.00,'关键词工具','2025-10-06'),
 ('reclining stroller for newborn','B',2600,50,1.45,0.088,0.90,'人工补充','2025-09-19'),
 ('stroller with cup holder','B',2200,48,1.35,0.092,0.85,'关键词工具','2025-10-08'),
 ('traveling with baby tips essentials','C',4800,63,1.95,0.045,1.00,'关键词工具','2025-09-11'),
 ('family vacation baby gear','C',4100,60,1.80,0.048,1.00,'人工补充','2025-10-01'),
 ('airport survival kit baby','C',3600,57,1.70,0.042,0.90,'关键词工具','2025-09-18'),
 ('stroller fan for hot weather','C',2900,55,1.50,0.05,0.30,'人工补充','2025-10-05'),
 ('baby jogger city mini','D',8900,78,3.20,0.11,1.00,'竞品反查','2025-09-04'),
 ('uppababy vista stroller','D',11200,81,3.60,0.12,1.00,'自动广告STR','2025-09-08'),
 ('chicco bravo stroller','D',6400,75,2.95,0.10,1.00,'关键词工具','2025-09-13'),
 ('graco modes stroller','D',5800,73,2.80,0.09,1.00,'人工补充','2025-10-07'),
 ('electric scooter for kids','E',14500,66,2.40,0.07,1.00,'自动广告STR','2025-09-09'),
 ('bike trailer for children','E',9800,62,2.10,0.08,0.90,'关键词工具','2025-10-02'),
 ('dog stroller pet carrier','E',7600,58,1.90,0.09,0.85,'人工补充','2025-09-16'),
 ('wheelchair stroller transport','E',5400,55,1.65,0.06,0.80,'关键词工具','2025-10-10'),
 ('compact stroller for preemies','A',280,52,1.40,0.09,1.00,'人工补充','2025-10-13'),
],
}
LEVEL_NAME = {'A':'核心品类词','B':'规格属性词','C':'场景人群词','D':'竞品品牌词','E':'无关词'}
MATCH = {'A':'精准+词组','B':'词组','C':'广泛'}

# ============ 3. 筛选管线（KS-01~09） ============
def cpc_cap(sku):
    s = SKU[sku]
    return round(s['price'] * s['acos'] * s['cvr'], 4)

def eff_cvr(kw, sku):
    """有效转化率：有数据用实测；缺失按类目基准×60%（KS-06b/KS-09口径）"""
    return kw['cvr'] if kw['cvr'] is not None else round(SKU[sku]['cvr'] * 0.6, 4)

recs = []
for sku, kws in KWS.items():
    cap = cpc_cap(sku)
    for i, (kw, tag, vol, comp, cpc, cvr, season, src, seen) in enumerate(kws, 1):
        recs.append(dict(kid=f'KW-{sku}-{i:02d}', sku=sku, kw=kw, tag=tag,
                         level=LEVEL_NAME[tag], vol=vol, comp=comp, cpc=cpc,
                         cvr=cvr, season=season, src=src, seen=seen,
                         cvr_bench=SKU[sku]['cvr'], cpc_cap=cap,
                         vol_gate=SKU[sku]['volgate'], kwcap=SKU[sku]['kwcap']))

# 逐词判定：返回 (结果, 原因码, 说明)
def judge(r):
    s = SKU[r['sku']]
    if r['tag'] == 'E':
        return ('淘汰', 'R-E', 'KS-02 E级无关词一律淘汰')
    if r['tag'] == 'D':
        return ('否定', 'R-D', 'KS-02 D级竞品品牌词转入否定词清单')
    # A/B/C 进入效率过滤
    if r['vol'] < r['vol_gate']:
        return ('淘汰', 'R-VOL', f"KS-03 月搜索量{r['vol']}<{r['vol_gate']}门槛")
    if r['comp'] > 80:
        return ('淘汰', 'R-COMP', f"KS-04 竞争指数{r['comp']}>80上限")
    if r['cpc'] > r['cpc_cap']:
        return ('淘汰', 'R-CPC', f"KS-05 建议CPC{r['cpc']:.2f}>CPC上限{r['cpc_cap']:.2f}")
    bench_min = round(r['cvr_bench'] * 0.6, 4)
    if r['cvr'] is None:
        if r['vol'] < 2000:
            return ('淘汰', 'R-CVR', f"KS-06b 无转化数据且月搜索量{r['vol']}<2000")
        # 新词豁免通过
    else:
        if r['cvr'] < bench_min:
            return ('淘汰', 'R-CVR', f"KS-06 转化率{r['cvr']:.2%}<{r['cvr_bench']:.0%}×60%={bench_min:.1%}")
    if r['season'] < 0.6:
        return ('延后', 'R-SEASON', f"KS-07 季节系数{r['season']:.2f}<0.6，延后至对应季节窗口")
    return ('入选', 'PASS', '通过KS-01~07全部过滤')

for r in recs:
    res, code, note = judge(r)
    r['result'] = res; r['reason'] = code; r['reason_note'] = note
    r['new_word'] = (r['cvr'] is None and r['vol'] >= 2000)

# KS-09：每SKU按得分降序截断到 kwcap
for sku in SKU:
    pool = [r for r in recs if r['sku'] == sku and r['result'] == '入选']
    pool.sort(key=lambda r: -(r['vol'] * eff_cvr(r, sku) / (1 + r['comp'] / 100)))
    for rank, r in enumerate(pool, 1):
        r['score'] = round(r['vol'] * eff_cvr(r, sku) / (1 + r['comp'] / 100), 1)
        r['rank'] = rank
        if rank > SKU[sku]['kwcap']:
            r['result'] = '候补'
            r['reason'] = 'R-CAP'
            r['reason_note'] = f"KS-09 入选词数超上限{SKU[sku]['kwcap']}，得分排名{rank}截断至候补池"

sel = [r for r in recs if r['result'] == '入选']
neg = [r for r in recs if r['result'] == '否定']
dfr = [r for r in recs if r['result'] == '延后']
bak = [r for r in recs if r['result'] == '候补']
tot = [r for r in recs if r['result'] == '淘汰']

# 每SKU汇总
per_sku = {}
for s in SKU:
    rs = [r for r in recs if r['sku'] == s]
    per_sku[s] = dict(
        total=len(rs),
        lv={t: sum(1 for r in rs if r['tag'] == t) for t in 'ABCDE'},
        sel=sum(1 for r in rs if r['result'] == '入选'),
        neg=sum(1 for r in rs if r['result'] == '否定'),
        dfr=sum(1 for r in rs if r['result'] == '延后'),
        bak=sum(1 for r in rs if r['result'] == '候补'),
        elim=sum(1 for r in rs if r['result'] == '淘汰'),
        reasons={c: sum(1 for r in rs if r['reason'] == c) for c in ['R-E','R-D','R-VOL','R-COMP','R-CPC','R-CVR','R-SEASON','R-CAP']},
        mt={m: sum(1 for r in rs if r['result']=='入选' and MATCH[r['tag']]==m) for m in set(MATCH.values())},
        neww=sum(1 for r in rs if r['new_word'] and r['result'] in ('入选','候补')),
    )

summary = dict(total=len(recs), sel=len(sel), neg=len(neg), dfr=len(dfr), bak=len(bak), elim=len(tot),
               per_sku=per_sku,
               reason_tot={c: sum(1 for r in recs if r['reason'] == c) for c in ['R-E','R-D','R-VOL','R-COMP','R-CPC','R-CVR','R-SEASON','R-CAP']},
               mt_tot={m: sum(1 for r in sel if MATCH[r['tag']] == m) for m in set(MATCH.values())},
               tag_tot={t: sum(1 for r in recs if r['tag'] == t) for t in 'ABCDE'})
json.dump(dict(recs=recs, per_sku=per_sku, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print(json.dumps(summary['reason_tot'], ensure_ascii=False))
print('total', summary['total'], 'sel', summary['sel'], 'neg', summary['neg'], 'dfr', summary['dfr'], 'bak', summary['bak'], 'elim', summary['elim'])
print('mt', summary['mt_tot'], 'tags', summary['tag_tot'])
for s, v in per_sku.items():
    print(s, 'sel', v['sel'], 'neg', v['neg'], 'dfr', v['dfr'], 'bak', v['bak'], 'elim', v['elim'], 'mt', v['mt'], 'new', v['neww'])

# ============ 4. 附件01 在售SKU与投放基线 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = 'SKU投放基线'
hdr = ['SKU编码','商品名称','类目','生命周期','售价USD','目标ACOS上限','SP月预算USD','目标关键词数上限','月搜索量门槛','类目基准转化率','说明']
data = []
for s in SKUS:
    sku, name, cat, lc, price, acos, budget, kwcap, volgate, cvr = s
    data.append([sku, name, cat, lc, price, f'{acos:.0%}', budget, kwcap, volgate, f'{cvr:.0%}',
                 '双11投放窗口2025-11-08~11-21；目标ACOS上限=广告ACOS不得超过该值'])
style_sheet(ws, hdr, data, [10,20,14,9,10,13,12,14,13,14,40],
 '棉朵BloomBaby · 附件01 在售SKU与投放基线（Amazon US站 · 数据基准2025-11-01）',
 notes=['口径说明：①售价USD=美国站当前在售零售价；②目标ACOS上限由商品中心按毛利核定，本次筛选以此为准；③目标关键词数上限=每SKU本次活动最多保留的目标投放词数；④月搜索量门槛与类目基准转化率的适用规则见附件03 KS-03/KS-06，参数明细见附件04。'])
ws2 = wb.create_sheet('投放任务单')
hdr2 = ['任务编号','SKU编码','商品名称','投放窗口','目标ACOS上限','SP月预算USD','要求交付','负责人','截止时间']
data2 = []
k = 1
for s in SKUS:
    data2.append([f'KW-T{k:02d}', s[0], s[1], '2025-11-08~11-21', f'{s[5]:.0%}', s[6],
                  f'目标关键词筛选表（入选≤{s[7]}词+否定词清单）', '海外运营中心-广告组', '2025-11-05 18:00'])
    k += 1
style_sheet(ws2, hdr2, data2, [10,10,20,18,13,12,34,20,14],
 '棉朵BloomBaby · 附件01b 投放任务单（12个SKU · 双11窗口）', notes=None)
wb.save(os.path.join(ATT, '附件01_在售SKU与投放基线.xlsx'))

# ============ 5. 附件02 关键词候选池 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '关键词候选池'
hdr = ['关键词ID','归属SKU','关键词','属性标签','属性标签释义','来源','月搜索量','竞争指数','建议CPC(USD)','近90天转化率','季节系数','首见日期']
TAGC = {'A':'核心品类词','B':'规格属性词','C':'场景人群词','D':'竞品品牌词','E':'无关词'}
data = []
for r in sorted(recs, key=lambda x: (x['sku'], x['kid'])):
    data.append([r['kid'], r['sku'], r['kw'], r['tag'], TAGC[r['tag']], r['src'],
                 r['vol'], r['comp'], r['cpc'],
                 ('—' if r['cvr'] is None else f"{r['cvr']:.2%}"),
                 f"{r['season']:.2f}", r['seen']])
style_sheet(ws, hdr, data, [14,10,38,9,13,13,10,9,11,13,9,11],
 '棉朵BloomBaby · 附件02 关键词候选池（Amazon US · 2025-11-01快照，共%d条）' % len(recs),
 notes=['口径说明：①月搜索量=Amazon US站近30天平均月搜索量（第三方工具口径）；②竞争指数=0~100，越高竞争越激烈；③建议CPC=当前市场建议点击出价（USD）；④近90天转化率=该词在我方及同类目广告中的点击转化率，无数据记"—"；⑤季节系数=0~1，1=全年均衡，<0.6=淡季；⑥属性标签为上游自动打标+人工抽检结果，本次筛选以标签为准。'])
wb.save(os.path.join(ATT, '附件02_关键词候选池.xlsx'))

# ============ 6. 附件03 筛选规则 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '筛选规则'
hdr = ['规则编号','规则名称','规则内容','适用范围']
rules = [
 ('KS-01','相关性分级','属性标签映射相关性级别：核心品类词→A级、规格属性词→B级、场景人群词→C级、竞品品牌词→D级、无关词→E级。分级结果直接采用附件02属性标签，不再二次判定','全部候选词'),
 ('KS-02','相关性硬门槛','E级无关词一律淘汰且不进入否定词清单；D级竞品品牌词一律转入否定词清单（campaign级精准否定），不参与投放','全部候选词'),
 ('KS-03','搜索量门槛','月搜索量门槛：生命周期=成熟期≥800，生命周期=成长期≥300；低于门槛淘汰','A/B/C级候选词'),
 ('KS-04','竞争度上限','竞争指数>80淘汰；=80保留','A/B/C级候选词'),
 ('KS-05','CPC可行性','CPC上限=我方售价USD×目标ACOS上限×类目基准转化率（参数取附件01/04）；建议CPC>CPC上限淘汰；CPC上限保留4位小数比较','A/B/C级候选词'),
 ('KS-06','转化率门槛','近90天转化率≥类目基准转化率×60%保留；转化率缺失（"—"）的词仅当月搜索量≥2000时豁免保留并标记"新词"，否则淘汰','A/B/C级候选词'),
 ('KS-07','季节性窗口','季节系数<0.6的词标记"延后"，不进入本期投放也不进否定词清单，转入季节词池待对应窗口再评估','A/B/C级候选词'),
 ('KS-08','匹配类型分配','入选词按级别分配匹配类型：A级→"精准+词组"（两条投放行）、B级→"词组"、C级→"广泛"','入选词'),
 ('KS-09','关键词数上限','每SKU入选词数≤附件01目标关键词数上限；存活词按得分=月搜索量×有效转化率÷(1+竞争指数/100)降序截断，超出部分入"候补池"不否定；有效转化率：有数据用实测，缺失按类目基准×60%计','各SKU存活词'),
]
style_sheet(ws, hdr, [[a,b,c,d] for a,b,c,d in rules],[10,16,90,14],
 '棉朵BloomBaby · 附件03 关键词筛选规则（KS-01~KS-09，本次筛选唯一判定依据）',
 notes=['说明：①过滤按KS-03→KS-07顺序逐词执行，首个不满足的规则即为淘汰/延后原因；②D/E级在KS-02即退出，不再执行效率过滤；③CPC上限计算示例（NB-DB01）：9.90×30%×22%=0.6534USD。'])
wb.save(os.path.join(ATT, '附件03_关键词筛选规则.xlsx'))

# ============ 7. 附件04 站点参数与类目基准 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '站点与类目参数'
style_sheet(ws, ['参数','取值','说明'],
 [['投放站点','Amazon US','北美站统一美元结算'],
  ['数据基准日','2025-11-01','候选池快照日'],
  ['投放窗口','2025-11-08~11-21','双11档期（BRAND_BIBLE大促日历）'],
  ['币种','USD','全部金额字段为美元'],
  ['转化率口径','近90天广告点击转化率','窗口2025-08-03~10-31'],
  ['搜索量口径','近30天月均搜索量','第三方工具Amazon US站口径'],
  ['无数据转化率计分','类目基准×60%','KS-06b/KS-09共用口径']],
 [22,26,60], '棉朵BloomBaby · 附件04a 站点参数与数据口径', notes=None)
ws2 = wb.create_sheet('类目基准转化率')
CVR = {'纸尿裤':0.22,'湿巾':0.24,'奶瓶':0.15,'学饮杯':0.16,'床品':0.10,'床垫':0.09,'洗护':0.18,'益智玩具':0.13,'感统玩具':0.14,'婴儿车':0.06}
data2 = [[cat2, f'{v:.0%}', '近90天同类目头部卖家广告转化率中位数'] for cat2, v in CVR.items()]
style_sheet(ws2, ['类目（二级类目）','类目基准转化率','口径说明'], data2, [20,16,50],
 '棉朵BloomBaby · 附件04b 类目基准转化率（KS-06/KS-09取数来源）', notes=None)
wb.save(os.path.join(ATT, '附件04_站点参数与类目基准.xlsx'))

# ============ 8. 附件05 任务单与验收 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '验收标准'
hdr = ['验收项','标准','核对方式']
acc = [
 ['候选池全覆盖','262条候选词全部给出判定结果（入选/否定/延后/候补/淘汰）','筛选结果明细行数=262'],
 ['规则顺序执行','每个淘汰/延后词标注首个失败规则编号（KS-03~KS-07）','抽查≥10条'],
 ['匹配类型分配','入选词按KS-08分配：A级"精准+词组"、B级"词组"、C级"广泛"','目标关键词明细'],
 ['否定词完整','42条D级竞品词全部列入否定词清单，标注campaign级精准否定','否定词清单行数'],
 ['截断可复算','候补词按KS-09得分公式降序截断，得分列可独立重算','抽查≥5条得分'],
 ['新词标记','转化率缺失且月搜索量≥2000的入选词标记"新词"','明细表标记列'],
 ['交付完整','交付xlsx含5表：筛选执行汇总/SKU结果汇总/目标关键词明细/否定词清单/季节词池与候补池+汇总指标','附件打开核对'],
]
style_sheet(ws, hdr, acc, [16,70,30], '棉朵BloomBaby · 附件05 筛选任务验收标准（KS验收）', notes=None)
ws2 = wb.create_sheet('投放日历')
cal = [['2025-11-01','基准日','候选池快照'],
       ['2025-11-05','筛选结果提交截止','海外运营中心'],
       ['2025-11-08','双11档期开始','投放上线'],
       ['2025-11-21','双11档期结束','复盘窗口'],
       ['2025-12-15','圣诞档期','季节词池再评估窗口1'],
       ['2026-01-10','年货节','季节词池再评估窗口2']]
style_sheet(ws2, ['日期','事项','说明'], cal, [14,26,40], '棉朵BloomBaby · 投放日历参考', notes=None)
wb.save(os.path.join(ATT, '附件05_筛选任务单与验收标准.xlsx'))

# ============ 9. 交付物 ============
import openpyxl
wb = openpyxl.Workbook()
# Sheet1 筛选执行汇总（按规则）
ws = wb.active; ws.title = '筛选执行汇总'
hdr = ['SKU编码','商品名称','候选词数','A级数','B级数','C级数','D级数','E级数','入选数','否定数','延后数','候补数','淘汰数']
data = []
for s in SKUS:
    v = per_sku[s[0]]
    data.append([s[0], s[1], v['total'], v['lv']['A'], v['lv']['B'], v['lv']['C'], v['lv']['D'], v['lv']['E'],
                 v['sel'], v['neg'], v['dfr'], v['bak'], v['elim']])
style_sheet(ws, hdr, data, [10,20,10,8,8,8,8,8,9,9,9,9,9],
 '棉朵BloomBaby · 双11目标关键词筛选表 · Sheet1 SKU筛选执行汇总（基准2025-11-01）',
 notes=['口径：候选词数=附件02该SKU全部候选；入选=通过KS-01~09进入本期投放；否定=D级竞品词转否定清单；延后=季节系数<0.6；候补=入选但超KS-09上限截断；淘汰=其余未通过词。'])
# Sheet2 淘汰原因汇总
ws2 = wb.create_sheet('淘汰原因汇总')
hdr2 = ['SKU编码','商品名称'] + ['R-E无关词','R-D竞品词','R-VOL搜索量','R-COMP竞争度','R-CPC出价','R-CVR转化率','R-SEASON季节','R-CAP截断']
data2 = []
for s in SKUS:
    v = per_sku[s[0]]
    data2.append([s[0], s[1], v['reasons']['R-E'], v['reasons']['R-D'], v['reasons']['R-VOL'], v['reasons']['R-COMP'],
                  v['reasons']['R-CPC'], v['reasons']['R-CVR'], v['reasons']['R-SEASON'], v['reasons']['R-CAP']])
style_sheet(ws2, hdr2, data2, [10,20,10,10,10,10,9,10,10,9],
 '棉朵BloomBaby · 淘汰/处置原因透视（每词按首个失败规则归因）', notes=None)
# Sheet3 目标关键词明细
ws3 = wb.create_sheet('目标关键词明细')
hdr3 = ['关键词ID','SKU编码','关键词','级别','匹配类型','月搜索量','竞争指数','建议CPC(USD)','CPC上限(USD)','近90天转化率','有效转化率','季节系数','得分','排名','新词标记','来源']
data3 = []
for r in sorted([r for r in recs if r['result'] == '入选'], key=lambda x: (x['sku'], -x['score'])):
    data3.append([r['kid'], r['sku'], r['kw'], r['level'], MATCH[r['tag']], r['vol'], r['comp'], r['cpc'],
                  round(r['cpc_cap'], 4), ('—' if r['cvr'] is None else f"{r['cvr']:.2%}"),
                  f"{eff_cvr(r, r['sku']):.2%}", f"{r['season']:.2f}", r['score'], r['rank'],
                  ('是' if r['new_word'] else '否'), r['src']])
style_sheet(ws3, hdr3, data3, [14,10,38,11,11,10,9,11,11,13,11,9,9,7,8,12],
 '棉朵BloomBaby · 目标关键词明细（入选%d条 · 按SKU分组）' % len(sel),
 notes=['口径：CPC上限=售价×目标ACOS上限×类目基准CVR（KS-05）；得分=月搜索量×有效转化率÷(1+竞争指数/100)（KS-09）；有效转化率缺失按类目基准×60%；新词=转化率缺失且月搜索量≥2000。'])
# Sheet4 否定词清单
ws4 = wb.create_sheet('否定词清单')
hdr4 = ['关键词ID','SKU编码','否定关键词','月搜索量','竞争指数','建议CPC(USD)','否定方式','适用活动']
data4 = [[r['kid'], r['sku'], r['kw'], r['vol'], r['comp'], r['cpc'], 'campaign级精准否定', '该SKU SP手动campaign'] for r in sorted(neg, key=lambda x: (x['sku'], -x['vol']))]
style_sheet(ws4, hdr4, data4, [14,10,38,10,9,11,15,20],
 '棉朵BloomBaby · 否定词清单（D级竞品品牌词%d条）' % len(neg),
 notes=['口径：KS-02规定D级竞品品牌词一律转否定清单，本次为品牌防守型投放不做竞品截流；否定层级=campaign级精准否定。'])
# Sheet5 季节词池与候补池
ws5 = wb.create_sheet('季节词池与候补池')
hdr5 = ['关键词ID','SKU编码','关键词','级别','处置','月搜索量','竞争指数','建议CPC(USD)','近90天转化率','季节系数','得分','KS-09排名','建议再评估窗口']
data5 = []
for r in sorted(dfr + bak, key=lambda x: (x['sku'], x['result'], -x['vol'])):
    if r['result'] == '延后':
        act = '季节词池-延后'
        win = '2025-12-15圣诞档期/2026-01-10年货节'
    else:
        act = '候补池-截断'
        win = '下期活动按得分补位'
    data5.append([r['kid'], r['sku'], r['kw'], r['level'], act, r['vol'], r['comp'], r['cpc'],
                  ('—' if r['cvr'] is None else f"{r['cvr']:.2%}"), f"{r['season']:.2f}",
                  (r.get('score') or ''), (r.get('rank') or ''), win])
style_sheet(ws5, hdr5, data5, [14,10,38,11,12,10,9,11,13,9,9,9,26],
 '棉朵BloomBaby · 季节词池与候补池（延后%d条+候补%d条）' % (len(dfr), len(bak)),
 notes=['口径：延后词=KS-07季节系数<0.6；候补词=KS-09得分排名超上限截断；两类均不进本期投放、不进否定清单。'])
# Sheet6 汇总指标
ws6 = wb.create_sheet('汇总指标')
rows6 = [
 ['候选词总数', summary['total'], '附件02全量'],
 ['入选目标词数', summary['sel'], '通过KS-01~09'],
 ['否定词数(D级)', summary['neg'], 'KS-02转否定清单'],
 ['延后词数', summary['dfr'], 'KS-07季节系数<0.6'],
 ['候补词数', summary['bak'], 'KS-09超上限截断'],
 ['淘汰词数', summary['elim'], '其余未通过'],
 ['匹配类型-精准+词组', summary['mt_tot'].get('精准+词组', 0), 'A级入选词'],
 ['匹配类型-词组', summary['mt_tot'].get('词组', 0), 'B级入选词'],
 ['匹配类型-广泛', summary['mt_tot'].get('广泛', 0), 'C级入选词'],
 ['新词标记数', sum(1 for r in recs if r['new_word']), '转化率缺失且搜索量≥2000'],
 ['规则触发-搜索量不足', summary['reason_tot']['R-VOL'], 'KS-03'],
 ['规则触发-竞争度超限', summary['reason_tot']['R-COMP'], 'KS-04'],
 ['规则触发-CPC超限', summary['reason_tot']['R-CPC'], 'KS-05'],
 ['规则触发-转化率不足', summary['reason_tot']['R-CVR'], 'KS-06/06b'],
 ['规则触发-季节延后', summary['reason_tot']['R-SEASON'], 'KS-07'],
 ['规则触发-上限截断', summary['reason_tot']['R-CAP'], 'KS-09'],
]
style_sheet(ws6, ['指标', '数值', '口径说明'], rows6, [30,12,40],
 '棉朵BloomBaby · 筛选汇总指标', notes=None)
wb.save(os.path.join(DEL, '双11目标关键词筛选表.xlsx'))
print('ALL DONE. sel=%d neg=%d dfr=%d bak=%d elim=%d' % (len(sel), len(neg), len(dfr), len(bak), len(tot)))
