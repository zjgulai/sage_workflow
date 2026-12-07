#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037473922273087 核验供应商经营资质（P1 meta_hit=true）
# 场景：棉朵BloomBaby跨境进口品牌代理商授权链核验。
#       主线：品牌方→总代→经销三级授权书链完整性、授权品类/区域/期限逐环勾稽、
#             转授权条款、有效授权期最短链推导、原产地证/卫生证书/报关单三单一致性。
# 数字全部由本脚本重算并断言：环数、覆盖SKU、最短链效期、分级名单、单证一致数。
import json
import os
import sys
from datetime import date, timedelta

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

BRAND = '棉朵BloomBaby'
BASELINE = date(2026, 3, 2)
SUPPLY_START = date(2026, 4, 1)
SUPPLY_END = date(2026, 9, 30)
CORRECTION_WORKDAYS = 15
REQUIRED_CHANNEL = '线上电商'


def d(s):
    return date.fromisoformat(s)


def fmt(dt):
    return dt.isoformat() if isinstance(dt, date) else str(dt)


def add_workdays(start, n):
    cur = start
    added = 0
    while added < n:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            added += 1
    return cur


CORRECTION_DEADLINE = add_workdays(BASELINE, CORRECTION_WORKDAYS)
assert CORRECTION_DEADLINE == date(2026, 3, 23)
REPORT_DUE = add_workdays(BASELINE, 9)
assert REPORT_DUE == date(2026, 3, 13)

# ============ 输入事实：品牌与主体 ============
BRANDS = {
    'DELUBO': dict(cn='德露宝DELUBO', owner='Delubo Naturkost GmbH', country='德国', line='婴幼儿配方奶粉'),
    'FLEURBEBE': dict(cn='芙乐蓓FLEURBEBE', owner='Fleurbebe Cosmetiques SAS', country='法国', line='婴童洗护'),
    'HANEWA': dict(cn='羽柔HANEWA', owner='Hanewa Paper K.K.', country='日本', line='婴儿纸尿裤'),
    'NUZBON': dict(cn='纽滋本NUZBON', owner='Nuzbon Nutrition Ltd.', country='新西兰', line='婴幼儿辅食'),
}

# ============ 输入事实：授权书（每环一封） ============
# status: 有效=文本完整且期限覆盖基准日；过期=基准日前已到期；缺环=代理商未提供该环授权书
LETTERS = [
    # --- DELUBO 链 ---
    dict(letter_id='L-DLB-01', brand='DELUBO', level='L1', issuer='Delubo Naturkost GmbH', grantee='杭州茵贝国际贸易有限公司',
         scope=['配方奶粉', '孕产妇奶粉'], territory='中国大陆', channels=['线上电商', '线下门店', '跨境进口'],
         start='2024-07-01', end='2027-06-30', subauth='允许转授权（须向品牌方书面备案被授权方）', status='有效',
         official='品牌方回函确认在册总代，编号与备案一致'),
    dict(letter_id='L-DLB-02', brand='DELUBO', level='L2', issuer='杭州茵贝国际贸易有限公司', grantee='上海沐初供应链管理有限公司',
         scope=['配方奶粉'], territory='中国大陆', channels=['线上电商', '线下门店'],
         start='2025-01-01', end='2026-12-31', subauth='不适用（末级经销，禁止再转授）', status='有效',
         official='茵贝出具《转授权备案回执》确认已向品牌方备案'),
    dict(letter_id='L-DLB-03', brand='DELUBO', level='L2', issuer='杭州茵贝国际贸易有限公司', grantee='北京沐朵电子商务有限公司',
         scope=['配方奶粉'], territory='中国大陆', channels=['线上电商'],
         start='2025-07-01', end='2027-06-30', subauth='不适用（末级经销，禁止再转授）', status='有效',
         official='茵贝出具《转授权备案回执》确认已向品牌方备案'),
    # --- FLEURBEBE 链 ---
    dict(letter_id='L-FLB-01', brand='FLEURBEBE', level='L1', issuer='Fleurbebe Cosmetiques SAS', grantee='广州贝嘉国际贸易有限公司',
         scope=['婴童洗护'], territory='中国大陆', channels=['线上电商', '线下门店'],
         start='2024-10-01', end='2026-08-31', subauth='允许转授权', status='有效',
         official='品牌方回函确认在册总代；有效期至2026-08-31'),
    dict(letter_id='L-FLB-02', brand='FLEURBEBE', level='L2', issuer='广州贝嘉国际贸易有限公司', grantee='青岛海蓓国际贸易有限公司',
         scope=['婴童洗护'], territory='中国大陆', channels=['线上电商'],
         start='2025-10-01', end='2027-09-30', subauth='不适用（末级经销，禁止再转授）', status='有效',
         official='贝嘉出具转授权证明；期限超出上级授权到期日部分按最短链口径处理'),
    dict(letter_id='L-FLB-03', brand='FLEURBEBE', level='L1', issuer='Fleurbebe Cosmetiques SAS', grantee='上海芙蕾贸易有限公司',
         scope=[], territory='', channels=[], start='', end='', subauth='未提供', status='缺环',
         official='品牌方回函：芙蕾贸易不在授权总代名单，无法确认该授权书存在'),
    dict(letter_id='L-FLB-04', brand='FLEURBEBE', level='L2', issuer='上海芙蕾贸易有限公司', grantee='西安悦芽商贸有限公司',
         scope=['婴童洗护'], territory='中国大陆', channels=['线上电商'],
         start='2025-09-01', end='2027-08-31', subauth='不适用（末级经销）', status='有效',
         official='授权书文本完整；签发主体授权来源未证实'),
    # --- HANEWA 链 ---
    dict(letter_id='L-HNW-01', brand='HANEWA', level='L1', issuer='Hanewa Paper K.K.', grantee='广州羽联贸易有限公司',
         scope=['婴儿纸尿裤'], territory='中国大陆', channels=['线下门店'],
         start='2023-06-01', end='2028-05-31', subauth='本授权不得转授予任何第三方', status='有效',
         official='品牌方回函确认在册总代；确认授权书含禁止转授权条款'),
    dict(letter_id='L-HNW-02', brand='HANEWA', level='L2', issuer='广州羽联贸易有限公司', grantee='深圳启蒙跨境供应链有限公司',
         scope=['婴儿纸尿裤'], territory='华南区', channels=['线下门店'],
         start='2025-04-01', end='2027-03-31', subauth='不适用（末级经销）', status='有效',
         official='授权书文本存在；签发主体无转授权资格'),
    dict(letter_id='L-HNW-03', brand='HANEWA', level='L1', issuer='Hanewa Paper K.K.', grantee='天津津羽商事有限公司',
         scope=['婴儿纸尿裤'], territory='中国大陆', channels=['线上电商', '线下门店'],
         start='2023-01-01', end='2025-12-31', subauth='允许转授权', status='过期',
         official='品牌方回函：授权已于2025-12-31到期，暂未续签'),
    dict(letter_id='L-HNW-04', brand='HANEWA', level='L2', issuer='天津津羽商事有限公司', grantee='宁波美诺国际商贸有限公司',
         scope=['婴儿纸尿裤'], territory='中国大陆', channels=['线上电商'],
         start='2025-01-01', end='2026-12-31', subauth='不适用（末级经销）', status='有效',
         official='授权书文本存在；签发时上级授权尚有效，现上级授权已到期'),
    # --- NUZBON 链 ---
    dict(letter_id='L-NZB-01', brand='NUZBON', level='L1', issuer='Nuzbon Nutrition Ltd.', grantee='上海纽源国际贸易有限公司',
         scope=['果泥/果汁泥', '米粉/米糊', '果汁/饮品', '磨牙饼干'], territory='中国大陆', channels=['线上电商', '线下门店'],
         start='2024-01-01', end='2027-12-31', subauth='允许转授权', status='有效',
         official='品牌方回函确认在册总代'),
    dict(letter_id='L-NZB-02', brand='NUZBON', level='L2', issuer='上海纽源国际贸易有限公司', grantee='郑州蓓乐进出口贸易有限公司',
         scope=['果泥/果汁泥'], territory='中国大陆', channels=['线上电商'],
         start='2025-06-01', end='2026-11-30', subauth='不适用（末级经销）', status='有效',
         official='纽源出具转授权证明；授权品类仅果泥/果汁泥'),
    dict(letter_id='L-NZB-03', brand='NUZBON', level='L1', issuer='Nuzbon Nutrition Ltd.', grantee='苏州羽安国际贸易有限公司',
         scope=['果泥/果汁泥', '米粉/米糊', '果汁/饮品', '磨牙饼干'], territory='中国大陆', channels=['线上电商', '线下门店', '跨境进口'],
         start='2025-04-01', end='2027-03-31', subauth='允许转授权', status='有效',
         official='品牌方回函确认在册总代'),
]
LET_BY_ID = {x['letter_id']: x for x in LETTERS}

# ============ 输入事实：候选代理商 ============
AGENTS = [
    dict(id='AGT-01', name='杭州茵贝国际贸易有限公司', brand='DELUBO', role='总代直供', chain=['L-DLB-01'],
         declared_channel='线上电商+线下门店', importer_filing='CIQ-HZ-2024-0188',
         skus=[('DLB-M1', '德露宝有机奶粉1段800g', '配方奶粉'), ('DLB-M2', '德露宝有机奶粉2段800g', '配方奶粉'),
               ('DLB-M3', '德露宝有机奶粉3段800g', '配方奶粉'), ('DLB-MM', '德露宝孕产妇奶粉700g', '孕产妇奶粉')],
         doc=dict(coo_origin='德国', coo_product='婴幼儿配方奶粉及孕产妇奶粉', coo_mfr='Delubo Naturkost GmbH',
                  hc_product='婴幼儿配方奶粉及孕产妇奶粉', hc_mfr='Delubo Naturkost GmbH', hc_batches='DL-2511、DL-2512',
                  decl_origin='德国', decl_product='婴幼儿配方奶粉及孕产妇奶粉', decl_mfr='Delubo Naturkost GmbH',
                  decl_batches='DL-2511、DL-2512', decl_qty='12,000罐')),
    dict(id='AGT-02', name='上海沐初供应链管理有限公司', brand='DELUBO', role='经销', chain=['L-DLB-01', 'L-DLB-02'],
         declared_channel='线上电商', importer_filing='CIQ-SH-2024-0412',
         skus=[('DLB-M1', '德露宝有机奶粉1段800g', '配方奶粉'), ('DLB-M2', '德露宝有机奶粉2段800g', '配方奶粉'),
               ('DLB-M3', '德露宝有机奶粉3段800g', '配方奶粉')],
         doc=dict(coo_origin='德国', coo_product='婴幼儿配方奶粉', coo_mfr='Delubo Naturkost GmbH',
                  hc_product='婴幼儿配方奶粉', hc_mfr='Delubo Naturkost GmbH', hc_batches='DL-2511',
                  decl_origin='德国', decl_product='婴幼儿配方奶粉', decl_mfr='Delubo Naturkost GmbH',
                  decl_batches='DL-2511', decl_qty='8,000罐')),
    dict(id='AGT-03', name='广州贝嘉国际贸易有限公司', brand='FLEURBEBE', role='总代直供', chain=['L-FLB-01'],
         declared_channel='线上电商+线下门店', importer_filing='CIQ-GZ-2024-0907',
         skus=[('FLB-W1', '芙乐蓓洗发沐浴二合一500ml', '婴童洗护'), ('FLB-W2', '芙乐蓓润肤乳200ml', '婴童洗护'),
               ('FLB-W3', '芙乐蓓护臀霜100ml', '婴童洗护'), ('FLB-W4', '芙乐蓓抚触按摩油120ml', '婴童洗护')],
         doc=dict(coo_origin='法国', coo_product='婴童洗护用品', coo_mfr='Fleurbebe Cosmetiques SAS',
                  hc_product='婴童洗护用品', hc_mfr='Fleurbebe Cosmetiques SAS', hc_batches='FB-2601',
                  decl_origin='法国', decl_product='婴童洗护用品', decl_mfr='Fleurbebe Cosmetiques SAS',
                  decl_batches='FB-2601', decl_qty='15,000瓶')),
    dict(id='AGT-04', name='深圳启蒙跨境供应链有限公司', brand='HANEWA', role='经销', chain=['L-HNW-01', 'L-HNW-02'],
         declared_channel='线上电商', importer_filing='CIQ-SZ-2025-0033',
         skus=[('HNW-NB', '羽柔纸尿裤NB码', '婴儿纸尿裤'), ('HNW-S', '羽柔纸尿裤S码', '婴儿纸尿裤'),
               ('HNW-M', '羽柔纸尿裤M码', '婴儿纸尿裤')],
         doc=dict(coo_origin='日本', coo_product='婴儿纸尿裤', coo_mfr='Hanewa Paper K.K.',
                  hc_product='婴儿纸尿裤', hc_mfr='Hanewa Paper K.K.', hc_batches='HW-2510',
                  decl_origin='日本', decl_product='婴儿纸尿裤', decl_mfr='Hanewa Paper K.K.',
                  decl_batches='HW-2510', decl_qty='9,600包')),
    dict(id='AGT-05', name='宁波美诺国际商贸有限公司', brand='HANEWA', role='经销', chain=['L-HNW-03', 'L-HNW-04'],
         declared_channel='线上电商', importer_filing='CIQ-NB-2025-0119',
         skus=[('HNW-L', '羽柔纸尿裤L码', '婴儿纸尿裤'), ('HNW-XL', '羽柔纸尿裤XL码', '婴儿纸尿裤')],
         doc=dict(coo_origin='日本', coo_product='婴儿纸尿裤', coo_mfr='Hanewa Paper K.K.',
                  hc_product='婴儿纸尿裤', hc_mfr='Hanewa Paper K.K.', hc_batches='HW-2511',
                  decl_origin='日本', decl_product='婴儿纸尿裤', decl_mfr='Hanewa Paper K.K.',
                  decl_batches='HW-2511', decl_qty='6,400包')),
    dict(id='AGT-06', name='郑州蓓乐进出口贸易有限公司', brand='NUZBON', role='经销', chain=['L-NZB-01', 'L-NZB-02'],
         declared_channel='线上电商', importer_filing='CIQ-ZZ-2025-0051',
         skus=[('NZB-P1', '纽滋本苹果香蕉果泥', '果泥/果汁泥'), ('NZB-P2', '纽滋本胡萝卜南瓜果泥', '果泥/果汁泥'),
               ('NZB-P3', '纽滋本混合莓果果泥', '果泥/果汁泥'), ('NZB-R1', '纽滋本原味婴儿米粉', '米粉/米糊'),
               ('NZB-R2', '纽滋本高铁米粉', '米粉/米糊')],
         doc=dict(coo_origin='新西兰', coo_product='婴幼儿辅食（果泥/米粉）', coo_mfr='Nuzbon Nutrition Ltd.',
                  hc_product='婴幼儿辅食（果泥/米粉）', hc_mfr='Nuzbon Nutrition Ltd.', hc_batches='NZ-2603',
                  decl_origin='新西兰', decl_product='婴幼儿辅食（果泥/米粉）', decl_mfr='Nuzbon Nutrition Ltd.',
                  decl_batches='NZ-2603', decl_qty='20,000袋')),
    dict(id='AGT-07', name='苏州羽安国际贸易有限公司', brand='NUZBON', role='总代直供', chain=['L-NZB-03'],
         declared_channel='线上电商+线下门店', importer_filing='CIQ-SZ-2025-0077',
         skus=[('NZB-P4', '纽滋本梨香果泥', '果泥/果汁泥'), ('NZB-J1', '纽滋本苹果汁饮品', '果汁/饮品'),
               ('NZB-B1', '纽滋本磨牙饼干', '磨牙饼干')],
         doc=dict(coo_origin='新西兰', coo_product='婴幼儿辅食', coo_mfr='Nuzbon Nutrition Ltd.',
                  hc_product='婴幼儿辅食', hc_mfr='Nuzbon Nutrition Ltd.', hc_batches='NZ-2601、NZ-2602',
                  decl_origin='新西兰', decl_product='婴幼儿辅食', decl_mfr='NZ Pacific Packers Ltd.',
                  decl_batches='NZ-2601、NZ-2602', decl_qty='11,000件')),
    dict(id='AGT-08', name='青岛海蓓国际贸易有限公司', brand='FLEURBEBE', role='经销', chain=['L-FLB-01', 'L-FLB-02'],
         declared_channel='线上电商', importer_filing='CIQ-QD-2025-0144',
         skus=[('FLB-W2', '芙乐蓓润肤乳200ml', '婴童洗护'), ('FLB-W3', '芙乐蓓护臀霜100ml', '婴童洗护'),
               ('FLB-W5', '芙乐蓓防晒乳SPF30', '婴童洗护')],
         doc=dict(coo_origin='法国', coo_product='婴童洗护用品', coo_mfr='Fleurbebe Cosmetiques SAS',
                  hc_product='婴童洗护用品', hc_mfr='Fleurbebe Cosmetiques SAS', hc_batches='FB-2602',
                  decl_origin='法国', decl_product='婴童洗护用品', decl_mfr='Fleurbebe Cosmetiques SAS',
                  decl_batches='FB-2602', decl_qty='9,000瓶')),
    dict(id='AGT-09', name='西安悦芽商贸有限公司', brand='FLEURBEBE', role='经销', chain=['L-FLB-03', 'L-FLB-04'],
         declared_channel='线上电商', importer_filing='CIQ-XA-2025-0026',
         skus=[('FLB-W1', '芙乐蓓洗发沐浴二合一500ml', '婴童洗护'), ('FLB-W2', '芙乐蓓润肤乳200ml', '婴童洗护')],
         doc=dict(coo_origin='法国', coo_product='婴童洗护用品', coo_mfr='Fleurbebe Cosmetiques SAS',
                  hc_product='婴童洗护用品', hc_mfr='Fleurbebe Cosmetiques SAS', hc_batches='FB-2603',
                  decl_origin='法国', decl_product='婴童洗护用品', decl_mfr='Fleurbebe Cosmetiques SAS',
                  decl_batches='FB-2603', decl_qty='5,000瓶')),
    dict(id='AGT-10', name='北京沐朵电子商务有限公司', brand='DELUBO', role='经销', chain=['L-DLB-01', 'L-DLB-03'],
         declared_channel='线上电商', importer_filing='CIQ-BJ-2025-0198',
         skus=[('DLB-M1', '德露宝有机奶粉1段800g（跨境版）', '配方奶粉'), ('DLB-M2', '德露宝有机奶粉2段800g（跨境版）', '配方奶粉'),
               ('DLB-M3', '德露宝有机奶粉3段800g（跨境版）', '配方奶粉')],
         doc=dict(coo_origin='德国', coo_product='婴幼儿配方奶粉', coo_mfr='Delubo Naturkost GmbH',
                  hc_product='婴幼儿配方奶粉', hc_mfr='Delubo Naturkost GmbH', hc_batches='DL-2601',
                  decl_origin='德国', decl_product='婴幼儿配方奶粉', decl_mfr='Delubo Naturkost GmbH',
                  decl_batches='DL-2601', decl_qty='7,200罐')),
]
AGT_BY_ID = {a['id']: a for a in AGENTS}

# ============ 输入事实：官方佐证（附件04） ============
# 品牌方授权总代名单（品牌方回函口径）
OFFICIAL_GA = {
    'DELUBO': ['杭州茵贝国际贸易有限公司'],
    'FLEURBEBE': ['广州贝嘉国际贸易有限公司'],
    'HANEWA': ['广州羽联贸易有限公司', '天津津羽商事有限公司（授权已于2025-12-31到期）'],
    'NUZBON': ['上海纽源国际贸易有限公司', '苏州羽安国际贸易有限公司'],
}
TRADEMARK = {b: '境内注册商标有效（第5/25/29类按品类注册，均在有效期内）' for b in BRANDS}
REG_STATUS = {a['id']: '存续（无注销/吊销/列异记录）' for a in AGENTS}


def add_issue(lst, code, text):
    if not any(x['code'] == code and x['text'] == text for x in lst):
        lst.append({'code': code, 'text': text})


# ============ 重算：逐环勾稽 + 最短链效期 + 单证一致性 ============
for a in AGENTS:
    a['sku_total'] = len(a['skus'])

for lt in LETTERS:
    lt['end_dt'] = d(lt['end']) if lt['end'] else None
    lt['expired'] = bool(lt['end_dt'] and lt['end_dt'] < BASELINE)

RESULTS = {}
for a in AGENTS:
    aid = a['id']
    veto, correction = [], []
    chain = [LET_BY_ID[x] for x in a['chain']]
    # --- 链完整性：缺环 ---
    missing_links = [x for x in chain if x['status'] == '缺环']
    if missing_links:
        for m in missing_links:
            add_issue(veto, 'V-CHAIN-MISS',
                      f"授权链缺环：未提供{m['issuer']}→{m['grantee']}的{m['level']}授权书；{m['official']}")
    # --- 链过期 ---
    expired_links = [x for x in chain if x['expired']]
    if expired_links:
        for m in expired_links:
            days = (BASELINE - m['end_dt']).days
            add_issue(veto, 'V-CHAIN-EXP',
                      f"授权链断链：{m['level']}授权书（{m['issuer']}→{m['grantee']}）已于{fmt(m['end_dt'])}到期，基准日已失效{days}天")
    # --- 转授权条款（经销须上级允许转授权） ---
    if a['role'] == '经销':
        l1 = next((x for x in chain if x['level'] == 'L1'), None)
        if l1 and l1['status'] != '缺环' and l1['subauth'] != '允许转授权' and '允许转授权' not in l1['subauth']:
            add_issue(veto, 'V-SUBAUTH',
                      f"转授权无效：上级{l1['issuer']}的L1授权书载明「{l1['subauth']}」，其签发的经销授权无授权来源")
    # --- 有效授权期最短链推导 ---
    present = [x for x in chain if x['status'] != '缺环']
    eff_end = min(x['end_dt'] for x in present if x['end_dt']) if present else None
    a['eff_end'] = eff_end
    a['margin_days'] = (eff_end - SUPPLY_END).days if eff_end else None
    if not veto and eff_end and eff_end < SUPPLY_END:
        gap = (SUPPLY_END - eff_end).days
        add_issue(correction, 'C-AUTH-EXP',
                  f"最短链有效授权期末{fmt(eff_end)}早于供货窗口末{fmt(SUPPLY_END)}{gap}天，须提交品牌方/上级续签函或续约排期")
    # --- 授权品类勾稽：申报SKU ⊆ 末级授权范围 ∩ 上级授权范围 ---
    scopes = [set(x['scope']) for x in present]
    eff_scope = set.intersection(*scopes) if scopes else set()
    uncovered = [(sku, nm, cat) for sku, nm, cat in a['skus'] if cat not in eff_scope]
    a['uncovered_skus'] = uncovered
    a['covered_skus'] = a['sku_total'] - len(uncovered)
    if uncovered and not missing_links:
        cats = sorted({c for _, _, c in uncovered})
        skus = '/'.join(s for s, _, _ in uncovered)
        add_issue(veto, 'V-SCOPE',
                  f"授权范围越权供货：最末级有效授权品类为{'、'.join(sorted(eff_scope)) or '空'}，申报供货含未授权品类{'、'.join(cats)}（{skus}共{len(uncovered)}个SKU）")
    # --- 授权区域渠道勾稽 ---
    chan_sets = [set(x['channels']) for x in present]
    eff_channels = set.intersection(*chan_sets) if chan_sets else set()
    a['eff_channels'] = eff_channels
    region_ok = REQUIRED_CHANNEL in eff_channels
    a['region_ok'] = region_ok
    if not region_ok and not missing_links:
        add_issue(veto, 'V-REGION',
                  f"授权区域渠道不覆盖：最短链渠道范围={'、'.join(sorted(eff_channels)) or '空'}，不覆盖申报的{REQUIRED_CHANNEL}供货渠道")
    # --- 进口单证三单一致性 ---
    doc = a['doc']
    fields = [
        ('品名', doc['coo_product'], doc['hc_product'], doc['decl_product']),
        ('原产国', doc['coo_origin'], '同COO', doc['decl_origin']),
        ('制造商', doc['coo_mfr'], doc['hc_mfr'], doc['decl_mfr']),
        ('批次', '—', doc['hc_batches'], doc['decl_batches']),
    ]
    diffs = []
    if doc['hc_product'] != doc['decl_product'] or doc['coo_product'] != doc['decl_product']:
        diffs.append(f"品名不一致（COO={doc['coo_product']}；卫生证={doc['hc_product']}；报关单={doc['decl_product']}）")
    if doc['coo_origin'] != doc['decl_origin']:
        diffs.append(f"原产国不一致（COO={doc['coo_origin']}；报关单={doc['decl_origin']}）")
    if not (doc['coo_mfr'] == doc['hc_mfr'] == doc['decl_mfr']):
        diffs.append(f"制造商不一致（COO={doc['coo_mfr']}；卫生证={doc['hc_mfr']}；报关单={doc['decl_mfr']}）")
    if doc['hc_batches'] != doc['decl_batches']:
        diffs.append(f"批次不一致（卫生证={doc['hc_batches']}；报关单={doc['decl_batches']}）")
    a['doc_diffs'] = diffs
    a['doc_ok'] = not diffs
    if diffs:
        add_issue(correction, 'C-DOC',
                  '进口单证不一致：' + '；'.join(diffs) + '，须提交代工灌装协议/更正单证或品牌方说明')
    grade = '否决' if veto else ('限期补正' if correction else '通过')
    RESULTS[aid] = dict(agent=a, veto=veto, correction=correction, grade=grade)

PASS_IDS = [aid for aid, r in RESULTS.items() if r['grade'] == '通过']
CORR_IDS = [aid for aid, r in RESULTS.items() if r['grade'] == '限期补正']
VETO_IDS = [aid for aid, r in RESULTS.items() if r['grade'] == '否决']
assert PASS_IDS == ['AGT-01', 'AGT-02', 'AGT-10']
assert CORR_IDS == ['AGT-03', 'AGT-07', 'AGT-08']
assert VETO_IDS == ['AGT-04', 'AGT-05', 'AGT-06', 'AGT-09']

REQUIRED_LINKS = sum(len(a['chain']) for a in AGENTS)
PRESENT_LINKS = sum(1 for a in AGENTS for x in a['chain'] if LET_BY_ID[x]['status'] != '缺环')
MISSING_LINK_COUNT = REQUIRED_LINKS - PRESENT_LINKS
EXPIRED_LINK_COUNT = sum(1 for x in LETTERS if x['expired'])
DISTRIBUTOR_COUNT = sum(1 for a in AGENTS if a['role'] == '经销')
SUBAUTH_OK = sum(1 for a in AGENTS if a['role'] == '经销'
                 and next(x for x in a['chain'] if LET_BY_ID[x]['level'] == 'L1') is not None
                 and '允许转授权' in LET_BY_ID[next(x for x in a['chain'] if LET_BY_ID[x]['level'] == 'L1')]['subauth'])
TOTAL_SKU = sum(a['sku_total'] for a in AGENTS)
COVERED_SKU = sum(a['covered_skus'] for a in AGENTS)
REGION_COVERED = sum(1 for a in AGENTS if a['region_ok'])
DOC_OK_COUNT = sum(1 for a in AGENTS if a['doc_ok'])
SHORT_CHAIN = {a['id']: fmt(a['eff_end']) for a in AGENTS if a['eff_end']}
MARGIN = {a['id']: a['margin_days'] for a in AGENTS if a['margin_days'] is not None}

assert REQUIRED_LINKS == 17 and PRESENT_LINKS == 16 and MISSING_LINK_COUNT == 1
assert DISTRIBUTOR_COUNT == 7 and SUBAUTH_OK == 5  # AGT-04禁止转授权、AGT-09上级缺环
assert TOTAL_SKU == 32 and COVERED_SKU == 30
assert [s for s, _, _ in AGT_BY_ID['AGT-06']['uncovered_skus']] == ['NZB-R1', 'NZB-R2']
assert REGION_COVERED == 9 and AGT_BY_ID['AGT-04']['region_ok'] is False
assert DOC_OK_COUNT == 9 and not AGT_BY_ID['AGT-07']['doc_ok']
assert SHORT_CHAIN['AGT-03'] == '2026-08-31' and MARGIN['AGT-03'] == -30
assert SHORT_CHAIN['AGT-08'] == '2026-08-31' and MARGIN['AGT-08'] == -30
assert SHORT_CHAIN['AGT-02'] == '2026-12-31' and MARGIN['AGT-02'] == 92
assert SHORT_CHAIN['AGT-06'] == '2026-11-30' and MARGIN['AGT-06'] == 61
assert SHORT_CHAIN['AGT-01'] == '2027-06-30' and MARGIN['AGT-01'] == 273
assert SHORT_CHAIN['AGT-10'] == '2027-06-30' and MARGIN['AGT-10'] == 273
assert LET_BY_ID['L-HNW-03']['expired'] and (BASELINE - d('2025-12-31')).days == 61
assert [x['code'] for x in RESULTS['AGT-04']['veto']] == ['V-SUBAUTH', 'V-REGION']
assert [x['code'] for x in RESULTS['AGT-05']['veto']] == ['V-CHAIN-EXP']
assert [x['code'] for x in RESULTS['AGT-06']['veto']] == ['V-SCOPE']
assert [x['code'] for x in RESULTS['AGT-09']['veto']] == ['V-CHAIN-MISS']
assert [x['code'] for x in RESULTS['AGT-03']['correction']] == ['C-AUTH-EXP']
assert [x['code'] for x in RESULTS['AGT-07']['correction']] == ['C-DOC']
assert [x['code'] for x in RESULTS['AGT-08']['correction']] == ['C-AUTH-EXP']

# ============ xlsx 写入助手 ============
def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def pct(a, b):
    return f'{a}/{b}={a / b * 100:.1f}%'


def joined(xs):
    return '、'.join(xs) if xs else '无'

# ============ 附件01 授权链核验项目背景与分级规则 ============
def build_a1():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '核验范围'
    rows = [
        ('项目名称', '2026跨境进口品牌代理商授权链核验（SRC-2026-034）'),
        ('核验对象', '德露宝DELUBO（德国配方奶粉）、芙乐蓓FLEURBEBE（法国洗护）、羽柔HANEWA（日本纸尿裤）、纽滋本NUZBON（新西兰辅食）4品牌10家候选代理商/经销商'),
        ('品牌与组织', f'{BRAND}供应链中心寻源组；品类采购、法务、关务会签'),
        ('基准日', fmt(BASELINE)),
        ('拟供货窗口', f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}'),
        ('报告提交日', f'{fmt(REPORT_DUE)}（基准日后9个工作日）'),
        ('补正期限', f'基准日后{CORRECTION_WORKDAYS}个工作日，即{fmt(CORRECTION_DEADLINE)}'),
        ('输入边界', '只核验附件02~04所列授权书、单证与官方佐证；复印件编号、口头承诺不得替代授权书证据'),
        ('输出要求', '输出通过/限期补正/否决三级结论、逐环勾稽明细、最短链效期推导、单证一致性、否决归因与补正清单'),
    ]
    write_table(ws, '附件01-1 核验项目背景与范围', ['项目', '内容'], rows, [18, 112])

    ws = wb.create_sheet('规则AC-01-10')
    rows = [
        ('AC-01', '授权链结构', '总代直供核验1环（品牌方→总代授权书）；经销核验2环（品牌方→总代→经销授权书）。10家共17环；缺任一环即断链→V-CHAIN-MISS。', '全部代理商'),
        ('AC-02', '授权主体真实性', '授权书签发方须为上一级被授权主体或品牌方；品牌方回函与授权总代名单为准；签发主体不在册→按断链/伪造否决。', '全部授权书'),
        ('AC-03', '授权品类逐环勾稽', '申报供货SKU品类须全部落于最末级有效授权范围，且末级授权不得宽于上级授权；越权供货→V-SCOPE。', '全部代理商'),
        ('AC-04', '授权区域与渠道勾稽', '申报供货渠道（线上电商/线下门店/跨境进口）须被各级授权区域渠道共同覆盖；不覆盖→V-REGION。', '全部代理商'),
        ('AC-05', '授权有效期最短链推导', f'有效授权期末=min（链条各环节到期日）；有效授权期末<供货窗口末{fmt(SUPPLY_END)}但≥基准日→C-AUTH-EXP补正；任一环基准日已到期→V-CHAIN-EXP断链否决。', '全部代理商'),
        ('AC-06', '转授权条款核验', '经销级授权书仅当上级授权书载明允许转授权时有效；载明禁止转授权或未载明允许→V-SUBAUTH否决。', '全部经销'),
        ('AC-07', '进口单证一致性', '原产地证、卫生证书、报关单的品名/原产国/制造商/批次须一致；可更正性差异（代工未披露、字段缺漏）→C-DOC补正；实质性矛盾（原产国不符、伪造单证）→V-DOC否决。', '全部代理商'),
        ('AC-08', '进口商备案', '代理商须具海关进口食品进口商备案；无备案→C-DOC补正。', '全部代理商'),
        ('AC-09', '品牌与主体佐证', '品牌境内注册商标有效、代理商工商存续；佐证以附件04为准。', '全部代理商'),
        ('AC-10', '分级规则', f'任一否决项V成立→否决；无否决但任一补正项C成立→限期补正（截止{fmt(CORRECTION_DEADLINE)}）；全部通过→通过。', '全部代理商'),
    ]
    write_table(ws, '附件01-2 授权链核验规则（AC-01~10，唯一判定依据）', ['规则编号', '规则主题', '权威口径', '适用范围'], rows, [10, 20, 106, 16])

    ws = wb.create_sheet('否决与补正清单')
    rows = [
        ('V-CHAIN-MISS', '授权链缺环', '任一级授权书未提供，或签发主体不在品牌方授权名单', '否决'),
        ('V-CHAIN-EXP', '授权链过期', '任一级授权书基准日已到期未续签', '否决'),
        ('V-SUBAUTH', '转授权无效', '上级授权书禁止转授权或未载明允许', '否决'),
        ('V-SCOPE', '授权范围越权', '申报供货品类超出最末级有效授权范围', '否决'),
        ('V-REGION', '区域渠道不覆盖', '申报供货渠道不被各级授权区域覆盖', '否决'),
        ('V-DOC', '单证实质矛盾', '原产国不符、单证伪造等不可补正矛盾', '否决'),
        ('C-AUTH-EXP', '授权临期/不足覆盖窗口', '有效授权期末<供货窗口末但基准日仍有效', f'补正至{fmt(CORRECTION_DEADLINE)}'),
        ('C-DOC', '单证非实质差异', '制造商字段不一致、批次缺漏、备案缺项等可更正差异', f'补正至{fmt(CORRECTION_DEADLINE)}'),
    ]
    write_table(ws, '附件01-3 否决项与补正项清单', ['判定码', '判定项', '判定口径', '结论'], rows, [16, 24, 78, 22])
    save_wb(wb, os.path.join(ATT, '附件01_授权链核验项目背景与分级规则.xlsx'))

# ============ 附件02 代理商授权书申报汇总 ============
def build_a2():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '代理商总表'
    rows = []
    for a in AGENTS:
        b = BRANDS[a['brand']]
        rows.append((a['id'], a['name'], b['cn'], a['role'], '→'.join(a['chain']), a['declared_channel'], a['importer_filing']))
    write_table(ws, '附件02-1 候选代理商申报总表',
                ['代理商编号', '代理商名称', '代理品牌', '代理层级', '申报授权链', '申报供货渠道', '进口商备案号'],
                rows, [12, 26, 18, 12, 22, 20, 18])

    ws = wb.create_sheet('授权书明细')
    rows = []
    for lt in LETTERS:
        rows.append((lt['letter_id'], lt['brand'], lt['level'], lt['issuer'], lt['grantee'],
                     '、'.join(lt['scope']) or '—', lt['territory'] or '—', '、'.join(lt['channels']) or '—',
                     lt['start'] or '—', lt['end'] or '—', lt['subauth'], lt['status']))
    write_table(ws, '附件02-2 授权书链申报明细（17环需求/16环实收）',
                ['授权书编号', '品牌', '层级', '签发方', '被授权方', '授权品类', '授权区域', '授权渠道', '生效日', '到期日', '转授权条款', '收讫状态'],
                rows, [12, 12, 8, 28, 28, 34, 12, 22, 12, 12, 40, 10])

    ws = wb.create_sheet('申报供货SKU')
    rows = []
    for a in AGENTS:
        for sku, nm, cat in a['skus']:
            rows.append((a['id'], a['name'], sku, nm, cat))
    write_table(ws, '附件02-3 申报供货SKU清单（32个SKU）',
                ['代理商编号', '代理商名称', 'SKU编码', 'SKU名称', '申报品类'],
                rows, [12, 28, 12, 40, 16])

    ws = wb.create_sheet('数据口径')
    rows = [
        ('授权链需求环数', '总代直供=1环（品牌方→总代）；经销=2环（品牌方→总代→经销）；10家合计17环'),
        ('收讫状态', '有效=授权书文本完整且期限覆盖基准日；过期=基准日前已到期；缺环=代理商未提交该环授权书'),
        ('授权品类', '按授权书证载品类原文拆成标签；申报SKU按品类标签逐项勾稽'),
        ('授权区域渠道', '授权书载明的销售区域与渠道；申报渠道须被链条各环节渠道共同覆盖'),
        ('转授权条款', '授权书载明的转授权表述原文；「允许转授权」方可向下签发经销授权'),
    ]
    write_table(ws, '附件02-4 申报数据口径', ['字段/主题', '口径说明'], rows, [22, 112])
    save_wb(wb, os.path.join(ATT, '附件02_代理商授权书申报汇总.xlsx'))

# ============ 附件03 进口备案与单证汇总 ============
def build_a3():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '三单汇总'
    rows = []
    for a in AGENTS:
        doc = a['doc']
        rows.append((a['id'], a['name'], doc['coo_origin'], doc['coo_product'], doc['coo_mfr'],
                     doc['hc_product'], doc['hc_mfr'], doc['hc_batches'],
                     doc['decl_origin'], doc['decl_product'], doc['decl_mfr'], doc['decl_batches'], doc['decl_qty']))
    write_table(ws, '附件03-1 原产地证/卫生证书/报关单三单汇总',
                ['代理商编号', '代理商名称', 'COO原产国', 'COO品名', 'COO制造商',
                 '卫生证品名', '卫生证制造商', '卫生证批次',
                 '报关单原产国', '报关单品名', '报关单制造商', '报关单批次', '报关数量'],
                rows, [12, 26, 10, 30, 28, 30, 28, 18, 12, 30, 28, 18, 12])

    ws = wb.create_sheet('进口商备案')
    rows = []
    for a in AGENTS:
        rows.append((a['id'], a['name'], a['importer_filing'], '有效', '海关总署进口食品进口商备案系统可查'))
    write_table(ws, '附件03-2 海关进口食品进口商备案核对',
                ['代理商编号', '代理商名称', '备案号', '备案状态', '核对渠道'], rows, [12, 28, 18, 12, 60])

    ws = wb.create_sheet('一致性口径')
    rows = [
        ('一致字段', '品名、原产国、制造商、批次四项；COO无批次栏故批次核对卫生证vs报关单'),
        ('可更正差异', '制造商字段不一致但存在代工关系可证实、批次缺漏、备案缺项→C-DOC补正'),
        ('实质矛盾', '原产国不符、品名与申报品类不符、单证伪造→V-DOC否决'),
        ('核查方式', '字段逐项比对；不一致项须在报告中给出原始字段值'),
    ]
    write_table(ws, '附件03-3 三单一致性核查口径', ['主题', '口径'], rows, [22, 112])
    save_wb(wb, os.path.join(ATT, '附件03_进口备案与单证汇总.xlsx'))

# ============ 附件04 品牌方查验与工商佐证 ============
def build_a4():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '授权书回函核验'
    rows = []
    for lt in LETTERS:
        rows.append((lt['letter_id'], lt['brand'], lt['level'], lt['issuer'], lt['grantee'], lt['status'], lt['official']))
    write_table(ws, '附件04-1 品牌方回函与授权书核验记录',
                ['授权书编号', '品牌', '层级', '签发方', '被授权方', '收讫状态', '品牌方回函/佐证记录'],
                rows, [12, 12, 8, 28, 28, 12, 92])

    ws = wb.create_sheet('品牌方授权总代名单')
    rows = []
    for bk, names in OFFICIAL_GA.items():
        b = BRANDS[bk]
        rows.append((b['cn'], b['owner'], b['country'], '；'.join(names), '2026-02-27'))
    write_table(ws, '附件04-2 品牌方回函：在华授权总代名单',
                ['品牌', '品牌方主体', '国家', '确认在册授权总代', '回函日期'], rows, [18, 30, 10, 88, 14])

    ws = wb.create_sheet('商标与工商')
    rows = []
    for bk, tm in TRADEMARK.items():
        b = BRANDS[bk]
        rows.append((b['cn'], tm, '2026-02-27'))
    write_table(ws, '附件04-3 品牌境内商标注册核查', ['品牌', '注册状态', '核查日期'], rows, [18, 92, 14])

    ws = wb.create_sheet('代理商工商状态')
    rows = []
    for a in AGENTS:
        rows.append((a['id'], a['name'], REG_STATUS[a['id']], '2026-02-27'))
    write_table(ws, '附件04-4 代理商工商登记状态', ['代理商编号', '代理商名称', '工商登记状态', '核查日期'], rows, [12, 28, 80, 14])
    save_wb(wb, os.path.join(ATT, '附件04_品牌方查验与工商佐证.xlsx'))

# ============ 附件05 分级判定与补正处置要求 ============
def build_a5():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '处置规则'
    rows = [
        ('通过', '进入商务谈判与合同评审', '授权链与单证仍按季度监控；合同须附授权链附件'),
        ('限期补正', f'{fmt(CORRECTION_DEADLINE)}前提交补正证据', '补正期间不签采购合同；到期未补正或补正不合格→降级否决'),
        ('否决', '停止准入评审', '12个月内不得以同一授权链条重新申报；已谈在途意向终止'),
    ]
    write_table(ws, '附件05-1 核验结论处置规则', ['结论', '业务处置', '后续联动'], rows, [14, 42, 92])

    ws = wb.create_sheet('补正材料要求')
    rows = [
        ('C-AUTH-EXP', '授权临期/不足覆盖窗口', '品牌方或上级续签函、续约评审排期、续签后授权书版本', '续签后有效授权期末须≥供货窗口末2026-09-30'),
        ('C-DOC', '单证非实质差异', '代工灌装协议/品牌方代工关系说明、更正后单证、进口商备案补录', '更正后三单字段须逐项一致'),
    ]
    write_table(ws, '附件05-2 限期补正材料要求', ['触发码', '触发类型', '必须提交材料', '验收口径'], rows, [14, 26, 70, 66])

    ws = wb.create_sheet('复核时序')
    rows = [
        ('T0', fmt(BASELINE), '完成授权链逐环勾稽、最短链效期推导与三单一致性核对'),
        ('T+4工作日', '2026-03-06', '向限期补正代理商发出补正通知；向否决代理商发出终止通知'),
        ('T+9工作日', fmt(REPORT_DUE), '核验报告提交品类负责人'),
        ('T+15工作日', fmt(CORRECTION_DEADLINE), '补正截止；逾期或补正不合格→降级否决'),
        ('T+18工作日', '2026-03-26', '寻源组复核补正证据并更新候选名单'),
    ]
    write_table(ws, '附件05-3 补正复核时序', ['节点', '日期', '动作'], rows, [16, 16, 100])
    save_wb(wb, os.path.join(ATT, '附件05_分级判定与补正处置要求.xlsx'))

# ============ 交付物 ============
def issue_text(issues):
    return '；'.join(x['text'] for x in issues) if issues else '无'


def primary_basis(res):
    if res['veto']:
        return res['veto'][0]['text']
    if res['correction']:
        return res['correction'][0]['text']
    return '授权链完整有效、范围区域覆盖、最短链效期覆盖窗口、三单一致'


def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '核验结论总表'
    rows = []
    for aid in sorted(RESULTS):
        res = RESULTS[aid]
        a = res['agent']
        action = {'通过': '进入商务谈判', '限期补正': f'{fmt(CORRECTION_DEADLINE)}前补正', '否决': '停止准入，12个月内不得同链重申'}[res['grade']]
        rows.append((aid, a['name'], BRANDS[a['brand']]['cn'], a['role'], res['grade'],
                     len(res['veto']), len(res['correction']), primary_basis(res), action))
    write_table(ws, '核验结论总表｜10家候选代理商分级',
                ['代理商编号', '代理商名称', '代理品牌', '层级', '核验结论', '否决项数', '补正项数', '首要判定依据', '处置动作'],
                rows, [12, 28, 18, 12, 12, 10, 10, 92, 34])

    ws = wb.create_sheet('授权链逐环勾稽')
    rows = []
    for a in AGENTS:
        res = RESULTS[a['id']]
        for lid in a['chain']:
            lt = LET_BY_ID[lid]
            if lt['status'] == '缺环':
                verdict = '缺环→断链否决'
            elif lt['expired']:
                verdict = '基准日已过期→断链否决'
            elif lt['level'] == 'L1' and a['role'] == '经销' and '允许转授权' not in lt['subauth']:
                verdict = '禁止转授权→转授权无效'
            else:
                verdict = '有效'
            rows.append((a['id'], lid, lt['level'], lt['issuer'], lt['grantee'], lt['status'],
                         '、'.join(lt['scope']) or '—', '、'.join(lt['channels']) or '—', lt['end'] or '—', lt['subauth'], verdict))
    write_table(ws, '授权链逐环勾稽明细（17环）',
                ['代理商编号', '授权书编号', '层级', '签发方', '被授权方', '收讫状态', '授权品类', '授权渠道', '到期日', '转授权条款', '逐环判定'],
                rows, [12, 12, 8, 28, 28, 10, 32, 20, 12, 40, 22])

    ws = wb.create_sheet('授权效期最短链推导')
    rows = []
    for a in AGENTS:
        ends = '；'.join(f"{LET_BY_ID[x]['level']}至{LET_BY_ID[x]['end'] or '未提供'}" for x in a['chain'])
        eff = fmt(a['eff_end']) if a['eff_end'] else '无法推导（断链）'
        margin = a['margin_days']
        verdict = ('否决' if RESULTS[a['id']]['grade'] == '否决' else
                   ('补正：不足覆盖窗口' if margin is not None and margin < 0 else '通过：覆盖窗口'))
        rows.append((a['id'], a['name'], ends, eff, margin if margin is not None else '—', verdict))
    write_table(ws, f'有效授权期末=min（各环节到期日）；比较基准=供货窗口末{fmt(SUPPLY_END)}',
                ['代理商编号', '代理商名称', '各环节到期日', '最短链有效授权期末', '距窗口末天数', '效期判定'],
                rows, [12, 28, 60, 20, 14, 22])

    ws = wb.create_sheet('范围与区域覆盖判定')
    rows = []
    for a in AGENTS:
        un = a['uncovered_skus']
        scope_txt = '全覆盖' if not un else '未覆盖：' + '、'.join(f"{s}({c})" for s, _, c in un)
        region_txt = '覆盖' if a['region_ok'] else '不覆盖（最短链渠道=' + '、'.join(sorted(a['eff_channels'])) + '）'
        rows.append((a['id'], a['name'], a['sku_total'], a['covered_skus'], scope_txt, region_txt, RESULTS[a['id']]['grade']))
    write_table(ws, '授权范围与区域渠道覆盖判定（申报32 SKU）',
                ['代理商编号', '代理商名称', '申报SKU数', '覆盖SKU数', '品类覆盖判定', '区域渠道判定', '结论'],
                rows, [12, 28, 10, 10, 60, 40, 12])

    ws = wb.create_sheet('进口单证一致性')
    rows = []
    for a in AGENTS:
        doc = a['doc']
        rows.append((a['id'], a['name'], doc['coo_origin'], doc['decl_origin'],
                     doc['hc_mfr'], doc['decl_mfr'], doc['hc_batches'], doc['decl_batches'],
                     '一致' if a['doc_ok'] else '不一致：' + '；'.join(a['doc_diffs'])))
    write_table(ws, '原产地证/卫生证书/报关单三单一致性勾稽',
                ['代理商编号', '代理商名称', 'COO原产国', '报关单原产国', '卫生证制造商', '报关单制造商', '卫生证批次', '报关单批次', '一致性判定'],
                rows, [12, 26, 10, 12, 28, 28, 18, 18, 70])

    ws = wb.create_sheet('否决与断链清单')
    rows = []
    for aid in VETO_IDS:
        res = RESULTS[aid]
        for v in res['veto']:
            rows.append((aid, res['agent']['name'], v['code'], v['text'], '停止准入，12个月内不得以同一授权链条重新申报'))
    write_table(ws, '否决与断链清单', ['代理商编号', '代理商名称', '否决码', '否决依据', '处置'], rows, [12, 26, 14, 96, 52])

    ws = wb.create_sheet('限期补正清单')
    rows = []
    for aid in CORR_IDS:
        res = RESULTS[aid]
        for c in res['correction']:
            rows.append((aid, res['agent']['name'], c['code'], c['text'], fmt(CORRECTION_DEADLINE), '逾期不补正或补正不合格→降级否决'))
    write_table(ws, '限期补正清单', ['代理商编号', '代理商名称', '补正码', '补正要求', '截止日期', '逾期处理'], rows, [12, 26, 14, 96, 14, 40])

    ws = wb.create_sheet('统计汇总与口径')
    rows = [
        ('供应商分级', '通过', len(PASS_IDS), joined(PASS_IDS)),
        ('供应商分级', '限期补正', len(CORR_IDS), joined(CORR_IDS)),
        ('供应商分级', '否决', len(VETO_IDS), joined(VETO_IDS)),
        ('授权链', '需求环数', REQUIRED_LINKS, '总代直供3家×1环+经销7家×2环'),
        ('授权链', '实收环数', PRESENT_LINKS, pct(PRESENT_LINKS, REQUIRED_LINKS)),
        ('授权链', '缺环/已过期环', f'{MISSING_LINK_COUNT}/{EXPIRED_LINK_COUNT}', 'AGT-09缺L1；AGT-05上级L1已于2025-12-31到期'),
        ('转授权', '经销上级含允许转授权', SUBAUTH_OK, f'{SUBAUTH_OK}/{DISTRIBUTOR_COUNT}家经销；AGT-04载明禁止转授权；AGT-09上级缺环未核验'),
        ('范围勾稽', '申报SKU总数', TOTAL_SKU, '10家申报合计'),
        ('范围勾稽', '落于授权范围SKU', COVERED_SKU, pct(COVERED_SKU, TOTAL_SKU) + '；AGT-06米粉/米糊2个SKU未覆盖'),
        ('区域渠道', '申报渠道被覆盖', REGION_COVERED, pct(REGION_COVERED, len(AGENTS)) + '；AGT-04不覆盖'),
        ('单证勾稽', '三单一致', DOC_OK_COUNT, pct(DOC_OK_COUNT, len(AGENTS)) + '；AGT-07制造商字段不一致'),
        ('效期推导', '不足覆盖窗口', 3, 'AGT-03/08最短链2026-08-31短30天；AGT-05已过期'),
    ]
    write_table(ws, '核验统计汇总', ['主题', '指标', '数值', '口径/名单'], rows, [18, 26, 12, 84])

    save_wb(wb, os.path.join(DEL, '跨境进口品牌代理商授权链核验报告.xlsx'))


build_a1()
build_a2()
build_a3()
build_a4()
build_a5()
build_deliverable()

# ============ stats.json：全部关键数字留证 ============
stats = {
    'meta': {
        'tid': '7709037473922273087',
        'brand': BRAND,
        'baseline_date': fmt(BASELINE),
        'supply_window': f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}',
        'correction_deadline': fmt(CORRECTION_DEADLINE),
        'report_due': fmt(REPORT_DUE),
        'required_channel': REQUIRED_CHANNEL,
    },
    'agents': {
        'total': len(AGENTS),
        'pass': PASS_IDS,
        'correction': CORR_IDS,
        'veto': VETO_IDS,
        'counts': {'pass': len(PASS_IDS), 'correction': len(CORR_IDS), 'veto': len(VETO_IDS)},
        'distributors': DISTRIBUTOR_COUNT,
        'sku_by_agent': {a['id']: a['sku_total'] for a in AGENTS},
    },
    'chain': {
        'required_links': REQUIRED_LINKS,
        'present_links': PRESENT_LINKS,
        'present_rate_pct': round(PRESENT_LINKS / REQUIRED_LINKS * 100, 1),
        'missing_links': {'AGT-09': ['L-FLB-03']},
        'expired_links': {'AGT-05': {'letter': 'L-HNW-03', 'end': '2025-12-31', 'days_overdue': 61}},
        'subauth_ok_distributors': SUBAUTH_OK,
        'subauth_forbidden': {'AGT-04': '羽联贸易L1载明禁止转授权'},
        'subauth_unverifiable': {'AGT-09': '上级L1授权书缺环'},
    },
    'scope': {
        'total_skus': TOTAL_SKU,
        'covered_skus': COVERED_SKU,
        'covered_rate_pct': round(COVERED_SKU / TOTAL_SKU * 100, 1),
        'uncovered': {a['id']: [s for s, _, _ in a['uncovered_skus']] for a in AGENTS if a['uncovered_skus']},
    },
    'region': {
        'covered_agents': REGION_COVERED,
        'not_covered': [a['id'] for a in AGENTS if not a['region_ok']],
        'agt04_eff_channels': sorted(AGT_BY_ID['AGT-04']['eff_channels']),
    },
    'validity': {
        'short_chain_end': SHORT_CHAIN,
        'margin_days_vs_window_end': MARGIN,
        'insufficient': {'AGT-03': '2026-08-31短30天', 'AGT-08': '2026-08-31短30天（继承上游贝嘉L1）', 'AGT-05': '已过期61天'},
    },
    'docs': {
        'consistent_agents': DOC_OK_COUNT,
        'inconsistent': {'AGT-07': AGT_BY_ID['AGT-07']['doc_diffs']},
    },
    'verdict_items': {
        'veto': {aid: [x['code'] for x in RESULTS[aid]['veto']] for aid in VETO_IDS},
        'correction': {aid: [x['code'] for x in RESULTS[aid]['correction']] for aid in CORR_IDS},
    },
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))
print('grades:', len(PASS_IDS), len(CORR_IDS), len(VETO_IDS), PASS_IDS, CORR_IDS, VETO_IDS)
print('links:', REQUIRED_LINKS, PRESENT_LINKS, 'sku:', TOTAL_SKU, COVERED_SKU,
      'region:', REGION_COVERED, 'docs:', DOC_OK_COUNT)
