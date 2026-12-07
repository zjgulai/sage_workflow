#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037456608153407 关联商品类目体系（P1 meta_hit=true）
# 场景：棉朵BloomBaby新渠道入驻，后台类目×平台前台类目三层批量映射与未匹配兜底。
import json
import os
import sys
from collections import Counter, defaultdict
from decimal import Decimal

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

TID = '7709037456608153407'
CHANNEL = '星芽严选'
BATCH_ID = 'XY-ONB-20260705-A'
PUBLISH_BATCH = 'XY-PUB-20260705-W1'
ASOF = '2026-07-05 10:00'
DEC1 = Decimal('0.1')
CENT = Decimal('0.01')


def D(x):
    return Decimal(str(x))


def q1(x):
    return D(x).quantize(DEC1)


def pct4(a, b):
    return D(a) / D(b) * D(100)


def p1(a, b):
    return f'{a}/{b}={pct4(a, b).quantize(DEC1)}%'


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            if isinstance(v, Decimal):
                v = float(v)
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def make_wb(first_sheet):
    wb = openpyxl.Workbook()
    wb.active.title = first_sheet
    return wb


# =========================
# 1. 后台类目树与商品规模
# =========================
def b(id_, l1, l2, name, status, scope, sku, gmv, note=''):
    return {
        'id': id_, 'l1': l1, 'l2': l2, 'name': name, 'status': status,
        'scope': scope, 'sku': sku, 'gmv': D(gmv), 'note': note,
        'path': f'{l1}>{l2}>{name}',
    }


BACKEND_LEAVES = [
    b('B-DB-001', '纸尿裤', '纸尿裤', '日用纸尿裤', '启用', 'Y', 148, '386.4'),
    b('B-DB-002', '纸尿裤', '纸尿裤', '夜用纸尿裤', '启用', 'Y', 96, '245.8'),
    b('B-DB-003', '纸尿裤', '纸尿裤', '拉拉裤', '启用', 'Y', 132, '365.2'),
    b('B-DB-004', '纸尿裤', '纸尿裤', '游泳裤', '启用', 'Y', 28, '42.6'),
    b('B-DB-005', '纸尿裤', '纸尿片护理', '婴儿纸尿片', '启用', 'N', 18, '25.1', '首批不入驻'),
    b('B-DB-006', '纸尿裤', '纸尿片护理', '隔尿垫', '启用', 'Y', 44, '59.7'),
    b('B-DB-007', '纸尿裤', '纸尿片护理', '尿布固定带', '停用', 'N', 6, '5.2', '后台已停用'),
    b('B-MK-001', '奶粉营养', '婴配奶粉', '一段婴儿配方奶粉', '启用', 'Y', 62, '512.5'),
    b('B-MK-002', '奶粉营养', '婴配奶粉', '二段较大婴儿配方奶粉', '启用', 'Y', 74, '603.8'),
    b('B-MK-003', '奶粉营养', '婴配奶粉', '三段幼儿配方奶粉', '启用', 'Y', 88, '694.3'),
    b('B-MK-004', '奶粉营养', '婴配奶粉', '特殊医学用途配方粉', '启用', 'N', 9, '88.6', '特医配方另行审批'),
    b('B-MK-005', '奶粉营养', '营养品', '维生素D滴剂', '启用', 'Y', 36, '98.4'),
    b('B-MK-006', '奶粉营养', '营养品', '益生菌冲剂', '启用', 'Y', 42, '126.7'),
    b('B-MK-007', '奶粉营养', '营养品', 'DHA藻油', '启用', 'Y', 31, '118.2'),
    b('B-FD-001', '辅食喂养', '辅食', '婴幼儿米粉', '启用', 'Y', 58, '132.6'),
    b('B-FD-002', '辅食喂养', '辅食', '果蔬泥', '启用', 'Y', 66, '118.9'),
    b('B-FD-003', '辅食喂养', '辅食', '肉泥', '启用', 'Y', 42, '96.5'),
    b('B-FD-004', '辅食喂养', '辅食', '磨牙饼干', '启用', 'Y', 35, '54.8'),
    b('B-FD-005', '辅食喂养', '喂养用品', '奶瓶', '启用', 'Y', 72, '187.3'),
    b('B-FD-006', '辅食喂养', '喂养用品', '奶嘴', '启用', 'Y', 54, '63.2'),
    b('B-FD-007', '辅食喂养', '喂养用品', '吸管杯', '启用', 'Y', 49, '98.6'),
    b('B-FD-008', '辅食喂养', '喂养用品', '辅食碗勺套装', '启用', 'Y', 38, '57.4'),
    b('B-BA-001', '洗护清洁', '婴儿洗护', '婴儿洗发水', '启用', 'Y', 45, '72.5'),
    b('B-BA-002', '洗护清洁', '婴儿洗护', '婴儿沐浴露', '启用', 'Y', 51, '82.4'),
    b('B-BA-003', '洗护清洁', '婴儿洗护', '洗发沐浴二合一', '启用', 'Y', 47, '78.6'),
    b('B-BA-004', '洗护清洁', '婴儿洗护', '婴儿润肤乳', '启用', 'Y', 39, '69.8'),
    b('B-BA-005', '洗护清洁', '婴儿洗护', '护臀膏', '启用', 'Y', 33, '58.9'),
    b('B-BA-006', '洗护清洁', '清洁护理', '婴儿湿巾', '启用', 'Y', 68, '91.5'),
    b('B-BA-007', '洗护清洁', '清洁护理', '婴儿棉柔巾', '启用', 'Y', 52, '74.3'),
    b('B-BA-008', '洗护清洁', '清洁护理', '洗衣液', '启用', 'Y', 29, '49.6'),
    b('B-BA-009', '洗护清洁', '清洁护理', '奶瓶清洗剂', '启用', 'Y', 24, '32.8'),
    b('B-TY-001', '玩具早教', '益智玩具', '布书', '启用', 'Y', 26, '31.5'),
    b('B-TY-002', '玩具早教', '益智玩具', '积木', '启用', 'Y', 34, '68.9'),
    b('B-TY-003', '玩具早教', '益智玩具', '拼图', '启用', 'Y', 31, '52.7'),
    b('B-TY-004', '玩具早教', '益智玩具', '早教机', '启用', 'N', 22, '65.8', '电子品首批暂缓'),
    b('B-TY-005', '玩具早教', '安抚玩具', '安抚玩偶', '启用', 'Y', 24, '36.4'),
    b('B-TY-006', '玩具早教', '安抚玩具', '摇铃牙胶', '启用', 'Y', 37, '55.6'),
    b('B-TY-007', '玩具早教', '益智玩具', '健身架', '启用', 'Y', 18, '42.3'),
    b('B-TR-001', '出行装备', '婴儿车', '轻便婴儿车', '启用', 'Y', 32, '318.6'),
    b('B-TR-002', '出行装备', '婴儿车', '高景观婴儿车', '启用', 'Y', 21, '286.4'),
    b('B-TR-003', '出行装备', '婴儿车', '婴儿车雨罩', '启用', 'Y', 16, '28.5'),
    b('B-TR-004', '出行装备', '婴儿车', '婴儿车蚊帐', '启用', 'Y', 12, '18.7'),
    b('B-TR-005', '出行装备', '安全座椅', '新生儿提篮', '启用', 'Y', 19, '176.8'),
    b('B-TR-006', '出行装备', '安全座椅', '安全座椅', '启用', 'Y', 27, '398.5'),
    b('B-TR-007', '出行装备', '安全座椅', '安全座椅底座', '启用', 'Y', 14, '43.2'),
    b('B-TR-008', '出行装备', '安全座椅', '儿童增高垫', '启用', 'Y', 17, '96.4'),
]

B_L1_ID = {
    '纸尿裤': 'BN-DB', '奶粉营养': 'BN-MK', '辅食喂养': 'BN-FD',
    '洗护清洁': 'BN-BA', '玩具早教': 'BN-TY', '出行装备': 'BN-TR',
}
B_L2_ID = {
    ('纸尿裤', '纸尿裤'): 'BN-DB-DIAPER',
    ('纸尿裤', '纸尿片护理'): 'BN-DB-ACC',
    ('奶粉营养', '婴配奶粉'): 'BN-MK-FORMULA',
    ('奶粉营养', '营养品'): 'BN-MK-NUTRITION',
    ('辅食喂养', '辅食'): 'BN-FD-FOOD',
    ('辅食喂养', '喂养用品'): 'BN-FD-FEEDING',
    ('洗护清洁', '婴儿洗护'): 'BN-BA-BATH',
    ('洗护清洁', '清洁护理'): 'BN-BA-CLEAN',
    ('玩具早教', '益智玩具'): 'BN-TY-EDU',
    ('玩具早教', '安抚玩具'): 'BN-TY-SOOTHE',
    ('出行装备', '婴儿车'): 'BN-TR-STROLLER',
    ('出行装备', '安全座椅'): 'BN-TR-SEAT',
}
B_BY_ID = {x['id']: x for x in BACKEND_LEAVES}
assert len(B_BY_ID) == len(BACKEND_LEAVES) == 46
IN_SCOPE = [x for x in BACKEND_LEAVES if x['status'] == '启用' and x['scope'] == 'Y']
OUT_SCOPE = [x for x in BACKEND_LEAVES if x not in IN_SCOPE]
assert len(IN_SCOPE) == 42 and len(OUT_SCOPE) == 4


# =========================
# 2. 新渠道前台类目树
# =========================
def p(id_, l1, l2, name, status='启用', support='Y', commission='2.5', note=''):
    return {
        'id': id_, 'l1': l1, 'l2': l2, 'name': name, 'status': status,
        'support': support, 'commission': D(commission), 'note': note,
        'path': f'{l1}>{l2}>{name}',
    }


PLATFORM_LEAVES = [
    p('P-DB-101', '尿裤湿巾', '纸尿裤', '婴儿纸尿裤'),
    p('P-DB-102', '尿裤湿巾', '纸尿裤', '婴儿拉拉裤'),
    p('P-DB-103', '尿裤湿巾', '纸尿裤', '婴儿游泳裤'),
    p('P-DB-104', '尿裤湿巾', '纸尿裤', '婴儿纸尿片'),
    p('P-DB-105', '尿裤湿巾', '护理垫巾', '婴儿隔尿垫'),
    p('P-WP-101', '尿裤湿巾', '护理垫巾', '婴儿湿巾'),
    p('P-WP-102', '尿裤湿巾', '护理垫巾', '婴儿棉柔巾'),
    p('P-MK-101', '奶粉辅食', '婴配奶粉', '婴儿配方奶粉1段', commission='3.0'),
    p('P-MK-102', '奶粉辅食', '婴配奶粉', '较大婴儿配方奶粉2段', commission='3.0'),
    p('P-MK-103', '奶粉辅食', '婴配奶粉', '幼儿配方奶粉3段', commission='3.0'),
    p('P-MK-104', '奶粉辅食', '婴配奶粉', '特殊医学用途配方食品', support='N', commission='3.0', note='平台暂不支持本渠道入驻'),
    p('P-MK-105', '奶粉辅食', '母婴营养', '维生素D'),
    p('P-MK-106', '奶粉辅食', '母婴营养', '益生菌'),
    p('P-MK-107', '奶粉辅食', '母婴营养', 'DHA'),
    p('P-FD-101', '奶粉辅食', '辅食', '婴幼儿米粉'),
    p('P-FD-102', '奶粉辅食', '辅食', '果蔬泥'),
    p('P-FD-103', '奶粉辅食', '辅食', '肉泥'),
    p('P-FD-104', '奶粉辅食', '辅食', '磨牙饼干'),
    p('P-FD-201', '喂养用品', '奶瓶奶嘴', '奶瓶'),
    p('P-FD-202', '喂养用品', '奶瓶奶嘴', '奶嘴'),
    p('P-FD-203', '喂养用品', '奶瓶奶嘴', '奶瓶配件'),
    p('P-FD-204', '喂养用品', '水杯餐具', '学饮杯'),
    p('P-FD-205', '喂养用品', '水杯餐具', '儿童餐具'),
    p('P-BA-101', '洗护清洁', '洗护发沐浴', '婴童洗发水'),
    p('P-BA-102', '洗护清洁', '洗护发沐浴', '婴童沐浴露'),
    p('P-BA-103', '洗护清洁', '洗护发沐浴', '婴童洗发沐浴二合一'),
    p('P-BA-104', '洗护清洁', '护肤', '婴童润肤乳'),
    p('P-BA-105', '洗护清洁', '护肤', '护臀膏'),
    p('P-BA-106', '洗护清洁', '清洁用品', '婴童洗衣液'),
    p('P-BA-107', '洗护清洁', '清洁用品', '奶瓶果蔬清洗剂'),
    p('P-TY-101', '玩具早教', '早教益智', '布书'),
    p('P-TY-102', '玩具早教', '早教益智', '积木'),
    p('P-TY-103', '玩具早教', '早教益智', '拼图'),
    p('P-TY-104', '玩具早教', '早教益智', '早教故事机'),
    p('P-TY-105', '玩具早教', '早教益智', '婴儿健身架'),
    p('P-TY-106', '玩具早教', '安抚玩具', '安抚玩偶'),
    p('P-TY-107', '玩具早教', '安抚玩具', '婴儿摇铃'),
    p('P-TY-108', '玩具早教', '安抚玩具', '婴儿牙胶'),
    p('P-TR-101', '出行装备', '婴儿推车', '轻便推车', commission='4.0'),
    p('P-TR-102', '出行装备', '婴儿推车', '高景观推车', commission='4.0'),
    p('P-TR-103', '出行装备', '婴儿推车', '推车配件', commission='4.0'),
    p('P-TR-104', '出行装备', '安全座椅', '婴儿提篮', commission='4.0'),
    p('P-TR-105', '出行装备', '安全座椅', '安全座椅', commission='4.0'),
    p('P-TR-106', '出行装备', '安全座椅', '增高垫', commission='4.0'),
    p('P-TR-199', '出行装备', '安全座椅', '增高垫旧节点', status='停用', support='N', commission='4.0', note='平台2026-05停用'),
]

P_L1_ID = {
    '尿裤湿巾': 'PN-DB', '奶粉辅食': 'PN-MK', '喂养用品': 'PN-FD',
    '洗护清洁': 'PN-BA', '玩具早教': 'PN-TY', '出行装备': 'PN-TR',
}
P_L2_ID = {
    ('尿裤湿巾', '纸尿裤'): 'PN-DB-DIAPER',
    ('尿裤湿巾', '护理垫巾'): 'PN-DB-CARE',
    ('奶粉辅食', '婴配奶粉'): 'PN-MK-FORMULA',
    ('奶粉辅食', '母婴营养'): 'PN-MK-NUTRITION',
    ('奶粉辅食', '辅食'): 'PN-MK-FOOD',
    ('喂养用品', '奶瓶奶嘴'): 'PN-FD-BOTTLE',
    ('喂养用品', '水杯餐具'): 'PN-FD-CUP',
    ('洗护清洁', '洗护发沐浴'): 'PN-BA-BATH',
    ('洗护清洁', '护肤'): 'PN-BA-SKIN',
    ('洗护清洁', '清洁用品'): 'PN-BA-CLEAN',
    ('玩具早教', '早教益智'): 'PN-TY-EDU',
    ('玩具早教', '安抚玩具'): 'PN-TY-SOOTHE',
    ('出行装备', '婴儿推车'): 'PN-TR-STROLL',
    ('出行装备', '安全座椅'): 'PN-TR-SEAT',
}
P_BY_ID = {x['id']: x for x in PLATFORM_LEAVES}
P_NONLEAF_PATH = {node_id: f'{l1}>{l2}' for (l1, l2), node_id in P_L2_ID.items()}
P_NONLEAF_PATH.update({node_id: l1 for l1, node_id in P_L1_ID.items()})
assert len(P_BY_ID) == len(PLATFORM_LEAVES) == 45


# =========================
# 3. 正确映射规则结果
# =========================
def m(target, relation, rule, confidence, note):
    return {'target': target, 'relation': relation, 'rule': rule, 'confidence': confidence, 'note': note}


CORRECT = {
    'B-DB-001': m('P-DB-101', 'many_to_one', 'MR-006', 0.86, '平台不区分日用/夜用，聚合到婴儿纸尿裤'),
    'B-DB-002': m('P-DB-101', 'many_to_one', 'MR-006', 0.86, '平台不区分日用/夜用，聚合到婴儿纸尿裤'),
    'B-DB-003': m('P-DB-102', 'synonym', 'MR-004', 0.94, '拉拉裤=婴儿拉拉裤'),
    'B-DB-004': m('P-DB-103', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-DB-006': m('P-DB-105', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-MK-001': m('P-MK-101', 'synonym', 'MR-004', 0.95, '段位命名差异'),
    'B-MK-002': m('P-MK-102', 'synonym', 'MR-004', 0.95, '段位命名差异'),
    'B-MK-003': m('P-MK-103', 'synonym', 'MR-004', 0.95, '段位命名差异'),
    'B-MK-005': m('P-MK-105', 'synonym', 'MR-004', 0.93, '维生素D滴剂归入维生素D'),
    'B-MK-006': m('P-MK-106', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-MK-007': m('P-MK-107', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-FD-001': m('P-FD-101', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-FD-002': m('P-FD-102', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-FD-003': m('P-FD-103', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-FD-004': m('P-FD-104', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-FD-005': m('P-FD-201', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-FD-006': m('P-FD-202', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-FD-007': m('P-FD-204', 'synonym', 'MR-004', 0.93, '吸管杯归入学饮杯'),
    'B-FD-008': m('P-FD-205', 'fallback', 'MR-007', 0.82, '无碗勺套装叶子，兜底至儿童餐具叶子'),
    'B-BA-001': m('P-BA-101', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-002': m('P-BA-102', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-003': m('P-BA-103', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-004': m('P-BA-104', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-005': m('P-BA-105', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-006': m('P-WP-101', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-007': m('P-WP-102', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-008': m('P-BA-106', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-BA-009': m('P-BA-107', 'synonym', 'MR-004', 0.93, '奶瓶清洗剂归入奶瓶果蔬清洗剂'),
    'B-TY-001': m('P-TY-101', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-TY-002': m('P-TY-102', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-TY-003': m('P-TY-103', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-TY-005': m('P-TY-106', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-TY-006': m('SPLIT', 'one_to_many', 'MR-005', 0.91, '按产品功能拆分为婴儿摇铃/婴儿牙胶'),
    'B-TY-007': m('P-TY-105', 'exact', 'MR-003', 0.98, '健身架=婴儿健身架'),
    'B-TR-001': m('P-TR-101', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-TR-002': m('P-TR-102', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-TR-003': m('P-TR-103', 'fallback', 'MR-007', 0.82, '无雨罩叶子，兜底至推车配件叶子'),
    'B-TR-004': m('P-TR-103', 'fallback', 'MR-007', 0.82, '无蚊帐叶子，兜底至推车配件叶子'),
    'B-TR-005': m('P-TR-104', 'synonym', 'MR-004', 0.93, '新生儿提篮=婴儿提篮'),
    'B-TR-006': m('P-TR-105', 'exact', 'MR-003', 0.98, '商品对象一致'),
    'B-TR-008': m('P-TR-106', 'exact', 'MR-003', 0.98, '商品对象一致'),
}
MANUAL = {
    'B-TR-007': {
        'target': '', 'relation': 'manual_review', 'rule': 'MR-007/MR-008', 'confidence': 0,
        'note': '平台无安全座椅配件/底座叶子；禁止误挂安全座椅本体叶子，进入人工复核',
    }
}
for leaf in IN_SCOPE:
    assert leaf['id'] in CORRECT or leaf['id'] in MANUAL

SPLIT_RULES = [
    {'backend': 'B-TY-006', 'attr': '产品功能', 'value': '摇铃', 'target': 'P-TY-107', 'sku': 16, 'gmv': D('20.8')},
    {'backend': 'B-TY-006', 'attr': '产品功能', 'value': '牙胶', 'target': 'P-TY-108', 'sku': 21, 'gmv': D('34.8')},
]
assert sum(x['sku'] for x in SPLIT_RULES) == B_BY_ID['B-TY-006']['sku']
assert sum((x['gmv'] for x in SPLIT_RULES), D(0)) == B_BY_ID['B-TY-006']['gmv']

REL_LABEL = {
    'exact': '一对一·语义一致',
    'synonym': '一对一·同义映射',
    'many_to_one': '多对一·粒度聚合',
    'one_to_many': '一对多·条件拆分',
    'fallback': '未匹配·兜底叶子',
    'manual_review': '未匹配·人工复核',
}


# =========================
# 4. 属性、资质与证据
# =========================
REQ = {
    'P-DB-101': ('尺码;片数;适用体重', '—'),
    'P-DB-102': ('尺码;片数;适用体重', '—'),
    'P-DB-103': ('尺码;片数;适用体重', '—'),
    'P-DB-104': ('尺码;片数;适用体重', '—'),
    'P-DB-105': ('尺寸;片数;材质', '—'),
    'P-WP-101': ('片数;尺寸;成分', '—'),
    'P-WP-102': ('片数;尺寸;材质', '—'),
    'P-MK-101': ('段位;净含量;注册号;生产日期', '婴幼儿配方乳粉注册凭证'),
    'P-MK-102': ('段位;净含量;注册号;生产日期', '婴幼儿配方乳粉注册凭证'),
    'P-MK-103': ('段位;净含量;注册号;生产日期', '婴幼儿配方乳粉注册凭证'),
    'P-MK-104': ('段位;净含量;注册号;适应症', '特殊医学用途配方食品注册凭证'),
    'P-MK-105': ('净含量;适用年龄;配料表', '食品经营许可证'),
    'P-MK-106': ('净含量;适用年龄;配料表', '食品经营许可证'),
    'P-MK-107': ('净含量;适用年龄;配料表', '食品经营许可证'),
    'P-FD-101': ('净含量;适用月龄;配料表', '食品经营许可证'),
    'P-FD-102': ('净含量;适用月龄;配料表', '食品经营许可证'),
    'P-FD-103': ('净含量;适用月龄;配料表', '食品经营许可证'),
    'P-FD-104': ('净含量;适用月龄;配料表', '食品经营许可证'),
    'P-FD-201': ('材质;容量ml;口径规格', '—'),
    'P-FD-202': ('材质;流速;适用月龄', '—'),
    'P-FD-203': ('材质;适配奶瓶型号;适用年龄', '—'),
    'P-FD-204': ('容量ml;材质;是否带重力球', '—'),
    'P-FD-205': ('材质;件数;适用年龄', '—'),
    'P-BA-101': ('净含量;备案编号;适用年龄', '化妆品备案凭证'),
    'P-BA-102': ('净含量;备案编号;适用年龄', '化妆品备案凭证'),
    'P-BA-103': ('净含量;备案编号;适用年龄', '化妆品备案凭证'),
    'P-BA-104': ('净含量;备案编号;适用年龄', '化妆品备案凭证'),
    'P-BA-105': ('净含量;备案编号;功效', '化妆品备案凭证'),
    'P-BA-106': ('净含量;执行标准;适用对象', '—'),
    'P-BA-107': ('净含量;执行标准;适用对象', '—'),
    'P-TY-101': ('适用年龄;材质;是否含小零件', '—'),
    'P-TY-102': ('适用年龄;材质;CCC认证编号', 'CCC认证'),
    'P-TY-103': ('适用年龄;材质;是否含小零件', '—'),
    'P-TY-104': ('适用年龄;电源类型;CCC认证编号', 'CCC认证'),
    'P-TY-105': ('适用年龄;承重;执行标准', '—'),
    'P-TY-106': ('适用年龄;材质;是否含小零件', '—'),
    'P-TY-107': ('适用年龄;材质;产品功能', '—'),
    'P-TY-108': ('适用年龄;材质;产品功能', '—'),
    'P-TR-101': ('适用年龄;承重;执行标准', '产品质量检验报告'),
    'P-TR-102': ('适用年龄;承重;执行标准', '产品质量检验报告'),
    'P-TR-103': ('配件类型;适配车型;材质', '—'),
    'P-TR-104': ('适用年龄;承重;CCC认证编号', 'CCC认证'),
    'P-TR-105': ('适用年龄;承重;CCC认证编号', 'CCC认证'),
    'P-TR-106': ('适用年龄;承重;CCC认证编号', 'CCC认证'),
    'P-TR-199': ('适用年龄;承重;CCC认证编号', 'CCC认证'),
}

EVIDENCE_OVERRIDE = {
    'B-FD-007': {'missing_attrs': ['是否带重力球'], 'qualification': '—', 'qual_status': '不涉及', 'expiry': '', 'owner': '商品主数据专员'},
    'B-BA-005': {'missing_attrs': [], 'qualification': '化妆品备案凭证', 'qual_status': '过期', 'expiry': '2026-06-28', 'owner': '类目运营专员'},
    'B-TR-005': {'missing_attrs': [], 'qualification': 'CCC认证', 'qual_status': '缺失', 'expiry': '', 'owner': '平台运营'},
    'B-TY-002': {'missing_attrs': [], 'qualification': 'CCC认证', 'qual_status': '临期', 'expiry': '2026-07-20', 'owner': '商品主数据专员'},
}


def evidence_for(leaf, target_id):
    req_attrs, req_qual = REQ.get(target_id, ('适用年龄;规格', '—'))
    ov = EVIDENCE_OVERRIDE.get(leaf['id'], {})
    return {
        'required_attrs': req_attrs,
        'required_qual': req_qual,
        'missing_attrs': list(ov.get('missing_attrs', [])),
        'qualification': ov.get('qualification', req_qual),
        'qual_status': ov.get('qual_status', '有效' if req_qual != '—' else '不涉及'),
        'expiry': ov.get('expiry', '2027-12-31' if req_qual != '—' else ''),
        'owner': ov.get('owner', '商品主数据专员'),
    }


def publish_state(leaf, target_id):
    if not target_id:
        return '人工复核-未映射'
    ev = evidence_for(leaf, target_id)
    if ev['missing_attrs']:
        return '暂缓发布-属性缺口'
    if ev['qual_status'] in ('缺失', '过期'):
        return '暂缓发布-资质缺口'
    return '可发布'


# =========================
# 5. 生成供应商批量映射草稿
# =========================
MISSING_INPUT = {'B-DB-001', 'B-MK-005', 'B-TY-007'}
DRAFT_ROWS = []


def add_draft(backend_id, target_id, claim='', confidence='0.80', split_attr='', split_value='', remark=''):
    row_idx = len(DRAFT_ROWS) + 1
    leaf = B_BY_ID.get(backend_id)
    target = P_BY_ID.get(target_id)
    DRAFT_ROWS.append({
        'row_no': f'R{row_idx:03d}', 'backend': backend_id,
        'backend_path_snapshot': leaf['path'] if leaf else '后台快照缺失',
        'platform': target_id,
        'platform_path_snapshot': target['path'] if target else P_NONLEAF_PATH.get(target_id, '前台快照缺失'),
        'claim': claim, 'confidence': confidence, 'split_attr': split_attr, 'split_value': split_value,
        'source': '渠道实施商批量模板V1', 'operator': '实施商-林舟', 'remark': remark,
    })


for leaf in BACKEND_LEAVES:
    bid = leaf['id']
    if leaf not in IN_SCOPE or bid in MISSING_INPUT:
        continue
    if bid == 'B-DB-004':
        add_draft(bid, 'PN-DB-DIAPER', '一对一', '0.77', remark='误填平台中间层')
    elif bid == 'B-DB-006':
        add_draft(bid, 'P-DB-105', '一对一', '0.98')
        add_draft(bid, 'P-DB-105', '一对一', '0.98', remark='重复粘贴行')
    elif bid == 'B-FD-007':
        add_draft(bid, 'P-FD-204', '一对一', '0.88', remark='冲突行A')
        add_draft(bid, 'P-FD-201', '一对一', '0.61', remark='冲突行B')
    elif bid == 'B-FD-008':
        add_draft(bid, 'P-FD-299', '一对一', '0.73', remark='目标节点不存在')
    elif bid == 'B-BA-009':
        add_draft(bid, 'P-BA-106', '一对一', '0.69', remark='把清洗剂误当洗衣液')
    elif bid == 'B-TY-006':
        add_draft(bid, 'P-TY-108', '一对一', '0.72', remark='只覆盖牙胶，漏摇铃')
    elif bid == 'B-TR-003':
        add_draft(bid, 'PN-TR-STROLL', '一对一', '0.75', remark='误填平台中间层')
    elif bid == 'B-TR-007':
        add_draft(bid, 'P-TR-105', '一对一', '0.58', remark='误把底座挂安全座椅本体')
    elif bid == 'B-TR-008':
        add_draft(bid, 'P-TR-199', '一对一', '0.70', remark='沿用已停用旧节点')
    else:
        cm = CORRECT[bid]
        if cm['relation'] == 'one_to_many':
            continue
        add_draft(bid, cm['target'], REL_LABEL[cm['relation']], f"{cm['confidence']:.2f}")

for bid, target, remark in [
    ('B-DB-005', 'P-DB-104', '首批不入驻仍被实施商写入'),
    ('B-DB-007', 'P-FD-203', '后台停用节点仍被写入'),
    ('B-MK-004', 'P-MK-104', '特医配方未纳入首批'),
    ('B-TY-004', 'P-TY-104', '电子品首批暂缓仍被写入'),
    ('B-XX-999', 'P-DB-101', '后台不存在节点'),
]:
    add_draft(bid, target, '一对一', '0.50', remark=remark)

assert len(DRAFT_ROWS) == 46


# =========================
# 6. 草稿核验、错误隔离
# =========================
PLATFORM_NODES = {}
for l1 in sorted({x['l1'] for x in PLATFORM_LEAVES}):
    PLATFORM_NODES[P_L1_ID[l1]] = {'id': P_L1_ID[l1], 'name': l1, 'level': 1, 'leaf': False, 'status': '启用', 'support': 'Y', 'path': l1}
for (l1, l2), node_id in P_L2_ID.items():
    PLATFORM_NODES[node_id] = {'id': node_id, 'name': l2, 'level': 2, 'leaf': False, 'status': '启用', 'support': 'Y', 'path': f'{l1}>{l2}'}
for leaf in PLATFORM_LEAVES:
    PLATFORM_NODES[leaf['id']] = {'id': leaf['id'], 'name': leaf['name'], 'level': 3, 'leaf': True, 'status': leaf['status'], 'support': leaf['support'], 'path': leaf['path']}

by_backend_rows = defaultdict(list)
for row in DRAFT_ROWS:
    by_backend_rows[row['backend']].append(row)
conflict_keys = set()
identical_later = set()
for bid, rows in by_backend_rows.items():
    if len(rows) <= 1:
        continue
    keys = {(r['platform'], r['split_attr'], r['split_value']) for r in rows}
    if len(keys) > 1:
        conflict_keys.add(bid)
    else:
        for r in rows[1:]:
            identical_later.add(r['row_no'])


def correct_targets_for(bid):
    if bid in MANUAL:
        return set()
    cm = CORRECT[bid]
    if cm['relation'] == 'one_to_many':
        return {x['target'] for x in SPLIT_RULES if x['backend'] == bid}
    return {cm['target']}


def validate_row(row):
    bid, target = row['backend'], row['platform']
    if bid in conflict_keys:
        return ('隔离', 'E009_DUP_CONFLICT', '同一后台叶子存在冲突目标，两行均隔离')
    if row['row_no'] in identical_later:
        return ('隔离', 'E010_DUP_IDENTICAL', '完全重复行，仅保留首行')
    if bid not in B_BY_ID:
        return ('隔离', 'E001_BACKEND_NOT_FOUND', '后台节点不存在')
    leaf = B_BY_ID[bid]
    if leaf['status'] != '启用' or leaf['scope'] != 'Y':
        return ('隔离', 'E002_BACKEND_OUT_OF_SCOPE', '后台节点停用或不在首批入驻范围')
    node = PLATFORM_NODES.get(target)
    if not node:
        return ('隔离', 'E003_TARGET_NOT_FOUND', '平台节点不存在')
    if not node['leaf'] or node['level'] != 3:
        return ('隔离', 'E004_TARGET_NOT_LEAF', '平台目标必须是三级叶子节点')
    if node['status'] != '启用' or node['support'] != 'Y':
        return ('隔离', 'E005_TARGET_INACTIVE', '平台节点停用或不支持入驻')
    if bid in MANUAL:
        return ('隔离', 'E008_SEMANTIC_MISMATCH', '后台叶子无合法兜底，禁止挂本体叶子')
    cm = CORRECT[bid]
    valid_targets = correct_targets_for(bid)
    if cm['relation'] == 'one_to_many':
        if not row['split_attr'] or not row['split_value'] or target not in valid_targets:
            return ('隔离', 'E007_SPLIT_INCOMPLETE', '一对多叶子必须按拆分属性完整提交')
    elif target not in valid_targets:
        return ('隔离', 'E008_SEMANTIC_MISMATCH', '目标叶子与规则判定叶子不一致')
    return ('通过', '', '目标为启用三级叶子且与MR规则一致')


IN_SCOPE_ID = {x['id'] for x in IN_SCOPE}
for row in DRAFT_ROWS:
    st, code, msg = validate_row(row)
    row['check_status'] = st
    row['error_code'] = code
    row['error_msg'] = msg
    bid = row['backend']
    targets = sorted(correct_targets_for(bid)) if bid in IN_SCOPE_ID else []
    row['correct_target'] = ';'.join(targets)

VALID_ROWS = [r for r in DRAFT_ROWS if r['check_status'] == '通过']
ERROR_ROWS = [r for r in DRAFT_ROWS if r['check_status'] == '隔离']
assert len(VALID_ROWS) == 31 and len(ERROR_ROWS) == 15
VALID_UNIQUE = sorted({r['backend'] for r in VALID_ROWS})
assert len(VALID_UNIQUE) == 31
REPRESENTED_SCOPE = sorted({r['backend'] for r in DRAFT_ROWS if r['backend'] in IN_SCOPE_ID})
MISSING_LEAVES = sorted(IN_SCOPE_ID - set(REPRESENTED_SCOPE))
assert MISSING_LEAVES == sorted(MISSING_INPUT)
ERROR_CODE_COUNT = Counter(r['error_code'] for r in ERROR_ROWS)


# =========================
# 7. 生成最终映射、统计
# =========================
FINAL_ROWS = []
LEAF_STATE = {}
for leaf in IN_SCOPE:
    bid = leaf['id']
    if bid in MANUAL:
        cm = MANUAL[bid]
        state = '人工复核-未映射'
        LEAF_STATE[bid] = state
        FINAL_ROWS.append({
            'backend': bid, 'backend_path': leaf['path'], 'target': '', 'target_path': '',
            'relation': cm['relation'], 'rule': cm['rule'], 'confidence': cm['confidence'],
            'split_attr': '', 'split_value': '', 'sku': leaf['sku'], 'gmv': leaf['gmv'],
            'state': state, 'evidence': cm['note'], 'commit': 'N', 'action': '进入人工复核队列，48小时内申请平台开通配件叶子或调整首批范围',
        })
        continue
    cm = CORRECT[bid]
    if cm['relation'] == 'one_to_many':
        for sp in SPLIT_RULES:
            state = publish_state(leaf, sp['target'])
            LEAF_STATE[bid] = state
            FINAL_ROWS.append({
                'backend': bid, 'backend_path': leaf['path'], 'target': sp['target'], 'target_path': P_BY_ID[sp['target']]['path'],
                'relation': cm['relation'], 'rule': cm['rule'], 'confidence': cm['confidence'],
                'split_attr': sp['attr'], 'split_value': sp['value'], 'sku': sp['sku'], 'gmv': sp['gmv'],
                'state': state, 'evidence': cm['note'], 'commit': 'Y', 'action': '按产品功能条件写入两行映射，商品发布时按属性路由',
            })
    else:
        target = cm['target']
        state = publish_state(leaf, target)
        LEAF_STATE[bid] = state
        FINAL_ROWS.append({
            'backend': bid, 'backend_path': leaf['path'], 'target': target, 'target_path': P_BY_ID[target]['path'],
            'relation': cm['relation'], 'rule': cm['rule'], 'confidence': cm['confidence'],
            'split_attr': '', 'split_value': '', 'sku': leaf['sku'], 'gmv': leaf['gmv'],
            'state': state, 'evidence': cm['note'], 'commit': 'Y',
            'action': '可随首批提交' if state == '可发布' else '映射可写入，商品发布前先补齐缺口',
        })

MAPPED_LEAVES = [x for x in IN_SCOPE if x['id'] not in MANUAL]
MANUAL_LEAVES = [x for x in IN_SCOPE if x['id'] in MANUAL]
READY_LEAVES = [x for x in MAPPED_LEAVES if LEAF_STATE[x['id']] == '可发布']
HOLD_LEAVES = [x for x in MAPPED_LEAVES if LEAF_STATE[x['id']] != '可发布']
ATTR_HOLD = [x for x in HOLD_LEAVES if LEAF_STATE[x['id']] == '暂缓发布-属性缺口']
QUAL_HOLD = [x for x in HOLD_LEAVES if LEAF_STATE[x['id']] == '暂缓发布-资质缺口']
COMMIT_ROWS = [r for r in FINAL_ROWS if r['commit'] == 'Y']
REL_COUNT = Counter((MANUAL.get(x['id']) or CORRECT[x['id']])['relation'] for x in IN_SCOPE)
PATH_CHECK_COUNT = {
    '三层语义一致': REL_COUNT['exact'] + REL_COUNT['synonym'],
    '多对一聚合': REL_COUNT['many_to_one'],
    '兜底挂载': REL_COUNT['fallback'],
    '条件拆分': REL_COUNT['one_to_many'],
    '人工复核': REL_COUNT['manual_review'],
}

scope_sku = sum(x['sku'] for x in IN_SCOPE)
scope_gmv = sum((x['gmv'] for x in IN_SCOPE), D(0))
mapped_sku = sum(x['sku'] for x in MAPPED_LEAVES)
mapped_gmv = sum((x['gmv'] for x in MAPPED_LEAVES), D(0))
ready_sku = sum(x['sku'] for x in READY_LEAVES)
ready_gmv = sum((x['gmv'] for x in READY_LEAVES), D(0))
hold_sku = sum(x['sku'] for x in HOLD_LEAVES)
hold_gmv = sum((x['gmv'] for x in HOLD_LEAVES), D(0))
manual_sku = sum(x['sku'] for x in MANUAL_LEAVES)
manual_gmv = sum((x['gmv'] for x in MANUAL_LEAVES), D(0))
TARGETS_USED = sorted({r['target'] for r in COMMIT_ROWS})

assert scope_sku == 1911 and q1(scope_gmv) == D('6327.8')
assert len(MAPPED_LEAVES) == 41 and len(MANUAL_LEAVES) == 1
assert len(READY_LEAVES) == 38 and len(HOLD_LEAVES) == 3
assert len(FINAL_ROWS) == 43 and len(COMMIT_ROWS) == 42
assert REL_COUNT == Counter({'exact': 27, 'synonym': 8, 'fallback': 3, 'many_to_one': 2, 'one_to_many': 1, 'manual_review': 1})
assert mapped_sku == 1897 and ready_sku == 1796 and hold_sku == 101 and manual_sku == 14
assert q1(mapped_gmv) == D('6284.6') and q1(ready_gmv) == D('5950.3')

# 层级关系汇总：由最终映射反向聚合，不把人工复核行计入前台覆盖。
layer_pairs = {}
for leaf in MAPPED_LEAVES:
    targets = correct_targets_for(leaf['id'])
    for tid in targets:
        pf = P_BY_ID[tid]
        for lvl in ('L1', 'L2'):
            bk = leaf['l1'] if lvl == 'L1' else f"{leaf['l1']}>{leaf['l2']}"
            pf_path = pf['l1'] if lvl == 'L1' else f"{pf['l1']}>{pf['l2']}"
            key = (lvl, bk, pf_path)
            if key not in layer_pairs:
                layer_pairs[key] = {'leaves': set(), 'sku': 0}
            if leaf['id'] not in layer_pairs[key]['leaves']:
                layer_pairs[key]['leaves'].add(leaf['id'])
                layer_pairs[key]['sku'] += leaf['sku']

layer_rows = []
for (lvl, bk, pf), v in sorted(layer_pairs.items()):
    relation = '一对多' if sum(1 for k in layer_pairs if k[0] == lvl and k[1] == bk) > 1 else '一对一/多对一归并'
    layer_rows.append([lvl, bk, pf, relation, len(v['leaves']), v['sku']])
L1_MULTI = sorted({bk for (lvl, bk, pf) in layer_pairs if lvl == 'L1' and sum(1 for k in layer_pairs if k[0] == lvl and k[1] == bk) > 1})
L2_MULTI = sorted({bk for (lvl, bk, pf) in layer_pairs if lvl == 'L2' and sum(1 for k in layer_pairs if k[0] == lvl and k[1] == bk) > 1})


# =========================
# 8. 附件01：后台类目树与商品规模
# =========================
def backend_tree_rows():
    rows = []
    seen_l1, seen_l2 = set(), set()
    for leaf in BACKEND_LEAVES:
        if leaf['l1'] not in seen_l1:
            seen_l1.add(leaf['l1'])
            rows.append([B_L1_ID[leaf['l1']], leaf['l1'], 1, '', leaf['l1'], '否', '启用', '—', '', '', '一级类目'])
        l2key = (leaf['l1'], leaf['l2'])
        if l2key not in seen_l2:
            seen_l2.add(l2key)
            rows.append([B_L2_ID[l2key], leaf['l2'], 2, B_L1_ID[leaf['l1']], f"{leaf['l1']}>{leaf['l2']}", '否', '启用', '—', '', '', '二级类目'])
        rows.append([leaf['id'], leaf['name'], 3, B_L2_ID[l2key], leaf['path'], '是', leaf['status'], leaf['scope'], leaf['sku'], q1(leaf['gmv']), leaf['note'] or '三级叶子'])
    return rows


wb = make_wb('后台类目树')
write_table(wb['后台类目树'], '棉朵BloomBaby后台商品类目树（基准日2026-07-05）',
            ['后台节点ID', '节点名称', '层级', '父节点ID', '完整路径', '是否叶子', '节点状态', '首批入驻范围', '在售SKU数', '月均GMV万元', '备注'],
            backend_tree_rows(), [16, 20, 8, 18, 36, 10, 10, 12, 10, 14, 22])
ws = wb.create_sheet('叶子范围汇总')
agg = defaultdict(lambda: {'leaves': 0, 'scope': 0, 'sku': 0, 'gmv': D(0)})
for leaf in BACKEND_LEAVES:
    key = (leaf['l1'], leaf['l2'])
    agg[key]['leaves'] += 1
    if leaf in IN_SCOPE:
        agg[key]['scope'] += 1
        agg[key]['sku'] += leaf['sku']
        agg[key]['gmv'] += leaf['gmv']
rows = [[k[0], k[1], v['leaves'], v['scope'], v['sku'], q1(v['gmv'])] for k, v in sorted(agg.items())]
write_table(ws, '后台二级类目首批入驻范围汇总',
            ['后台L1', '后台L2', '叶子数', '首批入驻叶子数', '首批在售SKU数', '首批月均GMV万元'], rows, [16, 18, 10, 14, 14, 16])
ws = wb.create_sheet('批次口径')
write_table(ws, '类目批次口径',
            ['项目', '口径'],
            [
                ['统计时点', ASOF],
                ['首批入驻范围', '后台节点状态=启用且首批入驻范围=Y的三级叶子'],
                ['SKU口径', '后台可售SKU去重计数；同一SPU下不同规格按SKU计'],
                ['GMV口径', '近30天支付GMV，单位万元，保留1位小数'],
                ['新渠道', CHANNEL],
                ['导入批次', BATCH_ID],
            ], [22, 80])
save_wb(wb, os.path.join(ATT, '附件01_后台类目树与商品规模.xlsx'))


# =========================
# 9. 附件02：新渠道前台类目树
# =========================
def platform_tree_rows():
    rows = []
    seen_l1, seen_l2 = set(), set()
    for leaf in PLATFORM_LEAVES:
        if leaf['l1'] not in seen_l1:
            seen_l1.add(leaf['l1'])
            rows.append([P_L1_ID[leaf['l1']], leaf['l1'], 1, '', leaf['l1'], '否', '启用', '—', '', '平台一级'])
        key = (leaf['l1'], leaf['l2'])
        if key not in seen_l2:
            seen_l2.add(key)
            rows.append([P_L2_ID[key], leaf['l2'], 2, P_L1_ID[leaf['l1']], f"{leaf['l1']}>{leaf['l2']}", '否', '启用', '—', '', '平台二级'])
        rows.append([leaf['id'], leaf['name'], 3, P_L2_ID[key], leaf['path'], '是', leaf['status'], leaf['support'], q1(leaf['commission']), leaf['note'] or '平台三级叶子'])
    return rows


wb = make_wb('前台类目树')
write_table(wb['前台类目树'], f'{CHANNEL}前台类目树（渠道入驻版2026-07-01）',
            ['平台节点ID', '节点名称', '层级', '父节点ID', '完整路径', '是否叶子', '节点状态', '支持入驻', '扣点率%', '备注'],
            platform_tree_rows(), [16, 22, 8, 18, 38, 10, 10, 10, 10, 24])
ws = wb.create_sheet('叶子准入索引')
rows = [[x['id'], x['path'], x['status'], x['support'], q1(x['commission']), REQ.get(x['id'], ('平台通用必填属性', '—'))[0], REQ.get(x['id'], ('', '—'))[1]] for x in PLATFORM_LEAVES]
write_table(ws, '平台三级叶子准入索引',
            ['平台叶子ID', '完整路径', '节点状态', '支持入驻', '扣点率%', '必填属性', '必备资质'], rows, [16, 40, 10, 10, 10, 42, 24])
ws = wb.create_sheet('结构差异说明')
write_table(ws, '后台类目树与平台前台类目树结构差异',
            ['差异点', '说明', '映射影响'],
            [
                ['类目分组不同', '平台把湿巾/棉柔巾放在尿裤湿巾>护理垫巾；后台放在洗护清洁>清洁护理', 'L1/L2存在跨域映射，不得仅按名称字符串匹配'],
                ['粒度不同', '平台婴儿纸尿裤不区分日用/夜用；推车配件只有一个叶子', '产生多对一聚合和兜底叶子'],
                ['拆分不同', '后台摇铃牙胶为一个叶子，平台拆成婴儿摇铃与婴儿牙胶', '必须按产品功能属性做条件拆分'],
                ['命名词典不同', '拉拉裤/婴儿拉拉裤、吸管杯/学饮杯、新生儿提篮/婴儿提篮', '使用批准同义词，不得自由改写'],
                ['中间层不可挂载', '平台只允许三级叶子承接商品', '导入行指向L1/L2时必须隔离'],
            ], [18, 66, 52])
save_wb(wb, os.path.join(ATT, '附件02_新渠道前台类目树.xlsx'))


# =========================
# 10. 附件03：入驻批量映射草稿
# =========================
wb = make_wb('批量映射草稿')
draft_rows = [[r['row_no'], r['backend'], r['backend_path_snapshot'], r['platform'], r['platform_path_snapshot'], r['claim'], r['confidence'], r['split_attr'], r['split_value'], r['source'], r['operator'], r['remark']] for r in DRAFT_ROWS]
write_table(wb['批量映射草稿'], f'{CHANNEL}入驻批量映射草稿（{BATCH_ID}）',
            ['行号', '后台节点ID', '后台路径快照', '平台节点ID', '平台路径快照', '实施商声明关系', '实施商置信度', '拆分属性', '拆分值', '来源', '操作人', '备注'],
            draft_rows, [10, 14, 38, 14, 38, 18, 12, 12, 12, 22, 14, 30])
ws = wb.create_sheet('批次控制')
write_table(ws, '导入批次控制与回滚参数',
            ['字段', '值'],
            [
                ['校验批次', BATCH_ID],
                ['发布批次', PUBLISH_BATCH],
                ['导入模式', '先全量校验；错误行隔离；通过行进入 canonical 重建，不直接照搬实施商草稿'],
                ['事务边界', '最终映射按发布批次单事务写入；任一行写入失败则整批回滚'],
                ['隔离表', 'category_mapping_quarantine'],
                ['回滚键', 'batch_id+channel_id；新渠道回滚动作为本批逻辑删除'],
                ['回滚演练要求', '删除本批42行 committed mapping 后，渠道映射余量必须回到0'],
                ['同步窗口', '2026-07-05 18:30-19:00'],
            ], [22, 92])
ws = wb.create_sheet('字段说明')
write_table(ws, '批量映射草稿字段说明',
            ['字段', '必填', '说明'],
            [
                ['后台节点ID', '是', '必须是后台启用且在首批入驻范围内的三级叶子'],
                ['平台节点ID', '是', '必须是平台启用、支持入驻的三级叶子，不得填L1/L2'],
                ['实施商声明关系', '否', '仅作参考；最终以MR规则判定为准'],
                ['拆分属性/拆分值', '条件必填', '一对多类目必须填写并可覆盖全部拆分值'],
                ['备注', '否', '实施商说明，不能替代规则证据'],
            ], [22, 10, 82])
save_wb(wb, os.path.join(ATT, '附件03_入驻批量映射草稿.xlsx'))


# =========================
# 11. 附件04：映射规则与兜底SOP
# =========================
wb = make_wb('映射规则MR')
rules = [
    ['MR-001', '范围门禁', '仅处理后台状态=启用、首批入驻范围=Y的三级叶子；停用/非首批/不存在节点一律隔离', 'E001/E002'],
    ['MR-002', '目标门禁', '平台目标必须存在、启用、支持入驻、层级=3且是否叶子=是；L1/L2或停用节点不得承接商品', 'E003/E004/E005'],
    ['MR-003', '精确语义映射', '后台叶子商品对象与平台叶子商品对象一致时做一对一映射，置信度不得低于0.95', '—'],
    ['MR-004', '批准同义词映射', '只允许使用同义词词典V2026-07中的词条；实施商不得自由创造同义词', '—'],
    ['MR-005', '一对多条件拆分', '后台叶子覆盖多个互斥平台叶子时，必须按拆分属性生成条件映射；漏任一路由即整行隔离', 'E007'],
    ['MR-006', '多对一粒度聚合', '多个后台细粒度叶子可聚合到同一平台粗粒度叶子；必须保留后台叶子级明细，不得合并后丢行', '—'],
    ['MR-007', '未匹配兜底', '无精确/同义叶子时，只允许落入批准的同域兜底叶子；兜底目标本身仍必须是三级叶子', '—'],
    ['MR-008', '禁止跨义兜底', '配件不得兜底到主体商品叶子；无合法兜底叶子时进入人工复核，不得强行映射', 'E008'],
    ['MR-009', '重复行处理', '同一后台叶子完全重复时保留首行、后续隔离；目标冲突时全部冲突行隔离并按规则重建', 'E009/E010'],
    ['MR-010', '批量事务', '校验、隔离、重建、提交分步执行；最终映射单事务写入，任一行失败整批回滚', '—'],
    ['MR-011', '规则优先级', '目标门禁优先于语义规则；MR规则优先于实施商声明；属性/资质只影响发布状态，不改写类目语义', '—'],
    ['MR-012', '统计口径', '叶子覆盖率=有合法映射的首批叶子数/首批叶子总数；SKU覆盖率按叶子计数，一对多拆分不得重复计数', '—'],
]
write_table(wb['映射规则MR'], '类目映射规则MR-001~MR-012（唯一规则源）',
            ['规则ID', '规则名称', '规则正文', '关联错误码'], rules, [12, 18, 92, 18])
ws = wb.create_sheet('同义词词典')
syn_rows = [
    ['拉拉裤', '婴儿拉拉裤', '纸尿裤', 'V2026-07'],
    ['一段婴儿配方奶粉', '婴儿配方奶粉1段', '奶粉辅食', 'V2026-07'],
    ['二段较大婴儿配方奶粉', '较大婴儿配方奶粉2段', '奶粉辅食', 'V2026-07'],
    ['三段幼儿配方奶粉', '幼儿配方奶粉3段', '奶粉辅食', 'V2026-07'],
    ['维生素D滴剂', '维生素D', '奶粉辅食', 'V2026-07'],
    ['吸管杯', '学饮杯', '喂养用品', 'V2026-07'],
    ['奶瓶清洗剂', '奶瓶果蔬清洗剂', '洗护清洁', 'V2026-07'],
    ['新生儿提篮', '婴儿提篮', '出行装备', 'V2026-07'],
]
write_table(ws, '批准同义词词典V2026-07',
            ['后台叶子名称', '平台叶子名称', '适用域', '词典版本'], syn_rows, [28, 30, 18, 16])
ws = wb.create_sheet('兜底规则')
write_table(ws, '批准的未匹配兜底规则',
            ['后台叶子', '兜底平台叶子', '兜底依据', '是否允许'],
            [
                ['辅食喂养>喂养用品>辅食碗勺套装', '喂养用品>水杯餐具>儿童餐具', '同属儿童餐具商品对象，平台无碗勺套装叶子', '允许'],
                ['出行装备>婴儿车>婴儿车雨罩', '出行装备>婴儿推车>推车配件', '同属推车配件，平台无雨罩叶子', '允许'],
                ['出行装备>婴儿车>婴儿车蚊帐', '出行装备>婴儿推车>推车配件', '同属推车配件，平台无蚊帐叶子', '允许'],
                ['出行装备>安全座椅>安全座椅底座', '—', '平台无安全座椅配件叶子；禁止挂安全座椅本体', '不允许，人工复核'],
            ], [42, 42, 62, 18])
ws = wb.create_sheet('错误代码')
err_rows = [
    ['E001_BACKEND_NOT_FOUND', '后台节点不存在', '隔离，不写入'],
    ['E002_BACKEND_OUT_OF_SCOPE', '后台节点停用或不在首批范围', '隔离，反馈实施商移除'],
    ['E003_TARGET_NOT_FOUND', '平台节点不存在', '隔离，按MR规则重建'],
    ['E004_TARGET_NOT_LEAF', '目标不是三级叶子', '隔离，按MR规则重建'],
    ['E005_TARGET_INACTIVE', '目标停用或不支持入驻', '隔离，按当前树重建'],
    ['E007_SPLIT_INCOMPLETE', '一对多拆分不完整', '隔离，按拆分属性补齐'],
    ['E008_SEMANTIC_MISMATCH', '语义目标错误', '隔离，按MR规则重建或人工复核'],
    ['E009_DUP_CONFLICT', '同叶子目标冲突', '全部冲突行隔离'],
    ['E010_DUP_IDENTICAL', '完全重复行', '保留首行，后续隔离'],
]
write_table(ws, '批量映射错误代码与处置',
            ['错误码', '含义', '标准处置'], err_rows, [28, 42, 52])
save_wb(wb, os.path.join(ATT, '附件04_映射规则与兜底SOP.xlsx'))


# =========================
# 12. 附件05：属性与准入约束
# =========================
wb = make_wb('平台属性要求')
req_rows = [[tid, pf['path'], REQ[tid][0], REQ[tid][1], '必填属性缺失或资质缺失/过期时，类目映射可写入但商品发布暂缓'] for tid, pf in sorted(P_BY_ID.items()) if tid in REQ]
write_table(wb['平台属性要求'], '平台三级叶子属性与资质要求',
            ['平台叶子ID', '平台叶子路径', '必填属性', '必备资质', '不满足时处置'], req_rows, [16, 42, 48, 26, 52])
ws = wb.create_sheet('后台证据状态')
ev_rows = []
for leaf in IN_SCOPE:
    targets = correct_targets_for(leaf['id'])
    if not targets:
        ev_rows.append([leaf['id'], leaf['path'], '—', '—', '—', '—', '—', '人工复核', '无合法目标，先解决类目目标'])
        continue
    combined_missing, quals, statuses, expiries, target_paths = [], [], [], [], []
    for tid in sorted(targets):
        ev = evidence_for(leaf, tid)
        target_paths.append(P_BY_ID[tid]['path'])
        combined_missing += ev['missing_attrs']
        quals.append(ev['qualification'])
        statuses.append(ev['qual_status'])
        if ev['expiry']:
            expiries.append(ev['expiry'])
    ev_rows.append([leaf['id'], leaf['path'], ';'.join(target_paths), ';'.join(sorted(set(REQ[t][0] for t in targets))), ';'.join(sorted(set(combined_missing))) or '无', ';'.join(sorted(set(quals))), ';'.join(sorted(set(statuses))), ';'.join(sorted(set(expiries))) or '—', LEAF_STATE[leaf['id']]])
write_table(ws, '后台叶子属性与资质证据状态',
            ['后台叶子ID', '后台叶子路径', '目标平台叶子路径', '必填属性', '缺失属性', '资质', '资质状态', '到期日', '发布结论'], ev_rows,
            [14, 40, 48, 48, 22, 28, 16, 18, 24])
ws = wb.create_sheet('条件拆分规则')
write_table(ws, '一对多类目条件拆分规则',
            ['后台叶子ID', '后台叶子路径', '拆分属性', '拆分值', '目标平台叶子', '拆分SKU数', '拆分GMV万元', '校验'],
            [[x['backend'], B_BY_ID[x['backend']]['path'], x['attr'], x['value'], P_BY_ID[x['target']]['path'], x['sku'], q1(x['gmv']), '拆分SKU/GMV合计必须等于后台叶子合计'] for x in SPLIT_RULES],
            [14, 40, 14, 12, 42, 12, 14, 42])
ws = wb.create_sheet('准入风险说明')
write_table(ws, '准入风险与发布约束',
            ['风险项', '涉及叶子', '影响', '标准动作'],
            [
                ['属性缺口', '吸管杯：是否带重力球缺失', '1个叶子暂缓发布', '商品主数据专员在2026-07-06 18:00前补齐并回传'],
                ['资质过期', '护臀膏：化妆品备案凭证2026-06-28过期', '1个叶子暂缓发布', '类目运营专员更新备案凭证后复核'],
                ['资质缺失', '新生儿提篮：CCC认证缺失', '1个叶子暂缓发布', '平台运营向供应商取证，未取证前不开放上架'],
                ['临期提醒', '积木：CCC认证2026-07-20到期', '不阻断首批，但需15天内续证', '纳入续证看板'],
            ], [18, 50, 32, 64])
save_wb(wb, os.path.join(ATT, '附件05_类目属性与准入约束.xlsx'))


# =========================
# 13. 交付物
# =========================
wb = make_wb('口径与统计')
summary_rows = [
    ['首批后台三级叶子', len(IN_SCOPE), '附件01', '启用且scope=Y'],
    ['首批在售SKU', scope_sku, '附件01', '46个叶子中4个不入首批，42个叶子合计'],
    ['首批月均GMV万元', float(q1(scope_gmv)), '附件01', '单位万元'],
    ['草稿行数', len(DRAFT_ROWS), '附件03', '实施商批量模板'],
    ['草稿通过行', len(VALID_ROWS), '规则引擎', '通过行不直接照搬，进入canonical重建'],
    ['草稿隔离行', len(ERROR_ROWS), '规则引擎', p1(len(ERROR_ROWS), len(DRAFT_ROWS))],
    ['草稿通过覆盖叶子', len(VALID_UNIQUE), '规则引擎', p1(len(VALID_UNIQUE), len(IN_SCOPE))],
    ['草稿缺失首批叶子', len(MISSING_LEAVES), '规则引擎', '、'.join(MISSING_LEAVES)],
    ['最终有合法映射叶子', len(MAPPED_LEAVES), '最终类目映射', p1(len(MAPPED_LEAVES), len(IN_SCOPE))],
    ['最终人工复核叶子', len(MANUAL_LEAVES), '最终类目映射', '安全座椅底座'],
    ['映射SKU覆盖率', p1(mapped_sku, scope_sku), '重算', f'{mapped_sku}/{scope_sku}'],
    ['映射GMV覆盖率', p1(q1(mapped_gmv), q1(scope_gmv)), '重算', f'{q1(mapped_gmv)}/{q1(scope_gmv)}万元'],
    ['可发布叶子', len(READY_LEAVES), '附件05+最终映射', p1(len(READY_LEAVES), len(IN_SCOPE))],
    ['暂缓发布叶子', len(HOLD_LEAVES), '附件05+最终映射', '属性缺口1+资质缺口2'],
    ['可发布SKU覆盖率', p1(ready_sku, scope_sku), '重算', f'{ready_sku}/{scope_sku}'],
    ['可发布GMV覆盖率', p1(q1(ready_gmv), q1(scope_gmv)), '重算', f'{q1(ready_gmv)}/{q1(scope_gmv)}万元'],
    ['committed mapping行数', len(COMMIT_ROWS), '最终类目映射', '41个叶子中摇铃牙胶拆成2行，人工复核不提交'],
    ['覆盖平台三级叶子', len(TARGETS_USED), '最终类目映射', f'平台叶子总数{len(PLATFORM_LEAVES)}'],
]
write_table(wb['口径与统计'], '新渠道类目三层批量映射结论与统计口径',
            ['指标', '数值', '依据', '口径说明'], summary_rows, [28, 20, 26, 62])

ws = wb.create_sheet('批量行核验')
audit_rows = []
for r in DRAFT_ROWS:
    action = '纳入canonical重建输入' if r['check_status'] == '通过' else '隔离至category_mapping_quarantine；按MR规则重建或反馈实施商'
    audit_rows.append([r['row_no'], r['backend'], r['backend_path_snapshot'], r['platform'], r['platform_path_snapshot'], r['check_status'], r['error_code'] or '—', r['error_msg'], r['correct_target'] or '—', action])
write_table(ws, '实施商草稿46行逐行核验与隔离结果',
            ['行号', '后台节点ID', '后台路径快照', '平台节点ID', '平台路径快照', '核验结论', '错误码', '核验说明', '规则正确目标', '处置动作'],
            audit_rows, [10, 14, 38, 14, 38, 10, 24, 42, 28, 58])

ws = wb.create_sheet('最终类目映射')
final_rows = [[i + 1, r['backend'], r['backend_path'], r['target'] or '—', r['target_path'] or '—', REL_LABEL[r['relation']], r['rule'], r['confidence'], r['split_attr'] or '—', r['split_value'] or '—', r['sku'], q1(r['gmv']), r['state'], r['commit'], r['evidence'], r['action']] for i, r in enumerate(FINAL_ROWS)]
write_table(ws, '最终后台叶子×平台前台叶子映射（含兜底与人工复核）',
            ['序号', '后台叶子ID', '后台叶子路径', '平台叶子ID', '平台叶子路径', '映射关系', '规则', '置信度', '拆分属性', '拆分值', 'SKU数', '月均GMV万元', '发布状态', '提交批次', '判定依据', '动作'],
            final_rows, [8, 14, 40, 14, 42, 20, 14, 10, 12, 12, 10, 14, 20, 10, 52, 52])

ws = wb.create_sheet('三层路径核对')
path_rows = []
for leaf in IN_SCOPE:
    bid = leaf['id']
    rel = (MANUAL.get(bid) or CORRECT[bid])['relation']
    targets = sorted(correct_targets_for(bid))
    if targets:
        l1s = sorted({P_BY_ID[t]['l1'] for t in targets})
        l2s = sorted({P_BY_ID[t]['l2'] for t in targets})
        l3s = sorted({P_BY_ID[t]['name'] for t in targets})
        target_paths = '；'.join(P_BY_ID[t]['path'] for t in targets)
    else:
        l1s, l2s, l3s, target_paths = ['—'], ['—'], ['—'], '—'
    if rel in ('exact', 'synonym'):
        verdict = '三层语义一致'
    elif rel == 'many_to_one':
        verdict = '多对一聚合'
    elif rel == 'one_to_many':
        verdict = '条件拆分'
    elif rel == 'fallback':
        verdict = '兜底挂载'
    else:
        verdict = '人工复核'
    path_rows.append([bid, leaf['l1'], leaf['l2'], leaf['name'], '；'.join(l1s), '；'.join(l2s), '；'.join(l3s), verdict, target_paths, REL_LABEL[rel]])
write_table(ws, '后台L1/L2/L3与平台L1/L2/L3逐叶子核对',
            ['后台叶子ID', '后台L1', '后台L2', '后台L3', '平台L1', '平台L2', '平台L3', '三层核验结论', '平台完整路径', '映射关系'],
            path_rows, [14, 16, 16, 22, 18, 18, 28, 18, 52, 20])

ws = wb.create_sheet('层级关系汇总')
write_table(ws, '后台与前台L1/L2层级关系汇总（由最终叶子映射反推）',
            ['层级', '后台节点路径', '前台节点路径', '关系类型', '涉及后台叶子数', '涉及SKU数'], layer_rows, [8, 34, 34, 20, 16, 12])

ws = wb.create_sheet('未匹配与兜底队列')
fallback_rows = []
for leaf in IN_SCOPE:
    rel = (MANUAL.get(leaf['id']) or CORRECT[leaf['id']])['relation']
    if rel == 'fallback':
        target = CORRECT[leaf['id']]['target']
        fallback_rows.append(['兜底挂载', leaf['id'], leaf['path'], P_BY_ID[target]['path'], leaf['sku'], q1(leaf['gmv']), '平台无同名细叶子，批准兜底', '写入映射；前台类目运营复核配件标签', '2026-07-06 12:00'])
    elif rel == 'manual_review':
        fallback_rows.append(['人工复核', leaf['id'], leaf['path'], '—', leaf['sku'], q1(leaf['gmv']), '无合法安全座椅配件叶子；禁止误挂安全座椅', '申请平台开通配件叶子或移出首批', '2026-07-07 18:00'])
write_table(ws, '未匹配兜底与人工复核队列',
            ['类型', '后台叶子ID', '后台叶子路径', '目标/拟处理路径', 'SKU数', '月均GMV万元', '原因', '动作', 'SLA'], fallback_rows,
            [14, 14, 42, 44, 10, 14, 52, 52, 20])

ws = wb.create_sheet('错误行隔离与回滚')
err_out = []
for r in ERROR_ROWS:
    err_out.append(['隔离行', r['row_no'], r['backend'], r['platform'], r['error_code'], r['error_msg'], 'QXY-20260705-' + r['row_no'][-3:], '未写入发布批次'])
err_out += [
    ['回滚闭环', '—', '—', '—', '—', f'{PUBLISH_BATCH} committed mapping={len(COMMIT_ROWS)}行；新渠道导入前基线=0行', 'ROLLBACK-XY-20260705', '演练删除42行后余量=0，闭环通过'],
    ['事务边界', '—', '—', '—', '—', '最终映射单事务写入；任一行失败整批回滚', BATCH_ID, '15行隔离记录只进隔离表，不进正式映射表'],
]
write_table(ws, '错误行隔离、批次事务与回滚闭环',
            ['记录类型', '行号', '后台节点ID', '平台节点ID', '错误码', '说明', '隔离/回滚键', '闭环状态'], err_out,
            [12, 10, 14, 14, 24, 70, 28, 46])

ws = wb.create_sheet('属性与资质缺口')
gap_rows = []
for leaf in IN_SCOPE:
    state = LEAF_STATE[leaf['id']]
    if state == '可发布':
        if leaf['id'] == 'B-TY-002':
            ev = evidence_for(leaf, 'P-TY-102')
            gap_rows.append(['临期提醒', leaf['id'], leaf['path'], 'CCC认证2026-07-20到期', leaf['sku'], q1(leaf['gmv']), '不阻断首批；2026-07-15前续证'])
        continue
    targets = sorted(correct_targets_for(leaf['id']))
    target_text = '；'.join(P_BY_ID[t]['path'] for t in targets) if targets else '—'
    if state == '暂缓发布-属性缺口':
        desc = '缺失必填属性：是否带重力球'
        action = '按附件05责任人与SLA补齐后复核'
    elif state == '暂缓发布-资质缺口':
        ev = evidence_for(leaf, targets[0])
        desc = f"资质{ev['qual_status']}：{ev['qualification']}" + (f"（到期{ev['expiry']}）" if ev['expiry'] else '')
        action = '按附件05责任人与SLA补齐后复核'
    else:
        desc = '无合法平台叶子，先解决类目目标'
        action = '申请平台开通安全座椅配件叶子；未开通前移出首批'
    gap_rows.append([state, leaf['id'], leaf['path'] + ' → ' + target_text, desc, leaf['sku'], q1(leaf['gmv']), action])
write_table(ws, '属性/资质/类目目标缺口清单',
            ['缺口类型', '后台叶子ID', '叶子与目标路径', '缺口说明', 'SKU数', '月均GMV万元', '处置'], gap_rows,
            [22, 14, 78, 52, 10, 14, 56])

ws = wb.create_sheet('执行SOP')
sop_rows = [
    [1, '冻结输入', '锁定附件01/02树版本与附件03草稿批次，禁止实施商在校验中改文件', '类目运营专员', '2026-07-05 10:30'],
    [2, '全量校验', '按MR-001/002/009核验46行，输出31行通过、15行隔离', '商品主数据专员', '2026-07-05 11:30'],
    [3, 'canonical重建', '对7个语义/目标错误叶子、3个草稿缺失叶子按MR规则重建；安全座椅底座仅转人工复核', '类目运营专员', '2026-07-05 14:00'],
    [4, '属性和资质门禁', '确认38个可发布、3个暂缓发布；属性/资质缺口不改写类目语义', '商品主数据专员', '2026-07-05 15:00'],
    [5, '事务写入', '按发布批次写入42行committed mapping；任一行失败整批回滚', '平台运营', '2026-07-05 18:30'],
    [6, '回滚演练', '按batch_id+channel_id逻辑删除42行，余量回到0后重新写入', '平台运营', '2026-07-05 18:45'],
    [7, '同步与复核', '同步新渠道前台；抽查三层路径、兜底标签、条件拆分路由和隔离表清空条件', '类目运营专员+平台运营', '2026-07-05 19:00'],
]
write_table(ws, '新渠道入驻批量映射执行SOP',
            ['步骤', '动作', '验收标准', '责任角色', '时点'], sop_rows, [8, 20, 88, 24, 20])
save_wb(wb, os.path.join(DEL, '新渠道三层类目批量映射与兜底清单.xlsx'))


# =========================
# 14. stats.json
# =========================
ERROR_SCOPE_LEAVES = sorted({
    r['backend'] for r in ERROR_ROWS
    if r['backend'] in IN_SCOPE_ID and r['error_code'] != 'E010_DUP_IDENTICAL'
})
ERROR_SCOPE_MAPPED_LEAVES = [bid for bid in ERROR_SCOPE_LEAVES if bid not in MANUAL]

stats = {
    'tid': TID,
    'brand': '棉朵BloomBaby',
    'channel': CHANNEL,
    'asof': ASOF,
    'backend_leaf_total': len(BACKEND_LEAVES),
    'in_scope_leaf_count': len(IN_SCOPE),
    'out_scope_or_inactive_count': len(OUT_SCOPE),
    'platform_leaf_total': len(PLATFORM_LEAVES),
    'in_scope_sku_total': scope_sku,
    'in_scope_gmv_wan': float(q1(scope_gmv)),
    'draft_rows': len(DRAFT_ROWS),
    'draft_accepted_rows': len(VALID_ROWS),
    'draft_isolated_rows': len(ERROR_ROWS),
    'draft_isolated_pct': float(pct4(len(ERROR_ROWS), len(DRAFT_ROWS)).quantize(DEC1)),
    'draft_valid_unique_leaves': len(VALID_UNIQUE),
    'draft_valid_leaf_coverage_pct': float(pct4(len(VALID_UNIQUE), len(IN_SCOPE)).quantize(DEC1)),
    'draft_missing_leaves': MISSING_LEAVES,
    'draft_missing_leaf_count': len(MISSING_LEAVES),
    'error_code_count': dict(sorted(ERROR_CODE_COUNT.items())),
    'corrected_error_leaf_count': len(ERROR_SCOPE_LEAVES),
    'corrected_error_mapped_leaf_count': len(ERROR_SCOPE_MAPPED_LEAVES),
    'canonical_fill_from_missing_count': len(MISSING_LEAVES),
    'final_mapped_leaf_count': len(MAPPED_LEAVES),
    'final_manual_leaf_count': len(MANUAL_LEAVES),
    'final_leaf_coverage_pct': float(pct4(len(MAPPED_LEAVES), len(IN_SCOPE)).quantize(DEC1)),
    'mapping_relation_leaf_count': dict(REL_COUNT),
    'path_check_count': PATH_CHECK_COUNT,
    'final_mapping_output_rows': len(FINAL_ROWS),
    'committed_mapping_rows': len(COMMIT_ROWS),
    'target_platform_leaf_count': len(TARGETS_USED),
    'mapped_sku': mapped_sku,
    'mapped_sku_coverage_pct': float(pct4(mapped_sku, scope_sku).quantize(DEC1)),
    'mapped_gmv_wan': float(q1(mapped_gmv)),
    'mapped_gmv_coverage_pct': float(pct4(mapped_gmv, scope_gmv).quantize(DEC1)),
    'ready_leaf_count': len(READY_LEAVES),
    'hold_leaf_count': len(HOLD_LEAVES),
    'attribute_hold_leaf_count': len(ATTR_HOLD),
    'qualification_hold_leaf_count': len(QUAL_HOLD),
    'manual_leaf_count': len(MANUAL_LEAVES),
    'ready_sku': ready_sku,
    'ready_sku_coverage_pct': float(pct4(ready_sku, scope_sku).quantize(DEC1)),
    'hold_sku': hold_sku,
    'manual_sku': manual_sku,
    'ready_gmv_wan': float(q1(ready_gmv)),
    'ready_gmv_coverage_pct': float(pct4(ready_gmv, scope_gmv).quantize(DEC1)),
    'hold_gmv_wan': float(q1(hold_gmv)),
    'manual_gmv_wan': float(q1(manual_gmv)),
    'hold_detail': {
        'attribute': [{'id': x['id'], 'sku': x['sku'], 'gmv_wan': float(q1(x['gmv']))} for x in ATTR_HOLD],
        'qualification': [{'id': x['id'], 'sku': x['sku'], 'gmv_wan': float(q1(x['gmv']))} for x in QUAL_HOLD],
        'manual': [{'id': x['id'], 'sku': x['sku'], 'gmv_wan': float(q1(x['gmv']))} for x in MANUAL_LEAVES],
    },
    'l1_one_to_many_backend_nodes': L1_MULTI,
    'l2_one_to_many_backend_nodes': L2_MULTI,
    'publish_batch': PUBLISH_BATCH,
    'rollback_closure': {
        'pre_import_rows': 0,
        'committed_rows': len(COMMIT_ROWS),
        'rollback_delete_rows': len(COMMIT_ROWS),
        'post_rollback_rows': 0,
        'status': '演练通过',
    },
    'validation_equations': {
        'scope_sku': '+'.join(str(x['sku']) for x in IN_SCOPE) + f'={scope_sku}',
        'mapped_leaf': f'{len(VALID_UNIQUE)}个草稿通过叶子+{len(ERROR_SCOPE_MAPPED_LEAVES)}个纠错后有合法映射叶子+{len(MISSING_LEAVES)}个草稿缺失叶子={len(MAPPED_LEAVES)}个',
        'mapped_sku': f'{scope_sku}-{manual_sku}(安全座椅底座)={mapped_sku}',
        'ready_sku': f"{scope_sku}-{B_BY_ID['B-FD-007']['sku']}(吸管杯)-{B_BY_ID['B-BA-005']['sku']}(护臀膏)-{B_BY_ID['B-TR-005']['sku']}(新生儿提篮)-{manual_sku}(安全座椅底座)={ready_sku}",
        'ready_gmv': f"{q1(scope_gmv)}-{q1(B_BY_ID['B-FD-007']['gmv'])}-{q1(B_BY_ID['B-BA-005']['gmv'])}-{q1(B_BY_ID['B-TR-005']['gmv'])}-{q1(manual_gmv)}={q1(ready_gmv)}万元",
        'committed_rows': f"{len(MAPPED_LEAVES)}个有映射叶子-{REL_COUNT['one_to_many']}个一对多叶子按1行计+{len(SPLIT_RULES)}行条件拆分={len(COMMIT_ROWS)}行；人工复核{len(MANUAL_LEAVES)}行不提交",
    },
}
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))
print(json.dumps({
    'scope': f"{len(MAPPED_LEAVES)}/{len(IN_SCOPE)} leaves, {mapped_sku}/{scope_sku} SKU",
    'draft': f"{len(VALID_ROWS)} pass / {len(ERROR_ROWS)} isolated of {len(DRAFT_ROWS)}",
    'ready': f"{len(READY_LEAVES)} leaves, {ready_sku} SKU",
}, ensure_ascii=False))
