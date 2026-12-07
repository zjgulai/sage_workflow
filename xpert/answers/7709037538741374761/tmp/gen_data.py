#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037538741374761 更新商品主数据（P2 meta_hit=false）
# 场景：棉朵BloomBaby类目迁移批量更新；属性重映射、版本留痕、前后台一致性核验；关键数字均机械重算。
import json
import os
import sys
from collections import Counter, OrderedDict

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
CHANGE_ID = 'CATMIG-20260410-01'
BASE_VERSION = 'v2025.11.18'
TARGET_VERSION = 'v2026.04.10'
SNAPSHOT_ID = 'SNAP-CATMIG-20260409-2230'
FREEZE_AT = '2026-04-09 22:00'
WINDOW = '2026-04-10 01:30-04:00'
CHANNEL_DIMS = ['PDP面包屑类目', '搜索筛选索引', '频道导航/列表页', '平台类目节点映射', '类目属性组件']

CHANNELS_BY_GROUP = OrderedDict([
    ('尿裤', ['官方App', '微信小程序', '天猫旗舰店', '京东自营', '抖音旗舰店']),
    ('喂养', ['官方App', '微信小程序', '天猫旗舰店', '京东自营']),
    ('洗护洗发', ['官方App', '微信小程序', '天猫旗舰店', '抖音旗舰店']),
    ('洗护二合一', ['官方App', '微信小程序', '天猫旗舰店', '抖音旗舰店']),
    ('玩具', ['官方App', '微信小程序', '天猫旗舰店']),
    ('出行', ['官方App', '微信小程序', '京东自营']),
])

TARGETS = OrderedDict([
    ('N110201', dict(path='母婴用品>婴童尿裤>拉拉裤', transformed=4,
        required=['brand', 'product_name', 'ean13', 'size', 'pieces_per_pack', 'baby_weight_range', 'absorbency_level', 'shelf_life_months'],
        conditional=[('gender_fit', 'gendered', '营销性别不是中性时必填'), ('sensitive_skin_cert', 'sensitive', '宣称敏感肌适用时必填')],
        optional=['outer_package_material', 'waistband_type', 'print_design', 'country_of_origin', 'storage_condition'])),
    ('N130101', dict(path='母婴用品>喂养用品>学饮杯', transformed=4,
        required=['brand', 'product_name', 'ean13', 'capacity_ml', 'material', 'straw_type', 'age_range_months'],
        conditional=[('heat_resistance_c', 'heatproof_material', '材质为PPSU/PP时必填'), ('sterilization_method', 'sterilizable', '可消毒=Y时必填')],
        optional=['handle_type', 'weight_g', 'color', 'country_of_origin', 'care_instruction'])),
    ('N130102', dict(path='母婴用品>喂养用品>儿童餐具', transformed=3,
        required=['brand', 'product_name', 'ean13', 'material', 'piece_count', 'microwave_safe', 'age_range_months'],
        conditional=[('heat_resistance_c', 'microwave', '可微波=Y时必填')],
        optional=['suction_base', 'dishwasher_safe', 'weight_g', 'color', 'country_of_origin', 'care_instruction'])),
    ('N140101', dict(path='母婴用品>婴童清洁>洗发沐浴', transformed=5,
        required=['brand', 'product_name', 'ean13', 'net_content_ml', 'skin_type', 'tear_free', 'fragrance_type', 'age_range_months'],
        conditional=[('allergen_test_report', 'sensitive', '宣称敏感肌适用时必填'), ('preservative_system', 'botanical', '含植物提取物时必填')],
        optional=['ph_value', 'package_type', 'pump_type', 'country_of_origin', 'storage_condition'])),
    ('N150201', dict(path='母婴用品>婴童玩具>安抚布艺', transformed=5,
        required=['brand', 'product_name', 'ean13', 'fabric_material', 'filling_material', 'washable', 'small_parts', 'age_range_months'],
        conditional=[('sound_module', 'has_sound', '含发声功能=Y时必填'), ('battery_type', 'battery_sound', '发声模块需电池时必填')],
        optional=['size_cm', 'color', 'embroidery_type', 'country_of_origin', 'care_instruction'])),
    ('N160101', dict(path='母婴用品>出行装备>推车配件>雨罩蚊帐', transformed=3,
        required=['brand', 'product_name', 'ean13', 'compatible_model', 'accessory_type', 'material'],
        conditional=[('uv_protection', 'rain_cover', '配件类型=雨罩时必填'), ('mesh_density', 'mosquito_net', '配件类型=蚊帐时必填')],
        optional=['installation_method', 'weight_g', 'color', 'care_instruction'])),
    ('N160202', dict(path='母婴用品>出行装备>安全座椅配件>固定连接', transformed=3,
        required=['brand', 'product_name', 'ean13', 'compatible_model', 'accessory_type', 'certification_standard'],
        conditional=[('isofix_spec', 'isofix', '配件类型含ISOFIX时必填'), ('load_limit_kg', 'load_bearing', '承重=Y时必填')],
        optional=['material', 'installation_method', 'weight_g', 'warranty_months'])),
])

SOURCES = OrderedDict([
    ('尿裤', dict(prefix='BB-DP', count=140, source_id='C100301', source_path='母婴用品>纸尿裤>拉拉裤', mapping_type='一对一')),
    ('喂养', dict(prefix='BB-FD', count=94, source_id='C100502', source_path='母婴用品>喂养用品>水杯餐具', mapping_type='一对多')),
    ('洗护洗发', dict(prefix='BB-WS', count=72, source_id='C100701', source_path='母婴用品>洗护用品>洗发沐浴', mapping_type='多对一')),
    ('洗护二合一', dict(prefix='BB-WB', count=48, source_id='C100702', source_path='母婴用品>洗护用品>二合一洗护', mapping_type='多对一')),
    ('玩具', dict(prefix='BB-TY', count=64, source_id='C101101', source_path='母婴用品>玩具>布书玩偶', mapping_type='一对一')),
    ('出行', dict(prefix='BB-TR', count=62, source_id='C101301', source_path='母婴用品>出行装备>推车及座椅配件', mapping_type='一对多')),
])

ENUMS = {
    'size': {'NB', 'S', 'M', 'L', 'XL', 'XXL'}, 'absorbency_level': {'中', '高', '夜用高'},
    'material': {'PPSU', 'PP', '硅胶', '不锈钢', 'PEVA', '涤纶', '玻纤网', 'ABS', '尼龙'},
    'straw_type': {'重力球', '直饮', '吸管'}, 'microwave_safe': {'Y', 'N'}, 'skin_type': {'敏感', '中性', '干性'},
    'tear_free': {'Y', 'N'}, 'fragrance_type': {'无香', '淡香'}, 'washable': {'Y', 'N'}, 'small_parts': {'Y', 'N'},
    'accessory_type': {'雨罩', '蚊帐', 'ISOFIX连接带', 'Latch固定钩'},
    'certification_standard': {'GB 27887-2011', 'ECE R129'}, 'gender_fit': {'男婴', '女婴', '中性'},
}
INT_ATTRS = {'pieces_per_pack', 'capacity_ml', 'piece_count', 'net_content_ml', 'shelf_life_months', 'heat_resistance_c', 'mesh_density', 'load_limit_kg'}


def ean13_check_digit(base12):
    ds = [int(x) for x in base12]
    return (10 - (sum(ds[0::2]) + 3 * sum(ds[1::2])) % 10) % 10


def make_ean(seq):
    base = '69352' + f'{3100000 + seq:07d}'
    return base + str(ean13_check_digit(base))


def valid_ean(code):
    return len(code) == 13 and code.isdigit() and ean13_check_digit(code[:12]) == int(code[-1])


def corrupt_ean(code):
    return code[:12] + str((int(code[-1]) + 1) % 10)


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def write_book(folder, filename, sheets):
    wb = openpyxl.Workbook()
    for i, (name, title, headers, rows, widths) in enumerate(sheets):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = name
        fill_sheet(ws, title, headers, rows, widths)
    path = os.path.join(folder, filename)
    wb.save(path)
    print('written:', filename)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def cond_trigger(row, key):
    return {
        'gendered': row.get('marketing_gender') != '中性',
        'sensitive': row.get('sensitive_claim') == 'Y',
        'heatproof_material': row.get('material') in {'PPSU', 'PP'},
        'sterilizable': row.get('sterilizable') == 'Y',
        'microwave': row.get('microwave_safe') == 'Y',
        'botanical': row.get('contains_botanical') == 'Y',
        'has_sound': row.get('has_sound') == 'Y',
        'battery_sound': row.get('sound_module') in {'电池音乐模块', '震动发声模块'},
        'rain_cover': row.get('accessory_type') == '雨罩',
        'mosquito_net': row.get('accessory_type') == '蚊帐',
        'isofix': 'ISOFIX' in row.get('accessory_type', ''),
        'load_bearing': row.get('load_bearing') == 'Y',
    }[key]


def blank_attrs():
    keys = set()
    for t in TARGETS.values():
        keys.update(t['required'], [x[0] for x in t['conditional']], t['optional'])
    keys.update(['marketing_gender', 'sensitive_claim', 'sterilizable', 'contains_botanical', 'has_sound', 'load_bearing'])
    return {k: '' for k in keys}


rows = []
barcode_seq = 0


def add_row(group, sku, name, target_id, product_form, attrs):
    global barcode_seq
    barcode_seq += 1
    s = SOURCES[group]
    r = blank_attrs()
    r.update(attrs)
    r.update(OrderedDict([
        ('row_no', len(rows) + 1), ('sku', sku), ('brand', BRAND), ('product_name', name), ('ean13', make_ean(barcode_seq)),
        ('source_group', group), ('source_id', s['source_id']), ('source_path', s['source_path']),
        ('target_id', target_id or ''), ('target_path', TARGETS[target_id]['path'] if target_id else '待人工判定'),
        ('mapping_type', s['mapping_type']), ('product_form', product_form), ('channels', list(CHANNELS_BY_GROUP[group])),
        ('version_conflict', 'N'), ('validation_errors', []), ('primary_issue', ''), ('migration_wave', ''),
    ]))
    rows.append(r)


def sku_code(prefix, n):
    return f'{prefix}-{n:03d}'

# 尿裤：140行，一对一迁移。
for i in range(1, 141):
    size = ['NB', 'S', 'M', 'L', 'XL', 'XXL'][i % 6]
    gendered = i % 5 == 0
    sensitive = i % 7 == 0
    add_row('尿裤', sku_code('BB-DP', i), f'棉朵柔薄拉拉裤{size}码{40 + i % 4 * 4}片', 'N110201', '拉拉裤', {
        'size': size, 'pieces_per_pack': 40 + i % 4 * 4, 'baby_weight_range': {'NB': '0-5kg', 'S': '4-8kg', 'M': '6-11kg', 'L': '9-14kg', 'XL': '12-17kg', 'XXL': '15kg以上'}[size],
        'absorbency_level': ['中', '高', '夜用高'][i % 3], 'shelf_life_months': 36, 'marketing_gender': ['男婴', '女婴'][i % 2] if gendered else '中性',
        'gender_fit': ['男婴', '女婴'][i % 2] if gendered else '中性', 'sensitive_claim': 'Y' if sensitive else 'N', 'sensitive_skin_cert': f'GMPC-SEN-{i:03d}' if sensitive else '',
    })

# 喂养：55杯+37餐具+2歧义组合。
for i in range(1, 95):
    if i <= 55:
        target, form = 'N130101', '学饮杯'
        material = ['PPSU', 'PP', '硅胶'][i % 3]
        attrs = {'capacity_ml': [150, 240, 300][i % 3], 'material': material, 'straw_type': ['重力球', '直饮', '吸管'][i % 3],
                 'age_range_months': ['6-12', '12-24', '18-36'][i % 3], 'sterilizable': 'Y' if i % 2 else 'N',
                 'sterilization_method': '蒸汽消毒' if i % 2 else '', 'heat_resistance_c': 120 if material in {'PPSU', 'PP'} else ''}
    elif i <= 92:
        target, form = 'N130102', '儿童餐具'
        microwave = 'Y' if i % 2 else 'N'
        attrs = {'material': ['PP', '硅胶', '不锈钢'][i % 3], 'piece_count': [3, 5, 6][i % 3], 'microwave_safe': microwave,
                 'age_range_months': ['6-12', '12-24', '24-36'][i % 3], 'heat_resistance_c': 110 if microwave == 'Y' else ''}
    else:
        target, form = '', '杯碗组合套装'
        attrs = {'capacity_ml': 240, 'material': 'PP', 'piece_count': 5, 'age_range_months': '12-24'}
    add_row('喂养', sku_code('BB-FD', i), f'棉朵{form}{i:03d}型', target, form, attrs)

# 洗护：72洗发沐浴+48二合一，多对一合并。
for prefix, count, group, form in [('BB-WS', 72, '洗护洗发', '洗发沐浴露'), ('BB-WB', 48, '洗护二合一', '洗发沐浴二合一')]:
    for i in range(1, count + 1):
        sensitive = i % 4 == 0
        botanical = i % 3 == 0
        add_row(group, sku_code(prefix, i), f'棉朵{form}{[200, 300, 500][i % 3]}ml', 'N140101', form, {
            'net_content_ml': [200, 300, 500][i % 3], 'skin_type': ['中性', '敏感', '干性'][i % 3], 'tear_free': 'Y' if i % 2 else 'N',
            'fragrance_type': ['无香', '淡香'][i % 2], 'age_range_months': ['0-6', '6-12', '12-36'][i % 3], 'sensitive_claim': 'Y' if sensitive else 'N',
            'allergen_test_report': f'ALL-{prefix}-{i:03d}' if sensitive else '', 'contains_botanical': 'Y' if botanical else 'N',
            'preservative_system': '苯氧乙醇复配' if botanical else '',
        })

# 玩具：64行，一对一迁移。
for i in range(1, 65):
    sound = i % 4 == 0
    add_row('玩具', sku_code('BB-TY', i), f'棉朵安抚布艺玩具{i:03d}型', 'N150201', '安抚布艺', {
        'fabric_material': ['棉', '聚酯纤维'][i % 2], 'filling_material': 'PP棉', 'washable': 'Y' if i % 2 else 'N',
        'small_parts': 'N' if i % 3 else 'Y', 'age_range_months': ['0-6', '6-12', '12-36'][i % 3], 'has_sound': 'Y' if sound else 'N',
        'sound_module': '电池音乐模块' if sound else '', 'battery_type': 'LR44' if sound else '',
    })

# 出行：33推车配件+28座椅固定件+1歧义双用连接件。
for i in range(1, 63):
    if i <= 33:
        acc = '雨罩' if i % 2 else '蚊帐'
        target, form = 'N160101', acc
        attrs = {'compatible_model': ['BB-Stroll-A', 'BB-Stroll-B', 'BB-Stroll-C'][i % 3], 'accessory_type': acc,
                 'material': ['PEVA', '涤纶', '玻纤网'][i % 3], 'uv_protection': 'UPF50+' if acc == '雨罩' else '', 'mesh_density': 180 if acc == '蚊帐' else ''}
    elif i <= 61:
        acc = 'ISOFIX连接带' if i % 2 else 'Latch固定钩'
        target, form = 'N160202', '安全座椅固定件'
        attrs = {'compatible_model': ['BB-Seat-01', 'BB-Seat-02'][i % 2], 'accessory_type': acc, 'certification_standard': ['GB 27887-2011', 'ECE R129'][i % 2],
                 'isofix_spec': 'ISOFIX-II' if acc == 'ISOFIX连接带' else '', 'load_bearing': 'Y', 'load_limit_kg': 36}
    else:
        target, form = '', '推车座椅双用连接件'
        attrs = {'compatible_model': 'BB-Stroll-A/BB-Seat-01', 'accessory_type': '', 'material': '尼龙'}
    add_row('出行', sku_code('BB-TR', i), f'棉朵{form}{i:03d}型', target, form, attrs)

by_sku = {r['sku']: r for r in rows}
# 注入6个条件必填缺失、4个枚举/单位非法、2个EAN校验位错误、2条码重复、1个版本冲突；3个歧义行在生成时已无目标类目。
for prefix, nums, trigger_field, blank_field in [
    ('BB-DP', [6, 40], 'marketing_gender', 'gender_fit'), ('BB-FD', [13], 'sterilizable', 'sterilization_method'),
    ('BB-WS', [11], 'sensitive_claim', 'allergen_test_report'), ('BB-WB', [9], 'sensitive_claim', 'allergen_test_report'),
    ('BB-TY', [8], 'has_sound', 'sound_module')]:
    for n in nums:
        r = by_sku[sku_code(prefix, n)]
        if trigger_field == 'marketing_gender':
            r[trigger_field] = '男婴'
        else:
            r[trigger_field] = 'Y'
        r[blank_field] = ''
for prefix, n, field, bad in [('BB-FD', 61, 'microwave_safe', 'YES'), ('BB-WS', 21, 'tear_free', '是'),
                              ('BB-TR', 9, 'material', 'PVC plastic'), ('BB-TR', 41, 'certification_standard', 'ECE')]:
    by_sku[sku_code(prefix, n)][field] = bad
for prefix, n in [('BB-DP', 89), ('BB-TY', 28)]:
    r = by_sku[sku_code(prefix, n)]
    r['ean13'] = corrupt_ean(r['ean13'])
by_sku[sku_code('BB-WS', 32)]['ean13'] = by_sku[sku_code('BB-WS', 31)]['ean13']
by_sku[sku_code('BB-FD', 76)]['version_conflict'] = 'Y'

ISSUE_AMBIG = '一对多映射歧义待人工判定'
ISSUE_EAN = 'EAN-13校验位错误'
ISSUE_DUP = '条码跨SKU重复'
ISSUE_VERSION = '存在未关闭版本冲突'
ISSUE_MISSING = '条件必填属性缺失'
ISSUE_INVALID = '枚举/单位值非法'


def attr_error(attr, value):
    if value in ('', None):
        return 'missing'
    if attr in ENUMS and str(value) not in ENUMS[attr]:
        return 'invalid'
    if attr in INT_ATTRS and not (isinstance(value, int) and value > 0):
        return 'invalid'
    return ''


def validate_row(r):
    errs = []
    if not r['target_id']:
        errs.append(ISSUE_AMBIG)
    if not valid_ean(r['ean13']):
        errs.append(ISSUE_EAN)
    if r['version_conflict'] == 'Y':
        errs.append(ISSUE_VERSION)
    if r['target_id']:
        t = TARGETS[r['target_id']]
        for a in t['required']:
            e = attr_error(a, r.get(a))
            if e == 'missing':
                errs.append('必填属性缺失')
            elif e:
                errs.append(ISSUE_INVALID)
        for a, cond, _ in t['conditional']:
            if cond_trigger(r, cond):
                e = attr_error(a, r.get(a))
                if e == 'missing':
                    errs.append(ISSUE_MISSING)
                elif e:
                    errs.append(ISSUE_INVALID)
    return list(dict.fromkeys(errs))

for r in rows:
    r['validation_errors'] = validate_row(r)
barcode_counts = Counter(r['ean13'] for r in rows)
for r in rows:
    if barcode_counts[r['ean13']] > 1 and ISSUE_DUP not in r['validation_errors']:
        r['validation_errors'].append(ISSUE_DUP)
    r['primary_issue'] = r['validation_errors'][0] if r['validation_errors'] else ''
    r['validation_status'] = '隔离' if r['primary_issue'] else '可执行'

issue_rows = [r for r in rows if r['primary_issue']]
eligible_rows = [r for r in rows if not r['primary_issue']]
issue_counts = Counter(r['primary_issue'] for r in issue_rows)
expected_issues = {ISSUE_MISSING: 6, ISSUE_INVALID: 4, ISSUE_AMBIG: 3, ISSUE_EAN: 2, ISSUE_DUP: 2, ISSUE_VERSION: 1}
assert len(rows) == 480 and len(issue_rows) == 18 and len(eligible_rows) == 462
assert dict(issue_counts) == expected_issues, dict(issue_counts)
assert all(len(r['validation_errors']) == 1 for r in issue_rows)
assert sum(1 for r in rows if valid_ean(r['ean13'])) == 478
assert len({r['ean13'] for r in rows}) == 479

# 波次：24个金丝雀，随后180/180/78；隔离18行不更新。
quotas = {'尿裤': 6, '喂养': 5, '洗护洗发': 3, '洗护二合一': 2, '玩具': 4, '出行': 4}
canary = []
for group, quota in quotas.items():
    chosen = [r for r in eligible_rows if r['source_group'] == group and r not in canary][:quota]
    canary.extend(chosen)
for r in canary:
    r['migration_wave'] = 'W0金丝雀'
remaining = [r for r in eligible_rows if r not in canary]
for r in remaining[:180]:
    r['migration_wave'] = 'W1'
for r in remaining[180:360]:
    r['migration_wave'] = 'W2'
for r in remaining[360:]:
    r['migration_wave'] = 'W3'
for r in issue_rows:
    r['migration_wave'] = 'Q隔离'
WAVE_ORDER = ['W0金丝雀', 'W1', 'W2', 'W3', 'Q隔离']
wave_summary = []
for w in WAVE_ORDER:
    rs = [r for r in rows if r['migration_wave'] == w]
    links = sum(len(r['channels']) for r in rs)
    wave_summary.append(OrderedDict([('wave', w), ('skus', len(rs)), ('links', links), ('checks', links * len(CHANNEL_DIMS))]))
assert [(x['wave'], x['skus'], x['links'], x['checks']) for x in wave_summary] == [
    ('W0金丝雀', 24, 94, 470), ('W1', 180, 851, 4255), ('W2', 180, 685, 3425), ('W3', 78, 234, 1170), ('Q隔离', 18, 70, 350)]

source_summary = []
for group, s in SOURCES.items():
    rs = [r for r in rows if r['source_group'] == group]
    er = [r for r in rs if not r['primary_issue']]
    qr = [r for r in rs if r['primary_issue']]
    source_summary.append(OrderedDict([('group', group), ('count', len(rs)), ('eligible', len(er)), ('quarantined', len(qr)),
                                       ('links', sum(len(r['channels']) for r in rs)), ('eligible_links', sum(len(r['channels']) for r in er))]))
assert [x['count'] for x in source_summary] == [140, 94, 72, 48, 64, 62]
assert [x['eligible'] for x in source_summary] == [137, 89, 68, 47, 62, 59]
assert sum(x['links'] for x in source_summary) == 1934 and sum(x['eligible_links'] for x in source_summary) == 1864

mapping_edges = [
    ('C100301', 'N110201', '一对一', '源叶子精确更名', 140), ('C100502', 'N130101', '一对多', 'product_form=学饮杯', 55),
    ('C100502', 'N130102', '一对多', 'product_form=儿童餐具', 37), ('C100701', 'N140101', '多对一', '洗发沐浴合并', 72),
    ('C100702', 'N140101', '多对一', '二合一洗护合并', 48), ('C101101', 'N150201', '一对一', '源叶子精确更名', 64),
    ('C101301', 'N160101', '一对多', '配件类型=雨罩/蚊帐', 33), ('C101301', 'N160202', '一对多', '配件类型=安全座椅固定件', 28),
]
assert sum(x[4] for x in mapping_edges) == 477
assigned_counts = Counter(r['target_id'] for r in rows if r['target_id'])
assert dict(assigned_counts) == {'N110201': 140, 'N130101': 55, 'N130102': 37, 'N140101': 120, 'N150201': 64, 'N160101': 33, 'N160202': 28}
eligible_target_counts = Counter(r['target_id'] for r in eligible_rows)
assert dict(eligible_target_counts) == {'N110201': 137, 'N130101': 54, 'N130102': 35, 'N140101': 115, 'N150201': 62, 'N160101': 32, 'N160202': 27}
maptype_counts = Counter(r['mapping_type'] for r in rows)
assert dict(maptype_counts) == {'一对一': 204, '一对多': 156, '多对一': 120}

slot_stats = OrderedDict()
for tid, t in TARGETS.items():
    n = eligible_target_counts[tid]
    slot_stats[tid] = OrderedDict([('eligible_skus', n), ('required_slots', n * len(t['required'])),
                                   ('conditional_slots', n * len(t['conditional'])), ('optional_slots', n * len(t['optional'])),
                                   ('transformed_slots', n * t['transformed'])])
REQ_SLOTS = sum(x['required_slots'] for x in slot_stats.values())
COND_SLOTS = sum(x['conditional_slots'] for x in slot_stats.values())
OPT_SLOTS = sum(x['optional_slots'] for x in slot_stats.values())
TOTAL_SLOTS = REQ_SLOTS + COND_SLOTS + OPT_SLOTS
TRANSFORMED_SLOTS = sum(x['transformed_slots'] for x in slot_stats.values())
DIRECT_SLOTS = REQ_SLOTS + COND_SLOTS - TRANSFORMED_SLOTS
REQ_DEFS = sum(len(t['required']) for t in TARGETS.values())
COND_DEFS = sum(len(t['conditional']) for t in TARGETS.values())
OPT_DEFS = sum(len(t['optional']) for t in TARGETS.values())
ATTR_DEFS = REQ_DEFS + COND_DEFS + OPT_DEFS
assert (REQ_SLOTS, COND_SLOTS, OPT_SLOTS, TOTAL_SLOTS, TRANSFORMED_SLOTS, DIRECT_SLOTS) == (3489, 889, 2286, 6664, 1931, 2447)
assert (REQ_DEFS, COND_DEFS, OPT_DEFS, ATTR_DEFS) == (50, 13, 34, 97)

VERSION_RECORDS = len(eligible_rows)
AUDIT_EVENTS = VERSION_RECORDS * 4
TOTAL_LINKS = sum(len(r['channels']) for r in rows)
ELIGIBLE_LINKS = sum(len(r['channels']) for r in eligible_rows)
QUARANTINE_LINKS = TOTAL_LINKS - ELIGIBLE_LINKS
TOTAL_CHECKS = ELIGIBLE_LINKS * len(CHANNEL_DIMS)
CANARY_CHECKS = wave_summary[0]['checks']

# ============ 附件01 类目树迁移范围与映射 ============
def leaf_row(version, cid, path, status, note):
    p = path.split('>')
    p += [''] * (4 - len(p))
    return (version, cid, p[0], p[1], p[2], p[3], path, '是', status, note)

source_leaf_rows = [leaf_row(BASE_VERSION, s['source_id'], s['source_path'], '迁移后停用', '源叶子进入只读冻结') for s in SOURCES.values()]
target_leaf_rows = [leaf_row(TARGET_VERSION, tid, t['path'], '目标启用', '承接迁移SKU与属性模板') for tid, t in TARGETS.items()]
map_rows = [(s, SOURCES[[k for k, v in SOURCES.items() if v['source_id'] == s][0]]['source_path'], t, TARGETS[t]['path'], typ, rule, cnt) for s, t, typ, rule, cnt in mapping_edges]
scope_rows = []
for x in source_summary:
    s = SOURCES[x['group']]
    scope_rows.append(('源叶子', s['source_id'], s['source_path'], x['count'], x['eligible'], x['quarantined'], x['links'], x['eligible_links']))
for tid, t in TARGETS.items():
    q = assigned_counts[tid] - eligible_target_counts[tid]
    scope_rows.append(('目标叶子', tid, t['path'], assigned_counts[tid], eligible_target_counts[tid], q, '', ''))
scope_rows.append(('合计', '全部', '6个源叶子→7个目标叶子；另有3行歧义待判定', 480, 462, 18, TOTAL_LINKS, ELIGIBLE_LINKS))
amb_rows = [(r['sku'], r['product_name'], r['source_path'], r['product_form'], '组合/双用特征命中两个目标叶子，禁止机器猜测', '类目运营T+1人工判定') for r in rows if r['primary_issue'] == ISSUE_AMBIG]
write_book(ATT, '附件01_类目树迁移范围与映射.xlsx', [
    ('类目树版本对照', f'{BRAND}类目树{BASE_VERSION}→{TARGET_VERSION}叶子对照', ['版本', '类目ID', '一级', '二级', '三级', '四级', '完整路径', '叶子', '状态', '说明'], source_leaf_rows + target_leaf_rows, [15, 12, 14, 18, 18, 18, 52, 8, 12, 34]),
    ('映射规则', '类目映射关系：一对一/一对多/多对一', ['源类目ID', '源类目路径', '目标类目ID', '目标类目路径', '映射类型', '映射规则', '自动承接SKU数'], map_rows, [12, 44, 12, 48, 10, 34, 14]),
    ('迁移范围勾稽', '迁移范围与前后台链路勾稽', ['对象类型', '类目ID', '类目路径', '范围SKU', '可执行SKU', '隔离SKU', '发布链路', '可执行链路'], scope_rows, [10, 12, 54, 11, 11, 10, 11, 12]),
    ('歧义人工判定', '一对多歧义SKU人工判定队列', ['SKU', '商品名称', '源类目路径', '商品形态', '禁止自动迁移原因', '处置SLA'], amb_rows, [14, 28, 46, 20, 54, 24]),
])

# ============ 附件02 商品条码与迁移清单 ============
def attr_snapshot(r):
    keys = ['size', 'pieces_per_pack', 'baby_weight_range', 'capacity_ml', 'material', 'straw_type', 'piece_count', 'microwave_safe', 'net_content_ml', 'skin_type', 'tear_free', 'fragrance_type', 'fabric_material', 'filling_material', 'washable', 'small_parts', 'compatible_model', 'accessory_type', 'certification_standard', 'gender_fit', 'sterilization_method', 'allergen_test_report', 'sound_module', 'isofix_spec']
    return '；'.join(f'{k}={r.get(k)}' for k in keys if r.get(k) not in ('', None))

sku_rows = [(r['row_no'], r['sku'], r['product_name'], r['ean13'], r['source_id'], r['source_path'], r['target_id'], r['target_path'], r['mapping_type'], r['product_form'], '/'.join(r['channels']), len(r['channels']), r['version_conflict'], r['migration_wave'], r['validation_status'], r['primary_issue'], r.get('size'), r.get('pieces_per_pack'), r.get('capacity_ml'), r.get('material'), r.get('age_range_months'), r.get('net_content_ml'), r.get('compatible_model'), r.get('accessory_type'), r.get('certification_standard'), attr_snapshot(r)) for r in rows]
valid_rows = sum(1 for r in rows if valid_ean(r['ean13']))
barcode_rows = [
    ('算法', 'EAN-13前12位奇数位权重1、偶数位权重3；校验位=(10-加权和%10)%10', '附件内全部条码可由同一公式复算'),
    ('总行数', len(rows), '480个候选SKU'), ('校验位通过行', valid_rows, '478行'), ('校验位错误行', len(rows) - valid_rows, 'BB-DP-089、BB-TY-028'),
    ('跨SKU重复涉及行', sum(1 for r in rows if barcode_counts[r['ean13']] > 1), 'BB-WS-031与BB-WS-032共用同一码'),
    ('唯一条码字符串', len({r['ean13'] for r in rows}), '480行因1组重复减少为479个字符串'),
]
owner_by_issue = {ISSUE_MISSING: ('商品主数据专员', '补齐条件必填证据后重新入批', 'T+2工作日'), ISSUE_INVALID: ('类目运营专员', '按目标枚举/单位修订并重跑校验', 'T+1工作日'), ISSUE_AMBIG: ('类目运营负责人', '人工判定目标叶子并保留判定证据', 'T+1工作日'), ISSUE_EAN: ('供应商数据管理员', '核对实物条码后修正，不得批量猜测', 'T+3工作日'), ISSUE_DUP: ('商品主数据负责人', '冻结两个SKU并逐件核码', 'T+3工作日'), ISSUE_VERSION: ('数据治理专员', '关闭或合并未审批版本后重试', 'T+1工作日')}
err_rows = [(r['sku'], r['product_name'], r['source_path'], r['target_path'], r['primary_issue'], owner_by_issue[r['primary_issue']][0], owner_by_issue[r['primary_issue']][1], owner_by_issue[r['primary_issue']][2]) for r in issue_rows]
wave_rows = [(x['wave'], x['skus'], x['links'], x['checks'], '生产更新' if x['wave'] != 'Q隔离' else '不更新，保持旧版本') for x in wave_summary]
channel_rows = [(x['group'], SOURCES[x['group']]['source_path'], '/'.join(CHANNELS_BY_GROUP[x['group']]), x['count'], x['eligible'], x['links'], x['eligible_links']) for x in source_summary]
write_book(ATT, '附件02_商品条码与迁移清单.xlsx', [
    ('SKU迁移清单', '480个候选SKU迁移清单与门禁结果', ['行号', 'SKU', '商品名称', 'EAN-13', '源类目ID', '源类目路径', '目标类目ID', '目标类目路径', '映射类型', '商品形态', '销售渠道', '渠道数', '版本冲突', '迁移波次', '校验结果', '隔离原因', '尺码', '片数', '容量ml', '材质', '月龄', '净含量ml', '兼容型号', '配件类型', '认证标准', '关键属性快照'], sku_rows, [8, 14, 30, 16, 11, 42, 11, 46, 10, 18, 44, 8, 9, 12, 10, 24, 8, 8, 9, 12, 10, 10, 22, 16, 18, 90]),
    ('条码校验', 'EAN-13校验位算法与异常汇总', ['项目', '数值/规则', '说明'], barcode_rows, [18, 72, 70]),
    ('错误行隔离', '18行错误隔离与补救责任', ['SKU', '商品名称', '源类目路径', '目标类目路径', '隔离原因', '责任角色', '补救动作', 'SLA'], err_rows, [14, 28, 44, 46, 26, 18, 48, 14]),
    ('迁移波次', '迁移波次、链路与核验量', ['波次', 'SKU数', 'SKU-渠道链路', '五项核验检查数', '处置'], wave_rows, [14, 10, 15, 16, 28]),
    ('渠道发布链路', '源类目渠道发布链路勾稽', ['源组', '源类目路径', '渠道集合', '范围SKU', '可执行SKU', '范围链路', '可执行链路'], channel_rows, [12, 46, 56, 10, 11, 10, 12]),
])

# ============ 附件03 属性模板与重映射规则 ============
source_map = {'brand': 'brand直拷', 'product_name': 'product_name直拷', 'ean13': 'ean13直拷+校验位', 'size': 'spec_size枚举重映射', 'pieces_per_pack': 'pieces整数化', 'baby_weight_range': 'weight_range单位规范化', 'absorbency_level': 'absorbency枚举重映射', 'shelf_life_months': 'shelf_life整数化', 'capacity_ml': 'capacity单位转ml', 'material': 'material/cup_material枚举合并', 'straw_type': 'straw枚举重映射', 'age_range_months': 'age月龄规范化', 'piece_count': 'pieces_in_set整数化', 'microwave_safe': 'microwave转Y/N', 'net_content_ml': 'volume单位转ml', 'skin_type': 'skin枚举重映射', 'tear_free': 'tearfree转Y/N', 'fragrance_type': 'fragrance枚举重映射', 'fabric_material': 'fabric枚举重映射', 'filling_material': 'filling直拷', 'washable': 'wash转Y/N', 'small_parts': 'smallpart转Y/N', 'compatible_model': 'fit_model型号标准化', 'accessory_type': 'accessory_kind派生受控枚举', 'certification_standard': 'cert认证枚举'}
template_rows = []
for tid, t in TARGETS.items():
    for reqtype, attrs in [('必填', t['required']), ('条件必填', [x[0] for x in t['conditional']]), ('选填', t['optional'])]:
        conds = {a: (c, d) for a, c, d in t['conditional']}
        for a in attrs:
            cond = conds.get(a, ('', ''))[1] if a in conds else ''
            rule = '枚举=' + '/'.join(sorted(ENUMS[a])) if a in ENUMS else ('正整数' if a in INT_ATTRS else '非空文本')
            template_rows.append((tid, t['path'], a, reqtype, cond, rule, source_map.get(a, '同名直拷或选填补充')))
remap_rules = [
    ('AR-01', 'brand', 'brand', '直拷', '品牌字段不得改写'), ('AR-02', 'product_name', 'product_name', '直拷', '保留原名，不在迁移中营销改写'),
    ('AR-03', 'ean13', 'ean13', '直拷+校验', '先算校验位再迁移'), ('AR-04', 'spec_size', 'size', '枚举重映射', 'NB/S/M/L/XL/XXL'),
    ('AR-05', 'pieces', 'pieces_per_pack', '整数化', '去除“片”单位'), ('AR-06', 'weight_range', 'baby_weight_range', '单位规范化', '统一kg区间'),
    ('AR-07', 'absorbency', 'absorbency_level', '枚举重映射', '中/高/夜用高'), ('AR-08', 'capacity', 'capacity_ml', '单位转换', 'L×1000；ml去单位'),
    ('AR-09', 'cup_material', 'material', '枚举合并', 'PPSU/PP/硅胶/不锈钢'), ('AR-10', 'straw', 'straw_type', '枚举重映射', '重力球/直饮/吸管'),
    ('AR-11', 'age', 'age_range_months', '月龄规范化', '统一为数字区间'), ('AR-12', 'tableware_material', 'material', '枚举合并', '餐具材质同一目标字典'),
    ('AR-13', 'pieces_in_set', 'piece_count', '整数化', '去除“件”单位'), ('AR-14', 'microwave', 'microwave_safe', 'Y/N规范化', '只接受Y/N'),
    ('AR-15', 'volume', 'net_content_ml', '单位转换', 'L×1000；ml去单位'), ('AR-16', 'skin', 'skin_type', '枚举重映射', '敏感/中性/干性'),
    ('AR-17', 'tearfree', 'tear_free', 'Y/N规范化', '中文“是”不得入库'), ('AR-18', 'fragrance', 'fragrance_type', '枚举重映射', '无香/淡香'),
    ('AR-19', 'fabric', 'fabric_material', '枚举重映射', '面料受控字典'), ('AR-20', 'filling', 'filling_material', '直拷', '填充物文本白名单'),
    ('AR-21', 'wash', 'washable', 'Y/N规范化', '只接受Y/N'), ('AR-22', 'smallpart', 'small_parts', 'Y/N规范化', '只接受Y/N'),
    ('AR-23', 'fit_model', 'compatible_model', '型号标准化', '去空格、统一大小写'), ('AR-24', 'accessory_kind', 'accessory_type', '派生受控枚举', '禁止自由文本'),
    ('AR-25', 'cert', 'certification_standard', '认证枚举', 'GB 27887-2011/ECE R129'),
]
cond_rows = [(tid, TARGETS[tid]['path'], a, desc, c) for tid, t in TARGETS.items() for a, c, desc in t['conditional']]
slot_rows = [(tid, TARGETS[tid]['path'], x['eligible_skus'], x['required_slots'], x['conditional_slots'], x['optional_slots'], x['required_slots'] + x['conditional_slots'] + x['optional_slots'], x['transformed_slots']) for tid, x in slot_stats.items()]
slot_rows.append(('合计', '7个目标叶子', len(eligible_rows), REQ_SLOTS, COND_SLOTS, OPT_SLOTS, TOTAL_SLOTS, TRANSFORMED_SLOTS))
write_book(ATT, '附件03_属性模板与重映射规则.xlsx', [
    ('目标属性模板', f'7个目标叶子{ATTR_DEFS}条属性定义', ['目标类目ID', '目标类目路径', '属性名', '要求', '触发条件', '校验规则', '来源/重映射'], template_rows, [12, 48, 24, 10, 38, 30, 38]),
    ('属性重映射规则', '25条源到目标属性重映射规则', ['规则ID', '源字段', '目标字段', '转换类型', '规则说明'], remap_rules, [10, 22, 24, 16, 58]),
    ('条件必填矩阵', '13条条件必填触发矩阵', ['目标类目ID', '目标类目路径', '属性名', '触发条件', '条件键'], cond_rows, [12, 48, 24, 48, 20]),
    ('校验规则', '枚举、单位与必填校验规则', ['规则类型', '规则', '失败处置'], [('枚举', '仅接受目标模板受控枚举；中文是非、YES等不得入库', '错误行隔离'), ('单位', '容量/净含量统一ml；月龄统一数字月；重量区间统一kg', '自动转换，失败隔离'), ('必填', '必填与已触发条件必填均不能为空', '错误行隔离'), ('条码', 'EAN-13校验位必须通过且不得跨SKU重复', '错误行隔离')], [16, 80, 28]),
    ('属性槽位测算', '462个可执行SKU目标属性槽位测算', ['目标类目ID', '目标类目路径', '可执行SKU', '必填槽位', '条件必填槽位', '选填槽位', '总槽位', '转换槽位'], slot_rows, [12, 48, 11, 11, 14, 11, 10, 11]),
])

# ============ 附件04 版本留痕审批与生效窗口 ============
version_rows = [
    ('版本基线', BASE_VERSION, '480行迁移前只读快照；含18个隔离行'), ('目标版本', TARGET_VERSION, '462个可执行SKU生成新版本；18行保持旧版本'),
    ('快照', SNAPSHOT_ID, f'{FREEZE_AT}冻结后生成，覆盖480行前镜像'), ('审计事件', AUDIT_EVENTS, '462×4类事件=类目迁移/属性重写/版本发布/前台核验'),
    ('留痕字段', 'before/after类目ID与路径、属性diff哈希、操作者、审批单、生效时间、回滚指针', '禁止原地覆盖'), ('隔离行', 18, '不生成目标版本，不产生半成品属性'),
]
approval_rows = [
    (1, '类目运营负责人', '映射规则与歧义清单', '2026-04-09 15:00', '已批准'), (2, '商品主数据负责人', '属性模板与6,602槽位校验', '2026-04-09 15:30', '已批准'),
    (3, '合规专员', '月龄/认证/敏感肌等合规属性', '2026-04-09 16:00', '已批准'), (4, '电商运营负责人', '五个前台渠道影响与搜索索引', '2026-04-09 16:30', '已批准'),
    (5, '数据治理专员', '版本冲突、快照与回滚指针', '2026-04-09 17:00', '已批准'), (6, 'IT发布负责人', '冻结、窗口、发布与监控', '2026-04-09 17:40', '已批准'),
]
timeline_rows = [
    ('T-1 18:00', '2026-04-09 18:00', '审批链关闭；之后禁止新增映射规则'), ('冻结', FREEZE_AT, '源类目与目标属性进入只读冻结'),
    ('快照', '2026-04-09 22:30', '生成480行前镜像快照'), ('W0', '2026-04-10 01:30-01:50', '24个金丝雀SKU更新'),
    ('W0核验', '2026-04-10 01:50-02:10', '94条链路×5维=470项检查'), ('W1', '2026-04-10 02:10-02:35', '180个SKU更新'),
    ('W2', '2026-04-10 02:35-03:00', '180个SKU更新'), ('W3', '2026-04-10 03:00-03:20', '78个SKU更新'),
    ('全量核验', '2026-04-10 03:20-03:50', '1,864条链路×5维=9,320项检查'), ('解冻关闭', '2026-04-10 04:00', '验收通过后解冻；未过触发回滚'),
]
rollback_rows = [
    ('快照粒度', 'SKU级行前镜像+属性diff', '480行迁移前快照'), ('回滚单位', '波次或单SKU', '禁止整库盲回滚'), ('RTO', '≤20分钟', '演练实际18分钟'),
    ('RPO', '0', '回滚指针指向冻结快照'), ('回滚后核验', '恢复链路×5维全量重跑', '金丝雀演练470/470通过'), ('闭环证据', '回滚工单、恢复版本号、核验报告、根因CAPA', '缺一不可'),
]
write_book(ATT, '附件04_版本留痕审批与生效窗口.xlsx', [
    ('版本留痕模型', '主数据版本留痕模型', ['对象', '取值', '说明'], version_rows, [18, 76, 70]),
    ('审批链', '六节点审批链', ['序号', '审批角色', '审批对象', '截止时间', '状态'], approval_rows, [8, 22, 58, 22, 10]),
    ('生效窗口', f'生产生效窗口{WINDOW}', ['节点', '时间', '动作'], timeline_rows, [16, 28, 82]),
    ('波次发布计划', '按波次发布与核验量', ['波次', 'SKU数', 'SKU-渠道链路', '五项核验检查数', '处置'], wave_rows, [14, 10, 15, 16, 28]),
    ('快照与回滚', '快照、回滚与闭环规则', ['项目', '规则', '证据/口径'], rollback_rows, [18, 62, 62]),
])

# ============ 附件05 前后台核验与错误隔离 ============
dim_rows = [(i + 1, d, desc) for i, (d, desc) in enumerate([
    ('PDP面包屑类目', '商品详情页后台类目ID、路径与面包屑完全一致'), ('搜索筛选索引', '搜索索引类目字段、筛选聚合与目标叶子一致'),
    ('频道导航/列表页', '频道导航挂载、列表页排序与类目 visibility 一致'), ('平台类目节点映射', '天猫/京东/抖音等平台外部节点映射到正确目标叶子'),
    ('类目属性组件', '目标必填/条件必填属性格式在前台正确渲染')])]
rehearsal_rows = [
    ('演练范围', '24个金丝雀SKU', '尿裤6/喂养5/洗护5/玩具4/出行4'), ('演练链路', '94条SKU-渠道链路', '94×5维=470项检查'),
    ('首轮结果', '465/470通过', '1条抖音链路搜索索引滞后造成5项失败'), ('修复', '重建索引8分钟', '不修改主数据'), ('最终结果', '470/470通过', '恢复演练同口径通过'),
]
prod_rows = [(x['wave'], x['skus'], x['links'], x['checks'], '失败后最多重试2次；仍失败即暂停下一波') for x in wave_summary if x['wave'] != 'Q隔离']
prod_rows.append(('合计', len(eligible_rows), ELIGIBLE_LINKS, TOTAL_CHECKS, '目标=100%一致；任何P0不一致立即暂停'))
err_catalog = [(k, expected_issues[k], owner_by_issue[k][0], owner_by_issue[k][1], owner_by_issue[k][2]) for k in [ISSUE_AMBIG, ISSUE_MISSING, ISSUE_INVALID, ISSUE_EAN, ISSUE_DUP, ISSUE_VERSION]]
rollback_trigger_rows = [
    ('P0触发', '任一SKU详情页错类目且影响购买合规，或目标属性错误渲染为误导信息', '立即停止下一波并回滚当前波'),
    ('比例触发', '重试2次后一致率<99.5%', '暂停发布，回滚未完成波次'), ('时间触发', 'W0核验超过20分钟未达标', '不得进入W1'),
    ('闭环要求', '回滚后版本号、快照指针、核验报告、根因CAPA四项齐备', '缺一项不得关闭工单'),
]
write_book(ATT, '附件05_前后台核验与错误隔离.xlsx', [
    ('核验维度', '前后台一致性五项核验维度', ['序号', '维度', '核验口径'], dim_rows, [8, 24, 92]),
    ('演练样本与结果', '金丝雀演练与一致性修复证据', ['项目', '结果', '说明'], rehearsal_rows, [18, 42, 76]),
    ('生产核验计划', '生产全量自动核验计划', ['波次', 'SKU数', 'SKU-渠道链路', '五项核验检查数', '失败策略'], prod_rows, [14, 10, 15, 16, 58]),
    ('错误目录与SLA', '六类错误行隔离目录', ['错误类型', '行数', '责任角色', '补救动作', 'SLA'], err_catalog, [28, 8, 20, 52, 14]),
    ('回滚触发闭环', '回滚触发器与闭环验收', ['触发类型', '阈值/条件', '动作'], rollback_trigger_rows, [16, 76, 62]),
])

# ============ 交付物：类目迁移批量更新全案 ============
def kv(rows):
    return rows

overview = [
    ('任务', f'{CHANGE_ID}：{BASE_VERSION}→{TARGET_VERSION}类目迁移批量更新。'),
    ('范围', f'480个候选SKU；462个可执行，18个隔离；6个源叶子→7个目标叶子，5组映射、8条有向映射边。'),
    ('映射结构', '一对一204个SKU、一对多156个SKU、多对一120个SKU；477个自动承接，3个歧义禁止机器猜测。'),
    ('属性治理', f'7个目标模板{ATTR_DEFS}条属性定义；可执行SKU校验{TOTAL_SLOTS:,}个槽位=必填{REQ_SLOTS:,}+条件必填{COND_SLOTS:,}+选填{OPT_SLOTS:,}；{TRANSFORMED_SLOTS:,}个槽位需单位/枚举/派生转换，{DIRECT_SLOTS:,}个为直拷或改名。'),
    ('版本留痕', f'{VERSION_RECORDS}个SKU生成{TARGET_VERSION}；480行冻结快照{SNAPSHOT_ID}；审计事件{AUDIT_EVENTS}条；18个隔离行保持旧版本。'),
    ('发布计划', f'{WINDOW}；W0/W1/W2/W3=24/180/180/78个SKU。'),
    ('一致性核验', f'生产自动核验{ELIGIBLE_LINKS:,}条SKU-渠道链路×5维={TOTAL_CHECKS:,}项；金丝雀94条链路470项。'),
    ('回滚闭环', 'RTO≤20分钟、RPO=0；演练18分钟完成，470/470项恢复核验通过。'),
]
map_decision_rows = [(s, t, typ, rule, cnt, '自动执行' if cnt else '人工') for s, t, typ, rule, cnt in mapping_edges]
map_decision_rows.append(('C100502/C101301', '待人工判定', '一对多', '组合/双用特征命中两个叶子', 3, '隔离，不得猜测'))
attr_plan_rows = [
    ('模板覆盖', f'7个目标叶子；{ATTR_DEFS}条属性定义={REQ_DEFS}必填+{COND_DEFS}条件必填+{OPT_DEFS}选填'),
    ('重映射规则', '25条规则；直拷保留brand/product_name/ean13，单位统一ml/kg/月，枚举全部受控'),
    ('槽位勾稽', f'{TOTAL_SLOTS:,}={REQ_SLOTS:,}+{COND_SLOTS:,}+{OPT_SLOTS:,}'),
    ('转换勾稽', f'必填+条件必填{REQ_SLOTS + COND_SLOTS:,}={TRANSFORMED_SLOTS:,}个转换+{DIRECT_SLOTS:,}个直拷/改名'),
    ('质量门禁', '条件必填缺失、枚举/单位非法、EAN校验位错误、重复条码、版本冲突、映射歧义全部隔离'),
]
version_plan_rows = [
    ('留痕粒度', 'SKU级版本记录；before/after类目、属性diff哈希、审批单、生效时间、回滚指针'),
    ('版本数量', f'{VERSION_RECORDS}个新版本；18个隔离行不产生目标版本'),
    ('审计事件', f'{AUDIT_EVENTS}条=462×4类'),
    ('审批链', '类目运营→主数据→合规→电商运营→数据治理→IT发布，6节点全部批准后才冻结'),
    ('快照', f'{SNAPSHOT_ID}覆盖480行前镜像'),
]
window_rows = timeline_rows
verify_rows = prod_rows + [('金丝雀演练', 24, 94, CANARY_CHECKS, '首轮465/470；索引重建8分钟后470/470')]
quarantine_rows = err_catalog
rollback_plan_rows = rollback_trigger_rows + [('演练结果', '24个SKU快照恢复18分钟，94条链路470项核验全部通过', '满足RTO≤20分钟、RPO=0')]
kpi_rows = [
    ('KPI-01范围勾稽', '480=462+18；1,934=1,864+70', '必须100%闭合'), ('KPI-02映射准确', '自动承接477行；歧义3行隔离', '不得机器猜测'),
    ('KPI-03属性门禁', f'{TOTAL_CHECKS:,}项前台检查外，{TOTAL_SLOTS:,}个属性槽位完成模板校验', '必填/条件必填失败=0才入批'),
    ('KPI-04版本留痕', f'{VERSION_RECORDS}/{VERSION_RECORDS}新版本含回滚指针', '100%'), ('KPI-05一致性', f'{TOTAL_CHECKS:,}/{TOTAL_CHECKS:,}项通过', '低于99.5%触发暂停'),
    ('KPI-06回滚 readiness', 'RTO≤20分钟、RPO=0', '演练18分钟'), ('KPI-07隔离闭环', '18行在T+1~T+3工作日内补救或明确延期', '不得静默滞留'),
    ('KPI-08审批完备', '6/6节点批准后发布', '缺任一节点的版本不得生效'),
]
write_book(DEL, '类目迁移批量更新全案.xlsx', [
    ('迁移总览', f'{BRAND}类目迁移批量更新全案（{CHANGE_ID}）', ['项目', '结论'], overview, [18, 130]),
    ('类目映射决策', '类目映射决策与边界', ['源类目ID', '目标类目ID', '映射类型', '规则', 'SKU数', '处置'], map_decision_rows, [18, 18, 12, 48, 10, 26]),
    ('属性重映射方案', '属性模板与重映射执行方案', ['主题', '方案'], attr_plan_rows, [18, 130]),
    ('版本留痕与审批', '版本留痕、审批链与审计事件', ['主题', '方案'], version_plan_rows, [18, 130]),
    ('波次与生效窗口', '冻结、波次发布与生效窗口', ['节点', '时间', '动作'], window_rows, [16, 28, 90]),
    ('前后台一致性核验', '前后台一致性核验矩阵', ['波次', 'SKU数', 'SKU-渠道链路', '五项核验检查数', '失败策略/结果'], verify_rows, [16, 10, 15, 16, 78]),
    ('错误隔离与补救', '错误行隔离、责任与SLA', ['错误类型', '行数', '责任角色', '补救动作', 'SLA'], quarantine_rows, [28, 8, 20, 56, 14]),
    ('回滚闭环', '回滚触发、恢复与闭环证据', ['触发类型', '阈值/条件', '动作'], rollback_plan_rows, [16, 82, 68]),
    ('KPI与验收', '迁移KPI与验收门槛', ['KPI', '口径', '门槛/结果'], kpi_rows, [24, 88, 44]),
])

# ============ stats.json ============
stats = OrderedDict([
    ('change_id', CHANGE_ID), ('brand', BRAND), ('base_version', BASE_VERSION), ('target_version', TARGET_VERSION), ('snapshot_id', SNAPSHOT_ID),
    ('scope', OrderedDict([('candidate_skus', len(rows)), ('eligible_skus', len(eligible_rows)), ('quarantined_skus', len(issue_rows)),
                           ('eligible_pct', pct1(len(eligible_rows), len(rows))), ('quarantine_pct', pct1(len(issue_rows), len(rows))),
                           ('source_leaf_count', len(SOURCES)), ('target_leaf_count', len(TARGETS)), ('mapping_groups', 5), ('directed_mapping_edges', len(mapping_edges)),
                           ('auto_assigned_skus', sum(x[4] for x in mapping_edges)), ('ambiguous_skus', issue_counts[ISSUE_AMBIG])])),
    ('mapping_type_skus', dict(maptype_counts)),
    ('target_counts', OrderedDict([('assigned', dict(assigned_counts)), ('eligible', dict(eligible_target_counts))])),
    ('quarantine', OrderedDict([('total', len(issue_rows)), ('by_reason', dict(issue_counts)), ('links', QUARANTINE_LINKS)])),
    ('barcode', OrderedDict([('algorithm', 'EAN-13前12位奇数位权重1、偶数位权重3；校验位=(10-加权和%10)%10'),
                             ('rows', len(rows)), ('checkdigit_valid_rows', valid_rows), ('checkdigit_invalid_rows', len(rows) - valid_rows),
                             ('duplicate_involved_rows', sum(1 for r in rows if barcode_counts[r['ean13']] > 1)), ('unique_barcode_strings', len({r['ean13'] for r in rows}))])),
    ('channels', OrderedDict([('dimension_count', len(CHANNEL_DIMS)), ('total_links', TOTAL_LINKS), ('eligible_links', ELIGIBLE_LINKS),
                              ('quarantined_links', QUARANTINE_LINKS), ('total_checks', TOTAL_CHECKS), ('canary_links', wave_summary[0]['links']), ('canary_checks', CANARY_CHECKS)])),
    ('waves', wave_summary),
    ('attributes', OrderedDict([('target_templates', len(TARGETS)), ('attribute_definitions', ATTR_DEFS), ('required_definitions', REQ_DEFS),
                                ('conditional_definitions', COND_DEFS), ('optional_definitions', OPT_DEFS), ('required_slots', REQ_SLOTS),
                                ('conditional_slots', COND_SLOTS), ('optional_slots', OPT_SLOTS), ('total_slots', TOTAL_SLOTS),
                                ('transformed_slots', TRANSFORMED_SLOTS), ('direct_or_rename_slots', DIRECT_SLOTS), ('remap_rules', len(remap_rules))])),
    ('versioning', OrderedDict([('new_version_records', VERSION_RECORDS), ('baseline_snapshot_rows', len(rows)), ('audit_events', AUDIT_EVENTS),
                                 ('audit_event_formula', '462×4=1848'), ('approval_nodes', 6), ('rto_minutes_max', 20), ('rehearsal_restore_minutes', 18), ('rpo', 0)])),
    ('rehearsal', OrderedDict([('canary_skus', 24), ('canary_links', 94), ('checks', 470), ('first_pass_passed', 465),
                               ('final_passed', 470), ('reindex_minutes', 8)])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; scope 480=462+18; links 1934=1864+70; checks', TOTAL_CHECKS)
