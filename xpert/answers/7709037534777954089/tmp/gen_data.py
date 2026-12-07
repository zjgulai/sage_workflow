#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037534777954089 创建商品主数据（P2 meta_hit=false）
# 场景：棉朵BloomBaby夏季上新批量导入建品；模板校验、错误行隔离、部分成功、回滚与幂等重放闭环。
import hashlib
import json
import os
import sys
from collections import Counter, OrderedDict
from datetime import datetime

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
BATCH_ID = 'IMP-20260407-NEW02'
BASE_DATE = '2026-04-07'
TEMPLATE_VERSION = 'V2026.04'
ONLINE_EFFECTIVE = '2026-04-10 02:00'
POS_EFFECTIVE = '2026-04-12 10:00'
SNAPSHOT_TIME = '2026-04-07 09:30'
CONFLICT_EAN = '6974100000984'
CONFLICT_SKU = 'TY-MAN-0199'
MASTER_CONFLICT_EAN = '6973001180085'
MASTER_CONFLICT_SKU = 'FD-OLD-118'
ONLINE_CHANNELS = ['天猫旗舰店', '京东自营', '抖音旗舰店', '微信小程序']
POS_CHANNEL = '门店POS'


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def ean13(base12):
    assert len(base12) == 12 and base12.isdigit()
    weighted = sum(int(d) * (1 if i % 2 == 0 else 3) for i, d in enumerate(base12))
    return base12 + str((10 - weighted % 10) % 10)


def ean_ok(code):
    return len(code) == 13 and code.isdigit() and ean13(code[:12]) == code


def weighted_sum12(base12):
    return sum(int(d) * (1 if i % 2 == 0 else 3) for i, d in enumerate(base12))


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 125])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 类目树、渠道映射与属性模板 ============
LEAFS = OrderedDict([
    ('C-DP-PANTS', {'group': '婴儿拉拉裤', 'path': '商品>尿裤湿巾>婴儿拉拉裤', 'parent': 'C-DP'}),
    ('C-MF-INF', {'group': '婴幼儿配方奶粉', 'path': '商品>奶粉>婴幼儿配方奶粉', 'parent': 'C-MF'}),
    ('C-BF-CEREAL', {'group': '婴幼儿辅食', 'path': '商品>辅食>婴幼儿谷物辅食', 'parent': 'C-BF'}),
    ('C-BF-PUREE', {'group': '婴幼儿辅食', 'path': '商品>辅食>婴幼儿果泥', 'parent': 'C-BF'}),
    ('C-BW-BATH', {'group': '婴童洗发沐浴', 'path': '商品>婴童洗护>洗发沐浴', 'parent': 'C-BW'}),
    ('C-TY-TEETH', {'group': '牙胶摇铃', 'path': '商品>玩具>牙胶摇铃', 'parent': 'C-TY'}),
    ('C-TR-SEAT', {'group': '儿童安全座椅', 'path': '商品>出行装备>儿童安全座椅', 'parent': 'C-TR'}),
])
GROUPS = OrderedDict([
    ('DP', {'group': '婴儿拉拉裤', 'count': 24, 'prefix': 'DP-N', 'leafs': ['C-DP-PANTS']}),
    ('FM', {'group': '婴幼儿配方奶粉', 'count': 20, 'prefix': 'FM-S', 'leafs': ['C-MF-INF']}),
    ('FD', {'group': '婴幼儿辅食', 'count': 22, 'prefix': 'FD-B', 'leafs': ['C-BF-CEREAL', 'C-BF-PUREE']}),
    ('WC', {'group': '婴童洗发沐浴', 'count': 18, 'prefix': 'WC-B', 'leafs': ['C-BW-BATH']}),
    ('TY', {'group': '牙胶摇铃', 'count': 22, 'prefix': 'TY-R', 'leafs': ['C-TY-TEETH']}),
    ('TR', {'group': '儿童安全座椅', 'count': 14, 'prefix': 'TR-S', 'leafs': ['C-TR-SEAT']}),
])
CHANNELS_BY_LEAF = {
    'C-DP-PANTS': ONLINE_CHANNELS + [POS_CHANNEL],
    'C-MF-INF': ['天猫旗舰店', '京东自营', '微信小程序', POS_CHANNEL],
    'C-BF-CEREAL': ONLINE_CHANNELS + [POS_CHANNEL],
    'C-BF-PUREE': ONLINE_CHANNELS + [POS_CHANNEL],
    'C-BW-BATH': ONLINE_CHANNELS + [POS_CHANNEL],
    'C-TY-TEETH': ONLINE_CHANNELS + [POS_CHANNEL],
    'C-TR-SEAT': ['天猫旗舰店', '京东自营', POS_CHANNEL],
}
SCHEMAS = {
    'C-DP-PANTS': {
        'required': ['尺码', '适用体重', '片数', '吸收量ml'],
        'optional': ['芯体类型', '尿显', '尿显类型'],
        'conditional': [('尿显', 'Y', '尿显类型', '尿显=Y时必须填写尿显类型')],
    },
    'C-MF-INF': {
        'required': ['段位', '适用月龄', '净含量g', '乳基类型', '配方注册号'],
        'optional': ['DHA含量mg/100g', '特殊配方'],
        'conditional': [('特殊配方', 'Y', '特殊医学用途注册号', '特殊配方=Y时必须填写特殊医学用途注册号')],
    },
    'C-BF-CEREAL': {
        'required': ['月龄段', '配料表', '过敏原', '净含量g', '执行标准'],
        'optional': ['铁含量mg/100g', '含麸质', '麸质提示'],
        'conditional': [('含麸质', 'Y', '麸质提示', '含麸质=Y时必须填写麸质提示')],
    },
    'C-BF-PUREE': {
        'required': ['月龄段', '配料表', '过敏原', '净含量g'],
        'optional': ['果肉含量%', '包装形式'],
        'conditional': [],
    },
    'C-BW-BATH': {
        'required': ['适用年龄', '净含量ml', '备案编号', '儿童化妆品标志', '全成分表'],
        'optional': ['宣称防晒', '防晒指数'],
        'conditional': [('宣称防晒', 'Y', '防晒指数', '宣称防晒=Y时必须填写防晒指数')],
    },
    'C-TY-TEETH': {
        'required': ['适用年龄', '材质', '执行标准', '是否含小零件'],
        'optional': ['警示语', '消毒方式'],
        'conditional': [('是否含小零件', 'Y', '警示语', '是否含小零件=Y时必须填写警示语')],
    },
    'C-TR-SEAT': {
        'required': ['适用体重', '安装方向', '执行标准', '认证编号', '接口类型'],
        'optional': ['适用身高', 'i-Size', '旋转角度'],
        'conditional': [],
    },
}


def attrs_for(group, seq, leaf):
    if group == 'DP':
        size = ['L', 'XL', 'XXL'][seq % 3]
        weight = {'L': '9-14kg', 'XL': '12-17kg', 'XXL': '15kg以上'}[size]
        count = [34, 32, 30][seq % 3]
        return OrderedDict([('尺码', size), ('适用体重', weight), ('片数', count), ('吸收量ml', 620 + (seq % 3) * 40), ('芯体类型', '复合芯体'), ('尿显', 'Y'), ('尿显类型', '变色尿显')])
    if group == 'FM':
        stage = 1 + (seq % 3)
        return OrderedDict([('段位', f'{stage}段'), ('适用月龄', {1: '0-6月', 2: '6-12月', 3: '12-36月'}[stage]), ('净含量g', 800), ('乳基类型', '牛乳基'), ('配方注册号', f'国食注字YP2026{seq:04d}'), ('DHA含量mg/100g', 18 + seq % 5), ('特殊配方', 'N')])
    if group == 'FD':
        if leaf == 'C-BF-CEREAL':
            return OrderedDict([('月龄段', '6-36月'), ('配料表', '大米粉、铁、钙、维生素D'), ('过敏原', '可能含麸质'), ('净含量g', 225), ('执行标准', 'GB 10769'), ('铁含量mg/100g', 4.8 + (seq % 3) * 0.2), ('含麸质', 'Y'), ('麸质提示', '含麸质谷物，过敏者慎用')])
        return OrderedDict([('月龄段', '6-36月'), ('配料表', '苹果、香蕉、燕麦'), ('过敏原', '无常见过敏原'), ('净含量g', 100), ('果肉含量%', 85 + seq % 8), ('包装形式', '吸吸袋')])
    if group == 'WC':
        return OrderedDict([('适用年龄', '0-3岁'), ('净含量ml', 300), ('备案编号', f'沪G妆网备字2026{seq:05d}'), ('儿童化妆品标志', '小金盾'), ('全成分表', '水、椰油酰胺丙基甜菜碱、甘油、泛醇'), ('宣称防晒', 'N')])
    if group == 'TY':
        small = 'Y' if seq % 4 == 0 else 'N'
        attrs = OrderedDict([('适用年龄', '3月+'), ('材质', '食品级硅胶'), ('执行标准', 'GB 6675.1-2014'), ('是否含小零件', small), ('消毒方式', '蒸汽消毒')])
        if small == 'Y':
            attrs['警示语'] = '内含小零件，须在成人监护下使用'
        return attrs
    return OrderedDict([('适用体重', '0-36kg'), ('适用身高', '40-150cm'), ('安装方向', '正反双向'), ('执行标准', 'GB 27887-2024'), ('认证编号', f'CCC-CQC{seq:05d}'), ('接口类型', 'ISOFIX+支撑腿'), ('i-Size', 'Y'), ('旋转角度', '360°')])


def product_name(group, seq, attrs, leaf):
    if group == 'DP':
        return f'棉朵云柔拉拉裤{attrs["尺码"]}码{attrs["片数"]}片'
    if group == 'FM':
        return f'棉朵婴幼儿配方奶粉{attrs["段位"]}段800g'
    if group == 'FD':
        return '棉朵高铁谷物米粉225g' if leaf == 'C-BF-CEREAL' else '棉朵苹果香蕉燕麦果泥100g'
    if group == 'WC':
        return '棉朵婴儿柔润洗发沐浴露300ml'
    if group == 'TY':
        return f'棉朵硅胶牙胶摇铃套装{seq % 3 + 2}件'
    return '棉朵儿童安全座椅i-Size旋转款'


# ============ 生成120行原始导入数据 ============
ROWS = []
row_no = 0
for gkey, g in GROUPS.items():
    for seq in range(1, g['count'] + 1):
        row_no += 1
        leaf = g['leafs'][0]
        if gkey == 'FD':
            leaf = 'C-BF-CEREAL' if seq <= 12 else 'C-BF-PUREE'
        attrs = attrs_for(gkey, seq, leaf)
        supplier = {
            'DP': ('SUP-HZAR', '杭州安柔卫生用品有限公司'),
            'FM': ('SUP-NMZK', '内蒙古智康乳业有限公司'),
            'FD': ('SUP-HBYS', '湖北幼膳食品有限公司'),
            'WC': ('SUP-SHYA', '上海幼芽化妆品有限公司'),
            'TY': ('SUP-NBTA', '宁波童安智造有限公司'),
            'TR': ('SUP-NBTA', '宁波童安智造有限公司'),
        }[gkey]
        cost = {'DP': 42.0, 'FM': 168.0, 'FD': 28.0, 'WC': 32.0, 'TY': 24.0, 'TR': 520.0}[gkey] + (seq % 5) * 1.8
        retail = round(cost * {'DP': 1.75, 'FM': 1.55, 'FD': 1.8, 'WC': 1.9, 'TY': 2.0, 'TR': 1.6}[gkey], 1)
        row = OrderedDict([
            ('row_no', row_no), ('line_ref', f'{gkey}-{seq:03d}'), ('template_version', TEMPLATE_VERSION),
            ('supplier_code', supplier[0]), ('supplier_name', supplier[1]), ('group_key', gkey),
            ('category_group', g['group']), ('category_code', leaf), ('category_path', LEAFS[leaf]['path']),
            ('product_name', product_name(gkey, seq, attrs, leaf)), ('sku', f'{g["prefix"]}{seq:03d}'),
            ('ean13', ean13(f'69741{row_no:07d}')), ('brand', BRAND),
            ('unit', {'DP': '包', 'FM': '罐', 'FD': '盒', 'WC': '瓶', 'TY': '套', 'TR': '台'}[gkey]),
            ('spec', attrs.get('净含量g') or attrs.get('净含量ml') or attrs.get('片数') or attrs.get('适用体重')),
            ('net_content', attrs.get('净含量g') or attrs.get('净含量ml') or attrs.get('片数') or ''),
            ('shelf_life_days', {'DP': 1095, 'FM': 730, 'FD': 540, 'WC': 1095, 'TY': 1825, 'TR': 2190}[gkey]),
            ('cost_price', r2(cost)), ('retail_price', r2(retail)),
            ('channels', '、'.join(CHANNELS_BY_LEAF[leaf])), ('effective_from', ONLINE_EFFECTIVE),
            ('effective_to', '2027-04-09 23:59'), ('attrs', attrs),
            ('search_keywords', '夏季新品 母婴 棉朵'),
        ])
        ROWS.append(row)

# 非阻断警告行：13条通过行+2条隔离行，模拟供应商漏填可选搜索关键词。
warning_nos = {n for n in range(8, 121, 8)} - {104, 112}
warning_nos |= {103, 111}
for row in ROWS:
    if row['row_no'] in warning_nos:
        row['search_keywords'] = ''

# 注入11类预校验错误；行标识line_ref保持稳定，不受SKU重复影响。
by_ref = {r['line_ref']: r for r in ROWS}
by_ref['DP-007']['ean13'] = by_ref['DP-007']['ean13'][:12] + str((int(by_ref['DP-007']['ean13'][-1]) + 1) % 10)
by_ref['DP-013']['ean13'] = by_ref['DP-004']['ean13']
by_ref['FM-006']['attrs'].pop('配方注册号')
by_ref['FM-014']['category_code'] = 'C-MF'
by_ref['FM-014']['category_path'] = '商品>奶粉'
by_ref['FD-009']['attrs'].pop('配料表')
by_ref['FD-018']['ean13'] = MASTER_CONFLICT_EAN
by_ref['WC-004']['attrs'].pop('备案编号')
by_ref['WC-011']['effective_from'] = '2026-04-20 02:00'
by_ref['WC-011']['effective_to'] = '2026-04-10 02:00'
by_ref['TY-006']['attrs']['是否含小零件'] = 'Y'
by_ref['TY-006']['attrs'].pop('警示语', None)
by_ref['TY-019']['sku'] = by_ref['TY-003']['sku']
by_ref['TR-005']['channels'] += '、抖音旗舰店'

MASTER_SNAPSHOT = OrderedDict([
    (MASTER_CONFLICT_EAN, {'sku': MASTER_CONFLICT_SKU, 'name': '棉朵苹果果泥100g', 'status': 'ACTIVE'}),
    ('6973001180115', {'sku': 'FD-OLD-121', 'name': '棉朵香蕉米糊225g', 'status': 'ACTIVE'}),
    ('6973001180122', {'sku': 'WC-OLD-081', 'name': '棉朵婴儿润肤乳200ml', 'status': 'ACTIVE'}),
])

# ============ 行级校验 ============
def parse_dt(s):
    return datetime.strptime(s, '%Y-%m-%d %H:%M')


def validate_row(row, seen_ean, seen_sku):
    errors, warnings, notes = [], [], []
    if row['template_version'] != TEMPLATE_VERSION:
        errors.append(('TEMPLATE_VERSION_INVALID', f"模板版本{row['template_version']}非{TEMPLATE_VERSION}"))
    if row['sku'] in seen_sku:
        errors.append(('SKU_DUP_FILE', f"SKU {row['sku']}与{seen_sku[row['sku']]}重复"))
    else:
        seen_sku[row['sku']] = row['line_ref']
    if not ean_ok(row['ean13']):
        expect = ean13(row['ean13'][:12]) if len(row['ean13']) >= 12 and row['ean13'][:12].isdigit() else '无法计算'
        errors.append(('EAN_CHECKSUM', f"校验位错误，按算法应为{expect}"))
    if row['ean13'] in seen_ean:
        errors.append(('EAN_DUP_FILE', f"EAN {row['ean13']}与{seen_ean[row['ean13']]}重复"))
    else:
        seen_ean[row['ean13']] = row['line_ref']
    if row['ean13'] in MASTER_SNAPSHOT:
        errors.append(('EAN_CONFLICT_MASTER', f"EAN {row['ean13']}已被{MASTER_SNAPSHOT[row['ean13']]['sku']}占用"))
    leaf = LEAFS.get(row['category_code'])
    if not leaf or leaf['path'] != row['category_path']:
        errors.append(('CATEGORY_LEAF_INVALID', f"类目{row['category_code']}非叶子或路径不符"))
    else:
        chs = row['channels'].split('、')
        unsupported = [c for c in chs if c not in CHANNELS_BY_LEAF[row['category_code']]]
        if unsupported:
            errors.append(('CHANNEL_UNMAPPED', '渠道未映射：' + '/'.join(unsupported)))
        schema = SCHEMAS[row['category_code']]
        missing = [k for k in schema['required'] if row['attrs'].get(k) in (None, '')]
        if missing:
            errors.append(('ATTR_REQUIRED_MISSING', '必填属性缺失：' + '/'.join(missing)))
        cond_missing = []
        for fld, val, req, rule in schema['conditional']:
            if row['attrs'].get(fld) == val and row['attrs'].get(req) in (None, ''):
                cond_missing.append(f'{req}（{rule}）')
        if cond_missing:
            errors.append(('ATTR_COND_MISSING', '条件必填缺失：' + '/'.join(cond_missing)))
    if parse_dt(row['effective_to']) <= parse_dt(row['effective_from']):
        errors.append(('EFFECTIVE_WINDOW_INVALID', '生效结束不晚于生效开始'))
    if row['cost_price'] <= 0 or row['retail_price'] < row['cost_price'] * 1.15:
        errors.append(('PRICE_MARGIN_INVALID', '价格非正或零售毛利率低于15%下限'))
    if not row['search_keywords']:
        warnings.append(('WARN_OPTIONAL_SEARCH_KEYWORDS', '可选搜索关键词为空，不阻断导入'))
    if not errors:
        notes.append('通过模板/条码/类目/渠道/属性/价格/时间窗校验')
    return errors, warnings, notes


seen_ean, seen_sku = {}, {}
VALIDATION = []
for row in ROWS:
    errs, warns, notes = validate_row(row, seen_ean, seen_sku)
    VALIDATION.append(OrderedDict([
        ('row', row), ('status', 'QUARANTINE' if errs else 'PASS'), ('errors', errs),
        ('warnings', warns), ('notes', notes),
    ]))

pre_q = [v for v in VALIDATION if v['status'] == 'QUARANTINE']
passed = [v for v in VALIDATION if v['status'] == 'PASS']
warning_rows = [v for v in VALIDATION if v['warnings']]
warning_pass = [v for v in warning_rows if v['status'] == 'PASS']
warning_quar = [v for v in warning_rows if v['status'] == 'QUARANTINE']

# ============ 首轮导入、回滚、重放与最终勾稽 ============
valid_by_group = {g: [v for v in passed if v['row']['group_key'] == g] for g in GROUPS}
lot_order = ['DP', 'FM', 'FD', 'WC', 'TY', 'TR']
first_commit = [v for g in lot_order if g != 'TY' for v in valid_by_group[g]]
rollback_rows = valid_by_group['TY']
conflict_v = next(v for v in rollback_rows if v['row']['line_ref'] == 'TY-014')
replay_rows = [v for v in rollback_rows if v is not conflict_v]
final_success = first_commit + replay_rows
post_q = [conflict_v]
final_quarantine = pre_q + post_q


def group_count(rows, key='group_key'):
    return {g: sum(1 for v in rows if v['row'][key] == g) for g in GROUPS}


def row_hash(row):
    payload = json.dumps({k: v for k, v in row.items() if k != 'attrs'}, ensure_ascii=False, sort_keys=True) + json.dumps(row['attrs'], ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(payload.encode('utf-8')).hexdigest()[:16]


def idem_key(row):
    return f'{BATCH_ID}-R{row["row_no"]:03d}-{row_hash(row)[:8]}'


for v in VALIDATION:
    v['row_hash'] = row_hash(v['row'])
    v['idem_key'] = idem_key(v['row'])

success_by_group = group_count(final_success)
approval_group = {'DP': '普通链', 'FM': '食品合规链', 'FD': '食品合规链', 'WC': '质量合规链', 'TY': '质量合规链', 'TR': '质量合规链'}
approval_counts = Counter(approval_group[v['row']['group_key']] for v in final_success)
channel_cells = sum(len(v['row']['channels'].split('、')) for v in final_success)
pos_cells = sum(1 for v in final_success for c in v['row']['channels'].split('、') if c == POS_CHANNEL)
online_cells = channel_cells - pos_cells
weighted = weighted_sum12(CONFLICT_EAN[:12])

# ============ 机械勾稽断言 ============
assert len(ROWS) == 120 and len(passed) == 109 and len(pre_q) == 11
assert [len(valid_by_group[g]) for g in ['DP', 'FM', 'FD', 'WC', 'TY', 'TR']] == [22, 18, 20, 16, 20, 13]
assert len(first_commit) == 89 and len(rollback_rows) == 20 and len(replay_rows) == 19
assert len(final_success) == 108 and len(final_quarantine) == 12
assert success_by_group == {'DP': 22, 'FM': 18, 'FD': 20, 'WC': 16, 'TY': 19, 'TR': 13}
assert len(warning_rows) == 15 and len(warning_pass) == 13 and len(warning_quar) == 2
assert approval_counts == {'质量合规链': 48, '食品合规链': 38, '普通链': 22}
assert channel_cells == 496 and online_cells == 388 and pos_cells == 108
assert weighted == 86 and CONFLICT_EAN[-1] == '4' and ean_ok(CONFLICT_EAN)

# ============ 附件01 导入模板契约与原始数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '导入批信息'
kv_sheet(ws, f'{BRAND} · 附件01 导入批{BATCH_ID}信息', [
    ('导入范围', '夏季上新第二批候选新品120行：婴儿拉拉裤24、婴幼儿配方奶粉20、婴幼儿辅食22、婴童洗发沐浴18、牙胶摇铃22、儿童安全座椅14。'),
    ('模板版本', f'{TEMPLATE_VERSION}；模板不一致整批拒收。'),
    ('工程口径', '行级校验、错误行隔离、类目事务批次、失败批次整体回滚、快照刷新后幂等重放。'),
    ('EAN-13算法', '前12位从左到右奇位权重1、偶位权重3求和，校验位=(10-加权和 mod 10) mod 10。'),
    ('非阻断警告', '可选搜索关键词为空只记警告，不阻断导入。'),
])
ws = wb.create_sheet('必填列定义')
fill_sheet(ws, 'V2026.04模板必填列与校验规则', ['列名', '是否必填', '规则', '失败处理'], [
    ('template_version', '必填', '必须等于V2026.04', '整批拒收'),
    ('line_ref/SKU', '必填', 'line_ref为源行唯一标识；SKU文件内唯一且符合编码规范', '行隔离'),
    ('ean13', '必填', '13位数字且通过校验位算法；文件内唯一；不得与09:30快照冲突', '行隔离'),
    ('category_code/category_path', '必填', '必须为后台叶子类目且路径精确一致', '行隔离'),
    ('channels', '必填', '每个目标渠道必须在附件02存在合法映射', '行隔离'),
    ('attrs', '必填', '按附件03类目模板校验必填/选填/条件必填', '行隔离'),
    ('cost_price/retail_price', '必填', '成本为正且零售价不得低于成本价115%', '行隔离'),
    ('effective_from/effective_to', '必填', '结束时间必须晚于开始时间', '行隔离'),
    ('search_keywords', '选填', '为空仅警告', '不阻断'),
], [24, 10, 78, 16])
ws = wb.create_sheet('导入原始数据')
headers = ['源行号', '行标识', '模板版本', '供应商编码', '供应商', '类目组', '后台类目编码', '后台类目路径', '商品名称', 'SKU', 'EAN13', '品牌', '单位', '规格', '净含量', '保质期天', '成本价元', '零售价元', '目标渠道', '生效开始', '生效结束', '属性JSON', '搜索关键词']
rows = [(r['row_no'], r['line_ref'], r['template_version'], r['supplier_code'], r['supplier_name'], r['category_group'], r['category_code'], r['category_path'], r['product_name'], r['sku'], r['ean13'], r['brand'], r['unit'], r['spec'], r['net_content'], r['shelf_life_days'], r['cost_price'], r['retail_price'], r['channels'], r['effective_from'], r['effective_to'], json.dumps(r['attrs'], ensure_ascii=False), r['search_keywords']) for r in ROWS]
fill_sheet(ws, '供应商合并导入原始数据（120行）', headers, rows, [9, 10, 12, 13, 26, 14, 16, 30, 34, 13, 16, 18, 8, 12, 10, 10, 10, 10, 46, 18, 18, 90, 24])
save(wb, ATT, '附件01_导入模板契约与原始数据.xlsx')

# ============ 附件02 类目树与渠道映射规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '后台类目树'
tree_rows = [
    (1, 'C-ROOT', '商品', '-', '否', '启用'),
    (2, 'C-DP', '商品>尿裤湿巾', 'C-ROOT', '否', '启用'), (3, 'C-DP-PANTS', '商品>尿裤湿巾>婴儿拉拉裤', 'C-DP', '是', '启用'),
    (2, 'C-MF', '商品>奶粉', 'C-ROOT', '否', '启用'), (3, 'C-MF-INF', '商品>奶粉>婴幼儿配方奶粉', 'C-MF', '是', '启用'),
    (2, 'C-BF', '商品>辅食', 'C-ROOT', '否', '启用'), (3, 'C-BF-CEREAL', '商品>辅食>婴幼儿谷物辅食', 'C-BF', '是', '启用'), (3, 'C-BF-PUREE', '商品>辅食>婴幼儿果泥', 'C-BF', '是', '启用'),
    (2, 'C-BW', '商品>婴童洗护', 'C-ROOT', '否', '启用'), (3, 'C-BW-BATH', '商品>婴童洗护>洗发沐浴', 'C-BW', '是', '启用'),
    (2, 'C-TY', '商品>玩具', 'C-ROOT', '否', '启用'), (3, 'C-TY-TEETH', '商品>玩具>牙胶摇铃', 'C-TY', '是', '启用'),
    (2, 'C-TR', '商品>出行装备', 'C-ROOT', '否', '启用'), (3, 'C-TR-SEAT', '商品>出行装备>儿童安全座椅', 'C-TR', '是', '启用'),
]
fill_sheet(ws, '后台类目树层级路径', ['层级', '类目编码', '类目路径', '父级', '是否叶子', '状态'], tree_rows, [8, 18, 46, 14, 10, 10])
ws = wb.create_sheet('渠道映射规则')
target_paths = {
    '天猫旗舰店': '母婴用品>{group}', '京东自营': '母婴>{group}', '抖音旗舰店': '母婴亲子>{group}', '微信小程序': '棉朵商城>{group}', POS_CHANNEL: '门店商品>{group}'
}
map_rows = []
for code in LEAFS:
    for ch in CHANNELS_BY_LEAF[code]:
        rel = '一对一'
        rule = '后台叶子直接映射平台等效叶子'
        if code.startswith('C-BF') and ch in ['京东自营', POS_CHANNEL]:
            rel = '多对一'
            rule = '谷物辅食与果泥聚合映射到渠道宽泛辅食叶子'
        if code == 'C-TY-TEETH' and ch == '抖音旗舰店':
            rel = '一对多'
            rule = '按适用年龄/材质拆分牙胶或摇铃内容频道叶子'
        map_rows.append((code, LEAFS[code]['path'], ch, target_paths[ch].format(group=LEAFS[code]['group']), rel, rule, '启用'))
fill_sheet(ws, '后台叶子到渠道类目映射', ['后台类目编码', '后台类目路径', '渠道', '渠道目标路径', '关系类型', '映射规则', '状态'], map_rows, [17, 38, 16, 42, 12, 66, 10])
ws = wb.create_sheet('映射关系说明')
fill_sheet(ws, '一对一/一对多/多对一规则说明', ['关系类型', '定义', '本批示例', '校验要求'], [
    ('一对一', '一个后台叶子对应一个渠道等效叶子', '婴幼儿配方奶粉→天猫/京东/小程序/POS等效叶子', '目标节点必须存在且可上架'),
    ('一对多', '一个后台叶子按属性分流到多个渠道叶子', '牙胶摇铃在抖音按适用年龄/材质分流', '必须先读取属性模板再决定目标节点'),
    ('多对一', '多个后台叶子聚合到一个渠道宽泛叶子', '谷物辅食与果泥在京东/POS聚合到宝宝辅食/门店辅食', '聚合后仍需保留后台叶子用于属性校验'),
    ('未映射', '目标渠道无合法节点或业务未开通', '儿童安全座椅→抖音旗舰店', '行级隔离，不得强行挂载上级节点'),
], [12, 56, 58, 60])
ws = wb.create_sheet('叶子校验规则')
fill_sheet(ws, '类目叶子与路径校验规则', ['规则编号', '规则', '阻断口径'], [
    ('CAT-01', 'category_code必须存在于后台类目树且状态启用', '不存在即行隔离'),
    ('CAT-02', 'category_code必须是叶子节点；非叶子不得创建商品主数据', '非叶子即行隔离'),
    ('CAT-03', 'category_path必须与权威类目树路径逐字一致', '路径不符即行隔离'),
    ('CAT-04', '目标渠道必须存在映射；未开通渠道不得写入渠道映射表', '行隔离'),
], [12, 90, 34])
save(wb, ATT, '附件02_类目树与渠道映射规则.xlsx')

# ============ 附件03 类目属性模板与校验规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '属性模板总览'
rows = []
for code, schema in SCHEMAS.items():
    rows.append((code, LEAFS[code]['path'], '、'.join(schema['required']), '、'.join(schema['optional']) or '-', '；'.join(x[3] for x in schema['conditional']) or '无', '缺失必填/条件必填=行隔离'))
fill_sheet(ws, '类目差异属性模板总览', ['后台类目编码', '类目路径', '必填属性', '选填属性', '条件必填', '阻断口径'], rows, [17, 38, 62, 42, 58, 26])
ws = wb.create_sheet('属性明细')
detail_rows = []
for code, schema in SCHEMAS.items():
    for a in schema['required']:
        detail_rows.append((code, a, '必填', '-', '字符串/数值按字典', '缺失阻断'))
    for a in schema['optional']:
        detail_rows.append((code, a, '选填', '-', '字符串/数值按字典', '不阻断'))
    for fld, val, req, rule in schema['conditional']:
        detail_rows.append((code, req, '条件必填', f'{fld}={val}', rule, '触发后缺失阻断'))
fill_sheet(ws, '属性明细与条件触发', ['后台类目编码', '属性', '要求', '触发条件', '取值/说明', '失败处理'], detail_rows, [17, 22, 12, 22, 70, 22])
ws = wb.create_sheet('条件必填规则')
cond_rows = []
for code, schema in SCHEMAS.items():
    for fld, val, req, rule in schema['conditional']:
        cond_rows.append((code, LEAFS[code]['group'], fld, val, req, rule, '本批TY-006命中' if code == 'C-TY-TEETH' else '常规校验'))
fill_sheet(ws, '条件必填规则清单', ['后台类目编码', '类目组', '触发字段', '触发值', '必填字段', '规则说明', '本批命中'], cond_rows, [17, 18, 16, 10, 22, 70, 22])
ws = wb.create_sheet('属性校验SOP')
fill_sheet(ws, '属性校验与证据要求', ['步骤', '规则', '输出'], [
    ('1', '先按后台叶子读取模板；不得跨类目套用统一必填表', '类目模板'),
    ('2', '必填字段为空直接行隔离；选填字段为空只记数据质量警告', '行级状态'),
    ('3', '条件字段先判断触发值，再检查条件必填字段', '条件命中记录'),
    ('4', '食品/化妆品/玩具/安全座椅证号类字段需保留证号文本，后续由审批链核验凭证影像', '审批证据索引'),
], [8, 98, 42])
save(wb, ATT, '附件03_类目属性模板与校验规则.xlsx')

# ============ 附件04 版本审批链与生效窗口 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '版本留痕规则'
fill_sheet(ws, '商品主数据V1.0版本留痕规则', ['字段/规则', '要求', '审计用途'], [
    ('version_no', '新品首次创建固定为V1.0；后续变更另起V1.1/V2.0', '区分创建与变更'),
    ('source_row_no/line_ref', '必须保留Excel源行号与行标识', '回溯原始行'),
    ('row_hash', '按关键字段SHA-256取前16位', '识别源数据是否变化'),
    ('import_batch_id', BATCH_ID, '批次追踪'),
    ('transaction_lot_id', '类目事务批次号', '回滚/重放追踪'),
    ('idempotency_key', '导入批+源行号+行哈希短码', '防重复写入'),
    ('write_result', 'COMMITTED/ROLLED_BACK/QUARANTINED', '闭环核销'),
    ('approval_status', 'PENDING_APPROVAL/APPROVED/REJECTED', '审批追踪'),
], [26, 88, 48])
ws = wb.create_sheet('审批链矩阵')
fill_sheet(ws, '三类审批链与SLA', ['审批链', '适用类目', '审批顺序', 'SLA', '本批最终行数'], [
    ('普通链', '婴儿拉拉裤', '主数据专员复核→类目负责人→MDM审批人', '4小时+8小时+8小时', 22),
    ('质量合规链', '婴童洗发沐浴/牙胶摇铃/儿童安全座椅', '主数据专员→类目负责人→质量/产品合规→MDM审批人', '4小时+8小时+8小时+4小时', 48),
    ('食品合规链', '婴幼儿配方奶粉/婴幼儿辅食', '主数据专员→类目负责人→法规/食品合规→MDM审批人', '4小时+8小时+8小时+4小时', 38),
], [18, 44, 74, 28, 14])
ws = wb.create_sheet('渠道生效窗口')
fill_sheet(ws, '渠道生效窗口与读取条件', ['渠道组', '计划生效时间', '读取条件', '冻结/控制'], [
    ('线上渠道（天猫/京东/抖音/微信小程序）', ONLINE_EFFECTIVE, '仅读取APPROVED且版本V1.0有效的记录', '生效前2小时冻结主数据变更'),
    ('门店POS', POS_EFFECTIVE, '仅读取APPROVED且已完成门店价格同步的V1.0记录', '生效前1工作日完成门店巡检'),
], [42, 22, 72, 52])
ws = wb.create_sheet('状态机')
fill_sheet(ws, '创建状态机', ['状态', '含义', '可流转到', '禁止事项'], [
    ('VALIDATED', '通过预校验，等待写入', 'COMMITTED/ROLLED_BACK', '禁止直接上架'),
    ('COMMITTED', '事务提交成功，V1.0已创建', 'PENDING_APPROVAL', '禁止跳过审批'),
    ('ROLLED_BACK', '事务整体回滚，业务表零残留', 'REPLAY_READY/QUARANTINED', '禁止保留部分行'),
    ('QUARANTINED', '错误行或冲突行隔离', '下一导入批修复重导', '禁止原批手工覆盖'),
    ('PENDING_APPROVAL', '审批任务已创建', 'APPROVED/REJECTED', '未批准不得生效'),
], [22, 58, 44, 44])
save(wb, ATT, '附件04_版本审批链与生效窗口.xlsx')

# ============ 附件05 事务写入回滚与并发事件 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '事务批次策略'
fill_sheet(ws, '批量写入事务边界策略', ['规则编号', '规则', '工程理由'], [
    ('TX-01', '按类目切分原子事务批次；批次内全有或全无，批次间独立提交', '失败局部化，避免120行整批失败'),
    ('TX-02', '预校验隔离行不得进入暂存区；警告行可进入但保留质量标记', '脏数据不污染候选集'),
    ('TX-03', '每行使用导入批+源行号+行哈希生成幂等键', '防止重放产生重复主数据'),
    ('TX-04', '唯一约束冲突触发批次整体回滚，禁止逐行提交半成品', '维护主数据一致性'),
    ('TX-05', '回滚后必须核查SKU主表、EAN索引、版本表、审批任务四路零残留', '形成可审计闭环'),
    ('TX-06', '冲突原因修复并刷新快照后，排除最终隔离行再重放', '避免二次冲突'),
], [12, 92, 56])
ws = wb.create_sheet('条码快照0930')
fill_sheet(ws, f'{SNAPSHOT_TIME}主数据条码快照（抽样与冲突键）', ['EAN13', '既有SKU', '商品名称', '状态', '快照口径'], [(ean, x['sku'], x['name'], x['status'], 'ACTIVE主数据快照；用于预校验唯一性') for ean, x in MASTER_SNAPSHOT.items()], [18, 16, 34, 12, 58])
ws = wb.create_sheet('并发事件日志')
fill_sheet(ws, '并发事件与事务时间线', ['时间', '事件', '对象', '影响'], [
    ('2026-04-07 09:30', '生成主数据快照MDSNAP-0930', '全量ACTIVE主数据', 'TY-014的EAN 6974100000984当时不存在'),
    ('2026-04-07 09:42', '预校验完成', BATCH_ID, '109通过/11隔离'),
    ('2026-04-07 09:47', '并发单建流程创建成功', f'{CONFLICT_SKU}/{CONFLICT_EAN}', '该条码在预校验后被占用'),
    ('2026-04-07 09:45-09:57', 'L-DP/L-FM/L-FD/L-WC陆续提交', '76行', '部分成功形成'),
    ('2026-04-07 10:02', 'L-TY开始写入', '20行', '使用09:30快照通过的行'),
    ('2026-04-07 10:04', '唯一约束冲突并整体回滚', f'TY-014/{CONFLICT_EAN}', 'L-TY20行ROLLED_BACK'),
    ('2026-04-07 10:08', 'L-TR提交成功', '13行', '首轮成功合计89行'),
    ('2026-04-07 10:15', '四路零残留核查完成', 'SKU主表/EAN索引/版本表/审批任务', '0行残留'),
    ('2026-04-07 10:26', '快照刷新并隔离冲突行', 'TY-014', '最终隔离'),
    ('2026-04-07 10:31', 'L-TY-R幂等重放提交', '19行', '最终成功108行'),
], [20, 48, 48, 62])
ws = wb.create_sheet('回滚核销规则')
fill_sheet(ws, '回滚核销与重放规则', ['环节', '核查/动作', '通过标准'], [
    ('回滚确认', '数据库事务回滚结束后读取事务日志', 'L-TY20行均为ROLLED_BACK'),
    ('SKU主表核查', '按导入批号+行号查询', '0行残留'),
    ('EAN索引核查', '按20个候选EAN逐一查询', '除并发单建合法占用外，本批0行残留'),
    ('版本表核查', '按import_batch_id+lot_id查询', '0条V1.0残留'),
    ('审批任务核查', '按idempotency_key查询', '0条审批任务残留'),
    ('快照刷新', '重新读取ACTIVE条码与SKU索引', '识别TY-014冲突'),
    ('幂等重放', '排除TY-014后以原幂等键重放19行', '全部COMMITTED且无重复键'),
], [20, 78, 58])
save(wb, ATT, '附件05_事务写入回滚与并发事件.xlsx')

# ============ 交付物：批量导入建品校验回滚闭环全案 ============
error_action = {
    'EAN_CHECKSUM': ('供应商', '重新提供GS1合规EAN-13', '4小时'),
    'EAN_DUP_FILE': ('供应商', '确认是否变体误填并更换重复条码', '4小时'),
    'EAN_CONFLICT_MASTER': ('主数据steward', '裁决换码或提交复用审批', '24小时'),
    'CATEGORY_LEAF_INVALID': ('类目运营', '改挂后台叶子类目并复核路径', '8小时'),
    'CHANNEL_UNMAPPED': ('渠道运营', '评估渠道开通或移除该渠道', '8小时'),
    'ATTR_REQUIRED_MISSING': ('供应商', '补齐必填属性与凭证', '24小时'),
    'ATTR_COND_MISSING': ('供应商', '补齐条件必填字段并复核合规文案', '24小时'),
    'EFFECTIVE_WINDOW_INVALID': ('业务负责人', '修正生效时间窗', '4小时'),
    'SKU_DUP_FILE': ('供应商', '修正重复SKU编码', '4小时'),
}
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '闭环总览'
kv_sheet(ws, f'{BRAND} · 批量导入建品校验回滚闭环全案（{BATCH_ID}）', [
    ('总体结论', '120行=108行创建成功+12行隔离；109行候选=89行首轮提交+20行回滚；20行回滚=19行重放成功+1行最终隔离；部分写入残留0行。'),
    ('输入分布', '拉拉裤24、配方奶粉20、辅食22、洗发沐浴18、牙胶摇铃22、安全座椅14。'),
    ('预校验', '109行通过、11行隔离；15条非阻断警告中13条在通过行、2条在隔离行。'),
    ('首轮导入', 'L-DP/L-FM/L-FD/L-WC/L-TR五批共89行提交成功；L-TY20行因并发唯一约束冲突整体回滚。'),
    ('重放闭环', '四路零残留核查后，TY-014最终隔离，19行按原幂等键重放成功。'),
    ('版本审批', '108条V1.0；普通链22、质量合规链48、食品合规链38；审批任务创建率100%。'),
    ('渠道生效', f'最终渠道映射496格=线上388+门店POS108；线上{ONLINE_EFFECTIVE}生效，门店POS{POS_EFFECTIVE}生效。'),
])
ws = wb.create_sheet('模板校验结果')
rows = []
for v in VALIDATION:
    r = v['row']
    rows.append((r['row_no'], r['line_ref'], r['sku'], r['ean13'], r['category_group'], r['category_code'], v['status'], '；'.join(x[0] for x in v['errors']) or '-', '；'.join(x[1] for x in v['errors']) or '-', '；'.join(x[0] for x in v['warnings']) or '-', v['row_hash']))
fill_sheet(ws, '120行模板校验逐行结果', ['源行号', '行标识', 'SKU', 'EAN13', '类目组', '类目编码', '状态', '错误码', '错误证据', '警告', '行哈希'], rows, [9, 10, 13, 16, 15, 16, 13, 34, 72, 34, 18])
ws = wb.create_sheet('错误行隔离台账')
quar_rows = []
for v in final_quarantine:
    r = v['row']
    if v in post_q:
        code, evidence = 'RUNTIME_EAN_CONFLICT', f'09:47并发单建{CONFLICT_SKU}占用{CONFLICT_EAN}，10:04写入冲突'
        owner, action, sla, stage = '主数据steward', '裁决换码或单建记录改码；不得覆盖既有主数据', '24小时', '运行时隔离'
    else:
        code, evidence = v['errors'][0]
        owner, action, sla = error_action[code]
        stage = '预校验隔离'
    quar_rows.append((stage, r['row_no'], r['line_ref'], r['sku'], r['ean13'], r['category_group'], code, evidence, owner, action, sla, '待修复重导'))
fill_sheet(ws, '最终12条隔离行台账', ['隔离阶段', '源行号', '行标识', 'SKU', 'EAN13', '类目组', '错误码', '证据', '责任方', '修复动作', 'SLA', '状态'], quar_rows, [14, 9, 10, 13, 16, 15, 26, 78, 18, 58, 12, 16])
ws = wb.create_sheet('事务批次与部分成功')
lot_rows = [
    ('L-DP', '婴儿拉拉裤', 22, 22, 0, '09:45', 'COMMITTED', '首轮提交'),
    ('L-FM', '婴幼儿配方奶粉', 18, 18, 0, '09:49', 'COMMITTED', '首轮提交'),
    ('L-FD', '婴幼儿辅食', 20, 20, 0, '09:53', 'COMMITTED', '首轮提交'),
    ('L-WC', '婴童洗发沐浴', 16, 16, 0, '09:57', 'COMMITTED', '首轮提交'),
    ('L-TY', '牙胶摇铃', 20, 0, 20, '10:04', 'ROLLED_BACK', '唯一约束冲突，整批回滚'),
    ('L-TR', '儿童安全座椅', 13, 13, 0, '10:08', 'COMMITTED', '首轮提交'),
    ('L-TY-R', '牙胶摇铃重放', 19, 19, 0, '10:31', 'COMMITTED', '排除TY-014后幂等重放'),
]
fill_sheet(ws, '事务批次执行结果', ['事务批次', '类目组', '候选行数', '提交行数', '回滚行数', '完成时间', '状态', '说明'], lot_rows, [13, 20, 12, 12, 12, 12, 16, 68])
ws = wb.create_sheet('回滚闭环证据')
fill_sheet(ws, '并发冲突、回滚与重放证据链', ['时间', '环节', '证据/查询', '结果'], [
    ('09:30', '预校验快照', 'MDSNAP-0930未含6974100000984', 'TY-014预校验通过'),
    ('09:47', '并发单建', f'{CONFLICT_SKU}创建并占用{CONFLICT_EAN}', '运行时冲突根因'),
    ('10:04', '唯一约束冲突', 'ux_mdm_ean_active冲突', 'L-TY20行整体回滚'),
    ('10:15', 'SKU主表核查', 'import_batch_id+lot_id查询', '0行残留'),
    ('10:15', 'EAN索引核查', '20个候选EAN逐一查询', '本批0行残留'),
    ('10:15', '版本表核查', 'V1.0版本按lot_id查询', '0条残留'),
    ('10:15', '审批任务核查', '幂等键查询审批任务', '0条残留'),
    ('10:26', '快照刷新', '识别TY-014与并发单建冲突', 'TY-014最终隔离'),
    ('10:31', '幂等重放', '19行原幂等键重放', '19行COMMITTED'),
], [14, 24, 86, 58])
ws = wb.create_sheet('创建成功主数据')
rows = []
for v in sorted(final_success, key=lambda x: x['row']['row_no']):
    r = v['row']
    rows.append((r['row_no'], r['line_ref'], r['sku'], r['ean13'], r['product_name'], r['category_group'], r['category_path'], r['supplier_name'], r['channels'], 'V1.0', approval_group[r['group_key']], 'PENDING_APPROVAL', v['idem_key'], v['row_hash']))
fill_sheet(ws, '108条创建成功主数据（V1.0）', ['源行号', '行标识', 'SKU', 'EAN13', '商品名称', '类目组', '后台类目路径', '供应商', '目标渠道', '版本', '审批链', '审批状态', '幂等键', '行哈希'], rows, [9, 10, 13, 16, 36, 15, 38, 28, 50, 10, 16, 20, 30, 18])
ws = wb.create_sheet('类目映射核验')
rows = []
for code in LEAFS:
    final_count = sum(1 for v in final_success if v['row']['category_code'] == code)
    for ch in CHANNELS_BY_LEAF[code]:
        rel = '一对一'
        if code.startswith('C-BF') and ch in ['京东自营', POS_CHANNEL]:
            rel = '多对一'
        if code == 'C-TY-TEETH' and ch == '抖音旗舰店':
            rel = '一对多'
        rows.append((code, LEAFS[code]['path'], ch, target_paths[ch].format(group=LEAFS[code]['group']), rel, final_count, '映射合法；未映射渠道已隔离'))
fill_sheet(ws, '创建成功行对应类目映射核验', ['后台类目编码', '后台类目路径', '渠道', '渠道目标路径', '关系类型', '适用成功行数', '结论'], rows, [17, 38, 16, 42, 12, 14, 56])
ws = wb.create_sheet('版本审批生效矩阵')
rows = []
for chain in ['普通链', '质量合规链', '食品合规链']:
    cats = {'普通链': '婴儿拉拉裤', '质量合规链': '婴童洗发沐浴/牙胶摇铃/儿童安全座椅', '食品合规链': '婴幼儿配方奶粉/婴幼儿辅食'}[chain]
    steps = {'普通链': '主数据专员复核→类目负责人→MDM审批人', '质量合规链': '主数据专员→类目负责人→质量/产品合规→MDM审批人', '食品合规链': '主数据专员→类目负责人→法规/食品合规→MDM审批人'}[chain]
    rows.append((chain, cats, approval_counts[chain], 'V1.0', steps, ONLINE_EFFECTIVE, POS_EFFECTIVE, '审批通过前不得生效'))
fill_sheet(ws, '版本、审批链与生效窗口矩阵', ['审批链', '适用类目', '行数', '版本', '审批顺序', '线上生效', '门店POS生效', '控制'], rows, [16, 50, 10, 10, 76, 20, 20, 34])
ws = wb.create_sheet('监控指标与修复队列')
metric_rows = [
    ('指标', '模板校验通过率', '109/120', '90.8%', '预校验门禁'),
    ('指标', '最终创建成功率', '108/120', '90.0%', '含修复前最终隔离'),
    ('指标', '候选行提交率', '108/109', '99.1%', '候选集中仅TY-014最终隔离'),
    ('指标', '回滚核销率', '20/20', '100%', '20行回滚全部闭环'),
    ('指标', '部分写入残留', '0行', '0', '四路核查'),
    ('指标', '审批任务创建率', '108/108', '100%', 'V1.0全部进入审批'),
]
for v in final_quarantine:
    r = v['row']
    code = 'RUNTIME_EAN_CONFLICT' if v in post_q else v['errors'][0][0]
    owner, action, sla = ('主数据steward', '裁决换码或单建记录改码', '24小时') if v in post_q else error_action[code]
    metric_rows.append(('修复队列', r['line_ref'], code, owner, f'{action}；SLA {sla}；修复后新行哈希+新幂等键进入下一导入批'))
fill_sheet(ws, '监控指标与12条隔离行修复队列', ['记录类型', '对象', '数值/错误码', '比例/责任方', '说明'], metric_rows, [12, 24, 34, 22, 105])
save(wb, DEL, '批量导入建品校验回滚闭环全案.xlsx')

# ============ stats.json ============
error_counts = Counter(v['errors'][0][0] for v in pre_q)
stats = OrderedDict([
    ('batch_id', BATCH_ID), ('base_date', BASE_DATE), ('brand', BRAND), ('template_version', TEMPLATE_VERSION),
    ('input_rows', len(ROWS)),
    ('input_by_group', {g: GROUPS[g]['count'] for g in GROUPS}),
    ('prevalidation', OrderedDict([
        ('pass_rows', len(passed)), ('quarantined_rows', len(pre_q)), ('pass_rate_pct', pct1(len(passed), len(ROWS))),
        ('warning_rows', len(warning_rows)), ('warning_pass_rows', len(warning_pass)), ('warning_quarantined_rows', len(warning_quar)),
        ('error_counts', dict(sorted(error_counts.items()))),
    ])),
    ('ean_example', OrderedDict([
        ('ean', CONFLICT_EAN), ('base12', CONFLICT_EAN[:12]), ('weighted_sum', weighted), ('check_digit', int(CONFLICT_EAN[-1])),
        ('formula', '(10-(sum odd positions*1 + even positions*3) mod 10) mod 10'),
    ])),
    ('lots', OrderedDict([
        ('original_candidate_rows', len(passed)),
        ('original_counts', {g: len(valid_by_group[g]) for g in lot_order}),
        ('first_pass_committed_rows', len(first_commit)), ('rollback_rows', len(rollback_rows)),
        ('postwrite_quarantined_rows', len(post_q)), ('replay_rows', len(replay_rows)), ('replay_committed_rows', len(replay_rows)),
    ])),
    ('final', OrderedDict([
        ('created_rows', len(final_success)), ('quarantined_rows', len(final_quarantine)), ('residual_rows', 0),
        ('creation_success_rate_pct', pct1(len(final_success), len(ROWS))),
        ('candidate_commit_rate_pct', pct1(len(final_success), len(passed))), ('rollback_closure_rate_pct', 100.0),
        ('created_by_group', success_by_group),
        ('identity', '120=108+12; 109=89+20; 20=19+1'),
    ])),
    ('version_approval_channel', OrderedDict([
        ('v1_rows', len(final_success)), ('approval_task_created_rows', len(final_success)),
        ('approval_chain_counts', dict(approval_counts)), ('channel_mapping_cells', channel_cells),
        ('online_mapping_cells', online_cells), ('pos_mapping_cells', pos_cells),
        ('online_effective_from', ONLINE_EFFECTIVE), ('pos_effective_from', POS_EFFECTIVE),
    ])),
    ('conflict', OrderedDict([
        ('snapshot_time', SNAPSHOT_TIME), ('manual_create_time', '2026-04-07 09:47'),
        ('write_conflict_time', '2026-04-07 10:04'), ('ean', CONFLICT_EAN), ('manual_sku', CONFLICT_SKU),
        ('preexisting_snapshot_conflict', {'ean': MASTER_CONFLICT_EAN, 'sku': MASTER_CONFLICT_SKU}),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done;', stats['final']['identity'])
