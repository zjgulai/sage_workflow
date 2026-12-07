#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037384164708150 更新商品主数据（P2 meta_hit=false）
# 场景：棉朵BloomBaby供应商信息变更批量更新；证照到期联动、审批链、生效时间窗、错误隔离与回滚闭环。
import json
import os
import sys
from collections import Counter, OrderedDict
from datetime import date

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
PROJECT = 'SPC-20260420'
DECISION_DATE = date(2026, 4, 20)
BASE_VERSION = 'V12.3'
TARGET_VERSION = 'V12.4'
PROJECTIONS = ['PIM', 'OMS', 'WMS', 'POS']


def dt(text):
    return date.fromisoformat(text)


def iso(d):
    return d.isoformat()


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 128])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


def ean13_check_digit(base12):
    assert len(base12) == 12 and base12.isdigit()
    total = sum(int(ch) * (3 if i % 2 else 1) for i, ch in enumerate(base12))
    return (10 - total % 10) % 10


def make_ean13(seq):
    base12 = '695' + f'{seq:09d}'
    return base12 + str(ean13_check_digit(base12))


def valid_ean13(code):
    return len(code) == 13 and code.isdigit() and int(code[-1]) == ean13_check_digit(code[:12])


def risk_band(expiry, effective):
    days = (expiry - effective).days
    if days < 0:
        return '红', days
    if days <= 30:
        return '橙', days
    if days <= 90:
        return '黄', days
    return '绿', days


# ============ 供应商事件与基础数据 ============
SUPPLIERS = [
    OrderedDict([
        ('event', 'E01'), ('code', 'SUP-FOOD-001'), ('name', '杭州安乳生物科技有限公司'),
        ('new_name', '杭州安乳营养科技有限公司'), ('categories', [('婴幼儿奶粉', 24), ('婴幼儿辅食', 4)]),
        ('risk', '高'), ('window', 'W2'), ('effective', dt('2026-04-25')),
        ('change_type', '供应商更名+食品生产许可续期+合同/结算主体切换'),
        ('license_type', '食品生产许可证'), ('license_old', 'SC10633011024881'), ('license_new', 'SC10633011030577'),
        ('old_expiry', dt('2026-05-10')), ('new_expiry', dt('2031-04-30')), ('field_count', 6),
        ('field_names', '供应商法定名称/证照编号/证照到期日/合同主体/结算主体/发票抬头'),
    ]),
    OrderedDict([
        ('event', 'E02'), ('code', 'SUP-FOOD-002'), ('name', '宁波童膳食品有限公司'),
        ('new_name', '宁波童膳食品有限公司'), ('categories', [('婴幼儿辅食', 18), ('婴童零食', 4)]),
        ('risk', '高'), ('window', 'W2'), ('effective', dt('2026-04-25')),
        ('change_type', '食品生产许可续期+生产地址变更+质量协议换版'),
        ('license_type', '食品生产许可证'), ('license_old', 'SC10633020619342'), ('license_new', 'SC10633020631108'),
        ('old_expiry', dt('2026-04-24')), ('new_expiry', dt('2031-03-31')), ('field_count', 4),
        ('field_names', '证照编号/证照到期日/生产地址/质量协议版本'),
    ]),
    OrderedDict([
        ('event', 'E03'), ('code', 'SUP-DIAPER-003'), ('name', '湖州柔护纸业有限公司'),
        ('new_name', '柔护健康用品（湖州）有限公司'), ('categories', [('纸尿裤/拉拉裤', 26)]),
        ('risk', '中'), ('window', 'W1'), ('effective', dt('2026-04-24')),
        ('change_type', '并购后供应商编码映射+合同主体切换+质量体系证书信息维护'),
        ('license_type', 'ISO9001质量体系证书'), ('license_old', 'ISO9001-CN-24118'), ('license_new', 'ISO9001-CN-24118'),
        ('old_expiry', dt('2026-07-10')), ('new_expiry', dt('2026-07-10')), ('field_count', 5),
        ('field_names', '供应商法定名称/供应商编码映射/合同主体/结算主体/质量体系证书号'),
    ]),
    OrderedDict([
        ('event', 'E04'), ('code', 'SUP-CARE-004'), ('name', '苏州蓓安日化有限公司'),
        ('new_name', '苏州蓓安日化有限公司'), ('categories', [('婴童洗护', 18)]),
        ('risk', '中'), ('window', 'W3'), ('effective', dt('2026-04-27')),
        ('change_type', '化妆品生产许可续期+生产地址细化+质量协议换版'),
        ('license_type', '化妆品生产许可证'), ('license_old', '苏妆20190048'), ('license_new', '苏妆20260019'),
        ('old_expiry', dt('2026-05-16')), ('new_expiry', dt('2028-12-31')), ('field_count', 4),
        ('field_names', '证照编号/证照到期日/生产地址/质量协议版本'),
    ]),
    OrderedDict([
        ('event', 'E05'), ('code', 'SUP-TOY-005'), ('name', '东莞启智玩具有限公司'),
        ('new_name', '东莞启智玩具有限公司'), ('categories', [('玩具', 14), ('出行装备', 6)]),
        ('risk', '中'), ('window', 'W1'), ('effective', dt('2026-04-24')),
        ('change_type', 'CCC证书范围扩展+工厂地址变更'),
        ('license_type', 'CCC强制性产品认证证书'), ('license_old', 'CCC-TOY-2021-88420'), ('license_new', 'CCC-TOY-2026-11735'),
        ('old_expiry', dt('2027-11-30')), ('new_expiry', dt('2030-11-30')), ('field_count', 3),
        ('field_names', 'CCC证书编号/CCC证书到期日/工厂地址'),
    ]),
    OrderedDict([
        ('event', 'E06'), ('code', 'SUP-CBEC-006'), ('name', '香港淳源跨境供应链有限公司'),
        ('new_name', '香港淳源跨境供应链有限公司'), ('categories', [('跨境奶粉', 6), ('跨境洗护', 4), ('跨境喂养用品', 4)]),
        ('risk', '高'), ('window', 'W3'), ('effective', dt('2026-04-27')),
        ('change_type', '海关备案续期+境外发货人信息+保税仓协议更新'),
        ('license_type', '海关跨境电子商务企业备案'), ('license_old', 'CBC-HK-2023-09218'), ('license_new', 'CBC-HK-2026-04577'),
        ('old_expiry', dt('2026-04-26')), ('new_expiry', dt('2027-04-30')), ('field_count', 4),
        ('field_names', '海关备案号/备案到期日/境外发货人/保税仓协议号'),
    ]),
]
SUP_BY_EVENT = {s['event']: s for s in SUPPLIERS}

INVALID_GTIN = {8, 55}
SCOPE_ERROR = {34, 78, 83, 91, 110}
EXP_ERROR = {20, 88, 121}
STATUS_ERROR = {47: '停用', 99: '冻结'}
WINDOW_ERROR = {70}
RUNTIME_FAILURES = {52, 68, 101}

NAME_RULES = {
    '婴幼儿奶粉': ('棉朵婴幼儿配方奶粉', '400g'),
    '婴幼儿辅食': ('棉朵婴幼儿营养米粉', '250g'),
    '婴童零食': ('棉朵婴童米饼溶豆', '80g'),
    '纸尿裤/拉拉裤': ('棉朵柔薄纸尿裤拉拉裤', 'L码'),
    '婴童洗护': ('棉朵婴儿柔润洗护', '300ml'),
    '玩具': ('棉朵启智安抚玩具', '标准款'),
    '出行装备': ('棉朵轻便出行装备', '标准款'),
    '跨境奶粉': ('棉朵跨境婴幼儿奶粉', '800g'),
    '跨境洗护': ('棉朵跨境婴儿洗护', '250ml'),
    '跨境喂养用品': ('棉朵跨境喂养用品', '套装'),
}


def product_name(category, idx):
    base, spec = NAME_RULES[category]
    return f'{base}{idx:02d}款{spec}'


SKU_ROWS = []
seq = 0
for sup in SUPPLIERS:
    for category, count in sup['categories']:
        for idx in range(1, count + 1):
            seq += 1
            gtin = make_ean13(seq)
            if seq in INVALID_GTIN:
                gtin = gtin[:-1] + str((int(gtin[-1]) + 1) % 10)
            lifecycle = STATUS_ERROR.get(seq, '在售')
            promo_lock = seq in WINDOW_ERROR
            evidence_status = '缺失' if seq in EXP_ERROR else '齐备'
            scope_status = '不在新证范围' if seq in SCOPE_ERROR else '覆盖'
            channel_scope = ['线上+门店', '线上', '门店', '跨境渠道'][seq % 4]
            row = OrderedDict([
                ('seq', seq), ('sku', f'BB-SKU-{seq:04d}'), ('product', product_name(category, idx)),
                ('category', category), ('gtin', gtin), ('event', sup['event']), ('supplier_code', sup['code']),
                ('supplier', sup['name']), ('new_supplier', sup['new_name']), ('lifecycle', lifecycle),
                ('inventory', 30 + (seq * 17) % 260), ('channel_scope', channel_scope),
                ('base_version', BASE_VERSION), ('promo_lock', promo_lock), ('evidence_status', evidence_status),
                ('scope_status', scope_status), ('old_expiry', sup['old_expiry']), ('new_expiry', sup['new_expiry']),
                ('effective', sup['effective']), ('window', sup['window']), ('risk_level', sup['risk']),
                ('field_count', sup['field_count']), ('field_names', sup['field_names']),
            ])
            SKU_ROWS.append(row)


def precheck(row):
    if not valid_ean13(row['gtin']):
        return 'ERR-GTIN', 'GTIN校验位错误'
    if row['scope_status'] != '覆盖':
        return 'ERR-SCOPE', '证照范围不覆盖'
    if row['evidence_status'] != '齐备':
        return 'ERR-EXP', '续期证据缺失'
    if row['lifecycle'] != '在售':
        return 'ERR-STATUS', '生命周期状态不允许'
    if row['promo_lock']:
        return 'ERR-WINDOW', '促销冻结窗口冲突'
    return 'PASS', '通过'


for row in SKU_ROWS:
    row['precheck_code'], row['precheck_reason'] = precheck(row)
    row['eligible'] = row['precheck_code'] == 'PASS'
    row['pre_band'], row['pre_days'] = risk_band(row['old_expiry'], row['effective'])
    post_expiry = row['new_expiry'] if row['eligible'] else row['old_expiry']
    row['post_expiry'] = post_expiry
    row['post_band'], row['post_days'] = risk_band(post_expiry, row['effective'])
    row['final_version'] = TARGET_VERSION if row['eligible'] else BASE_VERSION
    row['runtime_failure'] = row['seq'] in RUNTIME_FAILURES
    if not row['eligible']:
        row['exec_status'] = '隔离未执行'
    elif row['runtime_failure']:
        row['exec_status'] = '首轮POS投影超时→行级回滚→W4重放成功'
    else:
        row['exec_status'] = '首轮执行成功'
    row['projection_result'] = '未投影' if not row['eligible'] else '4/4一致'
    row['version_records'] = 0 if not row['eligible'] else (3 if row['runtime_failure'] else 1)

# ============ 汇总与断言 ============
TOTAL_SKU = len(SKU_ROWS)
ELIGIBLE_ROWS = [r for r in SKU_ROWS if r['eligible']]
ERROR_ROWS = [r for r in SKU_ROWS if not r['eligible']]
PASS_COUNT = len(ELIGIBLE_ROWS)
ERROR_COUNT = len(ERROR_ROWS)
ERROR_COUNTS = Counter(r['precheck_reason'] for r in ERROR_ROWS)
VALID_GTIN_COUNT = sum(1 for r in SKU_ROWS if valid_ean13(r['gtin']))
INVALID_GTIN_COUNT = TOTAL_SKU - VALID_GTIN_COUNT
PRE_COUNTS = Counter(r['pre_band'] for r in SKU_ROWS)
POST_COUNTS = Counter(r['post_band'] for r in SKU_ROWS)
PASS_POST_COUNTS = Counter(r['post_band'] for r in ELIGIBLE_ROWS)
CATEGORY_COUNTS = Counter(r['category'] for r in SKU_ROWS)
SUPPLIER_COUNTS = Counter(r['event'] for r in SKU_ROWS)
SUPPLIER_PASS = Counter(r['event'] for r in ELIGIBLE_ROWS)
SUPPLIER_ERROR = Counter(r['event'] for r in ERROR_ROWS)

WINDOWS = [
    ('W1', '2026-04-24 02:00~03:30', ['E03', 'E05'], '中风险非食品供应商先行窗口'),
    ('W2', '2026-04-25 01:30~03:30', ['E01', 'E02'], '高风险食品供应商夜间窗口'),
    ('W3', '2026-04-27 02:00~03:00', ['E04', 'E06'], '洗护与跨境供应商夜间窗口'),
    ('W4', '2026-04-27 03:30~04:00', [], '追赶窗口：仅接收已回滚行重放'),
]
WINDOW_STATS = OrderedDict()
for code, time_range, events, purpose in WINDOWS[:3]:
    rows_all = [r for r in SKU_ROWS if r['event'] in events]
    rows_pass = [r for r in rows_all if r['eligible']]
    runtime = [r for r in rows_pass if r['runtime_failure']]
    WINDOW_STATS[code] = OrderedDict([
        ('time', time_range), ('events', events), ('purpose', purpose), ('candidate', len(rows_all)),
        ('pass', len(rows_pass)), ('isolated', len(rows_all) - len(rows_pass)), ('runtime_failures', len(runtime)),
        ('initial_success', len(rows_pass) - len(runtime)),
    ])
WINDOW_STATS['W4'] = OrderedDict([
    ('time', WINDOWS[3][1]), ('events', []), ('purpose', WINDOWS[3][3]), ('candidate', len(RUNTIME_FAILURES)),
    ('pass', len(RUNTIME_FAILURES)), ('isolated', 0), ('runtime_failures', 0), ('initial_success', len(RUNTIME_FAILURES)),
])

APPROVAL_NODES = {
    '高': [('主数据管家复核', 4), ('类目负责人确认', 8), ('质量合规审核', 12), ('法务/财务审核', 8), ('主数据总监放行', 4)],
    '中': [('主数据管家复核', 4), ('类目负责人确认', 8), ('质量合规审核', 12), ('主数据总监放行', 4)],
}
APPROVAL_TASKS = []
for sup in SUPPLIERS:
    for node_seq, (node, sla) in enumerate(APPROVAL_NODES[sup['risk']], 1):
        conditional = sup['event'] == 'E04' and node in ('质量合规审核', '主数据总监放行')
        APPROVAL_TASKS.append(OrderedDict([
            ('task', f"APR-{sup['event']}-{node_seq:02d}"), ('event', sup['event']), ('supplier', sup['name']),
            ('risk', sup['risk']), ('node_seq', node_seq), ('node', node), ('sla_h', sla),
            ('decision', '附条件通过' if conditional else '通过'),
            ('condition', '证照范围未覆盖SKU必须隔离，不得随批生效' if conditional else '无'),
        ]))
APPROVAL_TOTAL = len(APPROVAL_TASKS)
APPROVAL_CONDITIONAL = sum(1 for t in APPROVAL_TASKS if t['decision'] == '附条件通过')
APPROVAL_UNCONDITIONAL = APPROVAL_TOTAL - APPROVAL_CONDITIONAL

CANDIDATE_FIELD_VALUES = sum(SUPPLIER_COUNTS[s['event']] * s['field_count'] for s in SUPPLIERS)
PLANNED_FIELD_VALUES = sum(SUPPLIER_PASS[s['event']] * s['field_count'] for s in SUPPLIERS)
ISOLATED_FIELD_VALUES = CANDIDATE_FIELD_VALUES - PLANNED_FIELD_VALUES
RUNTIME_FAILURE_COUNT = len(RUNTIME_FAILURES)
INITIAL_SUCCESS = PASS_COUNT - RUNTIME_FAILURE_COUNT
FINAL_SUCCESS = PASS_COUNT
VERSION_RECORDS = sum(r['version_records'] for r in SKU_ROWS)
ROLLBACK_SNAPSHOTS = PASS_COUNT
PROJECTION_CHECKS = PASS_COUNT * len(PROJECTIONS)
WATCH_ROWS = POST_COUNTS['橙'] + POST_COUNTS['黄']
RED_ORANGE_BEFORE = PRE_COUNTS['红'] + PRE_COUNTS['橙']
RED_ORANGE_AFTER = POST_COUNTS['红'] + POST_COUNTS['橙']

assert TOTAL_SKU == 128
assert PASS_COUNT == 115 and ERROR_COUNT == 13
assert VALID_GTIN_COUNT == 126 and INVALID_GTIN_COUNT == 2
assert ERROR_COUNTS['GTIN校验位错误'] == 2
assert ERROR_COUNTS['证照范围不覆盖'] == 5
assert ERROR_COUNTS['续期证据缺失'] == 3
assert ERROR_COUNTS['生命周期状态不允许'] == 2
assert ERROR_COUNTS['促销冻结窗口冲突'] == 1
assert PRE_COUNTS['红'] == 36 and PRE_COUNTS['橙'] == 46 and PRE_COUNTS['黄'] == 26 and PRE_COUNTS['绿'] == 20
assert POST_COUNTS['红'] == 3 and POST_COUNTS['橙'] == 6 and POST_COUNTS['黄'] == 26 and POST_COUNTS['绿'] == 93
assert PASS_POST_COUNTS['绿'] == 91 and PASS_POST_COUNTS['黄'] == 24
assert APPROVAL_TOTAL == 27 and APPROVAL_UNCONDITIONAL == 25 and APPROVAL_CONDITIONAL == 2
assert WINDOW_STATS['W1']['pass'] == 42 and WINDOW_STATS['W2']['pass'] == 46 and WINDOW_STATS['W3']['pass'] == 27
assert WINDOW_STATS['W4']['purpose'] == '追赶窗口：仅接收已回滚行重放'
assert sum(WINDOW_STATS[w]['candidate'] for w in ['W1', 'W2', 'W3']) == TOTAL_SKU
assert INITIAL_SUCCESS == 112 and RUNTIME_FAILURE_COUNT == 3 and FINAL_SUCCESS == 115
assert VERSION_RECORDS == 121 and PROJECTION_CHECKS == 460
assert CANDIDATE_FIELD_VALUES == 574 and PLANNED_FIELD_VALUES == 518 and ISOLATED_FIELD_VALUES == 56

# ============ 附件01 商品主数据基线与供应商绑定 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'SKU主数据基线'
rows = [(r['sku'], r['product'], r['category'], r['gtin'], r['supplier_code'], r['supplier'], r['lifecycle'],
         r['inventory'], r['channel_scope'], r['base_version'], iso(r['old_expiry']), '是' if r['promo_lock'] else '否',
         '有效' if valid_ean13(r['gtin']) else '校验位错误') for r in SKU_ROWS]
fill_sheet(ws, f'{BRAND} · 128个SKU商品主数据基线与供应商绑定（{PROJECT}）',
           ['SKU', '商品名称', '类目', 'EAN-13/GTIN', '供应商编码', '供应商名称', '生命周期', '库存', '渠道范围',
            '基线版本', '旧证照到期日', '促销冻结', '条码复算'], rows,
           [14, 34, 16, 16, 16, 28, 10, 9, 14, 10, 14, 10, 12])
ws = wb.create_sheet('供应商绑定汇总')
rows = []
for sup in SUPPLIERS:
    cats = '；'.join(f'{cat}{cnt}行' for cat, cnt in sup['categories'])
    rows.append((sup['event'], sup['code'], sup['name'], cats, SUPPLIER_COUNTS[sup['event']], sup['risk'],
                 sup['window'], iso(sup['effective']), BASE_VERSION))
rows.append(('合计', '-', '-', '-', TOTAL_SKU, '-', '-', '-', BASE_VERSION))
fill_sheet(ws, '6家供应商与128个SKU绑定勾稽',
           ['事件', '供应商编码', '供应商名称', '绑定类目分布', 'SKU行数', '风险等级', '目标窗口', '计划生效日', '基线版本'],
           rows, [8, 16, 30, 48, 10, 10, 10, 14, 10])
ws = wb.create_sheet('类目分布汇总')
rows = [(cat, cnt, pct1(cnt, TOTAL_SKU)) for cat, cnt in sorted(CATEGORY_COUNTS.items())]
rows.append(('合计', TOTAL_SKU, 100.0))
fill_sheet(ws, 'SKU类目分布（仅作范围勾稽，不做类目迁移）', ['类目', 'SKU行数', '占比%'], rows, [22, 12, 10])
ws = wb.create_sheet('条码校验规则')
check_examples = []
for row in SKU_ROWS:
    if row['seq'] in sorted(INVALID_GTIN):
        expected = ean13_check_digit(row['gtin'][:12])
        check_examples.append((row['sku'], row['gtin'], row['gtin'][:12], expected, row['gtin'][-1], '不一致，进入ERR-GTIN隔离'))
fill_sheet(ws, 'EAN-13/GTIN校验位规则与异常样例',
           ['规则/样例', '内容1', '内容2', '内容3', '内容4', '结论'],
           [('算法', '取前12位；从左起第1/3/5/7/9/11位权重1，第2/4/6/8/10/12位权重3', '加总后取使总和成为10的倍数的数字作为第13位', '逐行复算', '126行有效、2行错误', '错误行不得随批写入')] +
           [(x[0], x[1], '前12位=' + x[2], '应得校验位=' + str(x[3]), '实际第13位=' + str(x[4]), x[5]) for x in check_examples],
           [16, 52, 34, 22, 22, 34])
save(wb, ATT, '附件01_商品主数据基线与供应商绑定.xlsx')

# ============ 附件02 供应商变更申请与证照包 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '变更事件总账'
rows = []
for sup in SUPPLIERS:
    rows.append((sup['event'], sup['code'], sup['name'], sup['new_name'], sup['change_type'], SUPPLIER_COUNTS[sup['event']],
                 sup['risk'], sup['window'], iso(sup['effective']), sup['field_count'], sup['license_type'],
                 iso(sup['old_expiry']), iso(sup['new_expiry'])))
fill_sheet(ws, '6个供应商变更事件总账',
           ['事件', '供应商编码', '原供应商名称', '新供应商名称', '变更类型', 'SKU候选行', '风险等级', '目标窗口', '计划生效日',
            '每行字段数', '证照类型', '旧证照到期日', '新证照到期日'], rows,
           [8, 16, 30, 30, 54, 11, 10, 10, 14, 11, 24, 14, 14])
ws = wb.create_sheet('SKU变更行明细')
rows = [(r['sku'], r['event'], r['supplier_code'], r['category'], r['field_count'], r['field_names'], r['evidence_status'],
         r['scope_status'], r['lifecycle'], '是' if r['promo_lock'] else '否', r['precheck_code'], r['precheck_reason'])
        for r in SKU_ROWS]
fill_sheet(ws, '128行SKU级变更明细与预检输入',
           ['SKU', '事件', '供应商编码', '类目', '字段数', '拟更新字段', '续期证据', '新证范围', '生命周期', '促销冻结', '预检码', '预检结论'],
           rows, [14, 8, 16, 16, 8, 72, 10, 14, 10, 10, 12, 20])
ws = wb.create_sheet('证照包台账')
rows = []
for sup in SUPPLIERS:
    row_errors = SUPPLIER_ERROR[sup['event']]
    evidence_note = '供应商主证照齐备；个别SKU专项证据异常进入隔离' if row_errors else '供应商主证照与SKU专项证据齐备'
    rows.append((sup['event'], sup['license_type'], sup['license_old'], iso(sup['old_expiry']), sup['license_new'],
                 iso(sup['new_expiry']), evidence_note))
fill_sheet(ws, '供应商证照包台账', ['事件', '证照类型', '旧证照编号', '旧到期日', '新证照编号', '新到期日', '证据完整性说明'],
           rows, [8, 28, 24, 14, 24, 14, 66])
ws = wb.create_sheet('字段变更字典')
rows = []
for sup in SUPPLIERS:
    rows.append((sup['event'], sup['field_count'], sup['field_names'], SUPPLIER_COUNTS[sup['event']],
                 SUPPLIER_COUNTS[sup['event']] * sup['field_count'], SUPPLIER_PASS[sup['event']],
                 SUPPLIER_PASS[sup['event']] * sup['field_count']))
rows.append(('合计', '-', '-', TOTAL_SKU, CANDIDATE_FIELD_VALUES, PASS_COUNT, PLANNED_FIELD_VALUES))
fill_sheet(ws, '字段级变更字典与候选/计划字段值勾稽',
           ['事件', '每行字段数', '字段清单', '候选行', '候选字段值', '通过行', '计划字段值'], rows,
           [8, 10, 78, 10, 12, 10, 12])
save(wb, ATT, '附件02_供应商变更申请与证照包.xlsx')

# ============ 附件03 证照到期联动与风控规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '风险分级规则'
fill_sheet(ws, '证照到期四分位联动规则',
           ['等级', '判定规则', '主数据动作', '经营联动', 'watch要求'],
           [('红', '证照到期日早于计划生效日', '未凭有效新证更新前禁止生效', '立即冻结销售与补货', '每日复核，关闭前不得恢复'),
             ('橙', '证照在生效日后0~30天内到期', '有新证且范围覆盖才可更新', '限制补货并提示渠道', '48小时复核续期证据'),
             ('黄', '证照在生效日后31~90天内到期', '允许更新但保留风险提示', '正常销售，控制新增备货', '90天watch，到期前30天升级'),
             ('绿', '证照在生效日后超过90天到期', '允许正常更新', '正常经营', '例行年度复核')],
           [8, 48, 42, 42, 44])
ws = wb.create_sheet('SKU证照到期测算')
rows = [(r['sku'], r['event'], r['category'], iso(r['old_expiry']), r['pre_days'], r['pre_band'],
         '是' if r['eligible'] else '否', iso(r['post_expiry']), r['post_days'], r['post_band'],
         '随批更新后按新证风险联动' if r['eligible'] else '隔离行沿用旧证风险并执行限制') for r in SKU_ROWS]
fill_sheet(ws, '128行SKU证照到期联动测算',
           ['SKU', '事件', '类目', '旧证照到期日', '旧证距生效天数', '变更前等级', '是否通过预检', '生效后证照到期日',
            '新证距生效天数', '变更后等级', '联动说明'], rows,
           [14, 8, 16, 14, 14, 12, 12, 16, 14, 12, 56])
ws = wb.create_sheet('联动处置矩阵')
rows = []
for band in ['红', '橙', '黄', '绿']:
    rows.append((band, PRE_COUNTS[band], POST_COUNTS[band], POST_COUNTS[band] - PRE_COUNTS[band],
                 {'红': '立即冻结销售与补货，未补证不得恢复', '橙': '限制补货，48小时复核续期证据',
                  '黄': '纳入90天watch，到期前30天升级', '绿': '正常经营'}[band]))
rows.append(('合计', TOTAL_SKU, TOTAL_SKU, 0, '128行四档分布前后均闭合'))
fill_sheet(ws, '变更前后证照风险分布与处置', ['等级', '变更前行数', '变更后行数', '变化', '处置动作'], rows,
           [8, 12, 12, 10, 76])
ws = wb.create_sheet('制度依据')
fill_sheet(ws, '供应商证照与主数据联动制度依据',
           ['依据', '适用内容', '本题使用方式'],
           [('棉朵BloomBaby供应商准入与证照管理制度', '食品、化妆品、玩具CCC、跨境备案等供应商证照必须有效且范围覆盖在售SKU', '作为红/橙/黄/绿联动与补证隔离的内部制度依据'),
             ('棉朵BloomBaby商品主数据治理规范', '供应商、证照、合同、结算、生产地址等关键字段变更必须审批、留痕、排期并可回滚', '作为版本、审批、窗口、快照和投影核验依据'),
             ('食品经营与婴幼儿配方食品供应商管理要求', '食品类供应商许可证照应在有效期内且生产范围覆盖对应商品', 'E01/E02高风险审批与到期联动'),
             ('化妆品质量安全管理要求', '化妆品生产许可证和实际生产范围应覆盖婴童洗护商品', 'E04范围不匹配行隔离'),
             ('强制性产品认证管理要求', 'CCC目录内玩具和出行用品应持有效证书且证书范围覆盖型号', 'E05范围扩展与型号核对'),
             ('跨境电子商务进口监管要求', '跨境企业备案、境外发货人和保税仓协议信息需准确', 'E06高风险审批与海关备案续期')],
           [38, 70, 54])
save(wb, ATT, '附件03_证照到期联动与风控规则.xlsx')

# ============ 附件04 审批链与权限矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '审批链矩阵'
fill_sheet(ws, '供应商主数据变更审批链矩阵',
           ['风险等级', '适用事件', '节点链', '节点数', '放行条件'],
           [('高', 'E01/E02/E06', '主数据管家复核→类目负责人确认→质量合规审核→法务/财务审核→主数据总监放行', 5,
              '5/5节点完成；证照与合同证据齐备；目标窗口未触发blackout'),
             ('中', 'E03/E04/E05', '主数据管家复核→类目负责人确认→质量合规审核→主数据总监放行', 4,
              '4/4节点完成；范围不匹配SKU已隔离；目标窗口未触发blackout')],
           [10, 18, 88, 10, 70])
ws = wb.create_sheet('审批任务明细')
rows = [(t['task'], t['event'], t['supplier'], t['risk'], t['node_seq'], t['node'], t['sla_h'], t['decision'], t['condition'])
        for t in APPROVAL_TASKS]
fill_sheet(ws, '27项审批任务明细（全部完成）',
           ['任务号', '事件', '供应商', '风险', '节点序号', '审批节点', 'SLA小时', '结论', '附加条件'], rows,
           [14, 8, 30, 8, 10, 20, 10, 14, 58])
ws = wb.create_sheet('权限与职责分离')
fill_sheet(ws, '主数据批量变更权限与职责分离',
           ['角色', '允许动作', '禁止动作', '职责分离控制'],
           [('采购申请方', '提交供应商变更申请与合同/证照材料', '审批本人申请；直接写入商品主数据', '申请与审批分离'),
             ('主数据管家', '复核字段差异、执行预检、准备批量作业', '修改审批结论；跳过错误隔离', '执行前复核，执行中无权改规则'),
             ('类目负责人', '确认SKU范围、生命周期和促销冻结影响', '修改证照证据；审批供应商资质合规性', '经营范围确认与质量合规分离'),
             ('质量合规', '审核证照有效性、范围覆盖和到期联动', '执行主数据写入；批准无证据豁免', '质量放行与系统执行分离'),
             ('法务/财务', '审核合同主体、结算主体、发票与并购文件', '修改商品条码或类目属性', '高风险事件专属控制'),
             ('主数据总监', '最终放行或退回批量作业', '绕过前置节点直接放行', '最终放行依赖前置节点齐备'),
             ('PIM/MDM执行工程师', '按审批令牌执行窗口写入、核验和行级回滚', '扩大批次范围；手工修改失败行', '执行范围由审批令牌锁定')],
           [20, 52, 52, 48])
ws = wb.create_sheet('放行门禁')
fill_sheet(ws, '批量变更放行门禁核验',
           ['门禁', '要求', '实际结果', '结论'],
           [('审批任务', '高风险3事件×5节点+中风险3事件×4节点=27项', f'{APPROVAL_TOTAL}/27完成；{APPROVAL_UNCONDITIONAL}项通过，{APPROVAL_CONDITIONAL}项附条件通过', '满足'),
             ('预检通过', '仅预检PASS行进入窗口', f'{PASS_COUNT}/128通过，{ERROR_COUNT}/128隔离', '满足'),
             ('职责分离', '申请、审批、执行三角色不得重叠', '矩阵已锁定，无兼任冲突', '满足'),
             ('窗口条件', '避开交易高峰、促销冻结和系统维护blackout', 'W1~W3夜间窗口可用；1行促销冲突已隔离', '满足'),
             ('回滚准备', '每行写入前必须有快照与回滚脚本', f'{ROLLBACK_SNAPSHOTS}份快照已生成', '满足')],
           [18, 52, 62, 12])
save(wb, ATT, '附件04_审批链与权限矩阵.xlsx')

# ============ 附件05 生效时间窗与回滚规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '生效时间窗'
rows = []
for code, time_range, events, purpose in WINDOWS:
    st = WINDOW_STATS[code]
    rows.append((code, time_range, '/'.join(events) if events else '重放E03/E05失败行', purpose,
                 st['candidate'], st['pass'], st['isolated'], st['runtime_failures'], st['initial_success']))
fill_sheet(ws, 'W1~W4生效时间窗与行数勾稽',
           ['窗口', '时间', '事件', '用途', '候选行', '预检通过行', '隔离行', '首轮回滚行', '首轮成功/重放成功'], rows,
           [8, 26, 22, 52, 10, 12, 10, 12, 18])
ws = wb.create_sheet('批量执行规则')
fill_sheet(ws, '供应商主数据批量执行与错误隔离规则',
           ['环节', '规则', '失败处理'],
           [('范围冻结', '窗口开始前锁定审批令牌内的SKU清单，禁止临时加行', '新增行进入下一批次'),
             ('预检', '按GTIN→证照范围→续期证据→生命周期→促销冻结顺序校验', '任一失败即隔离，不阻断其他行'),
             ('快照', '写入前记录原字段值、版本号、审批令牌、执行人和时间戳', '快照失败则该行不写入'),
             ('写入', '仅写入供应商、证照、合同、结算、生产地址、CCC或海关备案字段', '越权字段写入触发整行回滚'),
             ('投影核验', '逐行核验PIM/OMS/WMS/POS四个投影', '任一投影失败触发行级回滚'),
             ('重放', '已回滚行只允许进入W4追赶窗口，不引入新范围', '重放失败则保持V12.3并升级事故'),
             ('核销', '最终生效行=首轮成功+重放成功；隔离行另行修复闭环', '核销不平不得关闭项目')],
           [18, 84, 58])
ws = wb.create_sheet('回滚与核销规则')
fill_sheet(ws, '版本快照、行级回滚与核销恒等式',
           ['项目', '规则/恒等式', '本项目数值'],
           [('版本基线', '全部候选行写入前均为V12.3', f'{TOTAL_SKU}行'),
             ('计划快照', '每个预检通过行创建1份回滚快照', f'{ROLLBACK_SNAPSHOTS}份'),
             ('首轮成功', '预检通过行-首轮回滚行', f'{PASS_COUNT}-{RUNTIME_FAILURE_COUNT}={INITIAL_SUCCESS}行'),
             ('重放成功', '首轮回滚行在W4重放并核验成功', f'{RUNTIME_FAILURE_COUNT}/{RUNTIME_FAILURE_COUNT}行'),
             ('最终生效', '首轮成功+重放成功', f'{INITIAL_SUCCESS}+{RUNTIME_FAILURE_COUNT}={FINAL_SUCCESS}行'),
             ('版本迁移记录', '112个首轮成功行×1条+3个回滚重放行×3条', f'{INITIAL_SUCCESS}×1+{RUNTIME_FAILURE_COUNT}×3={VERSION_RECORDS}条'),
             ('投影核验', '最终生效行×PIM/OMS/WMS/POS四投影', f'{FINAL_SUCCESS}×4={PROJECTION_CHECKS}个'),
             ('隔离行版本', '隔离行不写入，保持V12.3', f'{ERROR_COUNT}行')],
           [20, 82, 40])
ws = wb.create_sheet('核验KPI与监控')
fill_sheet(ws, '上线后核验KPI与监控规则',
           ['KPI', '公式/口径', '目标', '频率', '越线动作'],
           [('KPI-01预检隔离修复率', '已修复并重入预检隔离行/13行', 'T+7达到100%或有批准的延期原因', '日报', '逾期升级采购与质量负责人'),
             ('KPI-02红色SKU销售冻结执行率', '红色冻结SKU数/3行', '100%', '日报', '任一可售立即下架并事故复盘'),
             ('KPI-03审批留痕完整率', '留痕审批任务/27项', '100%', '上线前/复核', '缺失则不得关闭项目'),
             ('KPI-04版本一致率', '目标版本V12.4生效行/115行', '100%', 'T+1/T+7', '不一致行回滚重放'),
             ('KPI-05投影一致率', '一致投影点/460个', '100%', 'T+1/T+7', '不一致投影禁止开放销售'),
             ('KPI-06回滚成功率', '成功回滚行/3行', '100%', '事件级', '失败则启动主数据事故'),
             ('KPI-07证照watch建档率', '已建档watch行/32行（橙6+黄26）', '100%', '周报', '漏建档补建并复核责任人'),
             ('KPI-08主数据变更差错率', '确认差错字段值/518个计划字段值', '0%', '周报', '>0即冻结后续批次')],
           [28, 54, 26, 14, 58])
save(wb, ATT, '附件05_生效时间窗与回滚规则.xlsx')

# ============ 交付物：供应商主数据批量变更执行方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '方案总览'
kv_sheet(ws, f'{BRAND} · 供应商主数据批量变更执行方案（{PROJECT}）', [
    ('任务边界', '只做供应商维度商品主数据变更；不做类目迁移、不重映射属性模板、不调整前台类目树。'),
    ('范围', f'6家供应商、{TOTAL_SKU}个SKU候选行；分布为28+22+26+18+20+14={TOTAL_SKU}。'),
    ('预检', f'{PASS_COUNT}行通过、{ERROR_COUNT}行隔离；隔离构成2+5+3+2+1={ERROR_COUNT}。'),
    ('证照联动', f'变更前红{PRE_COUNTS["红"]}/橙{PRE_COUNTS["橙"]}/黄{PRE_COUNTS["黄"]}/绿{PRE_COUNTS["绿"]}；变更后红{POST_COUNTS["红"]}/橙{POST_COUNTS["橙"]}/黄{POST_COUNTS["黄"]}/绿{POST_COUNTS["绿"]}。'),
    ('审批', f'{APPROVAL_TOTAL}项审批任务完成；{APPROVAL_UNCONDITIONAL}项无条件通过、{APPROVAL_CONDITIONAL}项附条件通过。'),
    ('执行', f'计划{PASS_COUNT}行，首轮{INITIAL_SUCCESS}行成功，{RUNTIME_FAILURE_COUNT}行行级回滚后W4重放成功，最终{FINAL_SUCCESS}/{PASS_COUNT}生效。'),
    ('版本与投影', f'{VERSION_RECORDS}条版本迁移记录；{ROLLBACK_SNAPSHOTS}份快照；{PROJECTION_CHECKS}/{PROJECTION_CHECKS}个PIM/OMS/WMS/POS投影一致。'),
    ('残余风险', f'红{POST_COUNTS["红"]}行禁售禁补、橙{POST_COUNTS["橙"]}行限补并watch、黄{POST_COUNTS["黄"]}行90天watch。'),
])
ws = wb.create_sheet('变更范围与SKU勾稽')
rows = []
for sup in SUPPLIERS:
    cats = '；'.join(f'{cat}{cnt}' for cat, cnt in sup['categories'])
    rows.append((sup['event'], sup['code'], sup['name'], cats, SUPPLIER_COUNTS[sup['event']], SUPPLIER_PASS[sup['event']],
                 SUPPLIER_ERROR[sup['event']], sup['field_count'], SUPPLIER_PASS[sup['event']] * sup['field_count'],
                 sup['window'], sup['risk']))
rows.append(('合计', '-', '-', '-', TOTAL_SKU, PASS_COUNT, ERROR_COUNT, '-', PLANNED_FIELD_VALUES, '-', '-'))
fill_sheet(ws, '供应商维度变更范围与SKU勾稽',
           ['事件', '供应商编码', '供应商', '类目分布', '候选行', '通过行', '隔离行', '每行字段数', '计划字段值', '窗口', '风险'],
           rows, [8, 16, 30, 54, 10, 10, 10, 11, 12, 8, 8])
ws = wb.create_sheet('证照到期联动评估')
rows = []
for band in ['红', '橙', '黄', '绿']:
    rows.append((band, PRE_COUNTS[band], POST_COUNTS[band], POST_COUNTS[band] - PRE_COUNTS[band],
                 {'红': '立即冻结销售与补货', '橙': '限制补货，48小时复核续期证据', '黄': '90天watch，到期前30天升级', '绿': '正常经营'}[band]))
rows.append(('合计', TOTAL_SKU, TOTAL_SKU, 0, f'红橙风险由{RED_ORANGE_BEFORE}行降至{RED_ORANGE_AFTER}行；watch合计{WATCH_ROWS}行'))
fill_sheet(ws, '证照到期变更前后分布与联动处置', ['等级', '变更前', '变更后', '变化', '处置'], rows, [8, 10, 10, 10, 82])
ws = wb.create_sheet('审批链与放行决策')
rows = []
for sup in SUPPLIERS:
    nodes = APPROVAL_NODES[sup['risk']]
    cond = sum(1 for t in APPROVAL_TASKS if t['event'] == sup['event'] and t['decision'] == '附条件通过')
    rows.append((sup['event'], sup['risk'], len(nodes), '→'.join(x[0] for x in nodes), len(nodes) - cond, cond,
                 '放行' if cond == 0 else '附条件放行：范围不匹配行隔离'))
rows.append(('合计', '-', APPROVAL_TOTAL, '-', APPROVAL_UNCONDITIONAL, APPROVAL_CONDITIONAL, '27/27完成后允许排程'))
fill_sheet(ws, '审批链与放行决策汇总', ['事件', '风险', '节点数', '节点链', '无条件通过', '附条件通过', '放行结论'],
           rows, [8, 8, 9, 78, 12, 12, 46])
ws = wb.create_sheet('生效时间窗排程')
rows = []
for code, time_range, events, purpose in WINDOWS:
    st = WINDOW_STATS[code]
    rows.append((code, time_range, '/'.join(events) if events else 'W1回滚行重放', purpose, st['pass'],
                 st['runtime_failures'], st['initial_success'],
                 '冻结范围→复核审批令牌→创建快照→写入→投影核验→释放冻结'))
fill_sheet(ws, '生效时间窗与执行顺序', ['窗口', '时间', '事件', '用途', '执行行数', '回滚行', '首轮/重放成功', '固定执行顺序'],
           rows, [8, 26, 20, 48, 10, 10, 14, 76])
ws = wb.create_sheet('批量执行清单')
rows = [(r['sku'], r['event'], r['supplier_code'], r['category'], r['window'], r['exec_status'], r['final_version'],
         r['projection_result'], iso(r['post_expiry']), r['post_band']) for r in ELIGIBLE_ROWS]
fill_sheet(ws, '115行批量执行清单（最终全部生效）',
           ['SKU', '事件', '供应商编码', '类目', '窗口', '执行状态', '最终版本', '投影结果', '生效后证照到期日', '证照等级'],
           rows, [14, 8, 16, 16, 8, 44, 10, 12, 16, 10])
ws = wb.create_sheet('错误行隔离与修复')
repair_owner = {
    'GTIN校验位错误': ('数据管家', '24小时内回源修正条码并重算校验位'),
    '证照范围不覆盖': ('采购+质量合规', '3个工作日内补齐范围覆盖证据'),
    '续期证据缺失': ('质量合规', '2个工作日内核验续期原件'),
    '生命周期状态不允许': ('类目负责人', '确认淘汰或恢复后再决定是否变更'),
    '促销冻结窗口冲突': ('电商运营+数据管家', '促销版本解锁后重入预检'),
}
rows = [(r['sku'], r['event'], r['category'], r['precheck_code'], r['precheck_reason'], repair_owner[r['precheck_reason']][0],
         repair_owner[r['precheck_reason']][1], r['base_version'], '修复后重新预检，不得直接写入') for r in ERROR_ROWS]
fill_sheet(ws, '13行错误隔离与修复闭环',
           ['SKU', '事件', '类目', '错误码', '错误原因', '责任方', '修复SLA/动作', '保持版本', '重入条件'], rows,
           [14, 8, 16, 14, 22, 20, 54, 10, 42])
ws = wb.create_sheet('版本留痕与回滚闭环')
fill_sheet(ws, '版本迁移、回滚与投影核验闭环', ['项目', '数值', '算式/说明'],
           [('候选行', TOTAL_SKU, '6家供应商行数合计'),
             ('预检通过行', PASS_COUNT, '128-13=115'),
             ('最终生效行', FINAL_SUCCESS, '首轮112+重放3=115'),
             ('保持V12.3隔离行', ERROR_COUNT, '13行未写入'),
             ('版本迁移记录', VERSION_RECORDS, '112×1+3×3=121'),
             ('回滚快照', ROLLBACK_SNAPSHOTS, '每个通过行1份'),
             ('行级回滚', RUNTIME_FAILURE_COUNT, 'W1 POS投影超时3行'),
             ('回滚成功率', '100%', '3/3'),
             ('投影核验点', PROJECTION_CHECKS, '115×4=460'),
             ('投影一致率', '100%', '460/460')],
           [26, 16, 80])
ws = wb.create_sheet('上线后核验KPI')
fill_sheet(ws, '上线后T+1~T+14核验KPI', ['KPI', '目标/当前', '口径', '越线动作'],
           [('预检隔离修复率', 'T+7达到100%或有批准延期', '已修复并重入预检隔离行/13行', '逾期升级采购与质量负责人'),
             ('红色SKU销售冻结执行率', '100%', '红色冻结SKU数/3行', '任一可售立即下架并事故复盘'),
             ('审批留痕完整率', '100%', '27/27项审批任务留痕', '缺失则不得关闭项目'),
             ('版本一致率', '100%', '115/115行生效为V12.4', '不一致行回滚重放'),
             ('投影一致率', '100%', '460/460个投影一致', '不一致投影禁止开放销售'),
             ('回滚成功率', '100%', '3/3行回滚成功', '失败则启动主数据事故'),
             ('证照watch建档率', '100%', '32/32行（橙6+黄26）建档', '漏建档补建并复核责任人'),
             ('主数据变更差错率', '0%', '确认差错字段值/518个计划字段值', '>0即冻结后续批次')],
           [30, 28, 62, 58])
save(wb, DEL, '棉朵BloomBaby供应商主数据批量变更执行方案.xlsx')

# ============ stats.json ============
supplier_stats = OrderedDict()
for sup in SUPPLIERS:
    supplier_stats[sup['event']] = OrderedDict([
        ('supplier_code', sup['code']), ('supplier', sup['name']), ('candidate_rows', SUPPLIER_COUNTS[sup['event']]),
        ('pass_rows', SUPPLIER_PASS[sup['event']]), ('isolated_rows', SUPPLIER_ERROR[sup['event']]),
        ('field_count_per_row', sup['field_count']),
        ('planned_field_values', SUPPLIER_PASS[sup['event']] * sup['field_count']),
        ('window', sup['window']), ('effective_date', iso(sup['effective'])),
        ('old_expiry', iso(sup['old_expiry'])), ('new_expiry', iso(sup['new_expiry'])),
    ])

stats = OrderedDict([
    ('brand', BRAND), ('project', PROJECT), ('decision_date', iso(DECISION_DATE)),
    ('scope', OrderedDict([
        ('supplier_count', len(SUPPLIERS)), ('candidate_sku_rows', TOTAL_SKU),
        ('supplier_row_distribution', OrderedDict((s['event'], SUPPLIER_COUNTS[s['event']]) for s in SUPPLIERS)),
        ('category_distribution', OrderedDict(sorted(CATEGORY_COUNTS.items()))),
    ])),
    ('gtin', OrderedDict([
        ('algorithm', 'EAN-13前12位从左起奇数位权重1、偶数位权重3，校验位使总和成为10的倍数'),
        ('valid_rows', VALID_GTIN_COUNT), ('invalid_rows', INVALID_GTIN_COUNT),
    ])),
    ('precheck', OrderedDict([
        ('pass_rows', PASS_COUNT), ('isolated_rows', ERROR_COUNT),
        ('isolated_by_reason', OrderedDict((k, ERROR_COUNTS[k]) for k in ['GTIN校验位错误', '证照范围不覆盖', '续期证据缺失', '生命周期状态不允许', '促销冻结窗口冲突'])),
        ('pass_rate_pct', pct1(PASS_COUNT, TOTAL_SKU)),
    ])),
    ('license_risk', OrderedDict([
        ('before', OrderedDict((k, PRE_COUNTS[k]) for k in ['红', '橙', '黄', '绿'])),
        ('after', OrderedDict((k, POST_COUNTS[k]) for k in ['红', '橙', '黄', '绿'])),
        ('pass_rows_after', OrderedDict((k, PASS_POST_COUNTS[k]) for k in ['红', '橙', '黄', '绿'])),
        ('red_orange_before', RED_ORANGE_BEFORE), ('red_orange_after', RED_ORANGE_AFTER),
        ('watch_rows_after', WATCH_ROWS),
    ])),
    ('approval', OrderedDict([
        ('high_risk_events', 3), ('medium_risk_events', 3), ('high_nodes_per_event', 5), ('medium_nodes_per_event', 4),
        ('total_tasks', APPROVAL_TOTAL), ('unconditional_pass', APPROVAL_UNCONDITIONAL), ('conditional_pass', APPROVAL_CONDITIONAL),
    ])),
    ('windows', WINDOW_STATS),
    ('execution', OrderedDict([
        ('planned_rows', PASS_COUNT), ('initial_success_rows', INITIAL_SUCCESS), ('runtime_failure_rows', RUNTIME_FAILURE_COUNT),
        ('replayed_success_rows', RUNTIME_FAILURE_COUNT), ('final_success_rows', FINAL_SUCCESS),
        ('final_success_rate_pct', pct1(FINAL_SUCCESS, PASS_COUNT)),
    ])),
    ('fields', OrderedDict([
        ('candidate_field_values', CANDIDATE_FIELD_VALUES), ('planned_field_values', PLANNED_FIELD_VALUES),
        ('isolated_field_values', ISOLATED_FIELD_VALUES), ('by_event', supplier_stats),
    ])),
    ('version_projection', OrderedDict([
        ('base_version', BASE_VERSION), ('target_version', TARGET_VERSION), ('target_rows', FINAL_SUCCESS),
        ('isolated_rows_stay_base', ERROR_COUNT), ('version_records', VERSION_RECORDS),
        ('rollback_snapshots', ROLLBACK_SNAPSHOTS), ('rollback_success', RUNTIME_FAILURE_COUNT),
        ('projection_targets', PROJECTIONS), ('projection_checks', PROJECTION_CHECKS), ('projection_consistent', PROJECTION_CHECKS),
    ])),
    ('identity', '128=28+22+26+18+20+14; 128=115+13; 13=2+5+3+2+1; 128=36+46+26+20=3+6+26+93; 27=3×5+3×4=25+2; 115=42+46+27; 115=112+3; 121=112×1+3×3; 460=115×4; 518=156+80+120+56+54+52'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done;', stats['identity'])
