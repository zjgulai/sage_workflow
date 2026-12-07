#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467139378998 核验商品条码唯一性（P1 meta_hit=true）
# 场景：棉朵BloomBaby 新供应商入库批次条码核验；EAN-13校验位+跨库重复冲突+分片回滚闭环。

import json
import os
import sys
from calendar import monthrange
from collections import defaultdict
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

TID = '7709037467139378998'
BATCH_ID = 'NB-2026-1130-A'
CHECK_DATE = date(2026, 11, 30)
VERSION_NO = 'MDM-BARCODE-2026.11.30-v1'
N_ROWS = 450
CHUNK_SIZE = 25
N_CHUNKS = 18
ERP_BASE_ROWS = 1040
PLATFORM_BASE_ROWS = 620
POS_BASE_ROWS = 380

CATEGORIES = ['纸尿裤', '奶粉', '辅食', '洗护', '玩具', '出行装备']
CHANNELS = ['天猫旗舰店', '京东自营', '抖音旗舰店', '微信小程序']

SUPPLIERS = [
    {'code': 'SUP-NB01', 'name': '杭州安初母婴用品有限公司', 'short': '安初', 'start': 1, 'end': 105, 'prefix': '692031478'},
    {'code': 'SUP-NB02', 'name': '宁波棉初智造有限公司', 'short': '棉初', 'start': 106, 'end': 210, 'prefix': '693482116'},
    {'code': 'SUP-NB03', 'name': '厦门贝安供应链有限公司', 'short': '贝安', 'start': 211, 'end': 315, 'prefix': '694517228'},
    {'code': 'SUP-NB04', 'name': '深圳童趣智造有限公司', 'short': '童趣', 'start': 316, 'end': 450, 'prefix': '695826334'},
]

# 缺陷注入行号。除 ERP_ACTIVE 与 ONLINE_ACTIVE 中前4行有意重叠外，其余集合互不相交。
EMPTY_ROWS = [5, 83, 151, 229, 307, 388]
LENGTH_ROWS = [11, 47, 96, 174, 252, 331, 367, 414]
ILLEGAL_ROWS = [17, 59, 122, 188, 266, 343, 402]
INTERNAL_ROWS = [23, 71, 134, 205, 279]
CHECK_ROWS = [29, 37, 65, 77, 109, 117, 143, 157, 181, 197, 223, 239, 257, 289, 313, 349, 373, 407]
PREFIX_MISMATCH_ROWS = [31, 68, 104, 139, 176, 211, 247, 283, 319, 355]
EVIDENCE_FAIL_ROWS = [41, 89, 127, 163, 199, 236, 301, 379]
EVIDENCE_MISSING_ROWS = EVIDENCE_FAIL_ROWS[:4]
EVIDENCE_EXPIRED_ROWS = EVIDENCE_FAIL_ROWS[4:]

DUPLICATE_GROUPS = [
    {'id': 'DUP-G1', 'rows': (115, 133), 'category': '纸尿裤', 'names': ('棉初云柔纸尿裤L码58片', '棉初云柔纸尿裤XL码52片')},
    {'id': 'DUP-G2', 'rows': (242, 260), 'category': '奶粉', 'names': ('贝安幼儿配方奶粉3段800g', '贝安幼儿配方奶粉3段900g')},
    {'id': 'DUP-G3', 'rows': (75, 93), 'category': '辅食', 'names': ('安初高铁米粉原味225g', '安初胡萝卜米粉225g')},
    {'id': 'DUP-G4', 'rows': (352, 370), 'category': '洗护', 'names': ('童趣婴儿洗发沐浴露300ml', '童趣婴儿洗发沐浴露500ml')},
    {'id': 'DUP-G5', 'rows': (161, 179), 'category': '玩具', 'names': ('棉初硅胶牙胶蓝色款', '棉初硅胶牙胶绿色款')},
    {'id': 'DUP-G6', 'rows': (6, 18), 'category': '出行装备', 'names': ('安初轻便折叠婴儿推车石墨灰', '安初轻便折叠婴儿推车迷雾蓝')},
]
DUPLICATE_ROWS = sorted(x for g in DUPLICATE_GROUPS for x in g['rows'])

ERP_ACTIVE_ROWS = [7, 34, 62, 101, 132, 169, 218, 244, 287, 338]
ONLINE_ACTIVE_ROWS = [7, 34, 62, 101, 45, 86, 124, 173, 226, 271, 315, 382]
POS_ACTIVE_ROWS = [15, 54, 113, 155, 191, 233, 299, 361]
ERP_FROZEN_ROWS = [26, 74, 140, 208, 274, 346]
ERP_CONDITIONAL_ROWS = [58, 148, 264, 398]
ERP_PLATFORM_OVERLAP_ROWS = sorted(set(ERP_ACTIVE_ROWS) & set(ONLINE_ACTIVE_ROWS))

RULES = [
    ('R-01', '条码制式与原始值', '对外销售商品条码必须为EAN-13；不得为空；BB-INT等内部编码不得作为销售条码；原始字符串不得静默清洗。'),
    ('R-02', 'EAN-13校验位', '前12位从左到右权重1,3交替求和，校验位=(10-(加权和 mod 10)) mod 10；校验位错误即无效条码。'),
    ('R-03', '格式与长度', '条码必须为13位数字；空格、连字符、字母均属非法字符；12位或14位不得自动补零或截断。'),
    ('R-04', '证据链', '每行须有有效GS1证书或品牌/经销授权，证书覆盖核验日，且申报条码前缀与授权前缀一致；缺失、过期、不一致均隔离。'),
    ('R-05', '批内唯一', '同一批次内同一EAN-13不得映射多个SKU或变体；重复组全部行冻结，不得择一放行。'),
    ('R-06', 'ERP唯一', '不得与ERP在售或冻结SKU使用的条码冲突；冲突时保留既有主数据，新供应商行冻结。'),
    ('R-07', '停售复用冻结期', 'ERP停售条码未满24个月不得复用；超过24个月也只允许进入条件复用审批，不得自动放行。'),
    ('R-08', '渠道一致性', '不得与天猫旗舰店、京东自营、抖音旗舰店、微信小程序Active刊登条码映射到不同商品；命中即P0。'),
    ('R-09', '门店POS一致性', '不得与线下门店POS在售PLU条码冲突；命中即P0。'),
    ('R-10', '冲突证据优先级', '跨系统证据展示顺序为ERP主数据、渠道Active、门店POS；优先级只用于证据呈现，不用于放行任何冲突行。'),
    ('R-11', '条件复用审批', '超期复用须有供应商复用申请、主数据主管初审、商品合规专员复审，并写入版本号、复用原因和生效时间窗；未批准前保持条件冻结。'),
    ('R-12', '分片隔离与回滚', '25行一个事务片；结构、证据、批内缺陷预隔离；staging写入遇致命跨库冲突整片回滚；清洁行隔离后重放，回滚日志必须闭环。'),
]

DEFECT_LABELS = {
    'EMPTY_BARCODE': '空条码',
    'LENGTH_INVALID': '长度非法',
    'ILLEGAL_CHAR': '非法字符',
    'INTERNAL_CODE_MISUSE': '内部码误用',
    'CHECK_DIGIT_ERROR': 'EAN-13校验位错误',
    'EVIDENCE_PREFIX_MISMATCH': '证据前缀不一致',
    'EVIDENCE_MISSING': '证据缺失',
    'EVIDENCE_EXPIRED': '证据过期',
    'BATCH_DUPLICATE': '批内重复',
    'ERP_ACTIVE_CONFLICT': 'ERP在售冲突',
    'ERP_FREEZE_CONFLICT': 'ERP停售冻结期冲突',
    'ERP_REUSE_APPROVAL_REQUIRED': 'ERP超期复用待审批',
    'CHANNEL_ACTIVE_CONFLICT': '平台Active冲突',
    'POS_ACTIVE_CONFLICT': '门店POS在售冲突',
}
PRE_ISOLATION_CODES = {
    'EMPTY_BARCODE', 'LENGTH_INVALID', 'ILLEGAL_CHAR', 'INTERNAL_CODE_MISUSE', 'CHECK_DIGIT_ERROR',
    'EVIDENCE_PREFIX_MISMATCH', 'EVIDENCE_MISSING', 'EVIDENCE_EXPIRED', 'BATCH_DUPLICATE',
}
ACTIVE_CONFLICT_CODES = {'ERP_ACTIVE_CONFLICT', 'CHANNEL_ACTIVE_CONFLICT', 'POS_ACTIVE_CONFLICT'}
FATAL_CROSS_CODES = ACTIVE_CONFLICT_CODES | {'ERP_FREEZE_CONFLICT'}
CONDITIONAL_CODE = 'ERP_REUSE_APPROVAL_REQUIRED'


def ean_parts(payload12):
    if len(payload12) != 12 or not payload12.isdigit():
        raise ValueError(f'EAN-13 payload必须为12位数字: {payload12}')
    weighted_sum = sum((1 if i % 2 == 0 else 3) * int(d) for i, d in enumerate(payload12))
    check_digit = (10 - weighted_sum % 10) % 10
    return weighted_sum, check_digit


def make_ean(prefix9, seq):
    payload = f'{prefix9}{seq:03d}'
    weighted_sum, check_digit = ean_parts(payload)
    return payload + str(check_digit)


def make_generic_ean(prefix6, seq):
    payload = f'{prefix6}{seq:06d}'
    weighted_sum, check_digit = ean_parts(payload)
    return payload + str(check_digit)


def add_months(d, months):
    m = d.month - 1 + months
    y = d.year + m // 12
    mo = m % 12 + 1
    day = min(d.day, monthrange(y, mo)[1])
    return date(y, mo, day)


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def supplier_for_line(line):
    for sup in SUPPLIERS:
        if sup['start'] <= line <= sup['end']:
            return sup
    raise ValueError(line)


def product_info(category, seq, short, line):
    base = {
        '纸尿裤': ('云柔纸尿裤', ['NB62片', 'S68片', 'M64片', 'L58片', 'XL52片', 'XXL46片']),
        '奶粉': ('婴幼儿配方奶粉', ['1段800g', '2段800g', '3段800g', '3段900g', '4段700g', '羊奶粉800g']),
        '辅食': ('营养辅食', ['高铁米粉225g', '果泥100g×4', '碎碎面200g', '泡芙42g', '肉酥80g', '磨牙棒96g']),
        '洗护': ('婴儿洗护', ['洗发沐浴露300ml', '润肤乳200ml', '护臀膏50g', '洗衣液1L', '面霜50g', '桃子水200ml']),
        '玩具': ('益智玩具', ['硅胶牙胶', '布书套装', '早教积木', '安抚玩偶', '叠叠乐', '音乐健身架']),
        '出行装备': ('出行装备', ['折叠推车', '安全座椅', '妈咪包', '婴儿背带', '车载遮阳帘', '便携餐椅']),
    }[category]
    spec = base[1][(line // len(CATEGORIES) + seq // len(CATEGORIES)) % len(base[1])]
    return f'{short}{base[0]}{spec}', spec


def generate_candidates():
    rows = []
    seqs = defaultdict(int)
    for line in range(1, N_ROWS + 1):
        sup = supplier_for_line(line)
        seqs[sup['code']] += 1
        seq = seqs[sup['code']]
        category = CATEGORIES[(line - 1) % len(CATEGORIES)]
        product, variant = product_info(category, seq, sup['short'], line)
        barcode = make_ean(sup['prefix'], seq)
        chunk = (line - 1) // CHUNK_SIZE + 1
        rows.append({
            'line_no': line,
            'chunk': chunk,
            'chunk_id': f'TX{chunk:02d}',
            'supplier_code': sup['code'],
            'supplier_name': sup['name'],
            'supplier_short': sup['short'],
            'supplier_seq': seq,
            'supplier_sku': f'{sup["code"]}-{seq:04d}',
            'category': category,
            'product_name': product,
            'variant': variant,
            'barcode': barcode,
            'base_valid_barcode': barcode,
            'barcode_type': 'EAN-13',
            'first_channel': CHANNELS[(line - 1) % len(CHANNELS)],
            'cost': round(18 + (line % 37) * 2.35 + (line % 5) * 0.4, 2),
            'moq': 100 + (line % 6) * 50,
            'launch_date': '2026-12-15',
            'duplicate_group': '',
        })

    for line in PREFIX_MISMATCH_ROWS:
        rows[line - 1]['barcode'] = make_generic_ean('690999', line)

    for group in DUPLICATE_GROUPS:
        a, b = group['rows']
        ra = rows[a - 1]
        rb = rows[b - 1]
        assert ra['category'] == group['category'] and rb['category'] == group['category']
        rb['barcode'] = ra['barcode']
        ra['product_name'], rb['product_name'] = group['names']
        ra['variant'] = group['names'][0].split('纸尿裤')[-1] if '纸尿裤' in group['names'][0] else group['names'][0][-8:]
        rb['variant'] = group['names'][1].split('纸尿裤')[-1] if '纸尿裤' in group['names'][1] else group['names'][1][-8:]
        ra['duplicate_group'] = group['id']
        rb['duplicate_group'] = group['id']

    for line in EMPTY_ROWS:
        rows[line - 1]['barcode'] = ''
    for idx, line in enumerate(LENGTH_ROWS):
        raw = rows[line - 1]['base_valid_barcode']
        rows[line - 1]['barcode'] = raw[:-1] if idx % 2 == 0 else raw + '0'
    for idx, line in enumerate(ILLEGAL_ROWS):
        raw = rows[line - 1]['base_valid_barcode']
        rows[line - 1]['barcode'] = raw[:6] + (' ' if idx % 2 == 0 else '-') + raw[6:]
    for line in INTERNAL_ROWS:
        rows[line - 1]['barcode'] = f'BB-INT-{line:05d}'
    for line in CHECK_ROWS:
        raw = rows[line - 1]['barcode']
        wrong = (int(raw[-1]) + 1) % 10
        rows[line - 1]['barcode'] = raw[:-1] + str(wrong)
    return rows


def generate_evidence(candidates):
    rows = []
    for c in candidates:
        line = c['line_no']
        sup = supplier_for_line(line)
        if line in EVIDENCE_MISSING_ROWS:
            status = '缺失'
            cert = ''
            start = ''
            end = ''
            owner = ''
        elif line in EVIDENCE_EXPIRED_ROWS:
            status = '过期'
            cert = f'GS1-{sup["code"]}-2024-EXP'
            start = '2024-01-01'
            end = '2026-10-31' if line % 2 else '2026-09-30'
            owner = sup['name']
        else:
            status = '有效'
            cert = f'GS1-{sup["code"]}-2026-01'
            start = '2025-01-01'
            end = '2027-12-31'
            owner = sup['name']
        rows.append({
            'line_no': line,
            'supplier_code': sup['code'],
            'supplier_name': sup['name'],
            'supplier_sku': c['supplier_sku'],
            'declared_barcode': c['barcode'],
            'evidence_type': 'GS1厂商识别代码证书',
            'certificate_id': cert,
            'authorized_prefix': sup['prefix'],
            'certificate_owner': owner,
            'valid_from': start,
            'valid_to': end,
            'evidence_status': status,
            'evidence_file': f'{sup["code"]}_barcode_authorization_2026.pdf' if status != '缺失' else '',
        })
    return rows


def generate_erp(candidates):
    rows = []
    for i in range(1, ERP_BASE_ROWS + 1):
        mod = i % 100
        if mod < 76:
            status = '在售'
            stop = ''
        elif mod < 94:
            status = '停售'
            stop = f'202{3 + (i % 3)}-{(i % 12) + 1:02d}-{(i % 27) + 1:02d}'
        else:
            status = '冻结'
            stop = ''
        cat = CATEGORIES[i % len(CATEGORIES)]
        rows.append({
            'erp_sku': f'ERP-{i:05d}',
            'product_name': f'棉朵既有{cat}商品{i:04d}',
            'category': cat,
            'barcode': make_generic_ean('697110', i),
            'status': status,
            'stop_date': stop,
            'owner': '棉朵BloomBaby',
            'last_sync': '2026-11-29',
            'conflict_kind': '',
            'candidate_line': '',
        })

    def append_conflict(line, idx, kind, status, stop_date=''):
        c = candidates[line - 1]
        existing_cat = CATEGORIES[(CATEGORIES.index(c['category']) + 2) % len(CATEGORIES)]
        rows.append({
            'erp_sku': f'ERP-CFL-{kind.upper()}{idx:02d}',
            'product_name': f'ERP既有{existing_cat}冲突品{idx:02d}',
            'category': existing_cat,
            'barcode': c['barcode'],
            'status': status,
            'stop_date': stop_date,
            'owner': '棉朵BloomBaby',
            'last_sync': '2026-11-29',
            'conflict_kind': kind,
            'candidate_line': line,
        })

    for idx, line in enumerate(ERP_ACTIVE_ROWS, 1):
        append_conflict(line, idx, 'active', '在售')
    frozen_dates = ['2026-05-18', '2025-12-20', '2026-02-11', '2025-09-30', '2026-07-01', '2025-11-05']
    for idx, (line, stop) in enumerate(zip(ERP_FROZEN_ROWS, frozen_dates), 1):
        append_conflict(line, idx, 'frozen', '停售', stop)
    reusable_dates = ['2023-04-15', '2024-02-10', '2023-11-25', '2024-08-19']
    for idx, (line, stop) in enumerate(zip(ERP_CONDITIONAL_ROWS, reusable_dates), 1):
        append_conflict(line, idx, 'reusable', '停售', stop)
    return rows


def generate_platform(candidates):
    rows = []
    for i in range(1, PLATFORM_BASE_ROWS + 1):
        rows.append({
            'platform': CHANNELS[i % len(CHANNELS)],
            'listing_id': f'LST-{i:05d}',
            'title': f'既有平台商品{i:05d}',
            'barcode': make_generic_ean('698220', i),
            'status': 'Active' if i % 5 else 'Inactive',
            'erp_sku': f'ERP-{(i % ERP_BASE_ROWS) + 1:05d}',
            'last_sync': '2026-11-29',
            'conflict_kind': '',
            'candidate_line': '',
        })
    for idx, line in enumerate(ONLINE_ACTIVE_ROWS, 1):
        c = candidates[line - 1]
        rows.append({
            'platform': CHANNELS[(idx - 1) % len(CHANNELS)],
            'listing_id': f'LST-CFL-{idx:02d}',
            'title': f'平台Active冲突刊登{idx:02d}',
            'barcode': c['barcode'],
            'status': 'Active',
            'erp_sku': f'ERP-EXT-{idx:03d}',
            'last_sync': '2026-11-29',
            'conflict_kind': 'active',
            'candidate_line': line,
        })
    return rows


def generate_pos(candidates):
    rows = []
    for i in range(1, POS_BASE_ROWS + 1):
        rows.append({
            'store_code': f'SH{(i % 36) + 1:03d}',
            'pos_plu': f'PLU{i:05d}',
            'product_name': f'门店既有商品{i:05d}',
            'barcode': make_generic_ean('699310', i),
            'status': '在售' if i % 6 else '停售',
            'last_sale_date': f'2026-11-{(i % 28) + 1:02d}',
            'conflict_kind': '',
            'candidate_line': '',
        })
    for idx, line in enumerate(POS_ACTIVE_ROWS, 1):
        c = candidates[line - 1]
        rows.append({
            'store_code': f'SH{100 + idx:03d}',
            'pos_plu': f'PLU-CFL-{idx:02d}',
            'product_name': f'门店POS冲突商品{idx:02d}',
            'barcode': c['barcode'],
            'status': '在售',
            'last_sale_date': '2026-11-28',
            'conflict_kind': 'active',
            'candidate_line': line,
        })
    return rows


def index_by(rows, key):
    out = defaultdict(list)
    for r in rows:
        out[r[key]].append(r)
    return out


def add_defect(row, code):
    if code not in row['defects']:
        row['defects'].append(code)


def evaluate(candidates, evidence_rows, erp_rows, platform_rows, pos_rows):
    evidence = {r['line_no']: r for r in evidence_rows}
    erp_idx = index_by(erp_rows, 'barcode')
    platform_idx = index_by(platform_rows, 'barcode')
    pos_idx = index_by(pos_rows, 'barcode')

    for row in candidates:
        line = row['line_no']
        raw = row['barcode']
        row['evidence'] = evidence[line]
        row['defects'] = []
        row['check_info'] = {'payload': '', 'weighted_sum': '', 'expected_digit': '', 'actual_digit': '', 'result': '无法复算'}
        row['erp_hits'] = []
        row['platform_hits'] = []
        row['pos_hits'] = []

        if raw == '':
            add_defect(row, 'EMPTY_BARCODE')
        elif raw.startswith('BB-INT'):
            add_defect(row, 'INTERNAL_CODE_MISUSE')
        elif not raw.isdigit():
            add_defect(row, 'ILLEGAL_CHAR')
        elif len(raw) != 13:
            add_defect(row, 'LENGTH_INVALID')
        else:
            payload = raw[:12]
            weighted_sum, expected = ean_parts(payload)
            actual = int(raw[-1])
            ok = actual == expected
            row['check_info'] = {
                'payload': payload,
                'weighted_sum': weighted_sum,
                'expected_digit': expected,
                'actual_digit': actual,
                'result': '通过' if ok else '校验位错误',
            }
            if not ok:
                add_defect(row, 'CHECK_DIGIT_ERROR')

        valid_ean = len(raw) == 13 and raw.isdigit() and not any(
            x in row['defects'] for x in ['EMPTY_BARCODE', 'INTERNAL_CODE_MISUSE', 'ILLEGAL_CHAR', 'LENGTH_INVALID', 'CHECK_DIGIT_ERROR']
        )
        row['valid_ean'] = valid_ean

        if valid_ean:
            ev = row['evidence']
            authorized = {s['prefix'] for s in SUPPLIERS if s['code'] == row['supplier_code']}
            if ev['evidence_status'] == '缺失':
                add_defect(row, 'EVIDENCE_MISSING')
            elif ev['evidence_status'] == '过期':
                add_defect(row, 'EVIDENCE_EXPIRED')
            elif raw[:9] not in authorized or ev['authorized_prefix'] not in authorized or raw[:9] != ev['authorized_prefix']:
                add_defect(row, 'EVIDENCE_PREFIX_MISMATCH')

    # 批内重复只统计本身合法的EAN-13，空值/非法值不参与重复分组。
    valid_barcode_idx = defaultdict(list)
    for row in candidates:
        if row['valid_ean']:
            valid_barcode_idx[row['barcode']].append(row)
    for barcode, rows in valid_barcode_idx.items():
        if len(rows) > 1:
            for row in rows:
                add_defect(row, 'BATCH_DUPLICATE')

    for row in candidates:
        if not row['valid_ean']:
            continue
        barcode = row['barcode']
        row['erp_hits'] = erp_idx.get(barcode, [])
        row['platform_hits'] = platform_idx.get(barcode, [])
        row['pos_hits'] = pos_idx.get(barcode, [])

        for hit in row['erp_hits']:
            if hit['status'] in ('在售', '冻结'):
                add_defect(row, 'ERP_ACTIVE_CONFLICT')
            elif hit['status'] == '停售' and hit['stop_date']:
                stop = date.fromisoformat(hit['stop_date'])
                if CHECK_DATE < add_months(stop, 24):
                    add_defect(row, 'ERP_FREEZE_CONFLICT')
                else:
                    add_defect(row, 'ERP_REUSE_APPROVAL_REQUIRED')
        if any(h['status'] == 'Active' for h in row['platform_hits']):
            add_defect(row, 'CHANNEL_ACTIVE_CONFLICT')
        if any(h['status'] == '在售' for h in row['pos_hits']):
            add_defect(row, 'POS_ACTIVE_CONFLICT')

    for row in candidates:
        defects = set(row['defects'])
        row['pre_isolated'] = bool(defects & PRE_ISOLATION_CODES)
        row['active_conflict'] = bool(defects & ACTIVE_CONFLICT_CODES)
        row['fatal_cross'] = bool(defects & FATAL_CROSS_CODES)
        row['conditional_only'] = defects == {CONDITIONAL_CODE}
        row['auto_pass'] = not defects
        row['hard_isolated'] = bool(defects) and not row['conditional_only']
        if 'BATCH_DUPLICATE' in defects or row['active_conflict']:
            row['priority'] = 'P0'
            row['action'] = '冻结新行，保留既有主数据/批内整组退回，供应商重新分配GTIN'
            row['owner'] = '商品主数据专员+采购部+供应商'
            row['deadline'] = '2026-12-02 18:00'
        elif row['conditional_only']:
            row['priority'] = 'P2'
            row['action'] = '条件冻结，发起停售条码复用审批；批准前不得入库'
            row['owner'] = '供应商+主数据主管+商品合规专员'
            row['deadline'] = '2026-12-05 12:00'
        elif row['hard_isolated']:
            row['priority'] = 'P1'
            row['action'] = '退回供应商更正条码/补齐有效证据，或等待冻结期届满后复审'
            row['owner'] = '商品主数据专员+供应商'
            row['deadline'] = '2026-12-04 12:00'
        else:
            row['priority'] = '合格'
            row['action'] = '核验通过，允许写入生产商品主数据'
            row['owner'] = '商品主数据专员'
            row['deadline'] = '2026-12-05 18:00'
        row['defect_label'] = '；'.join(DEFECT_LABELS[x] for x in row['defects']) if row['defects'] else '无缺陷'
        if row['auto_pass']:
            row['final_status'] = '直接入库'
        elif row['conditional_only']:
            row['final_status'] = '条件冻结'
        else:
            row['final_status'] = '硬隔离'


def count_defect(candidates, code):
    return sum(1 for r in candidates if code in r['defects'])


def rows_with(candidates, pred):
    return [r for r in candidates if pred(r)]


def compute_summary(candidates):
    counts = {code: count_defect(candidates, code) for code in DEFECT_LABELS}
    active_rows = rows_with(candidates, lambda r: r['active_conflict'])
    fatal_cross_rows = rows_with(candidates, lambda r: r['fatal_cross'])
    conditional_rows = rows_with(candidates, lambda r: r['conditional_only'])
    cross_rows = rows_with(candidates, lambda r: bool(set(r['defects']) & (FATAL_CROSS_CODES | {CONDITIONAL_CODE})))
    pre_rows = rows_with(candidates, lambda r: r['pre_isolated'])
    hard_rows = rows_with(candidates, lambda r: r['hard_isolated'])
    pass_rows = rows_with(candidates, lambda r: r['auto_pass'])
    p0_rows = rows_with(candidates, lambda r: r['priority'] == 'P0')
    p1_rows = rows_with(candidates, lambda r: r['priority'] == 'P1')
    p2_rows = rows_with(candidates, lambda r: r['priority'] == 'P2')
    return {
        'counts': counts,
        'format_rows': sum(counts[c] for c in ['EMPTY_BARCODE', 'LENGTH_INVALID', 'ILLEGAL_CHAR', 'INTERNAL_CODE_MISUSE', 'CHECK_DIGIT_ERROR']),
        'evidence_rows': sum(counts[c] for c in ['EVIDENCE_PREFIX_MISMATCH', 'EVIDENCE_MISSING', 'EVIDENCE_EXPIRED']),
        'duplicate_rows': counts['BATCH_DUPLICATE'],
        'active_rows': active_rows,
        'fatal_cross_rows': fatal_cross_rows,
        'conditional_rows': conditional_rows,
        'cross_rows': cross_rows,
        'pre_rows': pre_rows,
        'hard_rows': hard_rows,
        'pass_rows': pass_rows,
        'p0_rows': p0_rows,
        'p1_rows': p1_rows,
        'p2_rows': p2_rows,
    }


def compute_chunks(candidates):
    chunks = []
    for chunk in range(1, N_CHUNKS + 1):
        rows = [r for r in candidates if r['chunk'] == chunk]
        pre_rows = [r for r in rows if r['pre_isolated']]
        stage_rows = [r for r in rows if not r['pre_isolated']]
        fatal_rows = [r for r in rows if r['fatal_cross']]
        cond_rows = [r for r in rows if r['conditional_only']]
        clean_rows = [r for r in rows if r['auto_pass']]
        hit = bool(fatal_rows)
        rollback_rows = len(stage_rows) if hit else 0
        first_success = 0 if hit else len(clean_rows)
        replay_success = len(clean_rows) if hit else 0
        chunks.append({
            'chunk': chunk,
            'chunk_id': f'TX{chunk:02d}',
            'line_start': rows[0]['line_no'],
            'line_end': rows[-1]['line_no'],
            'total_rows': len(rows),
            'pre_isolated_rows': len(pre_rows),
            'staging_attempt_rows': len(stage_rows),
            'fatal_conflict_rows': len(fatal_rows),
            'conditional_rows': len(cond_rows),
            'rollback_rows': rollback_rows,
            'first_write_success_rows': first_success,
            'clean_replay_rows': replay_success,
            'final_status': '致命冲突整片回滚，清洁行重放' if hit else '无致命冲突，清洁行首次写入',
        })
    return chunks


def validate_expected(summary, chunks):
    c = summary['counts']
    assert len(summary['pass_rows']) == 340
    assert len(summary['hard_rows']) == 106
    assert len(summary['conditional_rows']) == 4
    assert len(summary['pre_rows']) == 74
    assert summary['format_rows'] == 44
    assert summary['evidence_rows'] == 18
    assert len(summary['active_rows']) == 26
    assert len(summary['fatal_cross_rows']) == 32
    assert len(summary['cross_rows']) == 36
    assert len(summary['p0_rows']) == 38
    assert len(summary['p1_rows']) == 68
    assert len(summary['p2_rows']) == 4
    assert c['EMPTY_BARCODE'] == 6 and c['LENGTH_INVALID'] == 8 and c['ILLEGAL_CHAR'] == 7
    assert c['INTERNAL_CODE_MISUSE'] == 5 and c['CHECK_DIGIT_ERROR'] == 18
    assert c['EVIDENCE_PREFIX_MISMATCH'] == 10 and c['EVIDENCE_MISSING'] == 4 and c['EVIDENCE_EXPIRED'] == 4
    assert c['BATCH_DUPLICATE'] == 12
    assert c['ERP_ACTIVE_CONFLICT'] == 10 and c['CHANNEL_ACTIVE_CONFLICT'] == 12 and c['POS_ACTIVE_CONFLICT'] == 8
    assert c['ERP_FREEZE_CONFLICT'] == 6 and c['ERP_REUSE_APPROVAL_REQUIRED'] == 4
    assert sum(x['staging_attempt_rows'] for x in chunks) == 376
    assert sum(x['rollback_rows'] for x in chunks) == 329
    assert sum(x['first_write_success_rows'] for x in chunks) == 47
    assert sum(x['clean_replay_rows'] for x in chunks) == 293


def build_attachment1(candidates):
    wb, ws = new_book()
    ws.title = '批次明细'
    rows = [(
        r['line_no'], r['chunk_id'], r['supplier_code'], r['supplier_name'], r['supplier_sku'], r['category'],
        r['product_name'], r['variant'], r['barcode'], r['barcode_type'], r['first_channel'], r['cost'], r['moq'], r['launch_date'],
    ) for r in candidates]
    write_table(ws, f'棉朵BloomBaby · 新供应商入库条码批次{BATCH_ID}（450行）',
                ['行号', '事务片', '供应商编码', '供应商名称', '供应商SKU', '类目', '商品名称', '规格/变体', '申报条码', '条码类型', '拟上岗渠道', '供货价(元)', 'MOQ', '计划上架日'],
                rows, [9, 10, 13, 28, 16, 12, 34, 18, 18, 12, 16, 12, 10, 14])

    ws = wb.create_sheet('分片控制')
    rows = []
    for chunk in range(1, N_CHUNKS + 1):
        start = (chunk - 1) * CHUNK_SIZE + 1
        end = min(N_ROWS, chunk * CHUNK_SIZE)
        rows.append((f'TX{chunk:02d}', start, end, end - start + 1, '25行事务片；staging写入遇致命跨库冲突整片回滚', 'staging_barcode_nb_20261130'))
    write_table(ws, '批次事务片控制（附件04 R-12）', ['事务片', '起始行', '结束行', '行数', '事务控制', 'staging表'], rows, [10, 10, 10, 10, 66, 32])

    ws = wb.create_sheet('字段口径')
    rows = [
        ('申报条码', '供应商原始申报字符串；核验时不得静默清洗或补零'),
        ('事务片', '25行一个事务片；本批450行恰为18片'),
        ('供应商SKU', '供应商侧货号，不作为主数据唯一键'),
        ('拟上岗渠道', '首次计划刊登渠道，不改变条码全渠道唯一性要求'),
    ]
    write_table(ws, '字段口径', ['字段', '说明'], rows, [20, 100])
    save_wb(wb, os.path.join(ATT, '附件01_新供应商入库条码批次.xlsx'))


def build_attachment2(erp_rows):
    wb, ws = new_book()
    ws.title = 'ERP条码主数据'
    rows = [(
        r['erp_sku'], r['product_name'], r['category'], r['barcode'], r['status'], r['stop_date'], r['owner'], r['last_sync'],
    ) for r in erp_rows]
    write_table(ws, f'棉朵BloomBaby · ERP现存条码主数据（{len(erp_rows)}条，2026-11-29快照）',
                ['ERP_SKU', '商品名称', '类目', '条码', '状态', '停售日期', '条码归属', '最后同步日'], rows,
                [15, 34, 12, 18, 10, 14, 18, 14])

    ws = wb.create_sheet('停售复用台账')
    stopped = [r for r in erp_rows if r['status'] == '停售']
    rows = []
    for r in stopped:
        stop = date.fromisoformat(r['stop_date'])
        reusable_date = add_months(stop, 24).isoformat()
        state = '冻结期内' if CHECK_DATE < date.fromisoformat(reusable_date) else '超过24个月'
        rows.append((r['erp_sku'], r['product_name'], r['barcode'], r['stop_date'], reusable_date, state))
    write_table(ws, 'ERP停售条码24个月复用冻结台账', ['ERP_SKU', '商品名称', '条码', '停售日期', '满24个月日期', '基准日状态'], rows,
                [16, 34, 18, 14, 16, 14])

    ws = wb.create_sheet('字段口径')
    rows = [
        ('状态=在售/冻结', '占用条码，禁止新供应商行复用'),
        ('状态=停售', '须按停售日期计算24个月冻结期；满24个月也不自动放行'),
        ('条码归属', '既有条码归棉朵BloomBaby主数据域管理；ERP为主数据系统记录'),
    ]
    write_table(ws, '字段口径', ['字段', '说明'], rows, [22, 100])
    save_wb(wb, os.path.join(ATT, '附件02_ERP现存条码主数据.xlsx'))


def build_attachment3(platform_rows, pos_rows):
    wb, ws = new_book()
    ws.title = '平台刊登条码库'
    rows = [(r['platform'], r['listing_id'], r['title'], r['barcode'], r['status'], r['erp_sku'], r['last_sync']) for r in platform_rows]
    write_table(ws, f'棉朵BloomBaby · 平台刊登条码库（{len(platform_rows)}行，2026-11-29快照）',
                ['平台', '刊登ID', '标题', '条码', '状态', 'ERP映射SKU', '最后同步日'], rows,
                [16, 15, 34, 18, 10, 15, 14])

    ws = wb.create_sheet('门店POS条码库')
    rows = [(r['store_code'], r['pos_plu'], r['product_name'], r['barcode'], r['status'], r['last_sale_date']) for r in pos_rows]
    write_table(ws, f'棉朵BloomBaby · 门店POS条码库（{len(pos_rows)}行，2026-11-29快照）',
                ['门店编码', 'POS_PLU', '商品名称', '条码', '状态', '最后销售日'], rows,
                [12, 15, 34, 18, 10, 14])

    ws = wb.create_sheet('渠道字段口径')
    rows = [
        ('平台Active', '当前可被消费者下单的刊登；Inactive不参与活跃冲突判定'),
        ('POS在售', '门店当前可扫码销售PLU；停售PLU不参与活跃冲突判定'),
        ('ERP映射SKU', '平台侧保留的ERP映射证据；冲突行仍须回到ERP主数据核验'),
    ]
    write_table(ws, '渠道字段口径', ['字段', '说明'], rows, [22, 100])
    save_wb(wb, os.path.join(ATT, '附件03_渠道与门店条码库.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '核验规则'
    write_table(ws, '棉朵BloomBaby · 新供应商条码核验与冲突处置规则（2026-11-30版）',
                ['规则编号', '规则名称', '规则内容'], RULES, [12, 22, 120])

    ws = wb.create_sheet('冲突处置矩阵')
    rows = [
        ('批内重复', 'P0', '两行均冻结，供应商重新分配GTIN后整组重报', '商品主数据专员+采购部+供应商', '2026-12-02 18:00'),
        ('ERP/平台/POS活跃冲突', 'P0', '保留既有主数据，新供应商行冻结并换码', '商品主数据专员+供应商', '2026-12-02 18:00'),
        ('格式/校验位/证据缺陷', 'P1', '退回供应商更正条码或补齐有效授权', '商品主数据专员+供应商', '2026-12-04 12:00'),
        ('ERP停售未满24个月', 'P1', '冻结期内不得复用；届满后复审', '商品主数据专员', '2026-12-04 12:00'),
        ('ERP停售超过24个月', 'P2', '条件冻结；完成复用审批后才可入库', '供应商+主数据主管+商品合规专员', '2026-12-05 12:00'),
    ]
    write_table(ws, '冲突处置矩阵', ['情形', '优先级', '处置动作', '责任角色', '完成时限'], rows, [28, 10, 70, 42, 20])

    ws = wb.create_sheet('审批链与生效窗')
    rows = [
        ('步骤1', '供应商提交复用申请', '说明原ERP SKU、停售日期、复用原因、无旧库存/旧刊登证明', '供应商', '2026-12-03 12:00'),
        ('步骤2', '主数据主管初审', '核对24个月冻结期、批内唯一性、跨库无活跃冲突', '主数据主管', '2026-12-04 12:00'),
        ('步骤3', '商品合规专员复审', '核对证据链、版本留痕、生效窗口和回滚预案', '商品合规专员', '2026-12-05 12:00'),
        ('生效窗', VERSION_NO, '审批通过后生效时间窗为2026-12-06 00:00~2026-12-13 00:00；未批准前条件冻结', '系统', '2026-12-06 00:00'),
    ]
    write_table(ws, '条件复用审批链与生效时间窗', ['节点', '动作/版本', '要求', '责任角色', '时限'], rows, [12, 30, 88, 30, 20])

    ws = wb.create_sheet('分片回滚SOP')
    rows = [
        ('S1', '预隔离', '结构、证据、批内重复缺陷行不进入staging写入'),
        ('S2', 'staging写入', '每事务片25行，同一事务片内原子提交'),
        ('S3', '致命冲突回滚', '任一行命中ERP/平台/POS活跃冲突或ERP冻结期冲突，整片回滚'),
        ('S4', '行级隔离', '从回滚片中隔离致命冲突行和条件冻结行'),
        ('S5', '清洁行重放', '回滚片内无缺陷行进入重放队列，重放成功后写入生产主数据'),
        ('S6', '闭环审计', 'staging待写=回滚行+首次写入行；回滚行=致命冲突+条件冻结+清洁重放行'),
    ]
    write_table(ws, '分片隔离与回滚SOP', ['步骤', '节点', '要求'], rows, [10, 22, 100])
    save_wb(wb, os.path.join(ATT, '附件04_条码核验与冲突处置规则.xlsx'))


def build_attachment5(evidence_rows):
    wb, ws = new_book()
    ws.title = '供应商授权前缀'
    rows = [(s['code'], s['name'], s['prefix'], f'GS1-{s["code"]}-2026-01', '2025-01-01', '2027-12-31', '有效') for s in SUPPLIERS]
    write_table(ws, '供应商条码授权前缀登记', ['供应商编码', '供应商名称', '授权9位前缀', '主证书编号', '有效期起', '有效期止', '状态'], rows,
                [14, 30, 16, 24, 14, 14, 10])

    ws = wb.create_sheet('条码证据明细')
    rows = [(
        r['line_no'], r['supplier_code'], r['supplier_sku'], r['declared_barcode'], r['evidence_type'], r['certificate_id'],
        r['authorized_prefix'], r['certificate_owner'], r['valid_from'], r['valid_to'], r['evidence_status'], r['evidence_file'],
    ) for r in evidence_rows]
    write_table(ws, '新供应商批次逐行条码证据明细（450行）',
                ['行号', '供应商编码', '供应商SKU', '申报条码', '证据类型', '证书编号', '授权前缀', '证书主体', '有效期起', '有效期止', '证据状态', '证据文件'],
                rows, [9, 14, 16, 18, 24, 24, 14, 30, 14, 14, 12, 42])

    ws = wb.create_sheet('证据字段口径')
    rows = [
        ('授权9位前缀', '本批次按供应商授权的9位厂商识别代码核验；申报条码前9位必须一致'),
        ('证据状态=缺失', '未提供可审计证书或授权文件'),
        ('证据状态=过期', '证书有效期止早于核验基准日2026-11-30'),
    ]
    write_table(ws, '证据字段口径', ['字段', '说明'], rows, [24, 100])
    save_wb(wb, os.path.join(ATT, '附件05_供应商条码证据与授权.xlsx'))


def compress_nums(nums):
    nums = sorted(nums)
    if not nums:
        return ''
    parts = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
            continue
        parts.append(str(start) if start == prev else f'{start}-{prev}')
        start = prev = n
    parts.append(str(start) if start == prev else f'{start}-{prev}')
    return '、'.join(parts)


def build_deliverable(candidates, erp_rows, platform_rows, pos_rows, summary, chunks):
    wb, ws = new_book()
    ws.title = '核验总览'
    pass_n = len(summary['pass_rows'])
    hard_n = len(summary['hard_rows'])
    cond_n = len(summary['conditional_rows'])
    pre_n = len(summary['pre_rows'])
    fatal_n = len(summary['fatal_cross_rows'])
    rollback_n = sum(x['rollback_rows'] for x in chunks)
    first_n = sum(x['first_write_success_rows'] for x in chunks)
    replay_n = sum(x['clean_replay_rows'] for x in chunks)
    rows = [
        ('核验基准日', CHECK_DATE.isoformat(), '批次NB-2026-1130-A；4家新供应商'),
        ('批次总行数', N_ROWS, '附件01批次明细'),
        ('直接入库', pass_n, '无缺陷行；含首次写入与清洁重放'),
        ('硬隔离', hard_n, f'P0 {len(summary["p0_rows"])}+P1 {len(summary["p1_rows"])}'),
        ('条件冻结', cond_n, 'ERP停售超过24个月复用候选，审批前不入库'),
        ('总账闭环', f'{N_ROWS}={pass_n}+{hard_n}+{cond_n}', '450=340+106+4'),
        ('预隔离', pre_n, f'结构/校验位{summary["format_rows"]}+证据{summary["evidence_rows"]}+批内重复{summary["duplicate_rows"]}'),
        ('跨库冲突唯一行', len(summary['cross_rows']), '活跃26+冻结期6+条件复用4'),
        ('staging待写', N_ROWS - pre_n, f'{N_ROWS}-{pre_n}=376'),
        ('staging回滚', rollback_n, '第1~16片因致命冲突整片回滚'),
        ('首次写入', first_n, '第17~18片无致命冲突'),
        ('清洁重放', replay_n, '回滚片内无缺陷行'),
        ('入库闭环', f'{pass_n}={first_n}+{replay_n}', '340=47+293'),
        ('回滚片分解', f'{rollback_n}={fatal_n}+{cond_n}+{replay_n}', '329=32+4+293'),
    ]
    write_table(ws, '新供应商条码批量核验总览', ['指标', '数值', '口径/算式'], rows, [28, 26, 86])

    ws = wb.create_sheet('EAN13复算明细')
    rows = []
    for r in candidates:
        ci = r['check_info']
        rows.append((r['line_no'], r['chunk_id'], r['supplier_code'], r['supplier_sku'], r['barcode'], ci['payload'], ci['weighted_sum'], ci['expected_digit'], ci['actual_digit'], ci['result'], r['defect_label']))
    write_table(ws, 'EAN-13逐行校验位复算明细', ['行号', '事务片', '供应商', '供应商SKU', '申报条码', '前12位', '加权和', '应有校验位', '实际校验位', '复算结果', '缺陷标签'], rows,
                [9, 10, 13, 16, 18, 16, 10, 12, 12, 14, 42])

    ws = wb.create_sheet('错误隔离清单')
    rows = []
    for r in candidates:
        if r['pre_isolated']:
            rows.append((r['line_no'], r['chunk_id'], r['supplier_code'], r['supplier_sku'], r['category'], r['product_name'], r['barcode'], r['defect_label'], r['priority'], r['action'], r['deadline']))
    write_table(ws, '结构、证据与批内缺陷预隔离清单（74行）', ['行号', '事务片', '供应商', '供应商SKU', '类目', '商品名称', '申报条码', '缺陷', '优先级', '处置动作', '时限'], rows,
                [9, 10, 13, 16, 12, 34, 18, 36, 10, 70, 20])

    ws = wb.create_sheet('批内重复分组')
    rows = []
    by_group = defaultdict(list)
    for r in candidates:
        if r['duplicate_group']:
            by_group[r['duplicate_group']].append(r)
    for gid in sorted(by_group):
        rows_in_group = sorted(by_group[gid], key=lambda x: x['line_no'])
        for r in rows_in_group:
            rows.append((gid, '、'.join(str(x['line_no']) for x in rows_in_group), r['line_no'], r['supplier_code'], r['category'], r['product_name'], r['variant'], r['barcode'], '两行均冻结，整组重报'))
    write_table(ws, '批内重复条码分组（6组12行）', ['重复组', '组内行号', '本行号', '供应商', '类目', '商品名称', '规格/变体', '条码', '处置'], rows,
                [12, 14, 10, 13, 12, 36, 20, 18, 38])

    ws = wb.create_sheet('ERP冲突明细')
    rows = []
    for r in candidates:
        erp_codes = [x for x in r['defects'] if x.startswith('ERP_')]
        if not erp_codes:
            continue
        hit = r['erp_hits'][0] if r['erp_hits'] else {}
        rows.append((r['line_no'], r['supplier_sku'], r['product_name'], r['barcode'], '；'.join(DEFECT_LABELS[x] for x in erp_codes), hit.get('erp_sku', ''), hit.get('product_name', ''), hit.get('status', ''), hit.get('stop_date', ''), r['priority'], r['action']))
    write_table(ws, 'ERP跨库冲突明细', ['行号', '供应商SKU', '新供应商商品', '条码', 'ERP命中类型', '既有ERP_SKU', '既有商品', '既有状态', '停售日期', '优先级', '处置'], rows,
                [9, 16, 34, 18, 28, 18, 34, 10, 14, 10, 70])

    ws = wb.create_sheet('渠道POS冲突明细')
    rows = []
    for r in candidates:
        if 'CHANNEL_ACTIVE_CONFLICT' in r['defects']:
            hit = next((h for h in r['platform_hits'] if h['status'] == 'Active'), {})
            rows.append((r['line_no'], r['supplier_sku'], r['barcode'], '平台Active', hit.get('platform', ''), hit.get('listing_id', ''), hit.get('title', ''), hit.get('status', ''), r['priority'], r['action']))
        if 'POS_ACTIVE_CONFLICT' in r['defects']:
            hit = next((h for h in r['pos_hits'] if h['status'] == '在售'), {})
            rows.append((r['line_no'], r['supplier_sku'], r['barcode'], '门店POS在售', hit.get('store_code', ''), hit.get('pos_plu', ''), hit.get('product_name', ''), hit.get('status', ''), r['priority'], r['action']))
    write_table(ws, '平台与门店POS跨库冲突明细', ['行号', '供应商SKU', '条码', '命中系统', '平台/门店', '刊登ID/PLU', '既有商品', '状态', '优先级', '处置'], rows,
                [9, 16, 18, 16, 16, 16, 34, 10, 10, 70])

    ws = wb.create_sheet('逐行处置清单')
    rows = []
    for r in candidates:
        rows.append((r['line_no'], r['chunk_id'], r['supplier_code'], r['supplier_sku'], r['category'], r['product_name'], r['barcode'], r['defect_label'], r['priority'], r['final_status'], r['action'], r['owner'], r['deadline']))
    write_table(ws, '450行逐行处置清单', ['行号', '事务片', '供应商', '供应商SKU', '类目', '商品名称', '申报条码', '规则命中', '优先级', '最终状态', '处置动作', '责任角色', '完成时限'], rows,
                [9, 10, 13, 16, 12, 34, 18, 38, 10, 12, 70, 42, 20])

    ws = wb.create_sheet('放行与冻结清单')
    rows = [
        ('直接入库', len(summary['pass_rows']), compress_nums([r['line_no'] for r in summary['pass_rows']]), '无缺陷；写入生产商品主数据'),
        ('硬隔离', len(summary['hard_rows']), compress_nums([r['line_no'] for r in summary['hard_rows']]), 'P0/P1缺陷或致命冲突；不得写入'),
        ('条件冻结', len(summary['conditional_rows']), compress_nums([r['line_no'] for r in summary['conditional_rows']]), '超期复用候选；完成审批前不得写入'),
        ('合计', N_ROWS, f'{len(summary["pass_rows"])}+{len(summary["hard_rows"])}+{len(summary["conditional_rows"])}={N_ROWS}', '总账闭合'),
    ]
    write_table(ws, '放行、硬隔离与条件冻结汇总', ['处置组', '行数', '行号范围', '口径'], rows, [18, 10, 100, 60])

    ws = wb.create_sheet('分片隔离回滚')
    rows = []
    for x in chunks:
        rows.append((x['chunk_id'], x['line_start'], x['line_end'], x['total_rows'], x['pre_isolated_rows'], x['staging_attempt_rows'], x['fatal_conflict_rows'], x['conditional_rows'], x['rollback_rows'], x['first_write_success_rows'], x['clean_replay_rows'], x['final_status']))
    write_table(ws, '25行事务片隔离、回滚与重放闭环', ['事务片', '起始行', '结束行', '总行数', '预隔离', 'staging待写', '致命冲突', '条件冻结', '回滚行', '首次写入', '清洁重放', '状态'], rows,
                [10, 10, 10, 10, 10, 12, 12, 12, 10, 12, 12, 44])

    ws = wb.create_sheet('条件复用审批')
    rows = []
    for r in summary['conditional_rows']:
        hit = r['erp_hits'][0] if r['erp_hits'] else {}
        rows.append((r['line_no'], r['supplier_sku'], r['barcode'], hit.get('erp_sku', ''), hit.get('stop_date', ''), '供应商复用申请→主数据主管初审→商品合规专员复审', '待审批', VERSION_NO, '2026-12-06 00:00~2026-12-13 00:00', '批准前条件冻结'))
    write_table(ws, 'ERP停售超期条码条件复用审批（4行）', ['行号', '供应商SKU', '条码', '原ERP_SKU', '原停售日期', '审批链', '审批状态', '版本号', '生效时间窗', '当前处置'], rows,
                [9, 16, 18, 18, 14, 62, 12, 30, 38, 20])

    ws = wb.create_sheet('规则口径与复算')
    rows = [
        ('EAN-13算法', '前12位从左到右权重1,3交替求和；校验位=(10-(加权和 mod 10)) mod 10'),
        ('样例', '行1条码6920314780013：加权和77，校验位3；行29条码6920314780298：加权和103，应有校验位7，实际8'),
        ('预隔离', f'{summary["format_rows"]}+{summary["evidence_rows"]}+{summary["duplicate_rows"]}={pre_n}'),
        ('活跃冲突去重', '10+12+8-4=26；4为ERP与平台Active双命中'),
        ('跨库冲突', '26+6+4=36；其中致命冲突32、条件冻结4'),
        ('异常优先级', 'P0 38+P1 68+P2 4=110；硬隔离=P0+P1=106'),
        ('staging闭环', f'{N_ROWS}-{pre_n}=376；376=329+47'),
        ('回滚闭环', '329=32+4+293；最终入库340=47+293'),
    ]
    write_table(ws, '规则口径与复算公式', ['主题', '口径/算式'], rows, [24, 120])
    save_wb(wb, os.path.join(DEL, '新供应商条码批量核验与冲突处置报告.xlsx'))


def write_stats(candidates, erp_rows, platform_rows, pos_rows, evidence_rows, summary, chunks):
    counts = summary['counts']
    row1 = candidates[0]
    row29 = candidates[28]
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 新供应商入库批次条码核验；EAN-13校验位+跨库重复冲突+分片回滚闭环',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包ability文本4个条目，去除旧后缀后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'input_counts': {
            'candidate_rows': N_ROWS,
            'erp_rows': len(erp_rows),
            'platform_rows': len(platform_rows),
            'pos_rows': len(pos_rows),
            'evidence_rows': len(evidence_rows),
            'suppliers': len(SUPPLIERS),
            'chunk_size': CHUNK_SIZE,
            'chunks': N_CHUNKS,
        },
        'ean13_algorithm': {
            'weights_left_to_right': [1, 3],
            'formula': 'check_digit=(10-(weighted_sum mod 10)) mod 10',
            'row1': {'barcode': row1['barcode'], **row1['check_info']},
            'row29': {'barcode': row29['barcode'], **row29['check_info']},
        },
        'defect_counts': counts,
        'summary': {
            'format_validation_rows': summary['format_rows'],
            'evidence_rows': summary['evidence_rows'],
            'batch_duplicate_rows': summary['duplicate_rows'],
            'pre_isolated_rows': len(summary['pre_rows']),
            'active_conflict_unique_rows': len(summary['active_rows']),
            'erp_active_rows': counts['ERP_ACTIVE_CONFLICT'],
            'platform_active_rows': counts['CHANNEL_ACTIVE_CONFLICT'],
            'pos_active_rows': counts['POS_ACTIVE_CONFLICT'],
            'erp_platform_overlap_rows': len(ERP_PLATFORM_OVERLAP_ROWS),
            'erp_frozen_rows': counts['ERP_FREEZE_CONFLICT'],
            'erp_conditional_rows': counts['ERP_REUSE_APPROVAL_REQUIRED'],
            'cross_conflict_unique_rows': len(summary['cross_rows']),
            'fatal_cross_rows': len(summary['fatal_cross_rows']),
            'conditional_rows': len(summary['conditional_rows']),
            'hard_isolated_rows': len(summary['hard_rows']),
            'direct_pass_rows': len(summary['pass_rows']),
            'p0_rows': len(summary['p0_rows']),
            'p1_rows': len(summary['p1_rows']),
            'p2_rows': len(summary['p2_rows']),
        },
        'equations': {
            'total': f"{N_ROWS}={len(summary['pass_rows'])}+{len(summary['hard_rows'])}+{len(summary['conditional_rows'])}",
            'pre_isolated': f"{summary['format_rows']}+{summary['evidence_rows']}+{summary['duplicate_rows']}={len(summary['pre_rows'])}",
            'active_unique': '10+12+8-4=26',
            'cross_unique': '26+6+4=36',
            'hard_isolated': f"{len(summary['p0_rows'])}+{len(summary['p1_rows'])}={len(summary['hard_rows'])}",
            'staging': f"376={sum(x['rollback_rows'] for x in chunks)}+{sum(x['first_write_success_rows'] for x in chunks)}",
            'rollback': f"{sum(x['rollback_rows'] for x in chunks)}={len(summary['fatal_cross_rows'])}+{len(summary['conditional_rows'])}+{sum(x['clean_replay_rows'] for x in chunks)}",
            'admission': f"{len(summary['pass_rows'])}={sum(x['first_write_success_rows'] for x in chunks)}+{sum(x['clean_replay_rows'] for x in chunks)}",
        },
        'rollback_closure': {
            'staging_attempt_rows': sum(x['staging_attempt_rows'] for x in chunks),
            'rollback_rows': sum(x['rollback_rows'] for x in chunks),
            'first_write_success_rows': sum(x['first_write_success_rows'] for x in chunks),
            'clean_replay_rows': sum(x['clean_replay_rows'] for x in chunks),
            'affected_chunks': [x['chunk_id'] for x in chunks if x['rollback_rows']],
            'unaffected_chunks': [x['chunk_id'] for x in chunks if not x['rollback_rows']],
        },
        'line_sets': {
            'direct_pass': [r['line_no'] for r in summary['pass_rows']],
            'hard_isolated': [r['line_no'] for r in summary['hard_rows']],
            'conditional': [r['line_no'] for r in summary['conditional_rows']],
            'erp_platform_overlap': ERP_PLATFORM_OVERLAP_ROWS,
            'duplicate_rows': DUPLICATE_ROWS,
        },
        'chunks': chunks,
        'supplier_row_counts': {s['code']: sum(1 for r in candidates if r['supplier_code'] == s['code']) for s in SUPPLIERS},
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def main():
    candidates = generate_candidates()
    evidence_rows = generate_evidence(candidates)
    erp_rows = generate_erp(candidates)
    platform_rows = generate_platform(candidates)
    pos_rows = generate_pos(candidates)

    evaluate(candidates, evidence_rows, erp_rows, platform_rows, pos_rows)
    summary = compute_summary(candidates)
    chunks = compute_chunks(candidates)
    validate_expected(summary, chunks)

    build_attachment1(candidates)
    build_attachment2(erp_rows)
    build_attachment3(platform_rows, pos_rows)
    build_attachment4()
    build_attachment5(evidence_rows)
    build_deliverable(candidates, erp_rows, platform_rows, pos_rows, summary, chunks)
    write_stats(candidates, erp_rows, platform_rows, pos_rows, evidence_rows, summary, chunks)

    print('summary pass/hard/conditional', len(summary['pass_rows']), len(summary['hard_rows']), len(summary['conditional_rows']))
    print('pre/format/evidence/dup', len(summary['pre_rows']), summary['format_rows'], summary['evidence_rows'], summary['duplicate_rows'])
    print('active/frozen/conditional/cross', len(summary['active_rows']), len(summary['fatal_cross_rows']) - len(summary['active_rows']), len(summary['conditional_rows']), len(summary['cross_rows']))
    print('staging/rollback/first/replay', sum(x['staging_attempt_rows'] for x in chunks), sum(x['rollback_rows'] for x in chunks), sum(x['first_write_success_rows'] for x in chunks), sum(x['clean_replay_rows'] for x in chunks))


if __name__ == '__main__':
    main()
