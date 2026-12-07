#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037483141517099 配置门店促销价格（P2 meta_hit=false）
# 场景：棉朵BloomBaby「棉朵之家」2026春季会员节分级折扣价格树配置。
# 主线：区域×门店等级×品类三维价格树（4区域×3等级×4品类=48叶子），
# 校验：矩阵一致性 + 毛利底线拦截 + 同SKU价格收敛（A级≤B级≤C级，不倒挂）+ 生效时序。
# 自包含：主数据/政策矩阵/候选配置/调整申请全部内联；样式复用 tmp/package_template/xlsx_common.py。
import json
import os
import sys
from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BATCH = 'PT-20260306-T01'
ACTIVITY = '2026春季会员节'
IMPORT_AT = '2026-02-25 18:00'
AUDIT_DATE = '2026-02-26'
LOCK_AT = '2026-02-27 18:00'
PUBLISH_AT = '2026-03-05 20:00'
W_START = datetime(2026, 3, 6, 0, 0)
W_END = datetime(2026, 3, 8, 23, 59)
ROLLBACK_AT = '2026-03-09 00:00'
WINDOW_H = (W_END - W_START).total_seconds() / 3600
GRADE_ORDER = ['A级', 'B级', 'C级']

dt_s = lambda d: d.strftime('%Y-%m-%d %H:%M')
f1 = lambda v: float(Decimal(str(v)).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP))
pct1 = lambda v: '%.1f%%' % (v * 100)
pct2 = lambda v: '%.2f%%' % (v * 100)

# ============================================================
# 主数据：区域修正、品类×等级基础折扣、门店、SKU
# ============================================================
REGION_MOD = {'华东': 0.00, '华北': 0.01, '华南': -0.01, '西南': 0.02}
BASE_DISC = {
    '奶粉': {'A级': 0.92, 'B级': 0.94, 'C级': 0.96},
    '纸尿裤': {'A级': 0.78, 'B级': 0.82, 'C级': 0.86},
    '辅食': {'A级': 0.75, 'B级': 0.80, 'C级': 0.85},
    '用品': {'A级': 0.72, 'B级': 0.78, 'C级': 0.84},
}
FLOOR = {'奶粉': 0.08, '纸尿裤': 0.15, '辅食': 0.20, '用品': 0.18}
REGIONS = ['华东', '华北', '华南', '西南']
CATS = ['奶粉', '纸尿裤', '辅食', '用品']

# 店码/名称/城市/区域/等级/店型
STORES = [
    ('E1', '棉朵之家·上海环球港店', '上海', '华东', 'A级', '旗舰型'),
    ('E2', '棉朵之家·杭州西湖银泰店', '杭州', '华东', 'B级', '标准型'),
    ('E3', '棉朵之家·宁波天一广场店', '宁波', '华东', 'C级', '社区型'),
    ('N1', '棉朵之家·北京朝阳大悦城店', '北京', '华北', 'A级', '旗舰型'),
    ('S1', '棉朵之家·广州天河城店', '广州', '华南', 'A级', '旗舰型'),
    ('S2', '棉朵之家·深圳宝安壹方城店', '深圳', '华南', 'B级', '标准型'),
    ('S3', '棉朵之家·佛山岭南天地店', '佛山', '华南', 'C级', '社区型'),
    ('W1', '棉朵之家·成都万象城店', '成都', '西南', 'B级', '标准型'),
    ('W2', '棉朵之家·重庆时代天街店', '重庆', '西南', 'C级', '社区型'),
]
ST = {s[0]: dict(code=s[0], name=s[1], city=s[2], region=s[3], grade=s[4], typ=s[5]) for s in STORES}

# SKU编码/品名/品类/单位/日常零售价/含税成本/毛利底线
SKUS = [
    ('BB-NF01', '婴幼儿配方奶粉1段800g', '奶粉', '罐', 328.0, 258.0),
    ('BB-NF02', '婴幼儿配方奶粉3段800g', '奶粉', '罐', 298.0, 240.0),
    ('BB-ZN01', '棉柔纸尿裤L码64片', '纸尿裤', '包', 139.0, 82.0),
    ('BB-ZN02', '棉柔纸尿裤XL码54片', '纸尿裤', '包', 129.0, 78.0),
    ('BB-FS01', '婴幼儿营养米粉225g', '辅食', '盒', 49.9, 28.5),
    ('BB-FS02', '婴幼儿果蔬泥6袋组合装', '辅食', '组', 39.9, 23.5),
    ('BB-YP01', '婴儿舒润润肤乳200ml', '用品', '瓶', 79.0, 44.5),
    ('BB-YP02', '婴儿多效洗衣液1.2L', '用品', '瓶', 45.9, 25.0),
]
SK = {s[0]: dict(code=s[0], name=s[1], cat=s[2], unit=s[3], retail=s[4], cost=s[5], floor=FLOOR[s[2]])
      for s in SKUS}


def leaf_factor(region, grade, cat):
    return round(BASE_DISC[cat][grade] + REGION_MOD[region], 2)


def leaf_id(region, grade, cat):
    return '%s|%s|%s' % (region, grade, cat)


def leaf_price(sku, store):
    st = ST[store]
    return f1(SK[sku]['retail'] * leaf_factor(st['region'], st['grade'], SK[sku]['cat']))


# 48个三维价格树叶子
LEAVES = []
for region in REGIONS:
    for grade in GRADE_ORDER:
        for cat in CATS:
            stores_in_leaf = [s[0] for s in STORES if ST[s[0]]['region'] == region and ST[s[0]]['grade'] == grade]
            skus_in_cat = [s[0] for s in SKUS if SK[s[0]]['cat'] == cat]
            LEAVES.append(dict(
                leaf=leaf_id(region, grade, cat), region=region, grade=grade, cat=cat,
                base=BASE_DISC[cat][grade], region_mod=REGION_MOD[region],
                factor=leaf_factor(region, grade, cat), stores=stores_in_leaf, skus=skus_in_cat))
LEAF = {x['leaf']: x for x in LEAVES}
ACTIVE_LEAVES = [x for x in LEAVES if x['stores']]

# 门店调整申请：申请号/SKU/店码/申请价/审批状态/申请理由/申请时间
ADJ = [
    ('ADJ-01', 'BB-ZN01', 'E2', 109.9, '总部已批', '杭州核心商圈竞品跟随，仍高于E1价', '2026-02-24 15:20'),
    ('ADJ-02', 'BB-FS01', 'S2', 38.9, '总部已批', '深圳门店会员拉新补贴，仍高于S1价', '2026-02-24 16:05'),
    ('ADJ-03', 'BB-YP02', 'W2', 38.9, '总部已批', '重庆社区店家清品类渗透，仍高于W1价', '2026-02-24 16:31'),
    ('ADJ-04', 'BB-ZN02', 'N1', 99.9, '总部已批', '北京旗舰尿裤品类心智价99.9', '2026-02-24 17:10'),
    ('ADJ-05', 'BB-ZN01', 'E3', 105.9, '总部已批', '宁波社区店申报深度引流价', '2026-02-25 09:05'),
    ('ADJ-06', 'BB-NF01', 'S2', 289.0, '总部已批', '深圳奶粉竞争位跟随价', '2026-02-25 09:40'),
    ('ADJ-07', 'BB-FS02', 'W2', 29.9, '总部已批', '重庆辅食组合装清仓式引流', '2026-02-25 10:12'),
    ('ADJ-08', 'BB-YP01', 'N1', 45.9, '总部已批', '北京润肤乳会员专享低价', '2026-02-25 10:46'),
    ('ADJ-09', 'BB-YP02', 'E1', 27.9, '总部已批', '上海洗衣液引流爆品价', '2026-02-25 11:08'),
    ('ADJ-10', 'BB-NF02', 'S1', 249.0, '总部已批', '广州奶粉3段超低价申请', '2026-02-25 11:32'),
    ('ADJ-11', 'BB-ZN02', 'E2', 103.9, '待审批', '杭州门店自行录入的未批降价', '2026-02-25 13:15'),
    ('ADJ-12', 'BB-FS01', 'S3', 39.9, '待审批', '佛山门店自行录入的未批降价', '2026-02-25 13:42'),
]
ADJUST = {a[0]: dict(adj=a[0], sku=a[1], store=a[2], req=a[3], approval=a[4], reason=a[5], at=a[6]) for a in ADJ}
ADJ_BY_KEY = {(a['sku'], a['store']): a for a in ADJUST.values()}

# ============================================================
# 候选导入配置：72个期望组合；少1行+重复1行，物理行仍为72
# ============================================================
MISSING_KEY = ('BB-FS02', 'E1')
DUP_KEY = ('BB-YP01', 'S2')
TIMING_FIX = {
    ('BB-ZN01', 'W1'): ('2026-03-07 00:00', '2026-03-08 23:59', '生效起晚24h，03-06形成价格空窗'),
    ('BB-YP02', 'E2'): ('2026-03-06 00:00', '2026-03-09 06:00', '生效止越出窗口6h，跨入恢复日常价时点'),
}

candidate = []
seq = 0
for sku in [s[0] for s in SKUS]:
    for store in [s[0] for s in STORES]:
        key = (sku, store)
        if key == MISSING_KEY:
            continue
        seq += 1
        lp = leaf_price(sku, store)
        adj = ADJ_BY_KEY.get(key)
        price = adj['req'] if adj else lp
        s_txt, e_txt = dt_s(W_START), dt_s(W_END)
        if key in TIMING_FIX:
            s_txt, e_txt, _ = TIMING_FIX[key]
        entry = '2026-02-25 17:30'
        version = 'V2'
        src = '价格树自动初算'
        if adj:
            entry = adj['at']
            src = '门店调整申请'
        candidate.append(dict(
            row='CFG-%03d' % seq, sku=sku, store=store, leaf=leaf_id(ST[store]['region'], ST[store]['grade'], SK[sku]['cat']),
            leaf_price=lp, price=price, adj=adj['adj'] if adj else '', approval=adj['approval'] if adj else '—',
            start=s_txt, end=e_txt, version=version, entry_at=entry, source=src))
        if key == DUP_KEY:
            seq += 1
            candidate.append(dict(
                row='CFG-%03d' % seq, sku=sku, store=store, leaf=leaf_id(ST[store]['region'], ST[store]['grade'], SK[sku]['cat']),
                leaf_price=lp, price=59.9, adj='', approval='—', start=dt_s(W_START), end=dt_s(W_END),
                version='V1', entry_at='2026-02-24 09:12', source='历史版本重复导入'))
assert len(candidate) == 72, len(candidate)

# ============================================================
# 校验引擎：矩阵一致性 → 毛利底线 → 价格收敛 → 生效时序
# ============================================================
expected_keys = [(sku[0], st[0]) for sku in SKUS for st in STORES]
key_counts = Counter((r['sku'], r['store']) for r in candidate)
missing_keys = [k for k in expected_keys if key_counts[k] == 0]
duplicate_keys = sorted([k for k, n in key_counts.items() if n > 1])
unauth_rows = [r for r in candidate if r['adj'] and r['approval'] != '总部已批' and abs(r['price'] - r['leaf_price']) > 0.001]
plain_mismatch = [r for r in candidate if not r['adj'] and abs(r['price'] - r['leaf_price']) > 0.001
                  and (r['sku'], r['store']) not in duplicate_keys]
assert missing_keys == [MISSING_KEY]
assert duplicate_keys == [DUP_KEY]
assert len(unauth_rows) == 2 and not plain_mismatch
matrix_items = len(missing_keys) + len(duplicate_keys) + len(unauth_rows) + len(plain_mismatch)

# 对重复键取最新录入版本做下游校验
by_key = defaultdict(list)
for r in candidate:
    by_key[(r['sku'], r['store'])].append(r)
normalized = []
for key in expected_keys:
    rows = by_key.get(key, [])
    if rows:
        normalized.append(max(rows, key=lambda x: x['entry_at']))
assert len(normalized) == 71

for r in normalized:
    sku = SK[r['sku']]
    r['margin'] = (r['price'] - sku['cost']) / r['price']
    r['floor'] = sku['floor']
    r['cat'] = sku['cat']
    r['region'] = ST[r['store']]['region']
    r['grade'] = ST[r['store']]['grade']

margin_rows = [r for r in normalized if r['margin'] < r['floor'] - 1e-9]
assert {r['adj'] for r in margin_rows} == {'ADJ-08', 'ADJ-09', 'ADJ-10'}
# 排序稳定化：按申请号输出
margin_rows = sorted(margin_rows, key=lambda r: r['adj'])

# 同SKU同区域价格收敛：A级≤B级≤C级；低价出现在较低等级即倒挂
conv_rows = []
conv_groups = []
for sku in [s[0] for s in SKUS]:
    for region in REGIONS:
        rows = [r for r in normalized if r['sku'] == sku and r['region'] == region]
        by_grade = {r['grade']: r for r in rows}
        pairs = [('A级', 'B级'), ('B级', 'C级')]
        if 'B级' not in by_grade:
            pairs.append(('A级', 'C级'))
        for hi, lo in pairs:
            if hi in by_grade and lo in by_grade and by_grade[lo]['price'] < by_grade[hi]['price'] - 0.001:
                conv_rows.append(by_grade[lo])
                conv_groups.append(dict(
                    sku=sku, region=region, higher=hi, lower=lo,
                    high_store=by_grade[hi]['store'], low_store=by_grade[lo]['store'],
                    high_price=by_grade[hi]['price'], low_price=by_grade[lo]['price'],
                    gap=round(by_grade[hi]['price'] - by_grade[lo]['price'], 1),
                    row=by_grade[lo]['row'], adj=by_grade[lo]['adj']))
# 去重并保持申请号顺序
conv_rows = sorted({id(r): r for r in conv_rows}.values(), key=lambda r: r['adj'])
assert len(conv_rows) == 3 and len(conv_groups) == 3, conv_groups

timing_rows = sorted([r for r in normalized if r['start'] != dt_s(W_START) or r['end'] != dt_s(W_END)],
                     key=lambda r: r['row'])
assert len(timing_rows) == 2
validation_items = matrix_items + len(margin_rows) + len(conv_rows) + len(timing_rows)
assert validation_items == 12

# 调整申请处置：接受4，拦截8
conv_keys = {(r['sku'], r['store']) for r in conv_rows}
margin_keys = {(r['sku'], r['store']) for r in margin_rows}
for a in ADJUST.values():
    key = (a['sku'], a['store'])
    a['leaf_price'] = leaf_price(a['sku'], a['store'])
    a['diff'] = round(a['leaf_price'] - a['req'], 1)
    a['margin'] = (a['req'] - SK[a['sku']]['cost']) / a['req']
    a['floor'] = SK[a['sku']]['floor']
    if a['approval'] != '总部已批':
        a['decision'] = '驳回'
        a['cause'] = '矩阵一致性：未完成总部审批的价格偏离，恢复叶子价%.1f' % a['leaf_price']
    elif key in margin_keys:
        a['decision'] = '拦截'
        a['cause'] = '毛利底线：毛利率%.2f%%低于%s底线%.0f%%，恢复叶子价%.1f' % (a['margin'] * 100, SK[a['sku']]['cat'], a['floor'] * 100, a['leaf_price'])
    elif key in conv_keys:
        a['decision'] = '拦截'
        a['cause'] = '价格收敛：造成同SKU同区域%s低于高等级门店的倒挂，恢复叶子价%.1f' % (ST[a['store']]['grade'], a['leaf_price'])
    else:
        a['decision'] = '接受'
        a['cause'] = '批准例外价：毛利与价格收敛均通过，纳入最终配置'
accepted = [a for a in ADJUST.values() if a['decision'] == '接受']
rejected = [a for a in ADJUST.values() if a['decision'] != '接受']
assert len(accepted) == 4 and len(rejected) == 8
accepted_keys = {(a['sku'], a['store']): a for a in accepted}

# ============================================================
# 最终配置：72行完整唯一；68行叶子价+4行批准例外价
# ============================================================
final_rows = []
for sku in [s[0] for s in SKUS]:
    for store in [s[0] for s in STORES]:
        key = (sku, store)
        lp = leaf_price(sku, store)
        adj = accepted_keys.get(key)
        price = adj['req'] if adj else lp
        factor = price / SK[sku]['retail']
        margin_v = (price - SK[sku]['cost']) / price
        final_rows.append(dict(
            sku=sku, sku_name=SK[sku]['name'], cat=SK[sku]['cat'], retail=SK[sku]['retail'], cost=SK[sku]['cost'],
            store=store, store_name=ST[store]['name'], city=ST[store]['city'], region=ST[store]['region'], grade=ST[store]['grade'],
            leaf=leaf_id(ST[store]['region'], ST[store]['grade'], SK[sku]['cat']),
            leaf_price=lp, price=price, factor=factor, margin=margin_v, floor=SK[sku]['floor'],
            markdown=round(SK[sku]['retail'] - price, 1), adj=adj['adj'] if adj else '',
            price_type='批准例外价' if adj else '价格树叶子价', start=dt_s(W_START), end=dt_s(W_END)))

assert len(final_rows) == 72
assert len({(r['sku'], r['store']) for r in final_rows}) == 72
assert sum(1 for r in final_rows if r['price_type'] == '批准例外价') == 4
assert sum(1 for r in final_rows if r['price_type'] == '价格树叶子价') == 68
assert all(r['margin'] >= r['floor'] for r in final_rows)
assert all(r['start'] == dt_s(W_START) and r['end'] == dt_s(W_END) for r in final_rows)

# 最终收敛复核
final_conv = []
for sku in [s[0] for s in SKUS]:
    for region in REGIONS:
        rows = [r for r in final_rows if r['sku'] == sku and r['region'] == region]
        by_grade = {r['grade']: r for r in rows}
        pairs = [('A级', 'B级'), ('B级', 'C级')]
        if 'B级' not in by_grade:
            pairs.append(('A级', 'C级'))
        for hi, lo in pairs:
            if hi in by_grade and lo in by_grade and by_grade[lo]['price'] < by_grade[hi]['price'] - 0.001:
                final_conv.append((sku, region, hi, lo))
assert not final_conv, final_conv

# 汇总指标
n_rows = len(final_rows)
avg_disc = sum(r['factor'] for r in final_rows) / n_rows
avg_margin = sum(r['margin'] for r in final_rows) / n_rows
weighted_margin = (sum(r['price'] for r in final_rows) - sum(r['cost'] for r in final_rows)) / sum(r['price'] for r in final_rows)
markdown_total = round(sum(r['markdown'] for r in final_rows), 1)
leaf_markdown_total = round(sum(r['retail'] - r['leaf_price'] for r in final_rows), 1)
exception_extra = round(sum(r['leaf_price'] - r['price'] for r in final_rows if r['price_type'] == '批准例外价'), 1)
brand_share = round(leaf_markdown_total * 0.70, 2)
store_share = round(leaf_markdown_total * 0.30 + exception_extra, 2)
assert round(brand_share + store_share, 1) == markdown_total
closest = min(final_rows, key=lambda r: r['margin'] - r['floor'])

by_cat = {}
for cat in CATS:
    rows = [r for r in final_rows if r['cat'] == cat]
    by_cat[cat] = dict(rows=len(rows), avg_disc=sum(r['factor'] for r in rows) / len(rows),
                       markdown=round(sum(r['markdown'] for r in rows), 1))
by_grade = {}
for grade in GRADE_ORDER:
    rows = [r for r in final_rows if r['grade'] == grade]
    by_grade[grade] = dict(rows=len(rows), avg_disc=sum(r['factor'] for r in rows) / len(rows),
                           markdown=round(sum(r['markdown'] for r in rows), 1))
by_region = {}
for region in REGIONS:
    rows = [r for r in final_rows if r['region'] == region]
    by_region[region] = dict(rows=len(rows), avg_disc=sum(r['factor'] for r in rows) / len(rows),
                             markdown=round(sum(r['markdown'] for r in rows), 1))

print('=== 校验汇总 ===')
print('矩阵一致性%d项：缺%d/重复%d/未授权%d' % (matrix_items, len(missing_keys), len(duplicate_keys), len(unauth_rows)))
print('毛利底线%d行：%s' % (len(margin_rows), '/'.join(r['adj'] for r in margin_rows)))
print('价格收敛%d组：%s' % (len(conv_rows), '/'.join(r['adj'] for r in conv_rows)))
print('生效时序%d行：%s' % (len(timing_rows), '/'.join('%s×%s' % (r['sku'], r['store']) for r in timing_rows)))
print('调整申请：接受%d 拦截/驳回%d；最终%d行=叶子%d+例外%d' % (len(accepted), len(rejected), n_rows, 68, 4))
print('最终：平均折扣%s 平均毛利率%s 加权毛利率%s 单件让利合计%.1f' % (pct2(avg_disc), pct2(avg_margin), pct2(weighted_margin), markdown_total))
print('分摊：叶子让利%.1f 品牌%.2f 门店%.2f 例外追加%.1f' % (leaf_markdown_total, brand_share, store_share, exception_extra))

# ============================================================
# 附件01 分级折扣价格树配置规则
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置规则'
write_title(ws, '棉朵BloomBaby · 附件01 分级折扣价格树配置规则（PTT-01~10，批次%s）' % BATCH, 4)
ws.append([])
hdr = ['规则编号', '规则名称', '配置/判定口径', '输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
    ['PTT-01', '配置对象与范围', '配置对象=%s春季会员节分级折扣价格树批次%s；三维结构=4区域×3门店等级×4品类=48个叶子节点；本期 active 网络=9家门店、8个SKU，期望SKU×门店组合=72行' % (ACTIVITY, BATCH), '配置范围与行数基准'],
    ['PTT-02', '三维继承口径', '价格树叶子=区域×门店等级×品类；门店只继承所属区域与等级对应叶子；SKU只继承所属品类对应叶子；禁止跨叶子手工引用', '门店/SKU到叶子的唯一映射'],
    ['PTT-03', '价格计算与舍入', '叶子促销价=日常零售价×叶子折扣率，按0.1元半进位；经总部批准的例外价可偏离叶子价，但必须保留申请号并受毛利底线与价格收敛约束', 'SKU×门店候选价'],
    ['PTT-04', '矩阵一致性', '72个期望组合必须完整且唯一；缺失/重复/未授权偏离/无申请号偏离均为矩阵一致性缺陷；重复键保留录入时间最新版本，其余版本作废', '矩阵缺陷清单'],
    ['PTT-05', '价格收敛校验', '同SKU同区域内，门店等级价格必须满足A级≤B级≤C级（允许持平）；低等级门店价格低于高等级门店即倒挂，拦截违规低等级行并恢复叶子价', '倒挂组与拦截行'],
    ['PTT-06', '毛利底线拦截', '毛利率=(促销价-含税成本)/促销价；品类底线：奶粉8%/纸尿裤15%/辅食20%/用品18%；即使总部已批的例外价也不得击穿底线', '毛利拦截清单'],
    ['PTT-07', '生效时序', '全部价格统一于%s生效、%s结束，%s恢复日常价；%s配置锁定，%s下发收银与电子价签；提前/延后/越界均须修正' % (dt_s(W_START), dt_s(W_END), ROLLBACK_AT, LOCK_AT, PUBLISH_AT), '生效时序表'],
    ['PTT-08', '叠加与分摊口径', '价格树促销价不叠加会员95折、平台券与门店券；积分按实收金额正常累积。叶子价让利按品牌70%/门店30%分摊；批准例外价相对叶子价的新增让利由门店100%承担', '叠加限制与分摊结果'],
    ['PTT-09', '校验顺序与分级', '固定顺序：①矩阵一致性标准化（补缺/去重/识别未授权）→②毛利底线→③价格收敛→④生效时序；四类缺陷均为发布前必须清零的阻断项', '初始校验结论'],
    ['PTT-10', '发布与留档', '最终配置必须72行完整唯一且四类校验全部通过；发布价表、调整申请处置、矩阵快照与校验日志留档≥180天；锁定后仅总部价格管理员可走紧急变更', '可下发配置包'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [12, 22, 104, 24]); wrap_all(ws, 4)

ws2 = wb.create_sheet('校验顺序与拦截')
ws2.append(['顺序', '校验层', '输入', '命中口径', '处置']); style_header(ws2, 1, 5)
for row in [
    [1, '矩阵一致性', '候选导入配置全量行', '缺失/重复/未授权偏离/无申请号偏离', '补缺、去重、未授权恢复叶子价'],
    [2, '毛利底线', '标准化后的SKU×门店键', '毛利率低于品类底线', '拦截并恢复叶子价'],
    [3, '价格收敛', '同SKU同区域等级序列', '低等级门店价格低于高等级门店', '拦截违规低等级行'],
    [4, '生效时序', '生效起止字段', '生效起止不等于核准窗口', '统一修正为核准窗口'],
]:
    ws2.append(row)
autowidth(ws2, [8, 16, 30, 48, 44]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径速查')
ws3.append(['指标', '公式/参数', '说明']); style_header(ws3, 1, 3)
for row in [
    ['叶子折扣率', '品类×等级基础折扣+区域修正', '区域修正：华东0、华北+0.01、华南-0.01、西南+0.02'],
    ['促销价', 'round_half_up(日常零售价×叶子折扣率,0.1元)', '例外价必须带申请号'],
    ['毛利率', '(促销价-含税成本)/促销价', '底线：奶粉8%/纸尿裤15%/辅食20%/用品18%'],
    ['价格收敛', 'A级价≤B级价≤C级价', '同SKU同区域比较；允许持平；倒挂拦截低等级行'],
    ['期望行数', '8 SKU×9门店=72', '重复行不能抵消缺失行，必须按键完整性检查'],
    ['分摊', '叶子让利品牌70%/门店30%；例外追加门店100%', '单件让利合计仅是矩阵校验口径，不是销量预测'],
]:
    ws3.append(row)
autowidth(ws3, [16, 50, 64]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_分级折扣价格树配置规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 三维折扣政策矩阵
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '三维折扣矩阵'
write_title(ws, '棉朵BloomBaby · 附件02 三维折扣政策矩阵（4区域×3等级×4品类=48叶子，版本%s）' % BATCH, 10)
ws.append([])
hdr = ['叶子节点', '区域', '门店等级', '品类', '品类×等级基础折扣', '区域修正', '叶子折扣率', 'active门店数', '品类SKU数', '收敛要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for x in LEAVES:
    ws.append([x['leaf'], x['region'], x['grade'], x['cat'], '%.2f' % x['base'], '%+.2f' % x['region_mod'],
               '%.2f' % x['factor'], len(x['stores']), len(x['skus']), '同区域同SKU A级≤B级≤C级'])
autowidth(ws, [24, 8, 10, 10, 18, 10, 12, 12, 12, 28]); wrap_all(ws, 4)

ws2 = wb.create_sheet('价格梯度透视')
ws2.append(['区域', '品类', 'A级折扣', 'B级折扣', 'C级折扣', '梯度是否收敛']); style_header(ws2, 1, 6)
for region in REGIONS:
    for cat in CATS:
        vals = [leaf_factor(region, g, cat) for g in GRADE_ORDER]
        ws2.append([region, cat, '%.2f' % vals[0], '%.2f' % vals[1], '%.2f' % vals[2],
                    '是' if vals[0] <= vals[1] <= vals[2] else '否'])
autowidth(ws2, [8, 10, 10, 10, 10, 14]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('叶子覆盖矩阵')
ws3.append(['区域', '门店等级', 'active门店', 'active叶子数(4品类)', 'inactive叶子数', '说明']); style_header(ws3, 1, 6)
for region in REGIONS:
    for grade in GRADE_ORDER:
        ss = [s[0] for s in STORES if ST[s[0]]['region'] == region and ST[s[0]]['grade'] == grade]
        ws3.append([region, grade, '/'.join(ss) if ss else '—', 4 if ss else 0, 0 if ss else 4,
                    '本期有门店映射' if ss else '本期无门店映射，仅保留扩张占位'])
autowidth(ws3, [8, 10, 22, 16, 14, 42]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('维度口径')
ws4.append(['维度', '取值', '口径']); style_header(ws4, 1, 3)
for row in [
    ['区域', '华东/华北/华南/西南', '区域修正分别为0/+0.01/-0.01/+0.02，体现租金、竞争强度与履约成本差异'],
    ['门店等级', 'A级/B级/C级', 'A级旗舰型、B级标准型、C级社区型；促销深度按A最强、B次之、C最弱收敛'],
    ['品类', '奶粉/纸尿裤/辅食/用品', '奶粉价格管控最严，折扣带最浅；用品与辅食承担引流，折扣更深'],
    ['active叶子', '%d/48' % len(ACTIVE_LEAVES), '9个区域×等级组合×4品类；其余12个叶子为本期无门店映射的扩张占位'],
]:
    ws4.append(row)
autowidth(ws4, [12, 30, 92]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件02_三维折扣政策矩阵.xlsx')); print('att02 done')

# ============================================================
# 附件03 SKU成本价格主数据
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU主数据'
write_title(ws, '棉朵BloomBaby · 附件03 SKU成本价格主数据（毛利底线判定分母，基准日%s）' % AUDIT_DATE, 10)
ws.append([])
hdr = ['SKU编码', '品名', '品类', '单位', '日常零售价(元)', '含税成本(元)', '毛利底线', '最深叶子价(元)', '最深叶子毛利率', '底线余量(百分点)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    deepest = min(f1(s[4] * x['factor']) for x in LEAVES if x['cat'] == s[2])
    dm = (deepest - s[5]) / deepest
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5], pct1(FLOOR[s[2]]), deepest, pct2(dm), '%.2f' % ((dm - FLOOR[s[2]]) * 100)])
autowidth(ws, [10, 26, 10, 8, 15, 13, 10, 15, 15, 12]); wrap_all(ws, 4)

ws2 = wb.create_sheet('品类毛利底线')
ws2.append(['品类', '毛利底线', '管控说明', '击穿处置']); style_header(ws2, 1, 4)
for cat in CATS:
    txt = {'奶粉': '婴配粉价格体系敏感，底线8%且不得破价', '纸尿裤': '高频刚需品，底线15%',
           '辅食': '引流深度较大，底线20%', '用品': '毛利承压品，底线18%'}[cat]
    ws2.append([cat, pct1(FLOOR[cat]), txt, '拦截例外价并恢复叶子价'])
autowidth(ws2, [10, 10, 54, 34]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('计算样例')
ws3.append(['样例', '计算', '结果', '说明']); style_header(ws3, 1, 4)
examples = [
    ['BB-ZN01×E2', '139.0×华东B级纸尿裤0.82', '%.1f' % leaf_price('BB-ZN01', 'E2'), '价格树叶子价计算'],
    ['BB-NF01×S1', '328.0×华南A级奶粉0.91', '%.1f' % leaf_price('BB-NF01', 'S1'), '区域修正后的叶子价计算'],
    ['BB-YP01×N1叶子毛利', '(57.7-44.5)/57.7', '22.88%', '毛利率公式演示，高于用品底线18%'],
    ['BB-FS02×S1叶子毛利', '(29.5-23.5)/29.5', '20.34%', '接近辅食底线20%的舍入边界演示'],
]
for row in examples:
    ws3.append(row)
autowidth(ws3, [20, 42, 12, 58]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_SKU成本价格主数据.xlsx')); print('att03 done')

# ============================================================
# 附件04 门店区域等级映射
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '门店映射'
write_title(ws, '棉朵BloomBaby · 附件04 门店区域等级映射（9家参促门店，%s）' % ACTIVITY, 9)
ws.append([])
hdr = ['店码', '门店名称', '城市', '区域', '门店等级', '店型', '价格树映射', '参促状态', '下发通道']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STORES:
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5], '%s|%s|<品类>' % (s[3], s[4]), '参促', '收银+电子价签'])
autowidth(ws, [8, 28, 8, 8, 10, 10, 28, 10, 18]); wrap_all(ws, 4)

ws2 = wb.create_sheet('区域等级覆盖')
ws2.append(['区域', 'A级门店', 'B级门店', 'C级门店', '本期组合数', '期望行数(×8SKU)']); style_header(ws2, 1, 6)
for region in REGIONS:
    gs = {g: [s[0] for s in STORES if ST[s[0]]['region'] == region and ST[s[0]]['grade'] == g] for g in GRADE_ORDER}
    n = sum(len(v) for v in gs.values())
    ws2.append([region, '/'.join(gs['A级']) or '—', '/'.join(gs['B级']) or '—', '/'.join(gs['C级']) or '—', n, n * 8])
autowidth(ws2, [8, 14, 14, 14, 12, 18]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('生效与下发')
ws3.append(['节点', '时刻', '动作']); style_header(ws3, 1, 3)
for row in [
    ['候选导入截止', IMPORT_AT, '门店调整申请与价格树初算合并导入'],
    ['审核基准日', AUDIT_DATE, '完成矩阵一致性/毛利/收敛/时序四类校验'],
    ['配置锁定', LOCK_AT, '锁定后只读，紧急变更须总部价格管理员审批'],
    ['发布下发', PUBLISH_AT, '下发收银系统与电子价签，门店开业前抽检'],
    ['促销生效', dt_s(W_START), '全量72行统一生效'],
    ['促销结束', dt_s(W_END), '促销价最后有效分钟'],
    ['恢复日常价', ROLLBACK_AT, '全部SKU恢复日常零售价'],
]:
    ws3.append(row)
autowidth(ws3, [16, 20, 76]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_门店区域等级映射.xlsx')); print('att04 done')

# ============================================================
# 附件05 价格树导入与门店调整申请
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '导入价格配置单'
write_title(ws, '棉朵BloomBaby · 附件05 价格树导入与门店调整申请（批次%s，候选物理行72）' % BATCH, 15)
ws.append([])
hdr = ['配置行号', 'SKU编码', '品名', '品类', '店码', '门店', '区域', '等级', '叶子节点', '叶子价(元)', '导入价(元)', '例外申请', '审批状态', '生效起', '生效止', '版本/录入时间']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in candidate:
    ws.append([r['row'], r['sku'], SK[r['sku']]['name'], SK[r['sku']]['cat'], r['store'], ST[r['store']]['name'],
               ST[r['store']]['region'], ST[r['store']]['grade'], r['leaf'], r['leaf_price'], r['price'],
               r['adj'] or '—', r['approval'], r['start'], r['end'], '%s/%s' % (r['version'], r['entry_at'])])
autowidth(ws, [10, 10, 24, 9, 8, 26, 8, 8, 24, 11, 11, 11, 10, 17, 17, 22]); wrap_all(ws, 4)

ws2 = wb.create_sheet('门店调整申请')
ws2.append(['申请号', 'SKU编码', '店码', '叶子价(元)', '申请价(元)', '较叶子价让利(元)', '审批状态', '申请理由', '申请时间']); style_header(ws2, 1, 9)
for a in sorted(ADJUST.values(), key=lambda x: x['adj']):
    ws2.append([a['adj'], a['sku'], a['store'], a['leaf_price'], a['req'], a['diff'], a['approval'], a['reason'], a['at']])
autowidth(ws2, [10, 10, 8, 11, 11, 15, 10, 56, 17]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('批次元数据')
ws3.append(['项目', '值', '说明']); style_header(ws3, 1, 3)
for row in [
    ['批次号', BATCH, '2026春季会员节分级折扣价格树'],
    ['导入截止', IMPORT_AT, '候选配置合并时点'],
    ['期望组合', '72个SKU×门店键', '8 SKU×9门店；物理行数不能替代键完整性'],
    ['候选物理行', '72行', '物理行数不能替代键完整性，须按SKU×门店键逐键复核'],
    ['调整申请', '12条', '总部已批10条，待审批2条'],
    ['锁定/下发', '%s / %s' % (LOCK_AT, PUBLISH_AT), '锁定后只读，下发收银与电子价签'],
]:
    ws3.append(row)
autowidth(ws3, [16, 28, 80]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_价格树导入与调整申请.xlsx')); print('att05 done')

# ============================================================
# deliverable《分级折扣价格树配置方案.xlsx》（8 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置总览'
write_title(ws, '棉朵BloomBaby · 分级折扣价格树配置方案 · 配置总览（批次%s · 审核基准日%s）' % (BATCH, AUDIT_DATE), 6)
ws.append([])
ws.append(['配置项', '数值', '占比/口径', '说明', '', '']); style_header(ws, ws.max_row, 6)
overview = [
    ['三维价格树叶子', '48个', '4区域×3等级×4品类', 'active叶子%d个，inactive占位12个' % len(ACTIVE_LEAVES)],
    ['期望价格组合', '72个', '8SKU×9门店', '候选物理行72不能掩盖缺失/重复'],
    ['初始校验命中', '%d项' % validation_items, '矩阵%d+毛利%d+倒挂%d+时序%d' % (matrix_items, len(margin_rows), len(conv_rows), len(timing_rows)), '全部为发布前阻断项'],
    ['调整申请', '12条', '接受4/拦截或驳回8', '接受ADJ-01/02/03/04'],
    ['最终价格表', '72行', '叶子价68+批准例外价4', '完整唯一，可下发'],
    ['最终平均折扣', pct2(avg_disc), '简单平均，平均让利%s' % pct2(1 - avg_disc), '按72行算术平均'],
    ['最终毛利率', '算术%s/加权%s' % (pct2(avg_margin), pct2(weighted_margin)), '全部≥品类底线', '最低贴线：%s×%s %s vs 底线%s' % (closest['sku'], closest['store'], pct2(closest['margin']), pct1(closest['floor']))],
    ['单件让利合计', '%.1f元' % markdown_total, '72组合各1件校验口径', '品牌%.2f/门店%.2f' % (brand_share, store_share)],
]
for row in overview:
    ws.append(row + ['', ''])
ws.append([])
ws.append(['校验层', '初始命中', '处置后', '关键对象', '', '']); style_header(ws, ws.max_row, 6)
for row in [
    ['矩阵一致性', '%d项' % matrix_items, '清零', '缺BB-FS02×E1；重BB-YP01×S2；未授权ADJ-11/12'],
    ['毛利底线', '%d行' % len(margin_rows), '清零', 'ADJ-08/09/10恢复叶子价'],
    ['价格收敛', '%d组' % len(conv_rows), '清零', 'ADJ-05/06/07低等级倒挂拦截'],
    ['生效时序', '%d行' % len(timing_rows), '清零', 'BB-ZN01×W1晚生效；BB-YP02×E2越界'],
]:
    ws.append(row + ['', ''])
autowidth(ws, [24, 22, 34, 72, 4, 4]); wrap_all(ws, 4)

ws = wb.create_sheet('三维价格树矩阵')
write_title(ws, '配置方案 · 三维价格树矩阵（48叶子；active%d，inactive12）' % len(ACTIVE_LEAVES), 11)
ws.append([])
hdr = ['叶子节点', '区域', '等级', '品类', '折扣率', 'active门店', '品类SKU数', '价格组合数', '品类等级顺序', '发布状态', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for x in LEAVES:
    ncomb = len(x['stores']) * len(x['skus'])
    ws.append([x['leaf'], x['region'], x['grade'], x['cat'], '%.2f' % x['factor'], '/'.join(x['stores']) or '—',
               len(x['skus']), ncomb, 'A级≤B级≤C级', '发布' if x['stores'] else '占位不发布',
               '本期有门店映射' if x['stores'] else '无门店映射，仅保留矩阵完整性'])
autowidth(ws, [24, 8, 8, 10, 9, 14, 11, 11, 18, 12, 36]); wrap_all(ws, 4)

ws = wb.create_sheet('矩阵一致性校验')
write_title(ws, '配置方案 · 矩阵一致性校验（初始4项：缺1/重1/未授权2；处置后72键完整唯一）', 8)
ws.append([])
ws.append(['缺陷类型', '对象', '证据值', '初始影响', '处置动作', '最终值', '复核结果', '']); style_header(ws, ws.max_row, 8)
ws.append(['缺失组合', 'BB-FS02×E1', '期望72键中缺失1键', 'E1门店果蔬泥无生效价', '按华东A级辅食叶子0.75补录', '29.9元', '通过', ''])
ws.append(['重复组合', 'BB-YP01×S2', 'V1=59.9(2026-02-24 09:12)；V2=60.8(2026-02-25 17:30)', '同键两版本冲突', '保留最新V2，作废V1', '60.8元', '通过', ''])
for a in sorted([x for x in ADJUST.values() if x['approval'] != '总部已批'], key=lambda x: x['adj']):
    ws.append(['未授权偏离', '%s×%s(%s)' % (a['sku'], a['store'], a['adj']), '叶子价%.1f→申请价%.1f' % (a['leaf_price'], a['req']),
               '未完成总部审批', '驳回偏离并恢复叶子价', '%.1f元' % a['leaf_price'], '通过', ''])
ws.append([])
ws.append(['复核口径', '最终SKU×门店键', '%d个' % len(final_rows), '重复0/缺失0', '全部通过', '—', '通过', ''])
autowidth(ws, [14, 24, 48, 30, 42, 12, 10, 4]); wrap_all(ws, 4)

ws = wb.create_sheet('SKU门店价格表')
write_title(ws, '配置方案 · SKU门店价格表（最终72行；生效%s~%s）' % (dt_s(W_START), dt_s(W_END)), 18)
ws.append([])
hdr = ['序号', 'SKU编码', '品名', '品类', '店码', '门店', '区域', '等级', '叶子节点', '日常价', '叶子价', '发布价', '折扣率', '毛利率', '毛利底线', '价格类型', '生效起', '生效止']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, r in enumerate(final_rows, 1):
    ws.append([i, r['sku'], r['sku_name'], r['cat'], r['store'], r['store_name'], r['region'], r['grade'], r['leaf'],
               r['retail'], r['leaf_price'], r['price'], '%.4f' % r['factor'], pct2(r['margin']), pct1(r['floor']),
               r['price_type'] + ('/' + r['adj'] if r['adj'] else ''), r['start'], r['end']])
autowidth(ws, [7, 10, 24, 9, 8, 26, 8, 8, 24, 9, 9, 9, 9, 10, 10, 20, 17, 17]); wrap_all(ws, 4)

ws = wb.create_sheet('价格收敛校验')
write_title(ws, '配置方案 · 价格收敛校验（规则：同SKU同区域 A级≤B级≤C级；初始3组倒挂，最终清零）', 9)
ws.append([])
ws.append(['倒挂组', 'SKU', '区域', '高等级价格', '低等级申请价', '倒挂差额', '违规行', '处置', '最终复核']); style_header(ws, ws.max_row, 9)
for i, g in enumerate(conv_groups, 1):
    adj = ADJUST[g['adj']]
    ws.append(['INV-%d' % i, g['sku'], g['region'], '%s/%s %.1f' % (g['higher'], g['high_store'], g['high_price']),
               '%s/%s %.1f' % (g['lower'], g['low_store'], g['low_price']), '%.1f' % g['gap'], g['row'],
               '拦截%s，恢复叶子价%.1f' % (g['adj'], adj['leaf_price']), '通过'])
ws.append([])
ws.append(['最终复核', '32个SKU×区域序列', '逐键检查', 'A≤B≤C', '无倒挂', '', '', '', ''])
autowidth(ws, [10, 10, 8, 24, 24, 11, 12, 44, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('毛利底线拦截')
write_title(ws, '配置方案 · 毛利底线拦截（初始3行击穿，全部恢复叶子价；最终最低贴线%s）' % pct2(closest['margin']), 10)
ws.append([])
ws.append(['申请号', 'SKU', '品类', '门店', '叶子价', '申请价', '成本', '申请毛利率', '品类底线', '处置']); style_header(ws, ws.max_row, 10)
for r in margin_rows:
    a = ADJUST[r['adj']]
    ws.append([a['adj'], a['sku'], SK[a['sku']]['cat'], ST[a['store']]['name'], a['leaf_price'], a['req'], SK[a['sku']]['cost'],
               pct2(a['margin']), pct1(a['floor']), '拦截并恢复叶子价%.1f' % a['leaf_price']])
ws.append([])
ws.append(['贴线通过样本', closest['sku'], closest['cat'], closest['store_name'], closest['leaf_price'], closest['price'], closest['cost'],
           pct2(closest['margin']), pct1(closest['floor']), '高于底线%.2f个百分点，不得误判' % ((closest['margin'] - closest['floor']) * 100)])
autowidth(ws, [10, 10, 9, 26, 9, 9, 9, 12, 10, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('调整申请处置')
write_title(ws, '配置方案 · 调整申请处置（12条：接受4/拦截或驳回8）', 10)
ws.append([])
ws.append(['申请号', 'SKU', '店码', '叶子价', '申请价', '较叶子让利', '审批状态', '申请毛利率', '处置', '依据']); style_header(ws, ws.max_row, 10)
for a in sorted(ADJUST.values(), key=lambda x: x['adj']):
    ws.append([a['adj'], a['sku'], a['store'], a['leaf_price'], a['req'], a['diff'], a['approval'], pct2(a['margin']),
               a['decision'], a['cause']])
autowidth(ws, [10, 10, 8, 9, 9, 12, 10, 12, 10, 68]); wrap_all(ws, 4)

ws = wb.create_sheet('生效时序与分摊')
write_title(ws, '配置方案 · 生效时序与分摊（叠加限制+财务口径+发布闭环）', 7)
ws.append([])
ws.append(['节点', '时刻', '动作/口径', '', '', '', '']); style_header(ws, ws.max_row, 7)
for row in [
    ['候选导入截止', IMPORT_AT, '价格树初算与12条调整申请合并'],
    ['审核基准日', AUDIT_DATE, '四类校验完成，12项初始命中全部处置'],
    ['配置锁定', LOCK_AT, '锁定后只读，紧急变更须总部价格管理员审批'],
    ['发布下发', PUBLISH_AT, '72行下发收银与电子价签'],
    ['促销生效', dt_s(W_START), '全量统一生效'],
    ['促销结束', dt_s(W_END), '最后有效分钟'],
    ['恢复日常价', ROLLBACK_AT, '全部恢复日常零售价'],
]:
    ws.append([row[0], row[1], row[2], '', '', '', ''])
ws.append([])
ws.append(['分摊项', '金额(元)', '口径', '', '', '', '']); style_header(ws, ws.max_row, 7)
for row in [
    ['叶子价让利合计', '%.1f' % leaf_markdown_total, '72组合各1件校验口径；品牌70%/门店30%'],
    ['例外价追加让利', '%.1f' % exception_extra, 'ADJ-01/02/03/04相对叶子价新增让利，门店100%承担'],
    ['品牌承担', '%.2f' % brand_share, '%.1f×70%%' % leaf_markdown_total],
    ['门店承担', '%.2f' % store_share, '%.1f×30%%+%.1f' % (leaf_markdown_total, exception_extra)],
    ['单件让利合计', '%.1f' % markdown_total, '品牌%.2f+门店%.2f' % (brand_share, store_share)],
]:
    ws.append([row[0], row[1], row[2], '', '', '', ''])
ws.append([])
ws.append(['叠加规则', '价格树促销价不叠加会员95折、平台券、门店券；积分按实收金额正常累积', '', '', '', '', ''])
autowidth(ws, [18, 24, 78, 4, 4, 4, 4]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '分级折扣价格树配置方案.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    batch=BATCH, activity=ACTIVITY, audit_date=AUDIT_DATE,
    import_at=IMPORT_AT, lock_at=LOCK_AT, publish_at=PUBLISH_AT,
    window=dict(start=dt_s(W_START), end=dt_s(W_END), span_h=round(WINDOW_H, 2), rollback=ROLLBACK_AT),
    dimensions=dict(regions=len(REGIONS), grades=len(GRADE_ORDER), categories=len(CATS),
                    leaves=len(LEAVES), active_leaves=len(ACTIVE_LEAVES), inactive_leaves=len(LEAVES) - len(ACTIVE_LEAVES),
                    stores=len(STORES), skus=len(SKUS), expected_rows=len(expected_keys)),
    candidate=dict(physical_rows=len(candidate), normalized_keys=len(normalized),
                   missing=[list(k) for k in missing_keys], duplicate=[list(k) for k in duplicate_keys],
                   unauthorized=[r['adj'] for r in unauth_rows], matrix_items=matrix_items,
                   margin_rows=[r['adj'] for r in margin_rows], convergence_rows=[r['adj'] for r in conv_rows],
                   timing_rows=['%s×%s' % (r['sku'], r['store']) for r in timing_rows],
                   validation_items=validation_items),
    adjustments=dict(total=len(ADJUST), accepted=len(accepted), rejected=len(rejected),
                     accepted_ids=sorted(a['adj'] for a in accepted), rejected_ids=sorted(a['adj'] for a in rejected),
                     detail=[dict(adj=a['adj'], sku=a['sku'], store=a['store'], leaf_price=a['leaf_price'],
                                  req=a['req'], margin=round(a['margin'], 4), floor=a['floor'],
                                  decision=a['decision'], cause=a['cause'])
                             for a in sorted(ADJUST.values(), key=lambda x: x['adj'])]),
    final=dict(rows=len(final_rows), leaf_rows=sum(1 for r in final_rows if r['price_type'] == '价格树叶子价'),
               exception_rows=sum(1 for r in final_rows if r['price_type'] == '批准例外价'),
               avg_discount=round(avg_disc, 4), avg_margin=round(avg_margin, 4), weighted_margin=round(weighted_margin, 4),
               markdown_total=markdown_total, leaf_markdown_total=leaf_markdown_total,
               exception_extra=exception_extra, brand_share=brand_share, store_share=store_share,
               min_floor_gap=dict(sku=closest['sku'], store=closest['store'], price=closest['price'],
                                  margin=round(closest['margin'], 4), floor=closest['floor'],
                                  gap=round(closest['margin'] - closest['floor'], 4)),
               convergence_violations=len(final_conv)),
    by_category={k: dict(rows=v['rows'], avg_discount=round(v['avg_disc'], 4), markdown=v['markdown']) for k, v in by_cat.items()},
    by_grade={k: dict(rows=v['rows'], avg_discount=round(v['avg_disc'], 4), markdown=v['markdown']) for k, v in by_grade.items()},
    by_region={k: dict(rows=v['rows'], avg_discount=round(v['avg_disc'], 4), markdown=v['markdown']) for k, v in by_region.items()},
    convergence=[dict(group='INV-%d' % (i + 1), **g) for i, g in enumerate(conv_groups)],
    timing=[dict(row=r['row'], sku=r['sku'], store=r['store'], start=r['start'], end=r['end'],
                 problem=TIMING_FIX[(r['sku'], r['store'])][2]) for r in timing_rows],
    rows=[dict(sku=r['sku'], store=r['store'], region=r['region'], grade=r['grade'], cat=r['cat'],
               retail=r['retail'], leaf_price=r['leaf_price'], price=r['price'], factor=round(r['factor'], 4),
               margin=round(r['margin'], 4), markdown=r['markdown'], type=r['price_type'], adj=r['adj'])
          for r in final_rows],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
