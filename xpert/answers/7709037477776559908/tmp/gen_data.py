#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037477776559908 配置门店促销价格（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 线下门店「棉朵之家」2026年货节大促（核准窗口2026-01-16 00:00~01-23 23:59）
# 前批量改价单 PC-20260116-B01 审核——32条明细行（10SKU×4店部分组合），
# 三维核验：生效时间窗（窗外/提前量72h/时长24~168h）+ 改价链合规（折扣率分品类带/原价抬升≤5%/
# 回涨价=原价±0.5%/促价<L30）+ 跨店冲突检测（同店重叠/同城同价/跨城价差>8%）。
# 判定分级：驳回>退回>通过；冲突检测仅对未被单项校验驳回的行执行。
# 自包含：明细/基准/政策/历史台账全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys
from datetime import datetime
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BATCH = 'PC-20260116-B01'
T0 = datetime(2026, 1, 9, 18, 0)          # 提交截止/审核基准时
AUDIT_DATE = '2026-01-10'
W_START = datetime(2026, 1, 16, 0, 0)     # 核准窗口起
W_END = datetime(2026, 1, 23, 23, 59)     # 核准窗口止（192.0h）
W_SPAN_H = (W_END - W_START).total_seconds() / 3600          # 191.98 ≈ 192.0
LEAD_MIN_H = 72.0
DUR_MIN_H, DUR_MAX_H = 24.0, 168.0
REVERT_TOL = 0.005                         # 回涨价偏差容差 ±0.5%
BASE_HIKE_TOL = 0.05                       # 原价抬升容差 5%（先涨后降线）
CROSS_TOL = 0.08                           # 跨城促价差异率带宽 8%
DISC_HI = 0.95                             # 让利不足线（促价/原价 ≤0.95）
DISC_MIN = {'奶粉': 0.85}                  # 品类折扣率下限；其他=0.65
DISC_MIN_D = 0.65
REWORK_DEADLINE = '2026-01-12 12:00'
L30_SPAN = '2025-12-10~2026-01-08'

fmt_pct = lambda v: '%.1f%%' % (v * 100)
f2 = lambda v: '%.2f' % v
dt_s = lambda d: d.strftime('%Y-%m-%d %H:%M')

# ============================================================
# 主数据
# ============================================================
# 门店：店码/名称/城市/同城同价组/区域/店级
STORES = [
 ('H1', '棉朵之家·杭州西湖银泰店', '杭州', '杭州同价组', '华东', 'A级'),
 ('H2', '棉朵之家·杭州滨江天街店', '杭州', '杭州同价组', '华东', 'B级'),
 ('S1', '棉朵之家·上海环球港店', '上海', '上海(单店)', '华东', 'A级'),
 ('C1', '棉朵之家·成都万象城店', '成都', '成都(单店)', '西南', 'B级'),
]
ST = {s[0]: dict(code=s[0], name=s[1], city=s[2], grp=s[3], region=s[4], lvl=s[5]) for s in STORES}
SAME_CITY = {'杭州同价组': ['H1', 'H2']}    # 同价组>1店才触发同城同价

# SKU：编码/品名/品类/单位/系统登记日常零售价D/近30天最低成交价L30/L30出现日期
SKUS = [
 ('BB-NF01', '婴幼儿配方奶粉1段800g', '奶粉', '罐', 328.0, 318.0, '2025-12-20'),
 ('BB-NF02', '婴幼儿配方奶粉3段800g', '奶粉', '罐', 298.0, 289.0, '2025-12-20'),
 ('BB-ZN01', '棉柔纸尿裤L码64片', '纸尿裤', '包', 139.0, 129.0, '2025-12-14'),
 ('BB-ZN02', '棉柔纸尿裤XL码54片', '纸尿裤', '包', 129.0, 119.0, '2025-12-14'),
 ('BB-FS01', '婴幼儿营养米粉225g', '辅食', '盒', 49.9, 45.9, '2025-12-25'),
 ('BB-FS02', '婴幼儿果蔬泥6袋组合装', '辅食', '组', 39.9, 36.9, '2025-12-25'),
 ('BB-YP01', '婴儿舒润润肤乳200ml', '用品', '瓶', 79.0, 72.0, '2025-12-15'),
 ('BB-YP02', '婴儿多效洗衣液1.2L', '用品', '瓶', 45.9, 42.9, '2025-12-18'),
 ('BB-YP03', '儿童保温水杯350ml', '用品', '个', 129.0, 119.0, '2025-12-15'),
 ('BB-FS03', '婴幼儿磨牙饼干80g', '辅食', '盒', 29.9, 27.9, '2025-12-22'),
]
SK = {s[0]: dict(code=s[0], name=s[1], cat=s[2], unit=s[3], D=s[4], L30=s[5], L30d=s[6])
      for s in SKUS}

# 改价明细行：行号/SKU/店码/申请原价/申请促价/生效起/生效止/回涨价/申请人
D = lambda m, d, h, mi: datetime(2026, m, d, h, mi)
ROWS = [
 (1, 'BB-NF01', 'H1', 328.0, 289.0, D(1, 16, 0, 0), D(1, 18, 23, 59), 328.0, 'H1店长'),
 (2, 'BB-NF01', 'H2', 328.0, 289.0, D(1, 16, 0, 0), D(1, 18, 23, 59), 328.0, 'H2店长'),
 (3, 'BB-NF01', 'S1', 328.0, 299.0, D(1, 16, 0, 0), D(1, 18, 23, 59), 328.0, 'S1店长'),
 (4, 'BB-NF01', 'C1', 328.0, 279.0, D(1, 16, 0, 0), D(1, 18, 23, 59), 328.0, 'C1店长'),
 (5, 'BB-NF02', 'H1', 298.0, 269.0, D(1, 17, 0, 0), D(1, 20, 23, 59), 298.0, 'H1店长'),
 (6, 'BB-NF02', 'H2', 298.0, 239.0, D(1, 17, 0, 0), D(1, 20, 23, 59), 298.0, 'H2店长'),
 (7, 'BB-NF02', 'C1', 298.0, 285.0, D(1, 17, 0, 0), D(1, 20, 23, 59), 298.0, 'C1店长'),
 (8, 'BB-ZN01', 'H1', 139.0, 102.0, D(1, 19, 0, 0), D(1, 21, 23, 59), 139.0, 'H1店长'),
 (9, 'BB-ZN01', 'H2', 139.0, 95.0, D(1, 19, 0, 0), D(1, 21, 23, 59), 139.0, 'H2店长'),
 (10, 'BB-ZN01', 'S1', 139.0, 99.0, D(1, 19, 0, 0), D(1, 21, 23, 59), 139.0, 'S1店长'),
 (11, 'BB-ZN01', 'C1', 139.0, 101.0, D(1, 19, 0, 0), D(1, 21, 23, 59), 139.0, 'C1店长'),
 (12, 'BB-ZN02', 'H1', 129.0, 99.0, D(1, 16, 0, 0), D(1, 23, 23, 59), 129.0, 'H1店长'),
 (13, 'BB-ZN02', 'H2', 129.0, 99.0, D(1, 17, 0, 0), D(1, 19, 23, 59), 129.0, 'H2店长'),
 (14, 'BB-ZN02', 'S1', 129.0, 95.0, D(1, 17, 0, 0), D(1, 19, 23, 59), 129.0, 'S1店长'),
 (15, 'BB-FS01', 'H1', 49.9, 39.9, D(1, 14, 0, 0), D(1, 16, 23, 59), 49.9, 'H1店长'),
 (16, 'BB-FS01', 'H2', 49.9, 39.9, D(1, 17, 0, 0), D(1, 19, 23, 59), 49.9, 'H2店长'),
 (17, 'BB-FS01', 'S1', 49.9, 41.9, D(1, 17, 0, 0), D(1, 19, 23, 59), 49.9, 'S1店长'),
 (18, 'BB-FS02', 'H1', 39.9, 29.9, D(1, 18, 0, 0), D(1, 20, 23, 59), 42.9, 'H1店长'),
 (19, 'BB-FS02', 'H2', 39.9, 29.9, D(1, 18, 0, 0), D(1, 20, 23, 59), 39.9, 'H2店长'),
 (20, 'BB-FS02', 'C1', 39.9, 31.9, D(1, 18, 0, 0), D(1, 20, 23, 59), 39.9, 'C1店长'),
 (21, 'BB-YP01', 'H1', 89.0, 69.0, D(1, 19, 0, 0), D(1, 21, 23, 59), 89.0, 'H1店长'),
 (22, 'BB-YP01', 'H2', 79.0, 69.0, D(1, 19, 0, 0), D(1, 21, 23, 59), 79.0, 'H2店长'),
 (23, 'BB-YP01', 'S1', 79.0, 71.0, D(1, 19, 0, 0), D(1, 21, 23, 59), 79.0, 'S1店长'),
 (24, 'BB-YP02', 'H1', 45.9, 36.9, D(1, 20, 10, 0), D(1, 20, 15, 59), 45.9, 'H1店长'),
 (25, 'BB-YP02', 'H2', 45.9, 36.9, D(1, 18, 0, 0), D(1, 20, 23, 59), 45.9, 'H2店长'),
 (26, 'BB-YP02', 'S1', 45.9, 39.9, D(1, 18, 0, 0), D(1, 20, 23, 59), 45.9, 'S1店长'),
 (27, 'BB-YP02', 'S1', 45.9, 37.9, D(1, 19, 0, 0), D(1, 21, 23, 59), 45.9, 'S1店长'),
 (28, 'BB-YP03', 'H1', 129.0, 99.0, D(1, 16, 0, 0), D(1, 18, 23, 59), 129.0, 'H1店长'),
 (29, 'BB-YP03', 'S1', 129.0, 89.0, D(1, 16, 0, 0), D(1, 18, 23, 59), 129.0, 'S1店长'),
 (30, 'BB-YP03', 'C1', 129.0, 95.0, D(1, 16, 0, 0), D(1, 18, 23, 59), 129.0, 'C1店长'),
 (31, 'BB-FS03', 'H1', 29.9, 27.9, D(1, 19, 0, 0), D(1, 21, 23, 59), 29.9, 'H1店长'),
 (32, 'BB-FS03', 'C1', 29.9, 25.9, D(1, 19, 0, 0), D(1, 21, 23, 59), 29.9, 'C1店长'),
]

# ============================================================
# 审核引擎（PRC-01~10）
# ============================================================
def overlap(a1, a2, b1, b2):
    return a1 <= b2 and b1 <= a2

R = []
for no, sku, st, base, promo, s, e, revert, who in ROWS:
    disc = promo / base
    dur_h = (e - s).total_seconds() / 3600
    lead_h = (s - T0).total_seconds() / 3600
    hike = base / SK[sku]['D'] - 1                    # 原价抬升率
    rdev = abs(revert - base) / base                  # 回涨价偏差率
    r = dict(no=no, sku=sku, sku_name=SK[sku]['name'], cat=SK[sku]['cat'],
             store=st, store_name=ST[st]['name'], city=ST[st]['city'], grp=ST[st]['grp'],
             base=base, promo=promo, disc=disc, s=s, e=e, dur_h=dur_h, lead_h=lead_h,
             revert=revert, who=who, D=SK[sku]['D'], L30=SK[sku]['L30'],
             hike=hike, rdev=rdev, v=[], verdict=None, conflict=None)
    # ---- 单项校验（PRC-02/03/05/06）：驳回级在前，退回级在后 ----
    if s < W_START or e > W_END:
        r['v'].append(('窗外：生效区间未完整落于核准窗口', '驳回'))
    if promo >= base:
        r['v'].append(('促价不低于原价', '驳回'))
    if disc < DISC_MIN.get(SK[sku]['cat'], DISC_MIN_D):
        r['v'].append(('破价：折扣率%.4f低于品类下限%.2f' % (disc, DISC_MIN.get(SK[sku]['cat'], DISC_MIN_D)), '驳回'))
    if hike > BASE_HIKE_TOL:
        r['v'].append(('先涨后降：原价%.1f较系统日常价%.1f抬升%.1f%%>5%%' % (base, SK[sku]['D'], hike * 100), '驳回'))
    if rdev > REVERT_TOL:
        r['v'].append(('回涨价%.1f≠原价%.1f偏差%.1f%%>0.5%%' % (revert, base, rdev * 100), '驳回'))
    if not (DUR_MIN_H <= dur_h <= DUR_MAX_H):
        r['v'].append(('时长越界：%.1fh∉[24h,168h]' % dur_h, '退回'))
    if lead_h < LEAD_MIN_H:
        r['v'].append(('提前量不足：%.1fh<72h' % lead_h, '退回'))
    if disc > DISC_HI:
        r['v'].append(('让利不足：折扣率%.4f>0.95' % disc, '退回'))
    if promo >= SK[sku]['L30']:
        r['v'].append(('未创30天新低：促价%.1f≥L30=%.1f' % (promo, SK[sku]['L30']), '退回'))
    r['verdict'] = '驳回' if any(t == '驳回' for _, t in r['v']) else ('退回' if r['v'] else '通过')
    R.append(r)

# ---- 冲突检测（PRC-04）：仅对未被驳回的行；同店重叠→同城同价→跨城价差 ----
groups = []
alive = [r for r in R if r['verdict'] != '驳回']
# (a) 同店同SKU窗口重叠 → 组内驳回
seen = {}
for r in alive:
    seen.setdefault((r['sku'], r['store']), []).append(r)
for (sku, st), rows in seen.items():
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            a, b = rows[i], rows[j]
            if overlap(a['s'], a['e'], b['s'], b['e']):
                gid = 'G%d' % (len(groups) + 1)
                groups.append(dict(gid=gid, type='同店窗口重叠', sku=sku, store=st,
                                   rows=[a['no'], b['no']], verdict='驳回',
                                   desc='同店同SKU生效窗口重叠（行%d %s~%s 与 行%d %s~%s）'
                                        % (a['no'], dt_s(a['s'])[5:], dt_s(a['e'])[5:],
                                           b['no'], dt_s(b['s'])[5:], dt_s(b['e'])[5:])))
                a['v'].append(('同店同SKU窗口重叠冲突(%s)' % gid, '驳回')); a['verdict'] = '驳回'; a['conflict'] = gid
                b['v'].append(('同店同SKU窗口重叠冲突(%s)' % gid, '驳回')); b['verdict'] = '驳回'; b['conflict'] = gid
# (b) 同城同价组：同SKU窗口重叠且促价不一致 → 组内驳回
alive = [r for r in R if r['verdict'] != '驳回']
for grp_name, stores in SAME_CITY.items():
    bysku = {}
    for r in alive:
        if r['grp'] == grp_name:
            bysku.setdefault(r['sku'], []).append(r)
    for sku, rows in bysku.items():
        prices = set(round(r['promo'], 2) for r in rows)
        if len(rows) > 1 and len(prices) > 1:
            # 窗口存在重叠才构成同时段同价义务
            ovs = [rows[i] for i in range(len(rows))
                   if any(overlap(rows[i]['s'], rows[i]['e'], rows[j]['s'], rows[j]['e'])
                          for j in range(len(rows)) if j != i)]
            if len(ovs) > 1 and len(set(round(x['promo'], 2) for x in ovs)) > 1:
                gid = 'G%d' % (len(groups) + 1)
                plist = '/'.join('行%d %.1f(%s)' % (x['no'], x['promo'], x['store']) for x in ovs)
                groups.append(dict(gid=gid, type='同城同价冲突', sku=sku, store=grp_name,
                                   rows=[x['no'] for x in ovs], verdict='驳回',
                                   desc='同城同价组促价不一致：%s' % plist))
                for x in ovs:
                    x['v'].append(('同城同价冲突(%s)' % gid, '驳回')); x['verdict'] = '驳回'; x['conflict'] = gid
# (c) 跨城价差：存活行按SKU分簇（窗口重叠传递闭包），促价较簇内最低价>8% → 退回
alive = [r for r in R if r['verdict'] != '驳回']
bysku = {}
for r in alive:
    bysku.setdefault(r['sku'], []).append(r)
for sku, rows in bysku.items():
    rows = sorted(rows, key=lambda r: r['s'])
    clusters = []
    for r in rows:
        placed = False
        for cl in clusters:
            if any(overlap(r['s'], r['e'], x['s'], x['e']) for x in cl):
                cl.append(r); placed = True; break
        if not placed:
            clusters.append([r])
    for cl in clusters:
        if len(set(x['city'] for x in cl)) < 2:
            continue
        pmin = min(x['promo'] for x in cl)
        for x in cl:
            dev = x['promo'] / pmin - 1
            x['cdev'] = dev
            if dev > CROSS_TOL:
                gid = 'G%d' % (len(groups) + 1)
                groups.append(dict(gid=gid, type='跨城价差超限', sku=sku, store=x['store'],
                                   rows=[x['no']], verdict='退回',
                                   desc='促价%.1f较SKU存活行最低促价%.1f高%.1f%%>8%%带宽' % (x['promo'], pmin, dev * 100)))
                x['v'].append(('跨城价差超限(%s)：促价%.1f较基准价%.1f高%.1f%%' % (gid, x['promo'], pmin, dev * 100), '退回'))
                x['verdict'] = '退回'; x['conflict'] = gid

for r in R:
    r.setdefault('cdev', 0.0)

# ============================================================
# 汇总
# ============================================================
n_pass = sum(1 for r in R if r['verdict'] == '通过')
n_rej = sum(1 for r in R if r['verdict'] == '驳回')
n_rew = sum(1 for r in R if r['verdict'] == '退回')
assert n_pass == 19 and n_rej == 8 and n_rew == 5, (n_pass, n_rej, n_rew)
vio_rows = [r for r in R if r['v']]
def has(r, keys):
    return any(any(k in txt for k in keys) for txt, _ in r['v'])
n_window = sum(1 for r in vio_rows if has(r, ['窗外', '时长', '提前量']))
n_chain = sum(1 for r in vio_rows if has(r, ['促价不低于', '破价', '先涨后降', '回涨价', '让利不足', '未创30天新低']))
n_conf = sum(1 for r in vio_rows if has(r, ['冲突', '价差']))
assert (n_window, n_chain, n_conf) == (3, 5, 5), (n_window, n_chain, n_conf)

by_store = {s[0]: dict(total=0, 通过=0, 驳回=0, 退回=0) for s in STORES}
by_sku = {s[0]: dict(total=0, 通过=0, 驳回=0, 退回=0) for s in SKUS}
for r in R:
    by_store[r['store']]['total'] += 1; by_store[r['store']][r['verdict']] += 1
    by_sku[r['sku']]['total'] += 1; by_sku[r['sku']][r['verdict']] += 1

passed = [r for r in R if r['verdict'] == '通过']
avg_disc = sum(r['disc'] for r in passed) / len(passed)
avg_md = 1 - avg_disc
sum_md = sum(r['base'] - r['promo'] for r in passed)

print('=== 判定汇总 ===')
print('通过%d(%.1f%%) 驳回%d(%.1f%%) 退回%d(%.1f%%) 违规%d' %
      (n_pass, n_pass / 32 * 100, n_rej, n_rej / 32 * 100, n_rew, n_rew / 32 * 100, len(vio_rows)))
print('维度违规行: 时间窗%d 改价链%d 冲突%d' % (n_window, n_chain, n_conf))
for g in groups:
    print('冲突组 %s %s %s 行%s -> %s | %s' % (g['gid'], g['type'], g['sku'], g['rows'], g['verdict'], g['desc']))
print('通过行: 折扣率%.4f~%.4f 平均%.4f 让利合计%.1f' %
      (min(r['disc'] for r in passed), max(r['disc'] for r in passed), avg_disc, sum_md))
print('=== 逐行判定 ===')
for r in R:
    print('行%02d %s %s 原%.1f 促%.1f 折%.4f %s~%s 时长%.1fh 回%.1f -> %s | %s'
          % (r['no'], r['sku'], r['store'], r['base'], r['promo'], r['disc'],
             dt_s(r['s'])[5:11], dt_s(r['e'])[5:11], r['dur_h'], r['revert'], r['verdict'],
             ';'.join(t for t, _ in r['v']) or '—'))

# ============================================================
# 附件01 批量改价审核规则（PRC-01~10）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审核规则'
write_title(ws, '棉朵BloomBaby · 附件01 批量改价审核规则（PRC-01~10，适用批次%s，审核基准时%s）' % (BATCH, dt_s(T0)), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定口径/测算口径', '输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['PRC-01', '审核范围与口径', '审核对象=批量改价单%s（32条明细行=10个SKU×4家参促门店部分组合）；审核基准时T0=%s（提交截止时点）；核准大促窗口=2026-01-16 00:00~2026-01-23 23:59（192.0h，年货节）；同城同价组=杭州{H1西湖银泰店,H2滨江天街店}；判定优先级=驳回>退回>通过' % (BATCH, dt_s(T0)), '审核范围与判定时点'],
 ['PRC-02', '生效时间窗核验', '三项核验：①生效区间完整落于核准窗口内（生效起≥窗口起点且生效止≤窗口终点），违例=窗外→驳回；②提前量=生效起-T0≥72h，不足→退回修改；③生效时长∈[24h,168h]，越界→退回修改', '逐行窗口核验结果'],
 ['PRC-03', '折扣率门槛', '折扣率=促价/原价；品类带宽：奶粉∈[0.85,0.95]，其他品类∈[0.65,0.95]；折扣率低于品类下限=破价→驳回；折扣率>0.95=让利不足（不达大促门槛）→退回修改', '逐行折扣率判定'],
 ['PRC-04', '跨店冲突检测', '仅对未被单项校验驳回的行执行，顺序固定：①同店同SKU生效窗口重叠→组内全部驳回；②同城同价组内同SKU窗口重叠且促价不一致→组内全部驳回；③跨城促价差异率=(促价-该SKU存活行最低促价)/最低促价>8%→该行退回修改（对齐基准价=最低促价×1.08）', '冲突组归组+逐行命中'],
 ['PRC-05', '改价链合规', '「原价→促价→回涨价」三段核验：①申请原价=系统登记日常零售价D，原价抬升率=原价/D-1>5%判先涨后降→驳回；②促价<原价（促价≥原价→驳回）；③回涨价=原价，偏差率=|回涨价-原价|/原价>0.5%→驳回', '逐行链规判定'],
 ['PRC-06', '大促价格力', '促价<近30天最低成交价L30（%s口径）；促价≥L30=未创新低→退回修改（需下调促价低于L30）' % L30_SPAN, '逐行价格力判定'],
 ['PRC-07', '判定分级', '每行取最严重判定：驳回（硬性违规：窗外/促价≥原价/破价/先涨后降/回涨价不符/冲突组）须修正后重新提单走二次审核；退回修改（可修复偏差：时长/提前量/让利不足/价格力/跨城价差）限期%s前修正复核；通过=进入生效排程' % REWORK_DEADLINE, '逐行判定'],
 ['PRC-08', '汇总口径', '通过率/驳回率/退回率按明细行计（分母=32行）；违规维度分布按行去重计（一行多项违规仅计入首命中维度：时间窗→改价链→冲突）；分门店/分SKU判定矩阵按行归属统计', '汇总统计表'],
 ['PRC-09', '审核输出', '逐行输出：判定+命中规则+证据值（折扣率/抬升率/回涨偏差/时长/提前量/差异率）+处置建议；冲突归组给组号与构成行；通过行输出SKU×门店×窗口可执行价格矩阵', '审核报告七部分'],
 ['PRC-10', '生效排程与留档', '通过行按生效起排程下发门店价签与收银系统；驳回行须二次审核通过方可排程；三时点价格链（原价/促价/回涨价）与审核记录留档≥180天备查', '排程指令+留档'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [12, 22, 100, 24]); wrap_all(ws, 4)

ws2 = wb.create_sheet('判定分级与处置')
ws2.append(['判定', '命中条件', '处置', '时限']); style_header(ws2, 1, 4)
for a in [
 ['驳回', '窗外／促价≥原价／破价（折扣率<品类下限）／先涨后降（原价抬升>5%）／回涨价偏差>0.5%／同店重叠冲突／同城同价冲突', '整行驳回，须修正后重新提单，走二次审核，不得进入本次生效排程', '二次审核须于2026-01-14 18:00前完成'],
 ['退回修改', '时长越界／提前量不足／让利不足（折扣率>0.95）／未创30天新低／跨城价差>8%', '退回门店限期修正，修正值须落在规则区间内，复核通过后并入排程', '修正截止%s' % REWORK_DEADLINE],
 ['通过', '三项窗口核验+四项链规核验全部通过且不在任何冲突组内', '按生效起排程下发价签与收银系统', '生效起即排程时点'],
]:
    ws2.append(list(a))
autowidth(ws2, [10, 64, 52, 30]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径速查')
ws3.append(['指标', '公式', '说明']); style_header(ws3, 1, 3)
for a, b, c in [
 ('生效时长', '生效止-生效起（小时）', '∈[24h,168h]；核准窗口自身192.0h，全窗口申报即超上限'),
 ('提前量', '生效起-T0（小时）', '≥72h；T0=2026-01-09 18:00'),
 ('折扣率', '促价/原价', '奶粉∈[0.85,0.95]，其他∈[0.65,0.95]；>0.95=让利不足'),
 ('原价抬升率', '申请原价/系统日常价D-1', '>5%判先涨后降；D见附件03'),
 ('回涨价偏差', '|回涨价-原价|/原价', '>0.5%判回涨价不符'),
 ('跨城差异率', '(促价-SKU存活行最低促价)/最低促价', '>8%退回；存活行=未被驳回行'),
 ('价格力', '促价<L30', 'L30=近30天最低成交价，见附件05'),
]:
    ws3.append([a, b, c])
autowidth(ws3, [14, 44, 52]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_批量改价审核规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 改价申请明细单（32行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '改价明细'
write_title(ws, '棉朵BloomBaby · 附件02 改价申请明细单（批次%s，32行，提交截止%s）' % (BATCH, dt_s(T0)), 12)
ws.append([])
hdr = ['行号', 'SKU编码', '品名', '品类', '门店', '城市', '申请原价(元)', '申请促价(元)', '生效起', '生效止', '回涨价(元)', '申请人']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in R:
    ws.append([r['no'], r['sku'], r['sku_name'], r['cat'], r['store_name'], r['city'],
               r['base'], r['promo'], dt_s(r['s']), dt_s(r['e']), r['revert'], r['who']])
autowidth(ws, [6, 10, 24, 8, 24, 8, 12, 12, 17, 17, 11, 10]); wrap_all(ws, 4)

ws2 = wb.create_sheet('门店清单')
ws2.append(['店码', '门店名称', '城市', '同城同价组', '区域', '店级', '参促说明']); style_header(ws2, 1, 7)
for s in STORES:
    ws2.append(list(s) + ['同城同价组内促价须一致' if s[3] == '杭州同价组' else '单店城市，仅受跨城价差带宽约束'])
autowidth(ws2, [8, 26, 8, 14, 8, 8, 40]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('SKU清单')
ws3.append(['SKU编码', '品名', '品类', '单位', '参促门店数']); style_header(ws3, 1, 5)
for s in SKUS:
    ws3.append([s[0], s[1], s[2], s[3], by_sku[s[0]]['total']])
autowidth(ws3, [10, 24, 8, 8, 12]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_改价申请明细单.xlsx')); print('att02 done')

# ============================================================
# 附件03 日常零售价格基准
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU日常价基准'
write_title(ws, '棉朵BloomBaby · 附件03 日常零售价格基准（系统登记日常零售价D，先涨后降判定分母，基准日%s）' % AUDIT_DATE, 6)
ws.append([])
hdr = ['SKU编码', '品名', '品类', '系统登记日常零售价D(元)', '折扣率下限', '口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    dmin = DISC_MIN.get(s[2], DISC_MIN_D)
    ws.append([s[0], s[1], s[2], s[4], '%.2f' % dmin,
               '原价抬升率=申请原价/D-1>5%%判先涨后降；D生效中且近30天未变' if s[0] != 'BB-YP01' else
               '原价抬升率=申请原价/D-1>5%%判先涨后降；D=79.0生效中（门店01-05自提调价至89未经总部复核，见附件05）'])
autowidth(ws, [10, 24, 8, 20, 12, 66]); wrap_all(ws, 4)

ws2 = wb.create_sheet('门店价格分区')
ws2.append(['店码', '门店名称', '城市', '同城同价组', '跨店价格约束']); style_header(ws2, 1, 5)
for s in STORES:
    ws2.append([s[0], s[1], s[2], s[3],
                '同城同价：同SKU同窗口促价必须与组内门店完全一致' if s[3] == '杭州同价组'
                else '跨城约束：促价较同SKU存活行最低促价差异率≤8%'])
autowidth(ws2, [8, 26, 8, 14, 56]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('日常零售价D', '系统登记的门店在营日常零售价（非促销价），为申请原价的合规基准；大促改价单中原价应等于D'),
 ('先涨后降判定', '申请原价较D抬升>5%判定先涨后降违规（驳回）；抬升率=申请原价/D-1；YP01杭州西湖银泰店申报原价89 vs D=79即抬升12.7%'),
 ('同城同价组', '同一城市多家门店构成同价义务组，本期仅杭州{H1,H2}；同价义务仅约束窗口重叠的促价'),
 ('跨城价差带宽', '同SKU跨城促价差异率以存活行最低促价为基准，>8%的行退回修改对齐（≤基准价×1.08）'),
]:
    ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_日常零售价格基准.xlsx')); print('att03 done')

# ============================================================
# 附件04 年货节价格政策
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '活动政策参数'
write_title(ws, '棉朵BloomBaby · 附件04 2026年货节大促价格政策（核准窗口与全部判定参数）', 4)
ws.append([])
hdr = ['参数项', '参数值', '口径说明', '违反处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a in [
 ['活动名称', '2026年货节门店大促', '线下门店「棉朵之家」4店参促', '—'],
 ['核准生效窗口', '2026-01-16 00:00 ~ 2026-01-23 23:59', '窗口跨度192.0h；改价生效区间须完整落于窗口内', '窗外→驳回'],
 ['提交截止T0', '2026-01-09 18:00', '批量改价单提交截止时点=审核基准时', '—'],
 ['提前量', '≥72h', '生效起距T0不得小于72h', '不足→退回修改'],
 ['生效时长', '[24h,168h]', '短于24h按闪购专项审批、长于168h须拆分时段', '越界→退回修改'],
 ['价格力门槛', '促价<近30天最低成交价L30', '大促促价须创30天新低', '未达→退回修改'],
 ['回涨价', '=原价（偏差≤0.5%）', '促销结束须恢复原价', '超容差→驳回'],
 ['原价抬升', '≤5%（对比系统日常价D）', '防先涨后降虚高原价', '超→驳回'],
 ['跨城价差带宽', '差异率≤8%', '相对同SKU存活行最低促价', '超→退回修改对齐'],
 ['修正时限', REWORK_DEADLINE, '退回行限期修正复核；驳回行重新提单走二次审核', '逾期视为放弃本次大促'],
]:
    ws.append(list(a))
autowidth(ws, [16, 34, 46, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('品类折扣带')
ws2.append(['品类', '折扣率带宽(促价/原价)', '让利幅度区间', '管控说明']); style_header(ws2, 1, 4)
for a in [
 ['奶粉', '[0.85, 0.95]', '让利5%~15%', '婴配粉价格管控严格：低于0.85为破价驳回，高于0.95为让利不足退回'],
 ['纸尿裤', '[0.65, 0.95]', '让利5%~35%', '低于0.65破价驳回，高于0.95让利不足退回'],
 ['辅食', '[0.65, 0.95]', '让利5%~35%', '同上'],
 ['用品', '[0.65, 0.95]', '让利5%~35%', '同上'],
]:
    ws2.append(list(a))
autowidth(ws2, [10, 22, 16, 62]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('违规分级矩阵')
ws3.append(['违规类型', '判定', '处置', '依据']); style_header(ws3, 1, 4)
for a in [
 ['生效窗外', '驳回', '生效区间重报，整体移入核准窗口', 'PRC-02'],
 ['促价≥原价', '驳回', '促价须低于原价', 'PRC-05'],
 ['破价（折扣率<品类下限）', '驳回', '促价上调至品类带宽内重新提单', 'PRC-03'],
 ['先涨后降（原价抬升>5%）', '驳回', '原价须=系统日常价D重新提单', 'PRC-05'],
 ['回涨价偏差>0.5%', '驳回', '回涨价修正=原价重新提单', 'PRC-05'],
 ['同店同SKU窗口重叠', '驳回', '撤一留一或错峰至不重叠重新提单', 'PRC-04'],
 ['同城同价促价不一致', '驳回', '组内促价统一后重新提单', 'PRC-04'],
 ['时长越界', '退回修改', '时长修正至[24h,168h]', 'PRC-02'],
 ['提前量不足', '退回修改', '生效起推迟至T0+72h之后', 'PRC-02'],
 ['让利不足（折扣率>0.95）', '退回修改', '促价下调至≤原价×0.95', 'PRC-03'],
 ['未创30天新低', '退回修改', '促价下调至<L30', 'PRC-06'],
 ['跨城价差>8%', '退回修改', '促价≤SKU存活行最低促价×1.08', 'PRC-04'],
]:
    ws3.append(list(a))
autowidth(ws3, [30, 10, 52, 10]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_年货节价格政策.xlsx')); print('att04 done')

# ============================================================
# 附件05 近90天价格链台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '近30天最低价L30'
write_title(ws, '棉朵BloomBaby · 附件05 近90天价格链台账（L30=%s口径，大促价格力判定分母）' % L30_SPAN, 6)
ws.append([])
hdr = ['SKU编码', '品名', '品类', '近30天最低成交价L30(元)', 'L30出现日期', '口径说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    ws.append([s[0], s[1], s[2], s[5], s[6],
               'L30=%s内4店统一最低成交价（本期统一价盘，各店一致）' % L30_SPAN])
autowidth(ws, [10, 24, 8, 24, 14, 58]); wrap_all(ws, 4)

ws2 = wb.create_sheet('近90天改价历史')
ws2.append(['日期', 'SKU编码', '门店', '类型', '前价(元)', '后价(元)', '说明']); style_header(ws2, 1, 7)
hist = [
 ('2025-10-20', 'BB-NF01', '全部门店', '促销生效', 328.0, 309.0, '双11预热价，2025-10-20~10-31'),
 ('2025-11-01', 'BB-NF01', '全部门店', '促销回涨', 309.0, 328.0, '回涨=原价328.0，合规链样本'),
 ('2025-12-12', 'BB-ZN01', '全部门店', '促销生效', 139.0, 129.0, '双12大促价，2025-12-12~12-14'),
 ('2025-12-15', 'BB-ZN01', '全部门店', '促销回涨', 129.0, 139.0, '回涨=原价139.0，合规链样本'),
 ('2025-12-20', 'BB-NF01', '全部门店', '促销生效', 328.0, 318.0, '会员日价318.0=L30'),
 ('2025-12-21', 'BB-NF01', '全部门店', '促销回涨', 318.0, 328.0, '回涨=原价328.0'),
 ('2025-12-20', 'BB-NF02', '全部门店', '促销生效', 298.0, 289.0, '会员日价289.0=L30'),
 ('2025-12-21', 'BB-NF02', '全部门店', '促销回涨', 289.0, 298.0, '回涨=原价298.0'),
 ('2025-12-25', 'BB-FS01', '全部门店', '促销生效', 49.9, 45.9, '双旦价45.9=L30'),
 ('2025-12-26', 'BB-FS01', '全部门店', '促销回涨', 45.9, 49.9, '回涨=原价49.9'),
 ('2025-12-15', 'BB-YP01', '全部门店', '促销生效', 79.0, 72.0, '暖冬价72.0=L30'),
 ('2025-12-16', 'BB-YP01', '全部门店', '促销回涨', 72.0, 79.0, '回涨=原价79.0'),
 ('2026-01-05', 'BB-YP01', '杭州西湖银泰店H1', '日常调价(门店自提)', 79.0, 89.0, '门店自提日常价79→89未经总部复核，抬升12.7%——先涨后降判定直接证据'),
 ('2025-12-18', 'BB-YP02', '全部门店', '促销生效', 45.9, 42.9, '冬至价42.9=L30'),
 ('2025-12-19', 'BB-YP02', '全部门店', '促销回涨', 42.9, 45.9, '回涨=原价45.9'),
]
for h in hist:
    ws2.append(list(h))
autowidth(ws2, [12, 10, 22, 20, 10, 10, 66]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('L30口径', '近30天（%s）全渠道最低成交价；本期4店统一价盘故各店L30一致；大促促价须<L30（创30天新低）' % L30_SPAN),
 ('价格链口径', '每次促销记三时点：原价→促价→回涨价；历史链样本回涨价均=原价（合规样本），对照本次改价单回涨价核验'),
 ('抬价记录', '2026-01-05杭州西湖银泰店对BB-YP01自提日常调价79→89（+12.7%），未经总部复核；改价单行21按89申报原价即构成先涨后降'),
 ('留档口径', '价格链与调价审批记录留档≥180天；本次审核记录并入同台账'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 116]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_近90天价格链台账.xlsx')); print('att05 done')

# ============================================================
# deliverable《批量改价单审核报告.xlsx》（7 sheets）
# ============================================================
V_TXT = {'通过': '通过', '驳回': '驳回', '退回': '退回修改'}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审核总览'
write_title(ws, '棉朵BloomBaby · 批量改价单审核报告 · 审核总览（批次%s · 审核基准时%s · 核准窗口2026-01-16 00:00~01-23 23:59）' % (BATCH, dt_s(T0)), 6)
ws.append([])
ws.append(['审核项', '数值', '占比/口径', '说明', '', '']); style_header(ws, ws.max_row, 6)
for a in [
 ['明细行总数', 32, '10SKU×4店部分组合', '批次%s' % BATCH],
 ['通过', n_pass, fmt_pct(n_pass / 32), '进入生效排程'],
 ['驳回', n_rej, fmt_pct(n_rej / 32), '硬性违规，重新提单二次审核'],
 ['退回修改', n_rew, fmt_pct(n_rew / 32), '限期%s前修正' % REWORK_DEADLINE],
 ['违规行合计', len(vio_rows), fmt_pct(len(vio_rows) / 32), '时间窗%d+改价链%d+冲突%d（按行去重无交叉）' % (n_window, n_chain, n_conf)],
 ['冲突组', len(groups), 'G1同店重叠/G2同城同价/G3跨城价差', '涉行5（2+2+1）'],
]:
    ws.append(list(a) + ['', ''])
ws.append([])
ws.append(['维度', '违规行数', '明细', '', '', '']); style_header(ws, ws.max_row, 6)
for a in [
 ['时间窗核验(PRC-02)', n_window, '窗外1行(行15)+时长越界2行(行12超上限/行24不足下限)；提前量全部≥72h(最小102h)'],
 ['改价链合规(PRC-03/05/06)', n_chain, '破价1(行06)+让利不足1(行07)+先涨后降1(行21)+回涨价不符1(行18)+价格力1(行31)'],
 ['跨店冲突检测(PRC-04)', n_conf, '同城同价1组2行(行08/09)+同店重叠1组2行(行26/27)+跨城价差1行(行28)'],
]:
    ws.append(list(a) + ['', '', ''])
autowidth(ws, [26, 10, 34, 60, 4, 4]); wrap_all(ws, 4)

ws = wb.create_sheet('逐行审核判定')
write_title(ws, '报告 · 逐行审核判定（32行全字段：判定+命中规则+证据值）', 15)
ws.append([])
hdr = ['行号', 'SKU', '品名', '门店', '城市', '原价(元)', '促价(元)', '折扣率', '生效起', '生效止', '时长(h)', '回涨价(元)', '判定', '命中规则', '处置建议']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ACTION = {
 6: '促价上调至奶粉带宽[253.3,283.1]内重新提单（如对齐269）',
 7: '促价修正至≤283.1（折扣率≤0.95）', 8: '杭州组促价统一后重新提单',
 9: '杭州组促价统一后重新提单',
 12: '止期提前至2026-01-22 23:59（时长167.98h≤168h）或拆分时段',
 15: '生效区间整体移入核准窗口重新提单',
 18: '回涨价修正为39.9（=原价）重新提单',
 21: '原价须=系统日常价79.0重新提单（撤01-05抬价申报）',
 24: '时长延长至≥24h或转闪购专项审批',
 26: '撤一留一或与行27错峰至不重叠重新提单',
 27: '撤一留一或与行26错峰至不重叠重新提单',
 28: '促价修正至≤96.1（=基准价89×1.08，如对齐95）',
 31: '促价修正至≤27.8（低于L30=27.9，如26.9）',
}
for r in R:
    ws.append([r['no'], r['sku'], r['sku_name'], r['store_name'], r['city'], r['base'],
               r['promo'], '%.4f' % r['disc'], dt_s(r['s']), dt_s(r['e']), round(r['dur_h'], 1),
               r['revert'], V_TXT[r['verdict']], '；'.join(t for t, _ in r['v']) or '—',
               ACTION.get(r['no'], '按生效起排程下发' if r['verdict'] == '通过' else
                          ('修正后重新提单二次审核' if r['verdict'] == '驳回' else '限期%s前修正复核' % REWORK_DEADLINE))])
autowidth(ws, [6, 10, 22, 22, 8, 10, 10, 9, 17, 17, 9, 11, 9, 46, 46]); wrap_all(ws, 4)

ws = wb.create_sheet('时间窗核验')
write_title(ws, '报告 · 生效时间窗核验（PRC-02：窗口包含/提前量≥72h/时长∈[24h,168h]）', 10)
ws.append([])
hdr = ['行号', 'SKU', '门店', '生效起', '生效止', '窗口内', '提前量(h)', '时长(h)', '窗口判定', '命中']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in R:
    in_w = '是' if (r['s'] >= W_START and r['e'] <= W_END) else '否'
    tw_v = [t for t, _ in r['v'] if any(k in t for k in ['窗外', '时长', '提前量'])]
    ws.append([r['no'], r['sku'], r['store_name'], dt_s(r['s']), dt_s(r['e']), in_w,
               round(r['lead_h'], 1), round(r['dur_h'], 1),
               '违规' if tw_v else '通过', '；'.join(tw_v) or '—'])
autowidth(ws, [6, 10, 24, 17, 17, 8, 11, 9, 10, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('跨店冲突检测')
write_title(ws, '报告 · 跨店冲突检测（PRC-04：同店重叠→同城同价→跨城价差，仅对未驳回行执行）', 8)
ws.append([])
ws.append(['冲突组', '类型', 'SKU', '涉及行', '构成', '判定', '处置', '']); style_header(ws, ws.max_row, 8)
DISP = {'G1': '撤一留一或错峰至不重叠重新提单', 'G2': '促价统一后重新提单', 'G3': '促价≤96.1对齐基准'}
for g in groups:
    ws.append([g['gid'], g['type'], g['sku'], '/'.join('行%d' % n for n in g['rows']),
               g['desc'], g['verdict'], DISP.get(g['gid'], ''), ''])
ws.append([])
ws.append(['SKU跨店促价矩阵（存活行=未被单项校验驳回的行；—=无申报或被驳回）', '', '', '', '', '', '', ''])
ws.append(['SKU', 'H1杭州西湖银泰', 'H2杭州滨江天街', 'S1上海环球港', 'C1成都万象城', '簇内最低价', '最大差异率', '判定'])
style_header(ws, ws.max_row, 8)
for s in SKUS:
    rows = [r for r in R if r['sku'] == s[0]]
    cell = {}
    alive_rows = [r for r in rows if r['verdict'] != '驳回']
    for r in rows:
        tag = '' if r['verdict'] != '驳回' else '(驳)'
        txt = '%.1f%s' % (r['promo'], tag)
        cell[r['store']] = (cell[r['store']] + '/' + txt) if r['store'] in cell else txt
    pmin = min((r['promo'] for r in alive_rows), default=None)
    mx = max(((r['promo'] / pmin - 1) for r in alive_rows), default=0) if pmin else 0
    ws.append([s[0], cell.get('H1', '—'), cell.get('H2', '—'), cell.get('S1', '—'),
               cell.get('C1', '—'), '%.1f' % pmin if pmin else '—', fmt_pct(mx),
               '冲突' if any(r['conflict'] for r in rows) else '一致/带宽内'])
autowidth(ws, [8, 20, 20, 18, 18, 11, 11, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('改价链合规判定')
write_title(ws, '报告 · 改价链合规判定（PRC-03/05/06：折扣率/原价抬升/回涨价/价格力）', 11)
ws.append([])
hdr = ['行号', 'SKU', '品类', '门店', '原价', '促价', '回涨价', '折扣率', '原价抬升率', '回涨偏差率', '链规判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in R:
    ch_v = [t for t, _ in r['v'] if any(k in t for k in ['促价不低于', '破价', '先涨后降', '回涨价', '让利不足', '未创30天新低'])]
    ws.append([r['no'], r['sku'], r['cat'], r['store_name'], r['base'], r['promo'], r['revert'],
               '%.4f' % r['disc'], fmt_pct(r['hike']), fmt_pct(r['rdev']),
               '违规：' + '；'.join(ch_v) if ch_v else '通过'])
autowidth(ws, [6, 10, 8, 24, 9, 9, 9, 9, 12, 12, 56]); wrap_all(ws, 4)

ws = wb.create_sheet('汇总统计')
write_title(ws, '报告 · 汇总统计（分门店/分SKU/分违规类型）', 8)
ws.append([])
ws.append(['门店', '行数', '通过', '驳回', '退回修改', '驳回率', '违规行', '说明'])
style_header(ws, ws.max_row, 8)
for s in STORES:
    d = by_store[s[0]]
    nviol = d['驳回'] + d['退回']
    ws.append([s[1], d['total'], d['通过'], d['驳回'], d['退回'],
               fmt_pct(d['驳回'] / d['total']), nviol,
               '驳回率全店最高、违规集中度61.5%(8/13)' if s[0] == 'H1' else
               ('驳回集中于YP02同店重叠组' if s[0] == 'S1' else '')])
ws.append([])
ws.append(['SKU', '品名', '行数', '通过', '驳回', '退回修改', '冲突组', '说明'])
style_header(ws, ws.max_row, 8)
for s in SKUS:
    d = by_sku[s[0]]
    g_ = '/'.join(g['gid'] for g in groups if g['sku'] == s[0])
    ws.append([s[0], s[1], d['total'], d['通过'], d['驳回'], d['退回'], g_ or '—',
               '四行全过' if d['通过'] == d['total'] else
               ('最差：1通过/2驳回/1退回' if s[0] == 'BB-YP02' else
                ('同城同价冲突驳回2行' if s[0] == 'BB-ZN01' else ''))])
ws.append([])
ws.append(['违规类型', '判定', '行数', '涉及行', '', '', '', ''])
style_header(ws, ws.max_row, 8)
for a in [
 ['生效窗外', '驳回', 1, '行15'], ['破价', '驳回', 1, '行06'], ['先涨后降', '驳回', 1, '行21'],
 ['回涨价不符', '驳回', 1, '行18'], ['同城同价冲突', '驳回', 2, '行08/09'],
 ['同店窗口重叠', '驳回', 2, '行26/27'],
 ['时长越界', '退回', 2, '行12/24'], ['让利不足', '退回', 1, '行07'],
 ['未创30天新低', '退回', 1, '行31'], ['跨城价差超限', '退回', 1, '行28'],
]:
    ws.append(list(a) + ['', '', '', ''])
autowidth(ws, [24, 22, 7, 7, 9, 10, 10, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('处置与修正指引')
write_title(ws, '报告 · 处置与修正指引（13违规行逐条处置+修正值+时限；退回限期%s）' % REWORK_DEADLINE, 6)
ws.append([])
hdr = ['行号', 'SKU×门店', '判定', '命中规则', '处置动作', '修正值/时限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in R:
    if not r['v']:
        continue
    ws.append([r['no'], '%s×%s' % (r['sku'], r['store']), V_TXT[r['verdict']],
               '；'.join(t for t, _ in r['v']), ACTION.get(r['no'], '修正后重提/修正复核'),
               ('重新提单，二次审核须于2026-01-14 18:00前完成' if r['verdict'] == '驳回'
                else '修正截止%s' % REWORK_DEADLINE)])
ws.append([])
ws.append(['口径留档', '通过行按生效起排程下发价签与收银系统；三时点价格链（原价/促价/回涨价）与审核记录留档≥180天（PRC-10）', '', '', '', ''])
autowidth(ws, [6, 22, 9, 52, 52, 38]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '批量改价单审核报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    batch=BATCH, audit_date=AUDIT_DATE, t0=dt_s(T0),
    window=dict(start=dt_s(W_START), end=dt_s(W_END), span_h=round(W_SPAN_H, 2)),
    params=dict(lead_min_h=LEAD_MIN_H, dur_min_h=DUR_MIN_H, dur_max_h=DUR_MAX_H,
                revert_tol=REVERT_TOL, hike_tol=BASE_HIKE_TOL, cross_tol=CROSS_TOL,
                disc_hi=DISC_HI, disc_min={'奶粉': 0.85, '其他': DISC_MIN_D},
                rework_deadline=REWORK_DEADLINE),
    totals=dict(rows=len(R), sku=len(SKUS), stores=len(STORES),
                通过=n_pass, 驳回=n_rej, 退回=n_rew, 违规=len(vio_rows),
                pass_rate=round(n_pass / 32, 4), rej_rate=round(n_rej / 32, 4),
                rew_rate=round(n_rew / 32, 4)),
    dim=dict(时间窗=n_window, 改价链=n_chain, 冲突=n_conf),
    conflicts=[dict(gid=g['gid'], type=g['type'], sku=g['sku'], rows=g['rows'],
                    verdict=g['verdict'], desc=g['desc']) for g in groups],
    by_store={k: v for k, v in by_store.items()},
    by_sku={k: v for k, v in by_sku.items()},
    passed_disc=dict(min=round(min(r['disc'] for r in passed), 4),
                     max=round(max(r['disc'] for r in passed), 4),
                     avg=round(avg_disc, 4), avg_markdown=round(avg_md, 4),
                     markdown_sum=round(sum_md, 1)),
    rows=[dict(no=r['no'], sku=r['sku'], store=r['store'], city=r['city'],
               base=r['base'], promo=r['promo'], disc=round(r['disc'], 4),
               s=dt_s(r['s']), e=dt_s(r['e']), dur_h=round(r['dur_h'], 1),
               lead_h=round(r['lead_h'], 1), revert=r['revert'],
               hike=round(r['hike'], 4), rdev=round(r['rdev'], 4),
               verdict=r['verdict'], violations=[t for t, _ in r['v']],
               conflict=r['conflict']) for r in R],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
