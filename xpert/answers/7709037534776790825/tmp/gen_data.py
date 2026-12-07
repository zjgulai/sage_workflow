#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037534776790825 · 直播场控运营工作流/监控直播商品转化（P1 meta_hit=true）

场景：棉朵BloomBaby「柔云Pro新品首发专场」72小时转化监控。
核心：新品转化基线建立、大件商品结构性偏低区分、引流/转化/质量异常识别。

生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json。
所有关键数字由本脚本从商品×场次原始明细重算，并在写盘前断言勾稽。
"""
import json
import os
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

REPORT_DATE = '2026-01-19'
WINDOW = '2026-01-16~2026-01-18'
CURRENCY = 'CNY'
BIG_TICKET_LINE = 500.0

# ============ 1. 原始输入：场次、SKU、商品×场次明细 ============
SESSIONS = {
    'S1': dict(code='DY-20260116-A', date='2026-01-16', platform='抖音', session_type='A-首发主推场', time='19:30-22:30', uv=24000, target_gpm=3200, note='首发主推黄金场'),
    'S2': dict(code='TM-20260117-A', date='2026-01-17', platform='天猫', session_type='A-首发主推场', time='19:30-22:30', uv=18500, target_gpm=3200, note='天猫首发主推场'),
    'S3': dict(code='KS-20260117-B', date='2026-01-17', platform='快手', session_type='B-平台联动场', time='12:00-14:00', uv=15000, target_gpm=2400, note='快手平台资源联动'),
    'S4': dict(code='DY-20260118-B', date='2026-01-18', platform='抖音', session_type='B-平台联动场', time='19:30-22:00', uv=21500, target_gpm=2400, note='抖音第二波联动'),
    'S5': dict(code='TM-20260118-C', date='2026-01-18', platform='天猫', session_type='C-品类承接场', time='13:00-15:00', uv=10600, target_gpm=1800, note='天猫品类承接'),
    'S6': dict(code='KS-20260118-C', date='2026-01-18', platform='快手', session_type='C-品类承接场', time='20:00-22:00', uv=9600, target_gpm=1800, note='快手长尾承接'),
}
SESSION_ORDER = list(SESSIONS.keys())

PRODUCTS = {
    'NP-NB01': dict(name='柔云Pro纸尿裤NB码', category='纸尿裤', lifecycle='新品', baseline_group='新品纸尿裤', live_price=89.0, launch_role='首发核心'),
    'NP-S02': dict(name='柔云Pro纸尿裤S码', category='纸尿裤', lifecycle='新品', baseline_group='新品纸尿裤', live_price=89.0, launch_role='首发核心'),
    'NP-M03': dict(name='柔云Pro纸尿裤M码', category='纸尿裤', lifecycle='新品', baseline_group='新品纸尿裤', live_price=99.0, launch_role='首发核心'),
    'NP-WP04': dict(name='柔云加厚棉柔巾6包装', category='洗护消耗', lifecycle='新品', baseline_group='新品快消', live_price=59.0, launch_role='首发连带'),
    'NP-FD05': dict(name='初添阶营养米粉双罐', category='辅食', lifecycle='新品', baseline_group='新品快消', live_price=69.0, launch_role='首发连带'),
    'NP-TY06': dict(name='感官安抚玩具礼盒', category='玩具', lifecycle='新品', baseline_group='新品玩具中客单', live_price=129.0, launch_role='首发礼盒'),
    'NP-FM07': dict(name='智能恒温辅食机', category='喂养电器', lifecycle='新品', baseline_group='新品大件耐用品', live_price=699.0, launch_role='首发大件'),
    'NP-ST08': dict(name='轻羽高景观婴儿车', category='出行装备', lifecycle='新品', baseline_group='新品大件耐用品', live_price=1299.0, launch_role='首发大件'),
    'NP-SE09': dict(name='安护儿童安全座椅', category='出行装备', lifecycle='新品', baseline_group='新品大件耐用品', live_price=1599.0, launch_role='首发大件'),
    'CN-XL10': dict(name='经典纸尿裤XL码', category='纸尿裤', lifecycle='承接', baseline_group='承接消耗品', live_price=99.0, launch_role='承接复购'),
    'CN-MK11': dict(name='配方羊奶粉2段', category='奶粉', lifecycle='承接', baseline_group='承接奶粉营养品', live_price=268.0, launch_role='承接营养'),
    'CN-BT12': dict(name='婴儿洗护二合一', category='洗护消耗', lifecycle='承接', baseline_group='承接消耗品', live_price=49.0, launch_role='承接连带'),
}
SKU_ORDER = list(PRODUCTS.keys())

# 字段：session, sku, exposure, clicks, orders, units, gmv, refund_amount。
# GMV未扣退款；订单数用于转化率，件数用于销售件数与结构观察。
RAW_ROWS = [
    ('S1', 'NP-NB01', 18000, 1080, 162, 185, 16465, 420),
    ('S1', 'NP-S02', 15000, 825, 118, 134, 11926, 300),
    ('S1', 'NP-WP04', 12000, 600, 78, 112, 6608, 130),
    ('S1', 'NP-FD05', 10000, 500, 58, 76, 5244, 150),
    ('S1', 'NP-TY06', 9000, 405, 50, 52, 6708, 210),
    ('S1', 'NP-FM07', 11000, 440, 18, 18, 12582, 420),
    ('S1', 'NP-ST08', 10000, 360, 13, 13, 16887, 720),
    ('S1', 'CN-XL10', 8000, 480, 73, 82, 8118, 450),
    ('S2', 'NP-NB01', 14000, 700, 91, 101, 8989, 240),
    ('S2', 'NP-M03', 12000, 540, 62, 70, 6930, 180),
    ('S2', 'NP-WP04', 9000, 405, 49, 62, 3658, 100),
    ('S2', 'NP-FD05', 11000, 420, 29, 38, 2622, 130),
    ('S2', 'NP-TY06', 12000, 336, 42, 44, 5676, 170),
    ('S2', 'NP-FM07', 9000, 315, 12, 12, 8388, 610),
    ('S2', 'CN-MK11', 7000, 350, 44, 47, 12596, 350),
    ('S3', 'NP-S02', 9000, 360, 42, 48, 4272, 110),
    ('S3', 'NP-WP04', 11500, 276, 31, 43, 2537, 90),
    ('S3', 'NP-FD05', 8000, 320, 34, 43, 2967, 80),
    ('S3', 'NP-ST08', 7500, 240, 8, 8, 10392, 420),
    ('S3', 'NP-SE09', 6000, 160, 3, 3, 4797, 150),
    ('S3', 'CN-BT12', 6000, 330, 46, 55, 2695, 80),
    ('S4', 'NP-NB01', 13000, 650, 91, 102, 9078, 250),
    ('S4', 'NP-M03', 11000, 495, 63, 70, 6930, 200),
    ('S4', 'NP-WP04', 9500, 399, 34, 45, 2655, 100),
    ('S4', 'NP-TY06', 9500, 304, 38, 40, 5160, 160),
    ('S4', 'NP-ST08', 9000, 315, 11, 11, 14289, 930),
    ('S4', 'NP-SE09', 7000, 210, 7, 7, 11193, 330),
    ('S4', 'CN-MK11', 8500, 380, 27, 29, 7772, 260),
    ('S5', 'NP-M03', 7000, 260, 19, 22, 2178, 100),
    ('S5', 'NP-WP04', 5000, 220, 28, 35, 2065, 70),
    ('S5', 'CN-XL10', 6000, 300, 42, 47, 4653, 260),
    ('S5', 'CN-MK11', 4500, 180, 22, 24, 6432, 450),
    ('S5', 'CN-BT12', 4500, 216, 31, 38, 1862, 60),
    ('S6', 'NP-S02', 6000, 270, 35, 39, 3471, 100),
    ('S6', 'NP-FD05', 10000, 280, 30, 39, 2691, 170),
    ('S6', 'NP-TY06', 7000, 280, 34, 36, 4644, 150),
    ('S6', 'NP-FM07', 5500, 120, 4, 4, 2796, 100),
    ('S6', 'CN-BT12', 4000, 200, 29, 34, 1666, 50),
]

HISTORY_REFERENCE = {
    '新品纸尿裤': dict(ctr='4.6%~5.4%', conv='12.8%~14.2%', refund='2.2%~3.2%', guardrail='参照纸尿裤类目近90天新品首发均值'),
    '新品快消': dict(ctr='4.2%~5.0%', conv='10.5%~12.5%', refund='2.2%~3.4%', guardrail='参照洗护/辅食快消组合近90天'),
    '新品玩具中客单': dict(ctr='3.6%~4.4%', conv='11.0%~13.0%', refund='2.8%~4.0%', guardrail='参照玩具礼盒近90天'),
    '新品大件耐用品': dict(ctr='3.0%~3.8%', conv='3.0%~4.8%', refund='3.0%~5.0%', guardrail='参照喂养电器/出行装备大件结构'),
    '承接消耗品': dict(ctr='4.8%~5.8%', conv='13.5%~15.5%', refund='3.5%~5.0%', guardrail='参照经典消耗品近90天'),
    '承接奶粉营养品': dict(ctr='4.6%~5.6%', conv='11.0%~13.0%', refund='2.4%~3.6%', guardrail='低置信临时护栏，需补样'),
}
BASELINE_GROUPS = list(HISTORY_REFERENCE.keys())

# ============ 2. 计算与判定 ============
def pct_str(x, digits=2):
    return f'{x * 100:.{digits}f}%'


def money_str(x):
    return '¥' + format(round(x), ',')


def round2(x):
    return round(x, 2)


def enrich_rows():
    out = []
    for seq, (sid, sku, exposure, clicks, orders, units, gmv, refund_amount) in enumerate(RAW_ROWS, 1):
        sess = SESSIONS[sid]
        prod = PRODUCTS[sku]
        ctr = clicks / exposure
        conversion = orders / clicks
        refund_rate = refund_amount / gmv
        big = prod['live_price'] >= BIG_TICKET_LINE
        row = dict(
            seq=seq, session_id=sid, session_code=sess['code'], date=sess['date'], platform=sess['platform'],
            session_type=sess['session_type'], sku=sku, product_name=prod['name'], category=prod['category'],
            lifecycle=prod['lifecycle'], baseline_group=prod['baseline_group'], live_price=prod['live_price'],
            launch_role=prod['launch_role'], exposure=exposure, clicks=clicks, orders=orders, units=units,
            gmv=gmv, refund_amount=refund_amount, ctr=ctr, conversion=conversion, refund_rate=refund_rate,
            big_ticket=big,
        )
        hits = []
        observations = []
        if ctr < 0.03 and exposure >= 10000:
            hits.append(dict(type='引流异常', rule='NC-005', value=ctr, threshold='CTR<3.0%且曝光≥10,000'))
        if big:
            if conversion < 0.03 and clicks >= 100:
                hits.append(dict(type='转化异常', rule='NC-006', value=conversion, threshold='大件转化率<3.0%且点击≥100'))
                structural = False
            elif conversion < 0.08 and clicks >= 100:
                structural = True
            else:
                structural = False
        else:
            structural = False
            if conversion < 0.08 and clicks >= 200:
                hits.append(dict(type='转化异常', rule='NC-006', value=conversion, threshold='非大件转化率<8.0%且点击≥200'))
        if refund_rate > 0.06:
            hits.append(dict(type='质量异常', rule='NC-007', value=refund_rate, threshold='退款率>6.0%'))
        if 0.03 <= ctr < 0.033 and exposure >= 5000:
            observations.append(dict(type='CTR边界观测', rule='NC-010', value=ctr, threshold='3.0%≤CTR<3.3%且曝光≥5,000'))
        if (not big) and 0.08 <= conversion < 0.088 and clicks >= 200:
            observations.append(dict(type='转化边界观测', rule='NC-010', value=conversion, threshold='8.0%≤转化率<8.8%且点击≥200'))
        if 0.05 <= refund_rate <= 0.06:
            observations.append(dict(type='退款边界观测', rule='NC-010', value=refund_rate, threshold='5.0%≤退款率≤6.0%'))
        row['hits'] = hits
        row['observations'] = observations
        row['structural_low'] = structural
        row['valid'] = exposure >= 1000 and clicks >= 50
        out.append(row)
    return out


ROWS = enrich_rows()
assert len(ROWS) == 38
assert all(r['valid'] for r in ROWS)


def new_agg():
    return dict(exposure=0, clicks=0, orders=0, units=0, gmv=0, refund_amount=0)


def add_agg(acc, row):
    acc['exposure'] += row['exposure']
    acc['clicks'] += row['clicks']
    acc['orders'] += row['orders']
    acc['units'] += row['units']
    acc['gmv'] += row['gmv']
    acc['refund_amount'] += row['refund_amount']
    return acc


def finalize_agg(acc):
    out = dict(acc)
    out['ctr'] = acc['clicks'] / acc['exposure'] if acc['exposure'] else 0
    out['conversion'] = acc['orders'] / acc['clicks'] if acc['clicks'] else 0
    out['refund_rate'] = acc['refund_amount'] / acc['gmv'] if acc['gmv'] else 0
    return out


TOTAL_RAW = new_agg()
for r in ROWS:
    add_agg(TOTAL_RAW, r)
TOTAL = finalize_agg(TOTAL_RAW)

SESSION_SUMMARY = {}
for sid in SESSION_ORDER:
    acc = new_agg()
    for r in ROWS:
        if r['session_id'] == sid:
            add_agg(acc, r)
    f = finalize_agg(acc)
    sess = SESSIONS[sid]
    gpm = f['gmv'] / sess['uv'] * 1000
    attainment = gpm / sess['target_gpm']
    status = '达标' if attainment >= 0.95 else ('黄色预警' if attainment >= 0.80 else '红色预警')
    SESSION_SUMMARY[sid] = dict(
        **sess, exposure=f['exposure'], clicks=f['clicks'], orders=f['orders'], units=f['units'],
        gmv=f['gmv'], refund_amount=f['refund_amount'], refund_rate=f['refund_rate'],
        ctr=f['ctr'], conversion=f['conversion'], gpm=gpm, attainment=attainment, status=status,
        quality_attention=f['refund_rate'] > 0.05,
    )

assert TOTAL['exposure'] == 342000
assert TOTAL['clicks'] == 14521
assert TOTAL['orders'] == 1608
assert TOTAL['units'] == 1868
assert TOTAL['gmv'] == 250592
assert TOTAL['refund_amount'] == 9250
assert sum(s['uv'] for s in SESSION_SUMMARY.values()) == 99200

# 商品级异常与边界观测。
TRAFFIC_HITS = []
CONVERSION_HITS = []
QUALITY_HITS = []
OBSERVATIONS = []
STRUCTURAL_ROWS = []
for r in ROWS:
    if r['structural_low']:
        STRUCTURAL_ROWS.append(r)
    for h in r['hits']:
        item = (r, h)
        if h['type'] == '引流异常':
            TRAFFIC_HITS.append(item)
        elif h['type'] == '转化异常':
            CONVERSION_HITS.append(item)
        elif h['type'] == '质量异常':
            QUALITY_HITS.append(item)
    for ob in r['observations']:
        OBSERVATIONS.append((r, ob))

assert len(TRAFFIC_HITS) == 3
assert len(CONVERSION_HITS) == 4
assert len(QUALITY_HITS) == 4
assert len(STRUCTURAL_ROWS) == 7
assert len(OBSERVATIONS) == 6
PRODUCT_RULE_HITS = len(TRAFFIC_HITS) + len(CONVERSION_HITS) + len(QUALITY_HITS)
UNIQUE_ABNORMAL_ROWS = len({(r['session_id'], r['sku']) for r, h in TRAFFIC_HITS + CONVERSION_HITS + QUALITY_HITS})
assert PRODUCT_RULE_HITS == 11
assert UNIQUE_ABNORMAL_ROWS == 10

# 新品转化基线：剔除命中引流/转化/质量异常的记录；结构偏低与边界观测保留。
BASELINE = {}
for group in BASELINE_GROUPS:
    acc = new_agg()
    row_count = 0
    sku_set = set()
    for r in ROWS:
        if r['baseline_group'] != group:
            continue
        if r['hits']:
            continue
        add_agg(acc, r)
        row_count += 1
        sku_set.add(r['sku'])
    f = finalize_agg(acc)
    confidence = '高' if f['clicks'] >= 1000 else ('中' if f['clicks'] >= 400 else '低')
    BASELINE[group] = dict(
        group=group, rows=row_count, sku_count=len(sku_set), **f,
        confidence=confidence,
        history_ctr=HISTORY_REFERENCE[group]['ctr'],
        history_conv=HISTORY_REFERENCE[group]['conv'],
        history_refund=HISTORY_REFERENCE[group]['refund'],
        guardrail=HISTORY_REFERENCE[group]['guardrail'],
    )

assert BASELINE['新品纸尿裤']['clicks'] == 4920
assert BASELINE['新品大件耐用品']['clicks'] == 1370
assert BASELINE['承接奶粉营养品']['clicks'] == 350
assert BASELINE['承接奶粉营养品']['confidence'] == '低'

# 维度聚合。
def aggregate(filter_func):
    acc = new_agg()
    for r in ROWS:
        if filter_func(r):
            add_agg(acc, r)
    return finalize_agg(acc)

NEW_TOTAL = aggregate(lambda r: r['lifecycle'] == '新品')
CARRY_TOTAL = aggregate(lambda r: r['lifecycle'] == '承接')
BIG_TOTAL = aggregate(lambda r: r['big_ticket'])
NONBIG_TOTAL = aggregate(lambda r: not r['big_ticket'])

SKU_SUMMARY = {}
for sku in SKU_ORDER:
    f = aggregate(lambda r, sku=sku: r['sku'] == sku)
    SKU_SUMMARY[sku] = dict(sku=sku, **PRODUCTS[sku], **f, gmv_share=f['gmv'] / TOTAL['gmv'])

CATEGORY_SUMMARY = {}
for cat in sorted({p['category'] for p in PRODUCTS.values()}):
    f = aggregate(lambda r, cat=cat: r['category'] == cat)
    CATEGORY_SUMMARY[cat] = dict(category=cat, **f, gmv_share=f['gmv'] / TOTAL['gmv'])

# 场次级预警/关注与商品级异常台账。
SESSION_EXCEPTIONS = []
for sid in SESSION_ORDER:
    s = SESSION_SUMMARY[sid]
    if s['status'] != '达标':
        SESSION_EXCEPTIONS.append(dict(level='场次级', rule='NC-003/004', object=s['code'], type='GPM' + s['status'],
                                       value=s['attainment'], threshold=f"{s['session_type']}目标GPM¥{s['target_gpm']}",
                                       advice='复盘流量结构、排品顺序、主播讲解节奏与平台资源位质量', owner='直播运营'))
    if s['quality_attention']:
        SESSION_EXCEPTIONS.append(dict(level='场次级', rule='NC-007', object=s['code'], type='场次质量关注',
                                       value=s['refund_rate'], threshold='场次退款率>5.0%',
                                       advice='拉通商品中心与售后组逐单复核退款原因', owner='商品中心/售后'))


def product_advice(hit_type, row):
    if hit_type == '引流异常':
        return '替换商品卡首图利益点，前移核心卖点，检查挂载顺序与口播一致性'
    if hit_type == '转化异常':
        return '补齐价格锚点、试用证据、尺码/月龄适配说明与讲解覆盖时长'
    if hit_type == '质量异常':
        return '暂停加推并拉通商品中心复核售后原因、详情页承诺与功能预期'
    return '持续观察'


PRODUCT_EXCEPTIONS = []
for r, h in TRAFFIC_HITS + CONVERSION_HITS + QUALITY_HITS:
    if h['type'] == '引流异常':
        value_text = f"CTR {pct_str(r['ctr'])}（{r['clicks']}/{r['exposure']}）"
    elif h['type'] == '转化异常':
        value_text = f"转化率 {pct_str(r['conversion'])}（{r['orders']}/{r['clicks']}）"
    else:
        value_text = f"退款率 {pct_str(r['refund_rate'])}（{money_str(r['refund_amount'])}/{money_str(r['gmv'])}）"
    PRODUCT_EXCEPTIONS.append(dict(level='商品级', rule=h['rule'], object=f"{r['session_code']} / {r['sku']}",
                                   type=h['type'], value=h['value'], value_text=value_text, threshold=h['threshold'],
                                   advice=product_advice(h['type'], r), owner='直播运营/商品中心'))

assert len(SESSION_EXCEPTIONS) == 5
assert len(PRODUCT_EXCEPTIONS) == PRODUCT_RULE_HITS == 11
assert len(SESSION_EXCEPTIONS) + len(PRODUCT_EXCEPTIONS) == 16

# ============ 3. xlsx 写入助手 ============
def write_table(ws, title, headers, data, widths, header_row=3):
    write_title(ws, title, len(headers))
    for col, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=col, value=h)
    style_header(ws, header_row, len(headers))
    for ridx, row in enumerate(data, header_row + 1):
        for cidx, val in enumerate(row, 1):
            ws.cell(row=ridx, column=cidx, value=val)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1).coordinate


def save_wb(wb, path):
    wb.save(path)
    assert os.path.getsize(path) > 3000, f'{path} too small'


def make_wb():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb

# ============ 4. 附件01：场次汇总 ============
wb = make_wb()
ws = wb.create_sheet('场次汇总')
headers = ['场次ID', '场次编码', '日期', '平台', '场次类型', '开播时段', '观看UV', '商品曝光', '商品点击', '订单数', '销售件数', 'GMV(CNY,未扣退款)', '退款金额(CNY)', '目标GPM(CNY/千次)', '场次备注']
data = []
for sid in SESSION_ORDER:
    s = SESSION_SUMMARY[sid]
    data.append([sid, s['code'], s['date'], s['platform'], s['session_type'], s['time'], s['uv'], s['exposure'], s['clicks'], s['orders'], s['units'], s['gmv'], s['refund_amount'], s['target_gpm'], s['note']])
write_table(ws, '棉朵BloomBaby柔云Pro新品首发场次汇总（2026-01-16~01-18）', headers, data, [10, 18, 12, 10, 16, 14, 12, 12, 12, 10, 10, 18, 14, 18, 22])
ws2 = wb.create_sheet('字段说明')
write_table(ws2, '附件01字段说明', ['字段', '口径说明'], [
    ['观看UV', '场次去重观看人次，是GPM分母；不使用平均在线或峰值在线'],
    ['GMV', '商品明细汇总GMV，未扣退款；与附件02按场次加总一致'],
    ['退款金额', '截至2026-01-19 09:00已发起/确认退款金额，分子口径为金额'],
    ['目标GPM', '按场次类型分档：A首发主推¥3,200、B平台联动¥2,400、C品类承接¥1,800'],
], [20, 100])
save_wb(wb, os.path.join(ATT, '附件01_新品首发场次汇总.xlsx'))

# ============ 5. 附件02：商品转化明细 ============
wb = make_wb()
ws = wb.create_sheet('商品转化明细')
headers = ['序号', '场次ID', '场次编码', '日期', '平台', '场次类型', 'SKU', '商品名称', '新品/承接', '类目', '基线分组', '直播价(CNY)', '商品曝光', '商品点击', '订单数', '销售件数', 'GMV(CNY,未扣退款)', '退款金额(CNY)']
data = []
for r in ROWS:
    data.append([r['seq'], r['session_id'], r['session_code'], r['date'], r['platform'], r['session_type'], r['sku'], r['product_name'], r['lifecycle'], r['category'], r['baseline_group'], r['live_price'], r['exposure'], r['clicks'], r['orders'], r['units'], r['gmv'], r['refund_amount']])
write_table(ws, '新品首发商品×场次转化明细（38条原始记录）', headers, data, [8, 9, 18, 12, 9, 15, 12, 24, 10, 12, 16, 12, 11, 11, 9, 10, 18, 14])
ws2 = wb.create_sheet('字段说明')
write_table(ws2, '附件02字段说明', ['字段', '口径说明'], [
    ['商品曝光', '商品卡在直播间的有效曝光次数，按平台去重日志汇总'],
    ['商品点击', '用户点击商品卡进入详情/下单链路的次数'],
    ['订单数', '支付成功订单数；商品转化率=订单数÷商品点击'],
    ['销售件数', '订单内商品件数，可大于订单数'],
    ['GMV', '未扣退款GMV；退款率另用退款金额÷GMV计算'],
], [20, 100])
save_wb(wb, os.path.join(ATT, '附件02_新品商品转化明细.xlsx'))

# ============ 6. 附件03：SKU价格类目与新品标签 ============
wb = make_wb()
ws = wb.create_sheet('SKU主数据')
headers = ['SKU', '商品名称', '类目', '新品/承接', '首发角色', '基线分组', '直播价(CNY)', '是否大件(直播价≥500)', '大件线说明']
data = []
for sku in SKU_ORDER:
    p = PRODUCTS[sku]
    data.append([sku, p['name'], p['category'], p['lifecycle'], p['launch_role'], p['baseline_group'], p['live_price'], '是' if p['live_price'] >= BIG_TICKET_LINE else '否', '直播价≥¥500为大件耐用品' if p['live_price'] >= BIG_TICKET_LINE else '非大件'])
write_table(ws, 'SKU价格类目与新品标签', headers, data, [12, 24, 12, 10, 12, 16, 12, 18, 30])
ws2 = wb.create_sheet('分组说明')
write_table(ws2, '基线分组与大件线说明', ['项目', '说明'], [
    ['新品/承接', '新品为柔云Pro首发窗口首次上架SKU；承接为店铺既有复购或连带SKU'],
    ['基线分组', 'NC-008加权建立转化基线的最小分组，跨组不得混算'],
    ['大件线', '直播价≥¥500判定为大件耐用品；大件转化率结构性低于消耗品'],
    ['大件SKU', 'NP-FM07智能恒温辅食机、NP-ST08轻羽高景观婴儿车、NP-SE09安护儿童安全座椅'],
], [20, 100])
save_wb(wb, os.path.join(ATT, '附件03_SKU价格类目与新品标签.xlsx'))

# ============ 7. 附件04：转化监控规则与基线口径 ============
rules = [
    ['NC-001', '指标计算口径', 'CTR=商品点击÷商品曝光；商品转化率=订单数÷商品点击；退款率=退款金额÷GMV；GPM=场次GMV÷观看UV×1000；GMV未扣退款。'],
    ['NC-002', '监控范围与有效性', '覆盖6场38条商品×场次记录；商品行有效性门槛为曝光≥1,000且点击≥50；本题38条全部有效。'],
    ['NC-003', '场次类型分档目标', 'A-首发主推场目标GPM¥3,200；B-平台联动场目标GPM¥2,400；C-品类承接场目标GPM¥1,800。'],
    ['NC-004', '场次预警档', 'GPM达成率<80%红色预警；80%≤达成率<95%黄色预警；达成率≥95%达标。场次退款率>5.0%另列场次质量关注。'],
    ['NC-005', '引流异常', 'CTR<3.0%且商品曝光≥10,000判定引流异常；3.0%≤CTR<3.3%且曝光≥5,000仅列CTR边界观测。'],
    ['NC-006', '转化异常与大件结构', '直播价≥¥500为大件。非大件转化率<8.0%且点击≥200为转化异常；8.0%~8.8%为观测。大件转化率<3.0%且点击≥100为转化异常；3.0%~8.0%为大件结构性偏低，不计转化异常。'],
    ['NC-007', '质量异常', '商品退款率>6.0%为质量异常；5.0%~6.0%为退款边界观测；场次退款率>5.0%为场次质量关注。'],
    ['NC-008', '新品基线建立', '剔除命中引流/转化/质量异常的记录，保留大件结构性偏低和边界观测记录；按基线分组对曝光/点击/订单/GMV/退款加权汇总，不取简单平均。'],
    ['NC-009', '基线置信度', '组内有效点击≥1,000为高置信，400~999为中置信，<400为低置信；低置信组必须回退附件05历史参照作临时护栏，补样后再固化。'],
    ['NC-010', '边界观测', '边界观测不计异常、不进异常闭环，但必须在明细和观测清单中标注，下一场复核。'],
    ['NC-011', '异常计数与处置', '商品级按规则命中计数；同一商品×场次命中多类异常需说明去重口径。异常清单须含规则编号、对象、数值、阈值、责任方与处置建议。'],
    ['NC-012', '输出与审计', '交付xlsx须含总览、场次GPM、商品明细、新品基线、异常处置、大件结构、边界观测、汇总建议、口径勾稽9个sheet；所有数字可由附件01~05复算。'],
]
wb = make_wb()
ws = wb.create_sheet('NC规则')
write_table(ws, '新品首发转化监控规则与基线口径（NC-001~012）', ['规则编号', '主题', '规则内容'], rules, [12, 22, 110])
ws2 = wb.create_sheet('场次目标速查')
write_table(ws2, '场次类型GPM分档目标', ['场次类型', '目标GPM(CNY/千次)', '红色预警', '黄色预警', '达标'], [
    ['A-首发主推场', 3200, '达成率<80%', '80%≤达成率<95%', '达成率≥95%'],
    ['B-平台联动场', 2400, '达成率<80%', '80%≤达成率<95%', '达成率≥95%'],
    ['C-品类承接场', 1800, '达成率<80%', '80%≤达成率<95%', '达成率≥95%'],
], [18, 20, 18, 22, 18])
ws3 = wb.create_sheet('商品阈值速查')
write_table(ws3, '商品级异常与观测阈值速查', ['维度', '异常条件', '观测/结构条件', '样本门槛'], [
    ['引流', 'CTR<3.0%', '3.0%≤CTR<3.3%为观测', '异常曝光≥10,000；观测曝光≥5,000'],
    ['非大件转化', '转化率<8.0%', '8.0%≤转化率<8.8%为观测', '点击≥200'],
    ['大件转化', '转化率<3.0%', '3.0%≤转化率<8.0%为结构性偏低', '点击≥100'],
    ['质量', '退款率>6.0%', '5.0%≤退款率≤6.0%为观测', 'GMV>0'],
], [16, 24, 38, 32])
save_wb(wb, os.path.join(ATT, '附件04_转化监控规则与基线口径.xlsx'))

# ============ 8. 附件05：类目历史参照与边界判例 ============
wb = make_wb()
ws = wb.create_sheet('类目历史参照')
headers = ['基线分组', '历史CTR参照', '历史转化率参照', '历史退款率参照', '使用方式']
data = []
for group in BASELINE_GROUPS:
    h = HISTORY_REFERENCE[group]
    data.append([group, h['ctr'], h['conv'], h['refund'], h['guardrail']])
write_table(ws, '类目历史转化参照与大件结构区间', headers, data, [18, 18, 20, 20, 54])
ws2 = wb.create_sheet('边界判例')
boundary_cases = [
    ['B-01', 'CTR恰为3.00%', '不满足CTR<3.0%，不计引流异常；若曝光≥5,000列CTR边界观测'],
    ['B-02', 'CTR低于3.0%但曝光<10,000', '样本曝光不足，不计引流异常；仅作低样本提示'],
    ['B-03', '直播价恰为¥500', '按大件线≥¥500判定为大件'],
    ['B-04', '大件转化率3.0%~8.0%', '为大件结构性偏低，不计转化异常；退款异常仍单独判定'],
    ['B-05', '非大件转化率恰为8.0%', '不满足<8.0%，列转化边界观测'],
    ['B-06', '退款率恰为6.0%', '不满足>6.0%，列退款边界观测'],
    ['B-07', '大件点击<100或非大件点击<200', '转化样本不足，不按转化率阈值判异常'],
    ['B-08', '同一商品×场次命中多类异常', '规则命中分别计数，去重记录数需单独说明'],
]
write_table(ws2, 'B-01~08边界判例', ['判例编号', '边界情形', '正确处理方式'], boundary_cases, [12, 34, 86])
ws3 = wb.create_sheet('数据质量说明')
write_table(ws3, '数据质量与口径说明', ['编号', '说明'], [
    ['DQ-01', '商品曝光与点击为平台日志去重后口径，不承诺等于UV；同一UV可产生多个商品曝光。'],
    ['DQ-02', 'GMV未扣退款；退款金额为截至2026-01-19 09:00售后系统确认金额。'],
    ['DQ-03', '订单数是支付订单数，销售件数是订单内件数；商品转化率只使用订单数÷点击。'],
    ['DQ-04', '跨境/线下门店订单不在本题范围；本题仅覆盖抖音/天猫/快手6场首发直播。'],
    ['DQ-05', '大件结构性偏低只豁免转化维度，不豁免引流维度或质量维度。'],
], [12, 110])
save_wb(wb, os.path.join(ATT, '附件05_类目历史参照与边界判例.xlsx'))

# ============ 9. 交付物：新品首发专场商品转化监控报告 ============
wb = make_wb()

# 9.1 监控总览
ws = wb.create_sheet('监控总览')
overview_rows = [
    ['监控窗口', WINDOW, '报告日', REPORT_DATE],
    ['场次覆盖', '6场（抖音2/天猫2/快手2）', '商品×场次记录', '38条'],
    ['观看UV', 99200, '商品曝光/点击', f"{TOTAL['exposure']:,}/{TOTAL['clicks']:,}"],
    ['订单/销售件数', f"{TOTAL['orders']:,}/{TOTAL['units']:,}", 'GMV/退款金额', f"{money_str(TOTAL['gmv'])}/{money_str(TOTAL['refund_amount'])}"],
    ['整体CTR', pct_str(TOTAL['ctr']), '整体商品转化率', pct_str(TOTAL['conversion'])],
    ['整体退款率', pct_str(TOTAL['refund_rate']), '新品GMV占比', pct_str(NEW_TOTAL['gmv'] / TOTAL['gmv'])],
    ['场次判定', '达标2/黄色3/红色1', '商品级规则命中', f'{PRODUCT_RULE_HITS}条（去重{UNIQUE_ABNORMAL_ROWS}条记录）'],
    ['核心结论', '新品首发基本盘成立；S3红色预警；大件低转化以独立基线考核，质量异常不豁免', '低置信项', '承接奶粉营养品基线仅350次点击'],
]
write_table(ws, '新品首发专场商品转化监控报告 · 监控总览', ['指标', '数值', '指标', '数值'], overview_rows, [18, 46, 18, 46])

# 9.2 场次GPM达成
ws = wb.create_sheet('场次GPM达成')
headers = ['场次ID', '场次编码', '平台', '场次类型', 'UV', 'GMV', '退款金额', '退款率', 'GPM', '目标GPM', '达成率', '预警档', '场次质量关注']
data = []
for sid in SESSION_ORDER:
    s = SESSION_SUMMARY[sid]
    data.append([sid, s['code'], s['platform'], s['session_type'], s['uv'], s['gmv'], s['refund_amount'], pct_str(s['refund_rate']), round(s['gpm'], 1), s['target_gpm'], pct_str(s['attainment'], 1), s['status'], '是' if s['quality_attention'] else '否'])
write_table(ws, '场次GPM达成与分档目标判定', headers, data, [9, 18, 9, 15, 11, 12, 12, 10, 11, 11, 10, 11, 14])

# 9.3 商品明细判定
ws = wb.create_sheet('商品明细判定')
headers = ['序号', '场次编码', 'SKU', '商品名称', '新品/承接', '基线分组', '直播价', '曝光', '点击', '订单', 'GMV', '退款金额', 'CTR', '转化率', '退款率', '大件', '异常命中', '结构/观测标记']
data = []
for r in ROWS:
    hit_text = '；'.join(h['type'] for h in r['hits']) if r['hits'] else ''
    marks = []
    if r['structural_low']:
        marks.append('大件结构性偏低')
    marks.extend(ob['type'] for ob in r['observations'])
    data.append([r['seq'], r['session_code'], r['sku'], r['product_name'], r['lifecycle'], r['baseline_group'], r['live_price'], r['exposure'], r['clicks'], r['orders'], r['gmv'], r['refund_amount'], pct_str(r['ctr']), pct_str(r['conversion']), pct_str(r['refund_rate']), '是' if r['big_ticket'] else '否', hit_text, '；'.join(marks)])
write_table(ws, '38条商品×场次明细复算与规则判定', headers, data, [8, 18, 12, 24, 10, 16, 10, 10, 9, 9, 11, 11, 9, 10, 10, 8, 20, 28])

# 9.4 新品转化基线
ws = wb.create_sheet('新品转化基线')
headers = ['基线分组', '样本行', 'SKU数', '曝光', '点击', '订单', 'GMV', 'CTR基线', '转化率基线', '退款率基线', '置信度', '历史转化参照', '使用建议']
data = []
for group in BASELINE_GROUPS:
    b = BASELINE[group]
    advice = '可固化为下一轮首发考核基线' if b['confidence'] == '高' else ('补样后固化；本期可作方向参考' if b['confidence'] == '中' else '低置信，回退历史参照作临时护栏')
    data.append([group, b['rows'], b['sku_count'], b['exposure'], b['clicks'], b['orders'], b['gmv'], pct_str(b['ctr']), pct_str(b['conversion']), pct_str(b['refund_rate']), b['confidence'], b['history_conv'], advice])
write_table(ws, '新品首发72小时分组转化基线（加权汇总）', headers, data, [18, 9, 9, 11, 10, 9, 12, 10, 12, 12, 10, 18, 42])

# 9.5 异常清单与处置
ws = wb.create_sheet('异常清单与处置')
headers = ['层级', '规则编号', '对象', '异常类型', '关键数值', '阈值/目标', '处置建议', '责任方']
data = []
for e in SESSION_EXCEPTIONS:
    value = pct_str(e['value'], 1) if 'GPM' in e['type'] else pct_str(e['value'])
    data.append([e['level'], e['rule'], e['object'], e['type'], value, e['threshold'], e['advice'], e['owner']])
for e in PRODUCT_EXCEPTIONS:
    data.append([e['level'], e['rule'], e['object'], e['type'], e['value_text'], e['threshold'], e['advice'], e['owner']])
write_table(ws, '场次级与商品级异常清单（16条）', headers, data, [10, 14, 28, 16, 30, 28, 58, 20])

# 9.6 大件结构分析
ws = wb.create_sheet('大件结构分析')
headers = ['对比项', '曝光', '点击', '订单', 'GMV', 'GMV占比', 'CTR', '转化率', '退款率', '解释']
data = [
    ['大件耐用品', BIG_TOTAL['exposure'], BIG_TOTAL['clicks'], BIG_TOTAL['orders'], BIG_TOTAL['gmv'], pct_str(BIG_TOTAL['gmv'] / TOTAL['gmv']), pct_str(BIG_TOTAL['ctr']), pct_str(BIG_TOTAL['conversion']), pct_str(BIG_TOTAL['refund_rate']), '高客单耐用品，转化结构独立考核'],
    ['非大件商品', NONBIG_TOTAL['exposure'], NONBIG_TOTAL['clicks'], NONBIG_TOTAL['orders'], NONBIG_TOTAL['gmv'], pct_str(NONBIG_TOTAL['gmv'] / TOTAL['gmv']), pct_str(NONBIG_TOTAL['ctr']), pct_str(NONBIG_TOTAL['conversion']), pct_str(NONBIG_TOTAL['refund_rate']), '消耗品/中低客单为主'],
]
write_table(ws, '大件与非大件结构对比', headers, data, [16, 11, 10, 9, 12, 11, 10, 10, 10, 42])
# 在同一sheet下方追加大件明细，保留审计链。
start = 8
ws.cell(row=start, column=1, value='大件商品×场次明细判定').font = Font(bold=True, size=12)
headers2 = ['场次编码', 'SKU', '商品名称', '直播价', '点击', '订单', '转化率', '退款率', '判定']
for c, h in enumerate(headers2, 1):
    ws.cell(row=start + 1, column=c, value=h)
style_header(ws, start + 1, len(headers2))
rr = start + 2
for r in [x for x in ROWS if x['big_ticket']]:
    if any(h['type'] == '转化异常' for h in r['hits']):
        judge = '转化异常'
    elif r['structural_low']:
        judge = '大件结构性偏低'
    else:
        judge = '正常'
    if any(h['type'] == '质量异常' for h in r['hits']):
        judge += '；质量异常'
    for c, val in enumerate([r['session_code'], r['sku'], r['product_name'], r['live_price'], r['clicks'], r['orders'], pct_str(r['conversion']), pct_str(r['refund_rate']), judge], 1):
        ws.cell(row=rr, column=c, value=val)
    rr += 1
wrap_all(ws, min_row=start + 1)

# 9.7 边界观测与数据质量
ws = wb.create_sheet('边界观测与数据质量')
headers = ['场次编码', 'SKU', '商品名称', '观测类型', '关键数值', '观测条件', '处理']
data = []
for r, ob in OBSERVATIONS:
    if ob['type'] == 'CTR边界观测':
        value = f"CTR {pct_str(r['ctr'])}（{r['clicks']}/{r['exposure']}）"
    elif ob['type'] == '转化边界观测':
        value = f"转化率 {pct_str(r['conversion'])}（{r['orders']}/{r['clicks']}）"
    else:
        value = f"退款率 {pct_str(r['refund_rate'])}（{money_str(r['refund_amount'])}/{money_str(r['gmv'])}）"
    data.append([r['session_code'], r['sku'], r['product_name'], ob['type'], value, ob['threshold'], '不计异常；下一场复核'])
write_table(ws, '边界观测清单（6条，不计异常）', headers, data, [18, 12, 24, 16, 34, 34, 24])

# 9.8 汇总与建议
ws = wb.create_sheet('汇总与建议')
headers = ['类目', 'GMV', 'GMV占比', '点击', '订单', '转化率', '结构解读']
data = []
for cat, c in sorted(CATEGORY_SUMMARY.items(), key=lambda kv: kv[1]['gmv'], reverse=True):
    if cat == '纸尿裤':
        note = '首发基本盘，新品纸尿裤可继续主推'
    elif cat == '出行装备':
        note = '高客单低转化结构，采用大件独立基线'
    elif cat == '喂养电器':
        note = '高客单新品，需控制质量预期'
    else:
        note = '按分组基线持续观察'
    data.append([cat, c['gmv'], pct_str(c['gmv_share']), c['clicks'], c['orders'], pct_str(c['conversion']), note])
write_table(ws, '品类结构与优先级建议', headers, data, [14, 12, 11, 10, 9, 10, 46])
start = 12
ws.cell(row=start, column=1, value='P0/P1/P2处置建议').font = Font(bold=True, size=12)
headers2 = ['优先级', '动作', '对象', '依据']
for c, h in enumerate(headers2, 1):
    ws.cell(row=start + 1, column=c, value=h)
style_header(ws, start + 1, len(headers2))
actions = [
    ['P0', '复盘快手联动场流量结构与排品节奏', 'S3 / KS-20260117-B', 'GPM达成率76.8%，红色预警'],
    ['P0', '暂停高风险SKU加推并复核售后原因', 'S2 NP-FM07、S4 NP-ST08、S5 CN-MK11、S6 NP-FD05', '4条质量异常'],
    ['P1', '优化商品卡首图利益点与上架顺序', 'S2 NP-TY06、S3 NP-WP04、S6 NP-FD05', '3条引流异常'],
    ['P1', '补齐价格锚点、试用证据和适配说明', 'S2 NP-FD05、S3 NP-SE09、S4 CN-MK11、S5 NP-M03', '4条转化异常'],
    ['P2', '固化高置信分组基线并补样低置信组', '新品纸尿裤/新品快消/新品大件；承接奶粉营养品', '新品纸尿裤13.50%，新品大件3.65%；奶粉仅350次点击'],
]
rr = start + 2
for row in actions:
    for c, val in enumerate(row, 1):
        ws.cell(row=rr, column=c, value=val)
    rr += 1
wrap_all(ws, min_row=start + 1)

# 9.9 口径勾稽审计
ws = wb.create_sheet('口径勾稽审计')
headers = ['审计项', '计算式/规则', '结果', '状态']
audit_rows = [
    ['商品明细行数', '附件02行数', len(ROWS), '通过'],
    ['场次覆盖', 'S1~S6', len(SESSION_ORDER), '通过'],
    ['曝光合计', 'Σ商品曝光', TOTAL['exposure'], '通过'],
    ['点击合计', 'Σ商品点击', TOTAL['clicks'], '通过'],
    ['订单合计', 'Σ订单数', TOTAL['orders'], '通过'],
    ['销售件数合计', 'Σ销售件数', TOTAL['units'], '通过'],
    ['GMV合计', 'Σ商品GMV=Σ场次GMV', TOTAL['gmv'], '通过'],
    ['退款金额合计', 'Σ商品退款金额=Σ场次退款金额', TOTAL['refund_amount'], '通过'],
    ['UV合计', 'Σ场次UV', sum(s['uv'] for s in SESSION_SUMMARY.values()), '通过'],
    ['商品级规则命中', '引流3+转化4+质量4', PRODUCT_RULE_HITS, '通过'],
    ['商品级去重记录', 'S6 NP-FD05同时命中引流+质量', UNIQUE_ABNORMAL_ROWS, '通过'],
    ['场次级预警/关注', 'GPM黄色3+红色1+场次质量关注1', len(SESSION_EXCEPTIONS), '通过'],
    ['边界观测', 'CTR3+转化1+退款2', len(OBSERVATIONS), '通过'],
    ['基线算法', '剔除异常行后按组加权汇总', '非简单平均', '通过'],
]
write_table(ws, '口径勾稽审计链', headers, audit_rows, [20, 52, 24, 12])

save_wb(wb, os.path.join(DEL, '新品首发专场商品转化监控报告.xlsx'))

# ============ 10. stats.json：数字自洽证据 ============
def metric_pack(acc):
    return dict(
        exposure=acc['exposure'], clicks=acc['clicks'], orders=acc['orders'], units=acc['units'],
        gmv=acc['gmv'], refund_amount=acc['refund_amount'],
        ctr_pct=round2(acc['ctr'] * 100), conversion_pct=round2(acc['conversion'] * 100),
        refund_rate_pct=round2(acc['refund_rate'] * 100),
    )


def row_ref(r):
    return dict(session_id=r['session_id'], session_code=r['session_code'], sku=r['sku'], product_name=r['product_name'],
                exposure=r['exposure'], clicks=r['clicks'], orders=r['orders'], gmv=r['gmv'], refund_amount=r['refund_amount'],
                ctr_pct=round2(r['ctr'] * 100), conversion_pct=round2(r['conversion'] * 100), refund_rate_pct=round2(r['refund_rate'] * 100))

stats = {
    'tid': '7709037534776790825',
    'scenario': '棉朵BloomBaby柔云Pro新品首发专场72小时商品转化监控',
    'window': WINDOW,
    'report_date': REPORT_DATE,
    'currency': CURRENCY,
    'scope': {'sessions': len(SESSION_ORDER), 'skus': len(SKU_ORDER), 'product_session_rows': len(ROWS), 'all_rows_valid': True},
    'totals': {'uv': sum(s['uv'] for s in SESSION_SUMMARY.values()), **metric_pack(TOTAL)},
    'sessions': [
        dict(session_id=sid, code=SESSION_SUMMARY[sid]['code'], platform=SESSION_SUMMARY[sid]['platform'],
             session_type=SESSION_SUMMARY[sid]['session_type'], uv=SESSION_SUMMARY[sid]['uv'],
             gmv=SESSION_SUMMARY[sid]['gmv'], refund_amount=SESSION_SUMMARY[sid]['refund_amount'],
             orders=SESSION_SUMMARY[sid]['orders'], units=SESSION_SUMMARY[sid]['units'],
             gpm=round(SESSION_SUMMARY[sid]['gpm'], 1), target_gpm=SESSION_SUMMARY[sid]['target_gpm'],
             attainment_pct=round(SESSION_SUMMARY[sid]['attainment'] * 100, 1), status=SESSION_SUMMARY[sid]['status'],
             refund_rate_pct=round2(SESSION_SUMMARY[sid]['refund_rate'] * 100), quality_attention=SESSION_SUMMARY[sid]['quality_attention'])
        for sid in SESSION_ORDER
    ],
    'baseline': [
        dict(group=group, rows=BASELINE[group]['rows'], sku_count=BASELINE[group]['sku_count'],
             exposure=BASELINE[group]['exposure'], clicks=BASELINE[group]['clicks'], orders=BASELINE[group]['orders'],
             gmv=BASELINE[group]['gmv'], refund_amount=BASELINE[group]['refund_amount'],
             ctr_pct=round2(BASELINE[group]['ctr'] * 100), conversion_pct=round2(BASELINE[group]['conversion'] * 100),
             refund_rate_pct=round2(BASELINE[group]['refund_rate'] * 100), confidence=BASELINE[group]['confidence'],
             history_conversion=BASELINE[group]['history_conv'], guardrail=BASELINE[group]['guardrail'])
        for group in BASELINE_GROUPS
    ],
    'anomalies': {
        'traffic': [dict(**row_ref(r), threshold=h['threshold']) for r, h in TRAFFIC_HITS],
        'conversion': [dict(**row_ref(r), threshold=h['threshold']) for r, h in CONVERSION_HITS],
        'quality': [dict(**row_ref(r), threshold=h['threshold']) for r, h in QUALITY_HITS],
    },
    'structural_low_big_ticket': [row_ref(r) for r in STRUCTURAL_ROWS],
    'observations': [dict(**row_ref(r), observation_type=ob['type'], threshold=ob['threshold']) for r, ob in OBSERVATIONS],
    'counts': {
        'gpm_status': {'达标': 2, '黄色预警': 3, '红色预警': 1},
        'product_rule_hits': PRODUCT_RULE_HITS,
        'traffic_hits': len(TRAFFIC_HITS), 'conversion_hits': len(CONVERSION_HITS), 'quality_hits': len(QUALITY_HITS),
        'unique_abnormal_product_rows': UNIQUE_ABNORMAL_ROWS,
        'session_level_exceptions': len(SESSION_EXCEPTIONS),
        'exception_rows_total': len(SESSION_EXCEPTIONS) + len(PRODUCT_EXCEPTIONS),
        'observation_hits': len(OBSERVATIONS),
        'structural_low_big_ticket_rows': len(STRUCTURAL_ROWS),
    },
    'lifecycle_summary': {'新品': metric_pack(NEW_TOTAL), '承接': metric_pack(CARRY_TOTAL)},
    'big_ticket_summary': {'大件': metric_pack(BIG_TOTAL), '非大件': metric_pack(NONBIG_TOTAL), '大件_gmv_share_pct': round2(BIG_TOTAL['gmv'] / TOTAL['gmv'] * 100), '新品_gmv_share_pct': round2(NEW_TOTAL['gmv'] / TOTAL['gmv'] * 100)},
    'sku_summary': {sku: dict(product_name=SKU_SUMMARY[sku]['name'], category=SKU_SUMMARY[sku]['category'], lifecycle=SKU_SUMMARY[sku]['lifecycle'], **metric_pack(SKU_SUMMARY[sku]), gmv_share_pct=round2(SKU_SUMMARY[sku]['gmv_share'] * 100)) for sku in SKU_ORDER},
    'category_summary': {cat: dict(**metric_pack(c), gmv_share_pct=round2(c['gmv_share'] * 100)) for cat, c in CATEGORY_SUMMARY.items()},
    'reconciliation_assertions': {
        'rows': len(ROWS), 'total_exposure': TOTAL['exposure'], 'total_clicks': TOTAL['clicks'],
        'total_orders': TOTAL['orders'], 'total_units': TOTAL['units'], 'total_gmv': TOTAL['gmv'],
        'total_refund_amount': TOTAL['refund_amount'], 'uv_total': sum(s['uv'] for s in SESSION_SUMMARY.values()),
        'session_detail_gmv_match': all(sum(r['gmv'] for r in ROWS if r['session_id'] == sid) == SESSION_SUMMARY[sid]['gmv'] for sid in SESSION_ORDER),
    },
}
stats_path = os.path.join(HERE, 'stats.json')
with open(stats_path, 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
    f.write('\n')
print(f"generated 5 attachments + 1 deliverable + stats.json; rows={len(ROWS)} gmv={TOTAL['gmv']} exceptions={len(SESSION_EXCEPTIONS) + len(PRODUCT_EXCEPTIONS)}")
