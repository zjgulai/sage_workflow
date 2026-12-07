#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446130028329 提交商品召回审批（P1 meta_hit=true）
# 场景：棉朵BloomBaby主动召回BB-NB240奶瓶（PPSU瓶身BPA迁移量超标）。
# 主线：主动召回 + 检测超标批次圈定 + 三级审批链 + 渠道范围 + 财务影响。
import json
import os
import sys
from decimal import Decimal, ROUND_FLOOR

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

TID = '7709037446130028329'
D0 = Decimal('0')
CENT = Decimal('0.01')


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(CENT)


def f2(x):
    return float(q2(x))


def money(x):
    return f'{q2(x):,.2f}'


def pct(num, den):
    return round(num / den * 100, 1)


def write_table(ws, title, headers, rows, widths=None, start_row=1):
    write_title(ws, title, len(headers))
    hr = start_row + 1
    for c, h in enumerate(headers, 1):
        ws.cell(row=hr, column=c, value=h)
    style_header(ws, hr, len(headers))
    for r, row in enumerate(rows, hr + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(row=hr + 1, column=1)
    return hr + len(rows) + 1


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


# ============ 基础事实 ============
PRODUCT = {
    'sku': 'BB-NB240',
    'name': '棉朵宽口径PPSU奶瓶240mL',
    'standard': 'GB 38995-2020《婴幼儿用奶瓶和奶嘴》；GB 4806.7-2023《食品安全国家标准 食品接触用塑料材料及制品》；GB 31604.10-2016双酚A迁移量测定',
    'age': '0~36月龄婴幼儿',
    'event': 'RCP-2026-0227-NB240',
    'limit': Decimal('0.050'),
}
TRIGGER = {
    'initial_detection': '2026-02-24 16:20',
    'expanded_result': '2026-02-25 18:10',
    'external_confirm': '2026-02-26 15:40',
    'defect_conclusion': '2026-02-27 09:30',
    'quality_hold': '2026-02-27 09:45',
    'approval_due': '2026-02-28 09:30',
    'report_target': '2026-03-02 12:00',
    'statutory_plan_deadline': '2026-03-13',
    'publication_deadline': '2026-03-05 12:00',
    'first_progress_due': '2026-06-02',
}
REGULATORY_STEPS = [
    ('RG-01', '缺陷调查结论', '2026-02-27 09:30', '内部调查认定受影响批次存在缺陷；主动召回时钟启动', '质量调查报告QA-RCP-0227'),
    ('RG-02', '停止生产/销售并通知经营者', '2026-02-27 09:45', '立即执行质量冻结，不等待GM终签；依据《消费品召回管理暂行规定》第十五条', 'WMS冻结单、平台下架截图、分销商通知'),
    ('RG-03', '内部主动召回审批', '2026-02-28 09:30前', '24小时内完成三级审批；GM终签目标为2026-02-27 15:30', '本审批申请表'),
    ('RG-04', '召回计划报告目标', '2026-03-02 12:00', '公司主动提前报告；同时覆盖审慎风险信息报告需要', '省级市场监管部门接收回执'),
    ('RG-05', '召回计划法定最迟报告日', '2026-03-13', '主动召回应自缺陷认定之日起10个工作日内报告召回计划；按次一工作日起算', '《消费品召回管理暂行规定》第十七条'),
    ('RG-06', '召回信息发布死线', '2026-03-05 12:00', '若2026-03-02 12:00报告计划，须在3个工作日内发布公众召回信息', '官网/旗舰店/门店公告'),
    ('RG-07', '首轮阶段性总结', '2026-06-02', '召回实施起每3个月提交阶段性总结', '召回进度、退回量、消费者处置、库存销毁证据'),
]
INTERNAL_APPROVAL_MILESTONES = [
    ('L1', '质量法规负责人', '2026-02-27 11:00', '确认超标证据、批次树、二级召回级别与范围'),
    ('L2', '法务合规负责人+供应链负责人', '2026-02-27 13:30', '联合会签监管报告、公告措辞、冻结与逆向物流可执行性'),
    ('支持', '财务负责人', '2026-02-27 14:20', '复核财务影响测算；作为GM审批输入，不构成第四级签批'),
    ('L3', '总经理（GM）', '2026-02-27 15:30', '批准主动召回、预算、渠道执行与供应商追偿授权'),
]

# ============ 批次树 ============
AFFECTED_BATCHES = [
    {'batch': 'NB240-251118A', 'body': 'BODY-251118A', 'units': 6800, 'date': '2025-11-18', 'mean': Decimal('0.068'), 'external': Decimal('0.069'), 'evidence': '3/3内部迁移超标；外部复核0.069mg/kg'},
    {'batch': 'NB240-251119A', 'body': 'BODY-251119A', 'units': 7600, 'date': '2025-11-19', 'mean': Decimal('0.081'), 'external': Decimal('0.082'), 'evidence': '3/3内部迁移超标；外部复核0.082mg/kg'},
    {'batch': 'NB240-251120A', 'body': 'BODY-251120A', 'units': 6200, 'date': '2025-11-20', 'mean': Decimal('0.089'), 'external': Decimal('0.090'), 'evidence': '3/3内部迁移超标；外部复核0.090mg/kg'},
]
EXCLUDED_BATCHES = [
    ('NB240-251117A', 'BODY-251117A', 5400, '排除', '2025-11-17生产，使用树脂RS-PPSU-2511A；3个迁移复测均值0.005mg/kg，低于0.050mg/kg限值'),
    ('NB240-251119B', 'BODY-251119B', 4800, '排除并列观察', '2025-11-19同日干扰批次，但使用独立树脂RS-PPSU-2511B和M2模具；1起气味客诉复核为仓储纸箱异味，迁移均值0.007mg/kg'),
    ('NB240-251121A', 'BODY-251121A', 6400, '排除', '2025-11-21生产，使用供应商偏差锁定后的RS-PPSU-2511D；迁移均值0.009mg/kg，低于限值'),
]
assert sum(b['units'] for b in AFFECTED_BATCHES) == 20600

RESIN_INPUT = [
    ('BODY-251118A', 'RS-PPSU-2511C', Decimal('680'), Decimal('625.6'), Decimal('54.4'), '6,800个瓶身×92g=625.6kg'),
    ('BODY-251119A', 'RS-PPSU-2511C', Decimal('760'), Decimal('699.2'), Decimal('60.8'), '7,600个瓶身×92g=699.2kg'),
    ('BODY-251120A', 'RS-PPSU-2511C', Decimal('620'), Decimal('570.4'), Decimal('49.6'), '6,200个瓶身×92g=570.4kg'),
]
RESIN_TOTAL_INPUT = sum((x[2] for x in RESIN_INPUT), D0)
RESIN_FINISHED = sum((x[3] for x in RESIN_INPUT), D0)
RESIN_SCRAP = sum((x[4] for x in RESIN_INPUT), D0)
assert RESIN_TOTAL_INPUT == Decimal('2060.0')
assert RESIN_FINISHED == Decimal('1895.2')
assert RESIN_SCRAP == Decimal('164.8')

MIGRATION_ROWS = [
    ('NB240-251118A', 'S1/S2/S3', '0.064/0.071/0.068', Decimal('0.068'), '超标1.36倍', '受影响'),
    ('NB240-251119A', 'S1/S2/S3', '0.078/0.083/0.081', Decimal('0.081'), '超标1.62倍', '受影响'),
    ('NB240-251120A', 'S1/S2/S3', '0.088/0.092/0.086', Decimal('0.089'), '超标1.78倍', '受影响'),
    ('NB240-251117A', 'S1/S2/S3', '0.004/0.006/0.005', Decimal('0.005'), '低于限值', '排除'),
    ('NB240-251119B', 'S1/S2/S3', '0.007/0.006/0.008', Decimal('0.007'), '低于限值', '排除并列观察'),
    ('NB240-251121A', 'S1/S2/S3', '0.009/0.008/0.010', Decimal('0.009'), '低于限值', '排除'),
]

# ============ 渠道分布 ============
# 每行：批次、渠道、渠道配货量、已售、渠道库存、在途。配货量=三态之和。
ROWS_BC = [
    ('NB240-251118A', '天猫旗舰店', 1800, 1510, 230, 60),
    ('NB240-251118A', '京东自营', 1450, 1225, 185, 40),
    ('NB240-251118A', '抖音旗舰店', 1050, 825, 180, 45),
    ('NB240-251118A', '线下直营门店', 850, 610, 200, 40),
    ('NB240-251118A', '母婴连锁分销', 650, 430, 180, 40),
    ('NB240-251119A', '天猫旗舰店', 1950, 1605, 275, 70),
    ('NB240-251119A', '京东自营', 1600, 1325, 230, 45),
    ('NB240-251119A', '抖音旗舰店', 1250, 960, 240, 50),
    ('NB240-251119A', '线下直营门店', 950, 690, 215, 45),
    ('NB240-251119A', '母婴连锁分销', 750, 520, 190, 40),
    ('NB240-251120A', '天猫旗舰店', 1650, 1360, 240, 50),
    ('NB240-251120A', '京东自营', 1350, 1110, 205, 35),
    ('NB240-251120A', '抖音旗舰店', 950, 735, 175, 40),
    ('NB240-251120A', '线下直营门店', 750, 535, 185, 30),
    ('NB240-251120A', '母婴连锁分销', 700, 470, 190, 40),
]
CENTRAL = [
    ('NB240-251118A', '上海中心仓', 1000, '未配货可售库存'),
    ('NB240-251119A', '上海中心仓', 1100, '未配货可售库存'),
    ('NB240-251120A', '上海中心仓', 800, '未配货可售库存'),
]
CHANNEL_ORDER = ['天猫旗舰店', '京东自营', '抖音旗舰店', '线下直营门店', '母婴连锁分销']
for row in ROWS_BC:
    assert row[2] == row[3] + row[4] + row[5], row

channel = {}
batch_alloc = {}
for batch, ch, alloc, sold, inv, transit in ROWS_BC:
    c = channel.setdefault(ch, {'alloc': 0, 'sold': 0, 'inventory': 0, 'transit': 0})
    c['alloc'] += alloc
    c['sold'] += sold
    c['inventory'] += inv
    c['transit'] += transit
    batch_alloc[batch] = batch_alloc.get(batch, 0) + alloc

TOTAL_AFFECTED = sum(b['units'] for b in AFFECTED_BATCHES)
TOTAL_SOLD = sum(c['sold'] for c in channel.values())
TOTAL_CH_INV = sum(c['inventory'] for c in channel.values())
TOTAL_TRANSIT = sum(c['transit'] for c in channel.values())
TOTAL_CENTRAL = sum(x[2] for x in CENTRAL)
TOTAL_UNSOLD_INV = TOTAL_CH_INV + TOTAL_CENTRAL + TOTAL_TRANSIT
assert batch_alloc == {'NB240-251118A': 5800, 'NB240-251119A': 6500, 'NB240-251120A': 5400}
assert (TOTAL_SOLD, TOTAL_CH_INV, TOTAL_CENTRAL, TOTAL_TRANSIT) == (13910, 3120, 2900, 670)
assert TOTAL_SOLD + TOTAL_CH_INV + TOTAL_CENTRAL + TOTAL_TRANSIT == TOTAL_AFFECTED

# ============ 风险证据 ============
AFFECTED_INTERNAL_POSITIVE = 9
AFFECTED_INTERNAL_SAMPLE = 9
CONTROL_SAMPLE = 9
CONTROL_POSITIVE = 0
EXTERNAL_POSITIVE = 3
EXTERNAL_SAMPLE = 3
assert AFFECTED_INTERNAL_POSITIVE == AFFECTED_INTERNAL_SAMPLE
RISK = {'S': 3, 'E': 4, 'P': 3}
RISK_SCORE = RISK['S'] * RISK['E'] * RISK['P']
assert RISK_SCORE == 36

# ============ 财务参数 ============
UNIT_COST = {
    '天猫旗舰店': Decimal('138.5'),
    '京东自营': Decimal('136.8'),
    '抖音旗舰店': Decimal('142.0'),
    '线下直营门店': Decimal('124.0'),
    '母婴连锁分销': Decimal('118.0'),
}
NOTICE_RATE = Decimal('1.8')
RETURN_RATE = Decimal('0.64')
RETURN_DESTROY_RATE = Decimal('3.2')
CH_INV_REVERSE_RATE = Decimal('7.5')
CENTRAL_DESTROY_RATE = Decimal('5.2')
TRANSIT_INTERCEPT_RATE = Decimal('10.5')
VERIFICATION_TEST_COST = Decimal('68000')
INVENTORY_UNIT_COST = Decimal('42.6')

consumer_costs = {}
for ch in CHANNEL_ORDER:
    consumer_costs[ch] = q2(D(channel[ch]['sold']) * UNIT_COST[ch])
CONSUMER_EXEC = sum(consumer_costs.values(), D0)
NOTICE_COST = q2(D(TOTAL_SOLD) * NOTICE_RATE)
EXPECTED_RETURN_UNITS = int((D(TOTAL_SOLD) * RETURN_RATE).to_integral_value(rounding=ROUND_FLOOR))
RETURN_DESTROY_COST = q2(D(EXPECTED_RETURN_UNITS) * RETURN_DESTROY_RATE)
CH_INV_REVERSE_COST = q2(D(TOTAL_CH_INV) * CH_INV_REVERSE_RATE)
CENTRAL_DESTROY_COST = q2(D(TOTAL_CENTRAL) * CENTRAL_DESTROY_RATE)
TRANSIT_INTERCEPT_COST = q2(D(TOTAL_TRANSIT) * TRANSIT_INTERCEPT_RATE)
INVENTORY_WRITEOFF = q2(D(TOTAL_UNSOLD_INV) * INVENTORY_UNIT_COST)
DIRECT_IMPACT = q2(CONSUMER_EXEC + NOTICE_COST + RETURN_DESTROY_COST + CH_INV_REVERSE_COST + CENTRAL_DESTROY_COST + TRANSIT_INTERCEPT_COST + VERIFICATION_TEST_COST + INVENTORY_WRITEOFF)
assert str(CONSUMER_EXEC) == '1873415.50'
assert EXPECTED_RETURN_UNITS == 8902
assert str(INVENTORY_WRITEOFF) == '284994.00'
assert str(DIRECT_IMPACT) == '2325448.90'

RECOVERY_RATE_CONTRACT = Decimal('0.40')
RECOVERY_CAP = Decimal('900000')
RECOVERY_CALC = q2(DIRECT_IMPACT * RECOVERY_RATE_CONTRACT)
SUPPLIER_RECOVERY = q2(min(RECOVERY_CALC, RECOVERY_CAP))
NET_IMPACT = q2(DIRECT_IMPACT - SUPPLIER_RECOVERY)
CAP_INCREMENTAL = q2(RECOVERY_CALC - SUPPLIER_RECOVERY)
assert str(RECOVERY_CALC) == '930179.56'
assert str(SUPPLIER_RECOVERY) == '900000.00'
assert str(CAP_INCREMENTAL) == '30179.56'
assert str(NET_IMPACT) == '1425448.90'


# ============ 附件01 ============
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '触发时间线'
    rows = [
        ('TR-01', TRIGGER['initial_detection'], '月度留样迁移筛查', 'NB240-251119A初测BPA迁移量0.078mg/kg，高于0.050mg/kg限值', '质量部启动复测和批次隔离'),
        ('TR-02', '2026-02-24 18:00', '初步质量冻结', '暂停NB240全SKU新发补货，等待复测；此动作是预防性质量冻结', '不构成召回决定'),
        ('TR-03', TRIGGER['expanded_result'], '扩大留样复测完成', '3个疑似批次9/9个复测超标；3个对照批次0/9超标', '批次树初版圈定'),
        ('TR-04', TRIGGER['external_confirm'], 'CMA/CNAS外部复核完成', 'NB240-251118A/251119A/251120A复核值0.069/0.082/0.090mg/kg，全部超标', '检测证据足以支持缺陷认定'),
        ('TR-05', '2026-02-26 18:20', '供应商偏差确认', '树脂供应商确认RS-PPSU-2511C擅自掺入18%含BPA的PC再生料，COA仍标示PPSU', '根因指向树脂批次，不是成品装配污染'),
        ('TR-06', TRIGGER['defect_conclusion'], '缺陷调查结论', '确认受影响批次存在不合理危险，启动主动召回审批', 'T0；非监管责令、非海外召回联动'),
        ('TR-07', TRIGGER['quality_hold'], '停止销售与库存冻结', '停止生产、销售、配货并通知经营者；依据召回法规立即执行', '紧急遏制不等待GM终签'),
        ('TR-08', TRIGGER['approval_due'], '主动召回审批死线', '24小时内完成三级审批链', '本任务审批对象'),
    ]
    write_table(ws, '附件01-1 主动召回触发与检测时间线', ['编号', '时间', '事件', '事实', '审批意义'], rows, [10, 22, 28, 76, 42])

    ws = wb.create_sheet('标准与限值')
    rows = [
        ('STD-01', 'GB 38995-2020', '《婴幼儿用奶瓶和奶嘴》', '适用于塑料等材质制成的婴幼儿奶瓶、奶嘴和辅助部件；要求产品满足相应食品安全国家标准', '本题产品属于婴幼儿奶瓶'),
        ('STD-02', 'GB 4806.7-2023', '《食品安全国家标准 食品接触用塑料材料及制品》', 'PC等BPA型树脂的双酚A特定迁移限值SML=0.050mg/kg；PC不得用于生产婴幼儿专用产品，婴幼儿食品接触材料从严管理', '本题判定超标的直接限值'),
        ('STD-03', 'GB 31604.10-2016', '双酚A迁移量测定', '液相色谱-质谱/质谱法测定食品接触材料及制品双酚A迁移量', '本题内部与外部检测方法'),
        ('STD-04', '消费品召回管理暂行规定', '市场监管总局令第19号', '生产者确认缺陷后应立即停止生产、销售并实施召回；主动召回10个工作日内报告召回计划，报告后3个工作日内发布召回信息', '本题监管时限来源'),
        ('STD-05', '产品标签/商详宣称', 'BPA-free/PPSU材质', '销售页面与包装均宣称PPSU瓶身、不含双酚A；树脂替换同时构成明示质量不符', '加重消费者告知必要性'),
    ]
    write_table(ws, '附件01-2 适用标准、限值与法规口径', ['编号', '标准/法规', '名称', '关键要求', '本题用途'], rows, [10, 26, 44, 78, 42])

    ws = wb.create_sheet('迁移检测明细')
    rows = []
    for batch, samples, values, mean, verdict, decision in MIGRATION_ROWS:
        ratio = q2(mean / PRODUCT['limit'])
        rows.append((batch, samples, values, mean, PRODUCT['limit'], ratio, verdict, decision, '按GB 31604.10-2016及GB 31604.1选择食品模拟物和最严可预见迁移条件'))
    write_table(ws, '附件01-3 内部留样BPA迁移检测明细', ['成品批次', '样品', '三次测定值(mg/kg)', '均值(mg/kg)', '限值(mg/kg)', '均值/限值', '判定', '范围结论', '方法/条件'], rows, [18, 14, 32, 16, 16, 14, 18, 20, 58])

    ws = wb.create_sheet('外部复核与根因')
    rows = [
        ('EXT-01', '外部复核', 'NB240-251118A', '0.069mg/kg', '超标1.38倍', 'CMA/CNAS实验室报告LAB-BPA-260226-01'),
        ('EXT-02', '外部复核', 'NB240-251119A', '0.082mg/kg', '超标1.64倍', 'CMA/CNAS实验室报告LAB-BPA-260226-02'),
        ('EXT-03', '外部复核', 'NB240-251120A', '0.090mg/kg', '超标1.80倍', 'CMA/CNAS实验室报告LAB-BPA-260226-03'),
        ('EXT-04', '树脂FTIR/DSC', 'RS-PPSU-2511C', '谱图与PPSU标准谱不一致', '出现PC特征吸收；树脂BPA单体38mg/kg', '质量实验室RC-RES-260226-04'),
        ('EXT-05', '供应商偏差确认', 'DEV-RS-2511C', '供应商承认擅自掺入18%含BPA PC再生料', '未经棉朵BloomBaby批准，违反质量协议', '供应商书面偏差函'),
        ('EXT-06', '对照复核', 'RS-PPSU-2511A/B/D', '谱图与PPSU一致，成品迁移均值≤0.009mg/kg', '支持仅RS-PPSU-2511C扩散', '树脂批次对照报告'),
    ]
    write_table(ws, '附件01-4 外部复核、树脂分析与根因证据', ['编号', '证据类型', '对象', '结果', '判定/含义', '证据位置'], rows, [10, 20, 28, 38, 48, 44])

    ws = wb.create_sheet('客诉伤害边界')
    rows = [
        ('FB-01', '截至2026-02-27 08:30', '全部NB240反馈', 19, '喂养配件类质量反馈总量', '包括漏奶、刻度磨损、气味等'),
        ('FB-02', '截至2026-02-27 08:30', '3个受影响批次', 4, '气味/颜色异常反馈可能相关', '无急性中毒、无就医、无严重伤害'),
        ('FB-03', '截至2026-02-27 08:30', 'NB240-251119B', 1, '气味客诉指向同日干扰批次', '复核为仓储纸箱异味；迁移检测合格'),
        ('FB-04', '截至2026-02-27 08:30', '伤害事件', 0, '0死亡、0住院、0就医确认伤害', '主动召回依据是超标缺陷与潜在慢性风险，不是既有伤害'),
        ('FB-05', '监管/海外触发', '全部', 0, '未收到监管责令；未发生海外同平台召回', '本题不得写成责令召回或海外联动'),
    ]
    write_table(ws, '附件01-5 客诉、伤害与触发边界', ['编号', '口径日期', '范围', '数量', '事实', '审批使用边界'], rows, [10, 24, 26, 12, 52, 60])

    ws = wb.create_sheet('主动召回定性')
    rows = [
        ('ACT-01', '触发源', '企业月度留样检测与外部复核主动发现', '不是监管部门责令，不是海外召回联动'),
        ('ACT-02', '决策对象', '确认缺陷并主动启动二级召回，批准范围/预算/渠道执行/供应商追偿', '企业仍有主动启动与资源批准责任；缺陷确认后不得继续销售'),
        ('ACT-03', '紧急遏制', '缺陷认定后立即停止生产、销售、配货并冻结库存', '不得等待GM终签才下架'),
        ('ACT-04', '审批主线', '质量法规发起→法务合规+供应链联合会签→GM批准', '三级审批链；财务复核是输入，不是第四级'),
        ('ACT-05', '姊妹题边界', '本题为主动发现、主动决策、主动报告', '不得套用责令召回T+4h备案，也不得套用CPSC海外召回联动'),
    ]
    write_table(ws, '附件01-6 主动召回定性边界', ['编号', '主题', '本题事实', '不得混淆'], rows, [10, 20, 74, 62])
    save_wb(wb, os.path.join(ATT, '附件01_主动召回触发与检测证据.xlsx'))


# ============ 附件02 ============
def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '批次树'
    rows = [
        ('原料树脂', 'RS-PPSU-2511A', '-', 'PPSU瓶身树脂', '1,820kg', '2025-11-05入库', '排除', 'FTIR与迁移对照合格；用于251117A'),
        ('原料树脂', 'RS-PPSU-2511B', '-', 'PPSU瓶身树脂', '1,650kg', '2025-11-08入库', '排除', 'FTIR与迁移对照合格；用于251119B'),
        ('原料树脂', 'RS-PPSU-2511C', '-', '标称PPSU瓶身树脂', '2,060kg', '2025-11-10入库', '根因批次', '供应商擅自掺入18%含BPA PC再生料'),
        ('原料树脂', 'RS-PPSU-2511D', '-', 'PPSU瓶身树脂', '1,900kg', '2025-11-16入库', '排除', '偏差锁定后到货；FTIR与迁移对照合格'),
        ('辅料', 'MB-COLOR-2510E', '-', '琥珀色母粒', '82kg', '2025-10-28入库', '非根因', 'BPA未检出；所有对照批次共用'),
        ('半成品', 'BODY-251118A', 'RS-PPSU-2511C+MB-COLOR-2510E', 'PPSU瓶身半成品', '6,800个', '注塑M1；2025-11-18', '受影响', '使用根因树脂；扩散至NB240-251118A'),
        ('半成品', 'BODY-251119A', 'RS-PPSU-2511C+MB-COLOR-2510E', 'PPSU瓶身半成品', '7,600个', '注塑M1；2025-11-19', '受影响', '使用根因树脂；扩散至NB240-251119A'),
        ('半成品', 'BODY-251120A', 'RS-PPSU-2511C+MB-COLOR-2510E', 'PPSU瓶身半成品', '6,200个', '注塑M1；2025-11-20', '受影响', '使用根因树脂；扩散至NB240-251120A'),
        ('半成品', 'BODY-251119B', 'RS-PPSU-2511B+MB-COLOR-2510E', 'PPSU瓶身半成品', '4,800个', '注塑M2；2025-11-19', '排除', '同日但独立树脂和模具；迁移合格'),
        ('成品', 'NB240-251118A', 'BODY-251118A+奶嘴/旋盖通用件', PRODUCT['name'], '6,800只', '装配A线；2025-11-18', '召回', '瓶身为食品接触主体；迁移超标'),
        ('成品', 'NB240-251119A', 'BODY-251119A+奶嘴/旋盖通用件', PRODUCT['name'], '7,600只', '装配A线；2025-11-19', '召回', '初测与外部复核均超标'),
        ('成品', 'NB240-251120A', 'BODY-251120A+奶嘴/旋盖通用件', PRODUCT['name'], '6,200只', '装配A线；2025-11-20', '召回', '根因树脂最后使用窗口'),
        ('成品', 'NB240-251117A', 'BODY-251117A+奶嘴/旋盖通用件', PRODUCT['name'], '5,400只', '装配A线；2025-11-17', '排除', '根因树脂投用前'),
        ('成品', 'NB240-251119B', 'BODY-251119B+奶嘴/旋盖通用件', PRODUCT['name'], '4,800只', '装配B线；2025-11-19', '排除并观察', '同日干扰批次；检测合格'),
        ('成品', 'NB240-251121A', 'BODY-251121A+奶嘴/旋盖通用件', PRODUCT['name'], '6,400只', '装配A线；2025-11-21', '排除', '偏差锁定后生产'),
    ]
    write_table(ws, '附件02-1 树脂→瓶身半成品→成品批次树', ['层级', '节点', '父节点', '物料/产品', '数量', '产线/时间', '判定', '证据与扩散逻辑'], rows, [12, 22, 54, 34, 18, 32, 18, 66])

    ws = wb.create_sheet('树脂质量平衡')
    rows = []
    for body, resin, inputkg, finishedkg, scrapkg, note in RESIN_INPUT:
        rows.append((body, resin, inputkg, finishedkg, scrapkg, note, '投料-成品树脂-注塑损耗闭合'))
    rows.append(('合计', 'RS-PPSU-2511C', RESIN_TOTAL_INPUT, RESIN_FINISHED, RESIN_SCRAP, '2,060kg根因树脂全部消耗；无库存余量', '1,895.2+164.8=2,060.0'))
    write_table(ws, '附件02-2 RS-PPSU-2511C投料质量平衡', ['瓶身半成品批次', '树脂批次', '投料量(kg)', '进入成品瓶身(kg)', '注塑损耗(kg)', '计算说明', '闭合校验'], rows, [22, 22, 16, 20, 17, 56, 38])

    ws = wb.create_sheet('成品批次判定')
    rows = []
    for b in AFFECTED_BATCHES:
        rows.append((b['batch'], b['body'], 'RS-PPSU-2511C', b['date'], b['units'], '召回', f"内部均值{b['mean']}mg/kg；外部{b['external']}mg/kg", '使用根因树脂且迁移量超过0.050mg/kg'))
    for batch, body, units, decision, reason in EXCLUDED_BATCHES:
        resin = {'NB240-251117A': 'RS-PPSU-2511A', 'NB240-251119B': 'RS-PPSU-2511B', 'NB240-251121A': 'RS-PPSU-2511D'}[batch]
        date = {'NB240-251117A': '2025-11-17', 'NB240-251119B': '2025-11-19', 'NB240-251121A': '2025-11-21'}[batch]
        mean = {'NB240-251117A': '0.005', 'NB240-251119B': '0.007', 'NB240-251121A': '0.009'}[batch]
        rows.append((batch, body, resin, date, units, decision, f'内部均值{mean}mg/kg', reason))
    write_table(ws, '附件02-3 成品批次范围判定', ['成品批次', '瓶身批次', '树脂批次', '生产日期', '产量(只)', '判定', '迁移证据', '理由'], rows, [18, 18, 22, 16, 13, 18, 30, 76])

    ws = wb.create_sheet('扩散逻辑链')
    rows = [
        ('CHAIN-01', '供应商发货', 'RS-PPSU-2511C于2025-11-10入库，2,060kg', '供应商COA标称PPSU'),
        ('CHAIN-02', '入场检验缺口', '按当时SOP只做外观/熔指/水分，未做FTIR谱图比对和BPA迁移验证', '质量协议缺口'),
        ('CHAIN-03', '投料窗口', '2025-11-18~2025-11-20仅M1注塑线使用该树脂', '设备/模具不是独立根因'),
        ('CHAIN-04', '半成品扩散', 'RS-PPSU-2511C全部扩散至BODY-251118A/251119A/251120A', '质量平衡闭合'),
        ('CHAIN-05', '成品扩散', '三个瓶身半成品分别装配为NB240-251118A/251119A/251120A，合计20,600只', '召回范围锚点'),
        ('CHAIN-06', '排除逻辑', '251117A早于投用；251119B使用RS-PPSU-2511B和M2；251121A使用偏差锁定后的2511D', '投诉日期不能替代树脂批次证据'),
    ]
    write_table(ws, '附件02-4 批次扩散逻辑链', ['编号', '环节', '事实', '审批意义'], rows, [12, 20, 82, 52])

    ws = wb.create_sheet('供应商批次证据')
    rows = [
        ('SUP-01', 'COA', 'RS-PPSU-2511C标示PPSU树脂，批号SUP-PC-25-1108C', '供应商发货文件'),
        ('SUP-02', 'FTIR比对', '2511C谱图与PPSU标准谱不一致，出现PC特征峰', '根因技术证据'),
        ('SUP-03', '树脂BPA单体', '2511C树脂BPA单体38mg/kg；对照A/B/D均<2mg/kg', '支持迁移超标来源'),
        ('SUP-04', '供应商偏差函', '承认擅自掺入18%含BPA PC再生料，未经批准', '供应商责任基础'),
        ('SUP-05', '供应商库存排查', '2511C已全部发往棉朵BloomBaby并消耗完毕；无剩余树脂可隔离', '防止低估扩散'),
        ('SUP-06', '采购冻结', '自2026-02-26起冻结该供应商PPSU新批次付款与新订单', '追偿与CAPA前提'),
    ]
    write_table(ws, '附件02-5 供应商树脂批次证据链', ['编号', '证据', '内容', '审批用途'], rows, [10, 22, 84, 44])
    save_wb(wb, os.path.join(ATT, '附件02_树脂批次树与成品扩散.xlsx'))


# ============ 附件03 ============
def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '批次渠道分布'
    rows = []
    for batch, ch, alloc, sold, inv, transit in ROWS_BC:
        rows.append((batch, ch, alloc, sold, inv, transit, f'{sold}+{inv}+{transit}={alloc}', '2026-02-27 08:00库存快照'))
    write_table(ws, '附件03-1 受影响批次×渠道分布', ['成品批次', '渠道', '渠道配货量(只)', '已售消费者(只)', '渠道库存(只)', '在途(只)', '闭合校验', '快照口径'], rows, [18, 20, 18, 18, 17, 13, 22, 32])

    ws = wb.create_sheet('中心仓库存')
    rows = [(batch, wh, qty, state, '立即物理隔离；不得补货/调拨/销毁前须双盘点') for batch, wh, qty, state in CENTRAL]
    rows.append(('合计', '上海中心仓', TOTAL_CENTRAL, '中心仓库存', '3个受影响批次合计'))
    write_table(ws, '附件03-2 中心仓未配货库存', ['成品批次', '仓库', '库存量(只)', '库存性质', '处置要求'], rows, [18, 20, 15, 24, 58])

    ws = wb.create_sheet('渠道汇总')
    rows = []
    for ch in CHANNEL_ORDER:
        c = channel[ch]
        rows.append((ch, c['alloc'], c['sold'], c['inventory'], c['transit'], UNIT_COST[ch], f"消费者执行预算={c['sold']}×{UNIT_COST[ch]}={money(consumer_costs[ch])}"))
    rows.append(('合计', sum(c['alloc'] for c in channel.values()), TOTAL_SOLD, TOTAL_CH_INV, TOTAL_TRANSIT, '-', f'消费者执行预算合计={money(CONSUMER_EXEC)}'))
    write_table(ws, '附件03-3 渠道汇总与召回执行单价引用', ['渠道', '配货量(只)', '已售(只)', '渠道库存(只)', '在途(只)', '消费者执行单价(元/只)', '成本引用'], rows, [20, 15, 15, 17, 13, 22, 54])

    ws = wb.create_sheet('渠道冻结清单')
    rows = [
        ('FR-01', '天猫旗舰店', '商品下架、SKU库存锁定、批次订单标签化、客服工单上线', '2026-02-27 10:30', '平台后台截屏/批次订单导出', '电商运营部'),
        ('FR-02', '京东自营', 'VC库存冻结、采购单暂停、售后入口配置', '2026-02-27 10:30', '京东VC截图', '电商运营部'),
        ('FR-03', '抖音旗舰店', '直播间/商品卡下架、达人排期暂停、订单拦截', '2026-02-27 10:30', '抖店后台截屏', '电商运营部'),
        ('FR-04', '线下直营门店', 'POS禁售、货架封存、店员交接、消费者告示预备', '2026-02-27 12:00', 'POS锁定日志/门店照片', '门店运营部'),
        ('FR-05', '母婴连锁分销', '分销商停售通知、库存回执、不得转仓/团购出货', '2026-02-27 12:00', '分销商盖章/系统回执', '渠道销售部'),
        ('FR-06', '上海中心仓', 'WMS质量冻结、批次专区隔离、不得销毁前移动', '2026-02-27 09:45', 'WMS冻结单/盘点表', '供应链仓储部'),
        ('FR-07', '在途运输', 'TMS拦截、返程或就近封存，不允许继续配货', '2026-02-27 10:30', 'TMS拦截记录', '供应链物流部'),
    ]
    write_table(ws, '附件03-4 渠道冻结对象、动作与证据', ['编号', '对象', '冻结动作', '目标完成时间', '证据', '责任部门'], rows, [10, 20, 62, 22, 36, 22])

    ws = wb.create_sheet('消费者召回清单')
    rows = []
    for b in AFFECTED_BATCHES:
        rows.append((PRODUCT['sku'], PRODUCT['name'], b['batch'], b['date'], '瓶底激光批号+外盒侧边批号', '退回后全额退款或更换合规批次；发放20元补偿券；不支持维修', '客服400-810-2406'))
    write_table(ws, '附件03-5 面向渠道与消费者的召回对象清单', ['SKU', '产品', '召回批次', '生产日期', '消费者识别方式', '补救方式', '咨询渠道'], rows, [14, 34, 18, 16, 40, 62, 22])
    save_wb(wb, os.path.join(ATT, '附件03_渠道库存销量与召回范围.xlsx'))


# ============ 附件04 ============
def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'RC规则'
    rows = [
        ('RC-001', '召回级别', '一级：已经或可能导致死亡、严重急性伤害或不可逆重大健康损害，或S=4。二级：强制性安全限值超标、脆弱人群存在慢性/潜在健康风险，或24≤风险分<64且无严重急性伤害证据。三级：一般不会造成健康损害的标识/感官/轻微性能缺陷。', '本题BPA迁移超标+婴幼儿暴露+0严重急性伤害→二级'),
        ('RC-002', '风险矩阵', '风险分=S严重度×E暴露×P概率。S/E/P均1~4。P评价危害暴露或伤害发生可能性，不等同于缺陷检出率。', '本题3×4×3=36'),
        ('RC-003', '范围锚点', '范围以根因物料批次、投用时间窗和批次树正向扩散为锚；投诉只作线索，不替代检测证据。', '251119B同日干扰批次因树脂与模具独立而排除'),
        ('RC-004', '数量闭合', '受影响产量必须按已售、渠道库存、中心仓库存、在途闭合；合计不等不得提交审批。', '20,600=13,910+3,120+2,900+670'),
        ('RC-005', '主动召回审批链', '主动二级召回且净财务影响≤1,500,000元：质量法规负责人一级发起→法务合规负责人+供应链负责人二级联合会签→总经理三级批准。若为一级或净影响>1,500,000元，追加CEO终签。财务复核为GM输入，不构成第四级。', '本题净影响1,425,448.90元→GM终签，无CEO'),
        ('RC-006', '主动召回监管时限', '确认缺陷后立即停止生产/销售并通知经营者；主动召回自缺陷认定之日起10个工作日内报告召回计划；自召回计划报告之日起3个工作日内发布召回信息；实施起每3个月提交阶段总结。', '目标2026-03-02报告，2026-03-05前发布'),
        ('RC-007', '消费者补救', '化学迁移类缺陷不得维修后继续用；采用退货退款或更换合规批次，发放20元补偿券，并承担消费者必要费用。公告必须列产品、批次、风险、识别方式、退回方式与咨询渠道。', '不支持维修'),
        ('RC-008', '财务影响口径', '预算须覆盖消费者执行、通知、退回销毁、渠道库存逆向、中心仓销毁、在途拦截、验证检测和未售/在途库存账面减值；间接品牌损失另行定性披露，不进本次净成本公式。', '本题8个成本分项'),
        ('RC-009', '供应商追偿抵减', '供应商责任明确且合同条款可复核时，追偿按min(直接财务影响×比例,合同上限)确认；上限差额不得继续抵减。', '40%计算930,179.56>900,000上限'),
        ('RC-010', '主动召回边界', '主动召回不是监管责令，也不是海外召回联动；但缺陷一经确认，停售冻结不得等待审批终签。', '本题不得套用姊妹题主线'),
    ]
    write_table(ws, '附件04-1 召回分级与审批规则RC-001~010', ['规则号', '主题', '规则正文', '本题适用要点'], rows, [12, 20, 92, 52])

    ws = wb.create_sheet('风险矩阵')
    rows = [
        ('S严重度', 1, '无健康危害或仅标签瑕疵', '示例：外箱印刷错位'),
        ('S严重度', 2, '轻微可逆不适或低剂量非靶向暴露', '示例：短暂口感异常'),
        ('S严重度', 3, '脆弱人群暴露于内分泌干扰/慢性毒性物质，存在潜在发育或健康损害，但无严重急性伤害证据', '本题：婴幼儿+BPA迁移超标'),
        ('S严重度', 4, '可能造成死亡、严重急性伤害或不可逆重大健康损害', '本题不满足'),
        ('E暴露', 1, '局限小批量且未售出', '<500只'),
        ('E暴露', 2, '区域小规模流通', '500~4,999只'),
        ('E暴露', 3, '多区域流通或5,000~9,999只', '多渠道但未达全国大规模'),
        ('E暴露', 4, '全国多渠道流通或≥10,000只，且高频/重复使用', '本题20,600只、13,910只已售、每日喂养接触'),
        ('P概率', 1, '理论可能，无阳性证据', '仅推测'),
        ('P概率', 2, '单点阳性或低概率暴露', '单批次/单样品'),
        ('P概率', 3, '多批次/多复测确认超标，危害暴露可能性高，但伤害表现尚不确定', '本题9/9内部复测+3/3外部复核超标；0确认伤害'),
        ('P概率', 4, '已发生明确伤害或过程失控导致高频危害暴露', '本题不满足'),
    ]
    write_table(ws, '附件04-2 危害×暴露×概率矩阵', ['维度', '分值', '定义', '本题映射/示例'], rows, [16, 10, 76, 64])

    ws = wb.create_sheet('审批链矩阵')
    rows = [
        ('三级且净影响≤100,000', '质量法规负责人→品控中心负责人', '部门级', '不适用'),
        ('主动二级且净影响≤1,500,000', '质量法规负责人→法务合规负责人+供应链负责人联合会签→总经理', '公司三级链', '本题适用'),
        ('一级或净影响>1,500,000', '质量法规负责人→法务/供应链联合会签→总经理→CEO', '集团级', '本题不触发CEO'),
        ('监管责令召回', '监管文书优先，内部审批按强制期限倒排', '被动召回', '非本题'),
        ('境外召回联动', '先判断境外缺陷是否覆盖国内同平台/同批次，再同步国内外监管链', '跨境联动', '非本题'),
    ]
    write_table(ws, '附件04-3 主动召回审批层级矩阵', ['触发条件', '签批链', '审批层级', '本题适用'], rows, [36, 82, 20, 34])

    ws = wb.create_sheet('主动召回时限')
    rows = []
    for row in REGULATORY_STEPS:
        rows.append(row)
    write_table(ws, '附件04-4 主动召回监管节点与公司目标', ['编号', '事项', '时间/期限', '依据与要求', '证据'], rows, [10, 34, 24, 82, 52])

    ws = wb.create_sheet('证据使用边界')
    rows = [
        ('EV-R-01', '迁移量检测可直接判定产品不符合强制性食品安全国家标准；不能用平均值低于限值替代单批复测结论。'),
        ('EV-R-02', '0伤害不降低缺陷性质；BPA风险主要体现为婴幼儿长期重复暴露下的潜在内分泌干扰。'),
        ('EV-R-03', 'P=3不是污染发生率，而是危害暴露/伤害可能性档位；不得把9/9检出率机械当成伤害概率。'),
        ('EV-R-04', '投诉指向排除批次时，必须结合树脂批次、模具、检测结果甄别；不得按生产日期机械扩大范围。'),
        ('EV-R-05', '主动召回审批不得等待监管责令；紧急停售冻结与审批授权可以并行。'),
    ]
    write_table(ws, '附件04-5 证据使用边界', ['规则号', '内容'], rows, [14, 118])
    save_wb(wb, os.path.join(ATT, '附件04_召回分级审批与风险矩阵规则.xlsx'))


# ============ 附件05 ============
def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '财务参数'
    rows = []
    for ch in CHANNEL_ORDER:
        rows.append((f'C-{ch[:2]}', f'{ch}消费者召回执行单价', UNIT_COST[ch], '元/已售只', '含全额退款、20元补偿券期望值、客服、逆向取件/到店处置；按全部已售只保守计提，不按预计退回率折减'))
    rows += [
        ('C-NOTICE', '消费者通知成本', NOTICE_RATE, '元/已售只', '短信/站内信/电话外呼分摊'),
        ('C-RETR', '预计退回率', RETURN_RATE, '已售只比例', '按历史母婴耐用品主动召回64%估计；向下取整为8,902只'),
        ('C-RETDEST', '退回产品销毁处理', RETURN_DESTROY_RATE, '元/预计退回只', '拆件、无害化销毁、凭证留存'),
        ('C-CHINV', '渠道库存逆向物流', CH_INV_REVERSE_RATE, '元/渠道库存只', '渠道仓/门店退回中心仓'),
        ('C-CENTRAL', '中心仓库存销毁处理', CENTRAL_DESTROY_RATE, '元/中心仓只', '隔离、拆件、销毁、凭证'),
        ('C-TRANSIT', '在途拦截', TRANSIT_INTERCEPT_RATE, '元/在途只', '运输拦截、返程或就近封存'),
        ('C-TEST', '验证检测与外部证据固定', VERIFICATION_TEST_COST, '元/事件', '追加CMA检测、树脂FTIR/DSC、证据公证/留证'),
        ('C-INVCOST', '未售/在途库存账面成本', INVENTORY_UNIT_COST, '元/未售或在途只', '渠道库存3,120+中心仓2,900+在途670=6,690只；按制造成本计提减值'),
    ]
    write_table(ws, '附件05-1 财务影响参数', ['参数号', '参数', '数值', '单位', '口径说明'], rows, [14, 36, 16, 18, 88])

    ws = wb.create_sheet('渠道执行成本')
    rows = []
    for ch in CHANNEL_ORDER:
        rows.append((ch, channel[ch]['sold'], UNIT_COST[ch], consumer_costs[ch], f"{channel[ch]['sold']}×{UNIT_COST[ch]}={money(consumer_costs[ch])}"))
    rows.append(('合计', TOTAL_SOLD, '-', CONSUMER_EXEC, f'合计={money(CONSUMER_EXEC)}'))
    write_table(ws, '附件05-2 分渠道消费者召回执行预算', ['渠道', '已售(只)', '单价(元/只)', '预算(元)', '计算'], rows, [20, 15, 16, 18, 42])

    ws = wb.create_sheet('追偿条款')
    rows = [
        ('SR-01', '责任基础', '供应商擅自将RS-PPSU-2511C掺入18%含BPA PC再生料且未通知/未获批准，构成质量协议根本违约。'),
        ('SR-02', '追偿比例', '供应商承担直接财务影响的40%。'),
        ('SR-03', '追偿上限', '单事件上限900,000元。'),
        ('SR-04', '本题计算', f'直接财务影响{money(DIRECT_IMPACT)}×40%={money(RECOVERY_CALC)}，超过上限，确认追偿{money(SUPPLIER_RECOVERY)}。'),
        ('SR-05', '上限差额', f'上限导致少抵减{money(CAP_INCREMENTAL)}；不得把计算值全额930,179.56入账。'),
        ('SR-06', '审批口径', '追偿为可确认抵减项；后续仲裁/保险变化由财务另行调整。'),
    ]
    write_table(ws, '附件05-3 供应商追偿条款', ['条款号', '主题', '内容'], rows, [12, 18, 112])

    ws = wb.create_sheet('财务影响测算')
    rows = [
        ('消费者召回执行', CONSUMER_EXEC, 'Σ渠道已售×渠道单价', '天猫619,787.50/京东500,688.00/抖音357,840.00/门店227,540.00/分销167,560.00'),
        ('消费者通知', NOTICE_COST, f'{TOTAL_SOLD:,}×1.8', '短信/站内信/外呼'),
        ('预计退回销毁处理', RETURN_DESTROY_COST, f'{EXPECTED_RETURN_UNITS:,}×3.2', f'预计退回率64%，{TOTAL_SOLD:,}×64%向下取整={EXPECTED_RETURN_UNITS:,}'),
        ('渠道库存逆向物流', CH_INV_REVERSE_COST, f'{TOTAL_CH_INV:,}×7.5', '渠道仓/门店退回'),
        ('中心仓库存销毁处理', CENTRAL_DESTROY_COST, f'{TOTAL_CENTRAL:,}×5.2', 'WMS冻结后无害化销毁'),
        ('在途拦截', TRANSIT_INTERCEPT_COST, f'{TOTAL_TRANSIT:,}×10.5', 'TMS拦截/返程/就近封存'),
        ('验证检测与证据固定', VERIFICATION_TEST_COST, '固定预算68,000', '外部检测/FTIR/证据固定'),
        ('未售/在途库存账面减值', INVENTORY_WRITEOFF, f'({TOTAL_CH_INV:,}+{TOTAL_CENTRAL:,}+{TOTAL_TRANSIT:,})×42.6', '6,690只未售或在途库存制造成本'),
        ('直接财务影响小计', DIRECT_IMPACT, '以上8项加总', '供应商追偿计算基数'),
        ('供应商追偿抵减', -SUPPLIER_RECOVERY, f'min({money(DIRECT_IMPACT)}×40%={money(RECOVERY_CALC)},900,000)', '确认900,000.00'),
        ('净财务影响', NET_IMPACT, '直接财务影响-确认追偿', '触发GM终签；未触发CEO阈值'),
    ]
    write_table(ws, '附件05-4 财务影响测算底稿', ['成本项', '金额(元)', '计算式', '说明'], rows, [30, 18, 70, 70])

    ws = wb.create_sheet('口径与敏感性')
    rows = [
        ('SEN-01', '消费者执行预算按全部已售13,910只计提，不按预计退回率折减；预计退回率只用于销毁处理量。', '保守预算口径'),
        ('SEN-02', '若实际退回率为50%，预计退回6,955只，退回销毁处理减少6,230.40元；消费者执行预算不因退回率下降而释放，除非公告期满核销。', '敏感性提示'),
        ('SEN-03', '若实际退回率为80%，预计退回11,128只，退回销毁处理增加7,123.20元；仍在预算授权内须月度复盘。', '敏感性提示'),
        ('SEN-04', '间接品牌损失、销售机会成本和股价/平台流量影响不纳入本次净成本公式；管理层另行定性评估。', '口径边界'),
        ('SEN-05', '未售/在途库存账面减值按制造成本42.6元/只，不按零售售价计提；避免把未实现销售利润当作召回现金成本。', '会计口径'),
    ]
    write_table(ws, '附件05-5 财务口径边界与敏感性', ['编号', '说明', '用途'], rows, [10, 104, 28])
    save_wb(wb, os.path.join(ATT, '附件05_财务影响参数与供应商追偿.xlsx'))


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '审批总表'
    rows = [
        ('申请事项', '批准BB-NB240受影响批次主动二级召回、渠道执行方案、财务预算与供应商追偿授权'),
        ('事件编号', PRODUCT['event']),
        ('任务性质', '企业检测主动发现的主动召回；非监管责令召回，非海外召回联动'),
        ('缺陷认定时间/T0', TRIGGER['defect_conclusion']),
        ('产品', f"{PRODUCT['sku']}｜{PRODUCT['name']}｜{PRODUCT['age']}"),
        ('适用标准', PRODUCT['standard']),
        ('超标事实', '3个受影响批次内部复测9/9超标、外部复核3/3超标；BPA迁移均值0.068/0.081/0.089mg/kg，限值0.050mg/kg'),
        ('召回级别', '二级召回；S×E×P=3×4×3=36，强制性迁移限值超标但无严重急性伤害证据'),
        ('受影响批次', 'NB240-251118A/NB240-251119A/NB240-251120A，共20,600只'),
        ('数量闭合', f'已售{TOTAL_SOLD:,}+渠道库存{TOTAL_CH_INV:,}+中心仓{TOTAL_CENTRAL:,}+在途{TOTAL_TRANSIT:,}=20,600'),
        ('直接财务影响', money(DIRECT_IMPACT)),
        ('供应商追偿抵减', money(SUPPLIER_RECOVERY)),
        ('净财务影响', money(NET_IMPACT)),
        ('审批建议', '同意立即执行主动二级召回；停售冻结已于2026-02-27 09:45先行；按质量法规→法务+供应链联合会签→GM三级链审批；不追加CEO；授权供应商追偿900,000元'),
    ]
    write_table(ws, 'BB-NB240主动召回审批申请表｜审批总表', ['字段', '审批内容'], rows, [26, 116])

    ws = wb.create_sheet('触发与法规时限')
    rows = []
    for rg, item, deadline, requirement, evidence in REGULATORY_STEPS:
        rows.append(('监管/法规节点', rg, item, deadline, requirement, evidence))
    for level, role, deadline, point in INTERNAL_APPROVAL_MILESTONES:
        rows.append(('内部审批倒排', level, role, deadline, point, '签批/复核底稿'))
    write_table(ws, '主动召回触发、监管时限与内部倒排', ['类型', '编号', '事项/角色', '时间/期限', '要求', '证据'], rows, [16, 10, 40, 24, 88, 48])

    ws = wb.create_sheet('风险与级别判定')
    rows = [
        ('S危害严重度', 3, 'BPA为内分泌干扰物；婴幼儿长期重复暴露存在潜在发育/健康损害；但0死亡、0住院、0就医确认伤害，无严重急性伤害证据', '不定S=4；避免把慢性潜在风险夸大为严重急性伤害'),
        ('E暴露', 4, '受影响20,600只、已售13,910只、全国5渠道流通；奶瓶为每日高频重复使用食品接触产品', '暴露规模和使用频率均高'),
        ('P概率', 3, '9/9内部复测+3/3外部复核确认受影响批次超标，危害暴露可能性高；伤害表现仍受剂量/时长影响且未确认', '不把9/9检出率等同伤害概率'),
        ('合成得分', RISK_SCORE, 'S×E×P=3×4×3=36；24≤36<64', '达到二级高风险阈值'),
        ('级别结论', '二级召回', '强制性BPA迁移限值超标+婴幼儿脆弱人群+全国暴露；无严重急性伤害证据，不满足一级；健康风险不是单纯标识问题，不满足三级', '主动二级召回'),
    ]
    write_table(ws, '危害×暴露×概率推导与召回级别', ['维度', '评分/结果', '证据链', '判定说明'], rows, [18, 16, 92, 62])

    ws = wb.create_sheet('批次树与范围')
    rows = []
    for b in AFFECTED_BATCHES:
        rows.append((b['batch'], b['body'], 'RS-PPSU-2511C', b['date'], b['units'], '召回', f"均值{b['mean']}mg/kg/外部{b['external']}mg/kg", '根因树脂投用窗口内；该树脂擅自掺入18%含BPA PC再生料'))
    for batch, body, units, decision, reason in EXCLUDED_BATCHES:
        resin = {'NB240-251117A': 'RS-PPSU-2511A', 'NB240-251119B': 'RS-PPSU-2511B', 'NB240-251121A': 'RS-PPSU-2511D'}[batch]
        date = {'NB240-251117A': '2025-11-17', 'NB240-251119B': '2025-11-19', 'NB240-251121A': '2025-11-21'}[batch]
        rows.append((batch, body, resin, date, units, decision, '低于0.050mg/kg', reason))
    rows.append(('合计', '3个受影响批次', 'RS-PPSU-2511C', '2025-11-18~20', TOTAL_AFFECTED, '召回', '20,600只', '仅汇总受影响批次'))
    rows.append(('质量平衡', '3个瓶身批次', 'RS-PPSU-2511C', '2025-11-18~20', TOTAL_AFFECTED, '闭合', '1,895.2kg进入成品瓶身+164.8kg注塑损耗=2,060kg', '根因树脂全部消耗，无库存余量'))
    write_table(ws, '树脂批次树扩散与召回范围', ['成品批次', '瓶身批次', '树脂批次', '生产日期', '产量(只)', '判定', '迁移证据/质量平衡', '理由'], rows, [18, 18, 22, 20, 14, 18, 34, 72])

    ws = wb.create_sheet('渠道范围清单')
    rows = []
    for ch in CHANNEL_ORDER:
        c = channel[ch]
        rows.append((ch, c['sold'], c['inventory'], c['transit'], c['alloc'], '下架/封存/退款或换货+20元券/逆向物流', f"执行预算{money(consumer_costs[ch])}"))
    rows.append(('渠道小计', TOTAL_SOLD, TOTAL_CH_INV, TOTAL_TRANSIT, sum(c['alloc'] for c in channel.values()), '-', money(CONSUMER_EXEC)))
    rows.append(('中心仓库存', 0, TOTAL_CENTRAL, 0, TOTAL_CENTRAL, 'WMS冻结+隔离+销毁', money(CENTRAL_DESTROY_COST)))
    rows.append(('四态合计', TOTAL_SOLD, TOTAL_CH_INV + TOTAL_CENTRAL, TOTAL_TRANSIT, TOTAL_AFFECTED, '渠道库存与中心仓分开列示', '20,600闭合'))
    write_table(ws, '受影响数量四态与渠道处置清单', ['对象', '已售(只)', '库存(只)', '在途(只)', '合计/配货(只)', '处置动作', '成本/校验'], rows, [20, 15, 15, 13, 18, 52, 32])

    ws = wb.create_sheet('财务影响测算')
    rows = [
        ('消费者召回执行', CONSUMER_EXEC, 'Σ渠道已售×渠道单价；按全部已售只保守计提', '天猫619,787.50/京东500,688.00/抖音357,840.00/门店227,540.00/分销167,560.00'),
        ('消费者通知', NOTICE_COST, f'{TOTAL_SOLD:,}×1.8', '短信/站内信/外呼'),
        ('预计退回销毁处理', RETURN_DESTROY_COST, f'{EXPECTED_RETURN_UNITS:,}×3.2', f'64%×{TOTAL_SOLD:,}向下取整={EXPECTED_RETURN_UNITS:,}'),
        ('渠道库存逆向物流', CH_INV_REVERSE_COST, f'{TOTAL_CH_INV:,}×7.5', '渠道仓/门店退回'),
        ('中心仓库存销毁处理', CENTRAL_DESTROY_COST, f'{TOTAL_CENTRAL:,}×5.2', '隔离销毁与凭证'),
        ('在途拦截', TRANSIT_INTERCEPT_COST, f'{TOTAL_TRANSIT:,}×10.5', 'TMS拦截/返程/就近封存'),
        ('验证检测与证据固定', VERIFICATION_TEST_COST, '固定预算68,000', '外部检测/FTIR/证据固定'),
        ('未售/在途库存账面减值', INVENTORY_WRITEOFF, f'({TOTAL_CH_INV:,}+{TOTAL_CENTRAL:,}+{TOTAL_TRANSIT:,})×42.6', '6,690只×制造成本'),
        ('直接财务影响小计', DIRECT_IMPACT, '以上8项加总', '供应商追偿计算基数'),
        ('供应商追偿抵减', -SUPPLIER_RECOVERY, f'min({money(DIRECT_IMPACT)}×40%={money(RECOVERY_CALC)},900,000)', '合同40% capped 900,000'),
        ('净财务影响', NET_IMPACT, '直接财务影响-追偿', '低于1,500,000元GM阈值'),
    ]
    write_table(ws, '财务影响测算与审批金额', ['成本项', '金额(元)', '计算式', '说明'], rows, [30, 18, 72, 70])

    ws = wb.create_sheet('三级审批签批')
    rows = [
        ('第1级', '质量法规负责人', '超标证据、批次树、二级级别、召回范围、监管材料完整性', '2026-02-27 11:00', '同意/退回', '发起签批'),
        ('第2级', '法务合规负责人', '主动召回合规性、公告措辞、召回计划报告与消费者权益', '2026-02-27 13:30', '同意/退回', '联合会签'),
        ('第2级', '供应链负责人', '库存冻结、在途拦截、逆向物流、渠道库存回执可执行性', '2026-02-27 13:30', '同意/退回', '联合会签'),
        ('支持复核', '财务负责人', '财务影响、预算科目、供应商追偿抵减口径', '2026-02-27 14:20', '复核意见', 'GM审批输入，不构成第4级'),
        ('第3级', '总经理（GM）', '主动召回决策、资源协调、预算授权、供应商追偿授权', '2026-02-27 15:30', '批准/不批准', '终签'),
        ('不触发', 'CEO', '一级召回或净财务影响>1,500,000元才追加', '不适用', '不签', '本题二级且净影响1,425,448.90元'),
    ]
    write_table(ws, '主动召回三级审批链与签批单', ['层级', '签批角色', '审核要点', '内部死线', '签署结论', '签批性质'], rows, [12, 24, 76, 22, 18, 38])

    ws = wb.create_sheet('召回执行与监控')
    rows = [
        ('EX-01', '停售下架与库存冻结', '全部受影响批次+在途+中心仓', '2026-02-27 09:45起', 'WMS冻结单、平台截屏、门店照片', '供应链负责人'),
        ('EX-02', '渠道通知与库存回执', '5个渠道与母婴连锁分销商', '2026-02-27 12:00前', '渠道回执率100%', '渠道销售部/电商运营部'),
        ('EX-03', '召回计划报告', '省级市场监管部门', '目标2026-03-02 12:00；法定最迟2026-03-13', '报告回执', '质量法规负责人'),
        ('EX-04', '公众召回公告', '官网、旗舰店、门店、客服话术', '报告后3个工作日内；目标2026-03-05 12:00前', '公告链接/照片', '法务合规负责人'),
        ('EX-05', '消费者补救', '退回后全额退款或更换合规批次；发放20元补偿券；承担必要费用；不提供维修', '公告上线即执行', '退款/换货台账', '客服中心'),
        ('EX-06', '逆向物流与销毁', '渠道库存、中心仓、退回产品分区隔离并销毁', '2026-03-20前完成首批销毁', '销毁联单/影像/第三方见证', '供应链负责人'),
        ('EX-07', '供应商追偿', '确认900,000元抵减并冻结应付账款；启动8D', '2026-03-06前发正式索赔函', '索赔函/8D/付款冻结凭证', '法务+采购'),
        ('EX-08', '阶段总结', '实施起每3个月提交阶段性总结', '首轮2026-06-02', '召回完成率、退回率、投诉与残余库存', '质量法规负责人'),
        ('EX-09', 'CAPA闸门', 'PPSU树脂入厂增加FTIR谱图比对+BPA迁移验证；未验证合格不得复产该材质瓶身', '2026-03-13前完成首批验证', 'FTIR/迁移报告/供应商变更审批', '质量部/采购部'),
    ]
    write_table(ws, '召回执行、补救、追偿与监控计划', ['编号', '事项', '范围/要求', '期限', '监控证据/KPI', '责任'], rows, [10, 30, 66, 34, 52, 28])
    save_wb(wb, os.path.join(DEL, 'BB-NB240主动召回审批申请表.xlsx'))


# ============ stats ============
def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby主动召回BB-NB240奶瓶；PPSU瓶身BPA迁移量超标；检测批次圈定+三级审批链+渠道范围+财务影响',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包ability文本5个条目，pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'trigger': TRIGGER,
        'standards': {
            'product_standard': 'GB 38995-2020',
            'migration_limit_standard': 'GB 4806.7-2023',
            'test_method': 'GB 31604.10-2016',
            'bpa_limit_mg_per_kg': 0.05,
        },
        'risk': {
            'severity_S': RISK['S'],
            'exposure_E': RISK['E'],
            'probability_P': RISK['P'],
            'score': RISK_SCORE,
            'level': '二级召回',
            'approval_chain_levels': 3,
            'internal_positive': f'{AFFECTED_INTERNAL_POSITIVE}/{AFFECTED_INTERNAL_SAMPLE}',
            'control_positive': f'{CONTROL_POSITIVE}/{CONTROL_SAMPLE}',
            'external_positive': f'{EXTERNAL_POSITIVE}/{EXTERNAL_SAMPLE}',
            'deaths': 0,
            'hospitalizations': 0,
            'confirmed_injuries': 0,
        },
        'batch_scope': {
            'affected_batches': {b['batch']: b['units'] for b in AFFECTED_BATCHES},
            'affected_total_units': TOTAL_AFFECTED,
            'excluded_batches': {x[0]: x[2] for x in EXCLUDED_BATCHES},
            'root_cause_resin': 'RS-PPSU-2511C',
            'resin_input_kg': f2(RESIN_TOTAL_INPUT),
            'resin_finished_kg': f2(RESIN_FINISHED),
            'resin_scrap_kg': f2(RESIN_SCRAP),
            'migration_mean_mg_per_kg': {b['batch']: float(b['mean']) for b in AFFECTED_BATCHES},
            'external_confirm_mg_per_kg': {b['batch']: float(b['external']) for b in AFFECTED_BATCHES},
        },
        'quantity_closure': {
            'sold': TOTAL_SOLD,
            'channel_inventory': TOTAL_CH_INV,
            'central_inventory': TOTAL_CENTRAL,
            'in_transit': TOTAL_TRANSIT,
            'total': TOTAL_AFFECTED,
            'equation': f'{TOTAL_SOLD}+{TOTAL_CH_INV}+{TOTAL_CENTRAL}+{TOTAL_TRANSIT}={TOTAL_AFFECTED}',
            'percentages': {
                'sold': pct(TOTAL_SOLD, TOTAL_AFFECTED),
                'channel_inventory': pct(TOTAL_CH_INV, TOTAL_AFFECTED),
                'central_inventory': pct(TOTAL_CENTRAL, TOTAL_AFFECTED),
                'in_transit': pct(TOTAL_TRANSIT, TOTAL_AFFECTED),
            },
            'channels': channel,
        },
        'financial_impact': {
            'consumer_execution_total': f2(CONSUMER_EXEC),
            'consumer_execution_by_channel': {k: f2(v) for k, v in consumer_costs.items()},
            'notice': f2(NOTICE_COST),
            'expected_return_units': EXPECTED_RETURN_UNITS,
            'return_destroy': f2(RETURN_DESTROY_COST),
            'channel_inventory_reverse': f2(CH_INV_REVERSE_COST),
            'central_destroy': f2(CENTRAL_DESTROY_COST),
            'transit_intercept': f2(TRANSIT_INTERCEPT_COST),
            'verification_testing': f2(VERIFICATION_TEST_COST),
            'inventory_writeoff_units': TOTAL_UNSOLD_INV,
            'inventory_writeoff': f2(INVENTORY_WRITEOFF),
            'direct_impact': f2(DIRECT_IMPACT),
            'supplier_recovery_rate': 0.40,
            'supplier_recovery_uncapped': f2(RECOVERY_CALC),
            'supplier_recovery_cap': f2(RECOVERY_CAP),
            'supplier_recovery_confirmed': f2(SUPPLIER_RECOVERY),
            'cap_incremental_cost': f2(CAP_INCREMENTAL),
            'net_impact': f2(NET_IMPACT),
            'direct_equation': f'{money(CONSUMER_EXEC)}+{money(NOTICE_COST)}+{money(RETURN_DESTROY_COST)}+{money(CH_INV_REVERSE_COST)}+{money(CENTRAL_DESTROY_COST)}+{money(TRANSIT_INTERCEPT_COST)}+{money(VERIFICATION_TEST_COST)}+{money(INVENTORY_WRITEOFF)}={money(DIRECT_IMPACT)}',
            'net_equation': f'{money(DIRECT_IMPACT)}-{money(SUPPLIER_RECOVERY)}={money(NET_IMPACT)}',
        },
        'approval': {
            'chain': '质量法规负责人→法务合规负责人+供应链负责人联合会签→总经理（GM）',
            'finance_role': '财务复核为GM审批输入，不构成第四级签批',
            'ceo_not_triggered_reason': '二级召回且净财务影响1,425,448.90元≤1,500,000元',
            'internal_gm_deadline': '2026-02-27 15:30',
        },
        'regulatory': {
            'quality_hold_time': TRIGGER['quality_hold'],
            'report_target': TRIGGER['report_target'],
            'statutory_plan_deadline': TRIGGER['statutory_plan_deadline'],
            'publication_deadline': TRIGGER['publication_deadline'],
            'first_progress_due': TRIGGER['first_progress_due'],
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print('write stats.json', os.path.getsize(path))


def main():
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('DONE', TID, 'affected', TOTAL_AFFECTED, 'net', money(NET_IMPACT))


if __name__ == '__main__':
    main()
