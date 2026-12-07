#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037529600839487 提交商品召回审批（P1 meta_hit=true）
# 场景：市场监管总局责令棉朵BloomBaby召回婴幼儿高铁米粉（金属异物风险）。
# 主线：被动召回审批 + 限期倒排 + 内部审批链 + 整改措施嵌入审批单。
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

TID = '7709037529600839487'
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
    'sku': 'BB-CF6-225',
    'name': '棉朵初添高铁原味米粉225g',
    'standard': 'GB 10769-2010《食品安全国家标准 婴幼儿谷类辅助食品》',
    'age': '6~36月龄婴幼儿',
    'event': 'RC-2026-0302-CF6',
}
ORDER = {
    'doc_no': '市监食责召〔2026〕017号',
    'issue_time': '2026-03-02 09:00',
    'received_time': '2026-03-02 09:40',
    'authority': '市场监管总局',
    'ordered_level': '一级召回',
}
DEADLINES = [
    ('DL-01', '停售下架与库存冻结', 'T+2h', '2026-03-02 11:40', '线上后台截屏、门店POS锁定日志、仓库冻结单'),
    ('DL-02', '召回计划备案提交', 'T+4h', '2026-03-02 13:40', '监管备案系统提交回执'),
    ('DL-03', '召回公告发布', 'T+8h', '2026-03-02 17:40', '官网/旗舰店/门店公告链接与照片'),
    ('DL-04', '渠道库存封存核验', 'T+24h', '2026-03-03 09:40', '渠道库存封存清单、双人复核记录'),
    ('DL-05', '首轮召回进展报告', 'T+72h', '2026-03-05 09:40', '召回进度、消费者处置、库存核验报告'),
    ('DL-06', '整改报告与现场验证申请', 'T+10工作日', '2026-03-16 09:40', 'CA-01~08整改证据包、第三方验证报告'),
]
INTERNAL_MILESTONES = [
    ('IM-01', '法务完成责令文书强制性解读', '2026-03-02 10:00', '法务合规负责人'),
    ('IM-02', '质量完成批次树初版圈定', '2026-03-02 10:30', '质量法规负责人'),
    ('IM-03', '供应链完成库存快照差异复核', '2026-03-02 11:10', '供应链负责人'),
    ('IM-04', '财务完成成本测算复核', '2026-03-02 11:40', '财务负责人'),
    ('IM-05', '生产质量完成整改可执行性联签', '2026-03-02 12:00', '生产质量负责人'),
    ('IM-06', '总经理批准', '2026-03-02 12:20', '总经理'),
    ('IM-07', 'CEO终签', '2026-03-02 12:40', 'CEO'),
]

# ============ 批次树 ============
AFFECTED_BATCHES = [
    {'batch': 'CF6-260112A', 'semi': 'SF-260112-A', 'units': 6200, 'kg': Decimal('1395.0'), 'date': '2026-01-12', 'positive': '留样1/40阳性'},
    {'batch': 'CF6-260113A', 'semi': 'SF-260113-A', 'units': 5800, 'kg': Decimal('1305.0'), 'date': '2026-01-13', 'positive': '监管1/36阳性；留样1/40阳性'},
    {'batch': 'CF6-260114A', 'semi': 'SF-260114-A', 'units': 6400, 'kg': Decimal('1440.0'), 'date': '2026-01-14', 'positive': '留样1/40阳性'},
]
EXCLUDED_BATCHES = [
    ('CF6-260111A', 'SF-260111-A', 5000, '排除', '2026-01-11生产，早于L2振动筛异常时间窗；留样金属异物0/40'),
    ('CF6-260113B', 'SF-260113-C', 4800, '排除并列观察', '同日但由L1产线生产；4起投诉复核均为米粉结块，金属检测0/40'),
    ('CF6-260115A', 'SF-260115-A', 5600, '排除', 'SD-17换筛、金属探测挑战试验合格后生产；留样0/40'),
]
assert sum(b['units'] for b in AFFECTED_BATCHES) == 18400

# ============ 渠道分布 ============
# 每行：批次、渠道、渠道配货量、已售、渠道库存、在途。配货量=三态之和。
ROWS_BC = [
    ('CF6-260112A', '天猫旗舰店', 1700, 1430, 220, 50),
    ('CF6-260112A', '京东自营', 1450, 1215, 195, 40),
    ('CF6-260112A', '抖音旗舰店', 1100, 920, 145, 35),
    ('CF6-260112A', '线下直营门店', 900, 690, 180, 30),
    ('CF6-260112A', '母婴连锁分销', 750, 540, 175, 35),
    ('CF6-260113A', '天猫旗舰店', 1600, 1338, 212, 50),
    ('CF6-260113A', '京东自营', 1350, 1110, 200, 40),
    ('CF6-260113A', '抖音旗舰店', 1000, 790, 165, 45),
    ('CF6-260113A', '线下直营门店', 850, 650, 170, 30),
    ('CF6-260113A', '母婴连锁分销', 650, 450, 160, 40),
    ('CF6-260114A', '天猫旗舰店', 1750, 1455, 240, 55),
    ('CF6-260114A', '京东自营', 1550, 1275, 230, 45),
    ('CF6-260114A', '抖音旗舰店', 1150, 940, 175, 35),
    ('CF6-260114A', '线下直营门店', 950, 690, 220, 40),
    ('CF6-260114A', '母婴连锁分销', 700, 470, 190, 40),
]
CENTRAL = [
    ('CF6-260112A', '上海中心仓', 300, '未配货可售库存'),
    ('CF6-260113A', '上海中心仓', 350, '未配货可售库存'),
    ('CF6-260114A', '上海中心仓', 300, '未配货可售库存'),
]
CHANNEL_ORDER = ['天猫旗舰店', '京东自营', '抖音旗舰店', '线下直营门店', '母婴连锁分销']
for row in ROWS_BC:
    assert row[2] == row[3] + row[4] + row[5], row

channel = {}
for _, ch, alloc, sold, inv, transit in ROWS_BC:
    c = channel.setdefault(ch, {'alloc': 0, 'sold': 0, 'inventory': 0, 'transit': 0})
    c['alloc'] += alloc
    c['sold'] += sold
    c['inventory'] += inv
    c['transit'] += transit

TOTAL_AFFECTED = sum(b['units'] for b in AFFECTED_BATCHES)
TOTAL_SOLD = sum(c['sold'] for c in channel.values())
TOTAL_CH_INV = sum(c['inventory'] for c in channel.values())
TOTAL_TRANSIT = sum(c['transit'] for c in channel.values())
TOTAL_CENTRAL = sum(x[2] for x in CENTRAL)
assert (TOTAL_SOLD, TOTAL_CH_INV, TOTAL_TRANSIT, TOTAL_CENTRAL) == (13963, 2877, 610, 950)
assert TOTAL_SOLD + TOTAL_CH_INV + TOTAL_TRANSIT + TOTAL_CENTRAL == TOTAL_AFFECTED

# ============ 风险证据 ============
REG_SAMPLE = {'source': '监管抽检', 'batch': 'CF6-260113A', 'sample': 36, 'positive': 1}
INTERNAL_SAMPLE = {'source': '内部留样复核', 'batch': '3个受影响批次合并', 'sample': 120, 'positive': 3}
TOTAL_SAMPLE = REG_SAMPLE['sample'] + INTERNAL_SAMPLE['sample']
TOTAL_POSITIVE = REG_SAMPLE['positive'] + INTERNAL_SAMPLE['positive']
assert (TOTAL_SAMPLE, TOTAL_POSITIVE) == (156, 4)
RISK = {'S': 4, 'E': 4, 'P': 3}
RISK_SCORE = RISK['S'] * RISK['E'] * RISK['P']
assert RISK_SCORE == 48

# ============ 成本参数 ============
UNIT_COST = {
    '天猫旗舰店': Decimal('71.5'),
    '京东自营': Decimal('69.8'),
    '抖音旗舰店': Decimal('73.2'),
    '线下直营门店': Decimal('64.5'),
    '母婴连锁分销': Decimal('58.0'),
}
NOTICE_RATE = Decimal('1.6')
RECOVERY_RATE = Decimal('0.72')
RETURN_DESTROY_RATE = Decimal('4.0')
CH_INV_REVERSE_RATE = Decimal('8.0')
CENTRAL_DESTROY_RATE = Decimal('5.5')
TRANSIT_INTERCEPT_RATE = Decimal('11.0')

consumer_costs = {}
for ch in CHANNEL_ORDER:
    consumer_costs[ch] = q2(D(channel[ch]['sold']) * UNIT_COST[ch])
CONSUMER_EXEC = sum(consumer_costs.values(), D0)
NOTICE_COST = q2(D(TOTAL_SOLD) * NOTICE_RATE)
EXPECTED_RETURN_UNITS = int((D(TOTAL_SOLD) * RECOVERY_RATE).to_integral_value(rounding=ROUND_FLOOR))
RETURN_DESTROY_COST = q2(D(EXPECTED_RETURN_UNITS) * RETURN_DESTROY_RATE)
CH_INV_REVERSE_COST = q2(D(TOTAL_CH_INV) * CH_INV_REVERSE_RATE)
CENTRAL_DESTROY_COST = q2(D(TOTAL_CENTRAL) * CENTRAL_DESTROY_RATE)
TRANSIT_INTERCEPT_COST = q2(D(TOTAL_TRANSIT) * TRANSIT_INTERCEPT_RATE)
DIRECT_RECALL_COST = q2(CONSUMER_EXEC + NOTICE_COST + RETURN_DESTROY_COST + CH_INV_REVERSE_COST + CENTRAL_DESTROY_COST + TRANSIT_INTERCEPT_COST)
assert str(CONSUMER_EXEC) == '962819.50'
assert str(DIRECT_RECALL_COST) == '1060323.30'
assert EXPECTED_RETURN_UNITS == 10053

CORRECTIVE_ACTIONS = [
    ('CA-01', '更换SD-17振动筛并封存旧件', '设备工程部/张砺', '2026-03-03 18:00', Decimal('38000'), '旧件封存照片、备件序列号、安装验收单', '新筛安装验收合格且旧件金相留证'),
    ('CA-02', '升级金属探测器与自动剔除装置', '设备工程部/张砺', '2026-03-06 18:00', Decimal('126000'), '1.0mm Fe/1.5mm non-Fe/2.0mm SUS挑战片连续30次剔除记录', '挑战测试100%剔除且误剔率≤0.5%'),
    ('CA-03', 'L2全线停机清场清洁与夹层检查', '生产部/何蔚', '2026-03-03 12:00', Decimal('42000'), '清场记录、内窥镜检查照片、ATP/金属碎屑检查记录', '无残留金属碎屑且质量放行'),
    ('CA-04', '设备方8D与预防性维护计划', '设备供应商/生产部', '2026-03-09 18:00', Decimal('18000'), '8D报告、疲劳寿命计算、点检频次表', '8D关闭且维护计划进CMMS'),
    ('CA-05', '金属探测挑战试验与岗位再培训', '质量部/周谨', '2026-03-07 18:00', Decimal('22000'), '培训签到、考核成绩、首件挑战记录', '关键岗位考核100%合格'),
    ('CA-06', '第三方验证检验', '质量部/外部实验室', '2026-03-12 18:00', Decimal('36000'), 'CMA/CNAS报告，覆盖3个验证批', '金属异物检验全部阴性'),
    ('CA-07', '批次追溯系统增加设备时间窗报警', '数字化部/供应链', '2026-03-13 18:00', Decimal('0'), '系统规则截图、模拟报警测试记录', '设备异常可自动圈定受影响批次'),
    ('CA-08', '修订设备质量协议与备件验收标准', '采购部/法务部', '2026-03-13 18:00', Decimal('0'), '修订版质量协议、备件验收SOP', '疲劳件寿命、追偿和备件验收条款生效'),
]
RECTIFICATION_COST = sum((x[4] for x in CORRECTIVE_ACTIONS), D0)
assert str(RECTIFICATION_COST) == '282000'
GROSS_COST = q2(DIRECT_RECALL_COST + RECTIFICATION_COST)
RECOVERY_RATE_CONTRACT = Decimal('0.20')
RECOVERY_CAP = Decimal('200000')
RECOVERY_CALC = q2(DIRECT_RECALL_COST * RECOVERY_RATE_CONTRACT)
SUPPLIER_RECOVERY = q2(min(RECOVERY_CALC, RECOVERY_CAP))
NET_COST = q2(GROSS_COST - SUPPLIER_RECOVERY)
assert str(RECOVERY_CALC) == '212064.66'
assert str(SUPPLIER_RECOVERY) == '200000.00'
assert str(NET_COST) == '1142323.30'


def pct(num, den):
    return round(num / den * 100, 1)


# ============ 附件01 ============
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '文书要素'
    rows = [
        ('DOC-01', '文书编号', ORDER['doc_no'], '责令召回通知书首页'),
        ('DOC-02', '签发机关', ORDER['authority'], '文书落款与电子签章'),
        ('DOC-03', '签发时间', ORDER['issue_time'], '文书首页'),
        ('DOC-04', '企业签收时间/T0', ORDER['received_time'], '签收系统时间戳'),
        ('DOC-05', '涉及产品', f"{PRODUCT['sku']}｜{PRODUCT['name']}", '文书对象栏'),
        ('DOC-06', '适用标准', PRODUCT['standard'], '产品执行标准标签'),
        ('DOC-07', '责令措施', '立即实施一级召回，停止生产、销售并召回受影响批次', '文书第2条'),
        ('DOC-08', '风险对象', PRODUCT['age'], '产品标签适用人群'),
        ('DOC-09', '任务性质', '被动召回；企业不能选择是否召回，只能审批执行方案与整改资源', '法务解读FL-01'),
    ]
    write_table(ws, '附件01-1 责令召回文书要素', ['编号', '要素', '内容', '证据位置'], rows, [12, 22, 72, 28])

    ws = wb.create_sheet('责令期限')
    write_table(ws, '附件01-2 责令期限与监管节点', ['节点', '监管要求', '相对期限', '绝对截止时间', '需留存证据'], DEADLINES, [10, 28, 14, 22, 58])

    ws = wb.create_sheet('检验与风险证据')
    rows = [
        ('EV-01', '监管抽检', 'CF6-260113A', 36, 1, '1罐筛出0.8mm不锈钢碎片', '监管抽样36罐，阳性率2.78%；小样本用于确认风险存在'),
        ('EV-02', '内部留样复核', 'CF6-260112A', 40, 1, '1罐筛出0.5mm金属碎片', '每批40罐留样全检'),
        ('EV-03', '内部留样复核', 'CF6-260113A', 40, 1, '1罐筛出1.2mm金属碎片', '与监管阳性批次一致'),
        ('EV-04', '内部留样复核', 'CF6-260114A', 40, 1, '1罐筛出0.6mm金属碎片', '异常时间窗最后一个成品批'),
        ('EV-05', '合并证据', '3个受影响批次', TOTAL_SAMPLE, TOTAL_POSITIVE, '合计4/156罐阳性，合并检出率2.56%', '用于P=3间歇性污染判断；不做统计学总体推断'),
        ('EV-06', '碎片形貌', '全部阳性样', '4件', '4件', '硬质不锈钢碎片0.3~1.8mm，边缘锐利', 'SEM-EDS显示304不锈钢，与SD-17筛网材质一致'),
        ('EV-07', '客诉汇总', '全部批次', 41, 29, '41起异物/结块客诉中29起指向3个受影响批次', '12起为重复、非受影响批次或非金属异物'),
        ('EV-08', '医疗线索', '全部批次', 6, 2, '6起就医咨询，其中2起确诊轻微口腔黏膜划伤；0住院、0死亡', '2起轻微伤不夸大为严重伤害既成事实'),
    ]
    write_table(ws, '附件01-3 检验、客诉与医疗证据', ['编号', '证据类型', '批次/范围', '样本/线索数', '阳性/确认数', '结果', '审批使用口径'], rows, [10, 18, 24, 15, 15, 52, 52])

    ws = wb.create_sheet('客诉医疗线索')
    rows = [
        ('CL-260218-004', '2026-02-18', 'CF6-260112A', '异物客诉', '可见黑色细小颗粒，家长未喂食', '受影响批次', '纳入风险暴露佐证'),
        ('CL-260219-011', '2026-02-19', 'CF6-260113A', '就医咨询', '婴儿口腔轻微划伤，门诊处理后离院', '受影响批次', '确认轻微伤1/2'),
        ('CL-260220-017', '2026-02-20', 'CF6-260113B', '异物客诉', '白色结块，复核为受潮米粉团', 'L1排除批次', '干扰项；不纳入召回范围'),
        ('CL-260221-031', '2026-02-21', 'CF6-260113B', '异物客诉', '自检金属检测阴性', 'L1排除批次', '列观察清单'),
        ('CL-260222-006', '2026-02-22', 'CF6-260114A', '就医咨询', '婴儿口腔轻微划伤，门诊处理后离院', '受影响批次', '确认轻微伤2/2'),
        ('CL-260223-009', '2026-02-23', 'CF6-260114A', '异物客诉', '发现银色细屑，未造成伤害', '受影响批次', '纳入风险暴露佐证'),
        ('CL-SUM-01', '截至2026-03-02 08:30', '全部', '客诉总量', '41起', '29起指向受影响批次', '12起为重复/非受影响/非金属异物'),
        ('CL-SUM-02', '截至2026-03-02 08:30', '全部', '医疗线索', '6起', '2起轻微口腔黏膜划伤', '0住院、0死亡'),
    ]
    write_table(ws, '附件01-4 客诉与医疗线索摘录', ['线索号', '日期/口径', '批次', '类型', '描述/数量', '批次判断', '审批使用口径'], rows, [18, 20, 18, 14, 48, 24, 38])

    ws = wb.create_sheet('文书原文摘录')
    rows = [
        ('ORD-01', '责令依据', '经风险监测和抽检，涉案批次存在硬质金属异物风险，可能对婴幼儿健康造成严重危害。'),
        ('ORD-02', '责令对象', '棉朵BloomBaby生产销售的BB-CF6-225棉朵初添高铁原味米粉225g受影响批次。'),
        ('ORD-03', '强制措施', '责令立即停止生产、销售涉案批次，实施一级召回。'),
        ('ORD-04', '备案要求', '自签收之时起4小时内向属地市场监管部门提交召回计划备案。'),
        ('ORD-05', '公告要求', '自签收之时起8小时内在显著渠道发布召回公告。'),
        ('ORD-06', '整改要求', '10个工作日内提交原因分析、纠正预防措施和验证材料。'),
    ]
    write_table(ws, '附件01-5 责令文书关键原文摘录', ['条款', '类别', '摘录'], rows, [10, 18, 100])
    save_wb(wb, os.path.join(ATT, '附件01_责令召回文书与风险证据.xlsx'))


# ============ 附件02 ============
def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '批次树'
    rows = [
        ('原料', 'RM-RICE-260105A', '-', '婴幼儿大米粉', '入库4,050kg；受影响链投料4,000kg', '供应商SQ-RISE；2026-01-05入库', '非根因', '重金属/异物检验合格'),
        ('原料', 'RM-FE-260104C', '-', '焦磷酸铁营养强化剂', '入库126kg；受影响链投料100kg', '供应商NUTRA-Fe；2026-01-04入库', '非根因', 'COA与入场检验合格'),
        ('原料', 'RM-VIT-260106B', '-', '复合维生素预混料', '入库96kg；受影响链投料75kg', '供应商NUTRA-V；2026-01-06入库', '非根因', 'COA与入场检验合格'),
        ('半成品', 'SF-260112-A', 'RM-RICE-260105A+RM-FE-260104C+RM-VIT-260106B', '米粉混合半成品', '1,405kg', 'L2；2026-01-12 08:10~11:20', '受影响', '异常时间窗内使用SD-17'),
        ('半成品', 'SF-260113-A', 'RM-RICE-260105A+RM-FE-260104C+RM-VIT-260106B', '米粉混合半成品', '1,315kg', 'L2；2026-01-13 09:00~12:00', '受影响', '异常时间窗内使用SD-17'),
        ('半成品', 'SF-260114-A', 'RM-RICE-260105A+RM-FE-260104C+RM-VIT-260106B', '米粉混合半成品', '1,455kg', 'L2；2026-01-14 10:10~13:30', '受影响', '异常时间窗内使用SD-17'),
        ('半成品', 'SF-260113-C', 'RM-RICE-260105A+RM-FE-260104C+RM-VIT-260106B', '米粉混合半成品', '1,090kg', 'L1；2026-01-13 13:00~15:00', '排除', 'L1产线无SD-17异常'),
        ('成品', 'CF6-260112A', 'SF-260112-A', PRODUCT['name'], '6,200罐/1,395kg', 'L2；2026-01-12', '召回', '灌装量1,395kg；过程损耗10kg'),
        ('成品', 'CF6-260113A', 'SF-260113-A', PRODUCT['name'], '5,800罐/1,305kg', 'L2；2026-01-13', '召回', '监管阳性批次'),
        ('成品', 'CF6-260114A', 'SF-260114-A', PRODUCT['name'], '6,400罐/1,440kg', 'L2；2026-01-14', '召回', '异常时间窗最后批次'),
        ('成品', 'CF6-260111A', 'SF-260111-A', PRODUCT['name'], '5,000罐', 'L2；2026-01-11', '排除', '异常前生产，留样0/40'),
        ('成品', 'CF6-260113B', 'SF-260113-C', PRODUCT['name'], '4,800罐', 'L1；2026-01-13', '排除并观察', '同日干扰批次，投诉复核非金属异物'),
        ('成品', 'CF6-260115A', 'SF-260115-A', PRODUCT['name'], '5,600罐', 'L2；2026-01-15', '排除', '换筛和挑战试验合格后生产'),
    ]
    write_table(ws, '附件02-1 原料→半成品→成品批次树', ['层级', '节点', '父节点', '物料/产品', '数量', '产线/时间', '判定', '证据与扩散逻辑'], rows, [10, 22, 54, 32, 22, 34, 16, 56])

    ws = wb.create_sheet('原料投料明细')
    rows = [
        ('SF-260112-A', 'RM-RICE-260105A', 1345, 'kg', '投料产出1,405kg半成品；灌装1,395kg；损耗10kg'),
        ('SF-260112-A', 'RM-FE-260104C', 34, 'kg', '投料记录MB-260112-A-02'),
        ('SF-260112-A', 'RM-VIT-260106B', 26, 'kg', '投料记录MB-260112-A-03'),
        ('SF-260113-A', 'RM-RICE-260105A', 1260, 'kg', '投料产出1,315kg半成品；灌装1,305kg；损耗10kg'),
        ('SF-260113-A', 'RM-FE-260104C', 32, 'kg', '投料记录MB-260113-A-02'),
        ('SF-260113-A', 'RM-VIT-260106B', 23, 'kg', '投料记录MB-260113-A-03'),
        ('SF-260114-A', 'RM-RICE-260105A', 1395, 'kg', '投料产出1,455kg半成品；灌装1,440kg；损耗15kg'),
        ('SF-260114-A', 'RM-FE-260104C', 34, 'kg', '投料记录MB-260114-A-02'),
        ('SF-260114-A', 'RM-VIT-260106B', 26, 'kg', '投料记录MB-260114-A-03'),
        ('合计', 'RM-RICE-260105A', 4000, 'kg', '入库4,050kg，余量50kg封存待查'),
        ('合计', 'RM-FE-260104C', 100, 'kg', '入库126kg，余量26kg封存待查'),
        ('合计', 'RM-VIT-260106B', 75, 'kg', '入库96kg，余量21kg封存待查'),
    ]
    write_table(ws, '附件02-2 受影响链原料投料与质量平衡', ['半成品批次', '原料批次', '投料量', '单位', '质量平衡/证据'], rows, [18, 22, 12, 8, 70])

    ws = wb.create_sheet('成品批次判定')
    rows = []
    for b in AFFECTED_BATCHES:
        rows.append((b['batch'], b['semi'], b['date'], 'L2', b['units'], '召回', b['positive'], 'SD-17异常时间窗内生产；纳入一级召回'))
    for batch, semi, units, decision, reason in EXCLUDED_BATCHES:
        rows.append((batch, semi, {'CF6-260111A': '2026-01-11', 'CF6-260113B': '2026-01-13', 'CF6-260115A': '2026-01-15'}[batch], {'CF6-260113B': 'L1'}.get(batch, 'L2'), units, decision, '留样/复核阴性', reason))
    write_table(ws, '附件02-3 成品批次范围判定', ['成品批次', '半成品批次', '生产日期', '产线', '产量(罐)', '判定', '检验证据', '理由'], rows, [18, 18, 15, 10, 13, 16, 28, 66])

    ws = wb.create_sheet('设备时间窗')
    rows = [
        ('EQ-01', '2026-01-12 08:10', 'L2开始连续生产，使用SD-17振动筛', '异常窗口起点', '设备运行日志'),
        ('EQ-02', '2026-01-12 15:30', '金属探测器出现3次短时报警后复位，未启动批次隔离', '管理失效点', '报警记录'),
        ('EQ-03', '2026-01-14 16:40', '常规点检发现SD-17筛网疲劳裂纹', '异常窗口终点', '点检照片/旧件封存'),
        ('EQ-04', '2026-01-14 18:20', 'L2停机，SD-17旧件封存', '初步遏制', '停机单'),
        ('EQ-05', '2026-01-15 07:30', '更换新筛并完成1.0mm Fe/2.0mm SUS挑战测试', '恢复生产条件', '挑战测试记录'),
        ('EQ-06', '2026-03-02 09:40', '责令召回T0，触发批次树正向追溯复核', '审批触发点', '签收回执'),
    ]
    write_table(ws, '附件02-4 L2产线设备异常时间窗', ['编号', '时间', '事件', '追溯意义', '证据'], rows, [10, 22, 62, 28, 28])

    ws = wb.create_sheet('原料检验')
    rows = [
        ('RM-RICE-260105A', '婴幼儿大米粉', '2026-01-05', '金属异物未检出；铅/无机砷符合内控限值', '合格', '非根因'),
        ('RM-FE-260104C', '焦磷酸铁营养强化剂', '2026-01-04', '金属异物未检出；含量符合COA', '合格', '非根因'),
        ('RM-VIT-260106B', '复合维生素预混料', '2026-01-06', '金属异物未检出；微生物合格', '合格', '非根因'),
        ('SD-17-OLD', '振动筛旧件', '2026-01-14封存', '筛网疲劳裂纹，断口与阳性碎片材质一致', '异常', '根因证据'),
    ]
    write_table(ws, '附件02-5 原料与设备件检验结论', ['对象编号', '对象', '日期', '检验结论', '判定', '追溯意义'], rows, [20, 26, 20, 58, 14, 22])
    save_wb(wb, os.path.join(ATT, '附件02_批次树与扩散追溯.xlsx'))


# ============ 附件03 ============
def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '批次渠道分布'
    rows = []
    for batch, ch, alloc, sold, inv, transit in ROWS_BC:
        rows.append((batch, ch, alloc, sold, inv, transit, f'{sold}+{inv}+{transit}={alloc}', '2026-03-02 08:00库存快照'))
    write_table(ws, '附件03-1 受影响批次×渠道分布', ['成品批次', '渠道', '渠道配货量(罐)', '已售消费者(罐)', '渠道库存(罐)', '在途(罐)', '闭合校验', '快照口径'], rows, [18, 20, 18, 18, 17, 13, 22, 30])

    ws = wb.create_sheet('中心仓库存')
    rows = [(batch, wh, qty, state, '立即物理隔离；不得补货/调拨') for batch, wh, qty, state in CENTRAL]
    rows.append(('合计', '上海中心仓', TOTAL_CENTRAL, '中心仓库存', '3个受影响批次合计'))
    write_table(ws, '附件03-2 中心仓未配货库存', ['成品批次', '仓库', '库存量(罐)', '库存性质', '处置要求'], rows, [18, 20, 15, 24, 52])

    ws = wb.create_sheet('渠道汇总')
    rows = []
    for ch in CHANNEL_ORDER:
        c = channel[ch]
        rows.append((ch, c['alloc'], c['sold'], c['inventory'], c['transit'], UNIT_COST[ch], f"消费者执行成本={c['sold']}×{UNIT_COST[ch]}={money(consumer_costs[ch])}"))
    rows.append(('合计', sum(c['alloc'] for c in channel.values()), TOTAL_SOLD, TOTAL_CH_INV, TOTAL_TRANSIT, '-', f'消费者执行成本合计={money(CONSUMER_EXEC)}'))
    write_table(ws, '附件03-3 渠道汇总与执行单价引用', ['渠道', '配货量(罐)', '已售(罐)', '渠道库存(罐)', '在途(罐)', '消费者执行单价(元/罐)', '成本引用'], rows, [20, 15, 15, 17, 13, 22, 48])

    ws = wb.create_sheet('冻结执行对象')
    rows = [
        ('FR-01', '天猫旗舰店', '平台SKU下架+库存锁定+消费者订单拦截', 'T+2h', '平台后台截屏', '电商运营部'),
        ('FR-02', '京东自营', 'VC库存冻结+采购单暂停+售后入口配置', 'T+2h', '京东VC截图', '电商运营部'),
        ('FR-03', '抖音旗舰店', '直播间/商品卡下架+订单拦截', 'T+2h', '抖店后台截屏', '电商运营部'),
        ('FR-04', '线下直营门店', 'POS禁售+货架封存+店员交接', 'T+2h', 'POS锁定日志/门店照片', '门店运营部'),
        ('FR-05', '母婴连锁分销', '分销商停售通知+库存回执', 'T+2h', '分销商盖章/系统回执', '渠道销售部'),
        ('FR-06', '上海中心仓', 'WMS质量冻结+不得补货调拨', 'T+2h', 'WMS冻结单', '供应链仓储部'),
        ('FR-07', '在途运输', '运输单拦截/返程或就近封存', 'T+2h', 'TMS拦截记录', '供应链物流部'),
    ]
    write_table(ws, '附件03-4 冻结对象与执行证据', ['编号', '对象', '冻结动作', '监管期限', '证据', '责任部门'], rows, [10, 20, 48, 14, 34, 22])
    save_wb(wb, os.path.join(ATT, '附件03_渠道库存销量与冻结状态.xlsx'))


# ============ 附件04 ============
def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'RC规则'
    rows = [
        ('RC-001', '召回级别', '一级：已经或可能导致严重健康损害甚至死亡；婴幼儿脆弱人群出现S4危害且E/P达到矩阵阈值时按一级。二级：一般健康损害；三级：标签等非健康危害。', '责令文书与内部矩阵一致时必须采用较高/较严等级'),
        ('RC-002', '风险矩阵', '风险分=S严重度×E暴露×P概率。S/E/P均1~4；S×E×P≥36且S=4为一级高风险。', '本题S=4/E=4/P=3，得分48'),
        ('RC-003', '范围锚点', '范围以根因设备、异常时间窗和批次树正向扩散为锚；投诉只作线索，不替代检验结论。', '排除L1同日干扰批次'),
        ('RC-004', '数量闭合', '受影响产量必须按已售、渠道库存、中心仓库存、在途闭合；合计不等不得提交审批。', '18,400=13,963+2,877+950+610'),
        ('RC-005', '审批链', '一级召回或净成本>1,000,000元时，质量法规/法务/供应链/财务联合会签，生产质量联签整改，总经理批准后CEO终签。', '本题双重触发'),
        ('RC-006', '被动召回期限', '监管责令文书载明期限优先；内部节点必须倒排并预留备案缓冲。', 'T+4h备案，内部CEO签批12:40'),
        ('RC-007', '消费者补救', '已售产品全额退款，可提供补偿券；公告必须列产品、批次、风险、退回方式和咨询渠道。', '不得要求消费者先证明伤害'),
        ('RC-008', '成本口径', '成本须覆盖消费者执行、通知、退回销毁、渠道库存逆向、中心仓销毁、在途拦截和整改投入。', '净成本=召回+整改-可确认追偿'),
        ('RC-009', '追偿抵减', '供应商/设备方追偿仅在合同条款明确且计算可复核时抵减；比例与上限同时存在时取min(比例金额,上限)。', '20%计算值212,064.66>200,000上限'),
        ('RC-010', '整改联动', '纠正预防措施必须与召回审批同单批准；未完成验证前不得复产。', 'CA-01~08为审批条件'),
    ]
    write_table(ws, '附件04-1 召回分级与审批规则RC-001~010', ['规则号', '主题', '规则正文', '本题适用要点'], rows, [12, 18, 82, 42])

    ws = wb.create_sheet('风险矩阵')
    rows = [
        ('S严重度', 1, '无健康危害或仅标签瑕疵', '示例：字体错误'),
        ('S严重度', 2, '轻微可逆不适', '示例：口感异常引起短暂拒食'),
        ('S严重度', 3, '一般健康损害，可能需医疗处理', '示例：轻度胃肠炎'),
        ('S严重度', 4, '可能造成严重健康损害或死亡；脆弱人群暴露于锐利/硬质异物', '本题：婴幼儿+锐利金属碎片'),
        ('E暴露', 1, '局限小批量且未售出', '<500罐'),
        ('E暴露', 2, '区域小规模流通', '500~4,999罐'),
        ('E暴露', 3, '多区域流通或5,000~9,999罐', '多省渠道'),
        ('E暴露', 4, '全国多渠道流通或≥10,000罐', '本题18,400罐、已售13,963罐'),
        ('P概率', 1, '理论可能，无阳性证据', '仅推测'),
        ('P概率', 2, '单点阳性或极低偶发', '<1%'),
        ('P概率', 3, '间歇性污染，复核阳性率约1%~5%', '本题合并4/156=2.56%'),
        ('P概率', 4, '高频污染或过程失控', '>5%或连续阳性'),
    ]
    write_table(ws, '附件04-2 危害×暴露×概率矩阵', ['维度', '分值', '定义', '本题映射/示例'], rows, [16, 10, 66, 54])

    ws = wb.create_sheet('审批链矩阵')
    rows = [
        ('三级且净成本≤100,000', '质量法规负责人→品控中心负责人', '部门级', '不适用'),
        ('二级或净成本100,000~500,000', '质量法规+法务+供应链联合会签→总经理', '公司级', '不适用'),
        ('一级或净成本>500,000', '质量法规+法务+供应链+财务联合会签→总经理→CEO', '集团级', '级别触发'),
        ('一级且净成本>1,000,000', '质量法规→法务→供应链→财务→生产质量→总经理→CEO', '集团最高级', '本题适用：净成本1,142,323.30元'),
        ('监管责令召回', '内部审批不替代监管命令；必须按文书期限倒排完成签批', '强制时限', '本题适用'),
    ]
    write_table(ws, '附件04-3 审批层级矩阵', ['触发条件', '签批链', '审批层级', '本题适用'], rows, [30, 68, 18, 42])

    ws = wb.create_sheet('证据充分性规则')
    rows = [
        ('EV-R-01', '监管阳性样本可直接确认风险存在，但不能单独推算总体污染率。'),
        ('EV-R-02', '内部留样复核用于判断间歇性污染概率；合并阳性率只作风险矩阵档位证据。'),
        ('EV-R-03', '投诉指向排除批次时，必须结合产线/检验证据甄别；不得按投诉机械扩大范围。'),
        ('EV-R-04', '轻微伤害不得夸大为严重伤害既成事实；一级依据可以是严重潜在危害。'),
    ]
    write_table(ws, '附件04-4 证据使用边界', ['规则号', '内容'], rows, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件04_召回分级审批与风险矩阵规则.xlsx'))


# ============ 附件05 ============
def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '成本参数'
    rows = []
    for ch in CHANNEL_ORDER:
        rows.append((f'C-{ch[:2]}', f'{ch}消费者召回执行单价', UNIT_COST[ch], '元/已售罐', '含全额退款、客服、逆向取件/到店处置；按渠道差异定价；召回义务覆盖全部已售罐，不按预计退回率折减'))
    rows += [
        ('C-NOTICE', '消费者通知成本', NOTICE_RATE, '元/已售罐', '短信/站内信/电话外呼分摊'),
        ('C-RETR', '预计退回率', RECOVERY_RATE, '已售罐比例', '按历史食品召回72%估计；向下取整为10,053罐'),
        ('C-RETDEST', '退回产品销毁成本', RETURN_DESTROY_RATE, '元/预计退回罐', '无害化销毁与凭证留存'),
        ('C-CHINV', '渠道库存逆向物流', CH_INV_REVERSE_RATE, '元/渠道库存罐', '渠道仓/门店退回中心仓'),
        ('C-CENTRAL', '中心仓库存销毁', CENTRAL_DESTROY_RATE, '元/中心仓罐', '隔离、销毁、凭证'),
        ('C-TRANSIT', '在途拦截', TRANSIT_INTERCEPT_RATE, '元/在途罐', '运输拦截、返程或就近封存'),
    ]
    write_table(ws, '附件05-1 召回成本参数', ['参数号', '参数', '数值', '单位', '口径说明'], rows, [14, 34, 14, 18, 72])

    ws = wb.create_sheet('渠道执行成本')
    rows = []
    for ch in CHANNEL_ORDER:
        rows.append((ch, channel[ch]['sold'], UNIT_COST[ch], consumer_costs[ch], f"{channel[ch]['sold']}×{UNIT_COST[ch]}={money(consumer_costs[ch])}"))
    rows.append(('合计', TOTAL_SOLD, '-', CONSUMER_EXEC, f'合计={money(CONSUMER_EXEC)}'))
    write_table(ws, '附件05-2 分渠道消费者召回执行成本', ['渠道', '已售(罐)', '单价(元/罐)', '成本(元)', '计算'], rows, [20, 15, 16, 18, 38])

    ws = wb.create_sheet('追偿条款')
    rows = [
        ('SR-01', '责任基础', '设备供应商提供的SD-17振动筛疲劳寿命低于合同保证值，且未及时提示更换周期。'),
        ('SR-02', '追偿比例', '设备方承担直接召回成本的20%。'),
        ('SR-03', '追偿上限', '单事件上限200,000元。'),
        ('SR-04', '本题计算', f'直接召回成本{money(DIRECT_RECALL_COST)}×20%={money(RECOVERY_CALC)}，超过上限，确认追偿{money(SUPPLIER_RECOVERY)}。'),
        ('SR-05', '审批口径', '追偿为可确认抵减项；若后续仲裁调整，财务另行冲回或补提。'),
    ]
    write_table(ws, '附件05-3 设备方追偿条款', ['条款号', '主题', '内容'], rows, [12, 18, 100])

    ws = wb.create_sheet('整改措施库')
    rows = []
    for ca, measure, owner, due, cost, evidence, close in CORRECTIVE_ACTIONS:
        rows.append((ca, measure, owner, due, cost, evidence, close, '必须嵌入召回审批单'))
    write_table(ws, '附件05-4 CA-01~08整改措施库', ['编号', '整改措施', '责任人/部门', '完成期限', '直接成本(元)', '验证证据', '关闭条件', '审批要求'], rows, [10, 42, 24, 22, 16, 58, 44, 24])

    ws = wb.create_sheet('整改成本汇总')
    rows = [
        ('CA-01', '更换SD-17振动筛并封存旧件', Decimal('38000')),
        ('CA-02', '升级金属探测器与自动剔除装置', Decimal('126000')),
        ('CA-03', 'L2全线停机清场清洁与夹层检查', Decimal('42000')),
        ('CA-04', '设备方8D与预防性维护计划', Decimal('18000')),
        ('CA-05', '金属探测挑战试验与岗位再培训', Decimal('22000')),
        ('CA-06', '第三方验证检验', Decimal('36000')),
        ('CA-07', '批次追溯系统增加设备时间窗报警', Decimal('0')),
        ('CA-08', '修订设备质量协议与备件验收标准', Decimal('0')),
        ('合计', '直接整改成本', RECTIFICATION_COST),
    ]
    write_table(ws, '附件05-5 整改成本汇总', ['编号', '措施', '成本(元)'], rows, [12, 62, 18])
    save_wb(wb, os.path.join(ATT, '附件05_召回成本参数与整改措施库.xlsx'))


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '审批总表'
    rows = [
        ('申请事项', '批准BB-CF6-225受影响批次一级召回执行方案、预算与CA-01~08整改联动'),
        ('事件编号', PRODUCT['event']),
        ('任务性质', '市场监管总局责令召回（被动召回）；企业不得选择是否召回'),
        ('责令文书', f"{ORDER['doc_no']}；T0={ORDER['received_time']}"),
        ('产品', f"{PRODUCT['sku']}｜{PRODUCT['name']}｜{PRODUCT['standard']}"),
        ('召回级别', '一级召回；监管责令与内部矩阵S×E×P=48一致'),
        ('受影响批次', 'CF6-260112A/CF6-260113A/CF6-260114A，共18,400罐'),
        ('数量闭合', f'已售{TOTAL_SOLD:,}+渠道库存{TOTAL_CH_INV:,}+中心仓{TOTAL_CENTRAL:,}+在途{TOTAL_TRANSIT:,}=18,400'),
        ('直接召回成本', money(DIRECT_RECALL_COST)),
        ('整改直接成本', money(RECTIFICATION_COST)),
        ('设备方追偿抵减', money(SUPPLIER_RECOVERY)),
        ('预估净成本', money(NET_COST)),
        ('审批建议', '同意立即执行；停售冻结作为紧急遏制先行、不以CEO终签为前置；CEO终签不晚于2026-03-02 12:40；未通过整改验证不得复产'),
    ]
    write_table(ws, '责令召回审批与整改联动申请表｜审批总表', ['字段', '审批内容'], rows, [24, 105])

    ws = wb.create_sheet('文书解读与倒排')
    rows = []
    for dl, req, rel, deadline, evidence in DEADLINES:
        rows.append(('监管节点', dl, req, rel, deadline, evidence, '不得逾期'))
    for im, task, deadline, owner in INTERNAL_MILESTONES:
        rows.append(('内部倒排', im, task, '-', deadline, '签批/工作底稿', owner))
    write_table(ws, '责令文书解读与限期倒排', ['类型', '编号', '事项', '相对期限', '截止时间', '证据', '责任/要求'], rows, [14, 10, 44, 14, 22, 48, 30])

    ws = wb.create_sheet('风险分级判定')
    rows = [
        ('S危害严重度', 4, '0.3~1.8mm锐利不锈钢碎片可造成婴幼儿口腔/食道/胃肠道损伤；适用人群6~36月龄', '监管+内部阳性样品SEM-EDS证据'),
        ('E暴露', 4, '受影响18,400罐，已售13,963罐，全国5渠道流通', '批次树+渠道库存销量快照'),
        ('P概率', 3, '监管抽检1/36阳性，内部留样3/120阳性，合并4/156=2.56%，符合间歇性污染', '检验证据；不作总体统计推断'),
        ('合成得分', RISK_SCORE, 'S×E×P=4×4×3=48；≥36且S=4，按RC-001/002判一级', '与责令文书“一级召回”一致'),
        ('伤害事实边界', '-', '6起就医咨询，2起轻微口腔黏膜划伤，0住院0死亡；不夸大为严重伤害既成事实', '一级依据为严重潜在危害+脆弱人群'),
    ]
    write_table(ws, '风险评估与召回级别判定', ['维度', '评分/结果', '证据链', '判定说明'], rows, [18, 14, 80, 55])

    ws = wb.create_sheet('批次范围追溯')
    rows = []
    for b in AFFECTED_BATCHES:
        rows.append((b['batch'], b['semi'], 'L2', b['date'], b['units'], '召回', b['positive'], 'SD-17异常时间窗内；纳入一级召回'))
    for batch, semi, units, decision, reason in EXCLUDED_BATCHES:
        rows.append((batch, semi, 'L1' if batch == 'CF6-260113B' else 'L2', {'CF6-260111A': '2026-01-11', 'CF6-260113B': '2026-01-13', 'CF6-260115A': '2026-01-15'}[batch], units, decision, '阴性/非异常窗口', reason))
    rows.append(('合计', '3个受影响批次', 'L2', '2026-01-12~14', TOTAL_AFFECTED, '召回', '18,400罐', '仅汇总受影响批次'))
    write_table(ws, '批次树扩散与召回范围', ['成品批次', '半成品批次', '产线', '生产日期', '产量(罐)', '判定', '检验证据', '理由'], rows, [18, 18, 10, 18, 14, 16, 32, 62])

    ws = wb.create_sheet('数量与渠道处置')
    rows = []
    for ch in CHANNEL_ORDER:
        c = channel[ch]
        rows.append((ch, c['sold'], c['inventory'], c['transit'], c['alloc'], '下架/封存/退款/逆向物流', f"消费者执行{money(consumer_costs[ch])}"))
    rows.append(('渠道小计', TOTAL_SOLD, TOTAL_CH_INV, TOTAL_TRANSIT, sum(c['alloc'] for c in channel.values()), '-', money(CONSUMER_EXEC)))
    rows.append(('中心仓库存', 0, TOTAL_CENTRAL, 0, TOTAL_CENTRAL, 'WMS冻结+销毁', money(CENTRAL_DESTROY_COST)))
    rows.append(('四态合计', TOTAL_SOLD, TOTAL_CH_INV + TOTAL_CENTRAL, TOTAL_TRANSIT, TOTAL_AFFECTED, '渠道库存+中心仓分开列示', '18,400闭合'))
    write_table(ws, '受影响数量四态与渠道处置', ['对象', '已售(罐)', '库存(罐)', '在途(罐)', '合计/配货(罐)', '处置动作', '成本/校验'], rows, [20, 15, 15, 13, 18, 44, 30])

    ws = wb.create_sheet('成本测算')
    rows = [
        ('消费者召回执行', CONSUMER_EXEC, 'Σ渠道已售×渠道单价；按全部已售罐计提，不按退回率折减', '天猫301,944.50/京东251,280.00/抖音193,980.00/门店130,935.00/分销84,680.00'),
        ('消费者通知', NOTICE_COST, f'{TOTAL_SOLD:,}×1.6', '短信/站内信/电话外呼'),
        ('预计退回销毁', RETURN_DESTROY_COST, f'{EXPECTED_RETURN_UNITS:,}×4.0', f'预计退回率72%，{TOTAL_SOLD:,}×72%向下取整={EXPECTED_RETURN_UNITS:,}'),
        ('渠道库存逆向物流', CH_INV_REVERSE_COST, f'{TOTAL_CH_INV:,}×8.0', '渠道仓/门店退回'),
        ('中心仓库存销毁', CENTRAL_DESTROY_COST, f'{TOTAL_CENTRAL:,}×5.5', 'WMS冻结后无害化销毁'),
        ('在途拦截', TRANSIT_INTERCEPT_COST, f'{TOTAL_TRANSIT:,}×11.0', 'TMS拦截/返程/就近封存'),
        ('直接召回成本小计', DIRECT_RECALL_COST, '以上6项加总', '追偿计算基数'),
        ('整改直接成本', RECTIFICATION_COST, '38,000+126,000+42,000+18,000+22,000+36,000', 'CA-07/08无新增直接成本'),
        ('召回与整改合计', GROSS_COST, '直接召回成本+整改成本', '预算授权上限'),
        ('设备方追偿抵减', -SUPPLIER_RECOVERY, f'min({money(DIRECT_RECALL_COST)}×20%={money(RECOVERY_CALC)},200,000)', '合同20% capped 200,000'),
        ('预估净成本', NET_COST, '召回与整改合计-追偿', '触发>1,000,000 CEO签批阈值'),
    ]
    write_table(ws, '召回成本、整改成本与追偿测算', ['成本项', '金额(元)', '计算式', '说明'], rows, [28, 18, 62, 60])

    ws = wb.create_sheet('审批链与签批单')
    rows = [
        (1, '质量法规负责人', '召回范围、级别、监管材料完整性', '2026-03-02 10:30', '同意/退回', '联合发起'),
        (2, '法务合规负责人', '责令文书强制性、公告法律措辞、备案义务', '2026-03-02 10:40', '同意/退回', '联合会签'),
        (3, '供应链负责人', '库存冻结、在途拦截、逆向物流能力', '2026-03-02 11:10', '同意/退回', '联合会签'),
        (4, '财务负责人', '成本测算、预算授权、追偿抵减', '2026-03-02 11:40', '同意/退回', '联合会签'),
        (5, '生产质量负责人', 'CA-01~08整改可执行性、复产验证闸门', '2026-03-02 12:00', '同意/退回', '整改联签'),
        (6, '总经理', '资源协调与经营影响批准', '2026-03-02 12:20', '批准/不批准', '公司级批准'),
        (7, 'CEO', '一级召回且净成本>1,000,000元终签', '2026-03-02 12:40', '批准/不批准', '集团最高级'),
    ]
    write_table(ws, '内部审批链与签批单', ['顺序', '签批角色', '审核要点', '内部死线', '签署结论', '签批性质'], rows, [8, 22, 58, 22, 18, 20])

    ws = wb.create_sheet('整改措施嵌入')
    rows = []
    for ca, measure, owner, due, cost, evidence, close in CORRECTIVE_ACTIONS:
        rows.append((ca, measure, owner, due, cost, evidence, close, '本审批单批准后生效；未关闭不得复产'))
    rows.append(('合计', '直接整改成本', '-', '-', RECTIFICATION_COST, '-', '-', 'CA-07/08为流程措施，直接成本0'))
    write_table(ws, '整改措施嵌入审批单', ['编号', '整改措施', '责任人/部门', '完成期限', '成本(元)', '验证证据', '关闭条件', '审批嵌入要求'], rows, [10, 42, 24, 22, 16, 58, 44, 36])
    save_wb(wb, os.path.join(DEL, '责令召回审批与整改联动申请表.xlsx'))


# ============ stats ============
def write_stats():
    stats = {
        'tid': TID,
        'scenario': '市场监管总局责令召回婴幼儿高铁米粉金属异物风险；被动召回审批+整改联动',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包ability文本5个条目，pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'risk': {
            'severity_S': RISK['S'],
            'exposure_E': RISK['E'],
            'probability_P': RISK['P'],
            'score': RISK_SCORE,
            'level': '一级召回',
            'regulator_sample_positive': f"{REG_SAMPLE['positive']}/{REG_SAMPLE['sample']}",
            'internal_retention_positive': f"{INTERNAL_SAMPLE['positive']}/{INTERNAL_SAMPLE['sample']}",
            'combined_positive': f'{TOTAL_POSITIVE}/{TOTAL_SAMPLE}',
            'combined_positive_rate_pct': round(TOTAL_POSITIVE / TOTAL_SAMPLE * 100, 2),
            'medical_consultations': 6,
            'confirmed_minor_injuries': 2,
            'hospitalizations': 0,
            'deaths': 0,
        },
        'batch_scope': {
            'affected_batches': {b['batch']: b['units'] for b in AFFECTED_BATCHES},
            'affected_total_units': TOTAL_AFFECTED,
            'excluded_batches': {x[0]: x[2] for x in EXCLUDED_BATCHES},
            'root_cause_window': '2026-01-12 08:10~2026-01-14 16:40',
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
        'costs': {
            'consumer_execution_total': f2(CONSUMER_EXEC),
            'consumer_execution_by_channel': {k: f2(v) for k, v in consumer_costs.items()},
            'notice': f2(NOTICE_COST),
            'expected_return_units': EXPECTED_RETURN_UNITS,
            'return_destroy': f2(RETURN_DESTROY_COST),
            'channel_inventory_reverse': f2(CH_INV_REVERSE_COST),
            'central_destroy': f2(CENTRAL_DESTROY_COST),
            'transit_intercept': f2(TRANSIT_INTERCEPT_COST),
            'direct_recall_cost': f2(DIRECT_RECALL_COST),
            'rectification_cost': f2(RECTIFICATION_COST),
            'gross_cost': f2(GROSS_COST),
            'supplier_recovery_rate': 0.20,
            'supplier_recovery_uncapped': f2(RECOVERY_CALC),
            'supplier_recovery_cap': f2(RECOVERY_CAP),
            'supplier_recovery_confirmed': f2(SUPPLIER_RECOVERY),
            'cap_incremental_cost': f2(RECOVERY_CALC - SUPPLIER_RECOVERY),
            'net_cost': f2(NET_COST),
            'direct_cost_equation': f'{money(CONSUMER_EXEC)}+{money(NOTICE_COST)}+{money(RETURN_DESTROY_COST)}+{money(CH_INV_REVERSE_COST)}+{money(CENTRAL_DESTROY_COST)}+{money(TRANSIT_INTERCEPT_COST)}={money(DIRECT_RECALL_COST)}',
            'net_cost_equation': f'{money(DIRECT_RECALL_COST)}+{money(RECTIFICATION_COST)}-{money(SUPPLIER_RECOVERY)}={money(NET_COST)}',
        },
        'deadlines': {x[0]: {'requirement': x[1], 'relative': x[2], 'deadline': x[3]} for x in DEADLINES},
        'internal_ceo_deadline': '2026-03-02 12:40',
        'corrective_actions': {
            'count': len(CORRECTIVE_ACTIONS),
            'direct_cost_total': f2(RECTIFICATION_COST),
            'zero_direct_cost_actions': ['CA-07', 'CA-08'],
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
    print('DONE', TID, 'affected', TOTAL_AFFECTED, 'net', money(NET_COST))


if __name__ == '__main__':
    main()
