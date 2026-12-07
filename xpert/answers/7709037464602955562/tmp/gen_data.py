#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037464602955562 收集供应商准入材料（P2 meta_hit=false）
# 场景：棉朵BloomBaby 双11紧急补位供应商快速通道；关键数字均由程序重算并断言。
import json
import os
import sys
from collections import OrderedDict
from datetime import date, timedelta

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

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
PRODUCT = 'NB-DB01夜用纸尿裤L码46片装'
SUPPLIER_A = '嘉兴柔卫卫生用品有限公司'
TRIGGER_AT = '2025-11-01 09:00'
TODAY = date(2025, 11, 1)
CAMPAIGN_START = date(2025, 11, 8)
CAMPAIGN_END = date(2025, 11, 21)
POST_DAYS = 10
FINAL_COMPLETE_DATE = CAMPAIGN_END + timedelta(days=POST_DAYS)
DAYS_TO_CAMPAIGN = (CAMPAIGN_START - TODAY).days
CAMPAIGN_DAYS = (CAMPAIGN_END - CAMPAIGN_START).days + 1
ACCEPT_DATE = date(2025, 11, 7)
GUARANTEE_RELEASE_DATE = max(FINAL_COMPLETE_DATE, ACCEPT_DATE + timedelta(days=30))

# ============ 需求、库存与首批风险控制输入 ============
FORECAST_UNITS = 96000
ON_HAND_UNITS = 38400
CONFIRMED_PRIMARY_UNITS = 24000
SAFETY_RESERVE_UNITS = 6000
PRIMARY_RECOVERY_UNITS = 9000
UNIT_PRICE = 58.0
SHORTAGE_UNITS = max(0, FORECAST_UNITS + SAFETY_RESERVE_UNITS - ON_HAND_UNITS - CONFIRMED_PRIMARY_UNITS)
SHORTAGE_SHARE = SHORTAGE_UNITS / FORECAST_UNITS

RISK_RULES = [
    ('资质有效性', 25, '证照范围、有效期、授权链；缺硬资质即一票否决'),
    ('质量证据', 25, '近12个月检测报告、快速样品复测、批次追溯；样品失败即一票否决'),
    ('交付能力', 20, '日产能、排产窗口、物流到货、备用产线'),
    ('财务与经营稳定性', 15, '财务报表、信用报告、经营异常记录'),
    ('合作与声誉', 15, '同业参考、重大客诉、履约历史'),
]
# 候选A五项扣分：4+6+7+4+3=24，得分76，落在70~79档，首批上限=预测35%。
A_DEDUCTIONS = OrderedDict([
    ('资质有效性', 4),
    ('质量证据', 6),
    ('交付能力', 7),
    ('财务与经营稳定性', 4),
    ('合作与声誉', 3),
])
A_RISK_DEDUCTION = sum(A_DEDUCTIONS.values())
A_RISK_SCORE = 100 - A_RISK_DEDUCTION
if A_RISK_SCORE >= 80:
    CAP_RATIO = 0.45
elif A_RISK_SCORE >= 70:
    CAP_RATIO = 0.35
elif A_RISK_SCORE >= 60:
    CAP_RATIO = 0.20
else:
    CAP_RATIO = 0.0
CAP_UNITS = int(FORECAST_UNITS * CAP_RATIO)
DAILY_CAPACITY = 12000
PRODUCTION_DAYS = 3
USABLE_YIELD = 0.90
CAPACITY_UNITS = int(DAILY_CAPACITY * PRODUCTION_DAYS * USABLE_YIELD)
FIRST_BATCH_UNITS = min(SHORTAGE_UNITS, CAP_UNITS, CAPACITY_UNITS)
FIRST_BATCH_SHARE = FIRST_BATCH_UNITS / FORECAST_UNITS
RESIDUAL_SHORTAGE = SHORTAGE_UNITS - FIRST_BATCH_UNITS
TOTAL_COVERAGE = ON_HAND_UNITS + CONFIRMED_PRIMARY_UNITS + FIRST_BATCH_UNITS + PRIMARY_RECOVERY_UNITS
REQUIRED_WITH_SAFETY = FORECAST_UNITS + SAFETY_RESERVE_UNITS
COVERAGE_BUFFER = TOTAL_COVERAGE - REQUIRED_WITH_SAFETY
FIRST_BATCH_VALUE = FIRST_BATCH_UNITS * UNIT_PRICE
PAY_SPLIT = OrderedDict([('到货验收合格后3个工作日内支付', 0.80),
                         ('完整材料复核通过后支付', 0.12),
                         ('质量保证金暂扣', 0.08)])
PAY_AMOUNTS = OrderedDict((k, FIRST_BATCH_VALUE * v) for k, v in PAY_SPLIT.items())
GUARANTEE_AMOUNT = PAY_AMOUNTS['质量保证金暂扣']

# ============ 材料二分清单 ============
MIN_ITEMS = [
    ('M1', '营业执照与经营范围核验', ['统一社会信用代码', '企业名称', '法定代表人', '注册资本', '经营范围'], '是'),
    ('M2', '卫生用品生产许可/备案凭证', ['许可证编号', '生产地址', '许可范围', '有效期'], '是'),
    ('M3', '产品执行标准与标签样张', ['执行标准号', '产品名称', '规格型号', '安全警示语'], '是'),
    ('M4', '近12个月第三方全项检测报告', ['报告编号', '检测机构', '签发日期', '覆盖标准', '结论'], '是'),
    ('M5', '样品签样与批次留样记录', ['样品编号', '批次号', '签收记录'], '是'),
    ('M6', '产能证明与双11排产承诺', ['日产能', '可用产线', '排产窗口', '交付承诺'], '是'),
    ('M7', '质量承诺与一票否决声明确认', ['质量承诺', '召回配合', '签章'], '是'),
    ('M8', '银行账户与开票信息', ['户名', '开户行', '银行账号', '发票抬头税率'], '是'),
]
SUPP_ITEMS = [
    ('C1', 'ISO9001质量管理体系证书', '已齐'),
    ('C2', 'ISO14001环境管理体系证书', '缺失'),
    ('C3', '主要原材料近3批COA', '已齐'),
    ('C4', '生产工艺流程与质量控制计划', '已齐'),
    ('C5', '产品责任险保单', '缺失'),
    ('C6', '近两年财务报表与信用报告', '缺失'),
    ('C7', '批次追溯与召回程序文件', '缺失'),
    ('C8', '包装标签合规声明与授权链', '已齐'),
]
MIN_FIELD_TOTAL = sum(len(x[2]) for x in MIN_ITEMS)
SUPP_COMPLETE = sum(1 for x in SUPP_ITEMS if x[2] == '已齐')
SUPP_MISSING = len(SUPP_ITEMS) - SUPP_COMPLETE
SUPP_MISSING_NAMES = [x[0] + ' ' + x[1] for x in SUPP_ITEMS if x[2] == '缺失']
INITIAL_COMPLETE_TOTAL = len(MIN_ITEMS) + SUPP_COMPLETE
TOTAL_MATERIAL_COUNT = len(MIN_ITEMS) + len(SUPP_ITEMS)

# 候选供应商最小材料状态：齐/缺/失效/失败。
CANDIDATES = [
    OrderedDict([('id', 'CAND-A'), ('name', SUPPLIER_A), ('region', '浙江嘉兴'), ('daily_capacity', 12000),
                 ('report_date', date(2025, 8, 18)), ('license_expiry', date(2027, 6, 30)),
                 ('penalty', '无'), ('sample', '通过'), ('statuses', ['齐'] * 8)]),
    OrderedDict([('id', 'CAND-B'), ('name', '湖州倍柔护理用品有限公司'), ('region', '浙江湖州'), ('daily_capacity', 15000),
                 ('report_date', date(2025, 7, 10)), ('license_expiry', date(2026, 12, 31)),
                 ('penalty', '无'), ('sample', '失败'), ('statuses', ['齐', '齐', '齐', '齐', '失败', '齐', '齐', '齐'])]),
    OrderedDict([('id', 'CAND-C'), ('name', '宁波舒棉卫生科技有限公司'), ('region', '浙江宁波'), ('daily_capacity', 10000),
                 ('report_date', date(2024, 9, 28)), ('license_expiry', date(2027, 3, 31)),
                 ('penalty', '无'), ('sample', '通过'), ('statuses', ['齐', '齐', '齐', '失效', '齐', '齐', '齐', '齐'])]),
    OrderedDict([('id', 'CAND-D'), ('name', '佛山洁蓓日用品有限公司'), ('region', '广东佛山'), ('daily_capacity', 18000),
                 ('report_date', date(2025, 6, 12)), ('license_expiry', date(2026, 11, 30)),
                 ('penalty', '2024-12-15重大质量行政处罚'), ('sample', '通过'),
                 ('statuses', ['齐', '齐', '缺', '齐', '齐', '齐', '缺', '齐'])]),
]
REPORT_CUTOFF = TODAY - timedelta(days=365)
for c in CANDIDATES:
    c['complete_count'] = sum(1 for s in c['statuses'] if s == '齐')
    c['invalid_count'] = sum(1 for s in c['statuses'] if s in ('缺', '失效', '失败'))
    c['report_valid'] = c['report_date'] >= REPORT_CUTOFF
    hard = []
    if c['penalty'] != '无':
        hard.append('24个月内重大质量行政处罚')
    if not c['report_valid']:
        hard.append('检测报告超出12个月')
    if c['sample'] != '通过':
        hard.append('快速样品复测失败')
    if c['complete_count'] < len(MIN_ITEMS):
        hard.append('最小材料集未100%齐套')
    c['hard_fail'] = '；'.join(hard) if hard else '无'
    c['decision'] = '快速通道入选' if c['id'] == 'CAND-A' and not hard else '不得进入快速通道'
SELECTED = CANDIDATES[0]

# ============ 时间窗（倒计时/倒排日期由大促锚点程序推导） ============
def t_label(d):
    delta = (CAMPAIGN_START - d).days
    return 'T0' if delta == 0 else f'T-{delta}'


def t_row(d, time_text, phase, control):
    return (t_label(d), f'{d.isoformat()} {time_text}', phase, control)


def post_row(n, phase, control):
    d = CAMPAIGN_END + timedelta(days=n)
    return (f'D+{n}', f'{d.isoformat()} 18:00', phase, control)


PRE_TIMELINE = [
    t_row(date(2025, 11, 1), '09:00', '断供触发', '原主力OEM热封线故障确认，启动紧急补位评估'),
    t_row(date(2025, 11, 1), '18:00', '适用性筛查', '完成快速通道条件、类别边界与候选硬否决核验'),
    t_row(date(2025, 11, 2), '12:00', '最小材料集提交', '8项最小材料100%提交，字段级完整性同步校验'),
    t_row(date(2025, 11, 2), '20:00', '快速样品与一票否决复核', '检测报告有效期、样品复测、处罚名单交叉核验'),
    t_row(date(2025, 11, 2), '22:00', '风险审批与条件PO', '风险分≥70后批准货到付款条件PO'),
    (f'{t_label(date(2025, 11, 3))}~{t_label(date(2025, 11, 5))}', '2025-11-03 08:00~11-05 20:00', '首批生产', f'{PRODUCTION_DAYS}天×{DAILY_CAPACITY:,}包/日×{USABLE_YIELD * 100:.0f}%良品率={CAPACITY_UNITS:,}包'),
    t_row(date(2025, 11, 6), '18:00', '到仓截止', '首批货到杭州仓并完成收货预约'),
    t_row(date(2025, 11, 7), '12:00', '入仓验收完成', 'Critical=0、Major AQL 1.0、Minor AQL 2.5'),
    t_row(date(2025, 11, 7), '20:00', '库存分配锁定', '双11渠道库存分配锁定，未验收批次不得上架'),
    t_row(CAMPAIGN_START, '00:00', '双11正式期开始', '快速通道批次仅可按验收合格数量放行'),
]
POST_TIMELINE = [
    post_row(3, '质量与销售反馈', '提交首批动销、客诉、退货与批次追溯复核数据'),
    post_row(5, '补充材料提交', 'C2/C5/C6/C7四项缺失补充材料全部提交'),
    post_row(7, '复核与补正完成', '质量/财务/法务完成复核，补正闭环'),
    post_row(9, '逾期预警升级', '仍未闭环则采购总监+质量负责人联合预警'),
    post_row(POST_DAYS, '最终补齐截止', '16项材料齐套并归档；逾期自动停供'),
]

# ============ 机械勾稽断言 ============
assert DAYS_TO_CAMPAIGN == 7 and CAMPAIGN_DAYS == 14
assert FINAL_COMPLETE_DATE == date(2025, 12, 1)
assert PRE_TIMELINE[0][0] == 'T-7' and PRE_TIMELINE[-1][0] == 'T0'
assert PRE_TIMELINE[2][1] == '2025-11-02 12:00' and PRE_TIMELINE[4][1] == '2025-11-02 22:00'
assert PRE_TIMELINE[6][0] == 'T-2' and PRE_TIMELINE[7][0] == 'T-1'
assert PRE_TIMELINE[8][1] == '2025-11-07 20:00'
assert POST_TIMELINE[0][1] == '2025-11-24 18:00'
assert POST_TIMELINE[1][1] == '2025-11-26 18:00'
assert POST_TIMELINE[2][1] == '2025-11-28 18:00'
assert POST_TIMELINE[-1][1] == '2025-12-01 18:00'
assert SHORTAGE_UNITS == 39600 and abs(SHORTAGE_SHARE - 0.4125) < 1e-9
assert A_RISK_DEDUCTION == 24 and A_RISK_SCORE == 76 and CAP_RATIO == 0.35
assert CAP_UNITS == 33600 and CAPACITY_UNITS == 32400 and FIRST_BATCH_UNITS == 32400
assert abs(FIRST_BATCH_SHARE - 0.3375) < 1e-9
assert RESIDUAL_SHORTAGE == 7200 and COVERAGE_BUFFER == 1800
assert MIN_FIELD_TOTAL == 32 and SUPP_COMPLETE == 4 and SUPP_MISSING == 4
assert INITIAL_COMPLETE_TOTAL == 12 and TOTAL_MATERIAL_COUNT == 16
assert abs(sum(PAY_SPLIT.values()) - 1.0) < 1e-9
assert abs(sum(PAY_AMOUNTS.values()) - FIRST_BATCH_VALUE) < 1e-6
assert abs(FIRST_BATCH_VALUE - 1879200.0) < 1e-6
assert abs(PAY_AMOUNTS['到货验收合格后3个工作日内支付'] - 1503360.0) < 1e-6
assert abs(PAY_AMOUNTS['完整材料复核通过后支付'] - 225504.0) < 1e-6
assert abs(GUARANTEE_AMOUNT - 150336.0) < 1e-6
assert GUARANTEE_RELEASE_DATE == date(2025, 12, 7)
assert SELECTED['complete_count'] == 8 and SELECTED['decision'] == '快速通道入选'
assert all(x in ''.join(SUPP_MISSING_NAMES) for x in ['C2', 'C5', 'C6', 'C7'])

# 下文所有展示口径均引用这些重算结果，避免手工写死关键数字。
SHORTAGE_PCT_TXT = f'{SHORTAGE_SHARE * 100:.2f}'
FIRST_BATCH_PCT_TXT = f'{FIRST_BATCH_SHARE * 100:.2f}'
MIN_COUNT_TXT = f'{len(MIN_ITEMS)}/{len(MIN_ITEMS)}'
FIELD_COUNT_TXT = f'{MIN_FIELD_TOTAL}/{MIN_FIELD_TOTAL}'
TOTAL_COUNT_TXT = f'{TOTAL_MATERIAL_COUNT}/{TOTAL_MATERIAL_COUNT}'
INITIAL_COMPLETE_PCT_TXT = f'{INITIAL_COMPLETE_TOTAL / TOTAL_MATERIAL_COUNT * 100:.1f}'
POST_SUBMIT_AT = POST_TIMELINE[1][1]
POST_REVIEW_AT = POST_TIMELINE[2][1]
POST_WARNING_AT = POST_TIMELINE[3][1]
FINAL_COMPLETE_AT = POST_TIMELINE[-1][1]
GUARANTEE_RELEASE_AT = f'{GUARANTEE_RELEASE_DATE.isoformat()} 18:00'
MIN_SUBMIT_AT = PRE_TIMELINE[2][1]
MATERIAL_REVIEW_AT = PRE_TIMELINE[3][1]
PO_APPROVAL_AT = PRE_TIMELINE[4][1]
ARRIVAL_AT = PRE_TIMELINE[6][1]
INSPECT_AT = PRE_TIMELINE[7][1]
ALLOC_LOCK_AT = PRE_TIMELINE[8][1]
CAMPAIGN_START_AT = PRE_TIMELINE[-1][1]
CAP_RATIO_PCT_TXT = f'{CAP_RATIO * 100:.0f}'
YIELD_PCT_TXT = f'{USABLE_YIELD * 100:.0f}'
PAY_ACCEPT_PCT_TXT = f"{PAY_SPLIT['到货验收合格后3个工作日内支付'] * 100:.0f}"
PAY_MATERIAL_PCT_TXT = f"{PAY_SPLIT['完整材料复核通过后支付'] * 100:.0f}"
GUARANTEE_PCT_TXT = f"{PAY_SPLIT['质量保证金暂扣'] * 100:.0f}"
PAY_SPLIT_TXT = f'{PAY_ACCEPT_PCT_TXT}/{PAY_MATERIAL_PCT_TXT}/{GUARANTEE_PCT_TXT}'


def money(x):
    return f'¥{x:,.0f}'


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 2)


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 118])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 附件01 紧急补位项目背景与时间窗 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '项目背景'
kv_sheet(ws, f'{BRAND} · 双11紧急补位供应商项目背景', [
    ('品牌', BRAND),
    ('商品', PRODUCT),
    ('触发时间', TRIGGER_AT),
    ('触发事件', f'原主力OEM热封线故障，2025-11-10前无法恢复足量供货；缺口占双11预测{SHORTAGE_PCT_TXT}%，达到≥30%的快速通道触发阈值'),
    ('双11正式期', f'{CAMPAIGN_START.isoformat()} 00:00~{CAMPAIGN_END.isoformat()} 24:00，共{CAMPAIGN_DAYS}天'),
    ('距大促开始', f'{DAYS_TO_CAMPAIGN}天'),
    ('快速通道原则', f'流程可简化，质量一票否决不简化；最小材料集先行，完整材料集大促后{POST_DAYS}日内补齐'),
    ('场景边界', '国内母婴耗材整品供应商；不适用跨境外文证照翻译公证场景，也不适用常规新材料供应商完整前置流程'),
])
ws = wb.create_sheet('时间锚点与倒排')
fill_sheet(ws, '大促前时间窗勾稽（T0=2025-11-08 00:00）',
           ['倒计时', '截止时间', '环节', '控制要求'], PRE_TIMELINE, [12, 28, 28, 86])
ws = wb.create_sheet('需求与缺口')
fill_sheet(ws, '需求、库存与缺口测算', ['项目', '数量（包）', '口径/勾稽'], [
    ('双11预测需求', FORECAST_UNITS, f'{CAMPAIGN_START.isoformat()}~{CAMPAIGN_END.isoformat()}共{CAMPAIGN_DAYS}天'),
    ('现有可售库存', ON_HAND_UNITS, '杭州仓质检合格可售'),
    ('原供应商已确认到货', CONFIRMED_PRIMARY_UNITS, '2025-11-07前可入库'),
    ('必须保留安全库存', SAFETY_RESERVE_UNITS, '大促后履约与售后缓冲'),
    ('净缺口', SHORTAGE_UNITS, f'{FORECAST_UNITS:,}+{SAFETY_RESERVE_UNITS:,}−{ON_HAND_UNITS:,}−{CONFIRMED_PRIMARY_UNITS:,}={SHORTAGE_UNITS:,}'),
    ('缺口占预测', f'{pct1(SHORTAGE_UNITS, FORECAST_UNITS)}%', '达到≥30%快速通道触发阈值'),
    ('原供应商部分恢复量', PRIMARY_RECOVERY_UNITS, '2025-11-10前预计可恢复'),
], [28, 16, 86])
ws = wb.create_sheet('角色分工')
fill_sheet(ws, '快速通道角色分工', ['角色', '职责', '关键截止'], [
    ('供应商准入经理', '材料二分清单、字段完整性、候选适用性判定', MIN_SUBMIT_AT),
    ('质量工程师', '快速样品复测、检测报告核验、入仓验收', INSPECT_AT),
    ('采购经理', '条件PO、货到付款条款、生产排程', PO_APPROVAL_AT),
    ('财务控制', '付款拆分、质量保证金暂扣与释放', GUARANTEE_RELEASE_AT),
    ('法务合规', '停供条款、质量承诺、行政处罚名单交叉', MATERIAL_REVIEW_AT),
], [22, 80, 28])
save(wb, ATT, '附件01_紧急补位项目背景与时间窗.xlsx')

# ============ 附件02 快速通道准入规则与材料二分清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '适用条件'
fill_sheet(ws, '快速通道适用条件（全部满足才可启用）',
           ['编号', '条件', '阈值/判定', '本题证据'], [
    ('G1', '存在正式断供触发', '净缺口占大促预测≥30%', f'{SHORTAGE_UNITS:,}/{FORECAST_UNITS:,}={SHORTAGE_PCT_TXT}%，满足'),
    ('G2', '品类在快速通道白名单', '国内母婴耗材整品；非食品接触、非特殊食品、非跨境', '纸尿裤整品，满足'),
    ('G3', '法定主体与生产资质有效', '营业执照+生产许可/备案凭证范围覆盖', 'CAND-A满足'),
    ('G4', '24个月内无重大质量行政处罚', '监管处罚与经营异常交叉核验', 'CAND-A无记录'),
    ('G5', '检测报告与样品双通过', '报告签发≤12个月；快速样品复测通过', 'CAND-A报告2025-08-18，样品通过'),
    ('G6', '最小材料集100%齐套', f'{MIN_COUNT_TXT}项且字段完整', f'CAND-A为{MIN_COUNT_TXT}、{FIELD_COUNT_TXT}字段'),
    ('G7', '交付可嵌入大促时间窗', f'{ARRIVAL_AT}前到仓', 'CAND-A排产可满足'),
    ('G8', '准入风险分达标', f'风险分≥70；70~79档首批上限{CAP_RATIO_PCT_TXT}%', f'CAND-A风险分{A_RISK_SCORE}'),
], [8, 34, 46, 58])
ws = wb.create_sheet('材料二分清单')
rows = [(mid, name, '最小材料集（先行）', '、'.join(fields), fatal, f'{MIN_SUBMIT_AT}前')
        for mid, name, fields, fatal in MIN_ITEMS]
rows += [(cid, name, '完整材料集补充（事后）', '按附件03补充材料现状核对', '否', f'{POST_SUBMIT_AT}提交、{FINAL_COMPLETE_AT}归档')
         for cid, name, _ in SUPP_ITEMS]
fill_sheet(ws, '最小材料集 vs 完整材料集二分',
           ['编号', '材料名称', '集合', '字段级校验口径', '是否一票否决材料', '截止要求'], rows,
           [8, 34, 24, 70, 18, 34])
ws = wb.create_sheet('不适用与边界判例')
fill_sheet(ws, '快速通道适用边界判例', ['边界情形', '判定', '处理'], [
    ('婴幼儿配方奶粉、辅食、食品接触材料', '不适用', '走完整前置准入，不得用大促紧急理由降级'),
    ('跨境主体、外文证照需翻译公证', '不适用', '另走跨境证照翻译公证收集流程'),
    ('常规新材料或非断供项目', '不适用', '走常规清单化收集与完整前置评审'),
    ('证照有效期覆盖不足或授权链断裂', '不适用', '补齐前不得发条件PO'),
    ('最小材料集缺一但非质量问题', '不适用', f'快速通道以{MIN_COUNT_TXT}齐套为门禁，不允许先供货后补最小集'),
    ('完整材料集缺失但最小集与硬质量门禁通过', '可适用', f'可先行限量供货，并在大促后{POST_DAYS}日内补齐'),
    ('样品失败、报告过期、重大处罚或材料造假', '一票否决', '立即淘汰；不得用产能、价格或关系替代'),
], [48, 14, 86])
ws = wb.create_sheet('一票否决项')
fill_sheet(ws, '快速通道一票否决项', ['否决项', '判定口径', '后果'], [
    ('样品快速复测失败', '吸收速度/回渗量/渗漏/外观关键项任一不合格', '候选淘汰'),
    ('第三方检测报告超出12个月', f'签发日早于{REPORT_CUTOFF.isoformat()}', '候选淘汰'),
    ('24个月内重大质量行政处罚', '以监管公示与法务核验为准', '候选淘汰'),
    ('生产许可/备案范围不覆盖纸尿裤', '许可范围与产品不一致', '候选淘汰'),
    ('材料造假或签章伪造', '任一材料核验为伪造', '候选淘汰并纳入黑名单'),
], [42, 58, 38])
save(wb, ATT, '附件02_快速通道准入规则与材料二分清单.xlsx')

# ============ 附件03 候选供应商材料台账与字段完整性 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '候选供应商总览'
fill_sheet(ws, '候选供应商总览与硬性事实',
           ['候选ID', '供应商', '区域', '日产能（包）', '报告签发日', '许可有效期', '24个月重大处罚', '样品复测', '硬否决原因', '判定'],
           [(c['id'], c['name'], c['region'], c['daily_capacity'], c['report_date'].isoformat(),
             c['license_expiry'].isoformat(), c['penalty'], c['sample'], c['hard_fail'], c['decision']) for c in CANDIDATES],
           [10, 30, 12, 14, 14, 14, 24, 12, 58, 18])
ws = wb.create_sheet('最小材料矩阵')
mat_rows = []
for c in CANDIDATES:
    mat_rows.append((c['id'], c['name'], *c['statuses'], f"{c['complete_count']}/{len(MIN_ITEMS)}", c['decision']))
fill_sheet(ws, '候选供应商最小材料矩阵（齐/缺/失效/失败）',
           ['候选ID', '供应商'] + [x[0] for x in MIN_ITEMS] + ['齐套数', '判定'], mat_rows,
           [10, 30] + [12] * 8 + [10, 18])
ws = wb.create_sheet('字段完整性校验')
field_rows = []
for c in CANDIDATES:
    complete_fields = 0
    missing_desc = []
    for (mid, mname, fields, _fatal), st in zip(MIN_ITEMS, c['statuses']):
        if st == '齐':
            complete_fields += len(fields)
        else:
            missing_desc.append(f'{mid}{mname}状态={st}')
    field_rows.append((c['id'], c['name'], complete_fields, MIN_FIELD_TOTAL,
                       f'{complete_fields}/{MIN_FIELD_TOTAL}', '无' if not missing_desc else '；'.join(missing_desc)))
fill_sheet(ws, f'字段级完整性校验（最小材料集共{MIN_FIELD_TOTAL}个必填字段）',
           ['候选ID', '供应商', '已齐字段数', '必填字段数', '完整性', '缺失/异常说明'], field_rows,
           [10, 30, 14, 14, 14, 96])
ws = wb.create_sheet('补充材料现状')
fill_sheet(ws, 'CAND-A完整材料集补充现状', ['编号', '补充材料', '当前状态', '补齐截止', '责任角色'],
           [(cid, name, st, f'{POST_SUBMIT_AT}提交；{FINAL_COMPLETE_AT}归档', '供应商提交，准入经理复核')
            for cid, name, st in SUPP_ITEMS], [8, 42, 12, 46, 40])
ws = wb.create_sheet('适用性判定输入')
fill_sheet(ws, '快速通道适用性判定输入汇总', ['候选ID', 'G3资质', 'G4处罚', 'G5报告/样品', 'G6最小材料', 'G7交付', '结论'],
           [(c['id'], '通过' if c['license_expiry'] > FINAL_COMPLETE_DATE else '不通过',
             '通过' if c['penalty'] == '无' else '不通过',
             '通过' if c['report_valid'] and c['sample'] == '通过' else '不通过',
             f"{c['complete_count']}/{len(MIN_ITEMS)}" + ('通过' if c['complete_count'] == len(MIN_ITEMS) else '不通过'),
             '可满足' if c['daily_capacity'] >= DAILY_CAPACITY else '不足', c['decision']) for c in CANDIDATES],
           [10, 16, 16, 20, 22, 14, 20])
save(wb, ATT, '附件03_候选供应商材料台账与字段完整性.xlsx')

# ============ 附件04 先行供货风险控制与订单测算 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '风险评分规则'
fill_sheet(ws, '准入风险评分规则（满分100，扣分制）', ['维度', '最高扣分', '评分口径'],
           RISK_RULES + [('达标阈值', '—', '≥80首批上限45%；70~79上限35%；60~69上限20%；<60不得快速通道')],
           [24, 12, 100])
ws = wb.create_sheet('CAND-A风险评分')
fill_sheet(ws, 'CAND-A风险评分重算', ['维度', '最高扣分', '实际扣分', '扣分理由'], [
    ('资质有效性', 25, A_DEDUCTIONS['资质有效性'], '双证有效但尚未完成现场审核'),
    ('质量证据', 25, A_DEDUCTIONS['质量证据'], '报告在12个月内且样品通过；原材料COA仍属补充材料'),
    ('交付能力', 20, A_DEDUCTIONS['交付能力'], '单厂供货，备用产线切换需12小时'),
    ('财务与经营稳定性', 15, A_DEDUCTIONS['财务与经营稳定性'], '财务报表与信用报告待补齐'),
    ('合作与声誉', 15, A_DEDUCTIONS['合作与声誉'], '无本平台履约历史，仅有3家同业参考'),
    ('合计', 100, A_RISK_DEDUCTION, f'风险分=100−{A_RISK_DEDUCTION}={A_RISK_SCORE}；落入70~79档'),
], [24, 12, 12, 88])
ws = wb.create_sheet('首批限量测算')
fill_sheet(ws, '首批限量三重上限推导', ['控制项', '计算', '数量（包）', '说明'], [
    ('净缺口上限', f'{FORECAST_UNITS:,}+{SAFETY_RESERVE_UNITS:,}−{ON_HAND_UNITS:,}−{CONFIRMED_PRIMARY_UNITS:,}', SHORTAGE_UNITS, '不能超过真实缺口'),
    ('风险分档上限', f'{FORECAST_UNITS:,}×{CAP_RATIO_PCT_TXT}%', CAP_UNITS, f'风险分{A_RISK_SCORE}落70~79档'),
    ('产能窗口上限', f'{DAILY_CAPACITY:,}包/日×{PRODUCTION_DAYS}天×{YIELD_PCT_TXT}%', CAPACITY_UNITS, '2025-11-03~11-05三天排产'),
    ('首批核准量', f'min({SHORTAGE_UNITS:,},{CAP_UNITS:,},{CAPACITY_UNITS:,})', FIRST_BATCH_UNITS, '取三重上限最小值'),
    ('首批占预测', f'{FIRST_BATCH_UNITS:,}/{FORECAST_UNITS:,}', f'{pct1(FIRST_BATCH_UNITS, FORECAST_UNITS)}%', f'未突破{CAP_RATIO_PCT_TXT}%风险上限'),
    ('剩余缺口', f'{SHORTAGE_UNITS:,}−{FIRST_BATCH_UNITS:,}', RESIDUAL_SHORTAGE, f'由原供应商恢复量{PRIMARY_RECOVERY_UNITS:,}包覆盖'),
    ('覆盖缓冲', f'{TOTAL_COVERAGE:,}−{REQUIRED_WITH_SAFETY:,}', COVERAGE_BUFFER, '覆盖需求+安全库存后的余量'),
], [22, 48, 16, 66])
ws = wb.create_sheet('付款与保证金')
pay_rows = [(k, f'{v * 100:.0f}%', money(PAY_AMOUNTS[k]),
             '货到付款；验收前无预付款' if k == '到货验收合格后3个工作日内支付' else
             (f'{FINAL_COMPLETE_AT}材料归档通过后支付' if k == '完整材料复核通过后支付' else
              f'暂扣至{GUARANTEE_RELEASE_AT}；逾期停供或重大质量事件则冻结')) for k, v in PAY_SPLIT.items()]
fill_sheet(ws, '货到付款与质量保证金拆分', ['款项', '比例', '金额（元）', '支付/释放条件'], pay_rows +
           [('合计', '100%', money(FIRST_BATCH_VALUE), f'{FIRST_BATCH_UNITS:,}包×¥{UNIT_PRICE:.2f}={money(FIRST_BATCH_VALUE)}')],
           [34, 10, 16, 92])
ws = wb.create_sheet('到货验收与放行')
fill_sheet(ws, '入仓验收与放行规则', ['检验项', '验收规则', '不合格处置'], [
    ('关键安全缺陷', 'Critical=0', '整批拒收并立即停供评估'),
    ('主要缺陷', 'Major AQL 1.0', '超出则拒收或100%全检后让步评审'),
    ('轻微缺陷', 'Minor AQL 2.5', '超出则扣罚返工并暂停追加订单'),
    ('数量差异', '实收差异率≤±0.3%', '按实收合格数量结算'),
    ('批次追溯', '外箱批次号与留样记录100%一致', '不一致不得上架'),
    ('放行门禁', '验收合格数量才可进入双11库存分配', '未验收批次不得销售'),
], [24, 60, 62])
save(wb, ATT, '附件04_先行供货风险控制与订单测算.xlsx')

# ============ 附件05 事后补齐倒排与逾期停供条款 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '补齐倒排总表'
fill_sheet(ws, f'大促后{POST_DAYS}日补齐倒排（D0={CAMPAIGN_END.isoformat()} 24:00）',
           ['倒排节点', '截止时间', '动作', '验收口径'], POST_TIMELINE, [12, 26, 34, 92])
ws = wb.create_sheet('补齐责任矩阵')
fill_sheet(ws, 'CAND-A缺失补充材料责任矩阵', ['编号', '材料', '供应商动作', '内部复核动作', '最终截止'],
           [(cid, name, f'{POST_SUBMIT_AT}前提交签章版', f'{POST_REVIEW_AT}前完成复核补正', f'{FINAL_COMPLETE_AT}归档')
            for cid, name, st in SUPP_ITEMS if st == '缺失'], [8, 42, 44, 48, 28])
ws = wb.create_sheet('逾期停供条款')
fill_sheet(ws, '逾期停供与立即停供条款', ['触发情形', '触发时点', '系统/业务动作', '恢复条件'], [
    ('完整材料集未按期归档', FINAL_COMPLETE_AT, '自动停供：禁止新PO、冻结到货预约、停止补位库存追加', '补齐并复核通过后由采购+质量双签恢复'),
    ('D+5未提交缺失材料', POST_SUBMIT_AT, '黄色预警：采购经理每日催办并冻结追加配额', 'D+7前完成复核'),
    ('D+7复核仍未闭环', POST_REVIEW_AT, '红色预警：采购总监与质量负责人升级', 'D+10前归档'),
    ('材料造假/样品失败/重大质量处罚曝光', '任意时点', '立即停供并启动已售批次追溯；不适用补齐宽限', '原则上不恢复'),
    ('质量保证金释放条件未达成', GUARANTEE_RELEASE_AT, f'继续暂扣{money(GUARANTEE_AMOUNT)}', '材料归档+30天无关键客诉后释放'),
], [36, 24, 76, 52])
ws = wb.create_sheet('升级与验收机制')
fill_sheet(ws, '执行看板与验收机制', ['看板项', '频率', '责任角色', '达标口径'], [
    ('材料齐套率', '每日', '供应商准入经理', f'{FINAL_COMPLETE_AT}达{TOTAL_COUNT_TXT}'),
    ('缺失项 aging', '每日', '采购经理', 'D+5后不得新增缺失；D+7必须清零补正'),
    ('首批质量反馈', '每日', '质量工程师', 'Critical=0；批次追溯100%'),
    ('付款与保证金状态', '每周', '财务控制', f'{PAY_SPLIT_TXT}拆分与释放条件一致'),
    ('停供状态', '实时', '采购系统管理员', '逾期自动生效，不留手工绕过期'),
], [28, 12, 22, 76])
ws = wb.create_sheet('字段口径说明')
kv_sheet(ws, '关键口径说明', [
    ('最小材料集', f'先行供货前必须100%齐套的{len(MIN_ITEMS)}项材料；任何缺失均不得发条件PO。'),
    ('完整材料集', f'{len(MIN_ITEMS)}项最小材料+{len(SUPP_ITEMS)}项补充材料，共{TOTAL_MATERIAL_COUNT}项；大促后{POST_DAYS}日内补齐并归档。'),
    ('货到付款', f'验收前无预付款；验收合格后按{PAY_SPLIT_TXT}拆分结算与暂扣。'),
    ('逾期停供', f'{FINAL_COMPLETE_AT}未达到{TOTAL_COUNT_TXT}归档即自动禁止新PO与追加到货。'),
    ('一票否决', '样品失败、报告过期、重大处罚、证照范围不符、材料造假；不适用简化流程豁免。'),
])
save(wb, ATT, '附件05_事后补齐倒排与逾期停供条款.xlsx')

# ============ 交付物：快速通道材料收集方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '方案总览与时间窗'
fill_sheet(ws, f'{BRAND} · 双11紧急补位供应商快速通道材料收集方案',
           ['模块', '结论', '关键数字/截止', '勾稽'], [
    ('触发', '满足快速通道启用条件', f'缺口{SHORTAGE_UNITS:,}包，占预测{pct1(SHORTAGE_UNITS, FORECAST_UNITS)}%', '阈值≥30%'),
    ('入选供应商', SUPPLIER_A, f'最小材料{MIN_COUNT_TXT}；字段{FIELD_COUNT_TXT}；风险分{A_RISK_SCORE}', '其余3家均触发硬否决'),
    ('首批核准量', f'{FIRST_BATCH_UNITS:,}包', f'min({SHORTAGE_UNITS:,}缺口,{CAP_UNITS:,}风险上限,{CAPACITY_UNITS:,}产能上限)', f'占预测{FIRST_BATCH_PCT_TXT}%'),
    ('大促前到货', f'{ARRIVAL_AT}前到仓', f'{INSPECT_AT}验收完成，{ALLOC_LOCK_AT}库存锁定', f'{CAMPAIGN_START_AT}开售'),
    ('完整材料补齐', f'{FINAL_COMPLETE_AT}前{TOTAL_COUNT_TXT}归档', f'C2/C5/C6/C7于{POST_SUBMIT_AT}提交、{POST_REVIEW_AT}复核闭环', f'大促后{POST_DAYS}日内'),
    ('逾期后果', '自动停供', '禁新PO、冻结到货预约、停止追加配额', '质量保证金同步冻结'),
], [20, 36, 58, 52])
ws = wb.create_sheet('适用性与边界判定')
fill_sheet(ws, '候选供应商适用性与边界判定', ['候选ID', '供应商', '关键事实', '硬否决原因', '最终判定'],
           [(c['id'], c['name'],
             f"报告{c['report_date'].isoformat()}；样品{c['sample']}；材料{c['complete_count']}/{len(MIN_ITEMS)}；产能{c['daily_capacity']:,}包/日",
             c['hard_fail'], c['decision']) for c in CANDIDATES], [10, 30, 58, 58, 20])
ws = wb.create_sheet('材料收集矩阵')
mat2 = [(mid, name, '最小材料集', '、'.join(fields), MIN_SUBMIT_AT) for mid, name, fields, _ in MIN_ITEMS]
mat2 += [(cid, name, '完整材料集补充', st, f'{FINAL_COMPLETE_AT}归档') for cid, name, st in SUPP_ITEMS]
fill_sheet(ws, f'{TOTAL_MATERIAL_COUNT}项材料收集矩阵（{len(MIN_ITEMS)}项先行+{len(SUPP_ITEMS)}项事后补齐）', ['编号', '材料', '集合', '字段/当前状态', '截止'],
           mat2, [8, 42, 22, 78, 28])
ws = wb.create_sheet('字段完整性校验')
fill_sheet(ws, '字段级完整性与缺失项清单', ['对象', '已齐', '应齐', '结论', '缺失项/异常'],
           [(SUPPLIER_A, f'{MIN_FIELD_TOTAL}字段', f'{MIN_FIELD_TOTAL}字段', '最小材料集100%齐套', '无'),
            (SUPPLIER_A, f'{INITIAL_COMPLETE_TOTAL}项', f'{TOTAL_MATERIAL_COUNT}项', f'完整材料集当前{INITIAL_COMPLETE_PCT_TXT}%', '；'.join(SUPP_MISSING_NAMES))]
           + [(c['id'], f"{c['complete_count']}项", f'{len(MIN_ITEMS)}项', c['decision'], c['hard_fail']) for c in CANDIDATES[1:]],
           [32, 14, 14, 28, 88])
ws = wb.create_sheet('首批供货风险控制')
fill_sheet(ws, '首批限量、付款与保证金勾稽', ['控制项', '计算', '结果', '控制解释'], [
    ('净缺口', f'{FORECAST_UNITS:,}+{SAFETY_RESERVE_UNITS:,}−{ON_HAND_UNITS:,}−{CONFIRMED_PRIMARY_UNITS:,}', f'{SHORTAGE_UNITS:,}包', f'缺口占预测{SHORTAGE_PCT_TXT}%'),
    ('风险上限', f'{FORECAST_UNITS:,}×{CAP_RATIO_PCT_TXT}%', f'{CAP_UNITS:,}包', f'风险分{A_RISK_SCORE}落70~79档'),
    ('产能上限', f'{DAILY_CAPACITY:,}×{PRODUCTION_DAYS}×{YIELD_PCT_TXT}%', f'{CAPACITY_UNITS:,}包', '三天生产窗口'),
    ('首批核准', '三重上限取最小', f'{FIRST_BATCH_UNITS:,}包', f'占预测{FIRST_BATCH_PCT_TXT}%'),
    ('首批货值', f'{FIRST_BATCH_UNITS:,}×¥{UNIT_PRICE:.2f}', money(FIRST_BATCH_VALUE), '按全额验收口径'),
    ('验收后支付', f'{PAY_ACCEPT_PCT_TXT}%', money(PAY_AMOUNTS['到货验收合格后3个工作日内支付']), '货到付款，验收前无预付款'),
    ('材料复核后支付', f'{PAY_MATERIAL_PCT_TXT}%', money(PAY_AMOUNTS['完整材料复核通过后支付']), '完整材料复核通过后支付'),
    ('质量保证金', f'{GUARANTEE_PCT_TXT}%', money(GUARANTEE_AMOUNT), f'暂扣至{GUARANTEE_RELEASE_AT}'),
    ('剩余缺口', f'{SHORTAGE_UNITS:,}−{FIRST_BATCH_UNITS:,}', f'{RESIDUAL_SHORTAGE:,}包', f'原供应商恢复{PRIMARY_RECOVERY_UNITS:,}包覆盖，缓冲{COVERAGE_BUFFER:,}包'),
], [22, 48, 20, 76])
ws = wb.create_sheet('事后补齐倒排')
fill_sheet(ws, f'大促后{POST_DAYS}日补齐倒排', ['节点', '截止时间', '动作', '验收口径'], POST_TIMELINE,
           [12, 26, 36, 94])
ws = wb.create_sheet('停供条款与执行看板')
fill_sheet(ws, '停供条款与执行看板', ['条款/看板项', '触发/频率', '动作', '恢复/达标口径'], [
    ('最终逾期停供', f'{FINAL_COMPLETE_AT}未达到{TOTAL_COUNT_TXT}', '禁新PO、冻结到货预约、停止追加配额', '补齐并复核通过后采购+质量双签恢复'),
    ('立即停供', '材料造假/样品失败/重大处罚曝光', '停供并追溯已售批次', '原则上不恢复'),
    ('保证金冻结', '逾期或重大质量事件', f'冻结{money(GUARANTEE_AMOUNT)}', '归档+30天无关键客诉后释放'),
    ('材料齐套率', '每日', f'准入经理更新{TOTAL_MATERIAL_COUNT}项矩阵', f'{FINAL_COMPLETE_AT}达100%'),
    ('质量反馈', '每日', 'Critical=0、批次追溯100%', '异常即停供评估'),
    ('付款状态', '每周', f'核对{PAY_SPLIT_TXT}拆分', '不得提前付款或提前释放保证金'),
], [30, 34, 70, 58])
save(wb, DEL, '双11紧急补位供应商快速通道材料收集方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('scenario', OrderedDict([('brand', BRAND), ('product', PRODUCT), ('trigger_at', TRIGGER_AT),
                              ('campaign_start', CAMPAIGN_START.isoformat()), ('campaign_end', CAMPAIGN_END.isoformat()),
                              ('days_to_campaign', DAYS_TO_CAMPAIGN), ('campaign_days', CAMPAIGN_DAYS),
                              ('post_completion_days', POST_DAYS), ('final_complete_deadline', FINAL_COMPLETE_AT)])),
    ('demand_supply', OrderedDict([('forecast_units', FORECAST_UNITS), ('on_hand_units', ON_HAND_UNITS),
                                    ('confirmed_primary_units', CONFIRMED_PRIMARY_UNITS), ('safety_reserve_units', SAFETY_RESERVE_UNITS),
                                    ('shortage_units', SHORTAGE_UNITS), ('shortage_share_pct', pct1(SHORTAGE_UNITS, FORECAST_UNITS)),
                                    ('primary_recovery_units', PRIMARY_RECOVERY_UNITS), ('residual_shortage_units', RESIDUAL_SHORTAGE),
                                    ('coverage_buffer_units', COVERAGE_BUFFER)])),
    ('risk_order', OrderedDict([('risk_score_A', A_RISK_SCORE), ('risk_deduction_A', A_RISK_DEDUCTION),
                                 ('cap_ratio', CAP_RATIO), ('risk_cap_units', CAP_UNITS),
                                 ('daily_capacity', DAILY_CAPACITY), ('production_days', PRODUCTION_DAYS), ('usable_yield', USABLE_YIELD),
                                 ('capacity_units', CAPACITY_UNITS), ('first_batch_units', FIRST_BATCH_UNITS),
                                 ('first_batch_share_pct', pct1(FIRST_BATCH_UNITS, FORECAST_UNITS)),
                                 ('unit_price_yuan', UNIT_PRICE), ('first_batch_value_yuan', round(FIRST_BATCH_VALUE, 2)),
                                 ('pay_after_accept_yuan', round(PAY_AMOUNTS['到货验收合格后3个工作日内支付'], 2)),
                                 ('pay_after_materials_yuan', round(PAY_AMOUNTS['完整材料复核通过后支付'], 2)),
                                 ('guarantee_yuan', round(GUARANTEE_AMOUNT, 2)),
                                 ('guarantee_release_at', GUARANTEE_RELEASE_AT)])),
    ('materials', OrderedDict([('minimum_set_count', len(MIN_ITEMS)), ('supplement_set_count', len(SUPP_ITEMS)),
                                ('total_material_count', TOTAL_MATERIAL_COUNT), ('minimum_required_fields', MIN_FIELD_TOTAL),
                                ('selected_min_complete', SELECTED['complete_count']),
                                ('selected_initial_complete_total', INITIAL_COMPLETE_TOTAL),
                                ('supplement_complete', SUPP_COMPLETE), ('supplement_missing', SUPP_MISSING),
                                ('supplement_missing_names', SUPP_MISSING_NAMES)])),
    ('candidates', OrderedDict((c['id'], OrderedDict([('name', c['name']), ('min_complete', c['complete_count']),
                                                        ('report_date', c['report_date'].isoformat()), ('sample', c['sample']),
                                                        ('hard_fail', c['hard_fail']), ('decision', c['decision'])])) for c in CANDIDATES)),
    ('timeline', OrderedDict([('pre_promotion', PRE_TIMELINE), ('post_completion', POST_TIMELINE)])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; first_batch', FIRST_BATCH_UNITS, 'shortage', SHORTAGE_UNITS, 'risk', A_RISK_SCORE)
