#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467602030372 记录供应商准入结论（P1 meta_hit=true）
# 场景：棉朵BloomBaby保税仓物流服务商年度复评不通过、退出程序与切换新服务商联动。
# 原始月度与库存数据为本题输入；所有指标、得分、移交量、日期、退款额均由本脚本重算并断言。

import json
import os
import sys
from datetime import date, timedelta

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

TID = '7709037467602030372'
BASE_DATE = date(2025, 11, 5)
CUTOVER = date(2025, 12, 1)
EVAL_START = '2024-11-01'
EVAL_END = '2025-10-31'
INCUMBENT = '澜桥保税物流（杭州）有限公司'
INCUMBENT_CODE = 'LSP-BW01'
SUCCESSOR = '启澄跨境供应链（宁波）有限公司'
SUCCESSOR_CODE = 'LSP-BW02'
REVIEW_ID = 'REV-LSP-2025-01'
APPROVAL_ID = 'APV-REV-2025-001'
DAILY_CAPACITY = 8000
SUCCESSOR_CAPACITY = 9000

MONTHS = ['2024-11', '2024-12', '2025-01', '2025-02', '2025-03', '2025-04',
          '2025-05', '2025-06', '2025-07', '2025-08', '2025-09', '2025-10']
SHIPMENTS = [15000, 14000, 16000, 17000, 18000, 19000, 20000, 21000, 22000, 23000, 25000, 30000]
DELIVERED = [14580, 13580, 15488, 16422, 17370, 18316, 19260, 20202, 21142, 22080, 23950, 29010]
ONTIME = [13632, 12657, 14404, 15190, 16015, 16851, 17681, 18485, 19282, 20093, 21675, 26535]
PIECES = [x * 255 // 100 for x in SHIPMENTS]
DAMAGED = [107, 104, 122, 134, 147, 160, 173, 187, 202, 217, 242, 286]
BILL_LINES = [1125, 1050, 1200, 1275, 1350, 1425, 1500, 1575, 1650, 1725, 1875, 2250]
BILL_ERRORS = [7, 7, 8, 9, 9, 10, 11, 12, 13, 14, 16, 14]

EVIDENCE = [
    ('WMS出库流水', 12, 12, '逐月出库单量、件数与SKU'),
    ('妥投轨迹导出', 12, 12, '签收/异常节点与签收时间'),
    ('破损理赔台账', 12, 12, '破损件数、照片索引与理赔状态'),
    ('账单行明细', 12, 12, '账单行、差错行与冲抵状态'),
    ('海关账册导出', 12, 12, '账册结余、核注清单与调整单'),
]

# SKU、品名、实物盘点、质量封存、临期退运、WMS差异、海关账册差异
INVENTORY_INPUT = [
    ('NF-900g', '臻护婴儿奶粉900g', 18400, 120, 600, 6, 12),
    ('DB-NB01', '云朵Air纸尿裤NB码', 16200, 180, 0, 0, 0),
    ('FW-80', '云柔婴儿湿巾80抽', 12800, 150, 300, 0, 6),
    ('BF-150', '防胀气奶瓶150ml', 7200, 80, 120, 0, 0),
    ('SC-250', '吸管杯250ml', 6400, 70, 100, 0, 0),
    ('BS-300', '婴儿洗发沐浴300ml', 5600, 60, 240, 0, 0),
    ('CM-50', '护臀膏50ml', 4800, 90, 180, 0, 0),
    ('SW-60', '婴儿感统球60cm', 3600, 50, 60, 0, 0),
]

INTRANSIT = [
    ('TI-REL', '天猫国际', '已放行在途', 268, '旧服务商继续派送；每日17:00回传异常清单'),
    ('TI-INSP', '天猫国际', '海关查验/待放行', 74, 'D-12随清单锁定；D-10资料包移交新服务商关务组'),
    ('TI-WAIT', '天猫国际', '仓内待出库', 141, 'D-12锁定波次；D日起由新服务商出库'),
    ('JD-REL', '京东国际', '已放行在途', 203, '旧服务商继续派送；每日17:00回传异常清单'),
    ('JD-INSP', '京东国际', '海关查验/待放行', 51, 'D-12随清单锁定；D-10资料包移交新服务商关务组'),
    ('JD-WAIT', '京东国际', '仓内待出库', 92, 'D-12锁定波次；D日起由新服务商出库'),
    ('WX-REL', '微信小程序跨境店', '已放行在途', 151, '旧服务商继续派送；每日17:00回传异常清单'),
    ('WX-INSP', '微信小程序跨境店', '海关查验/待放行', 38, 'D-12随清单锁定；D-10资料包移交新服务商关务组'),
    ('WX-WAIT', '微信小程序跨境店', '仓内待出库', 69, 'D-12锁定波次；D日起由新服务商出库'),
    ('DY-REL', '抖音全球购', '已放行在途', 120, '旧服务商继续派送；每日17:00回传异常清单'),
    ('DY-INSP', '抖音全球购', '海关查验/待放行', 26, 'D-12随清单锁定；D-10资料包移交新服务商关务组'),
    ('DY-WAIT', '抖音全球购', '仓内待出库', 51, 'D-12锁定波次；D日起由新服务商出库'),
]

VOTES = [
    ('供应链经理', '同意不通过', '加权得分67.0且时效红线触发'),
    ('跨境物流经理', '同意不通过', '旺季破损率0.340%且10月破损286件'),
    ('财务结算经理', '同意不通过', '账单差错率0.722%且赔付未闭环'),
    ('关务合规委员', '同意不通过', '同意退出但要求海关账册差异先归零'),
    ('客服体验负责人', '弃权', '建议保留30天观察期；不反对评审证据'),
]

READINESS = [
    ('G1', '合同与价格附录', '新服务商合同及价格附录已签署', 1, 1, '项', '须D-18前完成'),
    ('G2', '海关备案资料', '备案资料8项已齐，预审通过，待正式受理', 8, 8, '项', '须D-12前受理'),
    ('G3', 'WMS/OMS接口联测', '接口联测用例通过率须100%', 45, 42, '用例', '3个缺陷须D-11前关闭'),
    ('G4', '操作班组到岗', '保税仓操作班组到岗人数', 30, 28, '人', '2个缺口须D-6前补齐'),
    ('G5', '峰值移仓能力', '新服务商峰值移仓能力（件/日）', DAILY_CAPACITY, SUCCESSOR_CAPACITY, '件/日', '不得低于8,000件/日'),
]

DEPOSIT_ITEMS = [
    ('PRIN', '履约保证金本金', 500000.0, '本金', '合同LSP-HT-2024-038第12.2条'),
    ('DED-01', '2025年破损赔付确认额', 38600.0, '扣减', '破损理赔台账已双方签认'),
    ('DED-02', '账单差错冲抵金额', 12480.0, '扣减', '2025-07~2025-10差错账单冲抵'),
    ('DED-03', '时效违约扣款', 9000.0, '扣减', 'Q3时效SLA违约条款第9.4条'),
]

CUSTOMS_ITEMS = [
    ('CUS-01', '跨境电子商务仓储企业备案主体', '澜桥保税物流→启澄跨境供应链', '海关备案变更申请', 'D-12前受理，D-1前办结'),
    ('CUS-02', '保税仓仓库编码与库位映射', 'BW-HZ-03仓位主数据同步', '库位映射表', 'D-11前完成'),
    ('CUS-03', '电子账册结余调整', '18件账实差异归零', '调整单ADJ-C01/C02', 'D-12前海关确认'),
    ('CUS-04', '核注清单未结项', '189票查验/待放行订单资料移交', '查验资料包', 'D-12锁定清单，D-10前完成资料移交'),
    ('CUS-05', '新服务商卡控权限', '新WMS与海关辅助管理系统连接', '联测回执', 'D-1前开通'),
]

RULES = [
    ('RV-01', '评价范围', '评价期2024-11-01~2025-10-31；对象为保税仓物流服务商LSP-BW01；KPI只取保税仓出库与账单口径', '评价期完整12个月'),
    ('RV-02', '妥投率', '妥投率=妥投订单÷出库订单×100%；分档：≥98=100，97~<98=90，96~<97=78，95~<96=62，<95=0；权重30%；红线<95%', '30%'),
    ('RV-03', '破损率', '破损率=破损件数÷出库件数×100%；分档：≤0.20=100，>0.20~≤0.30=80，>0.30~≤0.40=65，>0.40~≤0.60=40，>0.60=0；权重25%；红线>0.30%', '25%'),
    ('RV-04', '时效达成率', '时效达成率=时效内妥投订单÷妥投订单×100%；分档：≥96=100，94~<96=85，92~<94=70，90~<92=55，<90=0；权重25%；红线<92%', '25%'),
    ('RV-05', '账单差错率', '账单差错率=差错账单行÷账单总行数×100%；分档：≤0.30=100，>0.30~≤0.50=85，>0.50~≤0.80=68，>0.80~≤1.20=40，>1.20=0；权重20%；红线>0.80%', '20%'),
    ('RV-06', '加权得分', '加权得分=Σ(单项得分×权重)；权重合计100%；得分保留1位小数', '<80为不通过'),
    ('RV-07', '不通过判定链', '证据完整率须100%；加权得分<80或任一KPI红线触发即判年度复评不通过；两类条件同时触发时在结论中逐项列明', '证据100%+红线逐项列明'),
    ('RV-08', '评审会表决', '评审委员5人；不通过议案须≥4票同意，且关务合规委员不得投反对；弃权不计入同意票', '≥4/5且关务不反对'),
    ('RV-09', '退出倒排', '以新服务商切换日D为倒排基准：D-18通知并冻结新入库；D-13完成盘点勾稽；D-12海关变更受理并锁定在途单；D-10启动移仓并完成查验资料移交；D-1完成库存转移；D+15完成最终对账', '营业日倒排'),
    ('RV-10', '切换联动门禁', '新服务商合同、海关受理、WMS/OMS联测、班组到岗、峰值能力五项全部达标才允许D日切换；任何一项未达标须启动应急方案', '五项门禁'),
    ('RV-11', '输出要求', '交付xlsx须含复评结论登记、KPI得分卡、退出倒排计划、切换联动时序、库存与在途移交、海关保证金勾稽、校验说明七表；登记表按RF-01~12逐字段填写', '七表+RF-01~12'),
]


def pct(n, d):
    return n / d * 100


def score_delivery(x):
    if x >= 98:
        return 100
    if x >= 97:
        return 90
    if x >= 96:
        return 78
    if x >= 95:
        return 62
    return 0


def score_damage(x):
    if x <= 0.20:
        return 100
    if x <= 0.30:
        return 80
    if x <= 0.40:
        return 65
    if x <= 0.60:
        return 40
    return 0


def score_timeliness(x):
    if x >= 96:
        return 100
    if x >= 94:
        return 85
    if x >= 92:
        return 70
    if x >= 90:
        return 55
    return 0


def score_billing(x):
    if x <= 0.30:
        return 100
    if x <= 0.50:
        return 85
    if x <= 0.80:
        return 68
    if x <= 1.20:
        return 40
    return 0


def add_bd(d, n):
    cur = d
    step = 1 if n >= 0 else -1
    for _ in range(abs(n)):
        cur += timedelta(days=step)
        while cur.weekday() >= 5:
            cur += timedelta(days=step)
    return cur


def bd_range(start, end):
    out = []
    cur = start
    while cur <= end:
        if cur.weekday() < 5:
            out.append(cur)
        cur += timedelta(days=1)
    return out


def fdate(d):
    return d.isoformat()


def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def compute_model():
    total_ship = sum(SHIPMENTS)
    total_delivered = sum(DELIVERED)
    total_ontime = sum(ONTIME)
    total_pieces = sum(PIECES)
    total_damaged = sum(DAMAGED)
    total_bill_lines = sum(BILL_LINES)
    total_bill_errors = sum(BILL_ERRORS)

    delivery_rate = pct(total_delivered, total_ship)
    damage_rate = pct(total_damaged, total_pieces)
    timeliness_rate = pct(total_ontime, total_delivered)
    billing_error_rate = pct(total_bill_errors, total_bill_lines)

    metrics = [
        {
            'code': 'KPI-01', 'name': '妥投率', 'value': delivery_rate,
            'num': total_delivered, 'den': total_ship, 'unit': '%', 'weight': 0.30,
            'score': score_delivery(delivery_rate), 'redline': delivery_rate < 95,
            'target': '≥98%=满分；红线<95%', 'formula': '妥投订单÷出库订单',
        },
        {
            'code': 'KPI-02', 'name': '破损率', 'value': damage_rate,
            'num': total_damaged, 'den': total_pieces, 'unit': '%', 'weight': 0.25,
            'score': score_damage(damage_rate), 'redline': damage_rate > 0.30,
            'target': '≤0.20%=满分；红线>0.30%', 'formula': '破损件数÷出库件数',
        },
        {
            'code': 'KPI-03', 'name': '时效达成率', 'value': timeliness_rate,
            'num': total_ontime, 'den': total_delivered, 'unit': '%', 'weight': 0.25,
            'score': score_timeliness(timeliness_rate), 'redline': timeliness_rate < 92,
            'target': '≥96%=满分；红线<92%', 'formula': '时效内妥投÷妥投订单',
        },
        {
            'code': 'KPI-04', 'name': '账单差错率', 'value': billing_error_rate,
            'num': total_bill_errors, 'den': total_bill_lines, 'unit': '%', 'weight': 0.20,
            'score': score_billing(billing_error_rate), 'redline': billing_error_rate > 0.80,
            'target': '≤0.30%=满分；红线>0.80%', 'formula': '差错账单行÷账单总行数',
        },
    ]
    for m in metrics:
        m['weighted'] = round(m['score'] * m['weight'], 2)
    weighted_score = round(sum(m['weighted'] for m in metrics), 1)
    redlines = [m['name'] for m in metrics if m['redline']]

    evidence_required = sum(x[1] for x in EVIDENCE)
    evidence_received = sum(x[2] for x in EVIDENCE)
    evidence_rate = pct(evidence_received, evidence_required)

    inventory = []
    for sku, name, physical, hold, near, wms_delta, customs_delta in INVENTORY_INPUT:
        transferable = physical - hold - near
        inventory.append({
            'sku': sku, 'name': name, 'physical': physical, 'hold': hold, 'near': near,
            'transferable': transferable, 'wms': physical + wms_delta,
            'customs': physical + customs_delta, 'wms_delta': wms_delta,
            'customs_delta': customs_delta,
        })
    inv_total = sum(x['physical'] for x in inventory)
    inv_hold = sum(x['hold'] for x in inventory)
    inv_near = sum(x['near'] for x in inventory)
    inv_transfer = sum(x['transferable'] for x in inventory)
    inv_wms = sum(x['wms'] for x in inventory)
    inv_customs = sum(x['customs'] for x in inventory)
    inv_exceptions = inv_hold + inv_near

    transfer_start = add_bd(CUTOVER, -10)
    transfer_end = add_bd(CUTOVER, -1)
    transfer_days = bd_range(transfer_start, transfer_end)
    base = inv_transfer // len(transfer_days)
    rem = inv_transfer % len(transfer_days)
    day_targets = [base + (1 if i < rem else 0) for i in range(len(transfer_days))]
    transfer_lines = []
    sku_remaining = [(x['sku'], x['name'], x['transferable']) for x in inventory]
    sku_idx = 0
    for i, (d, target) in enumerate(zip(transfer_days, day_targets), 1):
        left = target
        while left > 0:
            sku, name, qty = sku_remaining[sku_idx]
            take = min(qty, left)
            transfer_lines.append({
                'batch': f'TRF-{i:02d}', 'date': d, 'sku': sku, 'name': name, 'qty': take,
            })
            left -= take
            qty -= take
            sku_remaining[sku_idx] = (sku, name, qty)
            if qty == 0:
                sku_idx += 1
    transfer_by_day = {}
    for line in transfer_lines:
        transfer_by_day.setdefault(line['batch'], {'date': line['date'], 'qty': 0, 'skus': []})
        transfer_by_day[line['batch']]['qty'] += line['qty']
        transfer_by_day[line['batch']]['skus'].append(f"{line['sku']}×{line['qty']}")
    required_days = -(-inv_transfer // DAILY_CAPACITY)
    capacity_total = DAILY_CAPACITY * len(transfer_days)
    capacity_util = pct(inv_transfer, capacity_total)

    transit_total = sum(x[3] for x in INTRANSIT)
    transit_by_status = {}
    for _, _, status, cnt, _ in INTRANSIT:
        transit_by_status[status] = transit_by_status.get(status, 0) + cnt

    adjustments = {
        'ADJ-W01': ('WMS重复入库冲销', 6, 'NF-900g'),
        'ADJ-C01': ('海关账册破损核减', 12, 'NF-900g'),
        'ADJ-C02': ('海关账册临期退运核减', 6, 'FW-80'),
    }
    adj_wms = sum(x[1] for x in adjustments.values() if x[0].startswith('WMS'))
    adj_customs = sum(x[1] for x in adjustments.values() if x[0].startswith('海关'))
    wms_after = inv_wms - adj_wms
    customs_after = inv_customs - adj_customs

    yes_votes = sum(1 for x in VOTES if x[1] == '同意不通过')
    abstain = sum(1 for x in VOTES if x[1] == '弃权')
    customs_vote = next(x for x in VOTES if x[0] == '关务合规委员')[1]
    vote_valid = yes_votes >= 4 and customs_vote != '反对'

    principal = sum(x[2] for x in DEPOSIT_ITEMS if x[3] == '本金')
    deductions = sum(x[2] for x in DEPOSIT_ITEMS if x[3] == '扣减')
    refund = principal - deductions
    deposit_due = CUTOVER + timedelta(days=45)
    deposit_target = deposit_due - timedelta(days=3)

    readiness = []
    for code, name, desc, target, actual, unit, requirement in READINESS:
        if code == 'G3':
            gap = target - actual
            rate = pct(actual, target)
            status = '未达标→D-11前关闭3个缺陷'
        elif code == 'G4':
            gap = target - actual
            rate = pct(actual, target)
            status = '未达标→D-6前补齐2人'
        else:
            gap = max(target - actual, 0)
            rate = pct(actual, target)
            status = '达标' if gap == 0 else '未达标'
        readiness.append({
            'code': code, 'name': name, 'desc': desc, 'target': target, 'actual': actual,
            'unit': unit, 'gap': gap, 'rate': rate, 'status': status, 'requirement': requirement,
        })
    capacity_headroom = pct(SUCCESSOR_CAPACITY - DAILY_CAPACITY, DAILY_CAPACITY)
    damage_claim = next(x[2] for x in DEPOSIT_ITEMS if x[0] == 'DED-01')
    billing_offset = next(x[2] for x in DEPOSIT_ITEMS if x[0] == 'DED-02')
    sla_penalty = next(x[2] for x in DEPOSIT_ITEMS if x[0] == 'DED-03')
    released_cnt = transit_by_status['已放行在途']
    inspection_cnt = transit_by_status['海关查验/待放行']
    waiting_cnt = transit_by_status['仓内待出库']

    timeline = [
        ('D-18', add_bd(CUTOVER, -18), '复评结论审批并通知旧服务商', '冻结新入库预约；启动退出程序', '供应链经理+关务合规'),
        ('D-17', add_bd(CUTOVER, -17), '联合切换指挥组成立', '旧服务商/新服务商/关务/财务每日17:00看板', '跨境物流经理'),
        ('D-15', add_bd(CUTOVER, -15), '全量库存盘点启动', '按SKU盘点实物、WMS、海关账册三层余额', '仓储主管'),
        ('D-13', add_bd(CUTOVER, -13), '盘点与差异勾稽完成', f'实物{inv_total:,}件；WMS与海关差异调整单开具', '仓储主管+关务'),
        ('D-12', add_bd(CUTOVER, -12), '海关备案变更受理并锁定在途单', f'ADJ-C01/C02海关确认；新服务商备案申请受理；{transit_total:,}票分层清单冻结', '关务合规委员'),
        ('D-11', add_bd(CUTOVER, -11), 'WMS/OMS联测门禁关闭', '45个用例100%通过；3个缺陷清零', 'IT接口负责人'),
        ('D-10', add_bd(CUTOVER, -10), '启动移仓并完成查验资料移交', f'首批库存移仓；{inspection_cnt:,}票查验资料包移交新服务商关务组', '切换指挥组'),
        ('D-6', add_bd(CUTOVER, -6), '新服务商班组补齐', f'30/30到岗；峰值能力{SUCCESSOR_CAPACITY:,}件/日验证', '新服务商运营经理'),
        ('D-5', add_bd(CUTOVER, -5), '异常库存处置文书完成', f'质量封存{inv_hold:,}件销毁、临期{inv_near:,}件退运文书齐', '质量负责人'),
        ('D-3', add_bd(CUTOVER, -3), '切换演练与尾部订单预案确认', f'已放行{released_cnt:,}票旧服务商继续派送；查验{inspection_cnt:,}票联合跟进', '跨境物流经理'),
        ('D-1', add_bd(CUTOVER, -1), '库存移仓完成', f'{inv_transfer:,}件完成移仓；旧WMS结转为零、新WMS一致', '仓储主管+关务'),
        ('D', CUTOVER, '新服务商全量切换', f'仓内待出库{waiting_cnt:,}票由新服务商履约；旧服务商仅保留尾部派送', '供应链经理'),
        ('D+5', add_bd(CUTOVER, 5), '尾部订单阶段关闭', f'已放行在途{released_cnt:,}票关闭率目标≥95%', '客服体验负责人'),
        ('D+10', add_bd(CUTOVER, 10), '查验与异常订单闭环检查', f'查验/待放行{inspection_cnt:,}票状态闭环或升级海关协调', '关务合规委员'),
        ('D+15', add_bd(CUTOVER, 15), '最终对账单签署', f'账单差错冲抵{billing_offset:,.0f}元、赔付{damage_claim:,.0f}元、违约扣款{sla_penalty:,.0f}元确认', '财务结算经理'),
        ('D+45自然日', deposit_due, '保证金退款合同截止日', f'应退{refund:,.0f}元；内部目标{fdate(deposit_target)}前到账', '财务结算经理'),
    ]

    return {
        'metrics': metrics, 'weighted_score': weighted_score, 'redlines': redlines,
        'evidence_required': evidence_required, 'evidence_received': evidence_received,
        'evidence_rate': evidence_rate, 'inventory': inventory, 'inv_total': inv_total,
        'inv_hold': inv_hold, 'inv_near': inv_near, 'inv_transfer': inv_transfer,
        'inv_exceptions': inv_exceptions, 'inv_wms': inv_wms, 'inv_customs': inv_customs,
        'wms_after': wms_after, 'customs_after': customs_after, 'adjustments': adjustments,
        'transfer_start': transfer_start, 'transfer_end': transfer_end, 'transfer_days': transfer_days,
        'transfer_lines': transfer_lines, 'transfer_by_day': transfer_by_day,
        'required_days': required_days, 'capacity_total': capacity_total, 'capacity_util': capacity_util,
        'transit_total': transit_total, 'transit_by_status': transit_by_status,
        'yes_votes': yes_votes, 'abstain': abstain, 'vote_valid': vote_valid,
        'principal': principal, 'deductions': deductions, 'refund': refund,
        'damage_claim': damage_claim, 'billing_offset': billing_offset, 'sla_penalty': sla_penalty,
        'deposit_due': deposit_due, 'deposit_target': deposit_target,
        'readiness': readiness, 'capacity_headroom': capacity_headroom, 'timeline': timeline,
        'totals': {
            'shipments': total_ship, 'delivered': total_delivered, 'ontime': total_ontime,
            'pieces': total_pieces, 'damaged': total_damaged,
            'bill_lines': total_bill_lines, 'bill_errors': total_bill_errors,
        },
    }


def assert_model(m):
    t = m['totals']
    assert t['shipments'] == 240000
    assert t['delivered'] == 231400
    assert t['ontime'] == 212500
    assert t['pieces'] == 612000
    assert t['damaged'] == 2081
    assert t['bill_lines'] == 18000
    assert t['bill_errors'] == 130
    assert round(m['metrics'][0]['value'], 3) == 96.417
    assert round(m['metrics'][1]['value'], 3) == 0.340
    assert round(m['metrics'][2]['value'], 3) == 91.832
    assert round(m['metrics'][3]['value'], 3) == 0.722
    assert [x['score'] for x in m['metrics']] == [78, 65, 55, 68]
    assert m['weighted_score'] == 67.0
    assert m['redlines'] == ['破损率', '时效达成率']
    assert m['evidence_rate'] == 100.0
    assert m['yes_votes'] == 4 and m['abstain'] == 1 and m['vote_valid']
    assert m['inv_total'] == 75000
    assert m['inv_hold'] == 800 and m['inv_near'] == 1600
    assert m['inv_transfer'] == 72600
    assert m['inv_transfer'] + m['inv_exceptions'] == m['inv_total']
    assert len(m['transfer_days']) == 10
    assert sum(x['qty'] for x in m['transfer_lines']) == m['inv_transfer']
    assert sum(x['qty'] for x in m['transfer_lines'] if x['batch'] == 'TRF-01') == 7260
    assert all(v['qty'] <= DAILY_CAPACITY for v in m['transfer_by_day'].values())
    assert m['required_days'] == 10
    assert m['capacity_total'] == 80000
    assert m['transit_total'] == 1284
    assert m['transit_by_status'] == {'已放行在途': 742, '海关查验/待放行': 189, '仓内待出库': 353}
    assert m['inv_wms'] == 75006 and m['inv_customs'] == 75018
    assert m['wms_after'] == 75000 and m['customs_after'] == 75000
    assert m['principal'] == 500000.0
    assert m['deductions'] == 60080.0
    assert m['refund'] == 439920.0
    assert add_bd(CUTOVER, -18) == BASE_DATE
    assert m['transfer_start'] == date(2025, 11, 17)
    assert m['transfer_end'] == date(2025, 11, 28)
    assert m['deposit_due'] == date(2026, 1, 15)
    assert m['deposit_target'] == date(2026, 1, 12)
    assert round(m['capacity_util'], 1) == 90.8
    assert round(m['capacity_headroom'], 1) == 12.5


def build_attachment1():
    wb, ws = new_book()
    ws.title = '复评与退出规则'
    rows = [(a, b, c, d) for a, b, c, d in RULES]
    write_table(ws, '棉朵BloomBaby · 保税仓物流服务商年度复评规则（RV-01~11，唯一判定依据）',
                ['规则编号', '规则名称', '判定口径', '阈值/要求'], rows, [10, 18, 105, 24])

    ws = wb.create_sheet('指标权重与分档')
    rows = [
        ('KPI-01', '妥投率', '妥投订单÷出库订单', '30%', '≥98=100；97~<98=90；96~<97=78；95~<96=62；<95=0', '红线<95%'),
        ('KPI-02', '破损率', '破损件数÷出库件数', '25%', '≤0.20=100；>0.20~≤0.30=80；>0.30~≤0.40=65；>0.40~≤0.60=40；>0.60=0', '红线>0.30%'),
        ('KPI-03', '时效达成率', '时效内妥投÷妥投订单', '25%', '≥96=100；94~<96=85；92~<94=70；90~<92=55；<90=0', '红线<92%'),
        ('KPI-04', '账单差错率', '差错账单行÷账单总行数', '20%', '≤0.30=100；>0.30~≤0.50=85；>0.50~≤0.80=68；>0.80~≤1.20=40；>1.20=0', '红线>0.80%'),
    ]
    write_table(ws, '年度KPI得分卡分档（加权合计100%）',
                ['指标', '名称', '计算公式', '权重', '分档得分', '红线'], rows, [10, 14, 28, 10, 90, 20])

    ws = wb.create_sheet('退出切换口径')
    rows = [
        ('D日', '2025-12-01', '新服务商全量切换日；营业日倒排不含周末'),
        ('库存清算', '实物盘点=75,000件为基准', '可移仓件+质量封存销毁件+临期退运件必须等于实物盘点件'),
        ('在途单移交', '按已放行在途/海关查验待放行/仓内待出库三层分层', '已放行由旧服务商尾部派送；查验单联合关务；仓内待出库转新服务商'),
        ('海关备案变更', '主体变更、账册调整、库位映射、权限开通四线并行', '旧账册出库合计与新账册入库合计必须勾稽一致'),
        ('保证金退还', '切换完成日后45个自然日内', '扣除双方签认赔付、账单冲抵与违约扣款后退还'),
    ]
    write_table(ws, '退出程序与切换联动口径',
                ['事项', '基准/日期', '口径说明'], rows, [20, 30, 100])

    ws = wb.create_sheet('登记字段规范')
    rows = [
        ('RF-01', '评审单号', '必填', 'REV-LSP-YYYY-NN格式'),
        ('RF-02', '审批单号', '必填', 'APV-REV-YYYY-NNN格式'),
        ('RF-03', '服务商', '必填', '供应商编码+法人全称'),
        ('RF-04', '评价期', '必填', '起止日期完整12个月'),
        ('RF-05', '加权得分', '必填', '保留1位小数'),
        ('RF-06', '触发红线', '必填', '无红线填“无”；有红线逐项列明'),
        ('RF-07', '评审会表决', '必填', '同意/弃权/反对票数及关务合规意见'),
        ('RF-08', '复评结论', '必填', '通过/条件通过/不通过三选一，本题只能按RV-07推导'),
        ('RF-09', '主数据状态更新', '必填', '原状态→退出中→停用及日期'),
        ('RF-10', '切换服务商', '条件必填', '不通过且启动切换时填写'),
        ('RF-11', '切换日', '条件必填', '与退出倒排D日一致'),
        ('RF-12', '保证金应退金额', '条件必填', '本金扣减后金额+合同截止日+内部目标日'),
    ]
    write_table(ws, '复评结论登记字段规范（RF-01~12）',
                ['字段编号', '字段名称', '必填性', '填写口径'], rows, [10, 22, 12, 90])
    save_wb(wb, os.path.join(ATT, '附件01_年度复评评分与退出规则.xlsx'))


def build_attachment2(m):
    wb, ws = new_book()
    ws.title = 'KPI月度明细'
    rows = []
    for i, mon in enumerate(MONTHS):
        rows.append((mon, SHIPMENTS[i], DELIVERED[i], ONTIME[i], PIECES[i], DAMAGED[i], BILL_LINES[i], BILL_ERRORS[i]))
    rows.append(('合计', m['totals']['shipments'], m['totals']['delivered'], m['totals']['ontime'],
                 m['totals']['pieces'], m['totals']['damaged'], m['totals']['bill_lines'], m['totals']['bill_errors']))
    write_table(ws, 'LSP-BW01年度KPI月度实绩（评价期2024-11-01~2025-10-31）',
                ['月份', '出库订单', '妥投订单', '时效内妥投', '出库件数', '破损件数', '账单行数', '差错账单行'],
                rows, [12, 12, 12, 13, 12, 11, 11, 12])

    ws = wb.create_sheet('证据完整性')
    rows = [(a, b, c, f'{c}/{b}', d) for a, b, c, d in EVIDENCE]
    rows.append(('合计', m['evidence_required'], m['evidence_received'], f"{m['evidence_received']}/{m['evidence_required']}", '证据完整率100%'))
    write_table(ws, 'KPI证据链完整性（RV-07前置条件）',
                ['证据类型', '应有月份数', '已归档月份数', '覆盖率', '证据内容'], rows, [22, 13, 14, 14, 70])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('妥投率', '妥投订单÷出库订单×100%', '出库订单含正常签收与异常未妥投；取消单不计入出库订单'),
        ('破损率', '破损件数÷出库件数×100%', '破损件数以理赔台账签认件数为准；一件订单多件破损按件计数'),
        ('时效达成率', '时效内妥投订单÷妥投订单×100%', '时效标准按渠道承诺：天猫/京东48h、微信小程序72h、抖音72h'),
        ('账单差错率', '差错账单行÷账单总行数×100%', '重复计费、错价、错币种、错重量段均计差错；已冲抵仍计入差错率'),
        ('数据噪声', '无截断', '12个月证据齐套；2025-10为大促前置峰值月，不剔除'),
    ]
    write_table(ws, '指标口径权威说明', ['指标', '公式', '口径说明'], rows, [18, 42, 100])
    save_wb(wb, os.path.join(ATT, '附件02_年度KPI实绩与证据.xlsx'))


def build_attachment3(m):
    wb, ws = new_book()
    ws.title = '库存盘点'
    rows = []
    for x in m['inventory']:
        rows.append((x['sku'], x['name'], x['physical'], x['hold'], x['near'], x['transferable'], x['wms'], x['customs']))
    rows.append(('合计', '—', m['inv_total'], m['inv_hold'], m['inv_near'], m['inv_transfer'], m['inv_wms'], m['inv_customs']))
    write_table(ws, '保税仓库存盘点与可移仓数量（基准2025-11-05）',
                ['SKU', '品名', '实物盘点件数', '质量封存件数', '临期退运件数', '可移仓件数', 'WMS账存', '海关账册结余'],
                rows, [12, 24, 14, 14, 14, 13, 12, 15])

    ws = wb.create_sheet('在途单批次')
    rows = [(a, b, c, d, e) for a, b, c, d, e in INTRANSIT]
    rows.append(('合计', '—', '全部', m['transit_total'], '三层状态合计必须等于1,284票'))
    write_table(ws, '切换基准日在途订单分层（2025-11-05）',
                ['批次号', '渠道', '状态', '票数', '处置动作'], rows, [12, 20, 22, 10, 82])

    ws = wb.create_sheet('移仓能力与约束')
    rows = [
        ('CAP-01', '新服务商承诺移仓能力', DAILY_CAPACITY, '件/日', '每日17:00前完成海关核注清单确认'),
        ('CAP-02', '移仓窗口', 'D-10~D-1共10个营业日', '2025-11-17~2025-11-28', '每日目标按可移仓件数均摊，不得超过能力上限'),
        ('CAP-03', '异常库存处置', '质量封存800件销毁；临期1,600件退运', '合计2,400件', '不得计入新服务商入库'),
        ('CAP-04', '车辆与月台', '每日6车次/双边月台各4个', '峰值约束', '当日差异>20件须停止次日发运并复盘'),
    ]
    write_table(ws, '移仓能力与切换约束', ['编号', '项目', '参数', '单位/窗口', '约束'], rows, [10, 22, 34, 24, 78])
    save_wb(wb, os.path.join(ATT, '附件03_退出库存与在途单.xlsx'))


def build_attachment4(m):
    wb, ws = new_book()
    ws.title = '海关备案变更'
    write_table(ws, '海关备案变更事项与勾稽要求',
                ['编号', '事项', '变更内容', '单证', '时限'], CUSTOMS_ITEMS, [10, 30, 44, 32, 36])

    ws = wb.create_sheet('账册三层勾稽')
    rows = []
    for x in m['inventory']:
        rows.append((x['sku'], x['physical'], x['wms'], x['customs'], x['wms_delta'], x['customs_delta'],
                     'WMS重复6件' if x['wms_delta'] else ('海关账册未核减' if x['customs_delta'] else '无差异')))
    rows.append(('合计', m['inv_total'], m['inv_wms'], m['inv_customs'], 6, 18, '调整后三层均为75,000件'))
    write_table(ws, '实物/WMS/海关账册三层余额（调整前）',
                ['SKU', '实物盘点', 'WMS账存', '海关账册', 'WMS差异', '海关差异', '差异说明'],
                rows, [12, 12, 12, 13, 11, 11, 66])

    ws = wb.create_sheet('调整单')
    rows = [
        ('ADJ-W01', 'WMS重复入库冲销', 'NF-900g', 6, 'WMS账存75,006→75,000', 'D-13前完成'),
        ('ADJ-C01', '海关账册破损核减', 'NF-900g', 12, '海关账册75,018→75,006', 'D-12前海关确认'),
        ('ADJ-C02', '海关账册临期退运核减', 'FW-80', 6, '海关账册75,006→75,000', 'D-12前海关确认'),
    ]
    write_table(ws, '账实差异调整单（物理库存不因此改变）',
                ['调整单', '类型', 'SKU', '调整件数', '勾稽影响', '时限'], rows, [12, 28, 12, 11, 44, 24])

    ws = wb.create_sheet('保证金与赔付')
    rows = [(a, b, c, d, e) for a, b, c, d, e in DEPOSIT_ITEMS]
    rows.append(('CALC', '应退保证金', m['refund'], '计算值', '本金500,000-扣减60,080=439,920'))
    write_table(ws, '履约保证金、赔付与账单冲抵台账',
                ['编号', '项目', '金额(¥)', '性质', '依据'], rows, [12, 32, 14, 12, 78])
    save_wb(wb, os.path.join(ATT, '附件04_海关备案与保证金.xlsx'))


def build_attachment5(m):
    wb, ws = new_book()
    ws.title = '评审会投票'
    rows = [(i + 1, a, b, c) for i, (a, b, c) in enumerate(VOTES)]
    rows.append(('合计', '同意4/弃权1/反对0', 'RV-08', '满足≥4票同意且关务合规委员未反对'))
    write_table(ws, '年度复评评审会投票记录（2025-11-05）',
                ['序号', '委员角色', '表决', '意见摘要'], rows, [8, 24, 18, 92])

    ws = wb.create_sheet('切换门禁')
    rows = []
    for x in m['readiness']:
        rows.append((x['code'], x['name'], x['desc'], x['target'], x['actual'], x['unit'], x['gap'], x['requirement']))
    write_table(ws, '新服务商切换门禁（RV-10）',
                ['门禁', '事项', '说明', '目标', '当前', '单位', '缺口', '关闭要求'], rows,
                [8, 24, 48, 10, 10, 10, 10, 50])

    ws = wb.create_sheet('权限矩阵')
    rows = [
        ('PM-01', '准入/复评结论录入', '供应商开发专员', 'T0当日17:00前', '可录入，不可审批'),
        ('PM-02', 'KPI证据复核', '跨境物流经理', 'T0当日', '须确认证据完整率100%'),
        ('PM-03', '海关勾稽会签', '关务合规委员', 'D-12前', '账册差异未归零不得同意切换'),
        ('PM-04', '保证金扣减会签', '财务结算经理', 'D+15前', '扣减须逐笔引用依据'),
        ('PM-05', '不通过结论审批', '供应链经理', 'T0+1内', '审批单号APV-REV-2025-001'),
        ('PM-06', '切换门禁放行', '供应链经理+关务合规双签', 'D-1前', '五项门禁全绿才可D日切换'),
    ]
    write_table(ws, '录入、复核、会签与审批权限矩阵',
                ['字段/动作', '事项', '责任角色', '时限', '权限说明'], rows, [12, 28, 32, 18, 80])

    ws = wb.create_sheet('切换依赖')
    rows = [
        ('DEP-01', '合同签署', 'G1完成', '无', '已满足'),
        ('DEP-02', '海关变更受理', 'G2+D-12', '账册调整ADJ-C01/C02', '未关闭不得移仓'),
        ('DEP-03', '接口联测100%', 'G3+D-11', '3个缺陷清零', '未关闭不得锁定出库波次'),
        ('DEP-04', '班组30/30到岗', 'G4+D-6', '2名叉车/复核员补齐', '未关闭不得全量切换'),
        ('DEP-05', '峰值能力≥8,000件/日', 'G5持续', '实测9,000件/日', '能力冗余12.5%'),
    ]
    write_table(ws, '新旧服务商切换依赖关系', ['编号', '依赖事项', '目标时点', '前置条件', '未达标后果'], rows,
                [10, 28, 20, 42, 50])
    save_wb(wb, os.path.join(ATT, '附件05_评审投票与切换门禁.xlsx'))


def build_deliverable(m):
    wb, ws = new_book()
    ws.title = '复评结论登记'
    rows = [
        ('RF-01', '评审单号', REVIEW_ID, '录入值'),
        ('RF-02', '审批单号', APPROVAL_ID, '权限矩阵PM-05'),
        ('RF-03', '服务商', f'{INCUMBENT_CODE}｜{INCUMBENT}', '存量保税仓物流服务商'),
        ('RF-04', '评价期', f'{EVAL_START}~{EVAL_END}', '12个月'),
        ('RF-05', '加权得分', f"{m['weighted_score']:.1f}", 'RV-06'),
        ('RF-06', '触发红线', f"破损率{m['metrics'][1]['value']:.3f}%>0.30%；时效达成率{m['metrics'][2]['value']:.3f}%<92%", 'RV-07'),
        ('RF-07', '评审会表决', '4票同意不通过、1票弃权、0票反对；关务合规委员同意', 'RV-08满足'),
        ('RF-08', '复评结论', '年度复评不通过；启动退出程序', '不得转为条件通过'),
        ('RF-09', '主数据状态更新', '合作中→退出中（2025-11-05）→停用（2025-12-01）', '台账状态'),
        ('RF-10', '切换服务商', f'{SUCCESSOR_CODE}｜{SUCCESSOR}', '存量备份服务商，非新准入'),
        ('RF-11', '切换日', '2025-12-01', 'D日'),
        ('RF-12', '保证金应退金额', f"¥{m['refund']:,.2f}", '合同截止2026-01-15；内部目标2026-01-12'),
    ]
    write_table(ws, '保税仓物流服务商年度复评结论登记（登记日2025-11-05）',
                ['字段', '名称', '登记内容', '依据/说明'], rows, [10, 24, 82, 40])

    ws = wb.create_sheet('KPI得分卡')
    rows = []
    for x in m['metrics']:
        rows.append((x['code'], x['name'], x['formula'], f"{x['num']:,}/{x['den']:,}",
                     f"{x['value']:.3f}%", f"{x['weight']*100:.0f}%", x['score'],
                     f"{x['weighted']:.2f}", '触发' if x['redline'] else '未触发', x['target']))
    rows.append(('合计', '加权得分', '—', '—', '—', '100%', '—', f"{m['weighted_score']:.1f}", '2项红线', '得分<80且不通过'))
    write_table(ws, '年度KPI逐项加权得分卡（由附件02月度明细重算）',
                ['指标', '名称', '公式', '分子/分母', '实绩', '权重', '单项得分', '加权分', '红线', '目标/红线'],
                rows, [10, 16, 30, 22, 13, 10, 11, 10, 10, 52])

    ws = wb.create_sheet('退出倒排计划')
    rows = [(a, fdate(b) if isinstance(b, date) else b, c, d, e) for a, b, c, d, e in m['timeline']]
    write_table(ws, '退出程序倒排计划（D=2025-12-01，营业日倒排）',
                ['倒排点', '日期', '动作', '交付/控制要求', '责任角色'], rows, [13, 14, 40, 88, 30])

    ws = wb.create_sheet('切换联动时序')
    rows = []
    for x in m['readiness']:
        rows.append((x['code'], x['name'], x['target'], x['actual'], x['unit'], x['gap'], x['status'], x['requirement']))
    rows.append(('LINK-01', '移仓联动', f"{m['inv_transfer']:,}件/{len(m['transfer_days'])}个营业日",
                 f"日目标{m['transfer_by_day']['TRF-01']['qty']:,}件；能力{DAILY_CAPACITY:,}件/日", '件', 0,
                 f"能力利用率{m['capacity_util']:.1f}%，新服务商峰值能力冗余{m['capacity_headroom']:.1f}%", 'D-10~D-1逐日闭环'))
    rows.append(('LINK-02', '在途单联动', f"{m['transit_total']:,}票",
                 f"已放行{m['transit_by_status']['已放行在途']:,}/查验{m['transit_by_status']['海关查验/待放行']:,}/仓内待出库{m['transit_by_status']['仓内待出库']:,}", '票', 0,
                 f"仓内待出库{m['transit_by_status']['仓内待出库']:,}票D日起新服务商履约", 'D-12锁定清单'))
    write_table(ws, '新服务商切换门禁与联动时序',
                ['门禁/联动', '事项', '目标', '当前/计划', '单位', '缺口', '状态', '关闭要求'], rows,
                [12, 28, 30, 52, 10, 10, 64, 44])

    ws = wb.create_sheet('库存与在途移交')
    inv_rows = []
    for x in m['inventory']:
        inv_rows.append(('库存', x['sku'], x['physical'], x['hold'], x['near'], x['transferable'],
                         '可移仓=实物-封存-临期'))
    inv_rows.append(('库存合计', '—', m['inv_total'], m['inv_hold'], m['inv_near'], m['inv_transfer'],
                     f"{m['inv_transfer']:,}+{m['inv_hold']:,}+{m['inv_near']:,}={m['inv_total']:,}"))
    for status, cnt in m['transit_by_status'].items():
        inv_rows.append(('在途单', status, cnt, '—', '—', '—', '分层移交'))
    write_table(ws, '库存清算与在途单移交汇总',
                ['类别', '对象/SKU', '实物或票数', '质量封存', '临期退运', '可移仓/移交', '勾稽说明'],
                inv_rows, [12, 28, 14, 12, 12, 14, 74])

    start_row = len(inv_rows) + 5
    ws.cell(row=start_row, column=1, value='移仓批次明细').font = openpyxl.styles.Font(bold=True)
    headers = ['批次', '日期', 'SKU', '品名', '移仓件数']
    for c, h in enumerate(headers, 1):
        ws.cell(row=start_row + 1, column=c, value=h)
    style_header(ws, start_row + 1, len(headers))
    r = start_row + 2
    for line in m['transfer_lines']:
        for c, v in enumerate((line['batch'], fdate(line['date']), line['sku'], line['name'], line['qty']), 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    wrap_all(ws, min_row=start_row + 1)

    ws = wb.create_sheet('海关保证金勾稽')
    rows = [
        ('海关-01', '调整前实物盘点', m['inv_total'], '件', '附件03盘点合计'),
        ('海关-02', '调整前WMS账存', m['inv_wms'], '件', 'NF-900g重复入库6件'),
        ('海关-03', '调整前海关账册', m['inv_customs'], '件', 'NF-900g 12件+FW-80 6件未核减'),
        ('海关-04', 'ADJ-W01后WMS', m['wms_after'], '件', f"{m['inv_wms']:,}-{m['adjustments']['ADJ-W01'][1]}={m['wms_after']:,}"),
        ('海关-05', 'ADJ-C01/C02后海关账册', m['customs_after'], '件', f"{m['inv_customs']:,}-{m['adjustments']['ADJ-C01'][1]}-{m['adjustments']['ADJ-C02'][1]}={m['customs_after']:,}"),
        ('海关-06', '旧账册转出', m['inv_total'], '件', f"移仓{m['inv_transfer']:,}+销毁{m['inv_hold']:,}+退运{m['inv_near']:,}"),
        ('海关-07', '新账册入库', m['inv_transfer'], '件', '仅可移仓库存进入新服务商账册'),
        ('保证金-01', '本金', m['principal'], '元', '履约保证金'),
        ('保证金-02', '扣减合计', m['deductions'], '元', f"{m['damage_claim']:,.0f}+{m['billing_offset']:,.0f}+{m['sla_penalty']:,.0f}"),
        ('保证金-03', '应退金额', m['refund'], '元', f"{m['principal']:,.0f}-{m['deductions']:,.0f}={m['refund']:,.0f}"),
        ('保证金-04', '合同退款截止', fdate(m['deposit_due']), '日期', '切换完成日后45个自然日'),
        ('保证金-05', '内部到账目标', fdate(m['deposit_target']), '日期', '提前3个自然日'),
    ]
    write_table(ws, '海关备案变更与保证金退款勾稽',
                ['编号', '项目', '数值', '单位', '勾稽说明'], rows, [13, 34, 16, 10, 90])

    ws = wb.create_sheet('校验说明')
    k1, k2, k3, k4 = m['metrics']
    rows = [(a, b, '通过', c) for a, b, c in [
        ('RV-01', '评价期12个月完整', '2024-11~2025-10共12个月'),
        ('RV-02', '妥投率按权威公式重算', f"{k1['num']:,}÷{k1['den']:,}={k1['value']:.3f}%"),
        ('RV-03', '破损率触发红线', f"{k2['num']:,}÷{k2['den']:,}={k2['value']:.3f}%>0.30%"),
        ('RV-04', '时效达成率触发红线', f"{k3['num']:,}÷{k3['den']:,}={k3['value']:.3f}%<92%"),
        ('RV-05', '账单差错率未触发红线但低于满分档', f"{k4['num']:,}÷{k4['den']:,}={k4['value']:.3f}%"),
        ('RV-06', '加权得分低于80', f"{k1['score']}×30%+{k2['score']}×25%+{k3['score']}×25%+{k4['score']}×20%={m['weighted_score']:.1f}"),
        ('RV-07', '不通过判定链成立', f"证据{m['evidence_received']}/{m['evidence_required']}完整；得分<80且{len(m['redlines'])}项红线"),
        ('RV-08', '表决有效', f"{m['yes_votes']}票同意、{m['abstain']}票弃权、关务合规委员同意"),
        ('RV-09', '退出倒排可执行', f"移仓{len(m['transfer_days'])}个营业日，日目标{m['transfer_by_day']['TRF-01']['qty']:,}≤{DAILY_CAPACITY:,}"),
        ('RV-10', '切换门禁纳入联动', '接口3缺陷与班组2人缺口列入关闭条件'),
        ('RV-11', '输出七表齐套', '本工作簿七表完整'),
    ]]
    write_table(ws, 'RV-01~11逐项校验说明', ['规则', '校验项', '结果', '说明'], rows, [10, 42, 10, 92])

    path = os.path.join(DEL, '保税仓物流服务商年度复评退出结论登记表.xlsx')
    save_wb(wb, path)


def write_stats(m):
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby保税仓物流服务商年度复评不通过、退出程序与切换新服务商联动',
        'meta': {
            'meta_hit': True,
            'skill_meta_source': 'answers/7705056510754606898/tmp/spec.json逐字复制',
            'ability_options_source': '参考包旧格式ability文本6个条目；去除旧后缀[5/6]后pick全选合成[6/6]',
            'ability_pick': [0, 1, 2, 3, 4, 5],
        },
        'evaluation_period': f'{EVAL_START}~{EVAL_END}',
        'decision': {
            'review_id': REVIEW_ID, 'approval_id': APPROVAL_ID,
            'conclusion': '年度复评不通过；启动退出程序',
            'weighted_score': m['weighted_score'], 'redlines': m['redlines'],
            'vote': '同意4/弃权1/反对0', 'vote_valid': m['vote_valid'],
            'evidence_rate': m['evidence_rate'],
        },
        'kpi': {
            x['code']: {
                'name': x['name'], 'numerator': x['num'], 'denominator': x['den'],
                'value_pct': round(x['value'], 3), 'weight': x['weight'], 'score': x['score'],
                'weighted': x['weighted'], 'redline': x['redline'], 'formula': x['formula'],
            } for x in m['metrics']
        },
        'input_totals': m['totals'],
        'inventory': {
            'physical_total': m['inv_total'], 'quality_hold': m['inv_hold'],
            'near_expiry_return': m['inv_near'], 'transferable': m['inv_transfer'],
            'exception_total': m['inv_exceptions'],
            'equation': f"{m['inv_transfer']:,}可移仓+{m['inv_hold']:,}封存销毁+{m['inv_near']:,}临期退运={m['inv_total']:,}实物盘点",
            'wms_before': m['inv_wms'], 'customs_before': m['inv_customs'],
            'wms_after': m['wms_after'], 'customs_after': m['customs_after'],
        },
        'transfer': {
            'window': f"{fdate(m['transfer_start'])}~{fdate(m['transfer_end'])}",
            'business_days': len(m['transfer_days']), 'daily_capacity': DAILY_CAPACITY,
            'daily_target': m['transfer_by_day']['TRF-01']['qty'],
            'total_qty': sum(x['qty'] for x in m['transfer_lines']),
            'required_days': m['required_days'], 'capacity_total': m['capacity_total'],
            'capacity_utilization_pct': round(m['capacity_util'], 1),
            'line_count': len(m['transfer_lines']),
        },
        'in_transit': {
            'total': m['transit_total'], 'by_status': m['transit_by_status'],
        },
        'customs': {
            'adjustments': {k: {'type': v[0], 'qty': v[1], 'sku': v[2]} for k, v in m['adjustments'].items()},
            'old_book_out': m['inv_total'], 'new_book_in': m['inv_transfer'],
            'destroy': m['inv_hold'], 'return': m['inv_near'], 'post_adjust_diff': 0,
        },
        'deposit': {
            'principal': m['principal'], 'damage_claim': m['damage_claim'], 'billing_offset': m['billing_offset'],
            'sla_penalty': m['sla_penalty'], 'deductions': m['deductions'], 'refund': m['refund'],
            'due_date': fdate(m['deposit_due']), 'internal_target': fdate(m['deposit_target']),
        },
        'readiness': {
            'interface_cases': f"{next(x for x in m['readiness'] if x['code'] == 'G3')['actual']}/{next(x for x in m['readiness'] if x['code'] == 'G3')['target']}通过，{next(x for x in m['readiness'] if x['code'] == 'G3')['gap']}缺陷D-11前关闭",
            'staffing': f"{next(x for x in m['readiness'] if x['code'] == 'G4')['actual']}/{next(x for x in m['readiness'] if x['code'] == 'G4')['target']}到岗，{next(x for x in m['readiness'] if x['code'] == 'G4')['gap']}人D-6前补齐",
            'successor_capacity_per_day': SUCCESSOR_CAPACITY,
            'capacity_headroom_pct': round(m['capacity_headroom'], 1),
        },
        'timeline': {
            'base_date': fdate(BASE_DATE), 'cutover_date': fdate(CUTOVER),
            't0_is_d_minus_18_business_days': True,
            'final_reconciliation': fdate(add_bd(CUTOVER, 15)),
            'tail_review': fdate(add_bd(CUTOVER, 5)),
            'inspection_close': fdate(add_bd(CUTOVER, 10)),
        },
        'assertions': [
            'KPI分子分母合计与附件02月度明细一致',
            '加权得分67.0=78×30%+65×25%+55×25%+68×20%',
            '破损率0.340%与时效达成率91.832%触发红线',
            '库存72,600+800+1,600=75,000',
            '10个营业日移仓72,600件，日目标7,260件且不超过8,000件/日',
            '在途单742+189+353=1,284',
            'WMS/海关账册调整后均为75,000',
            '保证金500,000-60,080=439,920',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    json.dump(stats, open(path, 'w'), ensure_ascii=False, indent=2)
    print('write', os.path.basename(path), os.path.getsize(path))


def main():
    m = compute_model()
    assert_model(m)
    build_attachment1()
    build_attachment2(m)
    build_attachment3(m)
    build_attachment4(m)
    build_attachment5(m)
    build_deliverable(m)
    write_stats(m)
    print('OK assertions passed: weighted_score=67.0 refund=439920 transfer=72600 transit=1284')


if __name__ == '__main__':
    main()
