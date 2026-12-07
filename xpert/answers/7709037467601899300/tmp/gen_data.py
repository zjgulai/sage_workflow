#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467601899300 评估供应商供货能力（P1 meta_hit=true）
# 场景：棉朵BloomBaby FM-02辅食机主供明厨智能——华南A厂单一依赖100%，
#       多基地断供切换评估：集中度量化+备选基地认证周期+并行爬坡+断供压力测试。
# 全部派生数字由本脚本重算断言：出货集中度/有效产能/认证日历/爬坡曲线/
# 切换就绪日/断供缺口与损失金额/结论分级。

import json
import math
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

TID = '7709037467601899300'
BASE_DATE = '2025-11-01'
SKU = 'FM-02 蒸煮一体辅食机'
SUPPLIER = '明厨智能科技'
BASE_A = 'A厂·广东佛山（华南）'
BASE_B = 'B厂·浙江宁波（华东）'
BASE_C = 'C厂·四川成都（西南）'
PRICE = 180  # 供货结算价 ¥/台（含税，附件04）
DAYS_PER_MONTH = 30  # MB-05 日折算口径

# ---------- 产能常量（附件02/03，MB-02 有效产能=设计月产能×良品率） ----------
A_DESIGN, A_YIELD = 25000, 0.960     # A 厂：设计25,000 良品率96.0%
B_DESIGN, B_YIELD = 12000, 0.955     # B 厂：设计12,000 预计良品率95.5%
C_DESIGN, C_YIELD = 18000, 0.960     # C 厂：设计18,000 预计良品率96.0%
OT_GROSS_PCT = 0.15                  # MB-06 应急加班：毛产能+15%
A_EFF = round(A_DESIGN * A_YIELD)                    # 24,000
B_EFF = round(B_DESIGN * B_YIELD)                    # 11,460
C_EFF = round(C_DESIGN * C_YIELD)                    # 17,280
B_OT = round(B_DESIGN * (1 + OT_GROSS_PCT) * B_YIELD)  # 13,179
C_OT = round(C_DESIGN * (1 + OT_GROSS_PCT) * C_YIELD)  # 19,872

PARALLEL_SHARE = 0.30                # MB-04 并行目标：B厂常态承担30%

# ---------- 认证启动日 ----------
B_CERT_START = date(2025, 11, 3)     # B 厂：产线已建成，直接认证（周一）
C_CERT_START = date(2025, 12, 1)     # C 厂：产线改造60wd先行（周一）
C_RETROFIT_WD = 60                   # C 厂产线改造工作日

# ---------- 附件01：近12月分基地出货（2024-11~2025-10，件） ----------
HIST_MONTHS = ['2024-11', '2024-12', '2025-01', '2025-02',
               '2025-03', '2025-04', '2025-05', '2025-06',
               '2025-07', '2025-08', '2025-09', '2025-10']
HIST_SHIP = [17200, 16800, 16500, 17000, 16900, 17100,
             16700, 17300, 17000, 16800, 16600, 17100]
HIST_TOTAL = sum(HIST_SHIP)          # 203,000
HIST_AVG = HIST_TOTAL / 12           # 16,916.67

# ---------- 附件01：2026 年度月度需求预测（件） ----------
DEMAND_2026 = [
    ('2026-01', 16000, '年货节后回落'),
    ('2026-02', 16500, '春节月'),
    ('2026-03', 20000, '开学季'),
    ('2026-04', 17000, '春季'),
    ('2026-05', 16500, '初夏'),
    ('2026-06', 16000, '618大促前置'),
    ('2026-07', 15500, '暑期'),
    ('2026-08', 16000, '暑期尾声'),
    ('2026-09', 17000, '开学季'),
    ('2026-10', 17500, '双11预热'),
    ('2026-11', 28000, '双11峰值月'),
    ('2026-12', 20000, '圣诞+年货节前置'),
]
DEMAND_TOTAL = sum(d for _, d, _ in DEMAND_2026)   # 216,000
MONTHLY_AVG = DEMAND_TOTAL / 12                    # 18,000
PEAK_MONTH, PEAK_DEMAND = '2026-11', 28000

# ---------- 附件02：投产爬坡达产率计划（放行后按月，MB-04） ----------
# B 厂放行 2026-01-23：放行月不计产能，02=40%/03=70%/04+=100%
B_RATES = {1: 0.0, 2: 0.40, 3: 0.70, 4: 1.00, 5: 1.00, 6: 1.00,
           7: 1.00, 8: 1.00, 9: 1.00, 10: 1.00, 11: 1.00, 12: 1.00}
# C 厂放行 2026-05-15：放行月不计产能，06=40%/07=65%/08=85%/09+=100%
C_RATES = {1: 0.0, 2: 0.0, 3: 0.0, 4: 0.0, 5: 0.0,
           6: 0.40, 7: 0.65, 8: 0.85, 9: 1.00, 10: 1.00,
           11: 1.00, 12: 1.00}

# ---------- 附件03：良品率 ----------
A_YIELD_6M = [('2025-05', 95.8), ('2025-06', 96.2), ('2025-07', 95.9),
              ('2025-08', 96.1), ('2025-09', 96.0), ('2025-10', 96.0)]
B_YIELD_BASIS = [('2025-05', 95.6), ('2025-06', 95.9), ('2025-07', 95.7),
                 ('2025-08', 96.0), ('2025-09', 95.8), ('2025-10', 95.7)]
B_SAMPLE = [('打样批次1', 95.6), ('打样批次2', 95.4), ('打样批次3', 95.5)]
QUALITY_EXTRA = {'出货PPM': 1420, '来料合格率': 0.971, 'CAPA及时率': 0.92}

# ---------- 附件04：A厂近36月停产记录 ----------
OUTAGE_HIST = [
    ('2023-09', '台风“苏拉”暴雨', 12, '非计划停产'),
    ('2024-08', '台风“摩羯”前置防御', 9, '非计划停产'),
    ('2025-03', '注塑主机故障', 5, '非计划停产'),
    ('2025-07', '环保督察整改', 7, '非计划停产'),
    ('2025-10', '年度计划保养', 3, '计划停产（不计入风险）'),
]

# ---------- 附件04：断供情景参数（MB-05/06） ----------
# (编号, 名称, 停产起始月, 停产天数, 月需求, 停产基地, 说明)
SCENARIOS = [
    ('E1', '小故障停产', '2026-04', 10, 17000, ('A',), '设备小故障/局部停线10天（B厂已满产、C未投产）'),
    ('E2', '台风季中断', '2026-08', 21, 16000, ('A',), '台风季非计划停产21天（B+C爬坡后）'),
    ('E3', '长期断供', '2026-05', 30, 16500, ('A',), '整月停产/环保整改≥30天（C厂放行前最后窗口）'),
    ('E4', '极端叠加', '2026-11', 30, 28000, ('A',), '整月停产叠加双11峰值月（B+C满产口径）'),
    ('E5', '区域性灾害', '2026-08', 30, 16000, ('A', 'B'), '台风“摩羯”级路径同时影响华南A厂+华东B厂，仅C厂兜底'),
]
# 窗口期敏感性：A厂整月停产（30天）于认证→冗余就绪窗口各月
WINDOW_MONTHS = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06']

# ---------- 附件05：评估规则 MB-01~08 ----------
RULES = [
    ('MB-01', '评估口径', '多基地口径：评估明厨智能A/B/C三基地FM-02供货能力与断供切换；常态月均=2026年度需求预测合计÷12；峰值月=2026-11双11；集中度=单基地出货量÷总出货量（近12月口径）', '月均18,000/峰值28,000', '全部判定'),
    ('MB-02', '有效产能', '基地月有效产能=设计月产能×良品率（满产口径）；应急加班档=设计产能×(1+15%)×良品率；现状替代产能只计已认证且已投产基地', 'A24,000/B11,460/C17,280', '产能核算'),
    ('MB-03', '认证周期', '五阶段工作日制：资料核验5wd+现场审厂10wd+打样2轮20wd+小批量试产20wd+批量放行评审5wd=60wd=12周；需产线改造基地先行改造（本例C厂60wd）再认证；工作日=周一至周五连续推算不扣法定节假日', 'B60wd/C120wd', '认证推导'),
    ('MB-04', '并行与爬坡', '放行后按附件02达产率计划爬坡；并行冗余目标=B厂常态承担月均需求30%（峰值月同步30%）；B+C产能首超常态月均之日=完全冗余就绪日', '30%份额', '切换方案'),
    ('MB-05', '断供情景口径', '假设指定基地停产S天@指定月份：日供=月有效产能÷30；窗口缺口=窗口需求−窗口可供；全月缺口=月需求−全月可供（停产基地恢复后剩余天数按满产计、未停产基地全月按月产能计）；断供应急下在产基地全力供货不受并行比例限制', '30天折算/全力口径', '压力测试'),
    ('MB-06', '应急加班', '断供应急可启用加班档=设计产能×(1+15%)×良品率，连续启用≤60天；损失金额=全月缺口件数×¥180供货结算价（含税）', '+15%/¥180', '应急测算'),
    ('MB-07', '窗口风险', '认证完成≠冗余就绪：放行日至B+C产能首超常态月均之间为切换脆弱窗口，窗口内断供按当月实际可供产能测算缺口', '就绪日2026-06', '风险量化'),
    ('MB-08', '结论分级', '现状评级：A厂出货占比100%且断供全量缺口→「不满足」；方案落地后：B厂按期放行+并行爬坡达标+C厂投产按计划+应急预案齐备且断供缺口可控→「有条件满足」；否则「不满足」', '三级分级', '结论输出'),
]


def i0(x):
    """四舍五入取整（round half up）。"""
    return int(math.floor(x + 0.5))


def workday_date(n, start):
    """第 n 个工作日（周一~周五连续，不扣节假日）的日期。"""
    w, d = divmod(n - 1, 5)
    return start + timedelta(days=7 * w + d)


CERT_STAGES = [('GD-01 资料核验与资质预审', 5, '资质文件与体系文件核验'),
               ('GD-02 现场审厂', 10, '现场审核+首轮整改确认'),
               ('GD-03 产品打样', 20, '2轮打样×10工作日'),
               ('GD-04 小批量试产', 20, '3个试产批次'),
               ('GD-05 批量放行评审', 5, '质量/采购联合评审放行')]


def cert_calendar():
    """B/C 认证阶段日历：返回 {基地: [(阶段, wd区间, 起, 止, 说明)]}。"""
    out = {}
    # B 厂：产线已建成，直接认证，wd1 起算（2025-11-03 起）
    rows, cur = [], 1
    for name, wd, note in CERT_STAGES:
        s, e = cur, cur + wd - 1
        rows.append((name, f'wd{s}-{e}', workday_date(s, B_CERT_START),
                     workday_date(e, B_CERT_START), note))
        cur = e + 1
    out['B'] = rows
    # C 厂：产线改造 60wd 先行（2025-12-01 起），再认证 60wd
    rows = [('产线改造（蒸锅线→FM-02兼容线）', 'wd1-60',
             workday_date(1, C_CERT_START), workday_date(C_RETROFIT_WD, C_CERT_START),
             '设备/工装/检测设备改造')]
    cur = C_RETROFIT_WD + 1
    for name, wd, note in CERT_STAGES:
        s, e = cur, cur + wd - 1
        rows.append((name, f'wd{s}-{e}', workday_date(s, C_CERT_START),
                     workday_date(e, C_CERT_START), note))
        cur = e + 1
    out['C'] = rows
    return out


def base_caps(month_idx, ot=False):
    """当月各基地月有效产能（应急档用加班产能）。A 厂无应急加班档。"""
    return {
        'A': A_EFF,
        'B': (B_OT if ot else B_EFF) * B_RATES[month_idx],
        'C': (C_OT if ot else C_EFF) * C_RATES[month_idx],
    }


def monthly_supply(month_idx):
    """2026 年第 month_idx(1-12) 月三厂满产可供产能（无加班档）。"""
    return base_caps(month_idx, ot=False)


def outage_eval(demand, days, month_idx, ot=False, down=('A',)):
    """MB-05 断供测算：down 中基地停产 days 天@当月。

    全月口径：未停产基地全月按月产能计；停产基地恢复后剩余天数按满产折算。
    窗口口径：停产窗口内需求 vs 未停产基地窗口可供（顺延件数）。
    """
    rem = DAYS_PER_MONTH - days
    caps = base_caps(month_idx, ot=ot)
    supply_parts = {}
    window_supply_parts = {}
    for b in ('A', 'B', 'C'):
        if b in down:
            supply_parts[b] = caps[b] * rem / DAYS_PER_MONTH
            window_supply_parts[b] = 0.0
        else:
            supply_parts[b] = caps[b]
            window_supply_parts[b] = caps[b] * days / DAYS_PER_MONTH
    total_supply = sum(supply_parts.values())
    window_demand = demand * days / DAYS_PER_MONTH
    window_supply = sum(window_supply_parts.values())
    window_gap = max(0.0, window_demand - window_supply)
    month_gap = max(0.0, demand - total_supply)
    gap_int = i0(month_gap)
    return dict(
        days=days, demand=demand, rem_days=rem, down=list(down),
        caps=caps, supply_parts=supply_parts,
        window_demand=window_demand, window_supply=window_supply,
        window_gap=window_gap, window_gap_int=i0(window_gap),
        total_supply=total_supply, month_gap=month_gap, gap_int=gap_int,
        loss=gap_int * PRICE,
    )


def scenario_month_index(label):
    return int(label.split('-')[1])


def write_table(ws, title, headers, rows, widths=None, hdr_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=hdr_row, column=c, value=h)
    style_header(ws, hdr_row, len(headers))
    for r, row in enumerate(rows, hdr_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=hdr_row)
    ws.freeze_panes = ws.cell(row=hdr_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def fd(d):
    return d.isoformat()


# ============================================================
# 附件01 历史出货与2026需求预测
# ============================================================
def build_attachment1():
    wb, ws = new_book()
    ws.title = '近12月分基地出货'
    rows = []
    for i, m in enumerate(HIST_MONTHS):
        a = HIST_SHIP[i]
        rows.append((m, a, 0, 0, a))
    rows.append(('合计', HIST_TOTAL, 0, 0, HIST_TOTAL))
    rows.append(('月均', f'{HIST_AVG:,.0f}', '—', '—',
                 'A厂占比=100%（MB-01集中度口径）'))
    write_table(ws, f'棉朵BloomBaby · {SKU} · 附件01 近12月分基地出货（2024-11~2025-10，件）',
                ['月份', 'A厂出货(件)', 'B厂出货(件)', 'C厂出货(件)', '合计(件)'],
                rows, [12, 14, 14, 14, 14])

    ws = wb.create_sheet('2026需求预测')
    rows = [(m, d, tag) for m, d, tag in DEMAND_2026]
    rows.append(('合计', DEMAND_TOTAL, '月均18,000件'))
    write_table(ws, '2026年12个月需求预测（件）',
                ['月份', '月需求(件)', '季节/促销标记'], rows, [12, 14, 30])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('常态月均', f'{MONTHLY_AVG:,.0f}件/月', f'=年度合计{DEMAND_TOTAL:,}÷12（MB-01）'),
        ('峰值月', f'{PEAK_MONTH}={PEAK_DEMAND:,}件', '双11峰值月，A厂单厂有效产能24,000不足'),
        ('次峰月', '2026-03=20,000（开学季）/2026-12=20,000（圣诞+年货节前置）', '次高需求月'),
        ('出货集中度', '近12月A厂出货占比=100%', 'B/C厂出货为0（未认证/未投产）'),
        ('评估基准日', BASE_DATE, 'B厂认证启动前评估'),
    ]
    write_table(ws, '评估口径说明（MB-01）',
                ['口径项', '数值/内容', '说明'], rows, [16, 50, 60])
    save_wb(wb, os.path.join(ATT, '附件01_历史出货与2026需求预测.xlsx'))


# ============================================================
# 附件02 三基地产能与认证计划
# ============================================================
def build_attachment2():
    wb, ws = new_book()
    ws.title = '基地产能参数'
    rows = [
        (BASE_A, '广东佛山·在产', f'{A_DESIGN:,}', f'{A_YIELD * 100:.1f}%',
         f'{A_EFF:,}', '现有主供产线，FM-02专线', '满产'),
        (BASE_B, '浙江宁波·产线已建成未投产FM-02', f'{B_DESIGN:,}', f'{B_YIELD * 100:.1f}%',
         f'{B_EFF:,}', '产蒸锅/料理机，同平台产线可复用', '待认证'),
        (BASE_C, '四川成都·产线改造中', f'{C_DESIGN:,}', f'{C_YIELD * 100:.1f}%',
         f'{C_EFF:,}', '蒸锅产线改造为FM-02兼容线（改造已启动）', '改造+认证'),
    ]
    rows.append(('合计（认证后满产）', '—', f'{A_DESIGN + B_DESIGN + C_DESIGN:,}', '—',
                 f'{A_EFF + B_EFF + C_EFF:,}', '设计合计55,000/有效合计52,740', '—'))
    write_table(ws, f'附件02 {SUPPLIER} · 三基地产能参数（2025-11-01，MB-02口径）',
                ['基地', '位置/产线状态', '设计月产能(台)', '良品率', '满产有效产能(台/月)', '备注', '状态'],
                rows, [22, 36, 15, 10, 18, 42, 12])

    ws = wb.create_sheet('认证阶段计划')
    cal = cert_calendar()
    rows = []
    for base, tag in [('B', 'B厂（产线已建成，直接认证）'),
                      ('C', 'C厂（先产线改造60wd再认证）')]:
        for name, wd, s, e, note in cal[base]:
            rows.append((tag.split('（')[0], name, wd, f'{fd(s)}~{fd(e)}', note))
    rows.append(('B', '放行日', f'wd{60}', fd(workday_date(60, B_CERT_START)), '批量放行评审通过'))
    rows.append(('C', '放行日', f'wd{C_RETROFIT_WD + 60}', fd(workday_date(C_RETROFIT_WD + 60, C_CERT_START)), '批量放行评审通过'))
    write_table(ws, 'B/C基地认证阶段日历（MB-03：工作日=周一至周五连续推算）',
                ['基地', '阶段', '工作日区间', '日历区间', '说明'],
                rows, [8, 32, 12, 26, 44])

    ws = wb.create_sheet('投产爬坡与并行')
    rows = []
    for m, (mo, d, tag) in enumerate(DEMAND_2026, 1):
        sup = monthly_supply(m)
        rows.append((mo, d, f'{B_RATES[m] * 100:.0f}%', f"{sup['B']:,.0f}",
                     f'{C_RATES[m] * 100:.0f}%', f"{sup['C']:,.0f}"))
    write_table(ws, 'B/C厂月度达产率与可供产能计划（MB-04）',
                ['月份', '月需求(台)', 'B达产率', 'B可供(台)', 'C达产率', 'C可供(台)'],
                rows, [10, 13, 10, 14, 10, 14])

    ws = wb.create_sheet('并行方案')
    par_target = MONTHLY_AVG * PARALLEL_SHARE           # 5,400
    par_peak = PEAK_DEMAND * PARALLEL_SHARE             # 8,400
    b_plus_c_jun = B_EFF + C_EFF * C_RATES[6]
    rows = [
        ('并行目标', f'B厂常态承担{PARALLEL_SHARE * 100:.0f}%月均需求={par_target:,.0f}台/月',
         f'双11月同步30%={par_peak:,.0f}台（≤B满产{B_EFF:,}）', 'MB-04'),
        ('B厂产能首超并行目标', '2026-03（达产率70%→8,022台）', '2026-02达产率40%→4,584台<5,400未达', '爬坡推导'),
        ('B+C产能首超常态月均', f'2026-06（{B_EFF:,}+{C_EFF * C_RATES[6]:,.0f}={b_plus_c_jun:,.0f}台）',
         '2026-05合计11,460<18,000未就绪', '完全冗余就绪日'),
        ('应急加班档', f'B厂{B_OT:,}台/月（+15%毛产能×95.5%）',
         f'C厂{C_OT:,}台/月（+15%毛产能×96.0%）', 'MB-06，连续≤60天'),
    ]
    write_table(ws, '并行供货方案要点（MB-04/06）',
                ['条目', '常态口径', '边界/校验', '规则'], rows, [22, 58, 52, 12])
    save_wb(wb, os.path.join(ATT, '附件02_三基地产能与认证计划.xlsx'))


# ============================================================
# 附件03 质量与良品率记录
# ============================================================
def build_attachment3():
    wb, ws = new_book()
    ws.title = 'A厂近6月良品率'
    rows = [(m, f'{y * 100:.1f}%', '在产') for m, y in A_YIELD_6M]
    avg = sum(y for _, y in A_YIELD_6M) / len(A_YIELD_6M)
    rows.append(('近6月均值', f'{avg * 100:.1f}%', f'→有效产能=25,000×{avg * 100:.1f}%={A_EFF:,}台/月'))
    write_table(ws, '附件03 A厂（佛山）近6月良品率记录',
                ['月份', '良品率', '产线状态'], rows, [12, 12, 60])

    ws = wb.create_sheet('B厂预计良品率依据')
    rows = [(m, f'{y * 100:.1f}%') for m, y in B_YIELD_BASIS]
    bavg = sum(y for _, y in B_YIELD_BASIS) / len(B_YIELD_BASIS)
    rows.append(('B厂同平台蒸锅线近6月均值', f'{bavg * 100:.1f}%'))
    write_table(ws, 'B厂预计良品率95.5%依据（同平台产线+打样验证）',
                ['月份/批次', '良品率'], rows, [30, 12])

    ws = wb.create_sheet('打样与C厂依据')
    rows = [(f'B厂{n}', f'{y * 100:.1f}%', 'FM-02认证打样') for n, y in B_SAMPLE]
    rows.append(('B厂认证口径取值', '95.5%', '打样均值与平台历史均值之间取保守值'))
    rows.append(('C厂改造线预计', '96.0%', '集团标准自动化产线，改造后按A厂同口径'))
    write_table(ws, 'B厂打样批次与C厂预计良品率依据',
                ['批次/产线', '良品率', '说明'], rows, [26, 12, 50])

    ws = wb.create_sheet('质量补充指标')
    rows = [
        ('出货PPM', f"{QUALITY_EXTRA['出货PPM']:,}", 'A厂近12月出货不良百万分率'),
        ('来料合格率', f"{QUALITY_EXTRA['来料合格率'] * 100:.1f}%", '芯体/无纺布/包材进料检验'),
        ('CAPA及时率', f"{QUALITY_EXTRA['CAPA及时率'] * 100:.0f}%", '纠正预防措施按期关闭率'),
        ('降级关注', 'B/C厂投产首月良品率连续2周<93.0%触发复审', 'MB-08结论联动条件'),
    ]
    write_table(ws, '质量补充指标（A厂）',
                ['指标', '数值', '说明'], rows, [16, 46, 66])
    save_wb(wb, os.path.join(ATT, '附件03_质量与良品率记录.xlsx'))


# ============================================================
# 附件04 停产记录与断供情景参数
# ============================================================
def build_attachment4():
    wb, ws = new_book()
    ws.title = 'A厂近36月停产记录'
    rows = [(m, cause, d, tag) for m, cause, d, tag in OUTAGE_HIST]
    unplan = sum(d for _, _, d, t in OUTAGE_HIST if '非计划' in t)
    rows.append(('近36月合计', '—', unplan, '非计划停产合计天数（计划保养3天不计）'))
    write_table(ws, '附件04 A厂（佛山）近36月停产记录（2023-09~2025-10）',
                ['月份', '事由', '停产天数', '类型'], rows, [12, 30, 12, 30])

    ws = wb.create_sheet('断供情景参数')
    rows = [
        ('E1 小故障停产', 'A厂停产10天@2026-04（B满产/C未投产，需求17,000台）', '设备小故障/局部停线'),
        ('E2 台风季中断', 'A厂停产21天@2026-08（台风高发季，需求16,000台）', '台风/暴雨非计划停产'),
        ('E3 长期断供', 'A厂停产30天@2026-05（整月，需求16,500台，C放行前）', '环保整改/重大故障≥30天'),
        ('E4 极端叠加', 'A厂停产30天@2026-11（双11峰值月，需求28,000台）', '极端叠加压力测试'),
        ('E5 区域性灾害', 'A+B厂同时停产30天@2026-08（需求16,000台，仅C兜底）', '台风路径覆盖华南+华东'),
    ]
    write_table(ws, '断供情景假设（MB-05）',
                ['情景', '假设', '触发事由'], rows, [16, 58, 40])

    ws = wb.create_sheet('测算口径与参数')
    rows = [
        ('日供口径', '日供=基地月有效产能÷30（MB-05）', '月口径折算'),
        ('窗口缺口', '窗口需求−窗口可供（停产期未停产基地全力供货，不受并行比例限制）', '顺延件数'),
        ('全月缺口', '月需求−全月可供（停产基地恢复后剩余天数按满产计、未停产基地全月按月产能计）', '永久损失口径'),
        ('应急加班', '断供应急可启用加班档=设计产能×1.15×良品率，连续≤60天（MB-06）', f'B厂{B_OT:,}/C厂{C_OT:,}台/月'),
        ('损失单价', f'{PRICE}元/台（含税供货结算价，2026协议价）', '损失金额=全月缺口×单价'),
        ('缺口取整', '缺口件数四舍五入取整后乘单价', 'MB-05统计口径'),
    ]
    write_table(ws, '断供测算口径与参数（MB-05/06）',
                ['参数', '口径/数值', '说明'], rows, [16, 78, 40])
    save_wb(wb, os.path.join(ATT, '附件04_停产记录与断供情景参数.xlsx'))


# ============================================================
# 附件05 多基地供货评估规则
# ============================================================
def build_attachment5():
    wb, ws = new_book()
    ws.title = '评估规则'
    rows = [(r, n, c, p, s) for r, n, c, p, s in RULES]
    write_table(ws, f'棉朵BloomBaby · {SKU}多基地断供切换评估 · 附件05 评估规则MB-01~08（唯一判定依据）',
                ['规则编号', '规则名称', '判定口径', '阈值/参数', '适用范围'],
                rows, [10, 14, 100, 30, 14])
    save_wb(wb, os.path.join(ATT, '附件05_多基地供货评估规则.xlsx'))


# ============================================================
# 交付物 FM-02多基地断供切换供货能力评估报告
# ============================================================
def build_deliverable(cal):
    wb, ws = new_book()
    ws.title = '评估口径与集中度风险'
    rows = [
        ('评估对象', f'{SKU}主供{SUPPLIER}（{BASE_A}/{BASE_B}/{BASE_C}）', 'MB-01多基地口径'),
        ('评估基准日', BASE_DATE, 'B厂认证启动前评估'),
        ('近12月出货集中度', f'A厂出货占比=100%（{HIST_TOTAL:,}台全部A厂）',
         'B/C出货=0，单点依赖'),
        ('2026常态月均', f'{MONTHLY_AVG:,.0f}台/月', f'年度合计{DEMAND_TOTAL:,}÷12'),
        ('峰值月', f'{PEAK_MONTH}={PEAK_DEMAND:,}台（双11）', 'A单厂有效产能24,000<28,000缺口4,000'),
        ('有效产能', f'A={A_EFF:,}/B={B_EFF:,}/C={C_EFF:,}台/月',
         '设计×良品率（MB-02）：25,000×96.0%/12,000×95.5%/18,000×96.0%'),
        ('替代产能缺口', '现状18,000台/月(100%)→B达产后6,540台/月(覆盖63.7%)→B+C达产后0',
         '现状B/C未投产替代产能=0'),
        ('产能集中度', '现状A=100%；认证后A=45.5%/B=21.7%/C=32.8%',
         'A=24,000/52,740'),
        ('集中度评级', '高风险（单点依赖100%+断供全量缺口）', 'MB-08现状判定基础'),
    ]
    write_table(ws, f'棉朵BloomBaby · Sheet1 评估口径与集中度风险（{BASE_DATE}）',
                ['评估项', '结果', '依据/口径'], rows, [20, 64, 56])

    ws = wb.create_sheet('认证周期推导')
    rows = []
    for base, tag in [('B', 'B厂·宁波（产线已建成）'), ('C', 'C厂·成都（产线改造+认证）')]:
        for name, wd, s, e, note in cal[base]:
            rows.append((tag.split('·')[0], name, wd, f'{fd(s)}~{fd(e)}', note))
        total_wd = 60 if base == 'B' else C_RETROFIT_WD + 60
        rows.append((tag.split('·')[0], '放行日', f'wd{total_wd}',
                     fd(workday_date(total_wd, B_CERT_START if base == 'B' else C_CERT_START)),
                     '批量放行评审通过'))
    write_table(ws, 'Sheet2 备选基地认证周期逐阶段日历（MB-03）',
                ['基地', '阶段', '工作日区间', '日历区间', '说明'],
                rows, [8, 34, 12, 26, 44])

    ws = wb.create_sheet('并行供货爬坡曲线')
    rows = []
    for m, (mo, d, tag) in enumerate(DEMAND_2026, 1):
        sup = monthly_supply(m)
        total = sup['A'] + sup['B'] + sup['C']
        cov = total / d * 100
        ready = '完全冗余就绪' if m >= 6 else ('并行爬坡期' if m >= 2 else '认证期')
        rows.append((mo, d, f"{sup['A']:,.0f}", f"{B_RATES[m] * 100:.0f}%",
                     f"{sup['B']:,.0f}", f"{C_RATES[m] * 100:.0f}%",
                     f"{sup['C']:,.0f}", f"{total:,.0f}", f'{cov:.1f}%', ready))
    write_table(ws, 'Sheet3 并行供货爬坡曲线（2026-01~12，满产可供口径MB-04）',
                ['月份', '月需求(台)', 'A可供', 'B达产率', 'B可供', 'C达产率', 'C可供', '三厂合计可供', '覆盖率', '阶段判定'],
                rows, [9, 13, 12, 9, 13, 9, 13, 15, 9, 12])
    par_target = MONTHLY_AVG * PARALLEL_SHARE
    par_peak = PEAK_DEMAND * PARALLEL_SHARE
    b_plus_c_jun = B_EFF + C_EFF * C_RATES[6]
    rows_note = [
        ('并行目标', f'B厂常态承担30%={par_target:,.0f}台/月；双11月30%={par_peak:,.0f}台',
         'B厂产能2026-03首超目标(8,022≥5,400)；双11月8,400≤11,460'),
        ('就绪日推导', f'B+C产能2026-06={b_plus_c_jun:,.0f}台首超常态月均18,000台',
         '2026-05合计11,460<18,000未就绪；2026-06起完全冗余可用'),
        ('A厂单厂缺口', '仅2026-11双11月：28,000−24,000=4,000台',
         '其余月份A厂单厂可覆盖常态需求'),
    ]
    ws.append([])
    start_row = ws.max_row + 1
    for c, h in enumerate(['附注', '内容', '校验'], 1):
        ws.cell(row=start_row, column=c, value=h)
    style_header(ws, start_row, 3)
    for i, r in enumerate(rows_note, start_row + 1):
        for c, v in enumerate(r, 1):
            ws.cell(row=i, column=c, value=v)
    autowidth(ws, [14, 62, 60])

    ws = wb.create_sheet('断供情景压力测试')
    rows = []
    for code, name, mlabel, days, dem, down, note in SCENARIOS:
        mi = scenario_month_index(mlabel)
        e = outage_eval(dem, days, mi, ot=False, down=down)
        # 应急档：仅对未停产基地启用加班（停产基地无产能可加）
        e_ot = outage_eval(dem, days, mi, ot=True, down=down)
        down_txt = '+'.join(down) + '停'
        rows.append((code, name, f'{mlabel}{down_txt}{days}天', f'{dem:,}',
                     f"窗口顺延{i0(e['window_gap']):,}件",
                     f"全月缺口{i0(e['month_gap']):,}件",
                     f"损失¥{i0(e['month_gap']) * PRICE:,}",
                     f"加班档缺口{i0(e_ot['month_gap']):,}件/¥{i0(e_ot['month_gap']) * PRICE:,}",
                     note))
    write_table(ws, 'Sheet4 断供情景压力测试（MB-05/06：日供=月有效产能÷30，损失=缺口×¥180）',
                ['情景', '名称', '假设', '月需求(台)', '窗口顺延(件)', '全月缺口(件)', '损失金额(元)', '加班档缺口/损失', '事由'],
                rows, [7, 14, 20, 11, 14, 13, 16, 24, 34])

    # 窗口期敏感性：A厂整月停产30天@认证→冗余就绪窗口
    win_rows = []
    for mlabel in WINDOW_MONTHS:
        mi = scenario_month_index(mlabel)
        dem = DEMAND_2026[mi - 1][1]
        sup = monthly_supply(mi)
        avail = sup['B'] + sup['C']          # A 停产整月→仅B+C可供
        gap = max(0, dem - avail)
        win_rows.append((mlabel, f'{dem:,}', f'{avail:,.0f}',
                         f'{gap:,.0f}' if gap > 0 else '0',
                         f'¥{i0(gap) * PRICE:,}' if gap > 0 else '¥0',
                         '冗余就绪' if gap == 0 and mlabel >= '2026-06' else ('缺口' if gap > 0 else '—')))
    ws2 = wb.create_sheet('窗口期敏感性')
    write_table(ws2, 'Sheet4b 切换窗口期敏感性（A厂整月停产30天@认证→冗余就绪窗口，MB-07）',
                ['月份', '月需求(台)', 'B+C可供(台)', '缺口(台)', '损失金额(元)', '判定'],
                win_rows, [10, 13, 15, 12, 16, 12])

    ws = wb.create_sheet('结论与条件清单')
    rows = [
        ('现状评级', '不满足',
         'A厂出货占比100%单点依赖；断供即全量缺口；双11月A单厂缺口4,000台；认证前窗口期零兜底（MB-08）'),
        ('方案评级', '有条件满足',
         'B厂2026-01-23放行+并行30%；C厂改造认证按计划2026-05-15放行→2026-06完全冗余就绪（B+C=18,372≥18,000）；E3（C投产前整月断供）缺口5,040件须加班/提前C投产；E4双11月B+C覆盖102.6%；E5区域灾害仅C兜底缺口1,312件（MB-08）'),
        ('条件①', 'B厂认证不晚于2026-01-23放行', '供应链中心跟踪五阶段进度周报'),
        ('条件②', 'C厂产线改造+认证按计划2026-05-15放行', '改造60wd+认证60wd=120wd节点承诺'),
        ('条件③', '并行爬坡按计划：B厂02=40%/03=70%/04=100%；C厂06=40%/07=65%/08=85%/09=100%', '达产率月度复核'),
        ('条件④', '2026-03起B厂承担常态30%份额（5,400台/月）并签质量协议', '双11月同步30%（8,400台）'),
        ('条件⑤', '断供应急预案：加班+15%、C厂投产节点、切换SOP演练', 'E3/E5情景桌面推演+实操演练'),
        ('条件⑥', 'C投产前（≤2026-05）A厂断供≥21天触发C厂投产提前/外协兜底预案', '对照E3缺口5,040件/¥907,200'),
        ('条件⑦', '双11前完成A+B+C三厂联合满产演练，验证覆盖率≥150%', '目标=52,740÷28,000=188.4%'),
        ('残余风险', 'E4双11月B+C覆盖仅102.6%（余740件）依赖应急加班；2026-01~05窗口期A厂整月断供缺口最高11,978件/¥2,156,040；区域性台风可同时影响A+B（E5仅C兜底缺口1,312件）',
         f'加班档B+C=33,051件可提升至118.0%；C厂（西南内陆）是地理冗余关键'),
    ]
    write_table(ws, 'Sheet5 结论分级与落地条件清单（MB-08）',
                ['条目', '内容', '执行要求'], rows, [12, 84, 62])
    save_wb(wb, os.path.join(DEL, 'FM-02多基地断供切换供货能力评估报告.xlsx'))


def write_stats(cal):
    scen_stats = []
    for code, name, mlabel, days, dem, down, note in SCENARIOS:
        mi = scenario_month_index(mlabel)
        e = outage_eval(dem, days, mi, ot=False, down=down)
        e_ot = outage_eval(dem, days, mi, ot=True, down=down)
        scen_stats.append({
            'code': code, 'name': name, 'month': mlabel, 'days': days,
            'demand': dem, 'down': list(down),
            'window_gap': i0(e['window_gap']),
            'month_gap': i0(e['month_gap']),
            'loss': i0(e['month_gap']) * PRICE,
            'ot_gap': i0(e_ot['month_gap']),
            'ot_loss': i0(e_ot['month_gap']) * PRICE,
        })
    win_stats = []
    for mlabel in WINDOW_MONTHS:
        mi = scenario_month_index(mlabel)
        dem = DEMAND_2026[mi - 1][1]
        sup = monthly_supply(mi)
        avail = sup['B'] + sup['C']
        gap = max(0, dem - avail)
        win_stats.append({'month': mlabel, 'demand': dem,
                          'b_plus_c': avail, 'gap': i0(gap),
                          'loss': i0(gap) * PRICE,
                          'ready': gap == 0})
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby FM-02辅食机主供明厨智能：华南A厂单一依赖100%——多基地断供切换评估（集中度+认证周期+并行爬坡+断供压力测试）',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705057120030887706 ability文本5个条目，去除旧后缀[5/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'demand': {
            'hist_months': HIST_MONTHS,
            'hist_ship': HIST_SHIP,
            'hist_total': HIST_TOTAL,
            'hist_avg': round(HIST_AVG, 1),
            'a_share_hist': 1.0,
            'forecast_2026': {m: d for m, d, _ in DEMAND_2026},
            'forecast_total': DEMAND_TOTAL,
            'monthly_avg': MONTHLY_AVG,
            'peak_month': PEAK_MONTH,
            'peak_demand': PEAK_DEMAND,
        },
        'capacity': {
            'A': {'design': A_DESIGN, 'yield': A_YIELD, 'eff': A_EFF},
            'B': {'design': B_DESIGN, 'yield': B_YIELD, 'eff': B_EFF},
            'C': {'design': C_DESIGN, 'yield': C_YIELD, 'eff': C_EFF},
            'ot_gross_pct': OT_GROSS_PCT,
            'B_ot': B_OT, 'C_ot': C_OT,
            'total_eff': A_EFF + B_EFF + C_EFF,
            'a_capacity_share_after': A_EFF / (A_EFF + B_EFF + C_EFF),
            'parallel_target': MONTHLY_AVG * PARALLEL_SHARE,
            'parallel_peak': PEAK_DEMAND * PARALLEL_SHARE,
        },
        'certification': {
            'workday_rule': '周一至周五连续推算，不扣法定节假日',
            'B_start': fd(B_CERT_START), 'B_release': fd(workday_date(60, B_CERT_START)),
            'C_start': fd(C_CERT_START), 'C_release': fd(workday_date(C_RETROFIT_WD + 60, C_CERT_START)),
            'B_stages': [(n, wd, fd(s), fd(e)) for n, wd, s, e, _ in cal['B']],
            'C_stages': [(n, wd, fd(s), fd(e)) for n, wd, s, e, _ in cal['C']],
        },
        'ramp': {
            'B_rates': B_RATES,
            'C_rates': C_RATES,
            'parallel_ready_B': '2026-03',
            'redundancy_ready': '2026-06',
            'A_single_gap_peak': PEAK_DEMAND - A_EFF,
        },
        'scenarios': scen_stats,
        'window_sensitivity': win_stats,
        'conclusion': {
            'current_grade': '不满足',
            'plan_grade': '有条件满足',
            'conditions': 7,
            'E4_coverage': (B_EFF + C_EFF) / PEAK_DEMAND,
            'E4_ot_coverage': (B_OT + C_OT) / PEAK_DEMAND,
        },
        'equations': {
            'concentration': f'近12月出货{HIST_TOTAL:,}台全部A厂→占比100%；2026月均={DEMAND_TOTAL:,}÷12={MONTHLY_AVG:,.0f}',
            'capacity': f'A=25,000×0.960={A_EFF:,}；B=12,000×0.955={B_EFF:,}；C=18,000×0.960={C_EFF:,}',
            'cert': 'B=60wd(11-03起)→2026-01-23放行；C=改造60wd+认证60wd=120wd(12-01起)→2026-05-15放行',
            'ready': '并行目标=18,000×30%=5,400；B产能2026-03(8,022)首超；B+C=18,372@2026-06首超18,000→就绪',
            'outage': 'E1顺延1,847/缺口0；E2缺口0；E3缺口5,040=¥907,200(加班3,321=¥597,780)；E4覆盖102.6%；E5仅C兜底缺口1,312=¥236,160(加班0)',
            'window': 'A整月停产@01~05→缺口16,000/11,916/11,978/5,540/5,040→¥2,880,000~¥907,200；@06月缺口0',
        },
        'boundary_cases': [
            'A厂单厂有效产能24,000<双11月28,000→峰值月缺口4,000台，B/C并行是刚需',
            'B厂放行2026-01-23恰逢春节前，达产率爬坡自2026-02起',
            'C厂改造60wd+认证60wd=120wd→2026-05-15放行，冗余就绪2026-06',
            'E4双11月B+C覆盖102.6%仅余740件冗余，须应急加班档(33,051件)兜底',
            '认证完成(1-23)≠冗余就绪(6月)：窗口期A厂整月断供缺口最高11,978件/¥2,156,040',
            'E5区域性灾害（台风覆盖华南+华东）仅C厂兜底缺口1,312件→C厂地理冗余关键',
            'E1窗口顺延1,847件但全月净缺口0→区分顺延与永久损失口径',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate(cal):
    # 需求与集中度
    assert len(HIST_SHIP) == 12 and sum(HIST_SHIP) == 203000
    assert HIST_TOTAL == 203000 and abs(HIST_AVG - 203000 / 12) < 0.01
    assert DEMAND_TOTAL == 216000 and MONTHLY_AVG == 18000
    assert PEAK_DEMAND == 28000 and PEAK_DEMAND > A_EFF
    # 产能
    assert A_EFF == 24000 and B_EFF == 11460 and C_EFF == 17280
    assert B_OT == 13179 and C_OT == 19872
    assert A_EFF + B_EFF + C_EFF == 52740
    # 认证日历
    assert fd(workday_date(60, B_CERT_START)) == '2026-01-23'
    assert fd(workday_date(C_RETROFIT_WD + 60, C_CERT_START)) == '2026-05-15'
    assert cal['B'][-1][3] == date(2026, 1, 23)
    assert cal['C'][-1][3] == date(2026, 5, 15)
    assert cal['C'][0][1] == 'wd1-60' and '产线改造' in cal['C'][0][0]
    # 爬坡与就绪
    assert abs(B_EFF * B_RATES[3] - 8022) < 0.01 and abs(B_EFF * B_RATES[2] - 4584) < 0.01
    par_target = MONTHLY_AVG * PARALLEL_SHARE
    assert par_target == 5400
    assert B_EFF * B_RATES[3] >= par_target and B_EFF * B_RATES[2] < par_target
    # B+C 首超常态月均：2026-06
    for m in range(1, 13):
        bc = B_EFF * B_RATES[m] + C_EFF * C_RATES[m]
        if m == 6:
            assert abs(bc - 18372) < 0.01 and bc >= MONTHLY_AVG
        elif m < 6:
            assert bc < MONTHLY_AVG, (m, bc)
        else:
            assert bc >= MONTHLY_AVG, (m, bc)
    assert abs(B_EFF + C_EFF * C_RATES[5] - 11460) < 0.01   # 2026-05 B+C=11,460<18,000
    assert PEAK_DEMAND * PARALLEL_SHARE == 8400 <= B_EFF
    # 情景 E1~E5
    mi = lambda s: scenario_month_index(s)
    e1 = outage_eval(17000, 10, mi('2026-04'), down=('A',))
    assert i0(e1['window_gap']) == 1847 and i0(e1['month_gap']) == 0
    e2 = outage_eval(16000, 21, mi('2026-08'), down=('A',))
    assert i0(e2['month_gap']) == 0 and i0(e2['window_gap']) == 0
    e3 = outage_eval(16500, 30, mi('2026-05'), down=('A',))
    e3ot = outage_eval(16500, 30, mi('2026-05'), ot=True, down=('A',))
    assert i0(e3['month_gap']) == 5040 and i0(e3['month_gap']) * PRICE == 907200
    assert i0(e3ot['month_gap']) == 3321
    e4 = outage_eval(28000, 30, mi('2026-11'), down=('A',))
    assert i0(e4['month_gap']) == 0
    cov4 = (B_EFF + C_EFF) / PEAK_DEMAND
    assert abs(cov4 - 1.0264) < 0.001
    assert (B_OT + C_OT) / PEAK_DEMAND > 1.17
    e5 = outage_eval(16000, 30, mi('2026-08'), down=('A', 'B'))
    e5ot = outage_eval(16000, 30, mi('2026-08'), ot=True, down=('A', 'B'))
    assert i0(e5['month_gap']) == 1312 and i0(e5['month_gap']) * PRICE == 236160
    assert i0(e5ot['month_gap']) == 0
    # 窗口期（A整月停产）
    win_gaps = {}
    for mlabel in WINDOW_MONTHS:
        m = mi(mlabel)
        dem = DEMAND_2026[m - 1][1]
        avail = B_EFF * B_RATES[m] + C_EFF * C_RATES[m]
        win_gaps[mlabel] = max(0, dem - avail)
    assert i0(win_gaps['2026-01']) == 16000
    assert i0(win_gaps['2026-02']) == 11916
    assert i0(win_gaps['2026-03']) == 11978
    assert i0(win_gaps['2026-04']) == 5540
    assert i0(win_gaps['2026-05']) == 5040
    assert win_gaps['2026-06'] == 0
    assert i0(win_gaps['2026-03']) * PRICE == 2156040   # 最大窗口损失
    print('validate OK: 集中度100%/月均18,000/峰值28,000 '
          'B放行2026-01-23 C放行2026-05-15 就绪2026-06 '
          'E1顺延1,847/缺口0 E2缺口0 E3缺口5,040=¥907,200 E4覆盖102.6% '
          'E5仅C兜底缺口1,312=¥236,160 窗口缺口最大11,978=¥2,156,040 '
          '结论=现状不满足→方案有条件满足')


def main():
    cal = cert_calendar()
    validate(cal)
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable(cal)
    write_stats(cal)


if __name__ == '__main__':
    main()
