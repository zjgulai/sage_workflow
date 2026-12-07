#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467600949028 评估供应商供货能力（P1 meta_hit=true）
# 场景：棉朵BloomBaby NB-DB01纸尿裤主供恒萱卫品（滁州工厂·单厂口径）
#       2026年货节3倍峰值需求——产能爬坡曲线推演+满足度分层+交期置信度分级。
# 全部派生数字由本脚本重算断言：常态均值/有效产能/达产周数/三层满足度/
# 弹性上限/加权准时率/大促置信度/缓冲天数/结论分级。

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

TID = '7709037467600949028'
BASE_DATE = '2025-11-01'
SKU = 'NB-DB01 云朵Air日用纸尿裤'
SUPPLIER = '恒萱卫品（滁州工厂，SUP-HX01/A1厂）'
PROMO = '2026年货节（2026-01-10~2026-02-17）'

# ---------- 口径常量（唯一事实源，全部由附件05规则引用） ----------
PEAK_MULT = 3                      # HC-01 峰值倍数
PEAK_START, PEAK_END = date(2026, 1, 5), date(2026, 2, 8)   # 峰值窗口5周
PEAK_WEEKS = ((PEAK_END - PEAK_START).days + 1) // 7        # 35天→5周
LINES = 4
LINE_CAP = 28000                   # 件/周
DESIGN_WEEKLY = LINES * LINE_CAP   # 112,000
U0 = 0.66                          # 当前利用率（2025-10-27周）
U_CAP = 0.95                       # 可达利用率上限
RAMP_PP = 0.07                     # 周爬坡率 +7pp
RAMP_START = date(2025, 11, 3)     # 周一
YIELD_NORMAL = 0.96                # 利用率≤90% 良品率（近6月均值）
YIELD_HIGH = 0.95                  # 利用率>90% 良品率（历史高负荷月份均值）
YIELD_SWITCH = 0.90                # 良品率分档阈值
MIN_LEAD_WEEKS = 2                 # 达产须早于窗口起点≥2周
OT_CAP_PCT = 0.10                  # 加班毛增量≤设计产能10%
OT_GROSS = int(DESIGN_WEEKLY * OT_CAP_PCT)          # 11,200
OT_EFF = OT_GROSS * YIELD_HIGH                      # 10,640
OS_CAP_PCT = 0.15                  # 外包≤峰值周需求15%
OS_COMMITTED = 9600                # 宏康代工承诺（已资质预审）
OS_LOCK_DATE = '2025-12-20'
FLEX_MAX_WEEKS = 6                 # 弹性连续启用≤6周
OTD_A, OTD_B, OTD_PROMO_MIN = 0.975, 0.95, 0.90     # HC-06 分级阈值
COMMIT_LEAD = 14                   # 常态承诺交期(天)
BUFFER_DAYS = 3                    # 大促缓冲 +3 天

# ---------- 附件01：近13周周需求（件），合计=520,000、均值=40,000 ----------
WEEK_DEMAND = [39200, 40800, 38900, 41100, 40300, 39700, 40900,
               38600, 41200, 40400, 39800, 40500, 38600]
W13_END = date(2025, 10, 26)       # 第13周周日（基准日前最近完整周）

NORMAL_WEEKLY = sum(WEEK_DEMAND) // len(WEEK_DEMAND)      # 40,000
PEAK_WEEKLY = NORMAL_WEEKLY * PEAK_MULT                   # 120,000
PEAK_TOTAL = PEAK_WEEKLY * PEAK_WEEKS                     # 600,000
OS_CAP = int(PEAK_WEEKLY * OS_CAP_PCT)                    # 18,000

# ---------- 附件03：良品率记录 ----------
YIELD_6M = [('2025-05', 78.0, 96.2), ('2025-06', 80.5, 95.8),
            ('2025-07', 82.0, 96.1), ('2025-08', 83.5, 96.0),
            ('2025-09', 84.0, 95.9), ('2025-10', 85.0, 96.0)]
YIELD_HIGHLOAD = [('2024-12', 92.5, 95.2), ('2025-01', 94.0, 94.9),
                  ('2025-02', 91.5, 94.9)]
QUALITY_EXTRA = {'PPM': 1850, '来料合格率': 0.972, 'CAPA及时率': 0.93}

# ---------- 附件04：近12月交期记录（月/出货批次/准时批次/平均交期天/大促标记） ----------
OTD = [
    ('2024-11', 210, 199, 16.8, '双11'),
    ('2024-12', 185, 180, 13.2, ''),
    ('2025-01', 195, 183, 16.5, '年货节'),
    ('2025-02', 160, 156, 14.0, ''),
    ('2025-03', 175, 170, 13.6, ''),
    ('2025-04', 168, 163, 13.9, ''),
    ('2025-05', 180, 174, 13.7, ''),
    ('2025-06', 172, 165, 14.1, ''),
    ('2025-07', 178, 172, 13.8, ''),
    ('2025-08', 182, 176, 13.5, ''),
    ('2025-09', 188, 181, 13.9, ''),
    ('2025-10', 190, 184, 13.6, ''),
]

# ---------- 附件05：评估规则 HC-01~08 ----------
RULES = [
    ('HC-01', '评估口径', '单厂口径：仅评估恒萱卫品滁州工厂（SUP-HX01/A1厂）主供产能，不含多基地/备份切换（另立专项评估）；常态周需求=附件01近13周出货均值；峰值周需求=常态周需求×3', '常态×3', '全部判定'),
    ('HC-02', '有效产能', '有效周产能=设计周产能×利用率×良品率；良品率分档：利用率≤90%取近6月均值96.0%，>90%取历史高负荷月份均值95.0%', '设计112,000/良品率分档', '产能核算'),
    ('HC-03', '爬坡曲线', '周爬坡率上限+7pp利用率；可达利用率上限95%；达产周数=⌈(95%−当前利用率)/7%⌉；达产须早于峰值窗口起点≥2周，否则判定不满足', '+7pp/周·上限95%·提前≥2周', '爬坡推演'),
    ('HC-04', '满足度分层', '峰值周满足度=有效周产能/峰值周需求，按弹性启用分三层测算：基础（无弹性）/含加班/含加班+外包；逐层输出满足度与缺口或盈余', '三层分层', '峰值测算'),
    ('HC-05', '弹性上限', '加班毛增量≤设计产能10%（有效增量按高负荷良品率折算）；外包≤峰值周需求15%且须为已通过资质预审代工厂、2025-12-20前锁量；弹性连续启用≤6周', '10%/15%/6周', '弹性合规'),
    ('HC-06', '交期置信度', '近12月加权准时率分级：A≥97.5%/B[95%,97.5%)/C<95%；大促月份（双11+年货节）单独加权，落入[90%,95%)判「低置信须附加缓冲」、<90%判不满足；缓冲=大促平均交期与承诺交期差向上取整', 'A97.5/B95/大促90', '交期分级'),
    ('HC-07', '质量联动降级', '爬坡段（利用率>90%）良品率连续2周<95.0%即触发降级，结论下调一级；发生降级时同步启动备选供应商寻源', '连续2周<95.0%', '监控触发'),
    ('HC-08', '结论分级', '可满足=基础有效产能≥峰值需求且大促交期置信度≥95%；有条件满足=含弹性后满足度≥100%且弹性未超上限且大促交期置信度≥90%且达产早于窗口起点≥2周；不满足=含弹性后仍<100%或大促交期置信度<90%或达产晚于窗口起点−2周', '三级分级', '结论输出'),
]


def weeks_of_demand():
    """近13周明细（周一~周日），W13=2025-10-20~10-26。"""
    out = []
    for i, d in enumerate(WEEK_DEMAND, 1):
        end = W13_END - timedelta(days=(13 - i) * 7)
        start = end - timedelta(days=6)
        out.append((f'W{i}', start, end, d))
    return out


def ramp_plan():
    """逐周爬坡：U_k=min(U0+7pp×k,95%)，达产周数=⌈(U_CAP-U0)/RAMP_PP⌉。"""
    n = math.ceil((U_CAP - U0) / RAMP_PP)
    rows = []
    for k in range(1, n + 1):
        u = min(U0 + RAMP_PP * k, U_CAP)
        y = YIELD_NORMAL if u <= YIELD_SWITCH else YIELD_HIGH
        gross = DESIGN_WEEKLY * u
        eff = gross * y
        start = RAMP_START + timedelta(days=(k - 1) * 7)
        end = start + timedelta(days=6)
        rows.append(dict(week=f'W{k}', start=start, end=end, u=u,
                         yield_=y, gross=gross, eff=eff,
                         reach=u >= U_CAP))
    return rows, n


def satisfaction():
    """HC-04 三层满足度。"""
    base = DESIGN_WEEKLY * U_CAP * YIELD_HIGH                    # 101,080
    t2 = base + OT_EFF                                           # 111,720
    t3 = t2 + OS_COMMITTED                                       # 121,320
    return [
        dict(tier='①基础口径（无弹性）', cap=base,
             sat=base / PEAK_WEEKLY, gap=PEAK_WEEKLY - base,
             verdict='不满足（缺口18,920件/周）'),
        dict(tier='②含加班弹性', cap=t2,
             sat=t2 / PEAK_WEEKLY, gap=PEAK_WEEKLY - t2,
             verdict='仍不满足（缺口8,280件/周）'),
        dict(tier='③含加班+外包弹性', cap=t3,
             sat=t3 / PEAK_WEEKLY, gap=PEAK_WEEKLY - t3,
             verdict='满足（盈余1,320件/周）'),
    ]


def otd_eval():
    """HC-06 加权准时率与大促月份单独分级。"""
    ship = sum(r[1] for r in OTD)
    ontime = sum(r[2] for r in OTD)
    all_rate = ontime / ship
    promo = [r for r in OTD if r[4]]
    p_ship = sum(r[1] for r in promo)
    p_ontime = sum(r[2] for r in promo)
    p_rate = p_ontime / p_ship
    p_lead = sum(r[1] * r[3] for r in promo) / p_ship
    n_ship = ship - p_ship
    n_lead = sum(r[1] * r[3] for r in OTD if not r[4]) / n_ship
    grade = 'A' if all_rate >= OTD_A else ('B' if all_rate >= OTD_B else 'C')
    promo_verdict = ('低置信·须附加缓冲' if p_rate >= OTD_PROMO_MIN
                     else '不满足')
    return dict(ship=ship, ontime=ontime, all_rate=all_rate, grade=grade,
                p_ship=p_ship, p_ontime=p_ontime, p_rate=p_rate,
                p_lead=p_lead, n_ship=n_ship, n_lead=n_lead,
                promo_verdict=promo_verdict,
                commit_promo=COMMIT_LEAD + BUFFER_DAYS)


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
# 附件01 年货节需求预测与峰值口径
# ============================================================
def build_attachment1():
    wb, ws = new_book()
    ws.title = '近13周周需求'
    rows = []
    for w, s, e, d in weeks_of_demand():
        rows.append((w, f'{fd(s)}~{fd(e)}', d))
    rows.append(('合计', '13周合计/均值', f'{sum(WEEK_DEMAND):,}件 / 均值{NORMAL_WEEKLY:,}件/周'))
    write_table(ws, f'棉朵BloomBaby · {SKU} · 附件01 近13周周需求明细（出货口径，2025-11-01）',
                ['周序', '区间', '出货需求(件)'], rows, [8, 30, 60])

    ws = wb.create_sheet('峰值口径')
    rows = [
        ('常态周需求', '近13周出货均值（唯一复算口径，HC-01）', f'{NORMAL_WEEKLY:,}件/周 = {sum(WEEK_DEMAND):,}÷13'),
        ('峰值倍数', '年货节大促峰值=常态周需求×3（HC-01，历史双11/年货节弹性3.0~3.4倍取保守3）', f'峰值周需求={PEAK_WEEKLY:,}件/周'),
        ('峰值窗口', f'{PROMO}备货+售卖峰值期：{fd(PEAK_START)}~{fd(PEAK_END)}共{PEAK_WEEKS}周', f'峰值期总需求={PEAK_TOTAL:,}件'),
        ('大促日历', '双11（2025-11-08~11-21已过峰）/年货节（2026-01-10~02-17）', '本评估覆盖年货节窗口'),
        ('评估对象', f'{SUPPLIER}，NB-DB01单厂主供', 'HC-01单厂口径，不含多基地切换'),
        ('评估基准日', BASE_DATE, '爬坡启动前评估'),
    ]
    write_table(ws, '峰值需求口径与评估边界（HC-01）',
                ['口径项', '口径内容', '数值/依据'], rows, [16, 70, 50])
    save_wb(wb, os.path.join(ATT, '附件01_年货节需求预测与峰值口径.xlsx'))


# ============================================================
# 附件02 供应商产能与爬坡计划
# ============================================================
def build_attachment2():
    wb, ws = new_book()
    ws.title = '产线与产能'
    rows = [(f'L{i}', '纸尿裤成型线', f'{LINE_CAP:,}', '三班制5天+周末加班槽', '在产')
            for i in range(1, LINES + 1)]
    rows.append(('合计', '4条产线', f'{DESIGN_WEEKLY:,}', '设计周产能（毛产能口径）', '—'))
    write_table(ws, f'附件02 {SUPPLIER} · 产线与设计产能（2025-11-01）',
                ['产线', '线型', '设计周产能(件)', '排班口径', '状态'],
                rows, [8, 16, 16, 40, 10])

    ws = wb.create_sheet('爬坡计划')
    rows = [
        ('当前利用率', f'{U0 * 100:.0f}%', '2025-10-27~11-02周在产口径'),
        ('可达利用率上限', f'{U_CAP * 100:.0f}%', '三班制+计划保养窗口约束，不可长期>95%'),
        ('爬坡启动日', fd(RAMP_START), '周一，供应商已确认排产'),
        ('周爬坡率', f'+{RAMP_PP * 100:.0f}pp/周', '设备调试+人力到岗约束上限'),
        ('达产周数', f'{math.ceil((U_CAP - U0) / RAMP_PP)}周', '⌈(95%−66%)/7%⌉=5周'),
        ('达产日', '2025-12-07', '第5周（2025-12-01~12-07）末达到95%'),
        ('达产合规', '早于峰值窗口起点2026-01-05约4周', 'HC-03要求≥2周'),
    ]
    write_table(ws, '产能爬坡计划参数（HC-03）',
                ['参数', '数值', '说明'], rows, [18, 40, 60])

    ws = wb.create_sheet('弹性方案')
    rows = [
        ('加班弹性', '周六加班2班', f'毛增量≤设计产能10%={OT_GROSS:,}件/周',
         f'有效增量按高负荷良品率95%折算={OT_EFF:,.0f}件/周',
         '仅大促窗口启用，连续≤6周'),
        ('外包弹性', '宏康代工（已通过资质预审）', f'承诺{OS_COMMITTED:,}件/周（验收合格入库口径）',
         f'上限=峰值周需求15%={OS_CAP:,}件/周',
         f'{OS_LOCK_DATE}前锁量签约，连续≤6周'),
    ]
    write_table(ws, '弹性产能方案（HC-05）',
                ['弹性类型', '方案', '产能口径', '上限校验', '约束'],
                rows, [12, 30, 40, 44, 36])
    save_wb(wb, os.path.join(ATT, '附件02_供应商产能与爬坡计划.xlsx'))


# ============================================================
# 附件03 质量与良品率记录
# ============================================================
def build_attachment3():
    wb, ws = new_book()
    ws.title = '近6月良品率'
    rows = [(m, f'{u:.1f}%', f'{y * 100:.1f}%', '≤90%利用率区间')
            for m, u, y in YIELD_6M]
    avg6 = sum(y for _, _, y in YIELD_6M) / len(YIELD_6M)
    rows.append(('近6月均值', '—', f'{avg6 * 100:.1f}%', 'HC-02良品率分档：≤90%取96.0%'))
    write_table(ws, '附件03 近6月良品率记录（利用率≤90%区间）',
                ['月份', '月平均利用率', '良品率', '分档说明'],
                rows, [12, 16, 12, 50])

    ws = wb.create_sheet('高负荷月份良品率')
    rows = [(m, f'{u:.1f}%', f'{y * 100:.1f}%', '大促高负荷（>90%利用率）')
            for m, u, y in YIELD_HIGHLOAD]
    avgh = sum(y for _, _, y in YIELD_HIGHLOAD) / len(YIELD_HIGHLOAD)
    rows.append(('高负荷均值', '—', f'{avgh * 100:.1f}%', 'HC-02良品率分档：>90%取95.0%'))
    write_table(ws, '历史高负荷月份良品率（利用率>90%区间）',
                ['月份', '月平均利用率', '良品率', '分档说明'],
                rows, [12, 16, 12, 50])

    ws = wb.create_sheet('质量补充指标')
    rows = [
        ('出货PPM', f"{QUALITY_EXTRA['PPM']:,}", '近12月出货不良百万分率'),
        ('来料合格率', f"{QUALITY_EXTRA['来料合格率'] * 100:.1f}%", '芯体/无纺布/包材进料检验'),
        ('CAPA及时率', f"{QUALITY_EXTRA['CAPA及时率'] * 100:.0f}%", '纠正预防措施按期关闭率'),
        ('降级触发线', '爬坡段（利用率>90%）连续2周良品率<95.0%', 'HC-07：触发即结论下调一级并启动备选寻源'),
    ]
    write_table(ws, '质量补充指标与降级触发线（HC-07）',
                ['指标', '数值', '说明'], rows, [16, 46, 66])
    save_wb(wb, os.path.join(ATT, '附件03_质量与良品率记录.xlsx'))


# ============================================================
# 附件04 交期达成与履约记录
# ============================================================
def build_attachment4():
    ev = otd_eval()
    wb, ws = new_book()
    ws.title = '近12月交期达成'
    rows = [(m, s, o, f'{o / s * 100:.1f}%', ld, tag if tag else '—')
            for m, s, o, ld, tag in OTD]
    rows.append(('近12月合计', ev['ship'], ev['ontime'],
                 f"{ev['all_rate'] * 100:.1f}%", '—', '加权准时率（HC-06分母）'))
    write_table(ws, '附件04 近12月出货批次与准时达成（2024-11~2025-10）',
                ['月份', '出货批次', '准时批次', '当月准时率', '平均交期(天)', '大促标记'],
                rows, [12, 11, 11, 12, 13, 12])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('承诺交期', f'{COMMIT_LEAD}天（下单到入库）', '常态采购协议条款'),
        ('加权准时率口径', 'Σ准时批次÷Σ出货批次（非月均简单平均）', f"近12月={ev['ontime']:,}÷{ev['ship']:,}={ev['all_rate'] * 100:.1f}%"),
        ('大促月份口径', '双11（2024-11）+年货节（2025-01）单独加权', f"={ev['p_ontime']}÷{ev['p_ship']}={ev['p_rate'] * 100:.1f}%"),
        ('分级阈值', 'A≥97.5%/B[95%,97.5%)/C<95%；大促[90%,95%)须附加缓冲、<90%不满足', '附件05 HC-06'),
        ('缺货免责说明', '2笔因棉朵端临时改单顺延的批次已按供应商口径计入准时（噪声<1%，已在原始记录剔除）', '数据噪声定性'),
    ]
    write_table(ws, '交期口径说明',
                ['口径项', '口径内容', '数值/说明'], rows, [18, 66, 56])
    save_wb(wb, os.path.join(ATT, '附件04_交期达成与履约记录.xlsx'))


# ============================================================
# 附件05 供货能力评估规则
# ============================================================
def build_attachment5():
    wb, ws = new_book()
    ws.title = '评估规则'
    rows = [(r, n, c, p, s) for r, n, c, p, s in RULES]
    write_table(ws, f'棉朵BloomBaby · {SKU}峰值供货能力评估 · 附件05 评估规则HC-01~08（唯一判定依据）',
                ['规则编号', '规则名称', '判定口径', '阈值/参数', '适用范围'],
                rows, [10, 14, 100, 30, 14])
    save_wb(wb, os.path.join(ATT, '附件05_供货能力评估规则.xlsx'))


# ============================================================
# 交付物 NB-DB01年货节峰值产能爬坡评估报告
# ============================================================
def build_deliverable(ramp, n_ramp, tiers, ev):
    wb, ws = new_book()
    ws.title = '评估口径与总体结论'
    rows = [
        ('评估对象', f'{SKU}主供{SUPPLIER}', 'HC-01单厂口径'),
        ('评估基准日', BASE_DATE, '爬坡启动前评估'),
        ('常态周需求', f'{NORMAL_WEEKLY:,}件/周', f'近13周均值={sum(WEEK_DEMAND):,}÷13'),
        ('峰值周需求', f'{PEAK_WEEKLY:,}件/周', f'=常态×{PEAK_MULT}（HC-01）'),
        ('峰值窗口', f'{fd(PEAK_START)}~{fd(PEAK_END)}（{PEAK_WEEKS}周）', f'{PROMO}，峰值期总需求{PEAK_TOTAL:,}件'),
        ('设计周产能', f'{DESIGN_WEEKLY:,}件', '4条产线×28,000'),
        ('达产有效产能', f'{DESIGN_WEEKLY * U_CAP * YIELD_HIGH:,.0f}件/周', '112,000×95%利用率×95%良品率（HC-02）'),
        ('达产时间', f'2025-12-07（{n_ramp}周爬坡）', f'{fd(RAMP_START)}启动+7pp/周，早于窗口起点约4周≥2周'),
        ('峰值满足度（含弹性）', f"{tiers[2]['cap']:,.0f}÷{PEAK_WEEKLY:,}={tiers[2]['sat'] * 100:.1f}%", '基础84.2%/含加班93.1%/含外包101.1%'),
        ('交期置信度', f"近12月加权{ev['all_rate'] * 100:.1f}%→B级；大促{ev['p_rate'] * 100:.1f}%→低置信须缓冲", 'HC-06'),
        ('总体结论', '有条件满足', 'HC-08：含弹性≥100%、弹性未超限、大促置信度≥90%、达产提前≥2周'),
    ]
    write_table(ws, f'棉朵BloomBaby · Sheet1 评估口径与总体结论（{BASE_DATE}）',
                ['评估项', '结果', '依据/口径'], rows, [20, 52, 62])

    ws = wb.create_sheet('产能爬坡推演')
    rows = []
    for r in ramp:
        rows.append((r['week'], f"{fd(r['start'])}~{fd(r['end'])}",
                     f"{r['u'] * 100:.0f}%",
                     f"{r['yield_'] * 100:.1f}%{'（>90%高负荷档）' if r['u'] > YIELD_SWITCH else '（≤90%常态档）'}",
                     f"{r['gross']:,.0f}", f"{r['eff']:,.0f}",
                     '≥常态40,000' if r['eff'] >= NORMAL_WEEKLY else '<常态缺口',
                     '✔达产' if r['reach'] else ''))
    rows.append(('达产校验', f'达产周数={n_ramp}周', '达产日2025-12-07',
                 '早于峰值窗口起点2026-01-05约4周', '—', '—', 'HC-03要求≥2周', '达标'))
    write_table(ws, 'Sheet2 产能爬坡曲线推演（HC-02/03）',
                ['爬坡周', '区间', '利用率', '良品率档', '毛产能(件/周)', '有效产能(件/周)', '常态需求覆盖', '达产标记'],
                rows, [9, 24, 9, 24, 15, 17, 15, 9])

    ws = wb.create_sheet('峰值满足度测算')
    rows = []
    for t in tiers:
        gap_txt = (f"缺口{t['gap']:,.0f}" if t['gap'] > 0
                   else f"盈余{-t['gap']:,.0f}")
        rows.append((t['tier'], f"{t['cap']:,.0f}", f"{PEAK_WEEKLY:,}",
                     f"{t['sat'] * 100:.1f}%", gap_txt, t['verdict']))
    rows.append(('弹性上限校验', f"加班毛增量{OT_GROSS:,}=设计10%上限（恰在上限）",
                 f"有效增量={OT_GROSS:,}×95%={OT_EFF:,.0f}",
                 f"外包{OS_COMMITTED:,}≤{OS_CAP:,}(峰值15%)",
                 f"弹性启用{PEAK_WEEKS}周≤{FLEX_MAX_WEEKS}周", '全部合规'))
    write_table(ws, 'Sheet3 峰值周需求满足度分层测算（HC-04/05）',
                ['测算层', '有效周产能(件)', '峰值周需求(件)', '满足度', '缺口/盈余(件/周)', '判定'],
                rows, [22, 34, 15, 10, 20, 30])

    ws = wb.create_sheet('交期置信度')
    rows = [
        ('近12月加权准时率', f"{ev['ontime']:,}÷{ev['ship']:,}={ev['all_rate'] * 100:.1f}%",
         'B级[95%,97.5%)', '常态承诺14天可置信'),
        ('大促月份加权准时率', f"{ev['p_ontime']}÷{ev['p_ship']}={ev['p_rate'] * 100:.1f}%",
         '[90%,95%)低置信', '2024-11双11+2025-01年货节，须附加缓冲'),
        ('平均交期对比', f"常态{ev['n_lead']:.1f}天 vs 大促{ev['p_lead']:.1f}天 vs 承诺{COMMIT_LEAD}天",
         f'缓冲+{BUFFER_DAYS}天', f"大促承诺交期放宽至{ev['commit_promo']}天写入协议"),
    ]
    write_table(ws, 'Sheet4 交期达成置信度分级（HC-06）',
                ['分级项', '计算', '分级/结论', '处置建议'],
                rows, [20, 56, 18, 50])

    ws = wb.create_sheet('结论与条件清单')
    rows = [
        ('评估结论', '有条件满足',
         '含弹性满足度101.1%≥100%、弹性未超上限、大促置信度94.3%≥90%、达产提前≥2周（HC-08）'),
        ('条件①', f'{fd(RAMP_START)}起按+7pp/周计划爬坡，2025-12-07前达95%利用率',
         '供应链中心周度复核达成率'),
        ('条件②', f'峰值窗口（{fd(PEAK_START)}~{fd(PEAK_END)}，{PEAK_WEEKS}周）全程启用加班弹性',
         f'周六2班，有效增量{OT_EFF:,.0f}件/周'),
        ('条件③', f'外包宏康代工{OS_COMMITTED:,}件/周于{OS_LOCK_DATE}前锁量签约',
         '按入库验收合格数计入'),
        ('条件④', f'大促订单承诺交期由{COMMIT_LEAD}天放宽至{ev["commit_promo"]}天',
         '+3天缓冲写入采购协议'),
        ('条件⑤', '爬坡段（利用率>90%）良品率连续2周<95.0%',
         '触发HC-07降级改判「不满足」并启动备选供应商寻源'),
        ('风险提示', '满足度盈余仅1.1%，加班或外包任一缺位即回落93.1%（缺口8,280件/周）',
         '外包锁量与加班排班落实是执行关键'),
    ]
    write_table(ws, 'Sheet5 结论与落地条件清单（HC-08）',
                ['条目', '内容', '执行要求'], rows, [12, 80, 60])
    save_wb(wb, os.path.join(DEL, 'NB-DB01年货节峰值产能爬坡评估报告.xlsx'))


def write_stats(ramp, n_ramp, tiers, ev):
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby NB-DB01纸尿裤主供恒萱卫品（滁州工厂·单厂口径）2026年货节3倍峰值：产能爬坡推演+满足度分层+交期置信度分级',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705057120030887706 ability文本5个条目，去除旧后缀[5/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'demand': {
            'weeks_13': WEEK_DEMAND,
            'weeks_13_sum': sum(WEEK_DEMAND),
            'normal_weekly': NORMAL_WEEKLY,
            'peak_mult': PEAK_MULT,
            'peak_weekly': PEAK_WEEKLY,
            'peak_window': f'{fd(PEAK_START)}~{fd(PEAK_END)}({PEAK_WEEKS}周)',
            'peak_total': PEAK_TOTAL,
        },
        'capacity': {
            'lines': LINES, 'line_cap': LINE_CAP, 'design_weekly': DESIGN_WEEKLY,
            'u0': U0, 'u_cap': U_CAP, 'ramp_pp': RAMP_PP,
            'ramp_start': fd(RAMP_START), 'ramp_weeks': n_ramp,
            'reach_date': '2025-12-07',
            'yield_normal': YIELD_NORMAL, 'yield_high': YIELD_HIGH,
            'yield_switch': YIELD_SWITCH,
            'at_cap_effective': DESIGN_WEEKLY * U_CAP * YIELD_HIGH,
        },
        'ramp': [{
            'week': r['week'], 'start': fd(r['start']), 'end': fd(r['end']),
            'util': r['u'], 'yield': r['yield_'], 'gross': r['gross'],
            'effective': r['eff'], 'reach': r['reach'],
        } for r in ramp],
        'satisfaction': [{
            'tier': t['tier'], 'cap': t['cap'], 'sat': round(t['sat'], 4),
            'gap': t['gap'], 'verdict': t['verdict'],
        } for t in tiers],
        'flex': {
            'ot_gross': OT_GROSS, 'ot_cap_pct': OT_CAP_PCT, 'ot_eff': OT_EFF,
            'ot_at_cap': OT_GROSS == DESIGN_WEEKLY * OT_CAP_PCT,
            'os_committed': OS_COMMITTED, 'os_cap': OS_CAP,
            'os_pct_of_peak': OS_COMMITTED / PEAK_WEEKLY,
            'os_lock_date': OS_LOCK_DATE,
            'flex_weeks_used': PEAK_WEEKS, 'flex_max_weeks': FLEX_MAX_WEEKS,
        },
        'otd': {
            'ship': ev['ship'], 'ontime': ev['ontime'],
            'all_rate': round(ev['all_rate'], 4), 'grade': ev['grade'],
            'promo_ship': ev['p_ship'], 'promo_ontime': ev['p_ontime'],
            'promo_rate': round(ev['p_rate'], 4),
            'promo_verdict': ev['promo_verdict'],
            'normal_lead': round(ev['n_lead'], 1), 'promo_lead': round(ev['p_lead'], 1),
            'commit_lead': COMMIT_LEAD, 'buffer_days': BUFFER_DAYS,
            'commit_promo': ev['commit_promo'],
        },
        'conclusion': {
            'grade': '有条件满足',
            'conditions': 5,
            'surplus_pct': round((tiers[2]['cap'] - PEAK_WEEKLY) / PEAK_WEEKLY, 4),
            'fallback_gap_if_flex_lost': PEAK_WEEKLY - tiers[1]['cap'],
        },
        'equations': {
            'normal': f'常态={sum(WEEK_DEMAND):,}÷13={NORMAL_WEEKLY:,}；峰值=×{PEAK_MULT}={PEAK_WEEKLY:,}；窗口{PEAK_WEEKS}周总{PEAK_TOTAL:,}',
            'ramp': f'⌈(95−66)/7⌉={n_ramp}周；{fd(RAMP_START)}启动→2025-12-07达产；逐周73/80/87/94/95%',
            'effective': '达产有效=112,000×0.95×0.95=101,080',
            'satisfaction': '101,080→84.2%(缺口18,920)；+10,640=111,720→93.1%(缺口8,280)；+9,600=121,320→101.1%(盈余1,320)',
            'otd': f"全期{ev['ontime']:,}/{ev['ship']:,}={ev['all_rate'] * 100:.1f}%→B；大促{ev['p_ontime']}/{ev['p_ship']}={ev['p_rate'] * 100:.1f}%→低置信",
            'lead': f"常态{ev['n_lead']:.1f}天/大促{ev['p_lead']:.1f}天/承诺{COMMIT_LEAD}天→大促承诺{ev['commit_promo']}天(+{BUFFER_DAYS})",
        },
        'boundary_cases': [
            '加班毛增量11,200恰=设计产能10%上限（不超限）',
            '外包9,600占峰值8.0%≤15%上限18,000',
            '弹性连续启用5周≤6周上限',
            '大促交期置信度94.3%落入[90%,95%)低置信区间→附加缓冲而非不满足',
            '良品率分档在W4(94%)切换为95.0%高负荷档',
            '满足度盈余仅1.1%：弹性缺位即回落93.1%',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate(ramp, n_ramp, tiers, ev):
    # 需求
    assert len(WEEK_DEMAND) == 13 and sum(WEEK_DEMAND) == 520000
    assert NORMAL_WEEKLY == 40000 and PEAK_WEEKLY == 120000
    assert PEAK_WEEKS == 5 and PEAK_TOTAL == 600000
    # 产能与爬坡
    assert DESIGN_WEEKLY == 112000
    assert n_ramp == 5
    utils = [round(r['u'], 2) for r in ramp]
    assert utils == [0.73, 0.80, 0.87, 0.94, 0.95], utils
    assert ramp[-1]['reach'] is True
    assert ramp[-1]['end'] == date(2025, 12, 7)
    lead_days = (PEAK_START - ramp[-1]['end']).days
    assert lead_days >= MIN_LEAD_WEEKS * 7, lead_days
    effs = [round(r['eff']) for r in ramp]
    assert effs == [78490, 86016, 93542, 100016, 101080], effs
    assert all(r['eff'] >= NORMAL_WEEKLY for r in ramp)
    # 良品率分档切换
    assert ramp[2]['yield_'] == YIELD_NORMAL and ramp[3]['yield_'] == YIELD_HIGH
    # 满足度
    base, t2, t3 = tiers[0]['cap'], tiers[1]['cap'], tiers[2]['cap']
    assert (base, t2, t3) == (101080, 111720, 121320)
    assert abs(tiers[0]['sat'] - 0.8423) < 0.001
    assert abs(tiers[1]['sat'] - 0.931) < 0.001
    assert abs(tiers[2]['sat'] - 1.011) < 0.001
    assert tiers[0]['gap'] == 18920 and tiers[1]['gap'] == 8280
    assert tiers[2]['gap'] == -1320
    # 弹性
    assert OT_GROSS == 11200 == DESIGN_WEEKLY * OT_CAP_PCT
    assert OT_EFF == 10640
    assert OS_COMMITTED <= OS_CAP == 18000
    assert PEAK_WEEKS <= FLEX_MAX_WEEKS
    # 交期
    assert ev['ship'] == 2183 and ev['ontime'] == 2103
    assert abs(ev['all_rate'] - 0.9634) < 0.001 and ev['grade'] == 'B'
    assert ev['p_ship'] == 405 and ev['p_ontime'] == 382
    assert abs(ev['p_rate'] - 0.9432) < 0.001
    assert OTD_PROMO_MIN <= ev['p_rate'] < OTD_B
    assert ev['promo_verdict'] == '低置信·须附加缓冲'
    assert abs(ev['p_lead'] - 16.7) < 0.1 and abs(ev['n_lead'] - 13.7) < 0.1
    assert ev['commit_promo'] == 17
    # 结论：有条件满足
    cond_ok = (tiers[2]['sat'] >= 1.0 and ev['p_rate'] >= OTD_PROMO_MIN
               and lead_days >= MIN_LEAD_WEEKS * 7 and base < PEAK_WEEKLY)
    assert cond_ok
    print('validate OK: 常态40,000/峰值120,000 达产5周(12-07) 满足度84.2/93.1/101.1% '
          'OTD96.3%→B 大促94.3%→缓冲+3天 结论=有条件满足')


def main():
    ramp, n_ramp = ramp_plan()
    tiers = satisfaction()
    ev = otd_eval()
    validate(ramp, n_ramp, tiers, ev)
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable(ramp, n_ramp, tiers, ev)
    write_stats(ramp, n_ramp, tiers, ev)


if __name__ == '__main__':
    main()
