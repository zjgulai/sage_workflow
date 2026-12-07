#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446717378340 设计会员等级规则（P2 meta_hit=false）
# 场景：棉朵BloomBaby「棉花俱乐部」会员等级体系V3.0全量设计——等级数量/门槛梯度/权益包/升降级规则。
# 全部关键数字由本脚本重算并断言：分层网格→等级判定→覆盖率/迁移矩阵/GMV/订单/权益成本/预算勾稽。

import json
import os
import sys
from collections import OrderedDict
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

TID = '7709037446717378340'
CLUB = '棉花俱乐部'
BASELINE_DATE = date(2026, 3, 2)      # 设计基准日
WIN_START = date(2025, 3, 3)          # 数据窗口起点（近365天，左开右闭）
WIN_END = BASELINE_DATE               # 窗口终点=基准日
EFFECTIVE = date(2026, 7, 1)          # V3.0生效日
GRACE_END = date(2026, 12, 31)        # 权益过渡期止
CHALLENGE_END = date(2026, 9, 29)     # 保级挑战窗口止（生效后90天）

LEVELS = ['普通会员', '银卡', '金卡', '铂金卡', '钻石卡']
LV_IDX = {lv: i for i, lv in enumerate(LEVELS)}

# ---------- V3.0 门槛（消费额USD + 有效订单数，双门槛） ----------
# (等级, 消费额下限USD, 订单数下限单)
V3_THRESHOLDS = [
    ('银卡', 300, 3),
    ('金卡', 900, 6),
    ('铂金卡', 2000, 12),
    ('钻石卡', 4500, 20),
]
# ---------- V2.0 门槛（仅消费额USD，单门槛） ----------
V2_THRESHOLDS = [
    ('银卡', 200),
    ('金卡', 600),
    ('铂金卡', 1500),
]

# ---------- 分层底账：消费额分层 × 订单数分层 联合分布 ----------
# 消费额分层（USD，左闭右开；SB7为≥4500开放档）
SPEND_BANDS = [
    ('SB0', 0, 200, 95.0),        # 人均有效消费额USD（分层均值口径）
    ('SB1', 200, 300, 255.0),
    ('SB2', 300, 600, 445.0),
    ('SB3', 600, 900, 735.0),
    ('SB4', 900, 1500, 1180.0),
    ('SB5', 1500, 2000, 1720.0),
    ('SB6', 2000, 4500, 3050.0),
    ('SB7', 4500, None, 6400.0),
]
# 订单数分层（单，左闭右开；OB4为≥20开放档）与分层代表值（中值口径）
ORDER_BANDS = [
    ('OB0', 0, 3, 1.0),
    ('OB1', 3, 6, 4.0),
    ('OB2', 6, 12, 8.5),
    ('OB3', 12, 20, 15.5),
    ('OB4', 20, None, 25.0),
]
# 网格：GRID[spend_idx][order_idx] = 会员数
GRID = [
    [5750, 950, 180, 50, 20],    # SB0 [0,200)
    [250, 600, 420, 100, 30],    # SB1 [200,300)
    [90, 380, 520, 240, 70],     # SB2 [300,600)
    [15, 115, 330, 260, 80],     # SB3 [600,900)
    [5, 45, 230, 250, 70],       # SB4 [900,1500)
    [0, 15, 130, 180, 75],       # SB5 [1500,2000)
    [0, 5, 80, 170, 95],         # SB6 [2000,4500)
    [0, 0, 10, 70, 120],         # SB7 [4500,∞)
]
TOTAL_MEMBERS = sum(sum(r) for r in GRID)          # 12,000

# ---------- 等级判定 ----------
def v3_level(sb_idx, ob_idx):
    """V3.0双门槛判定：消费额分层下界与订单数分层下界同时满足，取最高级。"""
    spend_lo = SPEND_BANDS[sb_idx][1]
    orders_lo = ORDER_BANDS[ob_idx][1]
    lv = '普通会员'
    for name, sp, od in V3_THRESHOLDS:
        if spend_lo >= sp and orders_lo >= od:
            lv = name
    return lv


def v2_level(sb_idx):
    """V2.0单门槛判定：仅按消费额分层下界。"""
    spend_lo = SPEND_BANDS[sb_idx][1]
    lv = '普通会员'
    for name, sp in V2_THRESHOLDS:
        if spend_lo >= sp:
            lv = name
    return lv


# ---------- 逐格计算 ----------
CELL = []          # (sb_idx, ob_idx, count, v2o, v3o)
LV_COUNT = {lv: 0 for lv in LEVELS}
LV_GMV = {lv: 0.0 for lv in LEVELS}
LV_ORDERS = {lv: 0.0 for lv in LEVELS}
MIG = {a: {b: 0 for b in LEVELS} for a in LEVELS}   # V2.0→V3.0 迁移矩阵
for si, (sb_code, sb_lo, sb_hi, sb_avg) in enumerate(SPEND_BANDS):
    for oi, (ob_code, ob_lo, ob_hi, ob_rep) in enumerate(ORDER_BANDS):
        n = GRID[si][oi]
        if n == 0:
            continue
        v2 = v2_level(si)
        v3 = v3_level(si, oi)
        CELL.append((si, oi, n, v2, v3))
        LV_COUNT[v3] += n
        LV_GMV[v3] += n * sb_avg
        LV_ORDERS[v3] += n * ob_rep
        MIG[v2][v3] += n

TOTAL_GMV = sum(LV_GMV.values())
TOTAL_ORDERS = sum(LV_ORDERS.values())
PAID_LEVELS = ['银卡', '金卡', '铂金卡', '钻石卡']
PAID_COUNT = sum(LV_COUNT[lv] for lv in PAID_LEVELS)
PAID_GMV = sum(LV_GMV[lv] for lv in PAID_LEVELS)
PAID_ORDERS = sum(LV_ORDERS[lv] for lv in PAID_LEVELS)

# ---------- 迁移统计 ----------
MIG_UP = sum(n for a in LEVELS for b, n in MIG[a].items() if LV_IDX[b] > LV_IDX[a])
MIG_DOWN = sum(n for a in LEVELS for b, n in MIG[a].items() if LV_IDX[b] < LV_IDX[a])
MIG_FLAT = sum(n for a in LEVELS for b, n in MIG[a].items() if LV_IDX[b] == LV_IDX[a])
DOWN_RATE = MIG_DOWN / TOTAL_MEMBERS
GRACE_LIST = MIG_DOWN   # 进入6个月权益过渡期的降级会员数
V2_DIST = {a: sum(MIG[a].values()) for a in LEVELS}   # V2.0现状分布（由网格推导）

# ---------- 权益包（10项×5级，数值为排序分，须逐项非降） ----------
# (编号, 权益, 普通, 银, 金, 铂, 钻) 末五列为可比数值（越大越好）
BENEFITS = [
    ('B1', '积分倍率（基础返还率1%）', 1.0, 1.2, 1.5, 2.0, 2.5),
    ('B2', '免邮权益', 0, 1, 2, 3, 4),
    ('B3', '会员专属价让利', 0, 0, 5, 10, 12),
    ('B4', '生日权益（券+礼品，USD）', 0, 10, 28, 45, 75),
    ('B5', '积分有效期（月）', 12, 12, 18, 24, 36),
    ('B6', '售后退货期（天）', 7, 15, 30, 45, 60),
    ('B7', '大促权益等级', 0, 1, 2, 3, 4),
    ('B8', '专属服务等级', 0, 0, 0, 1, 2),
    ('B9', '积分商城等级', 1, 1, 2, 2, 3),
    ('B10', '年度关怀等级', 0, 0, 1, 2, 3),
]

# ---------- 权益成本测算参数（附件03口径） ----------
POINT_RATE = {'银卡': 0.012, '金卡': 0.015, '铂金卡': 0.020, '钻石卡': 0.025}   # 积分返还率（占有效消费额，保守全额口径）
SHIP_UNIT = 4.5                 # 单均运费补贴USD
CN_WAREHOUSE = 0.62             # 中国仓发货订单占比（仅中国仓订单产生补贴成本）
FREE_SHIP_COVER = {'银卡': 0.50, '金卡': 0.70, '铂金卡': 0.85, '钻石卡': 0.95}  # 免邮规则覆盖订单比例（限额/门槛折算）
VIP_ORDER_SHARE = 0.25          # 专属价订单消费占比
VIP_DISCOUNT = {'金卡': 0.05, '铂金卡': 0.10, '钻石卡': 0.12}                  # 专属价让利率
BIRTH_REACH = 0.55              # 生日权益触达率（填写生日×核销）
BIRTH_VALUE = {'银卡': 10.0, '金卡': 28.0, '铂金卡': 45.0, '钻石卡': 75.0}     # 券面值+礼品成本USD
RETURN_RATE = 0.05              # 钻石免费退换退货率
RETURN_SHIP = 3.5               # 单均退货运费USD
COST_BUDGET_RATE = 0.06         # 权益成本预算率（占付费等级年GMV）

# ---------- 成本计算 ----------
COST = {lv: {} for lv in PAID_LEVELS}
for lv in PAID_LEVELS:
    gmv = LV_GMV[lv]
    orders = LV_ORDERS[lv]
    pop = LV_COUNT[lv]
    c_point = gmv * POINT_RATE[lv]
    c_ship = orders * FREE_SHIP_COVER[lv] * CN_WAREHOUSE * SHIP_UNIT
    c_vip = gmv * VIP_ORDER_SHARE * VIP_DISCOUNT.get(lv, 0.0)
    c_birth = pop * BIRTH_REACH * BIRTH_VALUE[lv]
    c_return = orders * RETURN_RATE * RETURN_SHIP if lv == '钻石卡' else 0.0
    COST[lv] = {
        '积分成本': c_point, '免邮补贴': c_ship, '专属价让利': c_vip,
        '生日权益': c_birth, '退货运费补贴': c_return,
        '合计': c_point + c_ship + c_vip + c_birth + c_return,
    }
TOTAL_COST = sum(COST[lv]['合计'] for lv in PAID_LEVELS)
COST_RATE = TOTAL_COST / PAID_GMV

# ---------- 管理规则 MB-01~12（附件04） ----------
MB_RULES = [
    ('MB-01', '有效消费口径', '仅订单状态=有效计入；已退款（全额）订单不计入消费额与订单数；部分退款订单按实付金额计入且订单数仍计1单；积分抵扣/券抵扣部分不计入有效消费'),
    ('MB-02', '统计窗口', '近365天滚动窗口（基准日-365, 基准日]，左开右闭；窗口内订单按支付完成时间归属'),
    ('MB-03', '升级即时性', '任一订单支付完成后即时重算，直接升至满足条件的最高等级，允许跳级并记为一次等级变更事件'),
    ('MB-04', '保级复核周期', '每月1日00:00为定级复核日，以复核时点滚动365天窗口重算'),
    ('MB-05', '降级逐级原则', '复核未达标仅降一级（不跳降）；普通会员不参与降级'),
    ('MB-06', '生效时点与申诉', '降级结果自复核次月1日00:00生效，生效前7天公示并受理1次申诉（仅受理口径差异，不改变门槛）'),
    ('MB-07', '权益映射唯一性', '等级权益以等级主数据为唯一映射源；升级当日后订单按新等级计积分与享权益，降级生效后同理'),
    ('MB-08', '迁移过渡上限', '新旧体系切换的权益过渡期≤6个月，过渡期内就高发放原等级权益'),
    ('MB-09', '等级数量约束', '付费消费等级档数4~6档（含普通基座总等级5~7级）须经候选方案论证后选定'),
    ('MB-10', '门槛梯度约束', '相邻等级消费额门槛之比≥1.8；相邻等级订单数门槛之比≥1.5'),
    ('MB-11', '权益递增约束', '权益包逐项对等级单调非降（高等级权益不得弱于低等级），且每档至少1项专属增量权益'),
    ('MB-12', '成本预算约束', '付费等级权益年成本≤付费等级会员年GMV×6.0%'),
]

# ---------- 迁移与过渡规则 ----------
TRANSITION = [
    ('TR-01', '全员重算', f'V3.0生效日{EFFECTIVE.isoformat()}全员按V3.0双门槛重新定级，等级变更一次性生效'),
    ('TR-02', '降级过渡', f'被降级会员享6个月权益过渡期（至{GRACE_END.isoformat()}），期间就高发放降级前等级权益'),
    ('TR-03', '保级挑战', f'过渡期内降级会员可申请一次保级挑战：90天内（至{CHALLENGE_END.isoformat()}）达到降级前等级的V3.0门槛即恢复该级'),
    ('TR-04', '升级不受限', '过渡期内新订单按V3.0即时升级规则正常生效，与就高发放权益并行不冲突'),
    ('TR-05', '钻石卡无过渡', '钻石卡为新增等级，无降级过渡；铂金卡及以下按TR-02~04执行'),
]

UPDOWN_RULES = [
    ('U-01', '升级触发', '任一订单支付完成且滚动365天有效消费/订单数达到更高等级双门槛→即时升级'),
    ('U-02', '跳级规则', '允许跨级直升（如普通→金卡），按到达最高等级记录为一次变更事件，权益自支付完成时点生效'),
    ('U-03', '生效时点', '升级自订单支付完成时刻生效，当日后续订单按新等级计积分'),
    ('K-01', '保级观察期', '复核日低于本级任一门槛→进入保级观察期（当月1日~次月末，共60天），观察期内任一时点滚动达标自动解除'),
    ('K-02', '宽限计算口径', '观察期内以最新滚动365天窗口实时计算，不因观察期冻结消费累计'),
    ('D-01', '降级执行', '观察期满仍未达标→自复核次月1日00:00降一级，权益同步切换'),
    ('D-02', '公示与申诉', '降级结果生效前7天公示；受理1次申诉，仅限有效消费口径差异（退款/部分退款/跨期归属），不受理门槛异议'),
    ('D-03', '钻石保级', '钻石卡复核未达钻线但≥铂线→降为铂金卡（逐级）；连续2个复核周期低于铂线→继续逐级下滑'),
    ('M-01', '权益发放时点', '生日权益按权益生效时点等级发放；大促权益按活动期首日等级锁定；积分按订单支付时等级倍率'),
]

# ---------- 验收口径（附件05） ----------
ACCEPT = [
    ('AC-01', '覆盖率目标带', '付费等级覆盖率：银卡10%~20%、金卡4%~10%、铂金卡1.5%~4%、钻石卡0.5%~2.5%（分母=全量注册会员）'),
    ('AC-02', '金字塔单调', '各级覆盖率严格递减；持卡会员（银卡及以上）占比须≥25%'),
    ('AC-03', '门槛梯度', '相邻消费额门槛比≥1.8、订单数门槛比≥1.5（MB-10）'),
    ('AC-04', '权益递增', '权益包≥10项且逐项非降，每档≥1项专属增量（MB-11）'),
    ('AC-05', '成本预算', '权益年成本≤付费等级年GMV×6.0%（MB-12）'),
    ('AC-06', '迁移可控', 'V2.0→V3.0降级占比≤30%且必须配套过渡保护方案（MB-08）'),
    ('AC-07', '规则全链', '升级/保级/降级/权益映射四环节均须字段化可执行（统计窗口/门槛指标/计算口径/生效时点）'),
]
BOUNDARY = [
    ('有效消费口径', '已退款（全额）订单不计入消费额与订单数；部分退款订单按实付金额计入且订单数仍计1单；券/积分抵扣部分不计入'),
    ('分层边界归属', '消费额与订单数分层均左闭右开（如$300~$599属SB2、$900~$1,499属SB4）；恰等于下限归入本层'),
    ('复核窗口边界', '复核窗口（基准日-365, 基准日]左开右闭，复核日当日订单计入本窗口'),
    ('升级与复核冲突', '复核日当日若先发生升级订单，先按即时升级判定，再做保级复核'),
    ('钻石双门槛缺一', '消费额≥$4,500但有效订单<20单→不达钻石线，按铂金卡及以下判定'),
    ('跳级记录', '跨级升级记为一次等级变更事件，权益自支付完成时点生效，不补发跳过等级权益'),
    ('迁移就高原则', '过渡期内就高发放与V3.0即时升级并行；就高发放仅覆盖权益，不回写等级主数据'),
    ('覆盖率分母', '各级覆盖率分母=全量注册会员12,000人（含普通会员）；付费等级占比分母相同'),
]

def fmt_usd(v):
    return f'${v:,.0f}'


def fmt_pct(n, d=TOTAL_MEMBERS):
    return f'{n / d * 100:.2f}%'


def fmt_pct1(n, d=TOTAL_MEMBERS):
    return f'{n / d * 100:.1f}%'


# ---------- 等级数量候选方案（附件02，覆盖率由网格实算） ----------
LEVEL_OPTIONS = [
    ('方案A', '4级总（普/银/金/铂，付费3档）', '沿用V2.0单门槛$200/$600/$1500',
     f'银{fmt_pct1(V2_DIST["银卡"])}/金{fmt_pct1(V2_DIST["金卡"])}/铂{fmt_pct1(V2_DIST["铂金卡"])}',
     f'铂金覆盖{fmt_pct1(V2_DIST["铂金卡"])}远超目标带上限4%，top人群不分层；无订单频次门槛，高频低客单人群无法识别', '否决'),
    ('方案B', '5级总（普/银/金/铂/钻，付费4档）', '双门槛$300&3单/$900&6单/$2000&12单/$4500&20单',
     f'钻{fmt_pct1(LV_COUNT["钻石卡"])}/铂{fmt_pct1(LV_COUNT["铂金卡"])}/金{fmt_pct1(LV_COUNT["金卡"])}/银{fmt_pct1(LV_COUNT["银卡"])}',
     '各级覆盖率全部落入AC-01目标带；相邻消费额门槛比3.0/2.2/2.3≥1.8；权益10项可逐级差异化', '采纳'),
    ('方案C', '6级总（+黑钻，付费5档）', '需新增≥$8,000&≥30单档', '顶层预估<0.5%（超出本底账分层分辨率）',
     '顶层人群过薄、权益包碎片化、单会员权益成本上升；母婴低频品类不支持7档认知', '否决'),
]


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '分层联合分布'
    headers = ['消费额分层\\订单数分层'] + [f'{c[0]} {c[1]}~{c[2] if c[2] is not None else "∞"}单' for c in ORDER_BANDS] + ['合计']
    rows = []
    for si, (code, lo, hi, avg) in enumerate(SPEND_BANDS):
        rng = f'{lo}~{hi}' if hi is not None else f'≥{lo}'
        row = [f'{code} ${rng}'] + [GRID[si][oi] for oi in range(len(ORDER_BANDS))] + [sum(GRID[si])]
        rows.append(row)
    rows.append(['合计'] + [sum(GRID[si][oi] for si in range(len(SPEND_BANDS))) for oi in range(len(ORDER_BANDS))] + [TOTAL_MEMBERS])
    write_table(ws, f'棉朵BloomBaby · {CLUB} · 附件01 会员消费分层底账（数据窗口{WIN_START.isoformat()}~{WIN_END.isoformat()}，近365天有效消费USD）',
                headers, rows, [20] + [12] * 6)
    ws = wb.create_sheet('分层人均口径')
    rows = []
    for si, (code, lo, hi, avg) in enumerate(SPEND_BANDS):
        band_orders = sum(GRID[si][oi] * ORDER_BANDS[oi][3] for oi in range(len(ORDER_BANDS)))
        band_pop = sum(GRID[si])
        rng = f'${lo}~${hi}' if hi is not None else f'≥${lo}'
        rows.append((code, rng, band_pop, f'${avg:,.0f}', f'${band_pop * avg:,.0f}',
                     f'{band_orders / band_pop:.2f}'))
    rows.append(('合计', '', TOTAL_MEMBERS, '', f'${TOTAL_GMV:,.0f}', f'{TOTAL_ORDERS / TOTAL_MEMBERS:.2f}'))
    write_table(ws, '分层人均有效消费额与估算人均订单数（分层均值/中值口径，供GMV与成本测算）',
                ['分层', '消费额区间USD', '会员数', '人均有效消费额USD', '合计有效消费额USD', '估算人均订单数'],
                rows, [8, 18, 10, 20, 20, 16])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('数据窗口', f'近365天滚动窗口（{WIN_START.isoformat()}, {WIN_END.isoformat()}]，左开右闭；订单按支付完成时间归属'),
        ('有效消费口径', '仅订单状态=有效计入；已退款（全额）订单不计入消费额与订单数；部分退款按实付金额计入且订单数仍计1单'),
        ('分层边界', '消费额与订单数分层均左闭右开；开放档SB7=≥$4,500、OB4=≥20单'),
        ('人均口径', '人均有效消费额=分层均值（开放档按保守均值$6,400）；人均订单数=分层订单数中值加权估算'),
        ('覆盖率分母', '各级覆盖率与占比分母=全量注册会员12,000人（含普通会员）'),
        ('V2.0现状', 'V2.0等级（2026-01-01生效）：普通<200/银≥200/金≥600/铂≥1500（USD单门槛，无订单数要求）'),
        ('数据来源', '会员主数据+近365天订单流水聚合去标识化底账；无个体会员明细，仅分层计数'),
    ]
    write_table(ws, '附件01口径说明', ['口径项', '声明'], rows, [16, 110])
    save_wb(wb, os.path.join(ATT, '附件01_会员消费分层底账.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '候选方案'
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5]) for c in LEVEL_OPTIONS]
    write_table(ws, f'棉朵BloomBaby · {CLUB} · 附件02 等级数量决策候选方案（付费消费等级档数论证）',
                ['方案', '等级构成', '门槛设定', '覆盖率测算', '论证与风险', '结论'], rows, [8, 26, 40, 30, 70, 8])
    ws = wb.create_sheet('覆盖率对比')
    rows = [
        ('方案A 4级总', '银卡', '≥$200（单门槛）', 'V2.0单门槛分布', fmt_pct(V2_DIST['银卡']), '超出AC-01上限20%'),
        ('方案A 4级总', '金卡', '≥$600（单门槛）', 'V2.0单门槛分布', fmt_pct(V2_DIST['金卡']), '超出AC-01上限10%'),
        ('方案A 4级总', '铂金卡', '≥$1,500（单门槛）', 'V2.0单门槛分布', fmt_pct(V2_DIST['铂金卡']), '超出AC-01上限4%，top不分层'),
        ('方案B 5级总', '银卡', '$300&≥3单', 'V3.0双门槛', fmt_pct(LV_COUNT['银卡']), '落入10%~20%目标带'),
        ('方案B 5级总', '金卡', '$900&≥6单', 'V3.0双门槛', fmt_pct(LV_COUNT['金卡']), '落入4%~10%目标带'),
        ('方案B 5级总', '铂金卡', '$2,000&≥12单', 'V3.0双门槛', fmt_pct(LV_COUNT['铂金卡']), '落入1.5%~4%目标带'),
        ('方案B 5级总', '钻石卡', '$4,500&≥20单', 'V3.0双门槛', fmt_pct(LV_COUNT['钻石卡']), '落入0.5%~2.5%目标带'),
        ('方案C 6级总', '黑钻卡', '≥$8,000&≥30单（拟）', '超出底账分层分辨率', '预估<0.5%', '顶层过薄，否决'),
    ]
    write_table(ws, '候选方案覆盖率对比（分母=全量会员12,000；方案A按V2.0单门槛实测分布）',
                ['方案', '等级', '门槛', '测算口径', '覆盖率', '判定'], rows, [14, 10, 22, 26, 10, 30])
    save_wb(wb, os.path.join(ATT, '附件02_等级数量决策备选方案.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = 'V2.0权益基线'
    rows = [
        ('银卡', '新人礼包+首单免邮', '入会首年'),
        ('金卡', '专属价9.5折+生日双倍积分', '全时段'),
        ('铂金卡', '免费退换+专属客服', '全时段'),
        ('普通会员', '基础积分1%', '全时段'),
    ]
    write_table(ws, '棉朵BloomBaby · 棉花俱乐部 · 附件03 V2.0权益基线（2026-01-01生效，单门槛四级）',
                ['等级', '权益内容', '说明'], rows, [10, 40, 20])
    ws = wb.create_sheet('V3.0权益包草案')
    headers = ['编号', '权益项'] + LEVELS
    rows = [(b[0], b[1], b[2], b[3], b[4], b[5], b[6]) for b in BENEFITS]
    write_table(ws, 'V3.0权益包草案（≥10项，逐项对等级单调非降，MB-11；数值列为可比排序分）',
                headers, rows, [8, 30, 10, 10, 10, 12, 12])
    ws = wb.create_sheet('成本测算参数')
    rows = [
        ('积分返还率', '银1.2%/金1.5%/铂2.0%/钻2.5%（占有效消费额，保守全额口径）', '积分成本=等级年GMV×返还率'),
        ('免邮单均补贴', f'${SHIP_UNIT}/单', '仅中国仓发货订单（占比{CN_WAREHOUSE:.0%}）产生补贴成本'),
        ('免邮规则覆盖率', '银50%/金70%/铂85%/钻95%（每月限额/门槛折算）', '免邮成本=年订单数×覆盖率×{:.0%}×${}'.format(CN_WAREHOUSE, SHIP_UNIT)),
        ('专属价', '订单消费占比25%；让利率金5%/铂10%/钻12%', '让利成本=年GMV×25%×让利率'),
        ('生日权益', '触达率55%；券+礼品价值银$10/金$28/铂$45/钻$75', '成本=等级人数×55%×权益价值'),
        ('退货运费补贴', '钻石免费退换；退货率5%、单均$3.5', '成本=钻石年订单数×5%×$3.5'),
        ('预算约束', f'权益年成本≤付费等级年GMV×{COST_BUDGET_RATE:.1%}', 'MB-12'),
        ('非货币化权益', '专属客服/大促权益/年度关怀/积分商城等级', '人力与运营成本由运营预算另行核定，不计入本测算'),
    ]
    write_table(ws, '权益成本测算口径参数（设计基准日2026-03-02）',
                ['参数项', '取值', '测算口径'], rows, [18, 56, 60])
    save_wb(wb, os.path.join(ATT, '附件03_权益包与成本测算口径.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '管理规则'
    write_table(ws, f'棉朵BloomBaby · {CLUB} · 附件04 会员等级管理规则MB-01~12（会员运营委员会V3.0设计约束）',
                ['规则编号', '规则名称', '判定口径'], MB_RULES, [10, 18, 110])
    ws = wb.create_sheet('升降级框架')
    rows = [(u[0], u[1], u[2]) for u in UPDOWN_RULES]
    write_table(ws, '升级/保级/降级/权益映射规则框架（设计须在此框架内字段化细化）',
                ['规则编号', '规则', '口径'], rows, [10, 18, 110])
    ws = wb.create_sheet('迁移过渡')
    write_table(ws, '新旧体系迁移与过渡规则TR-01~05',
                ['规则编号', '规则', '口径'], TRANSITION, [10, 16, 110])
    save_wb(wb, os.path.join(ATT, '附件04_会员等级管理规则与升降级框架.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '基准与里程碑'
    rows = [
        ('设计基准日', BASELINE_DATE.isoformat()),
        ('数据窗口', f'近365天（{WIN_START.isoformat()}~{WIN_END.isoformat()}，左开右闭）'),
        ('V2.0现状', '2026-01-01生效，普/银/金/铂四级单门槛（$200/$600/$1500）'),
        ('V3.0生效日', EFFECTIVE.isoformat()),
        ('权益过渡期', f'{EFFECTIVE.isoformat()}~{GRACE_END.isoformat()}（6个月，就高发放）'),
        ('保级挑战窗口', f'生效后90天内（至{CHALLENGE_END.isoformat()}）'),
        ('全量会员', f'{TOTAL_MEMBERS:,}名'),
    ]
    write_table(ws, f'棉朵BloomBaby · {CLUB} · 附件05 设计基准与关键节点',
                ['项目', '口径'], rows, [18, 80])
    ws = wb.create_sheet('验收口径')
    write_table(ws, 'V3.0设计验收口径AC-01~07（设计方案须逐项自证）',
                ['编号', '验收项', '判定口径'], ACCEPT, [8, 18, 100])
    ws = wb.create_sheet('边界判例')
    write_table(ws, '边界判例与口径声明（复算与评审争议处理基准）',
                ['口径项', '声明'], BOUNDARY, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件05_设计基准与验收口径.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '总览'
    rows = [
        ('设计方案', f'{CLUB}会员等级体系V3.0设计方案（版本V1.0）'),
        ('设计基准日', BASELINE_DATE.isoformat()),
        ('数据窗口', f'近365天（{WIN_START.isoformat()}~{WIN_END.isoformat()}）'),
        ('生效日', EFFECTIVE.isoformat()),
        ('等级数量结论', '5级总：普通会员+银卡/金卡/铂金卡/钻石卡（付费消费等级4档），经方案A/B/C论证采纳方案B'),
        ('门槛结论', '双门槛：银$300&≥3单/金$900&≥6单/铂$2,000&≥12单/钻$4,500&≥20单（USD/365天）'),
        ('覆盖结论', f'钻{fmt_pct(LV_COUNT["钻石卡"])}/铂{fmt_pct(LV_COUNT["铂金卡"])}/金{fmt_pct(LV_COUNT["金卡"])}/银{fmt_pct(LV_COUNT["银卡"])}，全部落入AC-01目标带'),
        ('迁移结论', f'V2.0→V3.0：升级{MIG_UP}人/降级{MIG_DOWN}人({DOWN_RATE:.2%})/平级{MIG_FLAT}人；降级率≤30%且配6个月过渡期'),
        ('成本结论', f'权益年成本${TOTAL_COST:,.0f}≤付费等级年GMV${PAID_GMV:,.0f}×6.0%（实际{COST_RATE:.2%}）'),
    ]
    write_table(ws, f'棉朵BloomBaby · {CLUB}会员等级体系V3.0设计方案 · Sheet1 设计总览与结论',
                ['字段', '内容'], rows, [16, 110])

    ws = wb.create_sheet('等级数量论证')
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5]) for c in LEVEL_OPTIONS]
    write_table(ws, 'Sheet2 等级数量决策（4~6级候选论证，MB-09）',
                ['方案', '等级构成', '门槛设定', '覆盖率测算', '论证与风险', '结论'], rows, [8, 26, 40, 30, 70, 8])

    ws = wb.create_sheet('门槛梯度与覆盖')
    rows = []
    for name, sp, od in V3_THRESHOLDS:
        rows.append((name, f'≥${sp} & ≥{od}单', fmt_usd(sp), f'{od}单',
                     fmt_pct(LV_COUNT[name]), f'{LV_COUNT[name]:,}', f'${LV_GMV[name]:,.0f}'))
    rows.append(('普通会员', '注册即享（无门槛）', '—', '—',
                 fmt_pct(LV_COUNT['普通会员']), f'{LV_COUNT["普通会员"]:,}', f'${LV_GMV["普通会员"]:,.0f}'))
    rows.append(('合计', '', '', '', '100.00%', f'{TOTAL_MEMBERS:,}', f'${TOTAL_GMV:,.0f}'))
    rows.append(('', '', '', '', '', '', ''))
    rows.append(('门槛梯度校验', f'消费额相邻比：{V3_THRESHOLDS[0][1]}→{V3_THRESHOLDS[1][1]}={V3_THRESHOLDS[1][1]/V3_THRESHOLDS[0][1]:.2f}、'
                 f'{V3_THRESHOLDS[1][1]}→{V3_THRESHOLDS[2][1]}={V3_THRESHOLDS[2][1]/V3_THRESHOLDS[1][1]:.2f}、'
                 f'{V3_THRESHOLDS[2][1]}→{V3_THRESHOLDS[3][1]}={V3_THRESHOLDS[3][1]/V3_THRESHOLDS[2][1]:.2f}（均≥1.8，MB-10）；'
                 f'订单数相邻比：3→6=2.00、6→12=2.00、12→20=1.67（均≥1.5）', '', '', '', '', ''))
    write_table(ws, 'Sheet3 门槛梯度与人群覆盖率（分母=全量会员12,000；双门槛=365天有效消费USD+有效订单数）',
                ['等级', '门槛（双指标）', '消费额下限USD', '订单数下限', '覆盖率', '人数', '年有效消费额USD'], rows, [10, 26, 14, 12, 10, 10, 18])

    ws = wb.create_sheet('权益包矩阵')
    headers = ['编号', '权益项', '普通会员', '银卡', '金卡', '铂金卡', '钻石卡']
    rows = []
    for b in BENEFITS:
        rows.append((b[0], b[1], b[2], b[3], b[4], b[5], b[6]))
    rows.append(('', '递增约束校验（数值列逐项非降）', '通过', '通过', '通过', '通过', '通过'))
    write_table(ws, 'Sheet4 权益包矩阵（10项×5级，逐项单调非降，MB-11；数值列为可比排序分）',
                headers, rows, [8, 34, 10, 10, 10, 12, 12])

    ws = wb.create_sheet('升降级规则')
    rows = [(u[0], u[1], u[2]) for u in UPDOWN_RULES]
    write_table(ws, 'Sheet5 升级/保级/降级/权益映射全链规则（U/K/D/M-01~11）',
                ['规则编号', '规则', '口径'], rows, [10, 18, 110])

    ws = wb.create_sheet('迁移测算')
    rows = []
    for a in LEVELS:
        for b in LEVELS:
            n = MIG[a][b]
            if n:
                rows.append((f'{a}→{b}', '', n, f'{n / V2_DIST[a] * 100:.2f}%（占{a}）'))
    rows.append(('迁移汇总', f'升级{MIG_UP}人({MIG_UP / TOTAL_MEMBERS:.2%})/降级{MIG_DOWN}人({DOWN_RATE:.2%})/平级{MIG_FLAT}人({MIG_FLAT / TOTAL_MEMBERS:.2%})',
                 TOTAL_MEMBERS, '100.00%'))
    write_table(ws, f'Sheet6 V2.0→V3.0迁移矩阵与过渡方案（生效日{EFFECTIVE.isoformat()}；降级率{DOWN_RATE:.2%}≤30%，配TR-01~05过渡）',
                ['迁移路径', '', '人数', '占比'], rows, [16, 60, 10, 24])
    ws = wb.create_sheet('迁移过渡规则')
    write_table(ws, 'Sheet6附 迁移与过渡规则TR-01~05',
                ['规则编号', '规则', '口径'], TRANSITION, [10, 16, 110])

    ws = wb.create_sheet('权益成本测算')
    rows = []
    for lv in PAID_LEVELS:
        c = COST[lv]
        rows.append((lv, f'{LV_COUNT[lv]:,}', f'${LV_GMV[lv]:,.0f}', f'${LV_ORDERS[lv]:,.0f}',
                     f'${c["积分成本"]:,.0f}', f'${c["免邮补贴"]:,.0f}', f'${c["专属价让利"]:,.0f}',
                     f'${c["生日权益"]:,.0f}', f'${c["退货运费补贴"]:,.0f}', f'${c["合计"]:,.0f}'))
    rows.append(('合计', f'{PAID_COUNT:,}', f'${PAID_GMV:,.0f}', f'${PAID_ORDERS:,.0f}',
                 f'${sum(COST[lv]["积分成本"] for lv in PAID_LEVELS):,.0f}',
                 f'${sum(COST[lv]["免邮补贴"] for lv in PAID_LEVELS):,.0f}',
                 f'${sum(COST[lv]["专属价让利"] for lv in PAID_LEVELS):,.0f}',
                 f'${sum(COST[lv]["生日权益"] for lv in PAID_LEVELS):,.0f}',
                 f'${sum(COST[lv]["退货运费补贴"] for lv in PAID_LEVELS):,.0f}',
                 f'${TOTAL_COST:,.0f}'))
    rows.append(('预算校验', '', '', '', '', '', '', '', '',
                 f'成本率{COST_RATE:.2%}≤{COST_BUDGET_RATE:.1%}（MB-12）{"通过" if COST_RATE <= COST_BUDGET_RATE else "不通过"}'))
    write_table(ws, 'Sheet7 权益成本测算（付费等级年口径；参数见附件03；分母=付费等级年GMV）',
                ['等级', '人数', '年有效消费额USD', '年订单数', '积分成本', '免邮补贴', '专属价让利', '生日权益', '退货运费补贴', '权益成本合计'],
                rows, [10, 10, 16, 12, 12, 12, 12, 12, 14, 14])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('有效消费口径', '仅订单状态=有效计入；已退款（全额）订单不计入；部分退款按实付金额计入且订单数仍计1单'),
        ('统计窗口', f'近365天（{WIN_START.isoformat()}~{WIN_END.isoformat()}，左开右闭）'),
        ('分层与覆盖率', '消费额/订单数分层左闭右开；覆盖率分母=全量注册会员12,000'),
        ('GMV与订单口径', '分层人均均值/中值加权估算，供成本测算；非个体精确值'),
        ('成本口径', '积分按返还面值全额计入（保守）；免邮仅中国仓订单（62%）；专属价按25%订单占比；生日按55%触达率'),
        ('迁移口径', 'V2.0按消费额单门槛、V3.0按消费额+订单数双门槛重算；就高发放仅覆盖权益不回写等级'),
        ('非货币化权益', '专属客服/大促权益/年度关怀/积分商城等级的人力与运营成本由运营预算另行核定'),
    ]
    write_table(ws, 'Sheet8 口径说明与边界判例', ['口径项', '声明'], rows, [18, 110])
    save_wb(wb, os.path.join(DEL, '棉花俱乐部会员等级体系V3.0设计方案.xlsx'))


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby棉花俱乐部会员等级体系V3.0全量设计：等级数量/门槛梯度/权益包/升降级规则',
        'meta': {'meta_hit': False, 'note': 'P2无参考包，skill_desc/roles/ability_options留空、ability_pick=[]，领题后回填'},
        'population': {
            'total_members': TOTAL_MEMBERS,
            'window': f'{WIN_START.isoformat()}~{WIN_END.isoformat()}',
            'baseline_date': BASELINE_DATE.isoformat(),
            'effective_date': EFFECTIVE.isoformat(),
            'grace_end': GRACE_END.isoformat(),
        },
        'grid': {
            'spend_bands': [(c, lo, hi, avg) for c, lo, hi, avg in SPEND_BANDS],
            'order_bands': [(c, lo, hi, rep) for c, lo, hi, rep in ORDER_BANDS],
            'counts': GRID,
            'row_sums': [sum(r) for r in GRID],
            'col_sums': [sum(GRID[si][oi] for si in range(len(SPEND_BANDS))) for oi in range(len(ORDER_BANDS))],
        },
        'levels': {
            'v3_thresholds': V3_THRESHOLDS,
            'v2_thresholds': V2_THRESHOLDS,
            'count': LV_COUNT,
            'coverage': {lv: LV_COUNT[lv] / TOTAL_MEMBERS for lv in LEVELS},
            'gmv_usd': LV_GMV,
            'orders': LV_ORDERS,
            'avg_spend_usd': {lv: LV_GMV[lv] / LV_COUNT[lv] for lv in LEVELS},
            'avg_orders': {lv: LV_ORDERS[lv] / LV_COUNT[lv] for lv in LEVELS},
            'paid_count': PAID_COUNT,
            'paid_coverage': PAID_COUNT / TOTAL_MEMBERS,
            'paid_gmv_usd': PAID_GMV,
            'paid_orders': PAID_ORDERS,
        },
        'migration': {
            'matrix': MIG,
            'upgrade': MIG_UP, 'downgrade': MIG_DOWN, 'flat': MIG_FLAT,
            'downgrade_rate': DOWN_RATE,
            'v2_distribution': {a: sum(MIG[a].values()) for a in LEVELS},
        },
        'benefits': {'count': len(BENEFITS), 'items': [b[0] for b in BENEFITS]},
        'cost': {
            'params': {'point_rate': POINT_RATE, 'ship_unit': SHIP_UNIT, 'cn_warehouse': CN_WAREHOUSE,
                       'free_ship_cover': FREE_SHIP_COVER, 'vip_order_share': VIP_ORDER_SHARE,
                       'vip_discount': VIP_DISCOUNT, 'birth_reach': BIRTH_REACH,
                       'birth_value': BIRTH_VALUE, 'return_rate': RETURN_RATE,
                       'return_ship': RETURN_SHIP, 'budget_rate': COST_BUDGET_RATE},
            'by_level': COST,
            'total_usd': TOTAL_COST,
            'cost_rate': COST_RATE,
            'budget_ok': COST_RATE <= COST_BUDGET_RATE,
        },
        'rules': {'mb': len(MB_RULES), 'updown': len(UPDOWN_RULES), 'transition': len(TRANSITION),
                  'accept': len(ACCEPT), 'boundary': len(BOUNDARY)},
        'equations': {
            'total': f'{TOTAL_MEMBERS}=Σ网格={sum(sum(r) for r in GRID)}',
            'diamond': f'{LV_COUNT["钻石卡"]}=SB7×OB4={GRID[7][4]}',
            'platinum': f'{LV_COUNT["铂金卡"]}=(SB6+SB7)×(OB3+OB4)-钻石={GRID[6][3]+GRID[6][4]+GRID[7][3]}',
            'gold': f'{LV_COUNT["金卡"]}=(SB4~SB7)×(OB2~OB4)-(铂+钻)={sum(GRID[si][oi] for si in range(4,8) for oi in range(2,5))}-{LV_COUNT["铂金卡"]+LV_COUNT["钻石卡"]}',
            'silver': f'{LV_COUNT["银卡"]}=(SB2~SB7)×(OB1~OB4)-(金+铂+钻)={sum(GRID[si][oi] for si in range(2,8) for oi in range(1,5))}-{LV_COUNT["金卡"]+LV_COUNT["铂金卡"]+LV_COUNT["钻石卡"]}',
            'regular': f'{LV_COUNT["普通会员"]}={TOTAL_MEMBERS}-{PAID_COUNT}',
            'coverage': '钻1.00%/铂2.79%/金8.54%/银17.17%/普70.50%',
            'migration': f'升级{MIG_UP}/降级{MIG_DOWN}({DOWN_RATE:.2%})/平级{MIG_FLAT}',
            'cost': f'${TOTAL_COST:,.0f}=${PAID_GMV:,.0f}×{COST_RATE:.2%}≤6.0%',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 网格勾稽
    assert TOTAL_MEMBERS == 12_000
    assert sum(sum(r) for r in GRID) == TOTAL_MEMBERS
    band_pops = [sum(GRID[si]) for si in range(len(SPEND_BANDS))]
    assert band_pops == [6950, 1400, 1300, 800, 600, 400, 350, 200], band_pops
    # 等级计数
    assert LV_COUNT == {'普通会员': 8460, '银卡': 2060, '金卡': 1025, '铂金卡': 335, '钻石卡': 120}, LV_COUNT
    assert sum(LV_COUNT.values()) == TOTAL_MEMBERS
    # 覆盖率目标带 AC-01
    bands = {'银卡': (0.10, 0.20), '金卡': (0.04, 0.10), '铂金卡': (0.015, 0.04), '钻石卡': (0.005, 0.025)}
    for lv, (lo, hi) in bands.items():
        c = LV_COUNT[lv] / TOTAL_MEMBERS
        assert lo <= c <= hi, (lv, c)
    # 金字塔单调 AC-02
    covs = [LV_COUNT[lv] / TOTAL_MEMBERS for lv in LEVELS]
    assert covs[0] > covs[1] > covs[2] > covs[3] > covs[4], covs
    assert PAID_COUNT / TOTAL_MEMBERS >= 0.25
    # 门槛梯度 MB-10
    for i in range(len(V3_THRESHOLDS) - 1):
        assert V3_THRESHOLDS[i + 1][1] / V3_THRESHOLDS[i][1] >= 1.8
        assert V3_THRESHOLDS[i + 1][2] / V3_THRESHOLDS[i][2] >= 1.5
    # 权益递增 MB-11
    for b in BENEFITS:
        vals = list(b[2:])
        assert all(vals[i] <= vals[i + 1] for i in range(len(vals) - 1)), b[0]
    # 迁移 AC-06
    assert MIG_UP + MIG_DOWN + MIG_FLAT == TOTAL_MEMBERS
    assert DOWN_RATE <= 0.30
    assert MIG['铂金卡']['钻石卡'] == 120
    assert MIG['银卡']['普通会员'] == 1490
    # 成本 MB-12
    assert COST_RATE <= COST_BUDGET_RATE, COST_RATE
    assert TOTAL_COST > 0
    # 人均指标单调性（画像合理性）
    avgs = [LV_GMV[lv] / LV_COUNT[lv] for lv in LEVELS]
    assert all(avgs[i] < avgs[i + 1] for i in range(4)), avgs
    aords = [LV_ORDERS[lv] / LV_COUNT[lv] for lv in LEVELS]
    assert all(aords[i] < aords[i + 1] for i in range(4)), aords
    print(f'validate OK: 会员{TOTAL_MEMBERS} 钻{LV_COUNT["钻石卡"]}/铂{LV_COUNT["铂金卡"]}/金{LV_COUNT["金卡"]}/银{LV_COUNT["银卡"]}/普{LV_COUNT["普通会员"]} '
          f'降级{DOWN_RATE:.2%} 成本${TOTAL_COST:,.0f}({COST_RATE:.2%})')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'done tid={TID} members={TOTAL_MEMBERS} levels={LV_COUNT} cost_rate={COST_RATE:.2%}')


if __name__ == '__main__':
    main()
