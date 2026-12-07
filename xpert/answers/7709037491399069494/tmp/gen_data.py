#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037491399069494 设计会员等级规则（P2 meta_hit=false）
# 场景：棉朵BloomBaby 高端黑卡/付费会员双轨体系设计——付费门槛+专属权益三层+续费率建模，
#       与免费四级等级体系（注册/银/金/铂金）衔接隔离，2026-01-10年货节上线。
# 全部关键数字由本脚本重算并断言：目标池/首年规模/定价三锚点/权益成本价值/续费率/cohort/LTV/财务勾稽。

import json
import math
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

TID = '7709037491399069494'
PROJECT = 'HB-2026-01'
CARD = '棉朵尊享黑卡'

# ---------- 时间锚点（附件01/05） ----------
BASELINE = date(2025, 11, 1)          # 当前基准（BRAND_BIBLE）
DESIGN_DEADLINE = date(2025, 12, 20)  # 方案定稿日
LAUNCH = date(2026, 1, 10)            # 黑卡上线日 = 年货节首日（BRAND_BIBLE 2026-01-10~02-17）
assert DESIGN_DEADLINE < LAUNCH
assert (LAUNCH - BASELINE).days == 70  # 设计窗口70天

# ---------- 免费等级体系（既有，附件04 口径沿用） ----------
FREE_TIERS = OrderedDict([
    ('L0 注册会员', 0),
    ('L1 银卡会员', 3000),
    ('L2 金卡会员', 12000),
    ('L3 铂金会员', 30000),
])
WINDOW_MONTHS = 12          # 统计窗口=滚动12个月（T-365~T）
KEEP_RATIO = 0.60           # 保级：自然年末近12月消费≥门槛×60%→保级12个月
DOWN_RATIO = 0.50           # 降级：滚动12月消费<门槛×50%且保级用尽→降至上一等级
UP_EFFECT = '达标次日0:00生效'
DOWN_EFFECT = '次月1日0:00生效'
RECOUNT_DAY = '每月1日统一重算上月达标者'

# ---------- 会员基数（附件01） ----------
REG_TOTAL = 2_400_000        # 注册会员
ACTIVE_TOTAL = 860_000       # 年活跃会员（近12月有实付订单）
TIER_MEMBERS = OrderedDict([  # (人数, 人均年消费元)
    ('L1 银卡', (210_000, 4_800)),
    ('L2 金卡', (68_000, 18_500)),
    ('L3 铂金', (12_000, 42_000)),
])
# 黑卡目标池 = 年消费≥¥20,000会员 = 铂金全量 + 金卡中高消费层
POOL_PLATINUM_N, POOL_PLATINUM_SPEND = TIER_MEMBERS['L3 铂金']
POOL_GOLD_N, POOL_GOLD_SPEND = 18_000, 28_000   # 金卡中近12月≥¥20,000高消费层
POOL_N = POOL_PLATINUM_N + POOL_GOLD_N          # 30,000
POOL_AVG_SPEND = (POOL_PLATINUM_N * POOL_PLATINUM_SPEND
                  + POOL_GOLD_N * POOL_GOLD_SPEND) / POOL_N   # ¥33,600
CONV_RATE = 0.20                                  # 首年目标转化率
TARGET_Y1 = POOL_N * CONV_RATE                   # 6,000张
# 黑卡人群画像（权益成本测算基准，不含黑卡带来的增量消费）
CARD_SPEND = POOL_AVG_SPEND                      # 年消费 ¥33,600
CARD_ORDERS = 8                                  # 年订单 8 单
CARD_AOV = CARD_SPEND / CARD_ORDERS              # 客单 ¥4,200
CARD_CROSS_RATE = 0.20                           # 跨境消费占比
CARD_CROSS_SPEND = CARD_SPEND * CARD_CROSS_RATE  # 跨境消费 ¥6,720
assert CARD_AOV == 4200.0 and CARD_CROSS_SPEND == 6720.0

# ---------- 黑卡准入门槛（附件04 BK-01） ----------
SPEND_GATE = 20_000          # 近12月累计实付（券后、退货冲减）≥¥20,000
CARD_VALID_MONTHS = 12       # 黑卡有效期12个月
RENEW_GRACE_DAYS = 7         # 续费宽限期7天（权益冻结，续费后恢复）
REFUND_DAYS = 30             # 开卡30天内无权益使用记录可全额退款

# ---------- 竞品基准（附件02） ----------
COMPETITORS = [
    # (品牌/产品, 定位, 年费元, 续费率%, 核心权益)
    ('A母婴垂直电商黑卡', '年消费≥¥2万客群', 1_999, 48, '会员折扣+生日礼+专属客服'),
    ('B高端母婴连锁黑金卡', '线下门店高端会员', 2_999, 52, '门店折扣+育儿顾问+生日礼盒'),
    ('C精品母婴俱乐部年卡', '高净值家庭', 3_999, 58, '私享活动+1v1顾问+跨境服务'),
    ('D邀请制母婴VIP', '超高端小众', 6_800, 65, '闭门活动+专属管家+全球购'),
    ('E综合电商PLUS', '入门大众档', 299, 70, '免邮+券包+视频会员'),
    ('F母婴折扣App年卡', '价格敏感档', 365, 40, '折扣券+限时秒杀'),
]
PREMIUM_BENCH = [c for c in COMPETITORS if c[2] >= 1_999]   # 黑卡定位对标（年消费≥¥2万客群）
BENCH_LO = min(c[2] for c in PREMIUM_BENCH)                  # 1,999
BENCH_HI = max(c[2] for c in PREMIUM_BENCH)                  # 6,800? 含D 6800
# 黑卡定位区间取 A/B/C 三家主流档（D为超高端小众不取）
BENCH_SET = [c for c in COMPETITORS if 1_999 <= c[2] <= 3_999]
BENCH_LO = min(c[2] for c in BENCH_SET)   # 1,999
BENCH_HI = max(c[2] for c in BENCH_SET)   # 3,999
BENCH_P50 = sorted(c[2] for c in BENCH_SET)[len(BENCH_SET) // 2]  # 2,999
assert BENCH_SET and BENCH_LO == 1999 and BENCH_HI == 3999 and BENCH_P50 == 2999

# ---------- 权益三层清单（附件03）：(编号, 层, 名称, 口径说明, 单位成本, 年用量, 单位价值, 价值口径) ----------
BENEFITS = [
    # 服务层：成本=内部工时/履约分摊；价值=同类市场服务零售价（替代成本法）
    ('SV1', '服务', '专属客服通道（7×12小时黑卡专席）', '年20次×人工坐席工时分摊¥2/次', 2.0, 20, 50.0, '外包客服市场价¥50/次'),
    ('SV2', '服务', '1v1育儿顾问/产康师咨询', '年2次×顾问工时¥50/次', 50.0, 2, 300.0, '市场育儿咨询¥300/次'),
    ('SV3', '服务', '线下门店VIP接待（国内3家体验店预约制）', '年2次×接待物料人力¥25/次', 25.0, 2, 120.0, '门店VIP体验价¥120/次'),
    ('SV4', '服务', '专属履约通道（优先拣货/发货/签收提醒）', '年8单×加急履约差价¥8/单', 8.0, CARD_ORDERS, 15.0, '加急配送市场价¥15/单'),
    # 权益层：成本≈让利/兑现；价值=面值或用户实际节省
    ('B1', '权益', '黑卡专享折扣（会员价再享99折）', f'让利=年消费{CARD_SPEND:,.0f}×1%', CARD_SPEND * 0.01, 1, CARD_SPEND * 0.01, '用户实际节省=让利额'),
    ('B2', '权益', '年度权益券包（面额¥500，满¥3,000可用）', '成本=面额×核销率80%', 500 * 0.80, 1, 500.0, '券包面值口径'),
    ('B3', '权益', '跨境权益包（运费险+清关减免2%+运费补贴0.5%）', f'运费险8单×¥1.5+清关{CARD_CROSS_SPEND:,.0f}×2%+补贴×0.5%',
     CARD_ORDERS * 1.5 + CARD_CROSS_SPEND * 0.02 + CARD_CROSS_SPEND * 0.005, 1,
     CARD_ORDERS * 1.5 + CARD_CROSS_SPEND * 0.02 + CARD_CROSS_SPEND * 0.005, '用户实际节省=成本同额'),
    ('B4', '权益', '生日尊享礼盒+黑卡周年礼', '礼盒+物料成本¥88/年', 88.0, 1, 150.0, '同类礼盒市场价¥150'),
    ('B5', '权益', '退换货保障延长至90天', '退货率差异估算¥80/年', 80.0, 1, 80.0, '用户保障价值估算'),
    ('B6', '权益', '新品/限量优先购+黑卡周边', '物料与库存损耗¥20/年', 20.0, 1, 50.0, '稀缺性与优先权估值'),
    # 身份层：成本=实物/开发/活动分摊；价值=身份稀缺性估值
    ('I1', '身份', '黑金实体卡+开卡礼盒（仅首年）', '卡片+礼盒+物流¥128/年（首年一次性）', 128.0, 1, 200.0, '开卡礼盒市场价¥200'),
    ('I2', '身份', 'APP/小程序黑卡标识+专属黑卡专区入口', '前端开发与运营分摊¥12/年', 12.0, 1, 80.0, '专属入口稀缺性估值'),
    ('I3', '身份', '门店黑卡识别+专属接待通道物料', '物料与系统标识¥20/年', 20.0, 1, 40.0, '身份识别价值估值'),
    ('I4', '身份', '年度黑卡峰会/闭门沙龙（人均分摊）', '活动总预算¥48万÷黑卡规模=¥80/人/年', 480_000 / TARGET_Y1, 1, 400.0, '覆盖率60%×人均活动价值估值'),
]
LAYER_ORDER = ['服务', '权益', '身份']
N_BENEFITS = len(BENEFITS)          # 14项
BENEFIT_USE_RATE = 0.68             # 权益使用率U=年均触达9.5项÷应享14项≈68%
BENEFIT_USE_ITEMS = round(N_BENEFITS * BENEFIT_USE_RATE, 1)   # 9.5
assert N_BENEFITS == 14 and abs(BENEFIT_USE_ITEMS - 9.5) < 0.05

COVER_NOTES = {
    'B2': '核销率80%', 'I4': '覆盖率60%', 'SV3': '门店渗透年均2次',
    'SV1': '年均20次', 'SV2': '年均2次', 'SV4': '年均8单',
}

def benefit_cost_value(first_year=True):
    """返回 (总成本, 总价值, 分层小计)。first_year=False 时剔除 I1 开卡礼一次性成本。"""
    total_c = total_v = 0.0
    layer = {k: [0.0, 0.0] for k in LAYER_ORDER}
    for bid, lay, name, note, uc, qty, uv, vnote in BENEFITS:
        c = uc * qty
        v = uv * qty
        if not first_year and bid == 'I1':
            c = 0.0   # 开卡礼盒仅首年
        total_c += c
        total_v += v
        layer[lay][0] += c
        layer[lay][1] += v
    return total_c, total_v, layer

COST_Y1, VALUE_TOTAL, LAYER_Y1 = benefit_cost_value(first_year=True)
COST_Y2, _, LAYER_Y2 = benefit_cost_value(first_year=False)
assert abs(COST_Y1 - 1598.0) < 1e-6, COST_Y1
assert abs(COST_Y2 - 1470.0) < 1e-6, COST_Y2
assert abs(VALUE_TOTAL - 3976.0) < 1e-6, VALUE_TOTAL

# ---------- 定价三锚点（附件02/05） ----------
FEE_TIERS = [1_999, 2_999, 3_999]     # 档位制候选年费
MARGIN_FLOOR = 0.40                   # 费后毛利率下限40%
ROI_FLOOR = 1.30                      # 权益价值/年费 回报比下限1.3
COST_RATE_CAP = 0.65                  # 权益成本率上限65%
ANNUAL_FEE = 2_999                    # 定价取值（唯一可行档）
# 锚A 成本锚：年费 ≥ 首年权益成本 ÷ (1−毛利率下限)
ANCHOR_A = COST_Y1 / (1 - MARGIN_FLOOR)          # 2,663.3
# 锚B 价值锚：年费 ≤ 权益价值 ÷ 回报比下限
ANCHOR_B = VALUE_TOTAL / ROI_FLOOR              # 3,058.5
# 锚C 市场锚：竞品黑卡定位区间 [1999,3999]，P50=2999
feasible = [f for f in FEE_TIERS if f >= ANCHOR_A and f <= ANCHOR_B]
assert feasible == [2_999], feasible
assert ANNUAL_FEE == BENCH_P50                   # 市场锚P50一致
# 取值校验
COST_RATE_Y1 = COST_Y1 / ANNUAL_FEE              # 53.28%
COST_RATE_Y2 = COST_Y2 / ANNUAL_FEE              # 49.02%
MARGIN_Y1 = 1 - COST_RATE_Y1                     # 46.72%
MARGIN_Y2 = 1 - COST_RATE_Y2                     # 50.98%
ROI_ACTUAL = VALUE_TOTAL / ANNUAL_FEE            # 1.326
assert COST_RATE_Y1 <= COST_RATE_CAP and ROI_ACTUAL >= ROI_FLOOR and MARGIN_Y1 >= MARGIN_FLOOR
assert abs(ROI_ACTUAL - 1.3258) < 0.001

# ---------- 首年总量（6,000张） ----------
REV_Y1 = TARGET_Y1 * ANNUAL_FEE                 # 17,994,000
COST_Y1_TOT = TARGET_Y1 * COST_Y1                # 9,588,000
MARGIN_Y1_TOT = REV_Y1 - COST_Y1_TOT             # 8,406,000
assert abs(MARGIN_Y1_TOT / REV_Y1 - MARGIN_Y1) < 1e-9
BUDGET_CAP = 12_000_000                          # 年度权益预算上限 ¥1,200万
assert COST_Y1_TOT <= BUDGET_CAP

# ---------- 续费率建模（附件05） ----------
SAT_SCORE = 82                                   # 年度会员满意度调研 0-100
R1_BASE = 45.0                                   # 首年续费率基准%
R1 = R1_BASE + 0.5 * (BENEFIT_USE_RATE * 100 - 50) + 0.2 * (SAT_SCORE - 80)
R1 = min(max(R1, 30.0), 70.0)                    # clamp [30%,70%]
assert abs(R1 - 54.4) < 1e-6, R1
DECAY = 0.75                                     # 次年起续费率年衰减系数
FLOOR_RATE = 28.0                                # 续费率保底%（低于触发权益复盘）
RENEW_RATES = [R1]                               # R[0]=首年续费率(Y1→Y2)
for _ in range(5):
    RENEW_RATES.append(max(RENEW_RATES[-1] * DECAY, FLOOR_RATE))
# R[1]=次年续费率(Y2→Y3)=40.8%, R[2]=30.6%, R[3]=28%(保底), R[4]=28%, R[5]=28%
assert abs(RENEW_RATES[1] - 40.8) < 1e-6
assert abs(RENEW_RATES[2] - 30.6) < 1e-6
assert RENEW_RATES[3] == FLOOR_RATE
HORIZON = 5                                      # LTV测算期5年（Y1~Y5）
# cohort：当年付费会员数（Y1=首年新开6,000；Yn=上年末续费人数）
COHORT = [TARGET_Y1]
for i in range(1, HORIZON):
    COHORT.append(COHORT[-1] * RENEW_RATES[i - 1] / 100.0)
# COHORT[0]=6000(Y1), [1]=3264(Y2), [2]=1331.712(Y3), [3]=407.504(Y4), [4]=114.101(Y5)
assert abs(COHORT[1] - 3264.0) < 1e-6
assert abs(COHORT[2] - 1331.712) < 1e-6
# 各年收入/成本/毛利
YEAR_ROWS = []
for i, n in enumerate(COHORT):
    c = COST_Y1 if i == 0 else COST_Y2
    rev = n * ANNUAL_FEE
    cost = n * c
    margin = rev - cost
    YEAR_ROWS.append({'year': i + 1, 'members': n, 'cost_per': c,
                      'rev': rev, 'cost': cost, 'margin': margin})
# 留存概率（用于LTV）：p[n]=第n+1年仍付费概率
PROBS = [1.0]
for i in range(1, HORIZON):
    PROBS.append(PROBS[-1] * RENEW_RATES[i - 1] / 100.0)
# PROBS=[1, .544, .221952, .067917, .019017]
MARGIN_Y1_U = ANNUAL_FEE - COST_Y1               # 1,401
MARGIN_Y2_U = ANNUAL_FEE - COST_Y2               # 1,529
LTV = MARGIN_Y1_U + MARGIN_Y2_U * sum(PROBS[1:]) # ≈2,705
assert abs(LTV - 2705.1) < 0.5, LTV
CAC_CAP = 650.0                                  # 单张获客成本上限
LTV_CAC = LTV / CAC_CAP
assert LTV_CAC >= 3.0
CAC_BUDGET_Y1 = TARGET_Y1 * CAC_CAP              # ¥3,900,000

# ---------- 权益发放勾稽判例库（附件04，输入口径） ----------
RECON_CASES = [
    ('J1', '生日尊享礼盒', '2026-01生日月批', 48, 36, 12, '生日字段缺失10人+续费冻结转正名单漏2人', '补发批次J-补01，12人礼盒补发并回写字段'),
    ('J2', '年度权益券包', '2026-01月度批', 6000, 5962, -38, '38人到期未续费处于7天冻结期，名单未剔除', '38张券包冻结追回，名单口径补有效期过滤'),
    ('J3', '年度权益券包', '开卡批次K-01', 6000, 6006, 6, '开卡接口重试致6人券包重复发放', '回收6张重复券，发放接口加幂等键'),
    ('J4', '年度权益券包', '2026-02月度批', 6000, 5986, -14, '名单未过滤有效期字段，14名历史到期黑卡误入', '剔除14人券包资格，名单口径加valid_to过滤'),
]

# ================= 复算断言 =================
def validate():
    # 基数
    assert REG_TOTAL == 2_400_000 and ACTIVE_TOTAL == 860_000
    assert POOL_N == 30_000 and abs(POOL_AVG_SPEND - 33_600.0) < 1e-9
    assert TARGET_Y1 == 6_000.0
    # 权益
    assert N_BENEFITS == 14
    assert abs(sum(l[0] for l in LAYER_Y1.values()) - COST_Y1) < 1e-6
    assert abs(sum(l[1] for l in LAYER_Y1.values()) - VALUE_TOTAL) < 1e-6
    assert abs(COST_Y1 - COST_Y2 - 128.0) < 1e-6   # 次年仅差开卡礼¥128
    # 定价
    assert feasible == [2_999]
    assert abs(ANCHOR_A - 2663.3333) < 0.01 and abs(ANCHOR_B - 3058.4615) < 0.01
    assert abs(ROI_ACTUAL - VALUE_TOTAL / ANNUAL_FEE) < 1e-9
    # 续费
    assert abs(R1 - 54.4) < 1e-6
    assert abs(RENEW_RATES[1] - 40.8) < 1e-6 and abs(RENEW_RATES[2] - 30.6) < 1e-6
    assert RENEW_RATES[3] == FLOOR_RATE == 28.0
    assert abs(COHORT[1] - 3264.0) < 1e-6 and abs(COHORT[2] - 1331.712) < 1e-6
    # 财务
    assert abs(REV_Y1 - 17_994_000.0) < 1e-6 and abs(COST_Y1_TOT - 9_588_000.0) < 1e-6
    assert abs(MARGIN_Y1_TOT - 8_406_000.0) < 1e-6
    assert COST_Y1_TOT <= BUDGET_CAP
    assert abs(LTV - 2705.1) < 0.5 and LTV_CAC >= 3.0
    # 判例
    assert len(RECON_CASES) == 4
    print(f'validate OK: 池={POOL_N:.0f}人 均消费={POOL_AVG_SPEND:,.0f} 首年={TARGET_Y1:.0f}张 '
          f'年费={ANNUAL_FEE:,.0f} 成本Y1={COST_Y1:,.0f}/Y2={COST_Y2:,.0f} 价值={VALUE_TOTAL:,.0f} '
          f'回报比={ROI_ACTUAL:.3f} R1={R1:.1f}% LTV={LTV:,.0f}')
    return True


# ================= xlsx 构建 =================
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


def fmt(v):
    if isinstance(v, float):
        return f'{v:,.2f}'.rstrip('0').rstrip('.') if abs(v) >= 100 else f'{v:.4f}'.rstrip('0').rstrip('.')
    return f'{v:,}'


def build_attachment1():
    wb, ws = new_book()
    ws.title = '会员分层总览'
    rows = [
        ('注册会员总数', f'{REG_TOTAL:,}', '全渠道累计注册（截至2025-10-31）'),
        ('年活跃会员', f'{ACTIVE_TOTAL:,}', '近12月有实付订单会员'),
        ('活跃率', f'{ACTIVE_TOTAL / REG_TOTAL:.2%}', '年活跃÷注册总数'),
    ]
    write_table(ws, '棉朵BloomBaby · HB-2026-01 · 附件01 会员现状与业务基线（分层总览）',
                ['指标', '数值', '口径说明'], rows, [20, 14, 60])
    ws = wb.create_sheet('等级分布')
    rows = [
        ('L0 注册会员', '—', '—', '注册即享，无消费门槛', '其余注册会员'),
    ]
    for name, (n, spend) in TIER_MEMBERS.items():
        rows.append((name, f'{n:,}', f'{spend:,.0f}', f'{n * spend / 1e8:.2f}亿',
                     f'滚动12月累计实付≥门槛'))
    write_table(ws, '现有免费四级会员等级分布（年活跃口径）',
                ['等级', '人数', '人均年消费(元)', 'GMV贡献(亿元)', '门槛口径'], rows, [14, 12, 16, 14, 40])
    ws = wb.create_sheet('黑卡目标人群')
    rows = [
        ('L3 铂金会员（全量达标）', f'{POOL_PLATINUM_N:,}', f'{POOL_PLATINUM_SPEND:,.0f}',
         f'{POOL_PLATINUM_N * POOL_PLATINUM_SPEND / 1e8:.2f}亿', '年消费≥¥30,000，天然满足黑卡消费门槛'),
        ('L2 金卡高消费层（近12月≥¥20,000）', f'{POOL_GOLD_N:,}', f'{POOL_GOLD_SPEND:,.0f}',
         f'{POOL_GOLD_N * POOL_GOLD_SPEND / 1e8:.2f}亿', '金卡68,000人中高消费层'),
        ('黑卡目标池合计', f'{POOL_N:,}', f'{POOL_AVG_SPEND:,.0f}',
         f'{POOL_N * POOL_AVG_SPEND / 1e8:.2f}亿', '年消费≥¥20,000会员'),
        ('首年目标转化率', f'{CONV_RATE:.0%}', '—', '—', '付费意愿+权益吸引力假设'),
        ('首年黑卡目标规模', f'{TARGET_Y1:,.0f}张', '—', '—', '池×转化率'),
    ]
    write_table(ws, '黑卡目标人群测算（年消费≥¥20,000会员池）',
                ['人群构成', '人数', '人均年消费(元)', 'GMV贡献(亿元)', '说明'], rows, [34, 12, 16, 14, 46])
    ws = wb.create_sheet('黑卡画像')
    rows = [
        ('年消费基准', f'{CARD_SPEND:,.0f}元/年', '黑卡人群池人均年消费（权益成本测算基准）'),
        ('年订单量', f'{CARD_ORDERS}单/年', '黑卡人群画像参数'),
        ('客单价', f'{CARD_AOV:,.0f}元/单', f'年消费{CARD_SPEND:,.0f}÷{CARD_ORDERS}单'),
        ('跨境消费占比', f'{CARD_CROSS_RATE:.0%}', '海外站+跨境渠道'),
        ('跨境消费额', f'{CARD_CROSS_SPEND:,.0f}元/年', f'{CARD_SPEND:,.0f}×{CARD_CROSS_RATE:.0%}'),
        ('权益成本口径声明', '按基准画像测算', '不含黑卡带来的增量消费，属保守口径'),
    ]
    write_table(ws, '黑卡人群画像与权益成本测算基准', ['参数', '数值', '说明'], rows, [20, 20, 70])
    save_wb(wb, os.path.join(ATT, '附件01_会员现状与业务基线.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '竞品黑卡基准'
    rows = [(c[0], c[1], f'{c[2]:,}', f'{c[3]}%', c[4]) for c in COMPETITORS]
    write_table(ws, '棉朵BloomBaby · HB-2026-01 · 附件02 付费会员市场与竞品基准（6家对标）',
                ['品牌/产品', '定位', '年费(元)', '续费率', '核心权益'], rows, [26, 22, 12, 10, 50])
    ws = wb.create_sheet('定价区间')
    rows = [
        ('黑卡定位客群', '年消费≥¥20,000会员（附件01目标池）', '与A/B/C三家主流黑卡定位一致'),
        ('对标区间下限', f'¥{BENCH_LO:,}', 'A母婴垂直电商黑卡年费'),
        ('对标区间上限', f'¥{BENCH_HI:,}', 'C精品母婴俱乐部年卡年费'),
        ('对标区间P50', f'¥{BENCH_P50:,}', '三家中位数=B高端母婴连锁黑金卡年费'),
        ('超高端参照', '¥6,800（D邀请制VIP）', '小众高净值，不纳入主流区间'),
        ('入门档参照', '¥299~¥365（E/F）', '大众入门档，不同客群不取'),
        ('市场锚结论', f'黑卡年费市场锚=¥{BENCH_P50:,}', '落在对标区间[P25~P75]中位'),
    ]
    write_table(ws, '付费黑卡定价区间分析（市场锚）', ['口径项', '数值/结论', '说明'], rows, [22, 30, 60])
    save_wb(wb, os.path.join(ATT, '附件02_付费会员市场与竞品基准.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '权益清单与成本'
    rows = []
    for bid, lay, name, note, uc, qty, uv, vnote in BENEFITS:
        c = uc * qty
        v = uv * qty
        rows.append((bid, lay, name, note, f'{uc:,.2f}', f'{qty:g}', f'{c:,.2f}', f'{v:,.2f}', vnote, COVER_NOTES.get(bid, '—')))
    write_table(ws, '棉朵BloomBaby · HB-2026-01 · 附件03 专属权益三层清单×成本×价值（单卡年口径）',
                ['编号', '层', '权益项', '成本口径', '单位成本(元)', '年用量', '年成本(元)', '年价值(元)', '价值口径', '覆盖/用量口径'],
                rows, [7, 6, 34, 40, 12, 8, 12, 12, 30, 18])
    ws = wb.create_sheet('价值评估口径')
    rows = [
        ('服务层价值口径', '替代成本法', '按同类市场服务零售价计：专属客服¥50/次、育儿咨询¥300/次、门店VIP¥120/次、加急履约¥15/单；成本按内部工时/履约分摊，两者价差即服务溢价'),
        ('权益层价值口径', '面值/节省额', '货币权益按用户实际节省或券包面值计：折扣=让利额、券包=面值¥500（成本按核销率80%兑现¥400）、跨境包=节省同额、礼盒=市场价'),
        ('身份层价值口径', '稀缺性估值', '实体卡/标识/通道/峰会按身份稀缺性与活动人均价值估值；I4按活动总预算¥48万÷黑卡规模人均分摊¥80成本，覆盖率60%计价值'),
        ('权益使用率U', f'{BENEFIT_USE_RATE:.0%}', f'年均触达权益项{BENEFIT_USE_ITEMS}项÷应享权益项{N_BENEFITS}项'),
        ('开卡礼一次性', 'I1仅首年', '黑金实体卡+开卡礼盒¥128成本仅计首年，次年续费不重复'),
    ]
    write_table(ws, '权益价值评估口径说明', ['口径项', '数值/方法', '说明'], rows, [20, 16, 100])
    ws = wb.create_sheet('成本汇总')
    rows = [
        ('服务层成本', f'{LAYER_Y1["服务"][0]:,.2f}', f'{LAYER_Y1["服务"][1]:,.2f}'),
        ('权益层成本', f'{LAYER_Y1["权益"][0]:,.2f}', f'{LAYER_Y1["权益"][1]:,.2f}'),
        ('身份层成本', f'{LAYER_Y1["身份"][0]:,.2f}', f'{LAYER_Y1["身份"][1]:,.2f}'),
        ('合计（首年）', f'{COST_Y1:,.2f}', f'{VALUE_TOTAL:,.2f}'),
        ('合计（次年，剔除开卡礼）', f'{COST_Y2:,.2f}', f'{VALUE_TOTAL:,.2f}'),
        ('权益价值/年费回报比', f'{ROI_ACTUAL:.3f}', f'年费¥{ANNUAL_FEE:,}（定价推导见附件05）'),
    ]
    write_table(ws, '权益成本与价值汇总（单卡年口径）', ['层/合计', '年成本(元)', '年价值(元)'], rows, [30, 16, 16])
    save_wb(wb, os.path.join(ATT, '附件03_权益成本与价值口径.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '免费等级规则'
    rows = [
        ('统计窗口', f'滚动{WINDOW_MONTHS}个月（T-365~T）', '自然年滚动12月累计实付'),
        ('消费口径', '券后实付、退货冲减', '年费与权益券消费不计入（付费隔离）'),
        ('L0 注册会员', '注册即享', '无消费门槛'),
        ('L1 银卡会员', '滚动12月累计实付≥¥3,000', UP_EFFECT),
        ('L2 金卡会员', '滚动12月累计实付≥¥12,000', UP_EFFECT),
        ('L3 铂金会员', '滚动12月累计实付≥¥30,000', UP_EFFECT),
        ('保级规则', f'自然年末近12月消费≥门槛×{KEEP_RATIO:.0%}→保级{WINDOW_MONTHS}个月', '标注"保级中"'),
        ('降级规则', f'滚动12月消费<门槛×{DOWN_RATIO:.0%}且保级用尽→降至上一等级', DOWN_EFFECT),
        ('重算时点', RECOUNT_DAY, '等级变动次月1日随重算同步生效'),
        ('权益映射', '等级×权益矩阵逐项映射', '见"权益矩阵"sheet'),
    ]
    write_table(ws, '棉朵BloomBaby · HB-2026-01 · 附件04 免费等级门槛与升降级规则（既有体系沿用）',
                ['规则项', '口径/门槛', '生效时点'], rows, [18, 60, 30])
    ws = wb.create_sheet('权益矩阵')
    rows = [
        ('积分倍率', '1×', '1.5×', '2×', '3×', '黑卡4×（叠加黑卡专属）'),
        ('生日礼遇', '无', '¥20券', '¥50券', '¥100礼盒', '¥150尊享礼盒（B4含）'),
        ('运费险', '无', '无', '有', '全年', '全年+跨境（B3含）'),
        ('专属客服', '无', '无', '工作日', '7×12小时', '7×12黑卡专席（SV1含）'),
        ('年度券包', '无', '¥100', '¥200', '¥300', '¥500面额（B2含）'),
        ('退换货保障', '15天', '15天', '30天', '60天', '90天（B5含）'),
        ('门店权益', '无', '无', '会员价', '会员价+生日礼', 'VIP接待（SV3含）'),
        ('黑卡专属', '—', '—', '—', '—', '折扣/跨境包/身份标识/峰会（权益层+身份层）'),
    ]
    write_table(ws, '等级×权益映射矩阵（权益随等级逐项映射）',
                ['权益项', 'L0 注册', 'L1 银卡', 'L2 金卡', 'L3 铂金', '黑卡专属包'], rows, [16, 12, 12, 14, 14, 40])
    ws = wb.create_sheet('黑卡准入规则')
    rows = [
        ('BK-01 准入双条件', f'①年费¥{ANNUAL_FEE:,}/年 ②申请时近12月累计实付≥¥{SPEND_GATE:,}（券后、退货冲减口径）', '付费+消费双门槛，防低消费薅权益'),
        ('BK-02 有效期', f'{CARD_VALID_MONTHS}个月', '自开通日或续费日起算'),
        ('BK-03 双轨并行', '黑卡用户保留并继续按消费规则升级/保级/降级免费等级；黑卡身份不改变等级门槛', '付费轨与消费轨互不替代'),
        ('BK-04 付费隔离', '黑卡年费与权益券消费均不计入"累计消费"等级口径；黑卡折扣不可用于购买黑卡年费', '防付费买等级/刷等级'),
        ('BK-05 到期处理', '到期未续费→黑卡权益即时终止，回落按消费对应的免费等级，不做额外降级；续费宽限期7天权益冻结，续费后恢复', '不惩罚到期用户'),
        ('BK-06 退款规则', f'开卡{REFUND_DAYS}天内无任一黑卡权益使用记录→全额退款；使用后不退', '退款=未使用证明'),
        ('BK-07 权益隔离', '黑卡权益不可转让/提现/兑换现金；同订单同类权益取最优不重复叠加', '防套刷与套利'),
        ('BK-08 渠道适用', '全渠道通用（官网/APP/天猫/京东/门店）；门店VIP与峰会仅限国内3家体验店；跨境权益仅限海外站订单', '分渠道权益边界'),
    ]
    write_table(ws, '黑卡准入与双轨衔接/隔离规则（BK-01~08）', ['规则编号', '规则内容', '说明'], rows, [22, 90, 40])
    ws = wb.create_sheet('发放勾稽判例')
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7]) for c in RECON_CASES]
    write_table(ws, '权益发放应发-实发勾稽口径与判例库',
                ['判例', '权益项', '发放批次', '应发', '实发', '差异', '差异原因', '处置'], rows, [8, 16, 16, 8, 8, 8, 50, 50])
    save_wb(wb, os.path.join(ATT, '附件04_等级规则与权益映射框架.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '续费率模型'
    rows = [
        ('首年续费率R1基准', f'{R1_BASE:.0f}%', '付费会员行业基准中枢'),
        ('权益使用率U', f'{BENEFIT_USE_RATE:.0%}', f'年均触达{BENEFIT_USE_ITEMS}项÷应享{N_BENEFITS}项'),
        ('满意度S', f'{SAT_SCORE}分', '年度会员调研0-100得分'),
        ('R1公式', 'R1=45%+0.5×(U−50%)+0.2×(S−80)，clamp[30%,70%]', '使用率与满意度双因子加权'),
        ('R1测算值', f'{R1:.1f}%', f'45+0.5×{BENEFIT_USE_RATE * 100 - 50:.0f}+0.2×{SAT_SCORE - 80:.0f}={R1:.1f}%'),
        ('次年衰减系数', f'{DECAY}', '付费会员次年续费率相对首年衰减'),
        ('续费率保底', f'{FLOOR_RATE:.0f}%', '低于保底触发权益复盘'),
        ('续费率序列', f'R2={RENEW_RATES[1]:.1f}%、R3={RENEW_RATES[2]:.1f}%、R4={RENEW_RATES[3]:.1f}%、R5={RENEW_RATES[4]:.1f}%', 'R_n=R1×0.75^(n−1)保底28%'),
    ]
    write_table(ws, '棉朵BloomBaby · HB-2026-01 · 附件05 续费率模型参数',
                ['参数', '数值/公式', '说明'], rows, [22, 50, 60])
    ws = wb.create_sheet('留存曲线')
    rows = []
    for i in range(HORIZON):
        rate = '新开（无续费）' if i == 0 else f'{RENEW_RATES[i - 1]:.1f}%'
        rows.append((f'Y{i + 1}', rate, f'{COHORT[i]:,.1f}'))
    rows.append(('Y5末续费→Y6', f'{RENEW_RATES[HORIZON - 1]:.1f}%',
                 f'{COHORT[-1] * RENEW_RATES[HORIZON - 1] / 100:,.1f}'))
    write_table(ws, '首年vs次年留存曲线与cohort测算（首批6,000张）',
                ['年度', '续费率（当年）', '当年付费会员数'], rows, [14, 18, 20])
    ws = wb.create_sheet('LTV与获客')
    rows = [
        ('首年人均毛利', f'¥{MARGIN_Y1_U:,.0f}', f'年费{ANNUAL_FEE:,.0f}−首年权益成本{COST_Y1:,.0f}'),
        ('次年起人均毛利', f'¥{MARGIN_Y2_U:,.0f}', f'年费{ANNUAL_FEE:,.0f}−次年权益成本{COST_Y2:,.0f}'),
        ('留存概率', f'p2={PROBS[1]:.1%}、p3={PROBS[2]:.1%}、p4={PROBS[3]:.1%}、p5={PROBS[4]:.1%}', 'R1×R2…连乘'),
        ('LTV（5年期毛利口径）', f'¥{LTV:,.0f}', f'{MARGIN_Y1_U:,.0f}+{MARGIN_Y2_U:,.0f}×({PROBS[1]:.3f}+{PROBS[2]:.3f}+{PROBS[3]:.3f}+{PROBS[4]:.3f})'),
        ('单张获客成本上限', f'¥{CAC_CAP:,.0f}', '黑卡投放与权益告知预算'),
        ('LTV/CAC', f'{LTV_CAC:.2f}', '≥3.0达标'),
        ('首年获客预算', f'¥{CAC_BUDGET_Y1:,.0f}', f'6,000张×¥{CAC_CAP:,.0f}'),
    ]
    write_table(ws, '黑卡LTV与获客成本约束', ['指标', '数值', '说明'], rows, [26, 20, 70])
    ws = wb.create_sheet('财务红线')
    rows = [
        ('权益成本率上限', f'{COST_RATE_CAP:.0%}', '权益成本÷年费，首年53.3%/次年49.0%达标'),
        ('费后毛利率下限', f'{MARGIN_FLOOR:.0%}', '1−权益成本率，首年46.7%/次年51.0%达标'),
        ('回报比下限', f'{ROI_FLOOR}', '权益价值÷年费=1.33≥1.3'),
        ('年度权益预算上限', f'¥{BUDGET_CAP:,.0f}', f'首年权益成本¥{COST_Y1_TOT:,.0f}≤上限'),
        ('定价可行档位', '¥2,999唯一可行', '成本锚≥¥2,663、价值锚≤¥3,058、市场锚P50=¥2,999'),
    ]
    write_table(ws, '黑卡财务红线与预算约束', ['约束项', '阈值/结论', '说明'], rows, [22, 22, 70])
    save_wb(wb, os.path.join(ATT, '附件05_续费留存模型与财务约束.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '项目概况与结论'
    rows = [
        ('项目', f'{PROJECT} · {CARD}双轨会员体系设计', '方案定稿2025-12-20，上线2026-01-10年货节'),
        ('设计结论', f'年费¥{ANNUAL_FEE:,}，首年目标{TARGET_Y1:,.0f}张（池{POOL_N:,}人×{CONV_RATE:.0%}）', ''),
        ('权益成本', f'首年¥{COST_Y1:,.0f}/卡、次年¥{COST_Y2:,.0f}/卡', f'价值¥{VALUE_TOTAL:,.0f}/卡、回报比{ROI_ACTUAL:.2f}'),
        ('续费率', f'首年{R1:.1f}%→次年{RENEW_RATES[1]:.1f}%→第3年{RENEW_RATES[2]:.1f}%→保底{FLOOR_RATE:.0f}%', ''),
        ('财务校验', f'费后毛利率{MARGIN_Y1:.1%}、LTV¥{LTV:,.0f}、LTV/CAC={LTV_CAC:.2f}', '全部红线达标'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · {CARD}双轨会员等级规则设计方案',
                ['项目', '结论', '说明'], rows, [16, 60, 40])
    ws = wb.create_sheet('黑卡准入与双轨规则')
    rows = [(c[0], c[1], c[2]) for c in [
        ('BK-01', f'准入双条件：年费¥{ANNUAL_FEE:,}/年+近12月累计实付≥¥{SPEND_GATE:,}（券后退货冲减）', '付费+消费双门槛'),
        ('BK-02', f'有效期{CARD_VALID_MONTHS}个月，自开通日/续费日起算', ''),
        ('BK-03', '与免费等级并行互不替代：黑卡用户免费等级按消费规则正常升降', '双轨并行'),
        ('BK-04', '付费隔离：年费与权益券消费不计入等级消费口径；黑卡折扣不可用于购卡', '防付费买等级'),
        ('BK-05', '到期未续费权益终止回落免费等级不降级；7天宽限期冻结续费恢复', '不惩罚到期'),
        ('BK-06', f'开卡{REFUND_DAYS}天内无权益使用记录可全额退款', ''),
        ('BK-07', '权益不可转让/提现；同订单同类权益取最优不重复叠加', '防套刷'),
        ('BK-08', '全渠道通用；门店VIP/峰会限国内3店；跨境权益限海外站', '渠道边界'),
    ]]
    write_table(ws, '黑卡准入与双轨衔接/隔离规则（BK-01~08）', ['编号', '规则', '说明'], rows, [10, 90, 30])
    ws = wb.create_sheet('黑卡定价推导')
    rows = [
        ('候选档位', '¥1,999 / ¥2,999 / ¥3,999', '档位制年费候选'),
        ('锚A 成本锚', f'年费≥首年权益成本¥{COST_Y1:,.0f}÷(1−{MARGIN_FLOOR:.0%})=¥{ANCHOR_A:,.0f}', '费后毛利率下限40%倒推'),
        ('锚B 价值锚', f'年费≤权益价值¥{VALUE_TOTAL:,.0f}÷{ROI_FLOOR}=¥{ANCHOR_B:,.0f}', '回报比下限1.3倒推'),
        ('锚C 市场锚', f'对标区间¥{BENCH_LO:,}~¥{BENCH_HI:,}，P50=¥{BENCH_P50:,}', '竞品黑卡主流档中位'),
        ('可行区间', f'[¥{ANCHOR_A:,.0f}, ¥{ANCHOR_B:,.0f}] ∩ 档位', '档位制取值'),
        ('唯一可行档', f'¥{ANNUAL_FEE:,}', '¥1,999<成本锚、¥3,999>价值锚'),
        ('取值校验', f'成本率{COST_RATE_Y1:.1%}≤{COST_RATE_CAP:.0%}、回报比{ROI_ACTUAL:.2f}≥{ROI_FLOOR}、毛利率{MARGIN_Y1:.1%}≥{MARGIN_FLOOR:.0%}', '三项红线全过'),
    ]
    write_table(ws, '黑卡年费定价推导（三锚点）', ['口径项', '数值/公式', '说明'], rows, [18, 70, 40])
    ws = wb.create_sheet('权益三层设计')
    rows = []
    for lay in LAYER_ORDER:
        c = LAYER_Y1[lay][0]
        v = LAYER_Y1[lay][1]
        rows.append((lay, f'{c:,.0f}', f'{v:,.0f}', f'{v / c:.2f}' if c else '—'))
    rows.append(('合计（首年）', f'{COST_Y1:,.0f}', f'{VALUE_TOTAL:,.0f}', f'{VALUE_TOTAL / COST_Y1:.2f}'))
    rows.append(('合计（次年）', f'{COST_Y2:,.0f}', f'{VALUE_TOTAL:,.0f}', f'{VALUE_TOTAL / COST_Y2:.2f}'))
    write_table(ws, '专属权益三层设计汇总（单卡年口径）', ['层', '年成本(元)', '年价值(元)', '价值/成本'], rows, [12, 14, 14, 12])
    ws = wb.create_sheet('免费等级全链')
    rows = [
        ('L0 注册会员', '注册即享', '无门槛', '—'),
        ('L1 银卡', '滚动12月累计实付≥¥3,000', '达标次日0:00生效', '积分1.5×/券¥100'),
        ('L2 金卡', '滚动12月累计实付≥¥12,000', '达标次日0:00生效', '积分2×/券¥200/运费险'),
        ('L3 铂金', '滚动12月累计实付≥¥30,000', '达标次日0:00生效', '积分3×/券¥300/7×12客服'),
        ('保级', '自然年末近12月≥门槛×60%→保级12个月', '标注"保级中"', '保级期权益不变'),
        ('降级', '滚动12月<门槛×50%且保级用尽→降上一等级', '次月1日生效', '权益同步下调'),
        ('黑卡衔接', '黑卡用户免费等级规则不变，黑卡权益叠加', '双轨并行', '见BK-01~08'),
    ]
    write_table(ws, '免费等级全链规则（升级/保级/降级/权益映射）', ['等级/规则', '门槛/条件', '生效时点', '权益映射'], rows, [12, 46, 26, 40])
    ws = wb.create_sheet('发放勾稽与判例')
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7]) for c in RECON_CASES]
    write_table(ws, '权益发放应发-实发勾稽与判例（名单×权益×数量×批次）',
                ['判例', '权益项', '批次', '应发', '实发', '差异', '原因', '处置'], rows, [8, 16, 16, 8, 8, 8, 50, 50])
    ws = wb.create_sheet('续费率与留存')
    rows = [
        ('R1 首年续费率', f'{R1:.1f}%', f'45%+0.5×(U{BENEFIT_USE_RATE:.0%}−50%)+0.2×(S{SAT_SCORE}−80)={R1:.1f}%'),
        ('R2 次年续费率', f'{RENEW_RATES[1]:.1f}%', f'R1×{DECAY}={RENEW_RATES[1]:.1f}%'),
        ('R3 第3年续费率', f'{RENEW_RATES[2]:.1f}%', f'R2×{DECAY}={RENEW_RATES[2]:.1f}%'),
        ('R4起保底', f'{FLOOR_RATE:.0f}%', f'公式值{RENEW_RATES[2] * DECAY:.2f}%→保底{FLOOR_RATE:.0f}%'),
    ]
    for i, row in enumerate(YEAR_ROWS):
        rows.append((f'Y{i + 1}付费会员', f'{row["members"]:,.1f}人',
                     f'收入¥{row["rev"]:,.0f}/成本¥{row["cost"]:,.0f}/毛利¥{row["margin"]:,.0f}'))
    write_table(ws, '续费率建模与cohort留存曲线（首批6,000张·5年期）',
                ['年度/指标', '数值', '说明'], rows, [22, 18, 80])
    ws = wb.create_sheet('成本与财务校验')
    rows = [
        ('首年总量', f'6,000张×¥{ANNUAL_FEE:,}=¥{REV_Y1:,.0f}', f'权益成本¥{COST_Y1_TOT:,.0f}、费后毛利¥{MARGIN_Y1_TOT:,.0f}'),
        ('权益成本率', f'{COST_RATE_Y1:.1%}首年/{COST_RATE_Y2:.1%}次年', f'≤{COST_RATE_CAP:.0%}红线'),
        ('费后毛利率', f'{MARGIN_Y1:.1%}首年/{MARGIN_Y2:.1%}次年', f'≥{MARGIN_FLOOR:.0%}红线'),
        ('回报比', f'{ROI_ACTUAL:.2f}', f'权益价值¥{VALUE_TOTAL:,.0f}÷年费≥{ROI_FLOOR}'),
        ('年度预算', f'¥{COST_Y1_TOT:,.0f}≤¥{BUDGET_CAP:,.0f}', '首年权益成本在预算内'),
        ('LTV/CAC', f'¥{LTV:,.0f}/¥{CAC_CAP:,.0f}={LTV_CAC:.2f}', '获客成本≤¥650、LTV/CAC≥3.0'),
    ]
    write_table(ws, '成本测算与财务校验（单位成本×发放量×覆盖率→总成本勾稽）',
                ['校验项', '数值', '说明'], rows, [18, 56, 50])
    ws = wb.create_sheet('差异化说明')
    rows = [
        ('本题口径', '付费黑卡+免费等级双轨', '付费门槛（年费+消费双条件）+黑卡专属权益三层+续费率建模'),
        ('免费全量体系', '沿用既有四级规则', '升级/保级/降级/权益映射不重设计，仅做衔接隔离'),
        ('与纯免费方案差异', '黑卡不改变免费等级门槛、不占等级名额', '年费不计入消费口径、到期回落不降级、权益不重复叠加'),
        ('付费特有机制', '续费率建模/退款规则/宽限期/获客成本约束', '免费体系无对应概念'),
    ]
    write_table(ws, '与免费全量等级体系差异化说明', ['维度', '本方案口径', '说明'], rows, [18, 40, 60])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('统计窗口', f'滚动{WINDOW_MONTHS}个月', '免费等级与黑卡消费门槛同口径'),
        ('消费口径', '券后实付、退货冲减', '年费与权益券不计入'),
        ('权益成本', '单位成本×年用量（用量含覆盖率/渗透率）', 'B2核销率80%、I4覆盖率60%、SV渗透年均次数'),
        ('权益价值', '服务=替代成本市场价、货币=面值/节省、身份=稀缺估值', '见附件03价值评估口径'),
        ('续费率', 'R1公式+0.75衰减+28%保底', '首年vs次年留存曲线'),
        ('LTV', '5年期毛利口径', '首年毛利¥1,401+次年毛利¥1,529×留存概率'),
        ('发放勾稽', '名单×权益×数量×批次应发-实发', '判例J1~J4处置闭环'),
    ]
    write_table(ws, '口径说明', ['口径项', '定义', '说明'], rows, [18, 50, 60])
    save_wb(wb, os.path.join(DEL, f'{CARD}双轨会员等级规则设计方案.xlsx'))


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby高端黑卡/付费会员双轨体系设计：付费门槛+专属权益三层+续费率建模（2026-01-10年货节上线）',
        'project': PROJECT,
        'meta': {
            'meta_hit': False, 'skill_desc': '', 'roles': '', 'ability_options': '',
            'ability_pick': [], 'note': 'P2无参考包，meta全部留空，领题后回填（spec-pending）',
        },
        'timeline': {
            'baseline': BASELINE.isoformat(), 'design_deadline': DESIGN_DEADLINE.isoformat(),
            'launch': LAUNCH.isoformat(), 'design_window_days': (LAUNCH - BASELINE).days,
        },
        'free_tiers': {
            'levels': {k: v for k, v in FREE_TIERS.items()}, 'window_months': WINDOW_MONTHS,
            'keep_ratio': KEEP_RATIO, 'down_ratio': DOWN_RATIO,
        },
        'member_base': {
            'register_total': REG_TOTAL, 'active_total': ACTIVE_TOTAL,
            'tier_members': {k: {'n': v[0], 'spend': v[1]} for k, v in TIER_MEMBERS.items()},
        },
        'blackcard_pool': {
            'platinum_n': POOL_PLATINUM_N, 'platinum_spend': POOL_PLATINUM_SPEND,
            'gold_high_n': POOL_GOLD_N, 'gold_high_spend': POOL_GOLD_SPEND,
            'pool_n': POOL_N, 'pool_avg_spend': POOL_AVG_SPEND,
            'conv_rate': CONV_RATE, 'target_y1': TARGET_Y1,
            'card_spend': CARD_SPEND, 'card_orders': CARD_ORDERS,
            'card_aov': CARD_AOV, 'card_cross_rate': CARD_CROSS_RATE,
            'card_cross_spend': CARD_CROSS_SPEND,
        },
        'access': {
            'spend_gate': SPEND_GATE, 'valid_months': CARD_VALID_MONTHS,
            'grace_days': RENEW_GRACE_DAYS, 'refund_days': REFUND_DAYS,
        },
        'competitors': {
            'rows': [list(c) for c in COMPETITORS],
            'bench_lo': BENCH_LO, 'bench_hi': BENCH_HI, 'bench_p50': BENCH_P50,
        },
        'benefits': {
            'n_items': N_BENEFITS, 'use_rate': BENEFIT_USE_RATE,
            'use_items': BENEFIT_USE_ITEMS,
            'rows': [
                {'id': b[0], 'layer': b[1], 'name': b[2], 'unit_cost': b[4],
                 'qty': b[5], 'cost': b[4] * b[5], 'value': b[6] * b[5]}
                for b in BENEFITS
            ],
            'layer_y1': {k: {'cost': v[0], 'value': v[1]} for k, v in LAYER_Y1.items()},
            'cost_y1': COST_Y1, 'cost_y2': COST_Y2, 'value_total': VALUE_TOTAL,
        },
        'pricing': {
            'fee_tiers': FEE_TIERS, 'annual_fee': ANNUAL_FEE,
            'anchor_a': ANCHOR_A, 'anchor_b': ANCHOR_B, 'bench_p50': BENCH_P50,
            'feasible': feasible,
            'cost_rate_y1': COST_RATE_Y1, 'cost_rate_y2': COST_RATE_Y2,
            'margin_y1': MARGIN_Y1, 'margin_y2': MARGIN_Y2,
            'roi_actual': ROI_ACTUAL,
            'margin_floor': MARGIN_FLOOR, 'roi_floor': ROI_FLOOR, 'cost_rate_cap': COST_RATE_CAP,
        },
        'volume_y1': {
            'members': TARGET_Y1, 'fee': ANNUAL_FEE,
            'rev': REV_Y1, 'cost': COST_Y1_TOT, 'margin': MARGIN_Y1_TOT,
            'margin_rate': MARGIN_Y1_TOT / REV_Y1,
            'budget_cap': BUDGET_CAP,
        },
        'renewal': {
            'use_rate': BENEFIT_USE_RATE, 'sat_score': SAT_SCORE,
            'r1_base': R1_BASE, 'r1': R1,
            'decay': DECAY, 'floor_rate': FLOOR_RATE,
            'rates': RENEW_RATES[:6],
            'cohort': COHORT,
            'year_rows': YEAR_ROWS,
            'probs': PROBS,
            'margin_y1_unit': MARGIN_Y1_U, 'margin_y2_unit': MARGIN_Y2_U,
            'ltv': LTV, 'cac_cap': CAC_CAP, 'ltv_cac': LTV_CAC,
            'cac_budget_y1': CAC_BUDGET_Y1, 'horizon': HORIZON,
        },
        'recon_cases': [list(c) for c in RECON_CASES],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print('write stats.json', os.path.getsize(path))


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()


if __name__ == '__main__':
    main()
