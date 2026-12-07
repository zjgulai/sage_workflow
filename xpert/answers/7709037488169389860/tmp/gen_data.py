#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488169389860 制定转化实验假设（P1 meta_hit=true）
# 场景：棉朵BloomBaby 微信小程序商城·会员中心 会员券「门槛×面额」3×2全因子析因实验假设；
# 主效应与交互效应分别陈述+每单元格样本量推导+Bonferroni多重比较校正+券成本×核销×增量毛利平衡。
# 与T3（商详主图视频化单变量）、T4（结算页运费模板多版本比选）差异化：本题为多变量析因交互效应口径。
# 全部派生数字由本脚本重算并断言：基线CVR/边际均值/单元格样本量/总流量/天数/券成本/增量毛利。

import json
import math
import os
import sys
from collections import OrderedDict
from datetime import date
from statistics import NormalDist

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

TID = '7709037488169389860'
BASE_DATE = '2025-11-01'
DATA_START, DATA_END = date(2025, 10, 4), date(2025, 10, 31)   # 基线数据窗 28天
EXP_START, EXP_END = date(2025, 11, 14), date(2025, 12, 5)     # 实验窗口 22天
EXP_DAYS = (EXP_END - EXP_START).days + 1                      # 22
DUR_MIN, DUR_MAX = 14, 35                                      # EXP-006 时长夹取
NOVEL_DAYS = 3                                                 # EXP-010 新奇效应观察窗
ALPHA, POWER, M = 0.05, 0.80, 5                                # EXP-002/007
ALPHA_B = ALPHA / M                                            # Bonferroni α'=0.01
ND = NormalDist()
Z_A = ND.inv_cdf(1 - ALPHA_B / 2)                              # 2.5758
Z_B = ND.inv_cdf(POWER)                                        # 0.8416
S2 = (Z_A + Z_B) ** 2                                          # 11.6790
MARGIN_RATE = 0.32                                             # 附件04 毛利率
COUPON_BUDGET_CAP = 400000.0                                   # 附件04 实验券成本封顶
AOV_C0 = 218.0                                                 # 对照组客单价基线
AOV_FLOOR = round(AOV_C0 * 0.95, 2)                            # EXP-009 护栏=¥207.10

# ---------- 附件02：会员中心流量与转化基线（2025-10-04~10-31，28天） ----------
# (周, 日期区间, 会员中心UV, 合格会员流量, 支付订单数)
WEEKS = [
    ('W1', '2025-10-04~10-10', 69000, 55000, 3492),
    ('W2', '2025-10-11~10-17', 70500, 56500, 3610),
    ('W3', '2025-10-18~10-24', 70000, 56000, 3610),
    ('W4', '2025-10-25~10-31', 70500, 56500, 3624),
]
# (分层维度, 层, 合格会员流量, 支付订单数)
SEG_DEVICE = [
    ('设备', '小程序移动端', 170240, 10390),
    ('设备', 'PC/其他端', 53760, 3946),
]
SEG_TIER = [
    ('会员等级', 'V1普通会员', 134400, 7526),
    ('会员等级', 'V2银卡会员', 56000, 4032),
    ('会员等级', 'V3金卡会员', 33600, 2778),
]

UV_TOTAL = sum(w[2] for w in WEEKS)                            # 280,000
ELIGIBLE_TOTAL = sum(w[3] for w in WEEKS)                      # 224,000
ORDERS_TOTAL = sum(w[4] for w in WEEKS)                        # 14,336
P0 = ORDERS_TOTAL / ELIGIBLE_TOTAL                             # 6.40%
ELIGIBLE_DAILY = ELIGIBLE_TOTAL / 28                           # 8,000/日
ELIGIBLE_SHARE = ELIGIBLE_TOTAL / UV_TOTAL                     # 80%

# ---------- 附件03：券因子梯度与预期效应先验 ----------
# 因素A门槛 / 因素B面额；3×2全因子=6处理单元格 + 对照C0无券 = 7单元格
A_LEVELS = [('A1', '满¥199'), ('A2', '满¥299'), ('A3', '满¥399')]
B_LEVELS = [('B1', '减¥30'), ('B2', '减¥50')]
A_FACE = {'A1': 199, 'A2': 299, 'A3': 399}
B_FACE = {'B1': 30, 'B2': 50}
# 预测模型 p_ij = T + a_i + b_j + γ_ij（单位：百分点），T=7.90%
T_MEAN = 7.90
A_EFF = {'A1': 0.60, 'A2': 0.00, 'A3': -0.60}     # 门槛主效应分量
B_EFF = {'B1': -0.30, 'B2': 0.30}                 # 面额主效应分量
G_EFF = {('A1', 'B1'): -0.30, ('A1', 'B2'): 0.30,
         ('A2', 'B1'): 0.00, ('A2', 'B2'): 0.00,
         ('A3', 'B1'): 0.30, ('A3', 'B2'): -0.30}  # 交互分量（行列和=0）
# 券核销使用率先验（占该单元格订单比）与客单价先验
USAGE = {'A1': 0.78, 'A2': 0.65, 'A3': 0.52}
AOV = {'A1': 226.0, 'A2': 318.0, 'A3': 426.0}

CELLS = OrderedDict()
for a, _ in A_LEVELS:
    for b, _ in B_LEVELS:
        p = T_MEAN + A_EFF[a] + B_EFF[b] + G_EFF[(a, b)]
        CELLS[f'{a}{b}'] = dict(a=a, b=b, cvr=round(p, 2))
CELLS['C0'] = dict(a=None, b=None, cvr=round(P0 * 100, 2))     # 6.40

# 边际均值与对照差
MARG_A = {a: round((CELLS[f'{a}B1']['cvr'] + CELLS[f'{a}B2']['cvr']) / 2, 2) for a, _ in A_LEVELS}
MARG_B = {b: round(sum(CELLS[f'{a}{b}']['cvr'] for a, _ in A_LEVELS) / 3, 2) for b, _ in B_LEVELS}
POOLED = round(sum(c['cvr'] for k, c in CELLS.items() if k != 'C0') / 6, 2)   # 7.90
GAMMA = round((CELLS['A1B2']['cvr'] - CELLS['A1B1']['cvr'])
              - (CELLS['A3B2']['cvr'] - CELLS['A3B1']['cvr']), 2)             # 1.20pp

# ---------- 样本量推导（EXP-004） ----------
# 计划性对照 m=5：T1池化券vs对照 / T2 A1-A2 / T3 A2-A3 / T4 B1-B2 / T5交互γ
MDE = {'T1': 1.00, 'T2': 0.60, 'T3': 0.60, 'T4': 0.60, 'T5': 1.20}          # 百分点
PRED = {'T1': round(POOLED - P0 * 100, 2), 'T2': round(MARG_A['A1'] - MARG_A['A2'], 2),
        'T3': round(MARG_A['A2'] - MARG_A['A3'], 2), 'T4': round(MARG_B['B2'] - MARG_B['B1'], 2),
        'T5': GAMMA}

def n_pool_vs_c0(d_pp):
    """池化6单元格(6n) vs 对照(n) 两比例差：Var=p_t(1-p_t)/(6n)+p0(1-p0)/n"""
    d = d_pp / 100
    pt = P0 + d
    return S2 * (pt * (1 - pt) / 6 + P0 * (1 - P0)) / d ** 2

def n_marginal(k, d_pp):
    """边际均值差：两侧各聚合k个单元格 → Var=[p1(1-p1)+p2(1-p2)]/(k·n)"""
    d = d_pp / 100
    p1 = POOLED / 100
    p2 = p1 + d
    return S2 * (p1 * (1 - p1) + p2 * (1 - p2)) / (k * d ** 2)

def n_gamma(d_pp):
    """交互对照 γ=(pA1B2-pA1B1)-(pA3B2-pA3B1)，4单元格：Var=Σ4 p_i(1-p_i)/n"""
    d = d_pp / 100
    ids = ['A1B2', 'A1B1', 'A3B2', 'A3B1']
    v = sum(CELLS[i]['cvr'] / 100 * (1 - CELLS[i]['cvr'] / 100) for i in ids)
    return S2 * v / d ** 2

N_REQ = OrderedDict()
N_REQ['T1'] = math.ceil(n_pool_vs_c0(MDE['T1']))            # 8,330
N_REQ['T2'] = math.ceil(n_marginal(2, MDE['T2']))           # 24,418
N_REQ['T3'] = math.ceil(n_marginal(2, MDE['T3']))           # 24,418
N_REQ['T4'] = math.ceil(n_marginal(3, MDE['T4']))           # 16,279
N_REQ['T5'] = math.ceil(n_gamma(MDE['T5']))                 # 23,587
N_CELL = max(N_REQ.values())                                # 24,418
BINDING = 'T2/T3（门槛主效应相邻差）'
TOTAL_REQ = N_CELL * 7                                      # 170,926
DAYS_REQ = math.ceil(TOTAL_REQ / ELIGIBLE_DAILY)            # 22
DAYS_FINAL = min(max(DAYS_REQ, DUR_MIN), DUR_MAX)           # 22∈[14,35]
N_REALIZED = (int(ELIGIBLE_DAILY) * DAYS_FINAL) // 7        # 25,142/单元格

# ---------- 券成本×核销×增量毛利（EXP-008，按 N_REALIZED 测算） ----------
REV_C0 = N_REALIZED * (P0) * AOV_C0                         # 对照单元格基准收入
econ = OrderedDict()
for cid, c in CELLS.items():
    if cid == 'C0':
        continue
    orders = N_REALIZED * c['cvr'] / 100
    cost = orders * USAGE[c['a']] * B_FACE[c['b']]
    rev = orders * AOV[c['a']]
    inc_margin = (rev - REV_C0) * MARGIN_RATE
    net = inc_margin - cost
    econ[cid] = dict(orders=orders, cost=cost, rev=rev,
                     inc_margin=inc_margin, net=net, net_per_uv=net / N_REALIZED)
COST_TOTAL = sum(v['cost'] for v in econ.values())
NET_TOTAL = sum(v['net'] for v in econ.values())
INC_MARGIN_TOTAL = sum(v['inc_margin'] for v in econ.values())
ORDERS_C0 = N_REALIZED * P0
INC_ORDERS = sum(v['orders'] for v in econ.values()) - ORDERS_C0 * 6
PROFIT_WINNER = max(econ, key=lambda k: econ[k]['net'])
CVR_WINNER = max((k for k in CELLS if k != 'C0'), key=lambda k: CELLS[k]['cvr'])
ROI = NET_TOTAL / COST_TOTAL

# ---------- 历史券实验台账（附件04） ----------
HISTORY = [
    ('EXP-2025-03-01', '会员日满299减30券', '单变量AB（发券vs无券）', 'CVR+0.92pp', '核销率61%', '增量毛利+¥61,200', '通过'),
    ('EXP-2025-05-02', '新客10%OFF券', '单变量AB', 'CVR+1.35pp', '核销率73%', '增量毛利+¥44,800', '通过'),
    ('EXP-2025-07-01', '满199减20券', '单变量AB', 'CVR+0.31pp', '核销率81%', '增量毛利-¥9,400', '不通过：补贴存量订单'),
    ('EXP-2025-08-02', '满399减60券', '单变量AB', 'CVR+0.48pp', '核销率44%', '增量毛利+¥28,600', '通过'),
    ('EXP-2025-09-03', '无门槛减10券', '单变量AB', 'CVR+0.22pp', '核销率88%', '增量毛利-¥21,300', '不通过：纯蚕食'),
    ('EXP-2025-10-02', '满299减30券复测', '单变量AB', 'CVR+0.88pp', '核销率60%', '增量毛利+¥58,900', '通过（可重复）'),
]

# ---------- EXP 规则表（附件01） ----------
RULES = [
    ('EXP-001', '析因设计定义',
     '因素A=券门槛{满¥199/满¥299/满¥399}×因素B=券面额{减¥30/减¥50}=3×2全因子6个处理单元格，另设对照单元格C0不发券，共7个单元格；同次实验内同时估计门槛主效应、面额主效应与门槛×面额交互效应；禁止拆成单变量AB或改成多版本比选',
     '3×2全因子+对照=7单元格', '实验结构'),
    ('EXP-002', '显著性与功效',
     f'总检验水准α={ALPHA}双侧、统计功效1-β={POWER}；经EXP-007校正后单元格对照α\'={ALPHA_B}，z_(α\'/2)={Z_A:.4f}、z_β={Z_B:.4f}、S²=(z_α\'/2+z_β)²={S2:.4f}',
     'α=0.05/power=0.80', '统计口径'),
    ('EXP-003', '最小可检测效应MDE',
     'T1券总体vs对照=1.00pp；T2/T3门槛相邻水平差=0.60pp；T4面额差=0.60pp；T5交互效应=1.20pp（pp=百分点，绝对口径；MDE取附件03预期效应的保守下界，预期效应≥MDE方可达功效）',
     '1.00/0.60/0.60/1.20pp', '样本量输入'),
    ('EXP-004', '单元格样本量公式',
     '边际均值比较：n=S²·[p1(1-p1)+p2(1-p2)]/(k·d²)，k=该因素另一维度水平数（A边际k=2、B边际k=3）；池化vs对照：n=S²·[p_t(1-p_t)/6+p0(1-p0)]/d²；交互γ：n=S²·Σ₄p_i(1-p_i)/d²；最终单元格样本量=全部计划性对照所需n的最大值',
     '见各对照演算', '样本量测算'),
    ('EXP-005', '分流与准入',
     '合格会员流量7路均分（每单元格1/7≈14.29%），hash(member_id) mod 7 分桶，同一用户实验期内恒见同一单元格；准入条件=会员中心UV且会员等级≥V1且近90天有访问行为（基线合格占比80%）',
     '7路均分/hash分桶', '分流'),
    ('EXP-006', '实验窗口与时长',
     f'实验窗口{EXP_START.isoformat()}~{EXP_END.isoformat()}={EXP_DAYS}天；时长下限{DUR_MIN}天（覆盖≥2个完整周）、上限{DUR_MAX}天；每单元格累计合格访客≥所需n方可判定',
     f'{DUR_MIN}~{DUR_MAX}天', '排期'),
    ('EXP-007', '多重比较校正',
     f'计划性对照m={M}（T1~T5），Bonferroni校正α\'=α/m={ALPHA_B}，任一|z|≥{Z_A:.3f}方判显著；探索性单元格两两比较（15对）另用BH-FDR(q=0.05)报告，不作全量决策依据',
     f'α\'={ALPHA_B}/m={M}', '判定'),
    ('EXP-008', '双决策口径',
     f'统计主指标=合格会员7日支付转化率CVR；业务主指标=每合格访客增量毛利贡献=（单元格收入-等流量对照收入）×{MARGIN_RATE:.0%}-券核销成本，再÷单元格访客；CVR领先但增量毛利为负的单元格不得全量（防补贴存量订单）',
     'CVR+增量毛利双口径', '决策'),
    ('EXP-009', '护栏指标',
     f'单元格AOV不得低于基线×0.95=¥{AOV_FLOOR:.2f}；7日退货率劣化≤1pp；同设备多账号领券异常率<0.5%；C0实测CVR偏离基线±0.50pp触发分流与埋点排查',
     'AOV/退货/异常/C0漂移', '护栏'),
    ('EXP-010', '蚕食与新奇效应',
     f'增量口径=单元格订单-等流量对照基线订单（已有需求被券补贴部分不算增量）；上线首{NOVEL_DAYS}天数据标记新奇效应观察窗，显著性判定用全期数据但须复核窗内外方向一致',
     '增量口径/首3天窗', '口径'),
    ('EXP-011', '输出要求',
     '交付xlsx七表：析因设计总览/基线复核/实验假设书/样本量与流量勾稽/券成本与增量收益平衡/判定矩阵与边界护栏/口径说明',
     '七表结构', '交付物'),
]

# ---------- 判定矩阵（附件05） ----------
CONTRASTS = [
    ('T1', '券总体效应', '6个处理单元格池化', 'vs', 'C0无券',
     f'+{PRED["T1"]:.2f}pp', f'{MDE["T1"]:.2f}pp', '池化6n vs n', N_REQ['T1'],
     '券是否带来净增量（蚕食基线校零）'),
    ('T2', '门槛主效应（低→中）', 'A1边际=8.50%', 'vs', 'A2边际=7.90%',
     f'+{PRED["T2"]:.2f}pp', f'{MDE["T2"]:.2f}pp', '边际2n vs 2n', N_REQ['T2'],
     '门槛每升一档转化损失的下半段'),
    ('T3', '门槛主效应（中→高）', 'A2边际=7.90%', 'vs', 'A3边际=7.30%',
     f'+{PRED["T3"]:.2f}pp', f'{MDE["T3"]:.2f}pp', '边际2n vs 2n', N_REQ['T3'],
     '门槛每升一档转化损失的上半段'),
    ('T4', '面额主效应', 'B1边际=7.60%', 'vs', 'B2边际=8.20%',
     f'-{PRED["T4"]:.2f}pp', f'{MDE["T4"]:.2f}pp', '边际3n vs 3n', N_REQ['T4'],
     '面额加码的边际转化收益'),
    ('T5', '门槛×面额交互', 'B差@A1=+1.20pp', 'vs', 'B差@A3=0.00pp',
     f'{GAMMA:.2f}pp', f'{MDE["T5"]:.2f}pp', '4单元格差中差', N_REQ['T5'],
     '低门槛放大面额效应（协同）/高门槛稀释面额效应'),
]

GUARDRAILS = [
    ('G-01', '客单价护栏', f'任一单元格AOV<¥{AOV_FLOOR:.2f}（基线×0.95）', '暂停该单元格放量并复核低价单结构'),
    ('G-02', '退货护栏', '单元格7日退货率-对照>1pp', '该单元格判不达标，不计增量'),
    ('G-03', '券异常护栏', '同设备多账号领券异常率≥0.5%', '冻结券发放并回溯分桶名单'),
    ('G-04', '对照漂移护栏', 'C0实测CVR偏离基线6.40%±0.50pp', '暂停判定，排查分流污染与埋点'),
    ('G-05', '券成本护栏', f'累计券核销成本>¥{COUPON_BUDGET_CAP:,.0f}封顶线', '触发熔断，实验提前收口复核'),
]

TRACKING = [
    ('mc_exp_assign', '实验分桶', 'member_id/cell_id/ts', '分桶后10min内回流，校验7路均匀'),
    ('mc_coupon_show', '券曝光', 'member_id/cell_id', '处理单元格100%埋点'),
    ('mc_coupon_claim', '领券', 'member_id/cell_id/coupon_id', '领券率=claim/assign'),
    ('mc_coupon_redeem', '券核销', 'member_id/cell_id/order_id/面额', '核销率=redeem/claim；券成本=redeem×面额'),
    ('mc_order_paid', '支付成功', 'member_id/cell_id/order_id/金额', 'CVR=paid(7日内)/assign'),
]


def fmt(d):
    return d.isoformat()


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '实验设计规则'
    rows = [(r, n, c, p, s) for r, n, c, p, s in RULES]
    write_table(ws, '棉朵BloomBaby · 微信小程序商城会员中心 · 附件01 会员券门槛×面额析因实验设计规则（EXP-001~011，唯一判定依据）',
                ['规则编号', '规则名称', '判定口径', '阈值/参数', '适用范围'], rows,
                [10, 18, 110, 22, 14])

    ws = wb.create_sheet('因子水平表')
    rows = [
        ('因素A', '券门槛', 'A1', '满¥199可用', '低档门槛：覆盖购物车中位数以下客群'),
        ('因素A', '券门槛', 'A2', '满¥299可用', '中档门槛：贴近客单价基线¥218上方'),
        ('因素A', '券门槛', 'A3', '满¥399可用', '高档门槛：拉升客单价方向'),
        ('因素B', '券面额', 'B1', '减¥30', '低档面额'),
        ('因素B', '券面额', 'B2', '减¥50', '高档面额'),
        ('对照', 'C0', 'C0', '不发券', '蚕食与增量校零基线'),
    ]
    write_table(ws, '析因因子水平（3×2全因子+对照=7单元格）',
                ['因素', '因素名', '水平', '定义', '设计意图'], rows, [9, 10, 8, 16, 52])
    save_wb(wb, os.path.join(ATT, '附件01_析因实验设计规则.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '周度基线'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 微信小程序商城会员中心 · 附件02 流量与转化基线（2025-10-04~10-31，28天）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:F1')
    ws.cell(row=2, column=1, value='合格会员=会员等级≥V1且近90天有访问行为（EXP-005准入口径）；CVR=支付订单÷合格会员流量；基线CVR用于对照组C0与样本量p0。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:F2')
    headers = ['周', '日期区间', '会员中心UV', '合格会员流量', '支付订单数', '合格会员CVR']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for (w, span, uv, el, od) in WEEKS:
        vals = [w, span, uv, el, od, f'{od / el * 100:.2f}%']
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r, column=1, value='合计')
    ws.cell(row=r, column=3, value=UV_TOTAL)
    ws.cell(row=r, column=4, value=ELIGIBLE_TOTAL)
    ws.cell(row=r, column=5, value=ORDERS_TOTAL)
    ws.cell(row=r, column=6, value=f'{P0 * 100:.2f}%')
    style_header(ws, r, len(headers))
    r += 1
    ws.cell(row=r, column=1, value=f'合格占比={ELIGIBLE_SHARE:.0%}；日均合格流量={ELIGIBLE_DAILY:,.0f}/日；基线p0={P0 * 100:.2f}%')
    autowidth(ws, [8, 20, 14, 14, 12, 12])
    wrap_all(ws, min_row=4)

    ws = wb.create_sheet('分层基线')
    rows = []
    for (dim, seg, el, od) in SEG_DEVICE + SEG_TIER:
        rows.append((dim, seg, el, od, f'{od / el * 100:.2f}%'))
    write_table(ws, '合格会员分层基线（设备×会员等级，28天合计）',
                ['分层维度', '层', '合格会员流量', '支付订单数', 'CVR'], rows,
                [12, 18, 14, 12, 10])
    save_wb(wb, os.path.join(ATT, '附件02_会员中心流量与转化基线.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '单元格预期效应'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 会员券门槛×面额析因实验 · 附件03 因子梯度与预期效应先验').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:H1')
    ws.cell(row=2, column=1, value='预期CVR=生成模型 T(7.90%)+门槛分量a+面额分量b+交互分量γ（γ行列和=0）；先验依据=附件04历史券实验+购物车结构分析；预测仅用于假设陈述与功效复核，判定以实测为准。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:H2')
    headers = ['单元格', '券门槛', '券面额', '预期CVR', '门槛分量a', '面额分量b', '交互分量γ', 'vs对照差']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for cid, c in CELLS.items():
        if cid == 'C0':
            vals = ['C0', '—（无券）', '—', f'{c["cvr"]:.2f}%', '—', '—', '—', '基线']
        else:
            vals = [cid, A_FACE[c['a']] and f'满¥{A_FACE[c["a"]]}', f'减¥{B_FACE[c["b"]]}',
                    f'{c["cvr"]:.2f}%', f'{A_EFF[c["a"]]:+.2f}pp', f'{B_EFF[c["b"]]:+.2f}pp',
                    f'{G_EFF[(c["a"], c["b"])]:+.2f}pp', f'{c["cvr"] - CELLS["C0"]["cvr"]:+.2f}pp']
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [10, 12, 10, 10, 12, 12, 12, 12])
    wrap_all(ws, min_row=4)

    ws = wb.create_sheet('边际均值与对照')
    rows = [
        ('门槛边际 A1', '（A1B1+A1B2）/2', f'{MARG_A["A1"]:.2f}%', 'A1-A2相邻差', f'+{PRED["T2"]:.2f}pp'),
        ('门槛边际 A2', '（A2B1+A2B2）/2', f'{MARG_A["A2"]:.2f}%', 'A2-A3相邻差', f'+{PRED["T3"]:.2f}pp'),
        ('门槛边际 A3', '（A3B1+A3B2）/2', f'{MARG_A["A3"]:.2f}%', '—', '—'),
        ('面额边际 B1', '（A1B1+A2B1+A3B1）/3', f'{MARG_B["B1"]:.2f}%', 'B2-B1差', f'+{PRED["T4"]:.2f}pp'),
        ('面额边际 B2', '（A1B2+A2B2+A3B2）/3', f'{MARG_B["B2"]:.2f}%', '—', '—'),
        ('池化处理均值', '6处理单元格均值', f'{POOLED:.2f}%', 'vs C0差', f'+{PRED["T1"]:.2f}pp'),
        ('交互γ', '(A1B2-A1B1)-(A3B2-A3B1)', f'{GAMMA:.2f}pp', '低门槛放大面额效应', '差中差'),
    ]
    write_table(ws, '边际均值、池化均值与交互对照（由单元格预期CVR推得）',
                ['统计量', '计算口径', '数值', '对照含义', '效应量'], rows,
                [14, 30, 10, 26, 16])

    ws = wb.create_sheet('核销与客单先验')
    rows = [
        ('A1 满¥199档', '券使用率（占订单比）', f'{USAGE["A1"]:.0%}', '门槛低于购物车中位，存量需求补贴占比高'),
        ('A2 满¥299档', '券使用率（占订单比）', f'{USAGE["A2"]:.0%}', '中档'),
        ('A3 满¥399档', '券使用率（占订单比）', f'{USAGE["A3"]:.0%}', '高档门槛券仅高客单订单可用'),
        ('A1 满¥199档', '客单价先验', f'¥{AOV["A1"]:.0f}', '贴近基线¥218略抬'),
        ('A2 满¥299档', '客单价先验', f'¥{AOV["A2"]:.0f}', '门槛拉动凑单'),
        ('A3 满¥399档', '客单价先验', f'¥{AOV["A3"]:.0f}', '门槛显著拉抬客单'),
        ('C0 对照', '客单价基线', f'¥{AOV_C0:.0f}', '近28天合格会员支付订单均值'),
    ]
    write_table(ws, '券使用率与客单价先验（券成本与增量毛利测算输入）',
                ['单元格档', '参数', '先验值', '依据说明'], rows, [14, 22, 10, 52])
    save_wb(wb, os.path.join(ATT, '附件03_券因子梯度与预期效应先验.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '历史券实验台账'
    rows = [(h[0], h[1], h[2], h[3], h[4], h[5], h[6]) for h in HISTORY]
    write_table(ws, '棉朵BloomBaby · 会员中心历史券实验台账（近9个月，单变量AB口径，供先验与重复实验核对）',
                ['实验编号', '实验名', '设计', 'CVR提升', '券核销率', '增量毛利结论', '判定'], rows,
                [16, 22, 18, 12, 10, 20, 24])

    ws = wb.create_sheet('券成本参数')
    rows = [
        ('券成本口径', '券成本=券核销量×券面额，按核销实付计入营销费用；领券未核销不计成本', 'redeem×面额'),
        ('毛利率口径', f'母婴快消综合毛利率={MARGIN_RATE:.0%}（财务月报2025-10口径）', f'{MARGIN_RATE:.0%}'),
        ('实验券成本封顶', f'本实验累计券核销成本封顶¥{COUPON_BUDGET_CAP:,.0f}；超限触发G-05熔断', f'≤¥{COUPON_BUDGET_CAP:,.0f}'),
        ('增量毛利口径', '增量毛利=（单元格收入-等流量对照收入）×毛利率-券成本；增量订单=单元格订单-等流量对照订单', 'EXP-008/010'),
        ('防作弊参数', '同设备多账号领券判异常；异常率≥0.5%冻结券发放并回溯分桶', 'G-03'),
        ('预算归属', '券成本计入会员运营预算Q4池；不占用大促投放预算', '—'),
    ]
    write_table(ws, '券成本与毛利口径参数（唯一计成本依据）',
                ['参数项', '口径内容', '数值/公式'], rows, [16, 86, 22])
    save_wb(wb, os.path.join(ATT, '附件04_历史券实验台账与券成本参数.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '判定矩阵'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 会员券门槛×面额析因实验 · 附件05 多重比较判定矩阵与护栏').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:J1')
    ws.cell(row=2, column=1, value=f'计划性对照m={M}，Bonferroni α\'={ALPHA_B}（|z|≥{Z_A:.3f}判显著）；所需样本量n为每单元格最低合格访客数，全矩阵取最大值={N_CELL:,}。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:J2')
    headers = ['对照编号', '对照名', '左侧', 'vs', '右侧', '预期效应', 'MDE', '样本结构', '所需单元格n', '判定含义']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for row in CONTRASTS:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [9, 20, 18, 4, 18, 10, 9, 14, 14, 40])
    wrap_all(ws, min_row=4)

    ws = wb.create_sheet('护栏指标')
    rows = [(g[0], g[1], g[2], g[3]) for g in GUARDRAILS]
    write_table(ws, '护栏指标与触发动作（EXP-009）',
                ['护栏编号', '护栏名', '触发条件', '触发动作'], rows, [10, 14, 50, 46])

    ws = wb.create_sheet('排期与埋点')
    rows = [
        ('实验窗口', f'{fmt(EXP_START)}~{fmt(EXP_END)}={EXP_DAYS}天（EXP-006下限{DUR_MIN}天/上限{DUR_MAX}天）'),
        ('上线节奏', 'D1上午灰度5%校验分桶均匀性与券发放→当日确认后恢复7路均分；不中断分流'),
        ('新奇效应窗', f'首{NOVEL_DAYS}天数据单独标记（EXP-010），判定用全期数据并复核窗内外方向一致'),
        ('判定前置', f'每单元格合格访客≥{N_CELL:,}且实验天数≥{DAYS_FINAL}天方可读数判定'),
        ('埋点事件', '；'.join(f"{t[0]}({t[1]})" for t in TRACKING)),
    ]
    write_table(ws, '实验排期与埋点校验',
                ['项目', '内容'], rows, [14, 120])
    rows = [(t[0], t[1], t[2], t[3]) for t in TRACKING]
    write_table(ws, '埋点事件清单（上线前逐项校验）',
                ['事件名', '含义', '关键参数', '校验口径'], rows, [18, 12, 36, 44])
    save_wb(wb, os.path.join(ATT, '附件05_多重比较判定矩阵与护栏.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '析因设计总览'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 会员券门槛×面额析因实验假设书 · Sheet1 析因设计总览（3×2全因子+对照=7单元格）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:I1')
    headers = ['单元格', '券门槛', '券面额', '分流比例', '准入流量', '预期CVR', 'vs对照差', '所需n/单元格', '22天可获n']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for cid, c in CELLS.items():
        if cid == 'C0':
            vals = ['C0', '—（无券对照）', '—', '1/7≈14.29%', '合格会员7路均分',
                    f'{c["cvr"]:.2f}%（基线）', '—', f'{N_CELL:,}', f'{N_REALIZED:,}']
        else:
            vals = [cid, f'满¥{A_FACE[c["a"]]}', f'减¥{B_FACE[c["b"]]}', '1/7≈14.29%',
                    '合格会员7路均分', f'{c["cvr"]:.2f}%',
                    f'{c["cvr"] - CELLS["C0"]["cvr"]:+.2f}pp', f'{N_CELL:,}', f'{N_REALIZED:,}']
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [10, 14, 10, 12, 18, 14, 11, 13, 12])
    wrap_all(ws, min_row=3)

    ws = wb.create_sheet('基线复核')
    rows = [
        ('数据窗口', f'{fmt(DATA_START)}~{fmt(DATA_END)}，28天', '附件02周度基线'),
        ('会员中心UV', f'{UV_TOTAL:,}', '周度合计'),
        ('合格会员流量', f'{ELIGIBLE_TOTAL:,}（占UV {ELIGIBLE_SHARE:.0%}）', 'EXP-005准入：等级≥V1且近90天有访问'),
        ('支付订单', f'{ORDERS_TOTAL:,}', '合格会员口径'),
        ('基线CVR p0', f'{P0 * 100:.2f}%', f'{ORDERS_TOTAL:,}÷{ELIGIBLE_TOTAL:,}'),
        ('日均合格流量', f'{ELIGIBLE_DAILY:,.0f}/日', f'{ELIGIBLE_TOTAL:,}÷28'),
        ('设备分层', f'移动端{SEG_DEVICE[0][3] / SEG_DEVICE[0][2] * 100:.2f}%（170,240） vs PC/其他{SEG_DEVICE[1][3] / SEG_DEVICE[1][2] * 100:.2f}%（53,760）', '附件02分层基线'),
        ('等级分层', f'V1 {SEG_TIER[0][3] / SEG_TIER[0][2] * 100:.2f}%／V2 {SEG_TIER[1][3] / SEG_TIER[1][2] * 100:.2f}%／V3 {SEG_TIER[2][3] / SEG_TIER[2][2] * 100:.2f}%', '高等级会员CVR更高'),
        ('基线平稳性', '周CVR 6.35%~6.45%，波动<0.10pp，无显著趋势', 'W1~W4'),
    ]
    write_table(ws, 'Sheet2 漏斗与基线复核',
                ['复核项', '数值', '口径/依据'], rows, [16, 74, 44])

    ws = wb.create_sheet('实验假设书')
    hyp = [
        ('H-A（门槛主效应）',
         '因为券门槛决定可核销订单池大小（A1门槛199低于购物车中位、A3门槛399仅高客单可达），'
         '如果将会员券门槛沿{满199/满299/满399}梯度上调，那么合格会员7日支付CVR边际单调下降，'
         '衡量：A1边际8.50%>A2边际7.90%>A3边际7.30%，相邻差预期各0.60pp（对照T2/T3，MDE=0.60pp）'),
        ('H-B（面额主效应）',
         '因为面额加码提升券感知价值，如果在同一门槛下把面额由减¥30升至减¥50，那么CVR边际上升，'
         '衡量：B2边际8.20% vs B1边际7.60%，差+0.60pp（对照T4，MDE=0.60pp）'),
        ('H-INT（门槛×面额交互）',
         '因为低门槛档下面额加码同时放大「可核销人群×券强度」两个通道而高门槛档存量高客单需求对面额不敏感，'
         '如果观察面额差随门槛变化，那么γ=(A1B2-A1B1)-(A3B2-A3B1)=+1.20pp-0.00pp=+1.20pp>0（协同），'
         '衡量：交互对照T5，MDE=1.20pp；γ≤0则交互假设被证伪'),
        ('H-C（券总体效应）',
         '因为历史EXP-2025-03/10两次满299减30均复现+0.9pp级提升，如果发券（6处理单元格池化）vs不发券C0，'
         '那么池化CVR=7.90% vs 6.40%，差+1.50pp（对照T1，MDE=1.00pp）'),
        ('H-D（业务假设·增量毛利）',
         '因为低门槛券补贴存量订单（A1使用率78%先验最高），如果按EXP-008双口径结算，'
         '那么CVR最优单元格A1B2(9.10%)≠增量毛利最优单元格A3B1(+¥109,315/¥4.35每访客)，'
         '衡量：业务主指标=每合格访客增量毛利贡献；预期A1B1/A1B2净贡献为负（门槛低于购物车中位的补贴边界判例）'),
    ]
    write_table(ws, 'Sheet3 实验假设书（主效应/交互/总体/业务四层，因为-如果-那么-衡量结构）',
                ['假设编号', '假设陈述'], [(h[0], h[1]) for h in hyp], [18, 140])

    ws = wb.create_sheet('样本量与流量勾稽')
    rows = [
        ('统计参数', f'α={ALPHA}双侧→Bonferroni m={M}校正α\'={ALPHA_B}；z_(α\'/2)={Z_A:.4f}、z_β={Z_B:.4f}、S²={S2:.4f}；power={POWER:.0%}'),
        ('T1 池化vs对照', f'n=S²[p_t(1-p_t)/6+p0(1-p0)]/d²={N_REQ["T1"]:,}/单元格（MDE={MDE["T1"]:.2f}pp）'),
        ('T2/T3 门槛边际', f'n=S²[p1(1-p1)+p2(1-p2)]/(2·d²)={N_REQ["T2"]:,}/单元格（k=2，MDE={MDE["T2"]:.2f}pp，两侧各聚合2单元格）'),
        ('T4 面额边际', f'n=S²[p1(1-p1)+p2(1-p2)]/(3·d²)={N_REQ["T4"]:,}/单元格（k=3，MDE={MDE["T4"]:.2f}pp，两侧各聚合3单元格）'),
        ('T5 交互γ', f'n=S²·Σ₄p_i(1-p_i)/d²={N_REQ["T5"]:,}/单元格（MDE={MDE["T5"]:.2f}pp，4单元格差中差）'),
        ('绑定约束', f'所需单元格n=max={N_CELL:,}（{BINDING}）'),
        ('总流量需求', f'7单元格×{N_CELL:,}={TOTAL_REQ:,}合格访客'),
        ('实验时长', f'⌈{TOTAL_REQ:,}÷{ELIGIBLE_DAILY:,.0f}/日⌉={DAYS_REQ}天→夹取[{DUR_MIN},{DUR_MAX}]={DAYS_FINAL}天；窗口{fmt(EXP_START)}~{fmt(EXP_END)}'),
        ('单元格实际可获', f'⌊{ELIGIBLE_DAILY:,.0f}×{DAYS_FINAL}÷7⌋={N_REALIZED:,}≥{N_CELL:,}（满足）'),
    ]
    write_table(ws, 'Sheet4 每单元格样本量推导与总流量勾稽',
                ['项目', '演算'], rows, [18, 118])

    ws = wb.create_sheet('券成本与收益平衡')
    ws.cell(row=1, column=1, value='Sheet5 券成本×核销×增量毛利平衡（按单元格n=25,142测算，毛利率32%）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:J1')
    headers = ['单元格', '预期CVR', '预期订单', '券使用率', '券面额', '券成本(¥)', '预期收入(¥)',
               '增量毛利(¥)', '净贡献(¥)', '净贡献/访客(¥)']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for cid, e in econ.items():
        c = CELLS[cid]
        vals = [cid, f'{c["cvr"]:.2f}%', f'{e["orders"]:,.1f}', f'{USAGE[c["a"]]:.0%}',
                f'¥{B_FACE[c["b"]]}', round(e["cost"], 1), round(e["rev"], 1),
                round(e["inc_margin"], 1), round(e["net"], 1), round(e["net_per_uv"], 2)]
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    vals = ['C0对照', f'{P0 * 100:.2f}%', f'{ORDERS_C0:,.1f}', '—', '—', 0,
            round(REV_C0, 1), '基准', '基准', '基准']
    for cc, v in enumerate(vals, 1):
        ws.cell(row=r, column=cc, value=v)
    r += 1
    ws.cell(row=r, column=1, value='合计')
    ws.cell(row=r, column=6, value=round(COST_TOTAL, 1))
    ws.cell(row=r, column=8, value=round(INC_MARGIN_TOTAL, 1))
    ws.cell(row=r, column=9, value=round(NET_TOTAL, 1))
    style_header(ws, r, len(headers))
    r += 1
    ws.cell(row=r, column=1, value=f'增量订单={INC_ORDERS:,.1f}；券成本¥{COST_TOTAL:,.0f}≤封顶¥{COUPON_BUDGET_CAP:,.0f}；'
                                   f'净贡献+¥{NET_TOTAL:,.0f}；券ROI={ROI:.1%}；'
                                   f'CVR最优={CVR_WINNER}({CELLS[CVR_WINNER]["cvr"]:.2f}%) vs 毛利最优={PROFIT_WINNER}(+¥{econ[PROFIT_WINNER]["net"]:,.0f})')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    autowidth(ws, [10, 10, 12, 10, 9, 12, 13, 13, 13, 14])
    wrap_all(ws, min_row=3)

    ws = wb.create_sheet('判定矩阵与边界护栏')
    rows = []
    for row in CONTRASTS:
        rows.append((row[0], row[1], f'{row[2]} vs {row[4]}', f'预期{row[5]}，MDE{row[6]}',
                     f'n={row[8]:,}', f'|z|≥{Z_A:.3f}（α\'={ALPHA_B}）', row[9]))
    write_table(ws, 'Sheet6-1 判定矩阵（Bonferroni m=5，α\'=0.01）',
                ['对照', '名称', '结构', '效应口径', '所需n/格', '显著性判据', '含义'], rows,
                [8, 20, 26, 22, 12, 22, 40])
    rows = [
        ('B-01', 'A3B2被支配单元格', '预期CVR与A3B1同为7.30%但券成本高¥19,088→净贡献低¥19,088',
         '验证「高门槛下面额无增量」；若实测A3B2显著>A3B1则交互方向与先验相反，须复核γ'),
        ('B-02', 'A1B1/A1B2补贴边界', 'CVR领先但净贡献为负（-15,084/-36,016）',
         '门槛低于购物车中位时券主要补贴存量订单；CVR口径与毛利口径背离的本题核心判例'),
        ('B-03', '交互符号翻转', '若实测γ≤0（高门槛下面额更重要）',
         'H-INT被证伪，全量决策回退主效应口径并按EXP-008重算增量毛利'),
        ('B-04', '对照漂移', 'C0实测CVR偏离6.40%±0.50pp',
         'G-04触发：暂停判定，排查分流污染/埋点/外部扰动'),
        ('B-05', '新奇效应', '首3天数据单独标记',
         '窗内外方向一致才采用全期判定；方向冲突延长观察至上限35天'),
        ('B-06', '券成本熔断', f'累计券核销成本>¥{COUPON_BUDGET_CAP:,.0f}',
         'G-05触发：提前收口，按已得数据判定（功效声明按实际n降级）'),
        ('B-07', '门槛低于购物车中位', 'A1=满¥199<合格会员购物车中位¥238（附件03口径）',
         'A1档天然高核销低增量，是补贴边界的预期表现而非数据异常'),
    ]
    write_table(ws, 'Sheet6-2 边界判例与护栏',
                ['编号', '判例', '触发/表现', '处置规则'], rows,
                [8, 22, 52, 58])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('准入口径', '合格会员=会员中心UV且等级≥V1且近90天有访问；基线合格占比80%、日均8,000'),
        ('分流口径', 'hash(member_id) mod 7 分桶，7路均分各1/7；同用户恒见同单元格；C0不发券'),
        ('主指标', '合格会员7日支付转化率CVR；业务主指标=每合格访客增量毛利贡献（EXP-008）'),
        ('样本量口径', '两比例检验单侧结构n/单元格；边际比较除以聚合数k；交互按4单元格方差和；取max'),
        ('多重比较', '计划性对照m=5→Bonferroni α\'=0.01；探索性15对单元格两两比较用BH-FDR q=0.05另报'),
        ('券成本口径', '券核销量×面额；领券未核销不计；封顶¥400,000触发熔断'),
        ('增量口径', '增量订单/收入=单元格-等流量对照基准；毛利率32%'),
        ('新奇效应', '首3天标记；判定用全期数据，窗内外方向须一致'),
        ('实验窗口', f'{fmt(EXP_START)}~{fmt(EXP_END)}={EXP_DAYS}天；时长夹取[14,35]'),
        ('设计边界', '本题为3×2析因+交互效应口径；不同于单变量AB（T3语境）与多版本择一比选（T4语境）'),
    ]
    write_table(ws, 'Sheet7 口径说明',
                ['口径项', '口径内容'], rows, [14, 130])
    save_wb(wb, os.path.join(DEL, '会员券门槛面额析因实验假设书.xlsx'))


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby微信小程序商城会员中心：会员券「门槛×面额」3×2全因子析因+对照C0=7单元格实验假设；主效应与交互效应分别陈述；Bonferroni m=5校正；券成本×核销×增量毛利平衡',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056375294480162 ability文本5个条目，去除旧后缀[5/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'baseline': {
            'window': f'{fmt(DATA_START)}~{fmt(DATA_END)}(28天)',
            'uv_total': UV_TOTAL, 'eligible_total': ELIGIBLE_TOTAL,
            'eligible_share': ELIGIBLE_SHARE, 'eligible_daily': ELIGIBLE_DAILY,
            'orders_total': ORDERS_TOTAL, 'p0': P0,
            'weeks': {w[0]: {'uv': w[2], 'eligible': w[3], 'orders': w[4],
                             'cvr': round(w[4] / w[3] * 100, 2)} for w in WEEKS},
            'device': {s[1]: {'eligible': s[2], 'orders': s[3],
                              'cvr': round(s[3] / s[2] * 100, 2)} for s in SEG_DEVICE},
            'tier': {s[1]: {'eligible': s[2], 'orders': s[3],
                            'cvr': round(s[3] / s[2] * 100, 2)} for s in SEG_TIER},
        },
        'factorial': {
            'design': '3×2全因子+对照=7单元格',
            'a_levels': [f'{a} {n}' for a, n in A_LEVELS],
            'b_levels': [f'{b} {n}' for b, n in B_LEVELS],
            'model': 'p_ij=T+a_i+b_j+γ_ij，T=7.90，a={A1:+0.60,A2:0,A3:-0.60}，b={B1:-0.30,B2:+0.30}，γ行列和=0',
            'cells': {k: v['cvr'] for k, v in CELLS.items()},
            'marginal_a': MARG_A, 'marginal_b': MARG_B,
            'pooled_treated': POOLED, 'gamma_pp': GAMMA,
            'usage_prior': USAGE, 'aov_prior': {**AOV, 'C0': AOV_C0},
        },
        'stats_params': {
            'alpha': ALPHA, 'power': POWER, 'm_contrasts': M,
            'alpha_bonferroni': ALPHA_B, 'z_alpha_half': round(Z_A, 4),
            'z_beta': round(Z_B, 4), 'S2': round(S2, 4),
            'mde_pp': MDE, 'predicted_pp': PRED,
        },
        'sample_size': {
            'per_contrast_n_cell': {k: v for k, v in N_REQ.items()},
            'binding': BINDING, 'n_cell': N_CELL,
            'total_required': TOTAL_REQ, 'days_req': DAYS_REQ,
            'days_final': DAYS_FINAL, 'window': f'{fmt(EXP_START)}~{fmt(EXP_END)}',
            'n_realized_per_cell': N_REALIZED,
            'formulas': {
                'T1': 'n=S²[p_t(1-p_t)/6+p0(1-p0)]/d²',
                'T2/T3': 'n=S²[p1(1-p1)+p2(1-p2)]/(2·d²)',
                'T4': 'n=S²[p1(1-p1)+p2(1-p2)]/(3·d²)',
                'T5': 'n=S²·Σ₄p_i(1-p_i)/d²',
            },
        },
        'economics': {
            'n_cell_realized': N_REALIZED, 'orders_c0': round(ORDERS_C0, 1),
            'rev_c0': round(REV_C0, 1), 'margin_rate': MARGIN_RATE,
            'cells': {k: {kk: round(vv, 2) for kk, vv in v.items()} for k, v in econ.items()},
            'cost_total': round(COST_TOTAL, 1), 'budget_cap': COUPON_BUDGET_CAP,
            'inc_margin_total': round(INC_MARGIN_TOTAL, 1),
            'net_total': round(NET_TOTAL, 1), 'inc_orders': round(INC_ORDERS, 1),
            'roi': round(ROI, 4),
            'cvr_winner': {'cell': CVR_WINNER, 'cvr': CELLS[CVR_WINNER]['cvr']},
            'profit_winner': {'cell': PROFIT_WINNER, 'net': round(econ[PROFIT_WINNER]['net'], 1),
                              'net_per_uv': round(econ[PROFIT_WINNER]['net_per_uv'], 2)},
            'negative_cells': {k: round(v['net'], 1) for k, v in econ.items() if v['net'] < 0},
        },
        'equations': {
            'baseline': f'p0={ORDERS_TOTAL:,}/{ELIGIBLE_TOTAL:,}={P0 * 100:.2f}%；eligible/day={ELIGIBLE_DAILY:,.0f}=224,000×80%÷28',
            'cells': '7=6处理(3×2)+C0；marginals A1=8.50/A2=7.90/A3=7.30，B1=7.60/B2=8.20；γ=+1.20pp',
            'n': f'n_cell=max(8,330;24,418;24,418;16,279;23,587)=24,418（T2/T3绑定）；total=170,926',
            'days': f'days=⌈170,926÷8,000⌉=22∈[14,35]；realized=⌊176,000÷7⌋=25,142≥24,418',
            'econ': f'cost=¥316,321.6≤400,000；inc_margin=¥540,235.0；net=+¥223,913.6；ROI=70.8%；'
                    f'CVR胜者A1B2(9.10%)≠毛利胜者A3B1(+¥109,315.4)',
        },
        'boundary_cases': [
            'A3B2与A3B1预期CVR同为7.30%但券成本高¥19,087.8→被支配单元格（高门槛稀释面额）',
            'A1B1净贡献-¥15,084.2、A1B2净贡献-¥36,016.4（门槛低于购物车中位¥238→补贴存量订单）',
            'γ≤0则交互假设被证伪（方向性检验）',
            'Bonferroni α\'=0.01：任一|z|<2.5758不得宣称显著',
            'C0漂移±0.50pp触发G-04排查；券成本>¥400,000触发G-05熔断',
            '首3天新奇效应窗；窗内外方向冲突延长至≤35天',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 基线勾稽
    assert UV_TOTAL == 280000 and ELIGIBLE_TOTAL == 224000 and ORDERS_TOTAL == 14336
    assert abs(P0 - 0.064) < 1e-9 and ELIGIBLE_DAILY == 8000 and abs(ELIGIBLE_SHARE - 0.8) < 1e-9
    assert sum(s[2] for s in SEG_DEVICE) == ELIGIBLE_TOTAL
    assert sum(s[3] for s in SEG_DEVICE) == ORDERS_TOTAL
    assert sum(s[2] for s in SEG_TIER) == ELIGIBLE_TOTAL
    assert sum(s[3] for s in SEG_TIER) == ORDERS_TOTAL
    # 析因结构
    assert len(CELLS) == 7 and 'C0' in CELLS
    assert abs(sum(A_EFF.values())) < 1e-9 and abs(sum(B_EFF.values())) < 1e-9
    for a, _ in A_LEVELS:
        assert abs(sum(G_EFF[(a, b)] for b, _ in B_LEVELS)) < 1e-9
    for b, _ in B_LEVELS:
        assert abs(sum(G_EFF[(a, b)] for a, _ in A_LEVELS)) < 1e-9
    assert CELLS['A1B1']['cvr'] == 7.90 and CELLS['A1B2']['cvr'] == 9.10
    assert CELLS['A2B1']['cvr'] == 7.60 and CELLS['A2B2']['cvr'] == 8.20
    assert CELLS['A3B1']['cvr'] == 7.30 and CELLS['A3B2']['cvr'] == 7.30
    assert MARG_A == {'A1': 8.50, 'A2': 7.90, 'A3': 7.30}
    assert MARG_B == {'B1': 7.60, 'B2': 8.20}
    assert POOLED == 7.90 and GAMMA == 1.20
    # 样本量
    assert N_REQ['T1'] == 8330, N_REQ['T1']
    assert N_REQ['T2'] == N_REQ['T3'] == 24418, N_REQ
    assert N_REQ['T4'] == 16279, N_REQ['T4']
    assert N_REQ['T5'] == 23587, N_REQ['T5']
    assert N_CELL == 24418 and TOTAL_REQ == 170926
    assert DAYS_REQ == 22 and DAYS_FINAL == 22 and DUR_MIN <= DAYS_FINAL <= DUR_MAX
    assert N_REALIZED == 25142 and N_REALIZED >= N_CELL
    # 预测效应≥MDE（功效可达）
    for t in N_REQ:
        assert PRED[t] >= MDE[t], (t, PRED[t], MDE[t])
    # 经济账
    assert abs(COST_TOTAL - 316321.6) < 1.0, COST_TOTAL
    assert COST_TOTAL <= COUPON_BUDGET_CAP
    assert abs(NET_TOTAL - 223913.6) < 1.0, NET_TOTAL
    assert PROFIT_WINNER == 'A3B1' and CVR_WINNER == 'A1B2'
    assert econ['A1B1']['net'] < 0 and econ['A1B2']['net'] < 0
    assert abs(econ['A3B1']['net'] - 109315.4) < 0.5
    assert abs(econ['A3B2']['cost'] - econ['A3B1']['cost'] - 19087.8) < 1.0
    print('validate OK: 7单元格(3×2+C0) n_cell=24,418 total=170,926 days=22 '
          f'cost=¥{COST_TOTAL:,.0f} net=+¥{NET_TOTAL:,.0f} 毛利胜者A3B1/CVR胜者A1B2')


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
