#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037451486891830 计算客户回收周期（P2 meta_hit=false）
# 场景：棉朵BloomBaby 国内+跨境 8 大付费广告拉新渠道 CAC 精确回收周期与现金流错配测算。
# 时间锚点：2025-11-26（复盘 2024-11 拉新队列 M0~M12 实际回收轨迹，统一折算 CNY）。
# 与 T8（付费母婴黑卡会员 & 纸尿裤周期购补贴方案回收期与羊毛党退订压力测试）强制差异化。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import math
import os
import sys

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

TID = '7709037451486891830'
ANCHOR_DATE = '2025-11-26'
COHORT_START = '2024-11'
MONTHS = [
    '2024-11', '2024-12', '2025-01', '2025-02', '2025-03', '2025-04',
    '2025-05', '2025-06', '2025-07', '2025-08', '2025-09', '2025-10', '2025-11',
]
M_LABELS = [f'M{i}' for i in range(13)]

ANNUAL_FIN_RATE = 0.08
MONTHLY_FIN_RATE = ANNUAL_FIN_RATE / 12.0

FX_RATES = {'CNY': 1.00, 'USD': 7.10, 'EUR': 7.80}

# ============================================================
# 原始输入：8大付费广告拉新渠道（2024-11队列，M0~M12共13个自然月）
# 全部衍生指标（CAC、CM2、插值回收期、现金流轨迹、峰值、临界改善幅度）均由脚本复算。
# ============================================================
CHANNELS = [
    dict(
        code='CH01', name='千川信息流', domain='国内', platform='抖音旗舰店', currency='CNY',
        hero_sku='纸尿裤NB-DB01/湿巾FW-80',
        new_cust=3200,
        media_spend_orig=518400.00,       # 162/客
        voucher_orig=64000.00,            # 20/客 新客立减券
        sample_cost_orig=32000.00,        # 10/客 首单体验装 -> 合计补贴96000(30/客), CAC=192
        brand_excl=85000.00, recall_excl=42000.00, fixed_staff_excl=38000.00,
        d_rec=14, d_inv=15,
        curr_month_budget_cny=320000.00,
        # 目标：CAC=192；权责≈3.9月，现金流受T+14与退货损拉长至≈5.0月（黄灯警戒调优）
        m_params=dict(
            m0_active=3200, m0_ord=3360, m0_rev=232.0, m0_cogs=88.0, m0_comm_r=0.055, m0_ful=47.0,
            active_rates=[1.0, 0.28, 0.26, 0.24, 0.22, 0.21, 0.20, 0.19, 0.18, 0.17, 0.165, 0.16, 0.155],
            ord_per_active=1.10, aov=248.0, cogs_r=0.39, comm_r=0.055, ful_per_ord=34.0,
        ),
        ret_note='直播短视频冲动首单，M0退货损较高(11.5%)；复购集中在纸尿裤湿巾',
    ),
    dict(
        code='CH02', name='小红书聚光', domain='国内', platform='天猫/小程序', currency='CNY',
        hero_sku='婴儿车BB-1000/安全座椅CS-200',
        new_cust=1000,
        media_spend_orig=295000.00,       # 295/客
        voucher_orig=30000.00,            # 30/客
        sample_cost_orig=15000.00,        # 15/客 -> 合计补贴45000(45/客), CAC=340
        brand_excl=110000.00, recall_excl=18000.00, fixed_staff_excl=45000.00,
        d_rec=14, d_inv=15,
        curr_month_budget_cny=180000.00,
        m_params=dict(
            m0_active=1000, m0_ord=1020, m0_rev=495.0, m0_cogs=238.0, m0_comm_r=0.050, m0_ful=65.0,
            active_rates=[1.0, 0.17, 0.16, 0.15, 0.145, 0.14, 0.135, 0.13, 0.125, 0.12, 0.115, 0.11, 0.105],
            ord_per_active=1.04, aov=290.0, cogs_r=0.40, comm_r=0.050, ful_per_ord=30.0,
        ),
        ret_note='种草转化大件首单，客单高但大件周期内复购偏低，回本周期超10个月',
    ),
    dict(
        code='CH03', name='微信朋友圈', domain='国内', platform='品牌小程序', currency='CNY',
        hero_sku='纸尿裤NB-DB01/护臀膏CM-50',
        new_cust=1800,
        media_spend_orig=216000.00,       # 120/客
        voucher_orig=32400.00,            # 18/客
        sample_cost_orig=12600.00,        # 7/客 -> 合计补贴45000(25/客), CAC=145
        brand_excl=32000.00, recall_excl=29000.00, fixed_staff_excl=28000.00,
        d_rec=7, d_inv=15,
        curr_month_budget_cny=210000.00,
        m_params=dict(
            m0_active=1800, m0_ord=1872, m0_rev=172.0, m0_cogs=70.0, m0_comm_r=0.015, m0_ful=26.0,
            active_rates=[1.0, 0.28, 0.26, 0.24, 0.22, 0.21, 0.20, 0.19, 0.18, 0.175, 0.17, 0.165, 0.16],
            ord_per_active=1.05, aov=205.0, cogs_r=0.40, comm_r=0.015, ful_per_ord=24.0,
        ),
        ret_note='私域小程序裂变承接，微信支付费率低(1.5%)且T+7快速回款，复购粘性强',
    ),
    dict(
        code='CH04', name='阿里直通车', domain='国内', platform='天猫旗舰店', currency='CNY',
        hero_sku='纸尿裤NB-DB01/奶瓶BF-150',
        new_cust=2400,
        media_spend_orig=345600.00,       # 144/客
        voucher_orig=43200.00,            # 18/客
        sample_cost_orig=14400.00,        # 6/客 -> 合计补贴57600(24/客), CAC=168
        brand_excl=60000.00, recall_excl=35000.00, fixed_staff_excl=36000.00,
        d_rec=7, d_inv=15,
        curr_month_budget_cny=280000.00,
        m_params=dict(
            m0_active=2400, m0_ord=2496, m0_rev=202.0, m0_cogs=80.0, m0_comm_r=0.050, m0_ful=28.0,
            active_rates=[1.0, 0.27, 0.25, 0.23, 0.22, 0.21, 0.20, 0.19, 0.18, 0.175, 0.17, 0.165, 0.16],
            ord_per_active=1.06, aov=225.0, cogs_r=0.39, comm_r=0.050, ful_per_ord=26.0,
        ),
        ret_note='搜索主动需求承接，退货率低(3.8%)且确认收货回款快，现金效率高',
    ),
    dict(
        code='CH05', name='Amazon SP', domain='跨境', platform='Amazon US', currency='USD',
        hero_sku='防胀气奶瓶BF-150/湿巾FW-80',
        new_cust=1600,
        media_spend_orig=48000.00,        # $30.00/客
        voucher_orig=4800.00,             # $3.00/客
        sample_cost_orig=2400.00,         # $1.50/客 -> $34.50/客 * 7.10 = 244.95 CNY
        brand_excl=9800.00, recall_excl=3600.00, fixed_staff_excl=6200.00,
        d_rec=14, d_inv=60,
        curr_month_budget_cny=260000.00,
        m_params=dict(
            m0_active=1600, m0_ord=1648, m0_rev=50.5, m0_cogs=16.5, m0_comm_r=0.150, m0_ful=12.0,
            active_rates=[1.0, 0.27, 0.25, 0.23, 0.215, 0.205, 0.195, 0.185, 0.175, 0.165, 0.16, 0.155, 0.15],
            ord_per_active=1.07, aov=58.0, cogs_r=0.315, comm_r=0.150, ful_per_ord=11.5,
        ),
        ret_note='FBA佣金+尾程占比高，叠加60天海运及FBA安全库存占资与T+14回款，账面看似4月回本实则现金流破6月红线',
    ),
    dict(
        code='CH06', name='Meta Ads', domain='跨境', platform='Shopify独立站US', currency='USD',
        hero_sku='纸尿裤NB-DB01/洗护BS-300',
        new_cust=1400,
        media_spend_orig=40600.00,        # $29.00/客
        voucher_orig=3920.00,             # $2.80/客
        sample_cost_orig=1680.00,         # $1.20/客 -> $33.00/客 * 7.10 = 234.30 CNY
        brand_excl=11200.00, recall_excl=2800.00, fixed_staff_excl=5500.00,
        d_rec=7, d_inv=45,
        curr_month_budget_cny=195000.00,
        m_params=dict(
            m0_active=1400, m0_ord=1442, m0_rev=48.8, m0_cogs=16.5, m0_comm_r=0.040, m0_ful=14.3,
            active_rates=[1.0, 0.255, 0.235, 0.215, 0.20, 0.19, 0.18, 0.17, 0.16, 0.155, 0.15, 0.145, 0.14],
            ord_per_active=1.05, aov=52.0, cogs_r=0.335, comm_r=0.040, ful_per_ord=13.5,
        ),
        ret_note='独立站支付费率低(4%)且Stripe T+7回款，但45天美西海外仓海运备货仍将回收期由约4月拉长至5.6月',
    ),
    dict(
        code='CH07', name='TikTok Ads', domain='跨境', platform='TikTok Shop US', currency='USD',
        hero_sku='湿巾FW-80/早教积木TK-100',
        new_cust=1500,
        media_spend_orig=47250.00,        # $31.50/客
        voucher_orig=5250.00,             # $3.50/客
        sample_cost_orig=2250.00,         # $1.50/客 -> $36.50/客 * 7.10 = 259.15 CNY
        brand_excl=8400.00, recall_excl=3100.00, fixed_staff_excl=5100.00,
        d_rec=21, d_inv=60,
        curr_month_budget_cny=215000.00,
        m_params=dict(
            m0_active=1500, m0_ord=1560, m0_rev=51.5, m0_cogs=17.2, m0_comm_r=0.085, m0_ful=13.8,
            active_rates=[1.0, 0.27, 0.25, 0.23, 0.215, 0.205, 0.195, 0.185, 0.175, 0.165, 0.16, 0.155, 0.15],
            ord_per_active=1.07, aov=56.8, cogs_r=0.325, comm_r=0.085, ful_per_ord=12.8,
        ),
        ret_note='TTS US达人爆品冲动购，T+21滚动风控账期与60天海运备货叠加退货损，现金流回收期拉长至6.7月',
    ),
    dict(
        code='CH08', name='Google Shopping', domain='跨境', platform='Shopify独立站EU/DE', currency='EUR',
        hero_sku='安全提篮MB-300/床品套BS-4',
        new_cust=800,
        media_spend_orig=36800.00,        # €46.00/客
        voucher_orig=3600.00,             # €4.50/客
        sample_cost_orig=1600.00,         # €2.00/客 -> €52.50/客 * 7.80 = 409.50 CNY
        brand_excl=7200.00, recall_excl=2100.00, fixed_staff_excl=4800.00,
        d_rec=30, d_inv=60,
        curr_month_budget_cny=140000.00,
        m_params=dict(
            m0_active=800, m0_ord=824, m0_rev=73.0, m0_cogs=27.5, m0_comm_r=0.045, m0_ful=22.0,
            active_rates=[1.0, 0.15, 0.14, 0.13, 0.125, 0.12, 0.115, 0.11, 0.105, 0.10, 0.095, 0.09, 0.085],
            ord_per_active=1.04, aov=55.0, cogs_r=0.365, comm_r=0.045, ful_per_ord=14.0,
        ),
        ret_note='欧洲站高CPC获客+高退货履约损+SEPA T+30结算+60天备货占资，M12仍未回本，严禁外推猜测',
    ),
]


def build_monthly_series(ch):
    """由通道原始参数生成确定性的 M0~M12 月度原币明细（13行）。"""
    p = ch['m_params']
    n0 = ch['new_cust']
    rows = []
    for t in range(13):
        if t == 0:
            active = p['m0_active']
            orders = p['m0_ord']
            rev = round(n0 * p['m0_rev'], 2)
            cogs = round(n0 * p['m0_cogs'], 2)
            comm = round(rev * p['m0_comm_r'], 2)
            ful = round(n0 * p['m0_ful'], 2)
            note = '拉新首月(M0)，净营收不含已计入CAC的首单引流补贴'
        else:
            rate = p['active_rates'][t]
            active = int(round(n0 * rate))
            orders = int(round(active * p['ord_per_active']))
            rev = round(orders * p['aov'], 2)
            cogs = round(rev * p['cogs_r'], 2)
            comm = round(rev * p['comm_r'], 2)
            ful = round(orders * p['ful_per_ord'], 2)
            note = f'M{t}留存复购(活跃率{active/n0*100:.1f}%)'
        rows.append(dict(
            t=t, label=M_LABELS[t], month=MONTHS[t],
            active=active, orders=orders,
            rev_orig=rev, cogs_orig=cogs, comm_orig=comm, ful_orig=ful,
            note=note,
        ))
    return rows


def simulate_channel(ch, m_rows, cac_override=None, m2_scale=1.0):
    """从原始月度数据严格按 PBK-01~07 复算单客权责轨迹、现金流轨迹、双轨回收期与占资峰值。"""
    fx = FX_RATES[ch['currency']]
    n0 = ch['new_cust']
    subsidy_orig = ch['voucher_orig'] + ch['sample_cost_orig']
    total_cac_orig = ch['media_spend_orig'] + subsidy_orig
    total_cac_cny = total_cac_orig * fx
    cac = (total_cac_cny / n0) if cac_override is None else cac_override

    # 复制并按需缩放 M2 复购（用于 PBK-07 M2 复购临界测算）
    rows = []
    for r in m_rows:
        s = m2_scale if r['t'] == 2 else 1.0
        rev_cny = r['rev_orig'] * s * fx
        cogs_cny = r['cogs_orig'] * s * fx
        comm_cny = r['comm_orig'] * s * fx
        ful_cny = r['ful_orig'] * s * fx
        cm2_total_cny = rev_cny - cogs_cny - comm_cny - ful_cny
        cm2_unit = cm2_total_cny / n0
        netrec_unit = (rev_cny - comm_cny - ful_cny) / n0
        cogs_unit = cogs_cny / n0
        rows.append(dict(
            t=r['t'], label=r['label'], month=r['month'],
            active=int(round(r['active'] * s)) if r['t'] == 2 else r['active'],
            orders=int(round(r['orders'] * s)) if r['t'] == 2 else r['orders'],
            rev_cny=rev_cny, cogs_cny=cogs_cny, comm_cny=comm_cny, ful_cny=ful_cny,
            cm2_total_cny=cm2_total_cny, cm2_unit=cm2_unit,
            netrec_unit=netrec_unit, cogs_unit=cogs_unit,
        ))

    # 1. 权责累计轨迹 & 线性插值回收期 (PBK-02 / PBK-03)
    cum_cm2 = 0.0
    acc_cross_k = None
    acc_payback_raw = None
    for r in rows:
        prev_cum = cum_cm2
        cum_cm2 += r['cm2_unit']
        r['cum_cm2_unit'] = cum_cm2
        r['acc_rate'] = cum_cm2 / cac if cac > 0 else 0.0
        if acc_cross_k is None and cum_cm2 >= cac:
            acc_cross_k = r['t']
            if r['t'] == 0:
                acc_payback_raw = 0.0
            else:
                acc_payback_raw = (r['t'] - 1) + (cac - prev_cum) / r['cm2_unit']

    acc_payback_disp = f'{acc_payback_raw:.1f}' if acc_payback_raw is not None else '>12月未回本'
    acc_m12_rate = rows[-1]['cum_cm2_unit'] / cac
    acc_m12_gap = max(0.0, cac - rows[-1]['cum_cm2_unit'])

    # 2. 资金流真实轨迹 & 线性插值回收期 (PBK-04)
    l_rec = ch['d_rec'] / 30.0
    k_r = int(math.floor(l_rec))
    f_r = l_rec - k_r

    l_inv = ch['d_inv'] / 30.0
    k_i = int(math.floor(l_inv))
    f_i = l_inv - k_i

    def get_netrec(idx):
        return rows[idx]['netrec_unit'] if 0 <= idx <= 12 else 0.0

    def get_cogs(idx):
        if idx < 0:
            return 0.0
        return rows[idx]['cogs_unit'] if idx <= 12 else rows[12]['cogs_unit']

    cum_cash = 0.0
    total_interest = 0.0
    cash_cross_k = None
    cash_payback_raw = None
    peak_trough = 0.0
    peak_month = 'M0'

    for t in range(13):
        r = rows[t]
        cash_in = (1.0 - f_r) * get_netrec(t - k_r) + f_r * get_netrec(t - k_r - 1)
        if t == 0:
            cash_out_cogs = sum(get_cogs(j) for j in range(k_i + 1)) + f_i * get_cogs(k_i + 1)
        else:
            cash_out_cogs = (1.0 - f_i) * get_cogs(t + k_i) + f_i * get_cogs(t + k_i + 1)
        cac_out = cac if t == 0 else 0.0
        prev_cash = cum_cash
        pre_int = prev_cash + cash_in - cash_out_cogs - cac_out
        interest = (-pre_int * MONTHLY_FIN_RATE) if pre_int < 0 else 0.0
        cum_cash = pre_int - interest

        r['cash_in'] = cash_in
        r['cash_out_cogs'] = cash_out_cogs
        r['cac_out'] = cac_out
        r['pre_int_cash'] = pre_int
        r['interest'] = interest
        r['cum_cash'] = cum_cash
        r['cash_rate'] = (cac + cum_cash) / cac if cac > 0 else 0.0

        if cum_cash < peak_trough:
            peak_trough = cum_cash
            peak_month = r['label']

        if cash_cross_k is None and cum_cash >= 0.0:
            cash_cross_k = t
            if t == 0:
                cash_payback_raw = 0.0
            else:
                delta = cum_cash - prev_cash
                cash_payback_raw = (t - 1) + (-prev_cash) / delta

        if cash_cross_k is None:
            total_interest += interest

    cash_payback_disp = f'{cash_payback_raw:.1f}' if cash_payback_raw is not None else '>12月未回本'
    cash_m12_rate = (cac + rows[-1]['cum_cash']) / cac
    cash_m12_gap = max(0.0, -rows[-1]['cum_cash'])

    return dict(
        cac=round(cac, 2),
        total_cac_cny=round(total_cac_cny, 2),
        media_cny=round(ch['media_spend_orig'] * fx, 2),
        subsidy_cny=round(subsidy_orig * fx, 2),
        m0_cm2=round(rows[0]['cm2_unit'], 2),
        m12_cum_cm2=round(rows[-1]['cum_cm2_unit'], 2),
        acc_cross_k=acc_cross_k,
        acc_payback=round(acc_payback_raw, 1) if acc_payback_raw is not None else None,
        acc_payback_raw=acc_payback_raw,
        acc_payback_disp=acc_payback_disp,
        acc_m12_rate=round(acc_m12_rate * 100, 1),
        acc_m12_gap=round(acc_m12_gap, 2),
        cash_cross_k=cash_cross_k,
        cash_payback=round(cash_payback_raw, 1) if cash_payback_raw is not None else None,
        cash_payback_raw=cash_payback_raw,
        cash_payback_disp=cash_payback_disp,
        cash_m12_rate=round(cash_m12_rate * 100, 1),
        cash_m12_gap=round(cash_m12_gap, 2),
        cum_cash_m12=round(rows[-1]['cum_cash'], 2),
        peak_trough=round(peak_trough, 2),
        peak_month=peak_month,
        peak_cac_mult=round(abs(peak_trough) / cac, 2),
        interest_pre_payback=round(total_interest, 2),
        rows=rows,
    )


def classify_channel(res):
    """PBK-05 错配识别 + PBK-06 渠道健康分级与预算动作。"""
    cp = res['cash_payback']
    ap = res['acc_payback']
    stretch = round(cp - ap, 1) if (cp is not None and ap is not None) else None

    if cp is None:
        health = '红灯关停'
        action = '立即关停止损（冻结新投放额度，清仓止损）'
    elif cp <= 4.5:
        health = '绿灯放量'
        action = '放量增投（优先承接红灯释放预算额度）'
    elif cp <= 6.0:
        health = '黄灯警戒调优'
        action = '控量稳投+专项调优（压降CAC或提M2复购冲刺≤4.5月绿灯线）'
    else:
        health = '红灯限投'
        action = '大幅限投缩量（先压降CAC/缩短占资至≤6.0月红线再恢复）'

    if ap is not None and ap <= 4.5 and (cp is None or cp > 6.0):
        mismatch = '假绿真红高危错配'
    elif ap is not None and ap <= 4.5 and cp is not None and cp >= 4.8:
        mismatch = '账面绿转现金流黄灯/长滞错配'
    elif cp is None and ap is None:
        mismatch = '双口径>12月未回本'
    elif stretch is not None and stretch >= 1.0:
        mismatch = '长尾占资进一步拖长'
    else:
        mismatch = '口径基本一致'

    return dict(stretch=stretch, health=health, action=action, mismatch=mismatch)


def solve_critical_levers(ch, m_rows, base_res, health):
    """PBK-07：求解红灯回到 6.0 月红线、黄灯冲刺 4.5 月绿灯线的 CAC 压降与 M2 复购提升临界幅度。"""
    if health == '绿灯放量':
        return None

    target_m = 6.0 if health.startswith('红灯') else 4.5
    orig_cac = base_res['cac']

    def eval_at_target(res_sim):
        """判断在 target_m 处累计现金流盈余（>=0 即达标）。"""
        if target_m == 6.0:
            return res_sim['rows'][6]['cum_cash']
        # target_m == 4.5: 插值点在 M4 与 M5 中点
        return 0.5 * (res_sim['rows'][4]['cum_cash'] + res_sim['rows'][5]['cum_cash'])

    # 1. 二分求临界 CAC
    lo, hi = 1.0, orig_cac
    for _ in range(60):
        mid = (lo + hi) / 2.0
        val = eval_at_target(simulate_channel(ch, m_rows, cac_override=mid))
        if val >= 0:
            lo = mid
        else:
            hi = mid
    crit_cac = round(lo, 2)
    cac_cut_amt = round(orig_cac - crit_cac, 2)
    cac_cut_pct = round(cac_cut_amt / orig_cac * 100, 1)

    # 2. 二分求临界 M2 复购倍数 m_scale（保持 CAC 与 M2 利润率结构不变）
    m2_base_rate = m_rows[2]['active'] / ch['new_cust']
    m2_base_cm2_unit = base_res['rows'][2]['cm2_unit']
    lo_s, hi_s = 1.0, 20.0
    for _ in range(60):
        mid_s = (lo_s + hi_s) / 2.0
        val = eval_at_target(simulate_channel(ch, m_rows, m2_scale=mid_s))
        if val >= 0:
            hi_s = mid_s
        else:
            lo_s = mid_s
    req_scale = hi_s
    req_m2_rate = m2_base_rate * req_scale
    req_m2_pp = (req_m2_rate - m2_base_rate) * 100.0
    req_m2_cm2_add = m2_base_cm2_unit * (req_scale - 1.0)
    reachable = req_m2_rate <= 1.0

    return dict(
        target_line=f'{target_m:.1f}月' + ('红线' if target_m == 6.0 else '绿灯线'),
        crit_cac=crit_cac,
        cac_cut_amt=cac_cut_amt,
        cac_cut_pct=cac_cut_pct,
        m2_base_rate_pct=round(m2_base_rate * 100, 1),
        req_m2_rate_pct=round(req_m2_rate * 100, 1),
        req_m2_pp=round(req_m2_pp, 1),
        req_m2_cm2_add=round(req_m2_cm2_add, 2),
        m2_reachable=reachable,
        m2_note=(
            f"M2复购率由{m2_base_rate*100:.1f}%升至{req_m2_rate*100:.1f}%(+{req_m2_pp:.1f}pp，单客M2增利+{req_m2_cm2_add:.2f}元)"
            if reachable else
            f"物理不可达（需M2复购率升至{req_m2_rate*100:.1f}%>100%，单客M2需增利+{req_m2_cm2_add:.2f}元，必须压降CAC或关停）"
        ),
    )


# 预先构建全部通道数据与结果
CHANNEL_DATA = {}
for ch in CHANNELS:
    m_rows = build_monthly_series(ch)
    res = simulate_channel(ch, m_rows)
    cls = classify_channel(res)
    lev = solve_critical_levers(ch, m_rows, res, cls['health'])
    CHANNEL_DATA[ch['code']] = dict(ch=ch, m_rows=m_rows, res=res, cls=cls, lev=lev)


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 拉新投放与CAC归集表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    att1_rows = []
    excl_rows = []
    for ch in CHANNELS:
        sub_orig = ch['voucher_orig'] + ch['sample_cost_orig']
        att1_rows.append([
            ch['code'], ch['name'], ch['domain'], ch['platform'], ch['currency'],
            round(ch['media_spend_orig'], 2), round(sub_orig, 2),
            ch['new_cust'], ch['hero_sku'], ch['ret_note'],
        ])
        excl_rows.append([
            ch['code'], ch['name'], ch['currency'],
            round(ch['brand_excl'], 2), round(ch['recall_excl'], 2),
            round(ch['fixed_staff_excl'], 2),
            round(ch['brand_excl'] + ch['recall_excl'] + ch['fixed_staff_excl'], 2),
            '严禁计入新客CAC（隔离品牌品宣/老客复购/固定底薪）',
        ])
    write_table(
        wb, '拉新投放明细',
        f'2024-11 拉新队列 8 大付费广告渠道投放与新客输入（原币，锚点 {ANCHOR_DATE}）',
        ['渠道编码', '渠道名称', '业务域', '落地店铺/平台', '结算币种',
         '媒介投放费_原币', '首单引流补贴_原币', '首月新客数_人', '主推引流品类', '渠道特征说明'],
        att1_rows, [10, 16, 8, 20, 10, 16, 16, 14, 24, 48],
    )
    write_table(
        wb, '非拉新剔除费用明细',
        '2024-11 同月发生但严禁计入新客 CAC 的费用隔离清单（原币）',
        ['渠道编码', '渠道名称', '结算币种', '品牌品宣曝光费_原币', '老客复购召回费_原币',
         '运营固定底薪及固定月费_原币', '非CAC剔除项合计_原币', '口径处理原则'],
        excl_rows, [10, 16, 10, 20, 20, 24, 20, 42],
    )
    write_table(
        wb, '口径说明', 'CAC 归集边界与字段口径（PBK-01）',
        ['口径项', '定义与执行规则'], [
            ['CAC归集范围', '仅归集 2024-11 新客拉新发生的「媒介投放费」与「首单引流补贴（新客券+体验装）」，按附件03基准汇率折算CNY后除以首月新客数。'],
            ['剔除项隔离', '品牌品宣费、老客召回广告费、运营固定底薪及固定服务年费单列于《非拉新剔除费用明细》，严禁混入单客CAC。'],
            ['防重复扣减', '首单引流补贴已全额计入CAC，故附件02中M0净销售收入为按常规折后成交价确认，M0 CM2不得再次扣减首单引流补贴。'],
            ['补贴明细溯源', '首单引流补贴拆分明细（新客立减券+首单体验装）见附件04《首单引流补贴拆分明细》，与本表完全钩稽。'],
        ], [20, 96],
    )
    wb.save(os.path.join(ATT, '附件01_拉新投放与CAC归集表.xlsx'))

    # ---------- 附件02 队列M0至M12月度消费与贡献明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_table = []
    for ch in CHANNELS:
        for r in CHANNEL_DATA[ch['code']]['m_rows']:
            m_table.append([
                ch['code'], ch['name'], r['t'], r['label'], r['month'], ch['currency'],
                r['active'], r['orders'], r['rev_orig'], r['cogs_orig'],
                r['comm_orig'], r['ful_orig'], r['note'],
            ])
    write_table(
        wb, '队列月度经营明细',
        f'2024-11 拉新队列 M0~M12 月度消费与成本明细（8渠道×13月=104行，原币，截至 {ANCHOR_DATE} 锁账）',
        ['渠道编码', '渠道名称', '队列月序号', '队列月标签', '自然月', '结算币种',
         '当月活跃消费人数', '当月有效订单数', '当月净销售收入_原币', '当月商品COGS_原币',
         '当月平台佣金及支付费_原币', '当月履约及退货损_原币', '数据备注'],
        m_table, [10, 14, 10, 10, 10, 10, 16, 14, 18, 18, 22, 20, 40],
    )
    aux_rows = []
    for ch in CHANNELS:
        p = ch['m_params']
        mr = CHANNEL_DATA[ch['code']]['m_rows']
        aux_rows.append([
            ch['code'], ch['name'], ch['hero_sku'],
            f"{p['m0_comm_r']*100:.1f}%", f"{p['cogs_r']*100:.1f}%",
            f"{mr[1]['active']/ch['new_cust']*100:.1f}%", f"{mr[12]['active']/ch['new_cust']*100:.1f}%",
            ch['ret_note'],
        ])
    write_table(
        wb, '渠道留存与成本结构说明', '8 渠道复购率与成本结构参考',
        ['渠道编码', '渠道名称', '主推引流品类', '平台佣金支付率', '复购期COGS率',
         'M1活跃留存率', 'M12活跃留存率', '渠道留存与退货特征'],
        aux_rows, [10, 14, 24, 14, 14, 14, 14, 52],
    )
    write_table(
        wb, '口径说明', '队列月度贡献计算口径（PBK-02）',
        ['口径项', '定义与执行规则'], [
            ['观察窗口', '2024-11 首购队列（M0）截至 2025-11-26 已完整追踪 M0~M12 共 13 个观察月，M12 为 2025-11 截至26日锁账实绩。'],
            ['净销售收入', '已剔除常规满减及退款退货、并剔除欧洲/北美VAT或销售税后的实收净营收（不含已计入CAC的首单拉新补贴）。'],
            ['商品COGS', '含产品采购成本及跨境头程运费与清关关税（与品牌跨境UE v2.0口径一致）。'],
            ['CM2计算公式', '当月队列CM2 = 当月净销售收入 - 当月商品COGS - 当月平台佣金及支付费 - 当月履约及退货损（先原币汇总或折CNY后相减一致）。'],
            ['单客贡献分母', '单客月度贡献 CM2_t 恒定除以 M0「首月新客数」，严禁除以当月活跃消费人数（否则会导致留存人数下降时虚增单客回收）。'],
        ], [20, 96],
    )
    wb.save(os.path.join(ATT, '附件02_队列M0至M12月度消费与贡献明细.xlsx'))

    # ---------- 附件03 渠道账期备货与汇率参数 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(
        wb, '汇率与资金参数',
        '统一基准汇率表与年化资金成本率（PBK-04权威参数）',
        ['参数类别', '币种/指标', '权威取值', '适用规则说明'], [
            ['基准汇率', 'CNY / CNY', 1.00, '国内渠道本位币，不折算'],
            ['基准汇率', 'USD / CNY', 7.10, '2024-11队列 M0~M12 统一锚定基准汇率（Amazon SP/Meta/TikTok），剔除跨期汇率噪音'],
            ['基准汇率', 'EUR / CNY', 7.80, '2024-11队列 M0~M12 统一锚定基准汇率（Google Shopping EU），剔除跨期汇率噪音'],
            ['资金成本', '年化资金成本率', '8.0%', '月化利率 = 8.0% ÷ 12 = 0.6667%，按月末息前负累计现金流余额计提'],
            ['月天基准', '月度折算天数', 30, '账期滞后月数 = D_rec ÷ 30；备货提前月数 = D_inv ÷ 30'],
        ], [14, 16, 12, 76],
    )
    lag_rows = []
    for ch in CHANNELS:
        l_rec_desc = f'T+{ch["d_rec"]}（滞后{ch["d_rec"]/30:.2f}月）'
        l_inv_desc = f'{ch["d_inv"]}天（提前{ch["d_inv"]/30:.2f}月备货）'
        lag_rows.append([
            ch['code'], ch['name'], ch['domain'], ch['currency'],
            ch['d_rec'], l_rec_desc, ch['d_inv'], l_inv_desc,
            '本地云仓补货' if ch['d_inv'] <= 15 else '海运头程+海外仓/FBA安全库存占资',
        ])
    write_table(
        wb, '渠道账期与备货参数',
        '8 大渠道平台回款账期与备货占资天数明细',
        ['渠道编码', '渠道名称', '业务域', '结算币种', '平台回款账期_天',
         '回款滞后折算', '备货占资_天', '备货提前折算', '供应链占资说明'],
        lag_rows, [10, 14, 8, 10, 16, 18, 12, 18, 36],
    )
    spot_rows = [
        ['2024-11', 7.12, 7.76, '仅供参考，不用于跨期队列回本折算'],
        ['2025-02', 7.15, 7.72, '仅供参考，不用于跨期队列回本折算'],
        ['2025-05', 7.08, 7.83, '仅供参考，不用于跨期队列回本折算'],
        ['2025-08', 7.09, 7.81, '仅供参考，不用于跨期队列回本折算'],
        ['2025-11', 7.10, 7.80, '与基准锚定汇率一致'],
    ]
    write_table(
        wb, '市场即期汇率参考_非计算口径',
        '月度市场即期汇率波动参考（噪音隔离：跨期队列统一用基准汇率）',
        ['月份', 'USD/CNY即期参考', 'EUR/CNY即期参考', '口径提醒'],
        spot_rows, [12, 18, 18, 54],
    )
    wb.save(os.path.join(ATT, '附件03_渠道账期备货与汇率参数.xlsx'))

    # ---------- 附件04 投放预算基准与补贴明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sub_rows = []
    bud_rows = []
    tot_bud = sum(c['curr_month_budget_cny'] for c in CHANNELS)
    for ch in CHANNELS:
        fx = FX_RATES[ch['currency']]
        sub_orig = ch['voucher_orig'] + ch['sample_cost_orig']
        sub_rows.append([
            ch['code'], ch['name'], ch['currency'], ch['new_cust'],
            round(ch['voucher_orig'], 2), round(ch['sample_cost_orig'], 2),
            round(sub_orig, 2), round(sub_orig * fx, 2),
            round(sub_orig * fx / ch['new_cust'], 2),
        ])
        bud_rows.append([
            ch['code'], ch['name'], ch['domain'],
            round(ch['curr_month_budget_cny'], 2),
            f"{ch['curr_month_budget_cny']/tot_bud*100:.1f}%",
            '待按现金流回收期健康分级重定2026Q1投放额度',
        ])
    write_table(
        wb, '首单引流补贴拆分明细',
        '2024-11 拉新期首单引流补贴组成明细（与附件01合计严格一致）',
        ['渠道编码', '渠道名称', '币种', '首月新客数', '新客立减券总额_原币',
         '首单体验装成本_原币', '补贴合计_原币', '补贴折算CNY', '单客补贴_CNY'],
        sub_rows, [10, 14, 8, 12, 20, 20, 16, 16, 14],
    )
    write_table(
        wb, '当前月度投放预算基线',
        f'2025-11 现行月度广告投放预算基线（总盘 ¥{tot_bud/10000:.1f} 万/月）',
        ['渠道编码', '渠道名称', '业务域', '现行月度预算_CNY', '占总盘比例', '决策待定状态'],
        bud_rows, [10, 14, 10, 18, 14, 42],
    )
    write_table(
        wb, '口径说明', '预算基准与补贴明细口径',
        ['口径项', '说明'], [
            ['补贴与CAC钩稽', '新客立减券 + 首单体验装成本 = 附件01「首单引流补贴_原币」，全额计入单客CAC。'],
            ['现行预算基线', '为 2025-11 月度在投额度基准，共 180.0 万元/月，用于测算红灯关停/限投可释放的资金敞口。'],
        ], [20, 96],
    )
    wb.save(os.path.join(ATT, '附件04_投放预算基准与补贴明细.xlsx'))

    # ---------- 附件05 回收周期模型规则与决策口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['PBK-01', '单客总CAC归集口径',
         '单客总CAC(CNY) = (媒介投放费_原币 + 首单引流补贴_原币) × 附件03基准汇率 ÷ 首月新客数。严禁混入品牌品宣费、老客复购投流费及团队固定底薪；首单补贴计入CAC后M0 CM2不再重复扣减。',
         '硬边界：禁止含固定人工与品宣费'],
        ['PBK-02', '月度单客CM2与累计轨迹',
         '当月队列CM2_CNY = (净销售收入 - 商品COGS - 平台佣金及支付费 - 履约及退货损) × 基准汇率；单客当月CM2_t = 当月队列CM2_CNY ÷ M0首月新客数（分母恒定）；累计CM2_t = Σ_{0..t} 单客CM2_j。',
         '分母恒定为M0首月新客数'],
        ['PBK-03', '权责线性插值回收期',
         'M0为首购基准月（时点0），M1~M12对应获客后第1~12月。首次出现累计CM2_k ≥ CAC（k∈1..12）时，回收期 = (k - 1) + (CAC - 累计CM2_{k-1}) ÷ 当月CM2_k，保留1位小数（精确到0.1月）。若M12末仍<CAC，严禁外推猜测，标注「>12月未回本」并列示M12回本率%与缺口CNY。',
         '严禁外推猜测未回本渠道'],
        ['PBK-04', '现金流真实回收期双轨模型',
         '叠加平台回款滞后D_rec、备货占资D_inv与年化资金成本8.0%(月0.6667%)：①NetRec_t=(净营收-佣金支付-履约退货)×汇率；②L_rec=D_rec/30=k_r+f_r，CashIn_t=(1-f_r)NetRec_{t-k_r}+f_r NetRec_{t-k_r-1}；③L_inv=D_inv/30=k_i+f_i，CashOut_COGS_0=Σ_{0..k_i}COGS_j+f_i COGS_{k_i+1}，t≥1时CashOut_COGS_t=(1-f_i)COGS_{t+k_i}+f_i COGS_{t+k_i+1}（超M12按COGS_12延续）；④PreInt_t=CumCash_{t-1}+CashIn_t-CashOut_COGS_t-(CAC if t=0 else 0)，PreInt_t<0计息Int_t=|PreInt_t|×(8%/12)，CumCash_t=PreInt_t-Int_t；⑤首次CumCash_k≥0时插值=(k-1)+(-CumCash_{k-1})÷(CumCash_k-CumCash_{k-1})，否则标注「>12月未回本」并列示M12现金流回本率=(CAC+CumCash_12)÷CAC与缺口=-CumCash_12；⑥峰值占资=min_{0..12}(CumCash_t)。',
         '双轨对比核心规则'],
        ['PBK-05', '账面-现金流错配判定',
         '凡权责回收期 ≤ 4.5 月（账面看似4个月左右回本）而现金流回收期拉长至 ≥ 4.8 月（尤其 5.5~6.8 月区间）均标为显著错配渠道；其中权责 ≤ 4.5 月但现金流突破 6.0 月红线者标为「假绿真红高危错配」。',
         '揭示账面盈利陷阱'],
        ['PBK-06', '健康分级与预算动作矩阵',
         '以现金流真实回收期与M12回本状态为准：①绿灯放量（≤4.5月）→放量增投；②黄灯警戒调优（4.5~6.0月含6.0）→控量稳投+限期调优；③红灯限投（>6.0月且≤12月内回本）→大幅限投缩量；④红灯关停（>12月未回本）→立即关停冻结额度。',
         '以现金流口径为一票准绳'],
        ['PBK-07', '临界改善幅度测算口径',
         '对红灯渠道测算回到「6.0月红线（CumCash_6=0）」、对黄灯渠道测算冲刺「4.5月绿灯线（0.5×(CumCash_4+CumCash_5)=0）」所需的：①压降CAC临界值（仅调低M0 CAC，保持经营流水与账期不变）；②提升M2复购临界值（保持CAC及M2客单价/毛利率不变，缩放M2活跃复购率，若目标M2复购率>100%标为物理不可达）。',
         '量化整改目标与不可达判别'],
        ['PBK-08', '数值精度与台账留痕',
         '金额保留2位小数（CNY元），回收期保留1位小数（0.1月），百分比保留1位小数；台账须包含6个Sheet，全部指标可回溯至附件01~04原始输入复算。',
         '可审计闭环规范'],
    ]
    write_table(
        wb, '规则总表_PBK01至08',
        '客户回收周期测算模型规则与决策口径（PBK-01 ~ PBK-08）',
        ['规则编号', '规则名称', '规则正文与数学公式', '执行要点'],
        rules, [12, 22, 108, 28],
    )
    write_table(
        wb, '健康分级与动作矩阵',
        '渠道现金流回收期健康分级与预算动作矩阵（PBK-06）',
        ['健康分级', '现金流回收期判据', 'M12状态要求', '预算动作与审批要求'], [
            ['绿灯放量', '≤ 4.5 月', 'M12前已回本', '放量增投，优先承接红灯释放的月度预算额度'],
            ['黄灯警戒调优', '(4.5, 6.0] 月', 'M12前已回本', '维持或微调预算，须同步压降CAC或提M2复购冲刺4.5月绿灯线'],
            ['红灯限投', '(6.0, 12.0] 月', 'M12内回本但超时', '大幅限投减额，须完成降CAC或海外仓/账期优化达标≤6.0月后恢复'],
            ['红灯关停', '> 12.0 月', 'M12末仍未回本', '立即关停止损，冻结新投放额度，严禁线性外推回本月数'],
        ], [16, 18, 16, 62],
    )
    write_table(
        wb, '留痕字段字典', '可审计台账留痕字典（PBK-08）',
        ['字段/模块', '必填', '溯源与检验要求'], [
            ['单客总CAC_CNY', '是', '附件01(媒介+补贴)×附件03汇率÷新客数，剔除品宣/召回/底薪'],
            ['M0~M12单客CM2与累计轨迹', '是', '附件02 104行明细×附件03汇率÷M0新客数'],
            ['权责线性插值回收期', '是', '精确至0.1月，列示跨越月k及插值分子分母；未回本禁外推'],
            ['现金流真实回收期与峰值', '是', '完整列示CashIn_t/CashOut_COGS_t/利息/CumCash_t及最大负向峰值'],
            ['健康分级与临界改善幅度', '是', '按PBK-06定级，按PBK-07求解红/黄渠道CAC与M2临界值'],
        ], [26, 8, 78],
    )
    wb.save(os.path.join(ATT, '附件05_回收周期模型规则与决策口径.xlsx'))


# ============================================================
# 生成可审计交付物（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 评估总览
    ov_rows = []
    for ch in CHANNELS:
        d = CHANNEL_DATA[ch['code']]
        res, cls = d['res'], d['cls']
        ov_rows.append([
            ch['code'], ch['name'], ch['domain'], ch['currency'], ch['new_cust'],
            res['cac'], res['m0_cm2'], res['m12_cum_cm2'],
            f"{res['acc_m12_rate']:.1f}%", res['acc_payback_disp'],
            res['cash_payback_disp'],
            f"+{cls['stretch']:.1f}月" if cls['stretch'] is not None else '均>12月未回本',
            res['peak_trough'], f"{res['peak_cac_mult']:.2f}x", res['peak_month'],
            f"{res['cash_m12_rate']:.1f}%", res['cash_m12_gap'],
            cls['mismatch'], cls['health'], cls['action'], ch['curr_month_budget_cny'],
        ])
    write_table(
        wb, '评估总览',
        f'棉朵BloomBaby 8大付费广告渠道CAC回收周期与现金流错配总览（锚点 {ANCHOR_DATE} · 单位CNY）',
        ['渠道编码', '渠道名称', '业务域', '原币种', '新客数', '单客CAC_CNY', 'M0单客CM2',
         'M12累计CM2', 'M12权责回本率', '权责回收期_月', '现金流回收期_月', '错配拉长幅度',
         '最大负现金流峰值_CNY', '峰值/CAC倍数', '峰值月份', 'M12现金流回本率', 'M12现金流缺口_CNY',
         '错配诊断标记', '健康分级', '预算动作建议', '现行月预算_CNY'],
        ov_rows, [8, 14, 8, 8, 10, 13, 12, 13, 13, 14, 14, 15, 18, 13, 10, 14, 15, 22, 14, 38, 15],
    )

    # Sheet 2: CAC归集与单客贡献轨迹 (104行)
    tr_rows = []
    for ch in CHANNELS:
        res = CHANNEL_DATA[ch['code']]['res']
        n0 = ch['new_cust']
        for r in res['rows']:
            tr_rows.append([
                ch['code'], ch['name'], r['label'], r['month'], r['active'],
                f"{r['active']/n0*100:.1f}%", round(r['rev_cny'], 2), round(r['cogs_cny'], 2),
                round(r['comm_cny'], 2), round(r['ful_cny'], 2), round(r['cm2_total_cny'], 2),
                round(r['cm2_unit'], 2), round(r['cum_cm2_unit'], 2), f"{r['acc_rate']*100:.1f}%",
                round(r['cash_in'], 2), round(r['cash_out_cogs'], 2), round(r['cac_out'], 2),
                round(r['pre_int_cash'], 2), round(r['interest'], 2), round(r['cum_cash'], 2),
                f"{r['cash_rate']*100:.1f}%",
            ])
    write_table(
        wb, 'CAC归集与M0至M12轨迹',
        '8大渠道 M0~M12 权责贡献与现金流逐月可审计明细（104行，统一折CNY）',
        ['渠道编码', '渠道名称', '队列月', '自然月', '活跃人数', '留存率', '净营收_CNY',
         'COGS_CNY', '佣金支付_CNY', '履约退货_CNY', '队列CM2_CNY', '单客CM2_CNY',
         '累计单客CM2', '权责回本率', '单客回款流入', '单客备货流出', 'M0CAC流出',
         '息前累计现金流', '月资金利息', '净累计现金流', '现金流回本率'],
        tr_rows, [8, 14, 8, 10, 10, 10, 14, 14, 14, 14, 14, 13, 13, 12, 13, 13, 12, 15, 12, 14, 12],
    )

    # Sheet 3: 双轨回收期与峰值对比
    du_rows = []
    for ch in CHANNELS:
        d = CHANNEL_DATA[ch['code']]
        res, cls = d['res'], d['cls']
        k_a = res['acc_cross_k']
        if k_a is not None and k_a >= 1:
            prev_a = res['rows'][k_a - 1]['cum_cm2_unit']
            cur_a = res['rows'][k_a]['cm2_unit']
            acc_expr = f"({k_a}-1)+({res['cac']:.2f}-{prev_a:.2f})/{cur_a:.2f}={res['acc_payback_disp']}月"
        else:
            acc_expr = f">12月未回本(M12={res['m12_cum_cm2']:.2f}<{res['cac']:.2f}, 缺口{res['acc_m12_gap']:.2f})"

        k_c = res['cash_cross_k']
        if k_c is not None and k_c >= 1:
            prev_c = res['rows'][k_c - 1]['cum_cash']
            cur_c = res['rows'][k_c]['cum_cash']
            cash_expr = f"({k_c}-1)+({-prev_c:.2f})/{cur_c - prev_c:.2f}={res['cash_payback_disp']}月"
        else:
            cash_expr = f">12月未回本(M12现金流={res['cum_cash_m12']:.2f}, 回本率{res['cash_m12_rate']:.1f}%, 缺口{res['cash_m12_gap']:.2f})"

        du_rows.append([
            ch['code'], ch['name'], ch['d_rec'], ch['d_inv'], res['cac'],
            res['acc_payback_disp'], acc_expr,
            res['cash_payback_disp'], cash_expr,
            f"+{cls['stretch']:.1f}月" if cls['stretch'] is not None else '未回本拉大',
            res['interest_pre_payback'], res['peak_trough'], f"{res['peak_cac_mult']:.2f}x",
            cls['mismatch'],
        ])
    write_table(
        wb, '双轨插值与占资峰值对比',
        '权责口径 vs 资金流真实口径线性插值过程与占资峰值拆解',
        ['渠道编码', '渠道名称', '回款账期_天', '备货占资_天', '单客CAC_CNY',
         '权责回收期_月', '权责插值公式验证', '现金流回收期_月', '现金流插值公式验证',
         '账面vs现金差异', '回本前累计利息', '负现金流峰值', '峰值/CAC倍数', '错配诊断'],
        du_rows, [8, 14, 12, 12, 13, 13, 40, 14, 42, 14, 14, 14, 13, 22],
    )

    # Sheet 4: 红黄渠道临界改善测算
    imp_rows = []
    for ch in CHANNELS:
        d = CHANNEL_DATA[ch['code']]
        res, cls, lev = d['res'], d['cls'], d['lev']
        if lev is None:
            imp_rows.append([
                ch['code'], ch['name'], cls['health'], res['cash_payback_disp'],
                '已达标≤4.5月', res['cac'], '-', '-', '-', '维持或扩量投放，无需压降CAC',
            ])
        else:
            imp_rows.append([
                ch['code'], ch['name'], cls['health'], res['cash_payback_disp'],
                lev['target_line'], res['cac'], lev['crit_cac'],
                f"-{lev['cac_cut_amt']:.2f} ({lev['cac_cut_pct']:.1f}%)",
                lev['m2_note'],
                '仅靠M2复购不可达，优先压降CAC或关停' if not lev['m2_reachable'] else '可降CAC或提M2复购双轨达标',
            ])
    write_table(
        wb, '红黄渠道临界改善测算',
        '红灯回到6.0月红线 / 黄灯冲刺4.5月绿灯线所需临界改善幅度（PBK-07）',
        ['渠道编码', '渠道名称', '健康分级', '当前现金流回收期', '测算目标线',
         '当前CAC_CNY', '临界目标CAC_CNY', '需压降CAC(金额/幅度)', '仅靠M2复购改善测算', '改善可行性结论'],
        imp_rows, [8, 14, 14, 15, 16, 13, 16, 22, 48, 30],
    )

    # Sheet 5: 判例与误区警示说明
    case_notes = [
        ['CH05/CH07', '假绿真红高危错配',
         f"Amazon SP权责{CHANNEL_DATA['CH05']['res']['acc_payback_disp']}月、TikTok Ads权责{CHANNEL_DATA['CH07']['res']['acc_payback_disp']}月，账面均看似4个月出头回本；但叠加T+14/T+21账期、60天海运及海外仓备货占资与8%资金成本后，现金流回收期分别拉长至{CHANNEL_DATA['CH05']['res']['cash_payback_disp']}月与{CHANNEL_DATA['CH07']['res']['cash_payback_disp']}月，双双突破6.0月红线且占资峰值达CAC的{CHANNEL_DATA['CH05']['res']['peak_cac_mult']:.2f}x/{CHANNEL_DATA['CH07']['res']['peak_cac_mult']:.2f}x。若按权责盲目放量将引发严重现金流透支。"],
        ['CH06', '跨境独立站黄灯错配',
         f"Meta Ads虽享Stripe T+7短账期且权责仅{CHANNEL_DATA['CH06']['res']['acc_payback_disp']}月，但45天美西海外仓海运备货仍将现金流回收期拉长至{CHANNEL_DATA['CH06']['res']['cash_payback_disp']}月（黄灯警戒），需压降CAC {CHANNEL_DATA['CH06']['lev']['cac_cut_pct']:.1f}% 或提升M2复购冲刺4.5月绿灯。"],
        ['CH01', '国内信息流轻度错配',
         f"千川信息流权责{CHANNEL_DATA['CH01']['res']['acc_payback_disp']}月看似达标绿灯，但受11.5%退货损与T+14账期影响，现金流拉长至{CHANNEL_DATA['CH01']['res']['cash_payback_disp']}月跌入黄灯，须控退货或降CAC。"],
        ['CH08', '>12月未回本禁外推红线',
         f"Google Shopping EU受高CPC(CAC={CHANNEL_DATA['CH08']['res']['cac']}元)、高退货、T+30与60天备货多重挤压，至M12权责回本率仅{CHANNEL_DATA['CH08']['res']['acc_m12_rate']:.1f}%（缺口{CHANNEL_DATA['CH08']['res']['acc_m12_gap']}元）、现金流回本率仅{CHANNEL_DATA['CH08']['res']['cash_m12_rate']:.1f}%（缺口{CHANNEL_DATA['CH08']['res']['cash_m12_gap']}元）。严禁线性外推回本月数，须立即关停释放{CHANNELS[7]['curr_month_budget_cny']/10000:.1f}万/月预算。"],
        ['CH02', '大件低复购长尾渠道',
         f"小红书聚光主推推车/座椅大件，首单CM2高达{CHANNEL_DATA['CH02']['res']['m0_cm2']}元但M1~M12后续复购薄弱，权责{CHANNEL_DATA['CH02']['res']['acc_payback_disp']}月、现金流{CHANNEL_DATA['CH02']['res']['cash_payback_disp']}月，单靠M2复购物理不可达，须大幅砍CAC至{CHANNEL_DATA['CH02']['lev']['crit_cac']}元以内。"],
        ['CH03/CH04', '绿灯标杆放量承接',
         f"微信朋友圈({CHANNEL_DATA['CH03']['res']['cash_payback_disp']}月)与阿里直通车({CHANNEL_DATA['CH04']['res']['cash_payback_disp']}月)兼具T+7快回款、15天轻备货与刚需耗材高复购，现金流均≤4.5月，优先承接红灯关停/限投释放预算。"],
        ['边界隔离', '非CAC费用与分母隔离',
         '严格剔除8渠道品宣费、老客召回费及固定团队底薪；首单补贴已入CAC故M0 CM2不重复扣减；月度单客CM2分母严格锁定M0首月新客数而非当月活跃人数。'],
    ]
    write_table(
        wb, '判例与误区警示说明',
        '关键错配判例、未回本禁外推红线与口径边界说明',
        ['涉及渠道', '判例类型', '审计结论与业务动作'], case_notes, [14, 24, 108],
    )

    # Sheet 6: 口径与数据血缘说明
    cal_rows = [
        ['PBK-01 CAC归集', '(媒介投放费+首单引流补贴)×基准汇率÷首月新客数；剔除品宣/老客召回/固定底薪', '附件01/03/04'],
        ['PBK-02 月度CM2', '(净销售收入-COGS-佣金支付-履约退货)×基准汇率÷M0首月新客数；M0不重扣首单补贴', '附件02/03'],
        ['PBK-03 权责插值', '(k-1)+(CAC-累计_{k-1})÷当月CM2_k（精确0.1月）；M12未回本禁外推', '附件05'],
        ['PBK-04 现金流双轨', '叠加T+7/14/21/30回款滞后、15/45/60天备货提前与年化8.0%利息计提，求现金流回收期与负向峰值', '附件03/05'],
        ['PBK-05/06 分级矩阵', '绿灯放量≤4.5月 / 黄灯调优4.5~6.0月 / 红灯限投>6.0月 / 红灯关停>12月未回本', '附件05'],
        ['PBK-07 临界测算', '红灯测回6.0月红线、黄灯测冲4.5月绿灯线所需CAC降幅与M2复购增量（超100%判物理不可达）', '附件05'],
        ['数据血缘', '投放与新客←附件01；104行M0~M12流水←附件02；汇率/账期/备货/利率←附件03；预算/补贴←附件04', '本台账'],
    ]
    write_table(
        wb, '口径与数据血缘说明',
        '回收周期模型口径定义与附件血缘映射',
        ['口径模块', '计算公式与规则边界', '依据来源'], cal_rows, [22, 86, 20],
    )

    wb.save(os.path.join(DEL, '付费广告渠道CAC回收周期与现金流错配台账.xlsx'))


def build_stats():
    total_budget = sum(c['curr_month_budget_cny'] for c in CHANNELS)
    green = [c['code'] for c in CHANNELS if CHANNEL_DATA[c['code']]['cls']['health'] == '绿灯放量']
    yellow = [c['code'] for c in CHANNELS if CHANNEL_DATA[c['code']]['cls']['health'] == '黄灯警戒调优']
    red_limit = [c['code'] for c in CHANNELS if CHANNEL_DATA[c['code']]['cls']['health'] == '红灯限投']
    red_stop = [c['code'] for c in CHANNELS if CHANNEL_DATA[c['code']]['cls']['health'] == '红灯关停']

    red_budget = sum(c['curr_month_budget_cny'] for c in CHANNELS if c['code'] in red_limit + red_stop)
    stop_budget = sum(c['curr_month_budget_cny'] for c in CHANNELS if c['code'] in red_stop)

    ch_stats = {}
    for ch in CHANNELS:
        d = CHANNEL_DATA[ch['code']]
        res, cls, lev = d['res'], d['cls'], d['lev']
        ch_stats[ch['code']] = dict(
            name=ch['name'], domain=ch['domain'], currency=ch['currency'],
            fx_rate=FX_RATES[ch['currency']], new_cust=ch['new_cust'],
            d_rec=ch['d_rec'], d_inv=ch['d_inv'],
            cac=res['cac'], media_cny=res['media_cny'], subsidy_cny=res['subsidy_cny'],
            m0_cm2=res['m0_cm2'], m12_cum_cm2=res['m12_cum_cm2'],
            acc_payback=res['acc_payback_disp'], acc_cross_k=res['acc_cross_k'],
            acc_m12_rate=res['acc_m12_rate'], acc_m12_gap=res['acc_m12_gap'],
            cash_payback=res['cash_payback_disp'], cash_cross_k=res['cash_cross_k'],
            cash_m12_rate=res['cash_m12_rate'], cash_m12_gap=res['cash_m12_gap'],
            cum_cash_m12=res['cum_cash_m12'],
            stretch_months=cls['stretch'],
            peak_trough=res['peak_trough'], peak_cac_mult=res['peak_cac_mult'], peak_month=res['peak_month'],
            interest_pre_payback=res['interest_pre_payback'],
            mismatch=cls['mismatch'], health=cls['health'], action=cls['action'],
            curr_month_budget_cny=ch['curr_month_budget_cny'],
            levers=lev,
        )

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby国内+跨境8大付费广告拉新渠道CAC回收周期与现金流错配测算',
        anchor_date=ANCHOR_DATE,
        cohort_start=COHORT_START,
        fx_rates=FX_RATES,
        annual_fin_rate=ANNUAL_FIN_RATE,
        total_new_cust=sum(c['new_cust'] for c in CHANNELS),
        total_cac_spend_cny=round(sum(CHANNEL_DATA[c['code']]['res']['total_cac_cny'] for c in CHANNELS), 2),
        total_month_budget_cny=total_budget,
        red_budget_cny=red_budget,
        red_budget_pct=round(red_budget / total_budget * 100, 1),
        stop_budget_cny=stop_budget,
        health_summary=dict(green=green, yellow=yellow, red_limit=red_limit, red_stop=red_stop),
        channels=ch_stats,
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print(f'generated attachments=5 deliverables=1 stats={sp}')
    for ch in CHANNELS:
        s = stats['channels'][ch['code']]
        lv = s['levers']
        lv_str = f"critCAC={lv['crit_cac']}(-{lv['cac_cut_pct']}%) | {lv['m2_note']}" if lv else 'GREEN'
        print(
            f"{ch['code']} {ch['name']:8s} CAC={s['cac']:6.2f} M0={s['m0_cm2']:6.2f} "
            f"M12={s['m12_cum_cm2']:6.2f} | Acc={s['acc_payback']:>9s} "
            f"Cash={s['cash_payback']:>9s} (stretch={s['stretch_months']}) "
            f"Trough={s['peak_trough']:7.2f}({s['peak_cac_mult']}x) "
            f"[{s['health']}] -> {lv_str}"
        )
    print('summary:', json.dumps(stats['health_summary'], ensure_ascii=False))


if __name__ == '__main__':
    main()
