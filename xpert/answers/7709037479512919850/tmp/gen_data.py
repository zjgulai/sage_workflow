#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037479512919850 计算客户回收周期（P2 meta_hit=false）
# 场景：棉朵BloomBaby（国内私域微信小程序 & 天猫旗舰店）付费母婴黑卡会员 &
# 纸尿裤周期购（Subscribe & Save）6大拉新补贴方案客户回收周期与羊毛党退订敏感性压力测试。
# 时间锚点：2025-11-29（2026年续约政策定版前评审），纯CNY结算。
# 与同s3姊妹题T6（7709037451486891830，国内+跨境8大广告渠道CAC回收期与平台账期占资测算）彻底切分：
# 本题聚焦会员黑卡年/季卡费冲减、首单直降/实物赠品BOM、阶梯续订让利、三情景留存曲线（基准/乐观+5pp/
# 悲观羊毛党M2-M3断崖-15pp/-25pp）、最大现金流谷底深度Peak Cash Trough（含M1/M2后移现象）及防薅重构测算。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Border, Side, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037479512919850'
ANCHOR_DATE = '2025-11-29'
MONTHS = [f'M{i}' for i in range(13)]
THIN_BORDER = Border(*[Side(style='thin', color='D9D9D9')] * 4)
WARN_FILL = PatternFill('solid', fgColor='FCE4D6')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def r1(x):
    return float(Decimal(str(x)).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP))


# ============================================================
# 原始业务输入（附件01~04全部从此原始明细派生，禁止写死派生汇总）
# ============================================================
PLANS = [
    dict(
        id='S01',
        name='私域黑卡季卡+周期购标准礼',
        channel='微信小程序私域',
        plan_type='付费黑卡+周期购',
        launch_month='2025-04',
        cohort_size=1500,
        # 显性广告拆分：站外信息流/达人投放 + 私域裂变投流
        ad_feed=92.00,
        ad_search=44.00,
        # 首单直降
        m0_disc=42.00,
        # 会员卡：面值与通道费
        card_name='棉朵黑卡季卡',
        card_gross=49.00,
        card_fee=1.00,
        # 实物赠品BOM：(SKU, 名称, 数量, 单价CNY, 单独包装/增量运费CNY)
        gift_bom=[
            ('FW-80', '婴儿湿巾80抽', 2, 7.00, 0.00),
            ('CM-50', '护臀膏体验装15ml', 1, 8.00, 0.00),
            ('PKG-M0', '随箱加配包材增量运费', 1, 0.00, 4.00),
        ],
        # M0与M1+标准包商品BOM与毛利构成
        m0_pack='NB-DB01+NB-DB02 日夜组合2包月箱',
        m0_price=138.00, m0_cogs=66.00, m0_fulfill=12.00, m0_ch_fee=1.00,
        ren_pack='NB-DB01+NB-DB02 日夜组合2包月箱',
        ren_price=138.00, ren_cogs=66.00, ren_fulfill=12.00, ren_ch_fee=1.00,
        # M1~M12 阶梯续订让利（元/在网用户）
        ren_subs={1: 20.00, 2: 12.00},
        # 实测M0~M12在网活跃人数（严格对应基准留存率）
        active_users=[1500, 1260, 1125, 1005, 915, 840, 780, 735, 690, 660, 630, 600, 570],
        # 前3期（M1~M3）退订原因拆解人数，严格加总 = cohort_size - active_users[3] = 495
        churn_reasons={
            '薅完首单赠品/试用即退': 45,
            '领完M1-M2大额续订券即退': 48,
            '宝宝升码/尺码切换': 182,
            '竞品比价流失': 135,
            '物流/包装体验不满': 85,
        },
    ),
    dict(
        id='S02',
        name='天猫黑卡年卡+首单轻降直充',
        channel='天猫旗舰店',
        plan_type='付费黑卡+周期购',
        launch_month='2025-03',
        cohort_size=1200,
        ad_feed=118.00,
        ad_search=85.00,
        m0_disc=46.00,
        card_name='棉朵黑卡年卡',
        card_gross=99.00,
        card_fee=2.00,
        gift_bom=[
            ('FW-80', '婴儿湿巾80抽', 2, 7.00, 0.00),
            ('CARD-KIT', '黑卡权益实体册及礼袋', 1, 6.00, 0.00),
            ('PKG-M0', '随箱加配包材增量运费', 1, 0.00, 4.00),
        ],
        m0_pack='NB-DB01+NB-Pull 昼夜拉拉裤2包月箱',
        m0_price=158.00, m0_cogs=74.00, m0_fulfill=12.00, m0_ch_fee=8.00,
        ren_pack='NB-DB01+NB-Pull 昼夜拉拉裤2包月箱',
        ren_price=158.00, ren_cogs=74.00, ren_fulfill=12.00, ren_ch_fee=8.00,
        ren_subs={1: 26.00, 2: 14.00},
        active_users=[1200, 960, 840, 732, 648, 588, 540, 504, 468, 444, 420, 396, 384],
        # sum = 1200 - 732 = 468
        churn_reasons={
            '薅完首单赠品/试用即退': 38,
            '领完M1-M2大额续订券即退': 65,
            '宝宝升码/尺码切换': 158,
            '竞品比价流失': 132,
            '物流/包装体验不满': 75,
        },
    ),
    dict(
        id='S03',
        name='私域3期阶梯重补周期购',
        channel='微信小程序私域',
        plan_type='纯周期购（无黑卡）',
        launch_month='2025-05',
        cohort_size=1000,
        ad_feed=50.00,
        ad_search=28.00,
        m0_disc=32.00,
        card_name='无会员卡',
        card_gross=0.00,
        card_fee=0.00,
        gift_bom=[
            ('FW-80', '婴儿湿巾80抽', 1, 7.00, 0.00),
            ('MP-60-TR', '便携隔尿垫体验片', 1, 5.00, 0.00),
            ('PKG-M0', '随箱加配包材增量运费', 1, 0.00, 2.00),
        ],
        m0_pack='NB-DB01+NB-DB02 标准2包月箱',
        m0_price=138.00, m0_cogs=68.00, m0_fulfill=12.00, m0_ch_fee=1.00,
        ren_pack='NB-DB01+NB-DB02 标准2包月箱',
        ren_price=138.00, ren_cogs=68.00, ren_fulfill=12.00, ren_ch_fee=1.00,
        ren_subs={1: 78.00, 2: 84.00, 3: 18.00},
        active_users=[1000, 820, 720, 600, 520, 470, 430, 400, 370, 350, 330, 310, 300],
        # sum = 1000 - 600 = 400; 羊毛占比 = (32+144)/400 = 44.0%
        churn_reasons={
            '薅完首单赠品/试用即退': 32,
            '领完M1-M2大额续订券即退': 144,
            '宝宝升码/尺码切换': 96,
            '竞品比价流失': 80,
            '物流/包装体验不满': 48,
        },
    ),
    dict(
        id='S04',
        name='天猫1元试用7天无门槛领正装',
        channel='天猫旗舰店',
        plan_type='纯周期购（无黑卡）',
        launch_month='2025-06',
        cohort_size=2000,
        ad_feed=54.00,
        ad_search=28.00,
        m0_disc=68.00,
        card_name='无会员卡',
        card_gross=0.00,
        card_fee=0.00,
        gift_bom=[
            ('FW-80', '婴儿湿巾80抽', 1, 7.00, 0.00),
            ('SHIP-TR', '1元试用独立气泡袋快递补差', 1, 0.00, 13.00),
        ],
        m0_pack='NB-DB01 试用单包正装（标价69实付1元）',
        m0_price=69.00, m0_cogs=30.00, m0_fulfill=9.00, m0_ch_fee=1.00,
        ren_pack='NB-DB01+NB-DB02 天猫标准2包月箱',
        ren_price=148.00, ren_cogs=72.00, ren_fulfill=12.00, ren_ch_fee=7.00,
        ren_subs={1: 24.00, 2: 12.00},
        active_users=[2000, 1480, 1240, 1040, 900, 800, 720, 660, 600, 560, 520, 500, 480],
        # sum = 2000 - 1040 = 960; 羊毛占比 = (428+92)/960 = 54.2%
        churn_reasons={
            '薅完首单赠品/试用即退': 428,
            '领完M1-M2大额续订券即退': 92,
            '宝宝升码/尺码切换': 170,
            '竞品比价流失': 168,
            '物流/包装体验不满': 102,
        },
    ),
    dict(
        id='S05',
        name='私域首单送实物大礼盒+双倍返券',
        channel='微信小程序私域',
        plan_type='付费黑卡+周期购',
        launch_month='2025-07',
        cohort_size=1500,
        ad_feed=55.00,
        ad_search=30.00,
        m0_disc=32.00,
        card_name='棉朵黑卡体验卡',
        card_gross=20.00,
        card_fee=1.00,
        gift_bom=[
            ('BF-150', '防胀气奶瓶150ml', 1, 24.00, 0.00),
            ('BS-300', '婴儿洗发沐浴200ml', 1, 22.00, 0.00),
            ('CM-50', '护臀膏50ml正装', 1, 16.00, 0.00),
            ('FW-80', '婴儿湿巾80抽', 1, 7.00, 0.00),
            ('BOX-GIFT', '定制防撞大礼盒包材及独立首重运费', 1, 5.00, 12.00),
        ],
        m0_pack='NB-DB01+NB-DB02 标准2包月箱',
        m0_price=138.00, m0_cogs=68.00, m0_fulfill=12.00, m0_ch_fee=1.00,
        ren_pack='NB-DB01+NB-DB02 标准2包月箱',
        ren_price=138.00, ren_cogs=68.00, ren_fulfill=12.00, ren_ch_fee=1.00,
        ren_subs={1: 74.00, 2: 18.00},
        active_users=[1500, 1170, 990, 825, 705, 630, 570, 525, 480, 450, 420, 405, 390],
        # sum = 1500 - 825 = 675; 羊毛占比 = (198+126)/675 = 48.0%
        churn_reasons={
            '薅完首单赠品/试用即退': 198,
            '领完M1-M2大额续订券即退': 126,
            '宝宝升码/尺码切换': 141,
            '竞品比价流失': 135,
            '物流/包装体验不满': 75,
        },
    ),
    dict(
        id='S06',
        name='天猫常规周期购阶梯满减券',
        channel='天猫旗舰店',
        plan_type='纯周期购（无黑卡）',
        launch_month='2025-04',
        cohort_size=1500,
        ad_feed=66.00,
        ad_search=42.00,
        m0_disc=48.00,
        card_name='无会员卡',
        card_gross=0.00,
        card_fee=0.00,
        gift_bom=[
            ('FW-80', '婴儿湿巾80抽', 2, 7.00, 0.00),
            ('PKG-M0', '随箱加配包材增量运费', 1, 0.00, 4.00),
        ],
        m0_pack='NB-DB01+NB-DB02 天猫经典2包月箱',
        m0_price=148.00, m0_cogs=70.00, m0_fulfill=12.00, m0_ch_fee=7.00,
        ren_pack='NB-DB01+NB-DB02 天猫经典2包月箱',
        ren_price=148.00, ren_cogs=70.00, ren_fulfill=12.00, ren_ch_fee=7.00,
        ren_subs={1: 32.00, 2: 20.00, 3: 10.00},
        active_users=[1500, 1170, 975, 810, 690, 615, 555, 510, 465, 435, 405, 390, 375],
        # sum = 1500 - 810 = 690; 羊毛占比 = (84+96)/690 = 26.1%
        churn_reasons={
            '薅完首单赠品/试用即退': 84,
            '领完M1-M2大额续订券即退': 96,
            '宝宝升码/尺码切换': 225,
            '竞品比价流失': 180,
            '物流/包装体验不满': 105,
        },
    ),
]

# 规则参数（SUB-01~08，全部写入附件05）
SCALPER_THRESHOLD = 0.35       # 羊毛党退订占比 >= 35.0% 判定为高危暴露
OPT_LIFT = 0.05                # 乐观情景 M2~M12 +5pp
PESS_DROP_M2 = 0.15            # 悲观情景 M2 -15pp（全方案）
PESS_DROP_M3_LOW = 0.15        # 悲观情景 M3~M12 中低风险 -15pp
PESS_DROP_M3_HIGH = 0.25       # 悲观情景 M3~M12 高危暴露 -25pp
TROUGH_REDLINE = 120.00        # 最大累计现金流谷底深度红线（绝对值 > 120元/人）
WARN_PAYBACK_MONTHS = 6.0      # 回收周期警戒线（> 6.0月警示）
REFACTOR_PESS_DROP = 0.10      # 经SUB-08防薅重构后，M2~M12悲观退订冲击收敛至 -10pp

# SUB-08 高危方案防薅重构方案参数定义（显式写入附件05）
REFACTOR_SPECS = [
    dict(
        orig_id='S03',
        ref_id='S03_R',
        mode='模式C：取消M1/M2倒挂高额补贴，平摊并后移至第3期满期兑现+锁连续3期门槛',
        m0_disc=32.00,
        m0_gift=14.00,
        ren_subs={1: 28.00, 2: 28.00, 3: 36.00},
        m0_price=138.00, m0_cogs=68.00, m0_fulfill=12.00, m0_ch_fee=1.00,
        ren_price=138.00, ren_cogs=68.00, ren_fulfill=12.00, ren_ch_fee=1.00,
    ),
    dict(
        orig_id='S04',
        ref_id='S04_R',
        mode='模式B：取消无门槛1元试用，改设签约连续3期首单7折尝鲜（标准月箱）+随箱合发省独立运费',
        m0_disc=44.00,
        m0_gift=8.00,
        ren_subs={1: 24.00, 2: 12.00},
        m0_price=148.00, m0_cogs=72.00, m0_fulfill=12.00, m0_ch_fee=7.00,
        ren_price=148.00, ren_cogs=72.00, ren_fulfill=12.00, ren_ch_fee=7.00,
    ),
    dict(
        orig_id='S05',
        ref_id='S05_R',
        mode='模式A：首单仅发基础体验礼16元，奶瓶/洗护大礼盒拆延至M1(30元)/M2(40元)连续兑现+M1返券降至20元',
        m0_disc=32.00,
        m0_gift=16.00,
        # M1: 返券20 + 延后礼盒第2期件30 = 50; M2: 返券8 + 延后礼盒第3期件40 = 48
        ren_subs={1: 50.00, 2: 48.00},
        m0_price=138.00, m0_cogs=68.00, m0_fulfill=12.00, m0_ch_fee=1.00,
        ren_price=138.00, ren_cogs=68.00, ren_fulfill=12.00, ren_ch_fee=1.00,
    ),
]


# ============================================================
# 核心复算引擎
# ============================================================
def derive_plan_inputs(p):
    ad_cac = r2(p['ad_feed'] + p['ad_search'])
    m0_gift = r2(sum(item[2] * item[3] + item[4] for item in p['gift_bom']))
    m0_card_net = r2(p['card_gross'] - p['card_fee'])
    m0_net_acq = r2(ad_cac + p['m0_disc'] + m0_gift - m0_card_net)
    std_cm_m0 = r2(p['m0_price'] - p['m0_cogs'] - p['m0_fulfill'] - p['m0_ch_fee'])
    std_cm_ren = r2(p['ren_price'] - p['ren_cogs'] - p['ren_fulfill'] - p['ren_ch_fee'])
    nom_ren_sub = r2(sum(p['ren_subs'].get(m, 0.0) for m in range(1, 13)))
    base_r = [round(u / p['cohort_size'], 4) for u in p['active_users']]
    total_churn_m3 = sum(p['churn_reasons'].values())
    assert total_churn_m3 == p['cohort_size'] - p['active_users'][3], f"{p['id']} churn mismatch"
    scalper_cnt = p['churn_reasons']['薅完首单赠品/试用即退'] + p['churn_reasons']['领完M1-M2大额续订券即退']
    scalper_ratio = scalper_cnt / total_churn_m3
    scalper_high = scalper_ratio >= SCALPER_THRESHOLD
    return dict(
        ad_cac=ad_cac,
        m0_gift=m0_gift,
        m0_card_net=m0_card_net,
        m0_net_acq=m0_net_acq,
        std_cm_m0=std_cm_m0,
        std_cm_ren=std_cm_ren,
        nom_ren_sub=nom_ren_sub,
        base_r=base_r,
        total_churn_m3=total_churn_m3,
        scalper_cnt=scalper_cnt,
        scalper_ratio=scalper_ratio,
        scalper_high=scalper_high,
    )


def build_retention_curves(base_r, scalper_high):
    # Optimistic: M0, M1 unchanged; M2..M12 +5pp capped at min(prev, 1.0)
    opt_r = [base_r[0], base_r[1]]
    for m in range(2, 13):
        opt_r.append(round(min(opt_r[-1], 1.0, base_r[m] + OPT_LIFT), 4))
    # Pessimistic-Churn: M0, M1 unchanged; M2 -15pp; M3..M12 -15pp (low) or -25pp (high), monotonic >= 0
    pess_r = [base_r[0], base_r[1]]
    for m in range(2, 13):
        drop = PESS_DROP_M2 if (m == 2 or not scalper_high) else PESS_DROP_M3_HIGH
        pess_r.append(round(max(0.0, min(pess_r[-1], base_r[m] - drop)), 4))
    return opt_r, pess_r


def simulate_cashflows(std_cm_m0, m0_net_acq, std_cm_ren, ren_subs, retention):
    cfs = []
    # M0
    cf0 = r2(std_cm_m0 - m0_net_acq)
    cfs.append(cf0)
    # M1..M12
    for m in range(1, 13):
        sub = ren_subs.get(m, 0.0)
        cf_m = r2((std_cm_ren - sub) * retention[m])
        cfs.append(cf_m)
    cum = []
    acc = 0.0
    for x in cfs:
        acc = r2(acc + x)
        cum.append(acc)
    # 留存加权 M1..M12 续订让利合计
    weighted_ren_sub = r2(sum(ren_subs.get(m, 0.0) * retention[m] for m in range(1, 13)))
    total_net_sub = r2(m0_net_acq + weighted_ren_sub)
    # Peak Cash Trough
    trough_idx = min(range(13), key=lambda i: cum[i])
    trough_val = cum[trough_idx]
    trough_depth = r2(-trough_val) if trough_val < 0 else 0.0
    # Payback via linear interpolation (SUB-03)
    payback_months = None
    payback_label = '>12月未回本'
    cross_month = None
    if cum[0] >= 0:
        payback_months = 0.0
        payback_label = '0.0'
        cross_month = 0
    else:
        for t in range(1, 13):
            if cum[t] >= 0:
                raw = (t - 1) + (-cum[t - 1]) / (cum[t] - cum[t - 1])
                payback_months = r1(raw)
                payback_label = f'{payback_months:.1f}'
                cross_month = t
                break
    return dict(
        retention=retention,
        cfs=cfs,
        cum=cum,
        weighted_ren_sub=weighted_ren_sub,
        total_net_sub=total_net_sub,
        trough_idx=trough_idx,
        trough_month=f'M{trough_idx}',
        trough_val=trough_val,
        trough_depth=trough_depth,
        payback_months=payback_months,
        payback_label=payback_label,
        cross_month=cross_month,
        m12_cum=cum[-1],
        m12_deficit=r2(-cum[-1]) if cum[-1] < 0 else 0.0,
    )


def evaluate_all():
    results = {}
    for p in PLANS:
        inp = derive_plan_inputs(p)
        opt_r, pess_r = build_retention_curves(inp['base_r'], inp['scalper_high'])
        scen_base = simulate_cashflows(inp['std_cm_m0'], inp['m0_net_acq'], inp['std_cm_ren'], p['ren_subs'], inp['base_r'])
        scen_opt = simulate_cashflows(inp['std_cm_m0'], inp['m0_net_acq'], inp['std_cm_ren'], p['ren_subs'], opt_r)
        scen_pess = simulate_cashflows(inp['std_cm_m0'], inp['m0_net_acq'], inp['std_cm_ren'], p['ren_subs'], pess_r)

        flipped = (scen_base['payback_months'] is not None) and (scen_pess['payback_months'] is None)
        max_trough_depth = max(scen_base['trough_depth'], scen_opt['trough_depth'], scen_pess['trough_depth'])
        hit_trough_redline = max_trough_depth > TROUGH_REDLINE
        hit_pess_fail = (scen_pess['payback_months'] is None)
        is_high_risk = hit_trough_redline or hit_pess_fail

        if is_high_risk:
            tier = '高危防薅（禁止直续·需重构）'
        elif scen_pess['payback_months'] > WARN_PAYBACK_MONTHS:
            tier = '临界观察（保留但控量预警）'
        else:
            tier = '低风险稳健（2026直接主推）'

        results[p['id']] = dict(
            plan=p,
            inp=inp,
            opt=scen_opt,
            base=scen_base,
            pess=scen_pess,
            flipped=flipped,
            max_trough_depth=max_trough_depth,
            hit_trough_redline=hit_trough_redline,
            hit_pess_fail=hit_pess_fail,
            is_high_risk=is_high_risk,
            tier=tier,
        )

    ref_results = {}
    for rs in REFACTOR_SPECS:
        orig = results[rs['orig_id']]
        p = orig['plan']
        inp = orig['inp']
        std_cm_m0 = r2(rs['m0_price'] - rs['m0_cogs'] - rs['m0_fulfill'] - rs['m0_ch_fee'])
        std_cm_ren = r2(rs['ren_price'] - rs['ren_cogs'] - rs['ren_fulfill'] - rs['ren_ch_fee'])
        m0_net_acq = r2(inp['ad_cac'] + rs['m0_disc'] + rs['m0_gift'] - inp['m0_card_net'])
        base_r = inp['base_r']
        ref_pess_r = [base_r[0], base_r[1]]
        for m in range(2, 13):
            ref_pess_r.append(round(max(0.0, min(ref_pess_r[-1], base_r[m] - REFACTOR_PESS_DROP)), 4))
        sim_ref_pess = simulate_cashflows(std_cm_m0, m0_net_acq, std_cm_ren, rs['ren_subs'], ref_pess_r)
        sim_ref_base = simulate_cashflows(std_cm_m0, m0_net_acq, std_cm_ren, rs['ren_subs'], base_r)
        ref_results[rs['ref_id']] = dict(
            spec=rs,
            orig_id=rs['orig_id'],
            std_cm_m0=std_cm_m0,
            std_cm_ren=std_cm_ren,
            m0_net_acq=m0_net_acq,
            base=sim_ref_base,
            pess=sim_ref_pess,
            trough_saved=r2(orig['pess']['trough_depth'] - sim_ref_pess['trough_depth']),
            m12_gain=r2(sim_ref_pess['m12_cum'] - orig['pess']['m12_cum']),
        )
    return results, ref_results


RES, REF_RES = evaluate_all()


# ============================================================
# Excel 生成辅助函数
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths, warn_rows=None, ok_rows=None):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for idx, row in enumerate(rows, 1):
        ws.append(row)
        r_num = idx + 2
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_num, column=c_idx)
            cell.border = THIN_BORDER
            if isinstance(cell.value, float):
                cell.number_format = '#,##0.00'
            if warn_rows and idx in warn_rows:
                cell.fill = WARN_FILL
            elif ok_rows and idx in ok_rows:
                cell.fill = OK_FILL
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 生成 5 份附件（每份 >= 3000B）
# ============================================================
def generate_attachments():
    # ---------- 附件01：拉新补贴方案与赠品BOM主档 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = []
    bom_rows = []
    ren_rows = []
    for p in PLANS:
        inp = RES[p['id']]['inp']
        m_rows.append([
            p['id'], p['name'], p['channel'], p['plan_type'], p['launch_month'], p['cohort_size'],
            p['ad_feed'], p['ad_search'], inp['ad_cac'], p['m0_disc'],
            p['card_name'], p['card_gross'], p['card_fee'], inp['m0_card_net'],
            inp['m0_gift'], inp['m0_net_acq'],
        ])
        for sku, gname, qty, price, ship in p['gift_bom']:
            bom_rows.append([
                p['id'], p['name'], sku, gname, qty, price, ship, r2(qty * price + ship),
            ])
        ren_rows.append([p['id'], p['name']] + [r2(p['ren_subs'].get(m, 0.0)) for m in range(13)] + [inp['nom_ren_sub']])

    write_table(
        wb, '方案主档与补贴成本',
        f'棉朵BloomBaby 2025付费黑卡及纸尿裤周期购6大拉新补贴方案主档（锚点 {ANCHOR_DATE} · 单位：CNY）',
        ['方案ID', '方案名称', '投放渠道', '方案类型', '测试上线月', '测试队列人数',
         '信息流/达人投放费(元)', '搜索/裂变投流费(元)', '显性获客广告费合计(元)', '首单直降补贴(元)',
         '会员卡类型', '卡费实付面值(元)', '开卡通道费(元)', '首月实收卡费净额(元)',
         'M0实物赠品含运费(元)', 'M0净获客补贴投入(元)'],
        m_rows, [8, 28, 16, 18, 12, 14, 18, 18, 18, 16, 16, 15, 14, 18, 18, 18],
    )
    write_table(
        wb, '实物赠品BOM与寄送成本',
        'M0首单实物赠品采购BOM与寄送包装运费明细（单位：CNY/人）',
        ['方案ID', '方案名称', 'SKU/成本项编码', '赠品/包装运费名称', '数量', '单件采购价(元)', '单独包装/增量运费(元)', '小计金额(元)'],
        bom_rows, [8, 28, 14, 32, 8, 14, 20, 14],
    )
    write_table(
        wb, 'M1至M12阶梯续订让利',
        '各方案M0~M12单在网用户阶梯续订让利/返现明细（单位：CNY/活跃订阅用户）',
        ['方案ID', '方案名称'] + MONTHS + ['名义续订让利合计(元)'],
        ren_rows, [8, 28] + [9] * 13 + [18],
    )
    wb.save(os.path.join(ATT, '附件01_拉新补贴方案与赠品BOM主档.xlsx'))

    # ---------- 附件02：周期购商品毛利与履约成本 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sku_rows = []
    for p in PLANS:
        inp = RES[p['id']]['inp']
        sku_rows.append([
            p['id'], p['name'], p['channel'], 'M0首单期',
            p['m0_pack'], p['m0_price'], p['m0_cogs'], p['m0_fulfill'], p['m0_ch_fee'], inp['std_cm_m0'],
        ])
        sku_rows.append([
            p['id'], p['name'], p['channel'], 'M1~M12续订期',
            p['ren_pack'], p['ren_price'], p['ren_cogs'], p['ren_fulfill'], p['ren_ch_fee'], inp['std_cm_ren'],
        ])
    write_table(
        wb, '单期商品BOM与毛利核算',
        f'棉朵BloomBaby周期购标准单期营收、COGS、履约及渠道扣点拆解（{ANCHOR_DATE} · 纯CNY）',
        ['方案ID', '方案名称', '投放渠道', '期次口径', '商品套组规格',
         '标准正价营收(元)', '商品采购COGS(元)', '仓配与尾程运费(元)', '渠道基础佣金/支付费(元)', '标准单期毛利贡献(元)'],
        sku_rows, [8, 28, 16, 14, 34, 16, 16, 18, 20, 18],
    )
    write_table(
        wb, '渠道结算与口径说明',
        '纯CNY国内渠道单位经济性核算口径声明',
        ['口径项目', '说明'],
        [
            ['货币与区域边界', '全部6套方案均为棉朵BloomBaby国内微信小程序私域及天猫旗舰店业务，100%人民币(CNY)即时结算，不涉及跨境汇率或平台长账期占资。'],
            ['标准单期毛利贡献', '标准单期毛利贡献 = 标准正价营收 - 商品采购COGS - 仓配与尾程运费 - 渠道基础佣金/支付费；该毛利尚未扣除附件01中的显性广告费、首单直降、实物赠品及阶梯续订让利。'],
            ['S04试用装特殊口径', 'S04（天猫1元试用）M0发放单包试用正装（标价69元，COGS 30元，履约9元，基础费1元，标准毛利29元），经M0首单直降68元后实收1元；M1起自动转入标准2包月箱（标价148元，标准毛利57元）。'],
            ['通道费率差异', '微信小程序私域按基础支付通道费计提约0.6%~0.7%（标准箱约1元/单）；天猫旗舰店按母婴纸尿裤类目佣金及技术服务费计提约5%（约7~8元/单）。'],
        ],
        [22, 96],
    )
    wb.save(os.path.join(ATT, '附件02_周期购商品毛利与履约成本.xlsx'))

    # ---------- 附件03：测试队列M0至M12基准留存曲线 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    cnt_rows = []
    rate_rows = []
    for p in PLANS:
        inp = RES[p['id']]['inp']
        cnt_rows.append([p['id'], p['name'], p['channel'], p['cohort_size']] + p['active_users'])
        rate_rows.append([p['id'], p['name'], p['channel']] + [f'{r * 100:.1f}%' for r in inp['base_r']])
    write_table(
        wb, '测试队列实测在网人数',
        f'2025年测试队列M0~M12月度活跃续订人数追踪（{ANCHOR_DATE}校准 · 单位：人）',
        ['方案ID', '方案名称', '投放渠道', 'M0初始人数'] + MONTHS,
        cnt_rows, [8, 28, 16, 12] + [8] * 13,
    )
    write_table(
        wb, '基准月度留存率序列',
        '基准情景（Base）M0~M12月度留存率 = 当期在网人数 ÷ M0初始人数',
        ['方案ID', '方案名称', '投放渠道'] + MONTHS,
        rate_rows, [8, 28, 16] + [8] * 13,
    )
    wb.save(os.path.join(ATT, '附件03_测试队列M0至M12基准留存曲线.xlsx'))

    # ---------- 附件04：退订原因与羊毛党风险监测 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ch_rows = []
    risk_rows = []
    for p in PLANS:
        inp = RES[p['id']]['inp']
        cr = p['churn_reasons']
        ch_rows.append([
            p['id'], p['name'], p['cohort_size'], p['active_users'][3], inp['total_churn_m3'],
            cr['薅完首单赠品/试用即退'], cr['领完M1-M2大额续订券即退'], inp['scalper_cnt'],
            f"{inp['scalper_ratio'] * 100:.1f}%",
            cr['宝宝升码/尺码切换'], cr['竞品比价流失'], cr['物流/包装体验不满'],
        ])
        risk_rows.append([
            p['id'], p['name'], f"{inp['scalper_ratio'] * 100:.1f}%",
            '是（≥35.0%）' if inp['scalper_high'] else '否（<35.0%）',
            '高危羊毛暴露' if inp['scalper_high'] else '中低风险暴露',
            '-15.0pp',
            '-25.0pp（二次断崖）' if inp['scalper_high'] else '-15.0pp（温和压力）',
            'M2~M3集中薅完首单/M1-M2大额权益后集中退订，需重点防薅' if inp['scalper_high'] else '退订以自然升码及正常比价为主',
        ])
    write_table(
        wb, '前3期退订样本原因拆解',
        '各方案M1~M3（前3期）累计退订原因归因与羊毛党识别统计（人数与附件03 M0-M3差额严格勾稽）',
        ['方案ID', '方案名称', 'M0初始人数', 'M3在网人数', '前3期总退订人数',
         '薅完首单赠品/试用即退', '领完M1-M2大额续订券即退', '羊毛党特征退订合计', '羊毛党退订占比',
         '宝宝升码/尺码切换', '竞品比价流失', '物流/包装体验不满'],
        ch_rows, [8, 28, 12, 12, 14, 18, 20, 16, 14, 16, 14, 16],
    )
    write_table(
        wb, '羊毛党集中退订压力参数',
        '悲观羊毛党压力情景（Pessimistic-Churn）M2~M3及后续期断崖退订冲击参数认定',
        ['方案ID', '方案名称', '羊毛党退订占比', '是否命中高危阈值(≥35%)', '羊毛暴露定级',
         'M2留存冲击幅度', 'M3~M12留存冲击幅度', '风控诊断结论'],
        risk_rows, [8, 28, 14, 20, 14, 15, 20, 44],
        warn_rows={i for i, p in enumerate(PLANS, 1) if RES[p['id']]['inp']['scalper_high']},
    )
    wb.save(os.path.join(ATT, '附件04_退订原因与羊毛党风险监测.xlsx'))

    # ---------- 附件05：回收周期核算与防薅评估规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['SUB-01', '全口径补贴投入与净获客峰值',
         'M0净获客补贴投入 = 显性获客广告费 + 首单直降补贴 + M0实物赠品采购含运费 − 首月实收会员卡费净额（会员卡实付面值 − 开卡通道费）。全口径净补贴总投入 = M0净获客补贴投入 + Σ(m=1..12) 第m期阶梯续订让利 × R_m（另可列示名义未加权续订让利总额作备查）。',
         '严格剔除重复计算，会员卡费净额直接对冲M0投入'],
        ['SUB-02', '月度与累计净现金流公式',
         'M0净现金流 CF_0 = M0首单标准毛利贡献 − M0净获客补贴投入；第m期(m=1..12)净现金流 CF_m = (续订期标准单期毛利贡献 − 第m期阶梯续订让利) × R_m；第m期累计净现金流 Cum_m = Σ(k=0..m) CF_k。',
         '逐期保留两位小数（元/人）累加'],
        ['SUB-03', '回收周期线性插值公式',
         '若 Cum_0 ≥ 0，回收期为0.0个月；否则取首个使 Cum_t ≥ 0 (t∈[1,12]) 的期次 t，按线性插值精确至0.1个月：Payback = (t − 1) + (−Cum_{t−1}) / (Cum_t − Cum_{t−1})。若至 M12 仍有 Cum_12 < 0，判定为「>12月未回本」并如实披露 M12 累计亏空额（|Cum_12| 元/人）。',
         '严禁向上取整按整月估算'],
        ['SUB-04', '三情景留存压力曲线规则',
         '①基准情景(Base)：取附件03实测留存率 R_base[m]；②乐观情景(Optimistic)：M0/M1不变，M2~M12提升+5pp且受单调不增及100%封顶约束：R_opt[m]=min(R_opt[m-1], 100%, R_base[m]+5%)；③悲观羊毛党压力(Pessimistic-Churn)：M0/M1维持基准，M2统一降-15pp；M3~M12结合附件04羊毛占比判定，若<35%维持-15pp，若≥35%（高危暴露）触发二次断崖降至-25pp，均满足非负及单调不增：R_pess[m]=max(0%, min(R_pess[m-1], R_base[m]-Δ_m))。',
         '三情景M0均=100%，M1保持基准'],
        ['SUB-05', '最大现金流谷底深度定义',
         '最大现金流谷底（Peak Cash Trough）= min_{0≤m≤12} Cum_m，同步记录谷底发生期次（谷底月份 M*）及谷底深度 |min Cum_m|（元/人）。当 M1/M2 续订让利大于当期标准毛利时（CF_1<0 或 CF_2<0），累计现金流继续下探，谷底将由 M0 后移至 M1 或 M2。',
         '必须同时核算谷底深度与谷底发生月份'],
        ['SUB-06', '2026年续约分级决策矩阵',
         '低风险稳健：三情景均≤6.0月回本且最大谷底深度≤120.00元/人 → 2026直接保留主推；临界观察：三情景均可在12月内回本且谷底≤120.00元/人，但悲观>6.0月 → 保留但控量预警；高危防薅：命中SUB-07任一红线 → 禁止直接续约，必须防薅重构。',
         '6.0月为悲观情景警戒线'],
        ['SUB-07', '高危防薅强制重构红线',
         '满足以下任一条即判定为高危防薅方案，触发SUB-08强制重构测算：①悲观羊毛党压力情景下「>12月未回本」；②任一情景下最大累计现金流谷底深度 > 120.00 元/人（即 Cum_min < -120.00 元/人）。',
         '双红线一票否决直接续约'],
        ['SUB-08', '防薅重构方案定量改造规则',
         '针对触发红线方案按三类模式改造并在悲观情景下重算（因锁连续3期门槛或延后兑现礼盒前置劝退纯短线羊毛党，M2~M12悲观留存冲击由-15pp/-25pp统一收敛为 -10.0pp）：模式A（S05赠品延后兑现）M0仅发16元基础体验礼，大礼盒拆延至M1(30元)/M2(40元)连续兑现，M1/M2现金券分别调降至20元/8元（合并让利+赠品为M1=50元、M2=48元）；模式B（S04取消无门槛1元试用）改为签约连续3期首单7折尝鲜（标准月箱148元直降44元）且取消独立快递气泡袋，随箱赠湿巾成本降至8元；模式C（S03取消M1/M2倒挂补贴）将M1/M2续订让利降至28元/28元，高额感恩返券36元延至第3期(M3)锁期兑现。',
         '改造前后均以悲观情景验证谷底与回本修复'],
    ]
    write_table(
        wb, '评估规则总表',
        f'棉朵BloomBaby 会员与周期购客户回收周期及防薅评估规则（SUB-01~08 · {ANCHOR_DATE}）',
        ['规则编号', '规则名称', '规则公式与执行标准', '审计说明'],
        rules, [12, 24, 96, 30],
    )
    params = [
        ['羊毛党高危暴露阈值', '35.0%', '前3期退订中羊毛党特征占比 ≥ 35.0% 触发高危暴露', 'SUB-04 / 附件04'],
        ['乐观情景留存提升', '+5.0pp', 'M2~M12 在基准留存上加5个百分点，受单调及100%上限约束', 'SUB-04'],
        ['悲观情景M2冲击', '-15.0pp', '全方案 M2 留存基准减15个百分点', 'SUB-04'],
        ['悲观情景M3~M12冲击（中低风险）', '-15.0pp', '羊毛占比 < 35% 方案，M3~M12 延续 -15pp', 'SUB-04 / 附件04'],
        ['悲观情景M3~M12冲击（高危暴露）', '-25.0pp', '羊毛占比 ≥ 35% 方案，M3~M12 叠加二次断崖至 -25pp', 'SUB-04 / 附件04'],
        ['最大现金流谷底红线', '120.00 元/人', '任意情景 Cum_min < -120.00 元/人 触发高危重构', 'SUB-05 / SUB-07'],
        ['回收周期警戒线 / 断崖线', '6.0月 / 12.0月', '悲观>6.0月为临界观察；>12月未回本触发高危重构', 'SUB-03 / SUB-06 / SUB-07'],
        ['重构后悲观留存冲击（M2~M12）', '-10.0pp', '经锁3期/延后兑现改造后，M2~M12 悲观压力收敛至 -10pp', 'SUB-08'],
        ['S03_R 重构参数', 'M1=28 / M2=28 / M3=36', 'M0/标准毛利维持57元，M0直降32/赠品14', 'SUB-08'],
        ['S04_R 重构参数', '首单直降44 / 赠品8 / 标准箱毛利57', '取消1元单包试用，改标准月箱7折+合箱发湿巾；M1=24/M2=12', 'SUB-08'],
        ['S05_R 重构参数', 'M0赠品16 / M1=50(20券+30礼) / M2=48(8券+40礼)', '大礼盒86元拆分为16+30+40三期兑现，消除M1负毛利', 'SUB-08'],
    ]
    write_table(
        wb, '规则参数与防薅阈值表',
        '规则定量参数与重构参数速查字典',
        ['参数项', '数值/阈值', '应用说明', '依据规则'],
        params, [28, 30, 56, 18],
    )
    wb.save(os.path.join(ATT, '附件05_回收周期核算与防薅评估规则.xlsx'))


# ============================================================
# 生成交付物：周期购与黑卡拉新补贴回收周期及防薅评估台账.xlsx（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 回收周期与决策总览
    ov_rows = []
    warn_set, ok_set = set(), set()
    for idx, p in enumerate(PLANS, 1):
        r = RES[p['id']]
        inp = r['inp']
        b, o, ps = r['base'], r['opt'], r['pess']
        ov_rows.append([
            p['id'], p['name'], p['channel'], p['plan_type'], p['cohort_size'],
            inp['m0_net_acq'], b['cfs'][0], b['weighted_ren_sub'], b['total_net_sub'],
            o['payback_label'], b['payback_label'], ps['payback_label'],
            '是（回本→未回本）' if r['flipped'] else '否',
            ps['m12_cum'],
            f"{b['trough_month']} / {ps['trough_month']}",
            f"{b['trough_depth']:.2f} / {ps['trough_depth']:.2f}",
            f"{inp['scalper_ratio'] * 100:.1f}%",
            '是' if r['is_high_risk'] else '否',
            r['tier'],
        ])
        if r['is_high_risk']:
            warn_set.add(idx)
        elif '低风险' in r['tier']:
            ok_set.add(idx)
    write_table(
        wb, '回收周期与决策总览',
        f'棉朵BloomBaby 付费黑卡与纸尿裤周期购6大拉新方案回收周期及防薅决策总览（{ANCHOR_DATE} · CNY）',
        ['方案ID', '方案名称', '投放渠道', '方案类型', '测试人数',
         'M0净获客补贴投入(元)', 'M0首月净现金流(元)', '基准加权续订让利(元)', '全口径基准净补贴(元)',
         '乐观回收期(月)', '基准回收期(月)', '悲观回收期(月)', '是否翻转未回本',
         '悲观M12累计净现金流(元)', '谷底月份(基准/悲观)', '最大谷底深度(基准/悲观,元)',
         '羊毛党退订占比', '是否高危防薅', '2026年续约决策建议'],
        ov_rows, [8, 28, 16, 16, 10, 16, 16, 16, 16, 13, 13, 14, 16, 18, 16, 20, 14, 12, 26],
        warn_rows=warn_set, ok_rows=ok_set,
    )

    # Sheet 2: 全口径补贴与单期毛利拆解
    sub_rows = []
    for p in PLANS:
        r = RES[p['id']]
        inp = r['inp']
        sub_rows.append([
            p['id'], p['name'], inp['std_cm_m0'], inp['std_cm_ren'],
            p['ad_feed'], p['ad_search'], inp['ad_cac'],
            p['m0_disc'], inp['m0_gift'], p['card_gross'], p['card_fee'], inp['m0_card_net'],
            inp['m0_net_acq'], inp['nom_ren_sub'],
            r['opt']['weighted_ren_sub'], r['base']['weighted_ren_sub'], r['pess']['weighted_ren_sub'],
            r['opt']['total_net_sub'], r['base']['total_net_sub'], r['pess']['total_net_sub'],
        ])
    write_table(
        wb, '全口径补贴与单期毛利拆解',
        '各方案M0补贴结构、会员卡费冲减及三情景留存加权全口径净补贴明细（单位：CNY/人）',
        ['方案ID', '方案名称', 'M0标准毛利(元)', '续订期标准毛利(元)',
         '信息流投放(元)', '搜索裂变(元)', '显性广告合计(元)',
         '首单直降(元)', '实物赠品含运费(元)', '卡费实付(元)', '开卡通道费(元)', '卡费净额(元)',
         'M0净获客补贴(元)', '名义M1~M12续订让利(元)',
         '乐观加权续订让利(元)', '基准加权续订让利(元)', '悲观加权续订让利(元)',
         '乐观全口径净补贴(元)', '基准全口径净补贴(元)', '悲观全口径净补贴(元)'],
        sub_rows, [8, 28, 14, 15, 14, 14, 15, 12, 16, 12, 12, 12, 15, 18, 16, 16, 16, 16, 16, 16],
    )

    # Sheet 3: 基准情景M0至M12现金流轨迹
    base_cf_rows = []
    for p in PLANS:
        r = RES[p['id']]
        inp = r['inp']
        b = r['base']
        for m in range(13):
            ret = b['retention'][m]
            sub_m = inp['m0_net_acq'] if m == 0 else r2(p['ren_subs'].get(m, 0.0))
            cm_m = inp['std_cm_m0'] if m == 0 else inp['std_cm_ren']
            flag = []
            if m == b['trough_idx']:
                flag.append('最大现金流谷底')
            if m == b['cross_month']:
                flag.append(f"首次转正(插值{b['payback_label']}月)")
            base_cf_rows.append([
                p['id'], p['name'], f'M{m}', f'{ret * 100:.1f}%',
                cm_m, sub_m, b['cfs'][m], b['cum'][m],
                '；'.join(flag) if flag else '-',
            ])
    write_table(
        wb, '基准情景M0至M12现金流轨迹',
        '基准情景（Base）6大方案M0~M12逐期留存、净现金流及累计现金流审计轨迹（单位：CNY/人）',
        ['方案ID', '方案名称', '期次', '当期基准留存率', '标准单期毛利(元)', 'M0净投入/当期续订让利(元)',
         '当期期望净现金流(元)', '累计净现金流(元)', '关键节点标记'],
        base_cf_rows, [8, 28, 8, 14, 15, 22, 18, 16, 26],
    )

    # Sheet 4: 三情景敏感性与谷底深度对比
    sens_rows = []
    for p in PLANS:
        r = RES[p['id']]
        for s_lbl, sc in [('乐观(+5pp)', r['opt']), ('基准(Base)', r['base']), ('悲观羊毛党压力', r['pess'])]:
            sens_rows.append([
                p['id'], p['name'], s_lbl,
                f"{sc['retention'][1] * 100:.1f}%", f"{sc['retention'][2] * 100:.1f}%",
                f"{sc['retention'][3] * 100:.1f}%", f"{sc['retention'][6] * 100:.1f}%",
                f"{sc['retention'][12] * 100:.1f}%",
                sc['payback_label'], sc['trough_month'], sc['trough_val'], sc['trough_depth'],
                sc['m12_cum'], sc['m12_deficit'],
            ])
    write_table(
        wb, '三情景敏感性与谷底深度对比',
        '三情景留存节点、回收周期、Peak Cash Trough（发生月份及深度）与M12盈亏对比',
        ['方案ID', '方案名称', '情景', 'M1留存', 'M2留存', 'M3留存', 'M6留存', 'M12留存',
         '回收周期(月)', '谷底月份', '谷底累计现金流(元)', '谷底深度(元/人)', 'M12累计净现金流(元)', 'M12未回本亏空额(元)'],
        sens_rows, [8, 28, 16, 10, 10, 10, 10, 10, 15, 10, 16, 14, 16, 16],
    )

    # Sheet 5: 高危方案防薅重构测算
    ref_rows = []
    for rs in REFACTOR_SPECS:
        orig = RES[rs['orig_id']]
        rf = REF_RES[rs['ref_id']]
        op, np = orig['pess'], rf['pess']
        ref_rows.append([
            rs['orig_id'], orig['plan']['name'], '改造前（悲观羊毛党压力）',
            '-', orig['inp']['m0_net_acq'],
            orig['plan']['ren_subs'].get(1, 0.0), orig['plan']['ren_subs'].get(2, 0.0), orig['plan']['ren_subs'].get(3, 0.0),
            f"{op['retention'][2] * 100:.1f}% / {op['retention'][3] * 100:.1f}%",
            op['trough_month'], op['trough_depth'], op['payback_label'], op['m12_cum'], 0.00,
        ])
        ref_rows.append([
            rs['ref_id'], orig['plan']['name'], '改造后（悲观压力-10pp收敛）',
            rs['mode'], rf['m0_net_acq'],
            rs['ren_subs'].get(1, 0.0), rs['ren_subs'].get(2, 0.0), rs['ren_subs'].get(3, 0.0),
            f"{np['retention'][2] * 100:.1f}% / {np['retention'][3] * 100:.1f}%",
            np['trough_month'], np['trough_depth'], np['payback_label'], np['m12_cum'], rf['trough_saved'],
        ])
    write_table(
        wb, '高危方案防薅重构测算',
        '高危防薅方案（S03/S04/S05）按SUB-08改造前后悲观情景回收期与谷底深度修复对比',
        ['方案编码', '原方案名称', '对比阶段', '防薅重构核心措施', 'M0净获客投入(元)',
         'M1续订成本(元)', 'M2续订成本(元)', 'M3续订成本(元)', '悲观M2/M3留存',
         '悲观谷底月', '悲观谷底深度(元/人)', '悲观回收期(月)', '悲观M12净现金流(元)', '谷底深度收窄改善(元/人)'],
        ref_rows, [10, 26, 22, 48, 15, 14, 14, 14, 16, 11, 16, 15, 16, 18],
        ok_rows={2, 4, 6},
    )

    # Sheet 6: 口径与规则依据说明
    cal_rows = [
        ['M0净获客补贴投入', '显性获客广告费 + 首单直降补贴 + M0实物赠品采购含运费 − 首月实收会员卡费净额', 'SUB-01 / 附件01'],
        ['月度与累计净现金流', 'M0 = 标准毛利 − M0净获客投入；M1~M12 = (标准毛利 − 当期续订让利) × R_m；Cum_m = ΣCF_k', 'SUB-02 / 附件02'],
        ['线性插值回收期', 'Payback = (t−1) + (−Cum_{t−1}) / (Cum_t − Cum_{t−1})，精确到0.1月；Cum_12<0 判「>12月未回本」', 'SUB-03'],
        ['三情景留存曲线', '基准=附件03实测；乐观=M2~M12加+5pp（单调≤100%）；悲观=M2降-15pp，M3~M12中低风险-15pp/高危(≥35%)-25pp', 'SUB-04 / 附件03/04'],
        ['最大现金流谷底深度', 'Peak Cash Trough = min_{0≤m≤12} Cum_m；S03谷底在M2（-103.66基准/-99.61悲观）、S05谷底在M1（-140.26）', 'SUB-05'],
        ['防薅双红线与决策', '悲观>12月未回本 OR 谷底深度>120元/人 → 高危重构（S03/S04/S05）；S01/S02直接主推；S06临界控量观察', 'SUB-06 / SUB-07'],
        ['防薅重构修复效应', 'S03_R悲观由未回本修至3.6月(谷底M0 67.00)；S04_R修至3.3月(谷底M0 77.00)；S05_R修至4.0月(谷底M0 57.00)', 'SUB-08'],
        ['与姊妹题T6口径边界', '纯CNY、国内微信小程序私域及天猫旗舰店会员/周期购补贴测试；不含跨境站、多币种汇率及平台T+14/21/30账期占资', '任务口径边界'],
    ]
    write_table(
        wb, '口径与规则依据说明',
        '关键计算口径、判例摘要及附件数据血缘',
        ['口径/判例项', '公式定义与核验结论', '依据规则与来源'],
        cal_rows, [22, 86, 22],
    )

    wb.save(os.path.join(DEL, '周期购与黑卡拉新补贴回收周期及防薅评估台账.xlsx'))


def build_stats():
    plans_out = {}
    for p in PLANS:
        pid = p['id']
        r = RES[pid]
        inp = r['inp']
        plans_out[pid] = dict(
            name=p['name'],
            channel=p['channel'],
            plan_type=p['plan_type'],
            cohort_size=p['cohort_size'],
            ad_cac=inp['ad_cac'],
            m0_disc=p['m0_disc'],
            m0_gift=inp['m0_gift'],
            m0_card_net=inp['m0_card_net'],
            m0_net_acq=inp['m0_net_acq'],
            std_cm_m0=inp['std_cm_m0'],
            std_cm_ren=inp['std_cm_ren'],
            nom_ren_sub=inp['nom_ren_sub'],
            scalper_cnt=inp['scalper_cnt'],
            total_churn_m3=inp['total_churn_m3'],
            scalper_ratio_pct=r1(inp['scalper_ratio'] * 100),
            scalper_high=inp['scalper_high'],
            flipped=r['flipped'],
            is_high_risk=r['is_high_risk'],
            tier=r['tier'],
            opt=dict(
                payback=r['opt']['payback_label'],
                trough_month=r['opt']['trough_month'],
                trough_val=r['opt']['trough_val'],
                trough_depth=r['opt']['trough_depth'],
                weighted_ren_sub=r['opt']['weighted_ren_sub'],
                total_net_sub=r['opt']['total_net_sub'],
                m12_cum=r['opt']['m12_cum'],
            ),
            base=dict(
                payback=r['base']['payback_label'],
                trough_month=r['base']['trough_month'],
                trough_val=r['base']['trough_val'],
                trough_depth=r['base']['trough_depth'],
                weighted_ren_sub=r['base']['weighted_ren_sub'],
                total_net_sub=r['base']['total_net_sub'],
                m12_cum=r['base']['m12_cum'],
                cfs=r['base']['cfs'],
                cum=r['base']['cum'],
            ),
            pess=dict(
                payback=r['pess']['payback_label'],
                trough_month=r['pess']['trough_month'],
                trough_val=r['pess']['trough_val'],
                trough_depth=r['pess']['trough_depth'],
                weighted_ren_sub=r['pess']['weighted_ren_sub'],
                total_net_sub=r['pess']['total_net_sub'],
                m12_cum=r['pess']['m12_cum'],
                m12_deficit=r['pess']['m12_deficit'],
                cfs=r['pess']['cfs'],
                cum=r['pess']['cum'],
            ),
        )

    ref_out = {}
    for rs in REFACTOR_SPECS:
        rf = REF_RES[rs['ref_id']]
        orig = RES[rs['orig_id']]
        ref_out[rs['ref_id']] = dict(
            orig_id=rs['orig_id'],
            mode=rs['mode'],
            m0_net_acq=rf['m0_net_acq'],
            base_payback=rf['base']['payback_label'],
            pess_payback=rf['pess']['payback_label'],
            pess_trough_month=rf['pess']['trough_month'],
            pess_trough_val=rf['pess']['trough_val'],
            pess_trough_depth=rf['pess']['trough_depth'],
            pess_m12_cum=rf['pess']['m12_cum'],
            trough_saved=rf['trough_saved'],
            m12_gain=rf['m12_gain'],
            orig_pess_trough_depth=orig['pess']['trough_depth'],
            orig_pess_m12_cum=orig['pess']['m12_cum'],
        )

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby付费母婴黑卡会员与纸尿裤周期购6大拉新补贴方案回收周期与防薅敏感性压力测试',
        anchor_date=ANCHOR_DATE,
        currency='CNY',
        thresholds=dict(
            scalper_ratio_pct=r1(SCALPER_THRESHOLD * 100),
            opt_lift_pp=5.0,
            pess_m2_drop_pp=15.0,
            pess_m3_low_drop_pp=15.0,
            pess_m3_high_drop_pp=25.0,
            trough_redline=TROUGH_REDLINE,
            warn_payback_months=WARN_PAYBACK_MONTHS,
            refactor_pess_drop_pp=10.0,
        ),
        plans=plans_out,
        refactored=ref_out,
        summary=dict(
            keep_push=[p['id'] for p in PLANS if '低风险' in RES[p['id']]['tier']],
            watch_limit=[p['id'] for p in PLANS if '临界' in RES[p['id']]['tier']],
            high_risk=[p['id'] for p in PLANS if RES[p['id']]['is_high_risk']],
            flipped_to_unrecovered=[p['id'] for p in PLANS if RES[p['id']]['flipped']],
            trough_shifted_after_m0=[p['id'] for p in PLANS if RES[p['id']]['base']['trough_idx'] > 0],
            trough_over_redline=[p['id'] for p in PLANS if RES[p['id']]['hit_trough_redline']],
        ),
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    for p in PLANS:
        pid = p['id']
        s = stats['plans'][pid]
        print(
            f"{pid} ({p['channel']}): M0_acq={s['m0_net_acq']} M0_CF={s['base']['cfs'][0]} | "
            f"Opt={s['opt']['payback']}M Base={s['base']['payback']}M Pess={s['pess']['payback']} | "
            f"Trough_Base={s['base']['trough_month']}({s['base']['trough_val']}) "
            f"Trough_Pess={s['pess']['trough_month']}({s['pess']['trough_val']}) | "
            f"Scalper={s['scalper_ratio_pct']}% -> {s['tier']}"
        )
    for rid, rv in stats['refactored'].items():
        print(
            f"{rid}: Pess_PB={rv['pess_payback']}M | Trough={rv['pess_trough_month']}({rv['pess_trough_val']}) "
            f"[saved {rv['trough_saved']}] | M12={rv['pess_m12_cum']} [+{rv['m12_gain']}]"
        )


if __name__ == '__main__':
    main()
