#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037498101845796 测算跨境税费影响（P2 meta_hit=false）
# 场景：棉朵BloomBaby 中国跨境进口保税 1210 综合税 vs 一般贸易完税与 ¥5,000 单次限额测算。
# 时间锚点：2025-11-18（天猫国际/京东国际保税仓双11复盘与双12税负切换评审），纯 CNY 口径。
# 差异化：聚焦中国跨境进口保税 1210 综合税（含消费税阈值 ¥10/ml 与 ¥15/g 跳档、完税价格含运保、
# 超 ¥5,000 单次限额与 ¥26,000 年度限额、商家包税毛利侵蚀与四类切换决策）。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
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

TID = '7709037498101845796'
EVAL_DATE = '2025-11-18'

# ============================================================
# 政策参数与税费口径（全部显式写入附件05与对应附件）
# ============================================================
FX_RATES = {'EUR': 7.80, 'USD': 7.10}
VAT_RATE = 0.13
CONS_RATE_HIGH = 0.15
DISCOUNT_1210 = 0.70
COSM_ML_THRESHOLD = 10.0   # 元/ml（含）触发15%消费税
COSM_G_THRESHOLD = 15.0    # 元/g（含）触发15%消费税
SINGLE_LIMIT = 5000.0      # 单次交易限额（元）
ANNUAL_LIMIT = 26000.0     # 年度个人限额（元）

MARGIN_FLOORS = {
    '婴幼儿奶粉': 0.20,
    '进口辅食': 0.20,
    '常规洗护': 0.20,
    '高端护肤': 0.20,
    '喂养用品': 0.20,
    '出行大件': 0.18,
}

# 天猫国际 / 京东国际费率参数（附件04）
PLATFORM_COMM = {
    '天猫国际': {
        '婴幼儿奶粉': 0.020, '进口辅食': 0.030, '常规洗护': 0.045,
        '高端护肤': 0.045, '喂养用品': 0.040, '出行大件': 0.040,
    },
    '京东国际': {
        '婴幼儿奶粉': 0.025, '进口辅食': 0.035, '常规洗护': 0.050,
        '高端护肤': 0.050, '喂养用品': 0.045, '出行大件': 0.040,
    },
}
PLATFORM_PAY_RATE = {'天猫国际': 0.010, '京东国际': 0.012}
FULFILL_TIERS = [
    ('≤0.5kg', 0.0, 0.5, {'天猫国际': 12.0, '京东国际': 13.0}),
    ('(0.5,1.5]kg', 0.5, 1.5, {'天猫国际': 16.0, '京东国际': 17.0}),
    ('(1.5,5.0]kg', 1.5, 5.0, {'天猫国际': 28.0, '京东国际': 30.0}),
    ('>5.0kg', 5.0, 9999.0, {'天猫国际': 65.0, '京东国际': 68.0}),
]


def fulfill_fee(platform, weight_kg):
    for label, lo, hi, fees in FULFILL_TIERS:
        if lo < weight_kg <= hi or (lo == 0.0 and weight_kg <= hi):
            return fees[platform], label
    raise ValueError(f'Invalid weight {weight_kg}')


# ============================================================
# 12 个棉朵BloomBaby 跨境进口核心 SKU（全部为原始输入）
# ============================================================
SKUS = [
    dict(
        sku='IF-S1-800', name='进口1段婴幼儿配方奶粉800g', cat='婴幼儿奶粉',
        tax_class='常规母婴', channel='天猫国际', curr='EUR',
        proc_fx=25.00, intl_fx=3.50, wh_fee=6.00,
        decl_price=332.00, pre_freight=8.00,
        net_val=800.0, net_unit='g', weight=0.95, splittable='是',
        hs='1901.1010', mfn=0.15, monthly_qty=620,
        pack_fix=None, note='核心引流低毛利：包税后跌破20%底线',
    ),
    dict(
        sku='AP-120', name='有机婴幼儿苹果西梅果泥480g(4袋)', cat='进口辅食',
        tax_class='常规母婴', channel='天猫国际', curr='USD',
        proc_fx=5.80, intl_fx=1.60, wh_fee=3.50,
        decl_price=104.00, pre_freight=6.00,
        net_val=480.0, net_unit='g', weight=0.55, splittable='是',
        hs='2007.1000', mfn=0.15, monthly_qty=840,
        pack_fix=None, note='低客单辅食：履约+包税挤压后低于20%底线',
    ),
    dict(
        sku='BS-300', name='进口二类婴儿洗发沐浴露300ml', cat='常规洗护',
        tax_class='常规洗护护肤', channel='天猫国际', curr='EUR',
        proc_fx=5.50, intl_fx=1.50, wh_fee=3.00,
        decl_price=118.00, pre_freight=8.00,
        net_val=300.0, net_unit='ml', weight=0.40, splittable='是',
        hs='3401.3000', mfn=0.065, monthly_qty=950,
        pack_fix=None, note='常规洗护：单位完税价远低于¥10/ml阈值',
    ),
    dict(
        sku='CM-50', name='进口洋甘菊舒缓护臀膏50g', cat='常规洗护',
        tax_class='常规洗护护肤', channel='京东国际', curr='USD',
        proc_fx=7.80, intl_fx=1.20, wh_fee=3.00,
        decl_price=152.00, pre_freight=8.00,
        net_val=50.0, net_unit='g', weight=0.15, splittable='是',
        hs='3304.9900', mfn=0.065, monthly_qty=710,
        pack_fix=None, note='常规护肤：单位完税价远低于¥15/g阈值',
    ),
    dict(
        sku='FC-30', name='婴儿角鲨烷修护精华乳30ml', cat='高端护肤',
        tax_class='高端洗护护肤', channel='天猫国际', curr='EUR',
        proc_fx=18.00, intl_fx=2.00, wh_fee=4.00,
        decl_price=286.00, pre_freight=8.00,
        net_val=30.0, net_unit='ml', weight=0.18, splittable='是',
        hs='3304.9900', mfn=0.065, monthly_qty=430,
        pack_fix=None, note='临界未触发：完税¥294/30ml=¥9.80/ml<¥10/ml',
    ),
    dict(
        sku='FC-30P', name='高端婴儿特润浓缩面霜30ml', cat='高端护肤',
        tax_class='高端洗护护肤', channel='天猫国际', curr='EUR',
        proc_fx=18.50, intl_fx=2.50, wh_fee=4.00,
        decl_price=298.00, pre_freight=17.00,
        net_val=30.0, net_unit='ml', weight=0.20, splittable='是',
        hs='3304.9900', mfn=0.065, monthly_qty=260,
        pack_fix=dict(new_val=35.0, new_unit='ml', add_proc_fx=1.20, desc='30ml改35ml正装(¥9.00/ml)'),
        note='临界触发15%消费税：申报¥298+运保¥17=完税¥315→¥10.50/ml',
    ),
    dict(
        sku='CM-15G', name='高端有机浓缩护臀精华膏15g', cat='高端护肤',
        tax_class='高端洗护护肤', channel='京东国际', curr='EUR',
        proc_fx=14.00, intl_fx=1.50, wh_fee=3.50,
        decl_price=232.00, pre_freight=8.00,
        net_val=15.0, net_unit='g', weight=0.10, splittable='是',
        hs='3304.9900', mfn=0.065, monthly_qty=210,
        pack_fix=dict(new_val=20.0, new_unit='g', add_proc_fx=1.00, desc='15g改20g装(¥12.00/g)'),
        note='按克触发15%消费税：完税¥240/15g=¥16.00/g≥¥15/g',
    ),
    dict(
        sku='BF-150G', name='高硼硅玻璃防胀气奶瓶150ml', cat='喂养用品',
        tax_class='常规母婴', channel='天猫国际', curr='EUR',
        proc_fx=6.20, intl_fx=1.30, wh_fee=3.00,
        decl_price=132.00, pre_freight=8.00,
        net_val=150.0, net_unit='ml', weight=0.28, splittable='是',
        hs='7013.4900', mfn=0.12, monthly_qty=520,
        pack_fix=None, note='常规喂养：一般贸易MFN关税12%，1210节税明显',
    ),
    dict(
        sku='PC-02', name='进口医疗级硅胶安抚奶嘴2只装', cat='喂养用品',
        tax_class='常规母婴', channel='京东国际', curr='USD',
        proc_fx=6.20, intl_fx=1.00, wh_fee=2.50,
        decl_price=117.00, pre_freight=8.00,
        net_val=2.0, net_unit='只', weight=0.12, splittable='是',
        hs='3926.9090', mfn=0.10, monthly_qty=680,
        pack_fix=None, note='轻量北美进口：维持包税仍具充足安全余量',
    ),
    dict(
        sku='CS-200P', name='高端便携式i-Size安全座椅', cat='出行大件',
        tax_class='常规母婴', channel='天猫国际', curr='EUR',
        proc_fx=195.00, intl_fx=28.00, wh_fee=30.00,
        decl_price=2860.00, pre_freight=50.00,
        net_val=1.0, net_unit='台', weight=6.80, splittable='是',
        hs='9401.8090', mfn=0.10, monthly_qty=95,
        pack_fix=None, note='单件≤¥5,000合规；与推车组合易超¥5,000须拆单',
    ),
    dict(
        sku='BB-1000', name='高端轻便折叠婴儿车', cat='出行大件',
        tax_class='常规母婴', channel='京东国际', curr='EUR',
        proc_fx=180.00, intl_fx=30.00, wh_fee=30.00,
        decl_price=2720.00, pre_freight=50.00,
        net_val=1.0, net_unit='辆', weight=9.20, splittable='是',
        hs='8715.0000', mfn=0.10, monthly_qty=110,
        pack_fix=None, note='单件≤¥5,000合规；与CS-200P组合¥5,680超限',
    ),
    dict(
        sku='BB-1100P', name='旗舰双人折叠婴儿车(不可拆整车)', cat='出行大件',
        tax_class='常规母婴', channel='天猫国际', curr='EUR',
        proc_fx=345.00, intl_fx=48.00, wh_fee=45.00,
        decl_price=5150.00, pre_freight=50.00,
        net_val=1.0, net_unit='辆', weight=13.50, splittable='否',
        hs='8715.0000', mfn=0.10, monthly_qty=28,
        pack_fix=dict(new_decl=4890.00, split_acc_decl=260.00,
                      desc='拆出睡篮/雨罩配件¥260，主车身完税¥4,940≤¥5,000'),
        note='单件完税¥5,200>¥5,000不可拆：强制按一般贸易24.30%征税',
    ),
]

SKU_MAP = {s['sku']: s for s in SKUS}
SKU_IDS = [s['sku'] for s in SKUS]


# ============================================================
# 税率与单品经济性核心计算函数
# ============================================================
def is_cosmetics_excise_triggered(s, dutiable_val=None, net_val=None):
    """判定是否触发高档化妆品15%消费税。"""
    if '洗护护肤' not in s['tax_class']:
        return False, 0.0, '非洗护护肤品类'
    dv = s['decl_price'] + s['pre_freight'] if dutiable_val is None else dutiable_val
    nv = s['net_val'] if net_val is None else net_val
    unit_v = dv / nv
    if s['net_unit'] == 'ml':
        if unit_v >= COSM_ML_THRESHOLD:
            return True, CONS_RATE_HIGH, f'单位完税价{unit_v:.2f}元/ml≥{COSM_ML_THRESHOLD:.0f}元/ml'
        return False, 0.0, f'单位完税价{unit_v:.2f}元/ml<{COSM_ML_THRESHOLD:.0f}元/ml'
    if s['net_unit'] == 'g':
        if unit_v >= COSM_G_THRESHOLD:
            return True, CONS_RATE_HIGH, f'单位完税价{unit_v:.2f}元/g≥{COSM_G_THRESHOLD:.0f}元/g'
        return False, 0.0, f'单位完税价{unit_v:.2f}元/g<{COSM_G_THRESHOLD:.0f}元/g'
    return False, 0.0, '非容量/克重计价'


def rate_1210(cons_rate):
    """1210综合税率 = ((消费税率 + 增值税率) / (1 - 消费税率)) × 0.7。"""
    return ((cons_rate + VAT_RATE) / (1.0 - cons_rate)) * DISCOUNT_1210


def rate_general_trade(mfn_rate, cons_rate):
    """一般贸易法定综合税率 = MFN关税 + (1+MFN)*(消费税+增值税)/(1-消费税)。"""
    return mfn_rate + (1.0 + mfn_rate) * (cons_rate + VAT_RATE) / (1.0 - cons_rate)


def eval_sku(s, override_channel=None, fx_mult=1.0):
    ch = override_channel or s['channel']
    fx = FX_RATES[s['curr']] * fx_mult
    landed = (s['proc_fx'] + s['intl_fx']) * fx + s['wh_fee']
    decl = s['decl_price']
    pre_fr = s['pre_freight']
    dutiable = decl + pre_fr
    unit_dutiable = dutiable / s['net_val']

    excise_hit, cons_rate, cons_reason = is_cosmetics_excise_triggered(s, dutiable, s['net_val'])
    t_1210_nominal = rate_1210(cons_rate)
    t_gen = rate_general_trade(s['mfn'], cons_rate)

    # 超¥5,000不可拆分单品须按一般贸易全额税率征税
    over_5000_single = (dutiable > SINGLE_LIMIT and s['splittable'] == '否')
    t_actual = t_gen if over_5000_single else t_1210_nominal
    tax_1210_nom = dutiable * t_1210_nominal
    tax_gen = dutiable * t_gen
    tax_actual = dutiable * t_actual
    tax_saved_vs_gen = tax_gen - tax_actual
    rate_diff_pp = (t_gen - t_actual) * 100.0

    comm_rate = PLATFORM_COMM[ch][s['cat']]
    pay_rate = PLATFORM_PAY_RATE[ch]
    fulfill, weight_tier = fulfill_fee(ch, s['weight'])
    platform_deduct = decl * (comm_rate + pay_rate)

    profit_buyer_tax = decl - landed - platform_deduct - fulfill
    margin_buyer_tax = profit_buyer_tax / decl

    profit_seller_tax = profit_buyer_tax - tax_actual
    margin_seller_tax = profit_seller_tax / decl
    erosion_pp = (tax_actual / decl) * 100.0

    # 假定未超¥5,000按9.10%时的毛利对比（专用于展示BB-1100P超限冲击）
    profit_if_1210 = profit_buyer_tax - tax_1210_nom
    margin_if_1210 = profit_if_1210 / decl

    floor = MARGIN_FLOORS[s['cat']]

    # 确定性四类决策树（TAX-07）
    if over_5000_single:
        decision = '拆单或切一般贸易'
        risk_flag = f'单件完税¥{dutiable:.0f}>¥5,000不可拆，转一般贸易税率{t_gen*100:.2f}%，毛利暴跌至{margin_seller_tax*100:.2f}%'
    elif excise_hit:
        decision = '改规格降单价避消费税'
        risk_flag = f'触发15%消费税({cons_reason})，综合税率跃升至{t_1210_nominal*100:.2f}%，包税毛利跌破{floor*100:.0f}%底线'
    elif margin_seller_tax < floor:
        decision = '改为买家付税'
        risk_flag = f'商家包税净毛利率{margin_seller_tax*100:.2f}%<底线{floor*100:.0f}%，改为买家付税可守住{margin_buyer_tax*100:.2f}%'
    else:
        decision = '维持包税'
        # 预警提示
        flags = []
        if '洗护护肤' in s['tax_class']:
            if s['net_unit'] == 'ml' and COSM_ML_THRESHOLD - unit_dutiable <= 0.5:
                flags.append(f'消费税阈值警戒({unit_dutiable:.2f}元/ml，距¥10红线仅¥{COSM_ML_THRESHOLD-unit_dutiable:.2f}/ml)')
            elif s['net_unit'] == 'g' and COSM_G_THRESHOLD - unit_dutiable <= 1.0:
                flags.append(f'消费税阈值警戒({unit_dutiable:.2f}元/g)')
        if margin_seller_tax - floor < 0.03:
            flags.append(f'低余量预警(高于底线{(margin_seller_tax-floor)*100:.2f}pp)')
        if dutiable >= 2500.0:
            flags.append('大件单品(与推车/座椅凑单超¥5,000须拆单)')
        risk_flag = '；'.join(flags) if flags else '毛利充足，常规9.10%包税执行'

    return dict(
        sku=s['sku'], name=s['name'], cat=s['cat'], channel=ch, curr=s['curr'],
        fx=round(fx, 4), landed=round(landed, 2), decl=decl, pre_freight=pre_fr,
        dutiable=round(dutiable, 2), net_val=s['net_val'], net_unit=s['net_unit'],
        unit_dutiable=round(unit_dutiable, 2), weight=s['weight'], weight_tier=weight_tier,
        splittable=s['splittable'], mfn=s['mfn'],
        excise_hit=excise_hit, cons_rate=cons_rate, cons_reason=cons_reason,
        over_5000_single=over_5000_single,
        t_1210_nominal=t_1210_nominal, t_gen=t_gen, t_actual=t_actual,
        tax_1210_nom=round(tax_1210_nom, 2), tax_gen=round(tax_gen, 2),
        tax_actual=round(tax_actual, 2),
        tax_saved_vs_gen=round(tax_saved_vs_gen, 2),
        rate_diff_pp=round(rate_diff_pp, 2),
        comm_rate=comm_rate, pay_rate=pay_rate,
        platform_deduct=round(platform_deduct, 2), fulfill=fulfill,
        profit_buyer_tax=round(profit_buyer_tax, 2),
        margin_buyer_tax=round(margin_buyer_tax * 100, 2),
        profit_seller_tax=round(profit_seller_tax, 2),
        margin_seller_tax=round(margin_seller_tax * 100, 2),
        margin_if_1210=round(margin_if_1210 * 100, 2),
        erosion_pp=round(erosion_pp, 2),
        floor_pct=round(floor * 100, 1),
        decision=decision, risk_flag=risk_flag,
    )


SKU_RES = {s['sku']: eval_sku(s) for s in SKUS}


# 改规格/拆配件重算方案（TAX-08）
def eval_repack():
    out = {}
    for sku_id in ['FC-30P', 'CM-15G']:
        s = SKU_MAP[sku_id]
        pf = s['pack_fix']
        new_val = pf['new_val']
        fx = FX_RATES[s['curr']]
        new_landed = (s['proc_fx'] + pf['add_proc_fx'] + s['intl_fx']) * fx + s['wh_fee']
        dutiable = s['decl_price'] + s['pre_freight']
        new_unit_v = dutiable / new_val
        excise_hit, cons_rate, _ = is_cosmetics_excise_triggered(s, dutiable, new_val)
        assert not excise_hit, f'{sku_id} repack still hits excise'
        t_new = rate_1210(cons_rate)
        tax_new = dutiable * t_new
        comm_rate = PLATFORM_COMM[s['channel']][s['cat']]
        pay_rate = PLATFORM_PAY_RATE[s['channel']]
        fulfill, _ = fulfill_fee(s['channel'], s['weight'])
        profit_buyer = s['decl_price'] - new_landed - s['decl_price'] * (comm_rate + pay_rate) - fulfill
        profit_seller = profit_buyer - tax_new
        margin_seller = profit_seller / s['decl_price'] * 100
        old = SKU_RES[sku_id]
        out[sku_id] = dict(
            desc=pf['desc'], new_val=new_val, unit=pf['new_unit'],
            new_unit_dutiable=round(new_unit_v, 2),
            new_landed=round(new_landed, 2),
            old_tax=old['tax_actual'], new_tax=round(tax_new, 2),
            tax_drop=round(old['tax_actual'] - tax_new, 2),
            old_margin_seller=old['margin_seller_tax'],
            new_profit_seller=round(profit_seller, 2),
            new_margin_seller=round(margin_seller, 2),
            margin_gain_pp=round(margin_seller - old['margin_seller_tax'], 2),
            passes_floor=(margin_seller >= MARGIN_FLOORS[s['cat']] * 100),
        )
    # BB-1100P 拆配件方案：主车身完税价降至 ¥4,932 (≤¥5,000)，配件单卖 ¥268
    s_bb = SKU_MAP['BB-1100P']
    old_bb = SKU_RES['BB-1100P']
    pf_bb = s_bb['pack_fix']
    main_decl = pf_bb['new_decl']
    acc_decl = pf_bb['split_acc_decl']
    main_dutiable = main_decl + 42.00  # 4890+42=4932 <= 5000
    acc_dutiable = acc_decl + 8.00     # 260+8=268
    tax_main = main_dutiable * rate_1210(0.0)
    tax_acc = acc_dutiable * rate_1210(0.0)
    extra_fulfill = fulfill_fee(s_bb['channel'], 0.8)[0]  # 配件0.8kg附加包裹费 ¥16
    # 主车身+配件共收5150，原到岸成本3110.40，佣金支付5%，原履约65 + 拆包履约16
    total_profit_split = (s_bb['decl_price'] - old_bb['landed'] - old_bb['platform_deduct']
                          - old_bb['fulfill'] - extra_fulfill - tax_main - tax_acc)
    margin_split = total_profit_split / s_bb['decl_price'] * 100
    out['BB-1100P'] = dict(
        desc='主车身¥4,890(+运保¥42=¥4,932)与配件包¥260(+运保¥8=¥268)拆分双SKU清关',
        main_dutiable=main_dutiable, acc_dutiable=acc_dutiable,
        old_tax=old_bb['tax_actual'],
        new_tax=round(tax_main + tax_acc, 2),
        extra_fulfill=extra_fulfill,
        net_benefit_per_unit=round(old_bb['tax_actual'] - (tax_main + tax_acc) - extra_fulfill, 2),
        old_margin_seller=old_bb['margin_seller_tax'],
        new_profit_seller=round(total_profit_split, 2),
        new_margin_seller=round(margin_split, 2),
        margin_gain_pp=round(margin_split - old_bb['margin_seller_tax'], 2),
        passes_floor=(margin_split >= MARGIN_FLOORS[s_bb['cat']] * 100),
    )
    return out


REPACK_RES = eval_repack()


# ============================================================
# 16 笔双11实际订单与高客单组合凑单样本（附件03 原始输入）
# ============================================================
ORDERS = [
    dict(ord_id='ORD-01', ts='2025-11-11 00:18', ch='天猫国际', buyer='BUY-01',
         buyer_ytd=1420.0, otype='常规单品',
         lines=[('IF-S1-800', 2)], split_plan='无需拆单'),
    dict(ord_id='ORD-02', ts='2025-11-11 01:05', ch='天猫国际', buyer='BUY-02',
         buyer_ytd=860.0, otype='常规单品',
         lines=[('AP-120', 2)], split_plan='无需拆单'),
    dict(ord_id='ORD-03', ts='2025-11-11 08:22', ch='天猫国际', buyer='BUY-03',
         buyer_ytd=2100.0, otype='常规多品',
         lines=[('BS-300', 2), ('BF-150G', 1)], split_plan='无需拆单'),
    dict(ord_id='ORD-04', ts='2025-11-11 09:40', ch='京东国际', buyer='BUY-04',
         buyer_ytd=1950.0, otype='常规多品',
         lines=[('CM-50', 1), ('PC-02', 2)], split_plan='无需拆单'),
    dict(ord_id='ORD-05', ts='2025-11-11 10:15', ch='天猫国际', buyer='BUY-05',
         buyer_ytd=3200.0, otype='消费税临界未触发',
         lines=[('FC-30', 1)], split_plan='无需拆单'),
    dict(ord_id='ORD-06', ts='2025-11-11 10:42', ch='天猫国际', buyer='BUY-06',
         buyer_ytd=4500.0, otype='消费税临界触发(ml)',
         lines=[('FC-30P', 1)], split_plan='无需拆单'),
    dict(ord_id='ORD-07', ts='2025-11-11 11:19', ch='京东国际', buyer='BUY-07',
         buyer_ytd=2800.0, otype='消费税触发(g)',
         lines=[('CM-15G', 1)], split_plan='无需拆单'),
    dict(ord_id='ORD-08', ts='2025-11-11 13:04', ch='天猫国际', buyer='BUY-08',
         buyer_ytd=5100.0, otype='混合税率凑单',
         lines=[('BS-300', 1), ('FC-30P', 1)], split_plan='无需拆单(按行项各自计税)'),
    dict(ord_id='ORD-09', ts='2025-11-11 14:33', ch='天猫国际', buyer='BUY-09',
         buyer_ytd=6400.0, otype='常规囤货多品',
         lines=[('IF-S1-800', 3), ('BF-150G', 2)], split_plan='无需拆单'),
    dict(ord_id='ORD-10', ts='2025-11-11 15:20', ch='京东国际', buyer='BUY-10',
         buyer_ytd=7200.0, otype='常规大件单购',
         lines=[('BB-1000', 1)], split_plan='无需拆单'),
    dict(ord_id='ORD-11', ts='2025-11-11 16:45', ch='天猫国际', buyer='BUY-11',
         buyer_ytd=8800.0, otype='¥5,000临界合规',
         lines=[('CS-200P', 1), ('IF-S1-800', 6)], split_plan='无需拆单(¥4,950卡线合规)'),
    dict(ord_id='ORD-12', ts='2025-11-11 18:10', ch='天猫国际', buyer='BUY-12',
         buyer_ytd=9500.0, otype='凑单小幅超限可拆',
         lines=[('CS-200P', 1), ('IF-S1-800', 6), ('PC-02', 2)],
         split_plan='拆为2单：子单A(CS-200P ¥2,910) + 子单B(奶粉×6+奶嘴×2 ¥2,290)'),
    dict(ord_id='ORD-13', ts='2025-11-11 20:05', ch='天猫国际', buyer='BUY-13',
         buyer_ytd=11200.0, otype='推车+座椅组合超限',
         lines=[('BB-1000', 1), ('CS-200P', 1)],
         split_plan='拆为2单：子单A(BB-1000 ¥2,770) + 子单B(CS-200P ¥2,910)'),
    dict(ord_id='ORD-14', ts='2025-11-11 21:18', ch='天猫国际', buyer='BUY-14',
         buyer_ytd=8000.0, otype='不可拆分单品超限',
         lines=[('BB-1100P', 1)],
         split_plan='不可拆分单品(¥5,200>¥5,000)，强制按一般贸易税率征税'),
    dict(ord_id='ORD-15', ts='2025-11-11 22:11', ch='京东国际', buyer='BUY-15',
         buyer_ytd=22800.0, otype='年度¥26,000超限拦截',
         lines=[('BB-1000', 1), ('IF-S1-800', 4), ('BS-300', 1)],
         split_plan='年度超限拦截：仅剩¥3,200额度，建议换实名或保留奶粉+洗护拆出推车'),
    dict(ord_id='ORD-16', ts='2025-11-11 23:40', ch='京东国际', buyer='BUY-16',
         buyer_ytd=24500.0, otype='年度高占用混合合规',
         lines=[('FC-30P', 1), ('CM-15G', 1), ('IF-S1-800', 2), ('BS-300', 1)],
         split_plan='无需拆单(本单¥1,361≤剩余¥1,500年度额度)'),
]


def eval_orders():
    out = []
    for o in ORDERS:
        ch = o['ch']
        total_decl = 0.0
        total_freight = 0.0
        total_dutiable = 0.0
        total_weight = 0.0
        tax_1210_sum = 0.0
        tax_gen_sum = 0.0
        any_indivisible = False
        line_details = []

        for sku_id, qty in o['lines']:
            s = SKU_MAP[sku_id]
            r = SKU_RES[sku_id]
            line_decl = s['decl_price'] * qty
            line_fr = s['pre_freight'] * qty
            line_dut = line_decl + line_fr
            line_wt = s['weight'] * qty
            total_decl += line_decl
            total_freight += line_fr
            total_dutiable += line_dut
            total_weight += line_wt
            tax_1210_sum += line_dut * r['t_1210_nominal']
            tax_gen_sum += line_dut * r['t_gen']
            if s['splittable'] == '否':
                any_indivisible = True
            line_details.append((sku_id, qty, line_decl, line_fr, line_dut, r['t_1210_nominal'], r['t_gen']))

        rem_annual = ANNUAL_LIMIT - o['buyer_ytd']
        over_single = total_dutiable > SINGLE_LIMIT
        over_annual = total_dutiable > rem_annual

        if not over_single and not over_annual:
            status = '合规1210清关'
            actual_tax_no_split = tax_1210_sum
            actual_tax_after_action = tax_1210_sum
            extra_split_fee = 0.0
            action = '直接1210保税清关'
        elif over_annual:
            status = '超年度¥26,000限额拦截'
            actual_tax_no_split = tax_gen_sum
            # 拆出或换实名则可按1210清关，若强制一般贸易则缴tax_gen_sum
            actual_tax_after_action = tax_gen_sum
            extra_split_fee = 0.0
            action = '拦截转换实名/切一般贸易'
        elif over_single and any_indivisible and len(o['lines']) == 1 and o['lines'][0][1] == 1:
            status = '单件超¥5,000不可拆'
            actual_tax_no_split = tax_gen_sum
            actual_tax_after_action = tax_gen_sum
            extra_split_fee = 0.0
            action = '强制按一般贸易全额征税(或改SKU拆配件)'
        else:
            # 可拆分超限订单（如ORD-12, ORD-13）
            status = '超单次¥5,000(可拆单)'
            actual_tax_no_split = tax_gen_sum
            actual_tax_after_action = tax_1210_sum
            # 计算拆单后第2个子包裹重量对应的附加国内履约费
            # ORD-12 子单B(奶粉6*0.95+奶嘴2*0.12 = 5.94kg -> >5.0kg 天猫¥65)
            # ORD-13 子单B(CS-200P 6.80kg -> >5.0kg 天猫¥65)
            sub_b_wt = sum(SKU_MAP[k]['weight'] * q for k, q in o['lines'][1:])
            extra_split_fee, _ = fulfill_fee(ch, sub_b_wt)
            action = f'拆为2笔子单清关(增附加履约费¥{extra_split_fee:.0f})'

        split_net_gain = round(tax_gen_sum - actual_tax_after_action - extra_split_fee, 2) if status == '超单次¥5,000(可拆单)' else 0.0

        out.append(dict(
            ord_id=o['ord_id'], ts=o['ts'], ch=ch, buyer=o['buyer'],
            buyer_ytd=o['buyer_ytd'], rem_annual=round(rem_annual, 2),
            post_annual=round(o['buyer_ytd'] + total_dutiable, 2),
            otype=o['otype'],
            total_decl=round(total_decl, 2), total_freight=round(total_freight, 2),
            total_dutiable=round(total_dutiable, 2), total_weight=round(total_weight, 2),
            over_single=over_single, over_annual=over_annual,
            status=status,
            tax_1210_nom=round(tax_1210_sum, 2),
            tax_gen=round(tax_gen_sum, 2),
            actual_tax_no_split=round(actual_tax_no_split, 2),
            actual_tax_after_action=round(actual_tax_after_action, 2),
            extra_split_fee=round(extra_split_fee, 2),
            split_net_gain=split_net_gain,
            action=action, split_plan=o['split_plan'],
            line_details=line_details,
        ))
    return out


ORD_RES = eval_orders()


# ============================================================
# 月度损益总账对比（全硬包税 vs 决策优化后）
# ============================================================
def eval_monthly_pnl():
    # 对比基线（若双12继续对所有12 SKU硬执行商家包税） vs 优化方案（执行TAX-07四类决策+改规格/拆配件）
    base_gmv = 0.0
    base_tax = 0.0
    base_profit = 0.0

    opt_gmv = 0.0
    opt_tax_merchant = 0.0
    opt_profit = 0.0

    rows = []
    for s in SKUS:
        r = SKU_RES[s['sku']]
        q = s['monthly_qty']
        gmv = r['decl'] * q
        b_tax = r['tax_actual'] * q
        b_prof = r['profit_seller_tax'] * q

        if r['decision'] == '维持包税':
            o_tax = b_tax
            o_prof = b_prof
        elif r['decision'] == '改为买家付税':
            o_tax = 0.0
            o_prof = r['profit_buyer_tax'] * q
        elif r['decision'] == '改规格降单价避消费税':
            rep = REPACK_RES[s['sku']]
            o_tax = rep['new_tax'] * q
            o_prof = rep['new_profit_seller'] * q
        else:  # BB-1100P 拆配件方案
            rep = REPACK_RES[s['sku']]
            o_tax = rep['new_tax'] * q
            o_prof = rep['new_profit_seller'] * q

        base_gmv += gmv
        base_tax += b_tax
        base_profit += b_prof
        opt_gmv += gmv
        opt_tax_merchant += o_tax
        opt_profit += o_prof

        rows.append(dict(
            sku=s['sku'], name=s['name'], qty=q, gmv=round(gmv, 2),
            decision=r['decision'],
            base_tax=round(b_tax, 2), base_profit=round(b_prof, 2),
            base_margin=r['margin_seller_tax'],
            opt_tax=round(o_tax, 2), opt_profit=round(o_prof, 2),
            opt_margin=round(o_prof / gmv * 100, 2),
            profit_gain=round(o_prof - b_prof, 2),
        ))

    return dict(
        rows=rows,
        base_gmv=round(base_gmv, 2),
        base_tax=round(base_tax, 2),
        base_profit=round(base_profit, 2),
        base_margin_pct=round(base_profit / base_gmv * 100, 2),
        opt_gmv=round(opt_gmv, 2),
        opt_tax_merchant=round(opt_tax_merchant, 2),
        opt_profit=round(opt_profit, 2),
        opt_margin_pct=round(opt_profit / opt_gmv * 100, 2),
        profit_gain=round(opt_profit - base_profit, 2),
        margin_gain_pp=round((opt_profit - base_profit) / base_gmv * 100, 2),
        tax_burden_drop=round(base_tax - opt_tax_merchant, 2),
    )


PNL_RES = eval_monthly_pnl()


# ============================================================
# 表格生成助手
# ============================================================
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
# 5 份附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01 跨境进口12SKU基础成本售价与规格明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows1 = []
    for s in SKUS:
        fx = FX_RATES[s['curr']]
        landed = round((s['proc_fx'] + s['intl_fx']) * fx + s['wh_fee'], 2)
        dutiable = round(s['decl_price'] + s['pre_freight'], 2)
        rows1.append([
            s['sku'], s['name'], s['cat'], s['tax_class'], s['channel'],
            s['curr'], s['proc_fx'], s['intl_fx'], fx, s['wh_fee'], landed,
            s['decl_price'], s['pre_freight'], dutiable,
            s['net_val'], s['net_unit'], round(dutiable / s['net_val'], 2),
            s['weight'], s['splittable'], s['monthly_qty'], s['note'],
        ])
    write_table(
        wb, '12SKU主数据与价格成本',
        f'棉朵BloomBaby跨境进口12SKU基础成本售价与规格明细（评估基准日{EVAL_DATE}）',
        ['SKU编码', '商品名称', '品类', '税制分类', '主评估渠道', '采购币种',
         '海外采购价(外币)', '国际段运费(外币)', '政策汇率', '保税贴标质检费(CNY)',
         '到岸基线成本(CNY)', '申报售价(CNY)', '境内段前运费保费(CNY)', '完税价格(CNY)',
         '净含量数值', '净含量单位', '单位完税价(CNY/单位)', '单件毛重(kg)',
         '可拆分属性', '双11月销基准(件)', '规格与边界备注'],
        rows1,
        [11, 28, 12, 14, 10, 10, 14, 14, 10, 16, 16, 13, 18, 13, 12, 10, 16, 12, 10, 14, 42]
    )
    write_table(
        wb, '汇率与规格阈值参考',
        '政策汇率基线与改规格备选参数',
        ['参数项', '数值/方案', '说明'],
        [
            ['EUR/CNY 政策汇率', 7.80, '2025-11-18 双12复盘财务基准汇率（欧洲原产SKU适用）'],
            ['USD/CNY 政策汇率', 7.10, '2025-11-18 双12复盘财务基准汇率（北美原产SKU适用）'],
            ['FC-30P 改规格预案', '30ml→35ml正装', '海外采购价+1.20 EUR，原价¥298+运保¥17=¥315，单价降至¥9.00/ml'],
            ['CM-15G 改规格预案', '15g→20g装', '海外采购价+1.00 EUR，原价¥232+运保¥8=¥240，单价降至¥12.00/g'],
            ['BB-1100P 拆配件预案', '主车身¥4,890+配件¥260', '主车身含运保¥42=¥4,932≤¥5,000，配件含运保¥8=¥268，附加履约0.8kg包裹费'],
        ],
        [22, 26, 76]
    )
    write_table(
        wb, '口径说明',
        'SKU成本与完税价格基础口径',
        ['字段', '定义与口径'],
        [
            ['到岸基线成本(CNY)', '(海外采购价_外币 + 国际段运费_外币) × 政策汇率 + 保税贴标质检费(CNY)，不含跨境进口税费与平台履约费'],
            ['完税价格(CNY)', '商品申报售价 + 境内段前运费保费；海关联动判定消费税阈值与单次¥5,000限额均以完税价格为准'],
            ['单位完税价', '完税价格 ÷ 净含量数值（仅对洗护护肤品类的 ml/g 单位触发消费税判定）'],
            ['可拆分属性', '「是」表示标准最小销售单位或可与其他SKU拆包发货；「否」表示单一不可分割整件商品（BB-1100P）'],
        ],
        [22, 92]
    )
    wb.save(os.path.join(ATT, '附件01_跨境进口12SKU基础成本售价与规格明细.xlsx'))

    # ---------- 附件02 保税1210综合税与一般贸易税率归类表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows2 = []
    for s in SKUS:
        r = SKU_RES[s['sku']]
        rows2.append([
            s['sku'], s['name'], s['hs'], s['tax_class'],
            '是(≥¥10/ml或≥¥15/g)' if r['excise_hit'] else '否',
            '0.0%', '13.0%', f"{r['cons_rate']*100:.0f}%",
            f"{r['t_1210_nominal']*100:.4f}%",
            f"{s['mfn']*100:.1f}%", '13.0%', f"{r['cons_rate']*100:.0f}%",
            f"{r['t_gen']*100:.4f}%", r['cons_reason'],
        ])
    write_table(
        wb, '12SKU税则归类与税率',
        '保税1210综合税 vs 一般贸易进口税率归类表',
        ['SKU编码', '商品名称', 'HS归类参考', '税制分类', '是否触发消费税',
         '1210关税', '1210增值税', '1210消费税', '1210法定综合税率',
         '一般贸易MFN关税', '一般贸易增值税', '一般贸易消费税', '一般贸易综合税率', '消费税判定依据'],
        rows2,
        [11, 28, 12, 14, 18, 10, 12, 12, 16, 16, 14, 14, 16, 32]
    )
    write_table(
        wb, '税率公式与阈值明细',
        '1210综合税与一般贸易税率公式及高档化妆品消费税阈值',
        ['税制模式', '公式与参数', '常规品税率', '触发15%消费税后税率'],
        [
            ['保税1210综合税', '关税=0%；综合税率 = ((消费税率 + 13%) / (1 - 消费税率)) × 0.7', '9.1000%', '23.0588%'],
            ['一般贸易全额税', '综合税率 = MFN关税 + (1 + MFN关税) × (消费税率 + 13%) / (1 - 消费税率)', '随MFN关税(20.345%~29.950%)', '41.5824%(MFN 6.5%时)'],
            ['高档化妆品消费税阈值', '适用税制分类含「洗护护肤」：完税价/ml ≥ ¥10.00/ml 或 完税价/g ≥ ¥15.00/g → 消费税15%', '0%消费税', '15%消费税'],
        ],
        [22, 62, 26, 26]
    )
    write_table(
        wb, '口径说明',
        '税则归类与对比口径说明',
        ['项目', '口径'],
        [
            ['消费税计税基数', '必须以「完税价格 = 申报售价 + 境内段前运费保费」除以净含量判定是否 ≥ ¥10/ml 或 ≥ ¥15/g，不得仅用申报售价误判'],
            ['一般贸易对比基数', '按同等完税价格测算一般贸易全额税额，用于量化1210渠道单位节税额与超¥5,000单品全额征税影响'],
            ['1210优免前提', '单次交易完税价格 ≤ ¥5,000 且 个人年度累计 ≤ ¥26,000；超¥5,000不可拆分单品失去7折与0%关税优惠'],
        ],
        [22, 92]
    )
    wb.save(os.path.join(ATT, '附件02_保税1210综合税与一般贸易税率归类表.xlsx'))

    # ---------- 附件03 双11实际订单与高客单组合凑单样本表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ord_lines_rows = []
    for o in ORDERS:
        for sku_id, qty in o['lines']:
            s = SKU_MAP[sku_id]
            dutiable_unit = s['decl_price'] + s['pre_freight']
            ord_lines_rows.append([
                o['ord_id'], o['ts'], o['ch'], o['buyer'], o['otype'],
                sku_id, s['name'], qty, s['decl_price'], s['pre_freight'],
                dutiable_unit, round(dutiable_unit * qty, 2),
                s['splittable'], o['split_plan'],
            ])
    write_table(
        wb, '双11跨境订单行明细',
        '2025-11-11 双11保税仓实际订单与高客单组合凑单样本（16单）',
        ['订单号', '下单时间', '平台渠道', '买家ID', '订单类型', 'SKU编码', '商品名称',
         '数量', '单件申报价(CNY)', '单件运保费(CNY)', '单件完税价(CNY)',
         '行完税小计(CNY)', '单品可拆', '拆单/限额处理背景'],
        ord_lines_rows,
        [10, 18, 10, 10, 18, 11, 26, 8, 15, 15, 15, 15, 10, 44]
    )
    buyer_rows = []
    for o in ORDERS:
        rem = ANNUAL_LIMIT - o['buyer_ytd']
        buyer_rows.append([
            o['buyer'], o['ord_id'], ANNUAL_LIMIT, o['buyer_ytd'], rem,
            '已实名核验',
            '年度剩余额度偏紧' if rem < 5000 else '年度额度充足'
        ])
    write_table(
        wb, '买家年度额度台账',
        '双11样本买家年度¥26,000跨境电商限额台账（截至2025-11-10）',
        ['买家ID', '关联订单号', '年度法定限额(CNY)', '本单前已用额度(CNY)',
         '本单前剩余额度(CNY)', '实名认证状态', '额度风险提示'],
        buyer_rows,
        [10, 12, 18, 20, 20, 14, 28]
    )
    write_table(
        wb, '口径说明',
        '订单限额与拆单校验口径',
        ['项目', '口径'],
        [
            ['单次交易限额', '同一订单内所有行项完税小计之和 ≤ ¥5,000（按完税价格口径，含运保费）'],
            ['混合税率订单', '同一订单内含多个不同税率SKU时，限额看整单完税合计，税额按行项各自适用1210税率分别计算后汇总'],
            ['可拆分订单', '订单包含多个SKU或数量≥2且单件均≤¥5,000，可拆分为2笔≤¥5,000子单各自清关，仅增加第2个子包裹国内快递履约费'],
            ['年度限额校验', '本单前已用额度 + 本单完税总额 > ¥26,000 时，即使单笔 ≤ ¥5,000 也会被海关年度限额拦截'],
        ],
        [20, 96]
    )
    wb.save(os.path.join(ATT, '附件03_双11实际订单与高客单组合凑单样本表.xlsx'))

    # ---------- 附件04 天猫国际京东国际包税费率与履约成本表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    comm_rows = []
    for plat in ['天猫国际', '京东国际']:
        for cat, cr in PLATFORM_COMM[plat].items():
            pr = PLATFORM_PAY_RATE[plat]
            comm_rows.append([
                plat, cat, f'{cr*100:.1f}%', f'{pr*100:.1f}%', f'{(cr+pr)*100:.1f}%',
                '申报售价', '2025双12大促支持「商家包税包邮」或「买家结算付税」双模式配置'
            ])
    write_table(
        wb, '平台类目佣金与支付费率',
        '天猫国际 vs 京东国际类目技术服务费及支付清关通道费率表',
        ['平台渠道', '商品品类', '类目技术服务费率', '支付与清关通道费率',
         '合计比例扣费率', '计费基数', '双12包税配置说明'],
        comm_rows,
        [12, 14, 16, 18, 16, 12, 52]
    )
    ful_rows = []
    for label, lo, hi, fees in FULFILL_TIERS:
        for plat in ['天猫国际', '京东国际']:
            ful_rows.append([
                plat, '菜鸟保税仓(杭州/宁波)' if plat == '天猫国际' else '京东保税仓(广州/宁波)',
                label, fees[plat], '每单按总毛重对应一档；拆单后第2子包按子包重量加收1笔'
            ])
    write_table(
        wb, '保税仓包裹履约费率阶梯',
        '天猫国际与京东国际保税仓打包及国内快递履约费率（CNY/包裹）',
        ['平台渠道', '保税仓节点', '计费毛重区间', '履约费(CNY/包裹)', '拆单计费口径'],
        ful_rows,
        [12, 24, 16, 18, 52]
    )
    write_table(
        wb, '双渠道对比与口径说明',
        '平台费率与履约费用口径',
        ['项目', '口径'],
        [
            ['佣金与支付基数', '平台类目佣金与支付清关通道费均以商品申报售价 P_decl 为基数计算（不对买家代缴税费重复抽佣）'],
            ['履约费分档', '≤0.5kg（含）、(0.5,1.5]kg、(1.5,5.0]kg、>5.0kg 四档，跨平台每档差 ¥1~¥3'],
            ['包税切换机制', '双12大促若切换为「买家付税」，商家不再承担税额，净毛利恢复至买家付税基准，平台佣金按申报售价保持不变'],
        ],
        [20, 96]
    )
    wb.save(os.path.join(ATT, '附件04_天猫国际京东国际包税费率与履约成本表.xlsx'))

    # ---------- 附件05 跨境进口税费限额与包税决策规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['TAX-01', '汇率与到岸基线成本口径',
         '政策汇率：EUR/CNY=7.80、USD/CNY=7.10。保税到岸基线成本=(海外采购价_外币+国际段运费_外币)×政策汇率+保税贴标质检费_CNY。',
         '纯CNY核算基准'],
        ['TAX-02', '保税1210完税价格与综合税率',
         '完税价格=申报售价+境内段前运费保费；关税暂设0%，增值税13%。常规品类及未超红线洗护消费税0%→综合税率9.1000%；高端洗护护肤若完税价/ml≥¥10.00或完税价/g≥¥15.00→触发15%消费税，综合税率=((0.15+0.13)/(1-0.15))×0.7=23.0588%。',
         '含运保判定消费税'],
        ['TAX-03', '一般贸易对比税率与节税口径',
         '一般贸易综合税率=MFN关税+(1+MFN关税)×(消费税率+13%)/(1-消费税率)，无7折优惠。为同口径对比渠道税负，按同等完税价格测算单位节税额与税率差(pp)。',
         'MFN关税见附件02'],
        ['TAX-04', '¥5,000单次与¥26,000年度限额规则',
         '单次订单完税总价≤¥5,000且买家年度累计(含本单)≤¥26,000方享1210税率。单件不可拆分商品完税价>¥5,000须全额按一般贸易税率征税；可拆分多件订单拆成≤¥5,000子单后继续享1210，仅增加子包裹国内履约费。',
         '双限额硬约束'],
        ['TAX-05', '买家付税vs商家包税毛利口径',
         '买家付税净毛利=申报售价-到岸基线成本-申报售价×(平台佣金率+支付清关率)-履约费；商家包税净毛利=买家付税净毛利-实际适用税额。净毛利率均以申报售价为分母；包税毛利侵蚀(pp)=实际税额÷申报售价×100。',
         '统一分母=申报售价'],
        ['TAX-06', '双12包税净毛利率底线',
         '常规母婴品类（婴幼儿奶粉/进口辅食/常规洗护/高端护肤/喂养用品）净毛利率底线≥20.0%；出行大件（安全座椅/婴儿车）净毛利率底线≥18.0%。',
         '不可跌破毛利红线'],
        ['TAX-07', '四类包税切换确定性决策树',
         '按优先级判定：①不可拆分单品完税价>¥5,000→「拆单或切一般贸易」；②触发15%消费税(23.0588%)→「改规格降单价避消费税」；③9.10%下商家包税净毛利率<品类底线→「改为买家付税」；④其余达标→「维持包税」(距¥10/ml≤¥0.50或余量<3pp附加警戒)。',
         '四选一唯一映射'],
        ['TAX-08', '改规格与拆配件重算口径',
         '消费税触发品按附件01预案扩容(30ml→35ml或15g→20g)计入增容采购成本，使单位完税价低于阈值后按9.10%重算包税毛利；超限大件(BB-1100P)拆出配件使主车身≤¥5,000，扣除附加包裹费后重算净毛利。',
         '重算后须达标底线'],
        ['TAX-09', '双渠道对比与汇率压力测试',
         '对12 SKU在天猫国际vs京东国际双通道重算包税净毛利率，并测试EUR/USD汇率上浮+3%与+5%情景下到岸成本上涨对净毛利率的冲击。',
         '输出汇率预警清单'],
        ['TAX-10', '台账交付与审计留痕规范',
         '交付《跨境进口税费与包税切换测算台账.xlsx》须含6个工作表：SKU税负与包税决策总览、税制对比与消费税临界测算、双11订单限额与拆单测算、双12包税切换与月度损益影响、双渠道费率与汇率敏感性测试、判例说明与口径字典。',
         '全表可由附件复算'],
    ]
    write_table(
        wb, '规则总表_TAX01_10',
        '棉朵BloomBaby中国跨境进口1210税费测算与包税切换规则（TAX-01~10）',
        ['规则编号', '规则名称', '规则正文与数学公式', '执行约束'],
        rules,
        [12, 24, 96, 20]
    )
    write_table(
        wb, '税率阈值与毛利底线速查表',
        '核心税率、限额阈值与品类毛利底线速查',
        ['指标项', '数值/公式', '适用对象', '备注'],
        [
            ['常规1210综合税率', '9.1000% (=0.13×0.7)', '消费税0%且≤¥5,000订单', '关税暂0%，VAT 13%七折'],
            ['高档化妆品1210综合税率', '23.0588% (=(0.15+0.13)/0.85×0.7)', '完税价≥¥10/ml或≥¥15/g洗护护肤', '触发15%消费税'],
            ['单次交易限额', '¥5,000.00', '所有1210订单（按完税价格）', '单件超限转一般贸易；多件可拆单'],
            ['年度交易限额', '¥26,000.00', '个人消费者自然年度累计', '含历史已用+本单完税'],
            ['常规品类净毛利底线', '≥20.0%', '奶粉/辅食/洗护/护肤/喂养', '商家包税净毛利率基准'],
            ['出行大件净毛利底线', '≥18.0%', '安全座椅/婴儿车', '商家包税净毛利率基准'],
        ],
        [24, 34, 30, 36]
    )
    write_table(
        wb, '决策树与交付字典',
        '四类决策类别字典与台账字段映射',
        ['决策类别', '触发条件', '对应执行动作'],
        [
            ['维持包税', '未超¥5,000、未触发消费税且9.10%包税净毛利率≥底线', '双12继续包税包邮；若临近消费税红线或低余量则加风控监控'],
            ['改为买家付税', '9.10%税率下商家包税净毛利率<底线，但买家付税≥底线', '取消包税补贴，改为页面标价+结算买家付税'],
            ['改规格降单价避消费税', '高端洗护护肤单位完税价≥¥10/ml或≥¥15/g触发23.0588%', '扩充净含量或控价控运保，压至阈值以下拉回9.10%'],
            ['拆单或切一般贸易', '单件>¥5,000不可拆SKU或组合订单>¥5,000', '组合单拆为≤¥5,000子单清关；不可拆整件拆配件或切一般贸易'],
        ],
        [22, 46, 56]
    )
    wb.save(os.path.join(ATT, '附件05_跨境进口税费限额与包税决策规则.xlsx'))


# ============================================================
# 交付物：跨境进口税费与包税切换测算台账.xlsx（6个sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: SKU税负与包税决策总览
    s1_rows = []
    for sid in SKU_IDS:
        r = SKU_RES[sid]
        s1_rows.append([
            r['sku'], r['name'], r['cat'], r['channel'], r['curr'],
            r['landed'], r['decl'], r['pre_freight'], r['dutiable'],
            f"{r['unit_dutiable']:.2f}元/{r['net_unit']}",
            '是' if r['excise_hit'] else '否',
            f"{r['t_actual']*100:.2f}%", r['tax_actual'],
            f"{r['t_gen']*100:.2f}%", r['tax_gen'],
            r['tax_saved_vs_gen'], f"{r['rate_diff_pp']:.2f}pp",
            f"{r['margin_buyer_tax']:.2f}%", f"{r['margin_seller_tax']:.2f}%",
            f"{r['erosion_pp']:.2f}pp", f"{r['floor_pct']:.1f}%",
            r['decision'], r['risk_flag'],
        ])
    write_table(
        wb, 'SKU税负与包税决策总览',
        f'棉朵BloomBaby 12SKU 1210税负、一般贸易对比与包税切换决策总览（{EVAL_DATE}）',
        ['SKU编码', '商品名称', '品类', '主渠道', '币种', '到岸基线成本',
         '申报售价', '运保费', '完税价格', '单位完税价', '触发15%消费税',
         '实际适用1210税率', '实际税额', '一般贸易税率', '一般贸易税额',
         '1210单件节税额', '税率差(pp)', '买家付税净毛利率', '商家包税净毛利率',
         '包税侵蚀(pp)', '毛利底线', '决策建议', '专项风控标注'],
        s1_rows,
        [11, 26, 11, 10, 8, 13, 10, 9, 10, 14, 13, 15, 10, 13, 13, 14, 11, 16, 16, 13, 10, 20, 44]
    )

    # Sheet 2: 税制对比与消费税临界测算
    s2_rows = []
    for sid in SKU_IDS:
        r = SKU_RES[sid]
        s = SKU_MAP[sid]
        mfn_amt = round(r['dutiable'] * s['mfn'], 2)
        gen_base = r['dutiable'] * (1.0 + s['mfn']) / (1.0 - r['cons_rate'])
        gen_cons_amt = round(gen_base * r['cons_rate'], 2)
        gen_vat_amt = round(gen_base * VAT_RATE, 2)
        fix_note = '—'
        if sid in REPACK_RES:
            rep = REPACK_RES[sid]
            if sid == 'BB-1100P':
                fix_note = f"{rep['desc']}→税额降至¥{rep['new_tax']:.2f}(扣拆包费¥{rep['extra_fulfill']:.0f}后净增利¥{rep['net_benefit_per_unit']:.2f}/件)，净毛利率{rep['old_margin_seller']:.2f}%→{rep['new_margin_seller']:.2f}%"
            else:
                fix_note = f"{rep['desc']}→税率23.06%降至9.10%，税额¥{rep['old_tax']:.2f}→¥{rep['new_tax']:.2f}(省¥{rep['tax_drop']:.2f})，包税毛利{rep['old_margin_seller']:.2f}%→{rep['new_margin_seller']:.2f}%"
        s2_rows.append([
            r['sku'], r['name'], r['dutiable'], r['cons_reason'],
            f"{r['t_1210_nominal']*100:.4f}%", r['tax_1210_nom'],
            f"{s['mfn']*100:.1f}%", mfn_amt, gen_cons_amt, gen_vat_amt,
            f"{r['t_gen']*100:.4f}%", r['tax_gen'], r['tax_saved_vs_gen'],
            fix_note,
        ])
    write_table(
        wb, '税制对比与消费税临界测算',
        '1210综合税 vs 一般贸易(关税+消费税+增值税)拆解与改规格/拆配件重算',
        ['SKU编码', '商品名称', '完税价格', '消费税判定路径', '1210名义税率', '1210名义税额',
         'MFN关税率', '一般贸易关税', '一般贸易消费税', '一般贸易增值税',
         '一般贸易合计税率', '一般贸易合计税额', '1210渠道净节税', '改规格/拆配件优化重算'],
        s2_rows,
        [11, 26, 10, 28, 14, 13, 11, 13, 14, 14, 16, 16, 14, 56]
    )

    # Sheet 3: 双11订单限额与拆单测算
    s3_rows = []
    for o in ORD_RES:
        s3_rows.append([
            o['ord_id'], o['ch'], o['buyer'], o['otype'],
            o['total_decl'], o['total_freight'], o['total_dutiable'],
            '超限(>5000)' if o['over_single'] else '合规(≤5000)',
            o['buyer_ytd'], o['rem_annual'], o['post_annual'],
            '超限(>26000)' if o['over_annual'] else '合规(≤26000)',
            o['status'], o['tax_1210_nom'], o['tax_gen'],
            o['actual_tax_no_split'], o['actual_tax_after_action'],
            o['extra_split_fee'], o['split_net_gain'], o['action'], o['split_plan'],
        ])
    write_table(
        wb, '双11订单限额与拆单测算',
        '双11实际订单与高客单组合限额判定（¥5,000单次 / ¥26,000年度 / 拆单收益）',
        ['订单号', '平台', '买家ID', '订单类型', '申报总价', '运保总费', '整单完税总价',
         '单次¥5,000校验', '年度已用额度', '本单前剩余额度', '交易后累计额度',
         '年度¥26,000校验', '限额判定状态', '1210名义税额', '一般贸易税额',
         '未干预实际税额', '优化动作后税额', '拆单附加履约费', '拆单净省税收益',
         '清关处置结论', '拆单/限额详情'],
        s3_rows,
        [10, 10, 10, 18, 10, 10, 14, 14, 13, 15, 15, 14, 18, 13, 13, 15, 15, 14, 14, 24, 44]
    )

    # Sheet 4: 双12包税切换与月度损益影响
    s4_rows = []
    for pr in PNL_RES['rows']:
        s4_rows.append([
            pr['sku'], pr['name'], pr['qty'], pr['gmv'], pr['decision'],
            pr['base_tax'], pr['base_profit'], f"{pr['base_margin']:.2f}%",
            pr['opt_tax'], pr['opt_profit'], f"{pr['opt_margin']:.2f}%",
            pr['profit_gain'],
        ])
    s4_rows.append([
        '合计', '12个SKU月度总盘', sum(r['qty'] for r in PNL_RES['rows']),
        PNL_RES['base_gmv'], '优化组合方案',
        PNL_RES['base_tax'], PNL_RES['base_profit'], f"{PNL_RES['base_margin_pct']:.2f}%",
        PNL_RES['opt_tax_merchant'], PNL_RES['opt_profit'], f"{PNL_RES['opt_margin_pct']:.2f}%",
        PNL_RES['profit_gain'],
    ])
    write_table(
        wb, '双12包税切换与月度损益影响',
        f'双12全包税基线 vs TAX-07优化切换月度损益测算（净增利¥{PNL_RES["profit_gain"]:,.2f}，净毛利率+{PNL_RES["margin_gain_pp"]:.2f}pp）',
        ['SKU编码', '商品名称', '月销量(件)', '月度GMV(CNY)', 'TAX-07决策',
         '全包税基线税负', '全包税基线净毛利', '全包税基线净毛利率',
         '优化后商家承担税负', '优化后净毛利', '优化后净毛利率', '月度净毛利增量'],
        s4_rows,
        [11, 28, 12, 14, 20, 16, 16, 18, 18, 14, 16, 16]
    )

    # Sheet 5: 双渠道费率与汇率敏感性测试
    s5_rows = []
    for sid in SKU_IDS:
        s = SKU_MAP[sid]
        tm = eval_sku(s, override_channel='天猫国际', fx_mult=1.0)
        jd = eval_sku(s, override_channel='京东国际', fx_mult=1.0)
        cur_p3 = eval_sku(s, override_channel=s['channel'], fx_mult=1.03)
        cur_p5 = eval_sku(s, override_channel=s['channel'], fx_mult=1.05)
        floor = MARGIN_FLOORS[s['cat']] * 100
        # 看汇率+5%时，维持包税品是否还守住底线；改为买家付税品看买家付税毛利在+5%下是否仍守住底线
        if SKU_RES[sid]['decision'] == '维持包税':
            fx_warn = '安全' if cur_p5['margin_seller_tax'] >= floor else f"破线预警({cur_p5['margin_seller_tax']:.2f}%<{floor:.1f}%)"
        elif SKU_RES[sid]['decision'] == '改为买家付税':
            fx_warn = '买家付税稳健' if cur_p5['margin_buyer_tax'] >= floor else f"买家付税+5%逼近/破底线({cur_p5['margin_buyer_tax']:.2f}%<{floor:.1f}%)"
        else:
            fx_warn = '须先执行改规格/拆配件'
        s5_rows.append([
            sid, s['name'], s['channel'], s['curr'],
            f"{tm['margin_seller_tax']:.2f}%", f"{jd['margin_seller_tax']:.2f}%",
            round(tm['margin_seller_tax'] - jd['margin_seller_tax'], 2),
            f"{SKU_RES[sid]['margin_seller_tax']:.2f}%",
            f"{cur_p3['margin_seller_tax']:.2f}%",
            f"{cur_p5['margin_seller_tax']:.2f}%",
            f"{cur_p5['margin_buyer_tax']:.2f}%",
            f"{floor:.1f}%", fx_warn,
        ])
    write_table(
        wb, '双渠道费率与汇率敏感性测试',
        '天猫国际 vs 京东国际包税净毛利率对比及外币汇率上浮+3%/+5%压力测试',
        ['SKU编码', '商品名称', '主评估渠道', '采购币种', '天猫国际包税毛利率',
         '京东国际包税毛利率', '天猫-京东差(pp)', '主渠道基准包税毛利率',
         '汇率+3%包税毛利率', '汇率+5%包税毛利率', '汇率+5%买家付税毛利率',
         '品类毛利底线', '汇率压力预警结论'],
        s5_rows,
        [11, 26, 12, 10, 18, 18, 14, 18, 17, 17, 20, 13, 30]
    )

    # Sheet 6: 判例说明与口径字典
    cases_notes = [
        ['消费税跳档判例(ml)', 'FC-30 vs FC-30P',
         f"FC-30(286+8=¥294/30ml=¥9.80/ml<¥10)税率9.10%(税额¥{SKU_RES['FC-30']['tax_actual']:.2f})，包税毛利率{SKU_RES['FC-30']['margin_seller_tax']:.2f}%；FC-30P(298+17=¥315/30ml=¥10.50/ml≥¥10)触发15%消费税跃至23.0588%(税额¥{SKU_RES['FC-30P']['tax_actual']:.2f})，包税毛利暴跌至{SKU_RES['FC-30P']['margin_seller_tax']:.2f}%。注意FC-30P仅看申报价¥298/30=¥9.93/ml会误判，计入运保¥17后才跨过红线！"],
        ['消费税跳档判例(g)', 'CM-50 vs CM-15G',
         f"CM-50(¥160/50g=¥3.20/g<¥15)按9.10%征税；CM-15G(¥240/15g=¥16.00/g≥¥15)触发15%消费税达23.0588%，包税毛利仅{SKU_RES['CM-15G']['margin_seller_tax']:.2f}%。改20g装后降至¥12.00/g，税率回到9.10%，毛利恢复至{REPACK_RES['CM-15G']['new_margin_seller']:.2f}%。"],
        ['¥5,000临界与可拆单', 'ORD-11 / ORD-12 / ORD-13',
         f"ORD-11(¥4,950≤¥5,000)卡线享9.10%(税额¥{ORD_RES[10]['tax_1210_nom']:.2f})；ORD-12(¥5,200)与ORD-13推车+座椅组合(¥5,680)均超¥5,000，拆单后各子单均≤¥5,000继续享9.10%，扣除第2子包裹附加履约费¥65后仍分别净省税¥{ORD_RES[11]['split_net_gain']:.2f}、¥{ORD_RES[12]['split_net_gain']:.2f}。"],
        ['不可拆单品超限', 'BB-1100P (ORD-14)',
         f"旗舰双人车完税价¥5,200>¥5,000且不可拆分，强制按一般贸易24.30%征税(¥{SKU_RES['BB-1100P']['tax_actual']:.2f} vs 假定9.10%的¥{SKU_RES['BB-1100P']['tax_1210_nom']:.2f}，多缴¥{SKU_RES['BB-1100P']['tax_actual']-SKU_RES['BB-1100P']['tax_1210_nom']:.2f})，包税毛利由24.15%假象塌方至{SKU_RES['BB-1100P']['margin_seller_tax']:.2f}%！拆出配件¥260使主车身降至¥4,932后，扣拆包费净增利¥{REPACK_RES['BB-1100P']['net_benefit_per_unit']:.2f}/辆，毛利回升至{REPACK_RES['BB-1100P']['new_margin_seller']:.2f}%。"],
        ['年度¥26,000限额拦截', 'ORD-15 vs ORD-16',
         'ORD-15单笔¥4,256≤¥5,000，但买家年度已用¥22,800(仅剩¥3,200)，合并¥27,056>¥26,000触发海关拦截；ORD-16虽含23.06%高税率品，但¥1,361≤剩余¥1,500仍合规通过。'],
        ['常规低毛利包税切换', 'IF-S1-800 / AP-120',
         f"1段奶粉(买家付税{SKU_RES['IF-S1-800']['margin_buyer_tax']:.2f}%→包税{SKU_RES['IF-S1-800']['margin_seller_tax']:.2f}%)与果泥(买家付税{SKU_RES['AP-120']['margin_buyer_tax']:.2f}%→包税{SKU_RES['AP-120']['margin_seller_tax']:.2f}%)在9.10%包税下均跌破20%底线，须切回买家付税；且IF-S1-800在EUR+5%情景下买家付税毛利率降至{eval_sku(SKU_MAP['IF-S1-800'], fx_mult=1.05)['margin_buyer_tax']:.2f}%逼近20%红线，须联动盯紧锁汇。"],
        ['口径与数据血缘', 'TAX-01~10全链路',
         '主数据/汇率/改规格参数←附件01；MFN关税与税则←附件02；16单明细与年度额度←附件03；平台佣金与履约阶梯←附件04；公式/限额/决策树←附件05。'],
    ]
    write_table(
        wb, '判例说明与口径字典',
        '关键税务判例、边界陷阱与口径血缘字典',
        ['判例类别', '典型对象', '测算结论与审计解释'],
        cases_notes,
        [20, 22, 98]
    )

    wb.save(os.path.join(DEL, '跨境进口税费与包税切换测算台账.xlsx'))


# ============================================================
# stats.json 产出（供 spec.json / TASK.md / docs 严格复算引用）
# ============================================================
def build_stats():
    decisions_count = {}
    for sid in SKU_IDS:
        d = SKU_RES[sid]['decision']
        decisions_count[d] = decisions_count.get(d, 0) + 1

    fx_p3 = {}
    fx_p5 = {}
    for sid in SKU_IDS:
        s = SKU_MAP[sid]
        r3 = eval_sku(s, fx_mult=1.03)
        r5 = eval_sku(s, fx_mult=1.05)
        fx_p3[sid] = dict(
            margin_seller_tax=r3['margin_seller_tax'],
            margin_buyer_tax=r3['margin_buyer_tax'],
        )
        fx_p5[sid] = dict(
            margin_seller_tax=r5['margin_seller_tax'],
            margin_buyer_tax=r5['margin_buyer_tax'],
        )

    dual_ch = {}
    for sid in SKU_IDS:
        s = SKU_MAP[sid]
        tm = eval_sku(s, override_channel='天猫国际')
        jd = eval_sku(s, override_channel='京东国际')
        dual_ch[sid] = dict(
            tmall_seller_margin=tm['margin_seller_tax'],
            jd_seller_margin=jd['margin_seller_tax'],
            diff_pp=round(tm['margin_seller_tax'] - jd['margin_seller_tax'], 2),
        )

    stats = dict(
        tid=TID,
        eval_date=EVAL_DATE,
        fx_rates=FX_RATES,
        tax_params=dict(
            vat_rate=VAT_RATE,
            cons_rate_high=CONS_RATE_HIGH,
            discount_1210=DISCOUNT_1210,
            rate_1210_normal_pct=round(rate_1210(0.0) * 100, 4),
            rate_1210_excise_pct=round(rate_1210(CONS_RATE_HIGH) * 100, 4),
            cosm_ml_threshold=COSM_ML_THRESHOLD,
            cosm_g_threshold=COSM_G_THRESHOLD,
            single_limit=SINGLE_LIMIT,
            annual_limit=ANNUAL_LIMIT,
            margin_floors_pct={k: round(v * 100, 1) for k, v in MARGIN_FLOORS.items()},
        ),
        sku_count=len(SKUS),
        order_count=len(ORDERS),
        skus={sid: SKU_RES[sid] for sid in SKU_IDS},
        decisions_summary=decisions_count,
        decision_groups={
            d: [sid for sid in SKU_IDS if SKU_RES[sid]['decision'] == d]
            for d in ['维持包税', '改为买家付税', '改规格降单价避消费税', '拆单或切一般贸易']
        },
        repack_solutions=REPACK_RES,
        orders={o['ord_id']: {k: v for k, v in o.items() if k != 'line_details'} for o in ORD_RES},
        monthly_pnl=dict(
            base_gmv=PNL_RES['base_gmv'],
            base_tax=PNL_RES['base_tax'],
            base_profit=PNL_RES['base_profit'],
            base_margin_pct=PNL_RES['base_margin_pct'],
            opt_tax_merchant=PNL_RES['opt_tax_merchant'],
            opt_profit=PNL_RES['opt_profit'],
            opt_margin_pct=PNL_RES['opt_margin_pct'],
            profit_gain=PNL_RES['profit_gain'],
            margin_gain_pp=PNL_RES['margin_gain_pp'],
            tax_burden_drop=PNL_RES['tax_burden_drop'],
        ),
        fx_plus3_pct=fx_p3,
        fx_plus5_pct=fx_p5,
        dual_channel=dual_ch,
    )
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    # 一致性断言检查
    assert len(SKUS) == 12
    assert len(ORDERS) == 16
    assert SKU_RES['FC-30']['unit_dutiable'] == 9.80
    assert SKU_RES['FC-30P']['unit_dutiable'] == 10.50
    assert SKU_RES['FC-30P']['excise_hit'] is True
    assert SKU_RES['CM-15G']['unit_dutiable'] == 16.00
    assert SKU_RES['CM-15G']['excise_hit'] is True
    assert SKU_RES['BB-1100P']['over_5000_single'] is True
    assert ORD_RES[10]['total_dutiable'] == 4950.00 and not ORD_RES[10]['over_single']
    assert ORD_RES[11]['total_dutiable'] == 5200.00 and ORD_RES[11]['over_single']
    assert ORD_RES[12]['total_dutiable'] == 5680.00 and ORD_RES[12]['over_single']
    assert ORD_RES[13]['total_dutiable'] == 5200.00 and ORD_RES[13]['status'] == '单件超¥5,000不可拆'
    assert ORD_RES[14]['total_dutiable'] == 4256.00 and ORD_RES[14]['over_annual']
    assert ORD_RES[15]['total_dutiable'] == 1361.00 and not ORD_RES[15]['over_annual'] and not ORD_RES[15]['over_single']

    print('generated attachments=5 deliverables=1 stats=', sp)
    for sid in SKU_IDS:
        r = SKU_RES[sid]
        print(f"{sid:10s} dut={r['dutiable']:7.2f} t1210={r['t_actual']*100:6.2f}% tax={r['tax_actual']:7.2f} "
              f"tgen={r['t_gen']*100:6.2f}% save={r['tax_saved_vs_gen']:7.2f} "
              f"m_buy={r['margin_buyer_tax']:5.2f}% m_sel={r['margin_seller_tax']:5.2f}% -> {r['decision']}")
    print('DECISIONS:', json.dumps(stats['decision_groups'], ensure_ascii=False))
    print('PNL:', json.dumps(stats['monthly_pnl'], ensure_ascii=False))
    print('REPACK:', json.dumps(REPACK_RES, ensure_ascii=False))


if __name__ == '__main__':
    main()
