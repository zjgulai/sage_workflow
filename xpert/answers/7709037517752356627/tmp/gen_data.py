#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037517752356627 计算跨境商品成本（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2025-11-08 Q4黑五圣诞大促前美国Amazon US FBA多链路全成本核算与头程比选
# 覆盖12个跨品类核心SKU（大件/抛货/重货/标准件），对比FCL整柜/LCL拼箱/空派专线三条头程链路，
# 核算净采购（含13%/9%退税折算）、国内集港报关、干线运费、关税/MPF/HMF、保险、FBA仓内费及退货损耗，
# 并识别泡比>2.5抛货体积重陷阱与跨尺寸分段/体积重阈值包装降档临界SKU。
import itertools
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

TID = '7709037517752356627'
ANCHOR_DATE = '2025-11-08'
FX_USD_CNY = 7.10
VAT_RATE = 0.13
INS_MARKUP = 1.10
INS_RATE_SEA = 0.0035
INS_RATE_AIR = 0.0020
MPF_RATE = 0.003464
HMF_RATE_SEA = 0.00125
FCL_EFF_CBM = 60.0
FCL_DOM_CNY_PER_CTN = 4260.0      # ¥4260/柜 ÷ 60 CBM ÷ 7.10 = $10.00/CBM
FCL_SEA_USD_PER_CTN = 4500.0      # $4500/柜 ÷ 60 CBM = $75.00/CBM (海运干线$3600 + 目的港拆提派送$900)
FCL_DOM_PER_CBM = FCL_DOM_CNY_PER_CTN / FCL_EFF_CBM / FX_USD_CNY
FCL_SEA_PER_CBM = FCL_SEA_USD_PER_CTN / FCL_EFF_CBM
LCL_DOM_CNY_PER_RT = 142.0        # ¥142/RT ÷ 7.10 = $20.00/RT
LCL_DOM_PER_RT = LCL_DOM_CNY_PER_RT / FX_USD_CNY
LCL_SEA_PER_RT = 170.00           # 美森快船拼箱DDP干线+派送
AIR_DOM_CNY_PER_KG = 5.68         # ¥5.68/kg ÷ 7.10 = $0.80/kg
AIR_DOM_PER_KG = AIR_DOM_CNY_PER_KG / FX_USD_CNY
AIR_RATE_GEN = 5.80               # 普货空派专线 $/kg
AIR_RATE_SENS = 6.80              # 带电/液体膏体敏感货空派专线 $/kg
AIR_VOL_DIV = 6000.0
FBA_DIM_DIV = 139.0
CM_PER_INCH = 2.54
LB_PER_KG = 2.20462
BUBBLE_TRAP_LIMIT = 2.50
FCL_MIN_BATCH_CBM = 5.00
DOS_FCL_MIN = 30
DOS_LCL_MIN = 20
AIR_MARGIN_FLOOR = 0.05

# ============================================================
# 主数据：棉朵BloomBaby 12个跨品类核心SKU原始台账输入
# 全部派生指标均由本脚本从以下原始字段实时复算
# ============================================================
RAW_SKUS = [
    dict(
        sku='BB-1000', name='轻便婴儿车', category='出行装备', group='大件类', attr='普货',
        hs='8715.00.0020', ex_cny=540.00, vat=0.13, rebate=0.13, price=199.00, comm=0.15,
        base_tariff=0.000, add_tariff=0.075,
        ul=74.0, uw=48.0, uh=28.0, uwt=9.80,
        cl=76.0, cw=50.0, ch=30.0, pcs=1, cgross=10.60,
        ret_rate=0.060, unsell_ratio=0.45, st_days=42, dos=48, plan_qty=300,
        orig_route='FCL整柜', batch_note='圣诞季主力整柜补货，独立整柜/混柜发货',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='大件整车，适用Large Bulky大件尾程阶梯'
    ),
    dict(
        sku='CS-200', name='提篮式安全座椅', category='出行装备', group='大件类', attr='普货',
        hs='9401.80.6023', ex_cny=365.00, vat=0.13, rebate=0.13, price=139.00, comm=0.15,
        base_tariff=0.000, add_tariff=0.075,
        ul=54.0, uw=42.0, uh=36.0, uwt=6.20,
        cl=56.0, cw=44.0, ch=38.0, pcs=1, cgross=7.00,
        ret_rate=0.055, unsell_ratio=0.50, st_days=38, dos=42, plan_qty=400,
        orig_route='FCL整柜', batch_note='大件安全座椅整柜常规补货',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='大件座椅，泡沫缓冲一体箱装'
    ),
    dict(
        sku='BS-4P', name='婴儿床品4件套', category='家居', group='抛货类', attr='普货',
        hs='6302.21.9050', ex_cny=76.00, vat=0.13, rebate=0.13, price=39.90, comm=0.15,
        base_tariff=0.149, add_tariff=0.075,
        ul=41.5, uw=33.0, uh=21.3, uwt=1.10,
        cl=68.0, cw=43.5, ch=44.5, pcs=4, cgross=5.10,
        ret_rate=0.045, unsell_ratio=0.40, st_days=45, dos=36, plan_qty=1200,
        orig_route='LCL拼箱', batch_note='原计划LCL补货，未做抽真空压缩导致入大件档',
        opt_cand='是', opt_mode='抽真空压缩袋降厚（21.3cm→10.5cm，跨8in大件阈值）',
        oul=41.5, ouw=33.0, ouh=10.5, ocl=68.0, ocw=43.5, och=44.0, opcs=8, ocgross=9.60, opkg=0.18,
        remark='蓬松彩盒21.3cm(8.39in)超8in阈值仅0.39in，触发Large Bulky高额惩罚'
    ),
    dict(
        sku='SW-01', name='防惊跳睡袋', category='家居', group='抛货类', attr='普货',
        hs='6209.20.5045', ex_cny=52.00, vat=0.13, rebate=0.13, price=27.90, comm=0.17,
        base_tariff=0.149, add_tariff=0.075,
        ul=35.6, uw=26.7, uh=6.8, uwt=0.42,
        cl=55.5, cw=37.5, ch=43.0, pcs=12, cgross=5.64,
        ret_rate=0.050, unsell_ratio=0.35, st_days=35, dos=38, plan_qty=2500,
        orig_route='空派专线', batch_note='运营原误排空派备货，未核实高泡比体积重惩罚',
        opt_cand='是', opt_mode='抽真空平折降档（6.8cm→1.75cm，跨0.75in小号标准阈值）',
        oul=35.6, ouw=26.7, ouh=1.75, ocl=55.5, ocw=37.5, och=19.5, opcs=20, ocgross=9.00, opkg=0.08,
        remark='实重14.82oz≤16oz但蓬松盒厚2.68in超0.75in，抽真空可直降Small Standard'
    ),
    dict(
        sku='TK-100', name='早教积木100pcs', category='玩具', group='抛货类', attr='普货',
        hs='9503.00.0073', ex_cny=44.00, vat=0.13, rebate=0.13, price=24.90, comm=0.15,
        base_tariff=0.000, add_tariff=0.075,
        ul=39.4, uw=29.2, uh=13.2, uwt=0.80,
        cl=60.5, cw=41.5, ch=55.0, pcs=8, cgross=7.20,
        ret_rate=0.040, unsell_ratio=0.40, st_days=40, dos=24, plan_qty=1600,
        orig_route='空派专线', batch_note='DOS=24天低于30天，原计划拟用空派赶黑五补货',
        opt_cand='是', opt_mode='紧凑内盒+扩装箱数（8→16件/箱，FBA计费重跨3lb阶梯）',
        oul=29.0, ouw=21.5, ouh=10.6, ocl=60.0, ocw=45.0, och=44.5, opcs=16, ocgross=13.60, opkg=0.12,
        remark='松散吸塑展示盒导致抛货泡比3.20且FBA体积重6.67lb（实重仅1.76lb）'
    ),
    dict(
        sku='FW-80X6', name='婴儿湿巾80抽×6提装', category='消耗品', group='重货类', attr='液体膏体',
        hs='3401.19.0000', ex_cny=46.00, vat=0.13, rebate=0.09, price=23.90, comm=0.15,
        base_tariff=0.000, add_tariff=0.075,
        ul=21.0, uw=18.5, uh=14.0, uwt=3.15,
        cl=43.5, cw=38.5, ch=15.5, pcs=4, cgross=13.40,
        ret_rate=0.025, unsell_ratio=0.80, st_days=30, dos=40, plan_qty=2400,
        orig_route='LCL拼箱', batch_note='原按LCL拼箱备货，待评估并入定期FCL整柜',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='适用9%出口退税率（保留4%征退税率差）；高密度重货'
    ),
    dict(
        sku='BS-300', name='二类婴儿洗发沐浴露', category='洗护', group='重货类', attr='液体膏体',
        hs='3305.10.0000', ex_cny=16.50, vat=0.13, rebate=0.13, price=12.90, comm=0.15,
        base_tariff=0.000, add_tariff=0.250,
        ul=15.0, uw=6.0, uh=4.5, uwt=0.43,
        cl=36.5, cw=27.5, ch=15.8, pcs=36, cgross=16.20,
        ret_rate=0.030, unsell_ratio=0.85, st_days=32, dos=24, plan_qty=1800,
        orig_route='LCL拼箱', batch_note='小批急补（0.79CBM且DOS=24天），LCL快船衔接',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='密度1021.5kg/CBM>1000，LCL按毛重吨RT计费'
    ),
    dict(
        sku='CM-50', name='护臀膏50ml', category='洗护', group='重货类', attr='液体膏体',
        hs='3304.99.5000', ex_cny=11.80, vat=0.13, rebate=0.13, price=10.90, comm=0.15,
        base_tariff=0.000, add_tariff=0.250,
        ul=13.0, uw=6.5, uh=1.8, uwt=0.155,
        cl=27.5, cw=20.5, ch=19.0, pcs=60, cgross=10.90,
        ret_rate=0.025, unsell_ratio=0.85, st_days=25, dos=15, plan_qty=1600,
        orig_route='LCL拼箱', batch_note='DOS=15天黑五断货预警，原LCL20天来不及入仓',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='Small Standard小号标准件；密度1017.6kg/CBM，LCL按吨计且空派仅按实重无体积罚'
    ),
    dict(
        sku='NB-DB01', name='纸尿裤日用NB', category='消耗品', group='标准件', attr='普货',
        hs='9619.00.1530', ex_cny=22.80, vat=0.13, rebate=0.09, price=14.90, comm=0.15,
        base_tariff=0.000, add_tariff=0.075,
        ul=25.0, uw=17.5, uh=12.0, uwt=0.90,
        cl=52.0, cw=37.0, ch=50.0, pcs=16, cgross=15.40,
        ret_rate=0.020, unsell_ratio=0.70, st_days=28, dos=36, plan_qty=3200,
        orig_route='LCL拼箱', batch_note='大批量高频消耗品，原LCL备货挤占微薄毛利',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='适用9%出口退税率；高动销标准件'
    ),
    dict(
        sku='BF-150', name='防胀气奶瓶150ml', category='喂养', group='标准件', attr='普货',
        hs='3924.10.4000', ex_cny=16.80, vat=0.13, rebate=0.13, price=12.90, comm=0.15,
        base_tariff=0.034, add_tariff=0.075,
        ul=15.5, uw=7.2, uh=7.2, uwt=0.24,
        cl=38.0, cw=32.5, ch=30.5, pcs=40, cgross=10.50,
        ret_rate=0.035, unsell_ratio=0.75, st_days=22, dos=14, plan_qty=2000,
        orig_route='FCL整柜', batch_note='DOS仅14天急需黑五保供，原排FCL30天必断货',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='高动销引流标品，泡比0.70适合紧急空派保供'
    ),
    dict(
        sku='SC-250', name='吸管杯250ml', category='喂养', group='标准件', attr='普货',
        hs='3924.10.4000', ex_cny=22.50, vat=0.13, rebate=0.13, price=14.90, comm=0.15,
        base_tariff=0.034, add_tariff=0.075,
        ul=17.5, uw=8.8, uh=8.2, uwt=0.30,
        cl=54.5, cw=37.0, ch=26.5, pcs=36, cgross=11.80,
        ret_rate=0.035, unsell_ratio=0.70, st_days=28, dos=25, plan_qty=1200,
        orig_route='FCL整柜', batch_note='批体积仅1.78CBM且DOS=25天，改走美森LCL拼箱',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='小批量常规学饮杯'
    ),
    dict(
        sku='FM-02', name='辅食料理机', category='喂养', group='标准件', attr='带电',
        hs='8509.40.0025', ex_cny=168.00, vat=0.13, rebate=0.13, price=69.00, comm=0.15,
        base_tariff=0.044, add_tariff=0.250,
        ul=25.0, uw=19.5, uh=18.0, uwt=1.45,
        cl=52.0, cw=41.0, ch=38.0, pcs=8, cgross=12.80,
        ret_rate=0.075, unsell_ratio=0.55, st_days=36, dos=40, plan_qty=800,
        orig_route='空派专线', batch_note='DOS=40天充足但原误选带电敏感货高价空派',
        opt_cand='否', opt_mode='', oul=0, ouw=0, ouh=0, ocl=0, ocw=0, och=0, opcs=0, ocgross=0, opkg=0.0,
        remark='带电厨电高退货率(7.5%)且含29.4%进口综合关税'
    ),
]


# ============================================================
# 物理装载校验 & 核心核算引擎
# ============================================================
def verify_packing_fit(ul, uw, uh, cl, cw, ch, pcs):
    for p in itertools.permutations([ul, uw, uh]):
        if int(cl // p[0]) * int(cw // p[1]) * int(ch // p[2]) >= pcs:
            return True
    return False


def calc_fba_metrics(ul, uw, uh, uwt):
    """依据附件03规则：cm→inch, kg→lb/oz, 判定FBA尺寸分段、计费重、入库配置费、尾程配送费及月度仓储费率。"""
    dims_in = sorted([ul / CM_PER_INCH, uw / CM_PER_INCH, uh / CM_PER_INCH], reverse=True)
    L, W, H = dims_in
    wt_lb = uwt * LB_PER_KG
    wt_oz = wt_lb * 16.0
    dim_lb = L * W * H / FBA_DIM_DIV
    cu_ft = L * W * H / 1728.0
    l_girth = L + 2.0 * (W + H)

    if L <= 15.0 and W <= 12.0 and H <= 0.75 and wt_lb <= 1.0:
        tier = 'Small Standard'
        bill_lb = wt_lb
        bill_oz = wt_oz
        if bill_oz <= 4.0:
            ff = 3.06
        elif bill_oz <= 8.0:
            ff = 3.22
        elif bill_oz <= 12.0:
            ff = 3.40
        else:
            ff = 3.68
        place = 0.21
        st_rate = 2.40
    elif L <= 18.0 and W <= 14.0 and H <= 8.0 and wt_lb <= 20.0:
        tier = 'Large Standard'
        bill_lb = max(wt_lb, dim_lb)
        bill_oz = bill_lb * 16.0
        if bill_oz <= 4.0:
            ff = 3.68
        elif bill_oz <= 8.0:
            ff = 3.90
        elif bill_oz <= 12.0:
            ff = 4.15
        elif bill_oz <= 16.0:
            ff = 4.55
        elif bill_lb <= 1.5:
            ff = 5.32
        elif bill_lb <= 2.0:
            ff = 5.77
        elif bill_lb <= 2.5:
            ff = 6.18
        elif bill_lb <= 3.0:
            ff = 6.55
        else:
            ff = 6.92 + math.ceil((bill_lb - 3.0) / 0.25) * 0.08
        if bill_lb <= 1.0:
            place = 0.30
        elif bill_lb <= 3.0:
            place = 0.41
        else:
            place = 0.54
        st_rate = 2.40
    elif L <= 59.0 and W <= 33.0 and H <= 33.0 and l_girth <= 130.0 and wt_lb <= 50.0:
        tier = 'Large Bulky'
        bill_lb = max(wt_lb, dim_lb)
        if bill_lb <= 1.0:
            ff = 9.61
        else:
            ff = 9.61 + math.ceil(bill_lb - 1.0) * 0.38
        if bill_lb <= 5.0:
            place = 2.20
        elif bill_lb <= 15.0:
            place = 2.85
        elif bill_lb <= 35.0:
            place = 3.85
        else:
            place = 4.95
        st_rate = 1.40
    else:
        raise ValueError(f'超出Large Bulky上限: {dims_in}, {wt_lb}')

    return dict(
        dims_in=dims_in, wt_lb=wt_lb, wt_oz=wt_oz, dim_lb=dim_lb,
        cu_ft=cu_ft, tier=tier, bill_lb=bill_lb, place=place, ff=ff, st_rate=st_rate
    )


def calc_route_breakdown(net_usd, tariff_rate, attr, u_cbm, u_kg, u_vol, fba, st_days, ret_rate, unsell_ratio, price, comm, route, extra_pkg_usd=0.0):
    lcl_rt = max(u_cbm, u_kg / 1000.0)
    air_bill_kg = max(u_kg, u_vol)
    air_rate = AIR_RATE_GEN if attr == '普货' else AIR_RATE_SENS

    if route == 'FCL整柜':
        dom_usd = u_cbm * FCL_DOM_PER_CBM
        freight_usd = u_cbm * FCL_SEA_PER_CBM
        hmf_usd = net_usd * HMF_RATE_SEA
        ins_usd = (net_usd + freight_usd) * INS_MARKUP * INS_RATE_SEA
    elif route == 'LCL拼箱':
        dom_usd = lcl_rt * LCL_DOM_PER_RT
        freight_usd = lcl_rt * LCL_SEA_PER_RT
        hmf_usd = net_usd * HMF_RATE_SEA
        ins_usd = (net_usd + freight_usd) * INS_MARKUP * INS_RATE_SEA
    elif route == '空派专线':
        dom_usd = air_bill_kg * AIR_DOM_PER_KG
        freight_usd = air_bill_kg * air_rate
        hmf_usd = 0.0
        ins_usd = (net_usd + freight_usd) * INS_MARKUP * INS_RATE_AIR
    else:
        raise ValueError(route)

    duty_usd = net_usd * tariff_rate
    mpf_usd = net_usd * MPF_RATE
    storage_usd = fba['cu_ft'] * fba['st_rate'] * (st_days / 30.0)

    pre_loss_usd = (net_usd + dom_usd + freight_usd + duty_usd + mpf_usd + hmf_usd +
                    ins_usd + fba['place'] + fba['ff'] + storage_usd + extra_pkg_usd)
    loss_usd = pre_loss_usd * ret_rate * unsell_ratio
    total_cost_usd = pre_loss_usd + loss_usd

    comm_usd = price * comm
    net_rev_usd = price - comm_usd
    net_profit_usd = net_rev_usd - total_cost_usd
    net_margin = net_profit_usd / price

    return dict(
        route=route,
        net_usd=net_usd,
        dom_usd=dom_usd,
        freight_usd=freight_usd,
        duty_usd=duty_usd,
        mpf_usd=mpf_usd,
        hmf_usd=hmf_usd,
        ins_usd=ins_usd,
        fba_place_usd=fba['place'],
        fba_ff_usd=fba['ff'],
        fba_storage_usd=storage_usd,
        extra_pkg_usd=extra_pkg_usd,
        pre_loss_usd=pre_loss_usd,
        loss_usd=loss_usd,
        total_cost_usd=total_cost_usd,
        comm_usd=comm_usd,
        net_rev_usd=net_rev_usd,
        net_profit_usd=net_profit_usd,
        net_margin=net_margin,
    )


def evaluate_all():
    results = []
    for r in RAW_SKUS:
        assert verify_packing_fit(r['ul'], r['uw'], r['uh'], r['cl'], r['cw'], r['ch'], r['pcs']), r['sku']
        assert r['cgross'] > r['pcs'] * r['uwt'], r['sku']

        rebate_cny = r['ex_cny'] / (1.0 + r['vat']) * r['rebate']
        net_cny = r['ex_cny'] - rebate_cny
        net_usd = net_cny / FX_USD_CNY
        tariff_rate = r['base_tariff'] + r['add_tariff']

        ctn_cbm = (r['cl'] * r['cw'] * r['ch']) / 1e6
        u_cbm = ctn_cbm / r['pcs']
        u_kg = r['cgross'] / r['pcs']
        u_vol = ((r['cl'] * r['cw'] * r['ch']) / AIR_VOL_DIV) / r['pcs']
        bubble = u_vol / u_kg
        density = r['cgross'] / ctn_cbm
        lcl_rt = max(u_cbm, u_kg / 1000.0)
        air_bill_kg = max(u_kg, u_vol)
        batch_cbm = u_cbm * r['plan_qty']
        eff_loss_rate = r['ret_rate'] * r['unsell_ratio']

        fba = calc_fba_metrics(r['ul'], r['uw'], r['uh'], r['uwt'])

        routes = {}
        for rt in ['FCL整柜', 'LCL拼箱', '空派专线']:
            routes[rt] = calc_route_breakdown(
                net_usd, tariff_rate, r['attr'], u_cbm, u_kg, u_vol,
                fba, r['st_days'], r['ret_rate'], r['unsell_ratio'],
                r['price'], r['comm'], rt, extra_pkg_usd=0.0
            )

        # CST-08 确定性推荐通道决策树
        if r['dos'] >= DOS_FCL_MIN and batch_cbm >= FCL_MIN_BATCH_CBM:
            rec_route = 'FCL整柜'
            rec_reason = f"DOS={r['dos']}天≥30天且批体积{batch_cbm:.2f}CBM≥5.0CBM，满足整柜时效与批量阈值，单件成本最低"
        elif r['dos'] >= DOS_LCL_MIN:
            rec_route = 'LCL拼箱'
            if r['dos'] < DOS_FCL_MIN:
                rec_reason = f"DOS={r['dos']}天∈[20,30)天等不及FCL(30天)；美森LCL(20天)避开断货且比空派节省${routes['空派专线']['total_cost_usd']-routes['LCL拼箱']['total_cost_usd']:.2f}/件"
            else:
                rec_reason = f"批体积{batch_cbm:.2f}CBM<5.0CBM，美森LCL(20天)直发更灵活"
        else:
            if routes['空派专线']['net_margin'] >= AIR_MARGIN_FLOOR:
                rec_route = '空派专线'
                rec_reason = f"DOS={r['dos']}天<20天黑五断货红线，须走9天空派保供；泡比{bubble:.2f}<2.5且空派净毛利率{routes['空派专线']['net_margin']*100:.1f}%≥5%"
            else:
                rec_route = 'LCL拼箱'
                rec_reason = f"DOS={r['dos']}天<20天但空派净毛利率<5%，拒绝亏损空派改走LCL"

        orig_cost = routes[r['orig_route']]['total_cost_usd']
        rec_cost = routes[rec_route]['total_cost_usd']
        route_save_unit = orig_cost - rec_cost
        route_save_batch = route_save_unit * r['plan_qty']

        # 特殊标记
        flags = []
        if r['rebate'] < 0.13:
            flags.append(f"退税{int(r['rebate']*100)}%")
        if bubble > BUBBLE_TRAP_LIMIT:
            flags.append('抛货体积重陷阱(泡比>2.5)')
        if density > 1000.0:
            flags.append('重货LCL按吨计费(>1000kg/CBM)')
        if r['dos'] < DOS_LCL_MIN:
            flags.append('黑五断货预警(DOS<20天)')
        if r['opt_cand'] == '是':
            flags.append('包装降档临界候选')

        opt_res = None
        if r['opt_cand'] == '是':
            assert verify_packing_fit(r['oul'], r['ouw'], r['ouh'], r['ocl'], r['ocw'], r['och'], r['opcs']), f"{r['sku']} opt"
            assert r['ocgross'] > r['opcs'] * r['uwt'], f"{r['sku']} opt wt"
            ofba = calc_fba_metrics(r['oul'], r['ouw'], r['ouh'], r['uwt'])
            octn_cbm = (r['ocl'] * r['ocw'] * r['och']) / 1e6
            ou_cbm = octn_cbm / r['opcs']
            ou_kg = r['ocgross'] / r['opcs']
            ou_vol = ((r['ocl'] * r['ocw'] * r['och']) / AIR_VOL_DIV) / r['opcs']
            obubble = ou_vol / ou_kg
            odensity = r['ocgross'] / octn_cbm
            obatch_cbm = ou_cbm * r['plan_qty']
            # 重新按推荐通道（若压缩后仍≥5CBM且DOS≥30维持FCL）计算
            opt_route = rec_route
            obd = calc_route_breakdown(
                net_usd, tariff_rate, r['attr'], ou_cbm, ou_kg, ou_vol,
                ofba, r['st_days'], r['ret_rate'], r['unsell_ratio'],
                r['price'], r['comm'], opt_route, extra_pkg_usd=r['opkg']
            )
            opt_save_unit = rec_cost - obd['total_cost_usd']
            opt_save_batch = opt_save_unit * r['plan_qty']
            opt_res = dict(
                opt_route=opt_route, ofba=ofba, ou_cbm=ou_cbm, ou_kg=ou_kg,
                ou_vol=ou_vol, obubble=obubble, odensity=odensity, obatch_cbm=obatch_cbm,
                breakdown=obd, opt_save_unit=opt_save_unit, opt_save_batch=opt_save_batch,
            )

        total_save_batch = route_save_batch + (opt_res['opt_save_batch'] if opt_res else 0.0)

        results.append(dict(
            raw=r,
            rebate_cny=rebate_cny,
            net_cny=net_cny,
            net_usd=net_usd,
            tariff_rate=tariff_rate,
            ctn_cbm=ctn_cbm,
            u_cbm=u_cbm,
            u_kg=u_kg,
            u_vol=u_vol,
            bubble=bubble,
            density=density,
            lcl_rt=lcl_rt,
            air_bill_kg=air_bill_kg,
            batch_cbm=batch_cbm,
            eff_loss_rate=eff_loss_rate,
            fba=fba,
            routes=routes,
            rec_route=rec_route,
            rec_reason=rec_reason,
            orig_cost=orig_cost,
            rec_cost=rec_cost,
            route_save_unit=route_save_unit,
            route_save_batch=route_save_batch,
            opt=opt_res,
            total_save_batch=total_save_batch,
            flags=flags,
        ))
    return results


RES = evaluate_all()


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


def generate_attachments():
    # ---------- 附件01 12SKU采购退税与包装尺寸重量台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s1_rows = [
        [r['sku'], r['name'], r['category'], r['group'], r['attr'], r['hs'],
         round(r['ex_cny'], 2), f"{r['vat']*100:.0f}%", f"{r['rebate']*100:.0f}%",
         round(r['price'], 2), f"{r['comm']*100:.0f}%", r['remark']]
        for r in RAW_SKUS
    ]
    write_table(
        wb, '采购退税与售价台账',
        f'棉朵BloomBaby美国FBA 12核心SKU采购退税与售价台账（{ANCHOR_DATE}）',
        ['SKU编码', '商品名称', '品类归属', '货性分类', '货品属性', '美国HS编码',
         '含税出厂采购价(CNY)', '增值税率', '出口退税率', '现行Amazon_US售价(USD)', '平台佣金率', '备注'],
        s1_rows, [11, 20, 10, 10, 11, 15, 19, 10, 11, 22, 11, 44]
    )

    s2_rows = []
    for r in RAW_SKUS:
        s2_rows.append([
            r['sku'], r['name'],
            r['ul'], r['uw'], r['uh'], r['uwt'],
            r['cl'], r['cw'], r['ch'], r['pcs'], r['cgross'],
            r['opt_cand'], r['opt_mode'] if r['opt_mode'] else '—',
            r['oul'] if r['opt_cand'] == '是' else '—',
            r['ouw'] if r['opt_cand'] == '是' else '—',
            r['ouh'] if r['opt_cand'] == '是' else '—',
            r['ocl'] if r['opt_cand'] == '是' else '—',
            r['ocw'] if r['opt_cand'] == '是' else '—',
            r['och'] if r['opt_cand'] == '是' else '—',
            r['opcs'] if r['opt_cand'] == '是' else '—',
            r['ocgross'] if r['opt_cand'] == '是' else '—',
            r['opkg'] if r['opt_cand'] == '是' else 0.00,
        ])
    write_table(
        wb, '包装尺寸重量与优化参数',
        '12SKU单品包装尺寸重量、出口外箱装箱规格与包装优化参数',
        ['SKU编码', '商品名称', '单品长(cm)', '单品宽(cm)', '单品高(cm)', '单品实重(kg)',
         '外箱长(cm)', '外箱宽(cm)', '外箱高(cm)', '装箱数(件/箱)', '整箱毛重(kg)',
         '是否包装优化候选', '优化方式', '优化后单品长(cm)', '优化后单品宽(cm)', '优化后单品高(cm)',
         '优化后外箱长(cm)', '优化后外箱宽(cm)', '优化后外箱高(cm)', '优化后装箱数', '优化后箱毛重(kg)',
         '单件包材改造增量(USD)'],
        s2_rows, [11, 18, 11, 11, 11, 12, 11, 11, 11, 13, 13, 15, 36, 14, 14, 14, 14, 14, 14, 12, 14, 18]
    )

    write_table(
        wb, '口径说明', '采购退税与度量衡换算口径说明',
        ['项目', '公式/标准', '说明'],
        [
            ['出口退税换算', '净采购成本(CNY) = 含税出厂采购价 - 含税出厂采购价÷(1+13%)×退税率', '13%退税等效÷1.13；9%退税保留4%征退税率差(FW-80X6/NB-DB01)'],
            ['汇率基准', 'USD/CNY = 7.10', '2025-11-08 Q4大促核算基准汇率'],
            ['长度换算', '1 inch = 2.54 cm', 'Amazon FBA尺寸分段判定必须换算为英寸(inch)'],
            ['重量换算', '1 kg = 2.20462 lb；1 lb = 16 oz', 'Amazon FBA尾程计费换算为磅(lb)与盎司(oz)'],
            ['单件分摊外箱指标', '单件CBM = 外箱体积(m³)÷装箱数；单件实重 = 整箱毛重÷装箱数', '用于FCL/LCL/空派头程计费；空派体积重=外箱L×W×H÷6000÷装箱数'],
            ['泡比定义', '泡比 = 单件空派体积重(kg) ÷ 单件分摊实重(kg)', '泡比>2.5判定为抛货高泡比，空派极易触发体积重陷阱'],
        ],
        [18, 56, 52]
    )
    wb.save(os.path.join(ATT, '附件01_12SKU采购退税与包装尺寸重量台账.xlsx'))

    # ---------- 附件02 三链路头程运价与集港清关税费率表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(
        wb, '汇率与国内段费率',
        f'汇率基准与三链路国内集港/进仓/报关费率表（{ANCHOR_DATE}）',
        ['链路名称', '适用计费基准', '国内段费用原币(CNY)', '基准汇率', '折算USD费率', '国内段覆盖明细'],
        [
            ['FCL整柜', '按40HQ有效装载60.0 CBM分摊', f'¥{FCL_DOM_CNY_PER_CTN:.2f}/柜（¥{FCL_DOM_CNY_PER_CTN/FCL_EFF_CBM:.2f}/CBM）',
             FX_USD_CNY, round(FCL_DOM_PER_CBM, 2), '工厂至盐田/北仑拖车+出口报关+港杂THC包干'],
            ['LCL拼箱', '按计费RT=max(CBM, 实重kg÷1000)', f'¥{LCL_DOM_CNY_PER_RT:.2f}/RT',
             FX_USD_CNY, round(LCL_DOM_PER_RT, 2), '国内CFS拼箱进仓+出口报关+文件港杂费'],
            ['空派专线', '按空派计费重=max(实重kg, 体积重kg)', f'¥{AIR_DOM_CNY_PER_KG:.2f}/kg',
             FX_USD_CNY, round(AIR_DOM_PER_KG, 2), '国内提货+机场安检+出口报关操作费'],
        ],
        [14, 34, 28, 10, 14, 48]
    )

    write_table(
        wb, '三链路干线与保险费率',
        '头程干线运价、时效约束、体积重与货运保险费率表',
        ['链路名称', '运输时效(天)', '干线计费单位', '普货干线费率(USD)', '敏感货(带电/液膏)干线费率(USD)',
         '最小建议批量/适用约束', '货运保险加成系数', '货运保险费率', '保险计提基数'],
        [
            ['FCL整柜', 30, 'CBM（按40HQ有效60.0 CBM分摊）', 75.00, 75.00,
             '40HQ海运$3600+目的港拆提派送$900=$4500/柜；单批≥5.0CBM且DOS≥30天', 1.10, '0.35%', '(净采购成本+干线运费)×1.10'],
            ['LCL拼箱', 20, 'RT=max(CBM, 实重kg÷1000)', 170.00, 170.00,
             '美森快船DDP含目的港清关拆派；适合DOS∈[20,30)天或<5.0CBM小批', 1.10, '0.35%', '(净采购成本+干线运费)×1.10'],
            ['空派专线', 9, 'kg=max(实重kg, L×W×H÷6000)', AIR_RATE_GEN, AIR_RATE_SENS,
             '大陆/香港直飞美西DDP；适合DOS<20天紧急补货且空派净毛利率≥5%', 1.10, '0.20%', '(净采购成本+干线运费)×1.10'],
        ],
        [12, 12, 30, 18, 26, 52, 16, 12, 28]
    )

    duty_rows = [
        [r['sku'], r['name'], r['hs'], f"{r['base_tariff']*100:.1f}%", f"{r['add_tariff']*100:.1f}%",
         f"{(r['base_tariff']+r['add_tariff'])*100:.1f}%",
         '0.3464%', '0.1250%（空派豁免0%）', '完税货值 = 净采购成本(USD)']
        for r in RAW_SKUS
    ]
    write_table(
        wb, '美国进口关税与清关费率',
        '12SKU美国HTS进口关税税率与MPF/HMF清关费率表',
        ['SKU编码', '商品名称', '美国HS编码', '最惠国基础关税率', '301/对等加征税率',
         '综合进口关税率', 'MPF费率(三链路均征)', 'HMF港务费率(仅海运)', '完税计征基数'],
        duty_rows, [11, 20, 15, 16, 16, 14, 18, 22, 24]
    )
    wb.save(os.path.join(ATT, '附件02_三链路头程运价与集港清关税费率表.xlsx'))

    # ---------- 附件03 Amazon_FBA尺寸分段尾程与Q4仓储费率表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(
        wb, 'FBA尺寸分段判定规则',
        'Amazon US 2025 FBA尺寸分段与计费重判定标准（单品销售包装口径）',
        ['尺寸分段', '最长边上限(in)', '次长边上限(in)', '最短边上限(in)', '单品实重上限(lb)', '围长约束', '体积重计算与计费重规则'],
        [
            ['Small Standard', '≤15.0', '≤12.0', '≤0.75', '≤1.0 (16oz)', '无', '仅按单品实重(oz)计费，不计体积重'],
            ['Large Standard', '≤18.0', '≤14.0', '≤8.00', '≤20.0', '无', '计费重=max(实重lb, L×W×H÷139)'],
            ['Large Bulky', '≤59.0', '≤33.0', '≤33.0', '≤50.0', 'L+2×(W+H)≤130.0', '计费重=max(实重lb, L×W×H÷139)'],
        ],
        [16, 14, 14, 14, 16, 18, 38]
    )

    write_table(
        wb, 'FBA尾程配送费率阶梯',
        'Amazon US FBA尾程配送费率阶梯表（2025 Q4旺季生效口径，USD/件）',
        ['尺寸分段', '计费重量区间', '尾程配送费(USD/件)', '超基重阶梯公式/备注'],
        [
            ['Small Standard', '≤4 oz', 3.06, '按单品实重计费'],
            ['Small Standard', '(4, 8] oz', 3.22, '按单品实重计费'],
            ['Small Standard', '(8, 12] oz', 3.40, '按单品实重计费'],
            ['Small Standard', '(12, 16] oz', 3.68, '按单品实重计费（16oz=1.0lb）'],
            ['Large Standard', '≤4 oz', 3.68, '取实重与L×W×H/139较大值'],
            ['Large Standard', '(4, 8] oz', 3.90, '同上'],
            ['Large Standard', '(8, 12] oz', 4.15, '同上'],
            ['Large Standard', '(12, 16] oz', 4.55, '同上'],
            ['Large Standard', '(1.0, 1.5] lb', 5.32, '同上'],
            ['Large Standard', '(1.5, 2.0] lb', 5.77, '同上'],
            ['Large Standard', '(2.0, 2.5] lb', 6.18, '同上'],
            ['Large Standard', '(2.5, 3.0] lb', 6.55, '同上'],
            ['Large Standard', '(3.0, 20.0] lb', '6.92 + ceil((计费重lb-3.0)/0.25) × 0.08', '超过3lb部分每4oz(0.25lb)向上进位加收$0.08'],
            ['Large Bulky', '≤1.0 lb', 9.61, '取实重与L×W×H/139较大值'],
            ['Large Bulky', '(1.0, 50.0] lb', '9.61 + ceil(计费重lb-1.0) × 0.38', '超过1lb部分每1lb向上进位加收$0.38'],
        ],
        [16, 18, 36, 46]
    )

    write_table(
        wb, 'FBA入库配置与Q4仓储费',
        'Amazon US FBA入库配置服务费与Q4旺季(10–12月)仓储费率表',
        ['费用类型', '尺寸分段', '计费重区间', '费率(USD)', '分摊计算口径'],
        [
            ['入库配置费', 'Small Standard', '≤16 oz', 0.21, '美西单点入库最小拆分默认口径，按件计收'],
            ['入库配置费', 'Large Standard', '≤1.0 lb', 0.30, '按计费重分档计收'],
            ['入库配置费', 'Large Standard', '(1.0, 3.0] lb', 0.41, '按计费重分档计收'],
            ['入库配置费', 'Large Standard', '(3.0, 20.0] lb', 0.54, '按计费重分档计收'],
            ['入库配置费', 'Large Bulky', '≤5.0 lb', 2.20, '大件单点入库分档'],
            ['入库配置费', 'Large Bulky', '(5.0, 15.0] lb', 2.85, '大件单点入库分档'],
            ['入库配置费', 'Large Bulky', '(15.0, 35.0] lb', 3.85, '大件单点入库分档'],
            ['入库配置费', 'Large Bulky', '(35.0, 50.0] lb', 4.95, '大件单点入库分档'],
            ['Q4旺季仓储费', 'Small/Large Standard', '全部标准件', 2.40, '$2.40/cu ft/月；单件体积cu_ft=L×W×H(in³)÷1728；分摊=cu_ft×2.40×(月均库龄天数÷30)'],
            ['Q4旺季仓储费', 'Large Bulky', '全部大件', 1.40, '$1.40/cu ft/月；分摊=cu_ft×1.40×(月均库龄天数÷30)'],
        ],
        [16, 18, 16, 12, 66]
    )
    wb.save(os.path.join(ATT, '附件03_Amazon_FBA尺寸分段尾程与Q4仓储费率表.xlsx'))

    # ---------- 附件04 品类退货损耗与Q4计划补货量明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ret_rows = []
    for r in RAW_SKUS:
        eff = r['ret_rate'] * r['unsell_ratio']
        risk = '紧急断货预警(DOS<20天)' if r['dos'] < 20 else ('中短库存(20–29天)' if r['dos'] < 30 else '库存安全(≥30天)')
        ret_rows.append([
            r['sku'], r['name'], r['category'], f"{r['ret_rate']*100:.1f}%",
            f"{r['unsell_ratio']*100:.0f}%", f"{eff*100:.2f}%",
            r['st_days'], r['dos'], risk
        ])
    write_table(
        wb, '退货损耗与库存时效参数',
        f'12SKU退货不可售损耗参数与当前FBA库存可用天数（{ANCHOR_DATE}快照）',
        ['SKU编码', '商品名称', '品类归属', '品类退货率', '退货不可售报废折损比例',
         '等效退货损耗率', '预期Q4月均库龄(天)', '当前FBA可用天数DOS(天)', '库存时效状态'],
        ret_rows, [11, 20, 10, 12, 22, 15, 18, 22, 24]
    )

    plan_rows = [
        [r['sku'], r['name'], r['plan_qty'], r['orig_route'], r['batch_note']]
        for r in RAW_SKUS
    ]
    write_table(
        wb, 'Q4计划补货量与通道现状',
        'Q4黑五圣诞补货计划数量与原计划默认头程通道明细',
        ['SKU编码', '商品名称', 'Q4计划补货量(件)', '原计划默认通道', '原计划补货批次说明'],
        plan_rows, [11, 20, 18, 16, 54]
    )

    write_table(
        wb, '口径说明', '退货损耗与补货时效口径说明',
        ['口径项', '定义/公式'],
        [
            ['不可售退货损耗', '前置全成本(净采购+国内段+干线头程+关税+MPF+HMF+保险+FBA入库配置+FBA尾程+FBA旺季仓储+包材改造) × 品类退货率 × 不可售报废折损比例'],
            ['单件全成本', '单件全成本 = 前置全成本 + 不可售退货损耗'],
            ['批量降本计算', '通道切换批量变动 = (原计划通道单件全成本 - 推荐通道单件全成本) × Q4计划补货量；包装优化额外降本 = (推荐通道原包装全成本 - 包装优化后全成本) × Q4计划补货量'],
            ['DOS时效阈值', 'DOS<20天无法等待海运(20/30天)触发断货预警；20≤DOS<30天适用LCL快船(20天)；DOS≥30天且批体积≥5.0CBM适用FCL整柜(30天)'],
        ],
        [20, 96]
    )
    wb.save(os.path.join(ATT, '附件04_品类退货损耗与Q4计划补货量明细.xlsx'))

    # ---------- 附件05 跨境商品全成本核算与头程比选口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['CST-01', '出厂净采购与出口退税口径',
         '统一汇率USD/CNY=7.10；退税额(CNY)=含税出厂采购价÷(1+13%)×出口退税率；净采购成本(CNY)=含税出厂采购价-退税额；净采购成本(USD)=净采购成本(CNY)÷7.10。13%退税等效÷1.13，9%退税保留4%征退税率差。',
         '不得直接乘(1-退税率)'],
        ['CST-02', '外箱实重体积与泡比判定',
         '单件CBM=外箱体积(L×W×H÷1000000)÷装箱数；单件实重=整箱毛重÷装箱数；空派单件体积重=外箱(L×W×H÷6000)÷装箱数；泡比=单件体积重÷单件实重；整箱密度=整箱毛重÷外箱CBM。泡比>2.5判定抛货高泡比预警，密度>1000kg/CBM为重货。',
         'L×W×H单位为cm'],
        ['CST-03', '三链路国内段与干线计价',
         'FCL(30天)：按40HQ有效装载60.0CBM分摊，国内$10/CBM+干线$75/CBM=$85/CBM；LCL(20天)：按RT=max(单件CBM, 单件实重kg/1000)计价，国内$20/RT+干线$170/RT=$190/RT；空派(9天)：按计费重=max(单件实重, 单件体积重)计价，国内$0.80/kg+干线(普货$5.80/敏感货$6.80)。',
         '三链路平行独立测算'],
        ['CST-04', '美国进口关税MPF/HMF与保险',
         '完税货值=净采购成本(USD)。进口关税=完税货值×综合关税率；MPF=完税货值×0.3464%(三链路均计，合并报关落入CBP区间按从价分摊)；HMF=完税货值×0.125%(仅FCL/LCL海运征收，空派豁免0%)；货运保险=(净采购成本+干线运费)×1.10×费率(海运0.35%，空派0.20%)。',
         '注意空派豁免HMF与保险差'],
        ['CST-05', 'FBA尺寸分段与仓内三项费用',
         '按单品包装尺寸(cm÷2.54转inch)与单品实重(kg×2.20462转lb)查附件03判Small Standard/Large Standard/Large Bulky；Large Standard与Large Bulky计费重=max(实重, L×W×H/139)；查表计提入库配置费、尾程配送费及Q4旺季仓储费(cu_ft×$2.40或$1.40×库龄天数/30)。',
         'Small Standard不计体积重'],
        ['CST-06', '退货不可售损耗与全成本汇总',
         '前置全成本=净采购+国内段+干线头程+关税+MPF+HMF+保险+FBA入库配置+FBA尾程+FBA旺季仓储(+包装改造增量)；退货损耗=前置全成本×品类退货率×不可售报废折损比例；单件全成本=前置全成本+退货损耗。',
         '覆盖全链路含售后报废'],
        ['CST-07', '平台净收入与净毛利率口径',
         '平台佣金=现行售价×佣金率；平台净收入=现行售价-平台佣金；单件净毛利=平台净收入-单件全成本；净毛利率=单件净毛利÷现行售价（以现行Amazon US售价USD为分母）。',
         '固定以现行售价为分母'],
        ['CST-08', '最优头程通道推荐决策树',
         '①DOS≥30天且批体积≥5.0CBM→推荐FCL整柜；②不满足①且DOS≥20天→推荐LCL拼箱(20天)；③DOS<20天黑五断货预警→若空派净毛利率≥5%则推荐空派专线(9天)保供，否则拒绝亏损空派改LCL。',
         '兼顾时效防断货与经济性'],
        ['CST-09', '体积重陷阱与包装降档判定',
         '对泡比>2.5SKU核算空派暴涨额与亏损幅度；对附件01包装优化候选SKU，按优化后单品/外箱尺寸及装箱数（并计入单件包材改造增量）重算推荐通道单件全成本，验证是否跨过0.75in/8.0in/3.0lb阈值及Q4批量降本总额。',
         '改造成本须计入退货损耗前基数'],
        ['CST-10', '可审计交付台账字段要求',
         '须交付6工作表台账：全链路比选总览/出厂采购与物流参数明细/三链路全成本分项对比/体积重陷阱与包装优化测算/Q4批量降本与通道切换汇总/判例与口径说明。',
         '全部数值须可由附件01–04复算'],
    ]
    write_table(
        wb, '核算与比选规则总表',
        '棉朵BloomBaby跨境商品全成本核算与头程比选口径（CST-01~10）',
        ['规则编号', '规则名称', '规则正文与计算公式', '执行要点'],
        rules, [11, 24, 96, 26]
    )

    write_table(
        wb, '参数与阈值速查表',
        '核心参数、税率与临界阈值速查',
        ['参数/阈值名称', '设定数值', '依据与适用范围'],
        [
            ['汇率 USD/CNY', '7.10', '2025-11-08 统一折算基准'],
            ['增值税税率', '13%', '出厂含税采购价含税率'],
            ['出口退税率', '13%（10SKU）/ 9%（FW-80X6, NB-DB01）', '退税额=含税价÷1.13×退税率'],
            ['FCL整柜全包干费率', '国内$10/CBM + 干线$75/CBM = $85/CBM', '40HQ有效装载60.0 CBM，时效30天'],
            ['LCL拼箱全包干费率', '国内$20/RT + 干线$170/RT = $190/RT', 'RT=max(CBM, 实重kg/1000)，时效20天'],
            ['空派专线费率', '国内$0.80/kg + 干线普货$5.80 / 敏感货$6.80', '计费重=max(实重, L×W×H/6000)，时效9天'],
            ['MPF / HMF费率', 'MPF=0.3464%(全链路) / HMF=0.125%(仅海运)', '完税基数=净采购成本(USD)'],
            ['货运保险费率', '投保加成1.10；海运0.35% / 空派0.20%', '基数=(净采购成本+干线运费)×1.10'],
            ['FBA尺寸分段临界', 'Small≤0.75in且≤1lb；Large Std≤8.0in且≤20lb', 'Large Std>3lb起跳阶梯；139体积重除数'],
            ['抛货体积重陷阱阈值', '泡比 > 2.50', '空派体积重超实重2.5倍以上'],
            ['重货吨重计费阈值', '整箱密度 > 1000 kg/CBM', 'LCL计费RT取毛重吨而非CBM'],
            ['FCL批量门槛与DOS阈值', '批体积≥5.0CBM；DOS≥30天FCL / [20,30)LCL / <20空派', '空派保供净毛利率下限≥5.0%'],
        ],
        [24, 42, 48]
    )

    write_table(
        wb, '交付台账字段字典',
        '交付台账结构与留痕字段规范',
        ['工作表名称', '核心留痕字段', '审计要求'],
        [
            ['全链路比选总览', '12SKU泡比/密度/DOS/原通道/推荐通道/三链路单件全成本/净毛利率/包装优化后成本/批量总降本', '一页看全12SKU比选结论与降本空间'],
            ['出厂采购与物流参数明细', '含税价/退税额/净采购USD/单品inch与lb/FBA尺寸分段与计费重/外箱CBM/泡比/RT/批体积', '每项尺寸与重量转换100%可回算'],
            ['三链路全成本分项对比', '12SKU×3链路=36行，逐行拆解11项成本构成+前置全成本+退货损耗+全成本+净毛利', '明确呈现HMF海空差异/LCL吨重计费/体积重暴涨'],
            ['体积重陷阱与包装优化测算', '抛货3SKU体积重陷阱剖析 + 3个包装优化候选改造前后FBA分段/泡比/全成本/降本对比', '验证0.75in/8.0in/3.0lb三类临界阈值'],
            ['Q4批量降本与通道切换汇总', '按Q4计划补货量汇总原计划总成本、通道切换净变动、包装优化降本与合计降本', '区分成本降本类与时效保供加价类'],
            ['判例与口径说明', '6类关键业务判例总结 + CST-01~10数据血缘', '防呆纠偏与口径统一'],
        ],
        [26, 56, 36]
    )
    wb.save(os.path.join(ATT, '附件05_跨境商品全成本核算与头程比选口径.xlsx'))


# ============================================================
# 交付物：多sheet可审计台账
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 全链路比选总览
    s1 = []
    for x in RES:
        r = x['raw']
        rec = x['rec_route']
        rec_bd = x['routes'][rec]
        opt_cost = round(x['opt']['breakdown']['total_cost_usd'], 2) if x['opt'] else '—'
        opt_gm = f"{x['opt']['breakdown']['net_margin']*100:.1f}%" if x['opt'] else '—'
        s1.append([
            r['sku'], r['name'], r['group'], r['attr'],
            round(x['bubble'], 2), round(x['density'], 1), r['dos'], round(x['batch_cbm'], 2),
            r['orig_route'], rec,
            round(x['orig_cost'], 2), round(x['rec_cost'], 2),
            round(x['routes']['FCL整柜']['total_cost_usd'], 2),
            round(x['routes']['LCL拼箱']['total_cost_usd'], 2),
            round(x['routes']['空派专线']['total_cost_usd'], 2),
            round(r['price'], 2), round(rec_bd['net_profit_usd'], 2), f"{rec_bd['net_margin']*100:.1f}%",
            round(x['route_save_batch'], 2), opt_cost, opt_gm, round(x['total_save_batch'], 2),
            '；'.join(x['flags']) if x['flags'] else '常规标准品'
        ])
    write_table(
        wb, '全链路比选总览',
        f'棉朵BloomBaby美国FBA 12SKU多链路全成本核算与头程比选总览（{ANCHOR_DATE}，汇率7.10）',
        ['SKU编码', '商品名称', '货性分类', '货品属性', '泡比', '箱密度(kg/CBM)', 'DOS(天)', '批体积(CBM)',
         '原计划通道', '推荐最优通道', '原计划全成本($)', '推荐全成本($)', 'FCL全成本($)', 'LCL全成本($)', '空派全成本($)',
         '现行售价($)', '推荐净毛利($)', '推荐净毛利率', '通道切换降本($)', '优化后全成本($)', '优化后净毛利率',
         '批量总降本($)', '关键标记'],
        s1, [10, 18, 9, 10, 8, 13, 9, 11, 11, 12, 13, 13, 12, 12, 12, 11, 12, 12, 14, 13, 13, 14, 34]
    )

    # Sheet 2: 出厂采购与物流参数明细
    s2 = []
    for x in RES:
        r = x['raw']
        f = x['fba']
        s2.append([
            r['sku'], r['name'], round(r['ex_cny'], 2), f"{r['rebate']*100:.0f}%",
            round(x['rebate_cny'], 2), round(x['net_cny'], 2), round(x['net_usd'], 2),
            f"{r['ul']}×{r['uw']}×{r['uh']}",
            f"{f['dims_in'][0]:.2f}×{f['dims_in'][1]:.2f}×{f['dims_in'][2]:.2f}",
            round(r['uwt'], 3), round(f['wt_lb'], 2), round(f['dim_lb'], 2),
            f['tier'], round(f['bill_lb'], 2), round(f['cu_ft'], 4),
            f"{r['cl']}×{r['cw']}×{r['ch']}", r['pcs'], round(r['cgross'], 2),
            round(x['u_cbm'], 5), round(x['u_kg'], 3), round(x['u_vol'], 3),
            round(x['bubble'], 2), round(x['density'], 1), round(x['lcl_rt'], 5),
            round(x['air_bill_kg'], 3), round(x['batch_cbm'], 2)
        ])
    write_table(
        wb, '出厂采购与物流参数明细',
        '出厂净采购折算（13%/9%退税）与包装/尺寸分段/头程计费参数复算底稿',
        ['SKU编码', '商品名称', '含税采购(CNY)', '退税率', '退税额(CNY)', '净采购(CNY)', '净采购(USD)',
         '单品cm', '单品inch(L×W×H)', '单品实重(kg)', '单品实重(lb)', 'FBA体积重(lb)',
         'FBA尺寸分段', 'FBA计费重(lb)', '单品cu_ft', '外箱cm', '装箱数', '箱毛重(kg)',
         '单件CBM', '单件实重(kg)', '单件空派体积重(kg)', '泡比', '箱密度(kg/CBM)', 'LCL计费RT',
         '空派计费重(kg)', 'Q4批体积(CBM)'],
        s2, [10, 18, 12, 8, 11, 11, 11, 16, 18, 11, 11, 11, 14, 11, 10, 16, 8, 10, 11, 11, 14, 8, 13, 11, 12, 12]
    )

    # Sheet 3: 三链路全成本分项对比
    s3 = []
    for x in RES:
        r = x['raw']
        for rt in ['FCL整柜', 'LCL拼箱', '空派专线']:
            b = x['routes'][rt]
            mark = '★推荐' if rt == x['rec_route'] else ('原计划' if rt == r['orig_route'] else '')
            s3.append([
                r['sku'], r['name'], rt, mark,
                round(b['net_usd'], 2), round(b['dom_usd'], 2), round(b['freight_usd'], 2),
                round(b['duty_usd'], 2), round(b['mpf_usd'], 4), round(b['hmf_usd'], 4),
                round(b['ins_usd'], 4), round(b['fba_place_usd'], 2), round(b['fba_ff_usd'], 2),
                round(b['fba_storage_usd'], 2), round(b['pre_loss_usd'], 2), round(b['loss_usd'], 2),
                round(b['total_cost_usd'], 2), round(r['price'], 2), round(b['comm_usd'], 2),
                round(b['net_rev_usd'], 2), round(b['net_profit_usd'], 2), f"{b['net_margin']*100:.1f}%"
            ])
    write_table(
        wb, '三链路全成本分项对比',
        '12SKU × 三条头程链路全成本分项明细（36行可审计底稿，单位：USD/件）',
        ['SKU编码', '商品名称', '头程链路', '通道标记', '净采购($)', '国内集港报关($)', '干线头程运费($)',
         '进口关税($)', 'MPF($)', 'HMF($)', '货运保险($)', 'FBA入库配置($)', 'FBA尾程配送($)',
         'FBA_Q4仓储($)', '前置全成本($)', '退货损耗($)', '单件全成本($)', '现行售价($)', '平台佣金($)',
         '平台净收入($)', '单件净毛利($)', '净毛利率'],
        s3, [10, 18, 10, 10, 10, 13, 13, 10, 9, 9, 9, 13, 13, 12, 12, 10, 12, 10, 10, 11, 11, 10]
    )

    # Sheet 4: 体积重陷阱与包装优化测算
    s4 = []
    for x in RES:
        r = x['raw']
        if x['bubble'] > BUBBLE_TRAP_LIMIT or x['opt']:
            f = x['fba']
            air = x['routes']['空派专线']
            sea_best = x['routes'][x['rec_route']]
            if x['opt']:
                o = x['opt']
                obd = o['breakdown']
                of = o['ofba']
                s4.append([
                    r['sku'], r['name'], r['group'], round(x['bubble'], 2),
                    round(sea_best['freight_usd'], 2), round(air['freight_usd'], 2),
                    round(air['total_cost_usd'], 2), f"{air['net_margin']*100:.1f}%",
                    r['opt_mode'], f"{f['tier']} → {of['tier']}",
                    f"{f['bill_lb']:.2f}lb → {of['bill_lb']:.2f}lb",
                    f"{x['bubble']:.2f} → {o['obubble']:.2f}",
                    round(r['opkg'], 2), round(x['rec_cost'], 2), round(obd['total_cost_usd'], 2),
                    f"{sea_best['net_margin']*100:.1f}% → {obd['net_margin']*100:.1f}%",
                    round(o['opt_save_unit'], 2), r['plan_qty'], round(o['opt_save_batch'], 2)
                ])
    # 追加全12SKU空派陷阱对比附表到同一sheet下方（留空一行）
    write_table(
        wb, '体积重陷阱与包装优化测算',
        '抛货体积重陷阱（泡比>2.5）剖析与包装优化临界降档前后对比',
        ['SKU编码', '商品名称', '货性分类', '原泡比', '推荐海运干线($)', '空派干线($)',
         '空派单件全成本($)', '空派净毛利率', '包装优化方案', 'FBA尺寸分段变化',
         'FBA计费重变化', '泡比变化', '包材增量($)', '优化前推荐全成本($)', '优化后推荐全成本($)',
         '净毛利率变化', '包装降本($/件)', 'Q4补货量', '包装批量降本($)'],
        s4, [10, 16, 9, 8, 13, 11, 14, 11, 32, 26, 18, 13, 10, 15, 15, 16, 13, 10, 14]
    )
    ws4 = wb['体积重陷阱与包装优化测算']
    ws4.append([])
    ws4.append(['附：全12SKU泡比、密度、LCL计费基准与空派/推荐链路价差对照表'])
    ws4.append(['SKU编码', '商品名称', '货性分类', '泡比', '箱密度(kg/CBM)', 'LCL计费基准',
                '推荐通道', '推荐全成本($)', '空派全成本($)', '空派-推荐价差($)', '空派净毛利率', '陷阱/特征判定'])
    for x in RES:
        r = x['raw']
        rec = x['rec_route']
        air = x['routes']['空派专线']
        lcl_basis = '毛重吨(重货)' if (x['u_kg'] / 1000.0) > x['u_cbm'] else '体积CBM'
        judge = ('体积重陷阱(泡比>2.5，空派巨亏)' if x['bubble'] > BUBBLE_TRAP_LIMIT
                 else ('重货LCL吨重计费' if x['density'] > 1000
                       else ('低泡比可应急空派' if x['rec_route'] == '空派专线' else '标准密度适合海运')))
        ws4.append([
            r['sku'], r['name'], r['group'], round(x['bubble'], 2), round(x['density'], 1), lcl_basis,
            rec, round(x['rec_cost'], 2), round(air['total_cost_usd'], 2),
            round(air['total_cost_usd'] - x['rec_cost'], 2), f"{air['net_margin']*100:.1f}%", judge
        ])
    wrap_all(ws4, min_row=2)

    # Sheet 5: Q4批量降本与通道切换汇总
    s5 = []
    tot_orig_batch = 0.0
    tot_rec_batch = 0.0
    tot_route_save = 0.0
    tot_opt_save = 0.0
    tot_all_save = 0.0
    for x in RES:
        r = x['raw']
        ob = x['orig_cost'] * r['plan_qty']
        rb = x['rec_cost'] * r['plan_qty']
        rs = x['route_save_batch']
        osv = x['opt']['opt_save_batch'] if x['opt'] else 0.0
        ts = x['total_save_batch']
        tot_orig_batch += ob
        tot_rec_batch += rb
        tot_route_save += rs
        tot_opt_save += osv
        tot_all_save += ts
        cls = ('通道不变（保持最优）' if r['orig_route'] == x['rec_route']
               else ('通道降本切换' if rs > 0 else '提速防断货加价切换'))
        s5.append([
            r['sku'], r['name'], r['plan_qty'], r['orig_route'], x['rec_route'], cls,
            round(ob, 2), round(rb, 2), round(rs, 2), round(osv, 2), round(ts, 2), x['rec_reason']
        ])
    s5.append([
        '合计', '12个核心SKU汇总', sum(x['raw']['plan_qty'] for x in RES), '—', '7 FCL / 3 LCL / 2 空派', '—',
        round(tot_orig_batch, 2), round(tot_rec_batch, 2), round(tot_route_save, 2),
        round(tot_opt_save, 2), round(tot_all_save, 2),
        f"通道净降本${tot_route_save:,.2f} + 包装优化降本${tot_opt_save:,.2f} = 总降本${tot_all_save:,.2f}"
    ])
    write_table(
        wb, 'Q4批量降本与通道切换汇总',
        'Q4计划补货量通道切换净成本变动与包装优化批量降本汇总（USD）',
        ['SKU编码', '商品名称', 'Q4计划补货量', '原计划通道', '推荐最优通道', '切换性质',
         '原计划批量全成本($)', '推荐通道批量全成本($)', '通道切换降本($)', '包装优化额外降本($)',
         '全链路总降本($)', '推荐依据'],
        s5, [10, 18, 12, 12, 16, 18, 16, 16, 14, 15, 14, 48]
    )

    # Sheet 6: 判例与口径说明
    bs4p = next(x for x in RES if x['raw']['sku'] == 'BS-4P')
    sw01 = next(x for x in RES if x['raw']['sku'] == 'SW-01')
    tk100 = next(x for x in RES if x['raw']['sku'] == 'TK-100')
    fw = next(x for x in RES if x['raw']['sku'] == 'FW-80X6')
    bs300 = next(x for x in RES if x['raw']['sku'] == 'BS-300')
    cm50 = next(x for x in RES if x['raw']['sku'] == 'CM-50')
    bf150 = next(x for x in RES if x['raw']['sku'] == 'BF-150')
    s6 = [
        ['判例1：13% vs 9%出口退税差',
         f"FW-80X6(含税¥46)与NB-DB01(含税¥22.8)适用9%退税，净采购折算为含税×(1-0.09/1.13)÷7.10，分别得${fw['net_usd']:.2f}与${next(x for x in RES if x['raw']['sku']=='NB-DB01')['net_usd']:.2f}；其余10SKU适用13%退税等效÷1.13÷7.10。若错按含税×(1-退税率)将系统性低估采购成本。"],
        ['判例2：海运HMF vs 空派豁免及保险差',
         '美国CBP对FCL/LCL海运征收0.125%港务费(HMF)，空派专线豁免HMF(0%)；同时海运保险率0.35%、空派0.20%，MPF 0.3464%三链路均征。'],
        ['判例3：重货LCL吨重计费与密度边界',
         f"BS-300密度{bs300['density']:.1f}kg/CBM、CM-50密度{cm50['density']:.1f}kg/CBM均>1000，在LCL拼箱下计费RT自动取毛重吨而非CBM；相反FW-80X6(516.2kg/CBM)与BS-300在空派下泡比仅0.32/0.16<1.0，按实重计费。"],
        ['判例4：抛货泡比>2.5体积重陷阱',
         f"BS-4P(泡比{bs4p['bubble']:.2f})、SW-01(泡比{sw01['bubble']:.2f})、TK-100(泡比{tk100['bubble']:.2f})空派分别触发体积重暴涨，单件全成本达${bs4p['routes']['空派专线']['total_cost_usd']:.2f}/${sw01['routes']['空派专线']['total_cost_usd']:.2f}/${tk100['routes']['空派专线']['total_cost_usd']:.2f}，净毛利率跌至-86.2%/-3.8%/-59.1%；切回FCL或LCL(TK-100)立省巨额运费。"],
        ['判例5：跨尺寸分段与体积重临界包装降档',
         f"①BS-4P厚21.3cm(8.39in)仅超8.0in阈值0.39in落入Large Bulky，抽真空压至10.5cm(4.13in)直降Large Standard，FCL单件降本${bs4p['opt']['opt_save_unit']:.2f}、净毛利率由-0.9%升至24.7%；②SW-01抽真空平折至1.75cm(0.69in≤0.75in且14.82oz≤16oz)直降Small Standard，FCL单件降本${sw01['opt']['opt_save_unit']:.2f}、毛利率升至38.2%；③TK-100改紧凑盒+装箱数翻倍(8→16)，FBA计费重由6.67lb跨过3.0lb降至2.90lb，LCL单件降本${tk100['opt']['opt_save_unit']:.2f}。"],
        ['判例6：低泡比紧急空派保供',
         f"BF-150(DOS=14天,泡比{bf150['bubble']:.2f})与CM-50(DOS=15天,泡比{cm50['bubble']:.2f})黑五断货预警，改走9天空派虽较海运增加+${bf150['routes']['空派专线']['total_cost_usd']-bf150['routes']['FCL整柜']['total_cost_usd']:.2f}/+${cm50['routes']['空派专线']['total_cost_usd']-cm50['routes']['LCL拼箱']['total_cost_usd']:.2f}物流费，仍稳守{bf150['routes']['空派专线']['net_margin']*100:.1f}%与{cm50['routes']['空派专线']['net_margin']*100:.1f}%健康净毛利率。"],
        ['口径说明：精度与数据血缘',
         '中间演算全程保留完整浮点精度，表格单价展示保留2位小数（MPF/HMF/保险及CBM/RT展示保留4–5位小数），分项展示之和与全成本合计可能存在±$0.01~$0.02尾差；全部输入源自附件01–04，规则源自附件05。'],
    ]
    write_table(
        wb, '判例与口径说明',
        '关键异常判例解析与全成本数据血缘口径',
        ['判例/口径项', '详细结论与数值依据'],
        s6, [28, 108]
    )

    wb.save(os.path.join(DEL, 'Amazon_US_FBA多链路全成本核算与头程比选台账.xlsx'))


def build_stats():
    route_counts = {'FCL整柜': 0, 'LCL拼箱': 0, '空派专线': 0}
    for x in RES:
        route_counts[x['rec_route']] += 1

    tot_orig_batch = sum(x['orig_cost'] * x['raw']['plan_qty'] for x in RES)
    tot_rec_batch = sum(x['rec_cost'] * x['raw']['plan_qty'] for x in RES)
    tot_route_save = tot_orig_batch - tot_rec_batch
    tot_opt_save = sum(x['opt']['opt_save_batch'] for x in RES if x['opt'])
    tot_all_save = tot_route_save + tot_opt_save
    cost_saving_switches = sum(x['route_save_batch'] for x in RES if x['route_save_batch'] > 0)
    speedup_extra_cost = sum(-x['route_save_batch'] for x in RES if x['route_save_batch'] < 0)

    sku_stats = {}
    for x in RES:
        r = x['raw']
        rec = x['rec_route']
        sku_stats[r['sku']] = dict(
            name=r['name'],
            group=r['group'],
            attr=r['attr'],
            rebate_rate=r['rebate'],
            tariff_rate=round(x['tariff_rate'], 4),
            net_cny=round(x['net_cny'], 2),
            net_usd=round(x['net_usd'], 2),
            u_cbm=round(x['u_cbm'], 5),
            u_kg=round(x['u_kg'], 3),
            u_vol=round(x['u_vol'], 3),
            bubble=round(x['bubble'], 2),
            density=round(x['density'], 1),
            lcl_rt=round(x['lcl_rt'], 5),
            air_bill_kg=round(x['air_bill_kg'], 3),
            batch_cbm=round(x['batch_cbm'], 2),
            fba_tier=x['fba']['tier'],
            fba_bill_lb=round(x['fba']['bill_lb'], 2),
            fba_place=round(x['fba']['place'], 2),
            fba_ff=round(x['fba']['ff'], 2),
            fba_storage=round(x['routes'][rec]['fba_storage_usd'], 2),
            orig_route=r['orig_route'],
            rec_route=rec,
            dos=r['dos'],
            plan_qty=r['plan_qty'],
            price=r['price'],
            routes={
                rt: dict(
                    dom=round(b['dom_usd'], 2),
                    freight=round(b['freight_usd'], 2),
                    duty=round(b['duty_usd'], 2),
                    mpf=round(b['mpf_usd'], 4),
                    hmf=round(b['hmf_usd'], 4),
                    ins=round(b['ins_usd'], 4),
                    pre_loss=round(b['pre_loss_usd'], 2),
                    loss=round(b['loss_usd'], 2),
                    total_cost=round(b['total_cost_usd'], 2),
                    net_profit=round(b['net_profit_usd'], 2),
                    net_margin_pct=round(b['net_margin'] * 100, 1),
                ) for rt, b in x['routes'].items()
            },
            orig_cost=round(x['orig_cost'], 2),
            rec_cost=round(x['rec_cost'], 2),
            route_save_unit=round(x['route_save_unit'], 2),
            route_save_batch=round(x['route_save_batch'], 2),
            opt=dict(
                opt_tier=x['opt']['ofba']['tier'],
                opt_bill_lb=round(x['opt']['ofba']['bill_lb'], 2),
                opt_bubble=round(x['opt']['obubble'], 2),
                opt_batch_cbm=round(x['opt']['obatch_cbm'], 2),
                opt_place=round(x['opt']['ofba']['place'], 2),
                opt_ff=round(x['opt']['ofba']['ff'], 2),
                opt_storage=round(x['opt']['breakdown']['fba_storage_usd'], 2),
                opt_total_cost=round(x['opt']['breakdown']['total_cost_usd'], 2),
                opt_net_profit=round(x['opt']['breakdown']['net_profit_usd'], 2),
                opt_net_margin_pct=round(x['opt']['breakdown']['net_margin'] * 100, 1),
                opt_save_unit=round(x['opt']['opt_save_unit'], 2),
                opt_save_batch=round(x['opt']['opt_save_batch'], 2),
            ) if x['opt'] else None,
            total_save_batch=round(x['total_save_batch'], 2),
        )

    return dict(
        tid=TID,
        anchor_date=ANCHOR_DATE,
        fx_usd_cny=FX_USD_CNY,
        sku_count=len(RES),
        total_plan_qty=sum(x['raw']['plan_qty'] for x in RES),
        route_counts=route_counts,
        bubble_trap_skus=[x['raw']['sku'] for x in RES if x['bubble'] > BUBBLE_TRAP_LIMIT],
        heavy_ton_lcl_skus=[x['raw']['sku'] for x in RES if (x['u_kg'] / 1000.0) > x['u_cbm']],
        rebate_9pct_skus=[x['raw']['sku'] for x in RES if x['raw']['rebate'] < 0.13],
        urgent_dos_skus=[x['raw']['sku'] for x in RES if x['raw']['dos'] < DOS_LCL_MIN],
        opt_skus=[x['raw']['sku'] for x in RES if x['opt']],
        batch_summary=dict(
            orig_total_usd=round(tot_orig_batch, 2),
            rec_total_usd=round(tot_rec_batch, 2),
            route_switch_net_save_usd=round(tot_route_save, 2),
            cost_saving_switches_usd=round(cost_saving_switches, 2),
            speedup_extra_cost_usd=round(speedup_extra_cost, 2),
            opt_extra_save_usd=round(tot_opt_save, 2),
            grand_total_save_usd=round(tot_all_save, 2),
            post_opt_rec_total_usd=round(tot_rec_batch - tot_opt_save, 2),
        ),
        skus=sku_stats,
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
    print('route_counts=', stats['route_counts'])
    print('batch_summary=', json.dumps(stats['batch_summary'], ensure_ascii=False))
    for k, v in stats['skus'].items():
        print(f"{k:7s} net=${v['net_usd']:5.2f} bub={v['bubble']:4.2f} dens={v['density']:6.1f} "
              f"tier={v['fba_tier']:14s} rec={v['rec_route']:5s} "
              f"FCL={v['routes']['FCL整柜']['total_cost']:6.2f}({v['routes']['FCL整柜']['net_margin_pct']:5.1f}%) "
              f"LCL={v['routes']['LCL拼箱']['total_cost']:6.2f}({v['routes']['LCL拼箱']['net_margin_pct']:5.1f}%) "
              f"AIR={v['routes']['空派专线']['total_cost']:6.2f}({v['routes']['空派专线']['net_margin_pct']:5.1f}%)"
              + (f" -> OPT={v['opt']['opt_total_cost']:5.2f}({v['opt']['opt_net_margin_pct']:4.1f}%)" if v['opt'] else ""))


if __name__ == '__main__':
    main()
