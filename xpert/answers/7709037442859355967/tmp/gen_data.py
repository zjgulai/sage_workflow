#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037442859355967 测算跨境税费影响（P2 meta_hit=false）
# 场景：棉朵BloomBaby 美国站关税阶梯与 301/对等加征 + 州销售税代扣边界测算
# 时间锚点：2025-11-05（黑五前美国站税负重算与通道/定价决策窗口），纯 USD 口径（CNY参考汇率 7.10）
# 产出：attachments/ 5份 xlsx + deliverables/ 1份多sheet台账 xlsx + tmp/stats.json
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

TID = '7709037442859355967'
ANCHOR_DATE = '2025-11-05'
FX_USD_CNY = 7.10

# ============================================================
# 全局政策参数（全部显式固化于附件02/03/04/05）
# ============================================================
MPF_RATE = 0.003464         # Merchandise Processing Fee: 0.3464%
MPF_MIN = 32.71             # 单票整柜报关最低 MPF ($)
MPF_MAX = 634.62            # 单票整柜报关最高 MPF ($)
HMF_RATE = 0.00125          # Harbor Maintenance Fee: 0.125% (仅海运整柜适用)

EXPRESS_PARCEL_MPF = 2.62   # Shopify 商业专线 DDP 小包固定清关费 ($/票)
POSTAL_AD_VALOREM = 0.54    # Shopify 邮政小包新政从价惩罚税率 54%
POSTAL_SPECIFIC_MIN = 25.00 # Shopify 邮政小包新政单包裹从量保底税 ($25/包裹)
POSTAL_CRITICAL_VALUE = POSTAL_SPECIFIC_MIN / POSTAL_AD_VALOREM  # $46.296 -> $46.30

SHOPIFY_PAY_RATE = 0.029    # Shopify Payments 费率 2.9%
SHOPIFY_PAY_FIXED = 0.30    # Shopify Payments 单笔固定费 $0.30
AIR_BASE_FEE = 3.50         # 中国直邮空运小包基础操作费 ($)
AIR_PER_KG = 6.00           # 中国直邮空运小包重量运费 ($/kg)
MCF_SURCHARGE = 0.80        # 美仓/MCF本地派送相对FBA尾程加价 ($/件)

# ============================================================
# 原始输入1：3 票 Amazon US FBA 海运整柜报关批次（附件03）
# ============================================================
ENTRIES = [
    dict(entry_id='Entry-A', port='LA/LB美西港', container='轻量高频拼柜',
         export_fee_total=180.00, note='小货值拼柜触发MPF单票下限$32.71'),
    dict(entry_id='Entry-B', port='Oakland奥克兰港', container='标准混装40HQ整柜',
         export_fee_total=2560.00, note='中等货值处于MPF 0.3464%线性区间'),
    dict(entry_id='Entry-C', port='Savannah美东港', container='高货值大件专柜40HQ×2',
         export_fee_total=2200.00, note='高货值大件触发MPF单票上限$634.62'),
]

# ============================================================
# 原始输入2：12 个棉朵BloomBaby 美国站核心 SKU（附件01/02/03）
# ============================================================
SKUS = [
    dict(sku='NB-DB01', name='纸尿裤日用NB', cat1='消耗品', cat2='纸尿裤',
         cost_usd=3.20, retail_usd=9.90, wt_kg=0.90, fba_freight=0.60, fba_fulfill=2.80,
         ref_fee=0.08, m_min=0.12, entry='Entry-B', qty=4000, is_diaper=True,
         hts='9619.00.15', hts_desc='婴儿纸尿裤及尿布垫(木浆/吸水材料)',
         mfn_rate=0.000, s301_list='List 4A', s301_rate=0.075,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='FW-80', name='婴儿湿巾80抽', cat1='消耗品', cat2='湿巾',
         cost_usd=1.10, retail_usd=4.90, wt_kg=0.35, fba_freight=0.30, fba_fulfill=2.25,
         ref_fee=0.08, m_min=0.14, entry='Entry-A', qty=1000, is_diaper=False,
         hts='3401.19.00', hts_desc='浸渍清洁剂无纺布湿巾',
         mfn_rate=0.000, s301_list='List 3', s301_rate=0.250,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='BF-150', name='防胀气奶瓶150ml', cat1='喂养', cat2='奶瓶',
         cost_usd=2.40, retail_usd=8.90, wt_kg=0.25, fba_freight=0.30, fba_fulfill=2.65,
         ref_fee=0.08, m_min=0.20, entry='Entry-A', qty=1200, is_diaper=False,
         hts='3924.10.40', hts_desc='塑料制婴幼儿喂养器具',
         mfn_rate=0.034, s301_list='List 4A', s301_rate=0.075,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='SC-250', name='吸管杯250ml', cat1='喂养', cat2='学饮杯',
         cost_usd=3.20, retail_usd=12.90, wt_kg=0.30, fba_freight=0.40, fba_fulfill=3.35,
         ref_fee=0.15, m_min=0.20, entry='Entry-A', qty=400, is_diaper=False,
         hts='3924.10.40', hts_desc='塑料制儿童饮水杯具',
         mfn_rate=0.034, s301_list='List 4A', s301_rate=0.075,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='FM-02', name='辅食料理机', cat1='喂养', cat2='辅食电器',
         cost_usd=24.00, retail_usd=69.00, wt_kg=1.40, fba_freight=3.50, fba_fulfill=5.95,
         ref_fee=0.15, m_min=0.22, entry='Entry-C', qty=1600, is_diaper=False,
         hts='8509.40.00', hts_desc='家用食品研磨与搅拌电动器具',
         mfn_rate=0.042, s301_list='List 3', s301_rate=0.250,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='BB-1000', name='轻便婴儿车', cat1='出行', cat2='婴儿车',
         cost_usd=86.00, retail_usd=199.00, wt_kg=9.80, fba_freight=14.00, fba_fulfill=21.50,
         ref_fee=0.15, m_min=0.18, entry='Entry-C', qty=1200, is_diaper=False,
         hts='8715.00.00', hts_desc='婴儿手推车及其零件',
         mfn_rate=0.044, s301_list='List 4A', s301_rate=0.075,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='CS-200', name='提篮式安全座椅', cat1='出行', cat2='安全座椅',
         cost_usd=58.00, retail_usd=139.00, wt_kg=5.20, fba_freight=9.00, fba_fulfill=16.50,
         ref_fee=0.15, m_min=0.18, entry='Entry-C', qty=1600, is_diaper=False,
         hts='9401.80.60', hts_desc='儿童汽车安全座椅(安全必需品豁免)',
         mfn_rate=0.000, s301_list='301豁免', s301_rate=0.000,
         recip_tier='A档-安全豁免', recip_rate=0.000),
    dict(sku='BS-4P', name='婴儿床品4件套', cat1='家居', cat2='床品',
         cost_usd=11.00, retail_usd=39.90, wt_kg=1.10, fba_freight=2.20, fba_fulfill=5.45,
         ref_fee=0.15, m_min=0.22, entry='Entry-B', qty=2000, is_diaper=False,
         hts='6302.21.90', hts_desc='棉制印花婴儿床上用织物套件',
         mfn_rate=0.114, s301_list='List 3', s301_rate=0.250,
         recip_tier='C档-纺织高敏', recip_rate=0.250),
    dict(sku='SW-01', name='防惊跳睡袋', cat1='家居', cat2='睡袋',
         cost_usd=7.80, retail_usd=27.90, wt_kg=0.50, fba_freight=1.10, fba_fulfill=4.25,
         ref_fee=0.17, m_min=0.22, entry='Entry-B', qty=2200, is_diaper=False,
         hts='6209.20.50', hts_desc='棉制婴幼儿机织睡袋/连体服饰',
         mfn_rate=0.149, s301_list='List 3', s301_rate=0.250,
         recip_tier='C档-纺织高敏', recip_rate=0.250),
    dict(sku='TK-100', name='早教积木100pcs', cat1='玩具', cat2='益智玩具',
         cost_usd=6.50, retail_usd=24.90, wt_kg=0.80, fba_freight=1.20, fba_fulfill=4.65,
         ref_fee=0.15, m_min=0.20, entry='Entry-B', qty=2000, is_diaper=False,
         hts='9503.00.00', hts_desc='婴幼儿益智积木玩具(基准期301豁免)',
         mfn_rate=0.000, s301_list='301基准豁免', s301_rate=0.000,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='SW-60', name='婴儿感统球60cm', cat1='玩具', cat2='感统玩具',
         cost_usd=4.80, retail_usd=19.90, wt_kg=0.60, fba_freight=0.90, fba_fulfill=4.20,
         ref_fee=0.15, m_min=0.20, entry='Entry-B', qty=2600, is_diaper=False,
         hts='9503.00.00', hts_desc='婴幼儿感统训练球类玩具(基准期301豁免)',
         mfn_rate=0.000, s301_list='301基准豁免', s301_rate=0.000,
         recip_tier='B档-通用对等', recip_rate=0.200),
    dict(sku='CM-50', name='护臀膏50ml', cat1='洗护', cat2='护肤',
         cost_usd=1.60, retail_usd=7.90, wt_kg=0.15, fba_freight=0.30, fba_fulfill=2.45,
         ref_fee=0.08, m_min=0.22, entry='Entry-A', qty=1000, is_diaper=False,
         hts='3304.99.50', hts_desc='婴幼儿皮肤护理软膏制剂',
         mfn_rate=0.000, s301_list='List 3', s301_rate=0.250,
         recip_tier='B档-通用对等', recip_rate=0.200),
]

SKU_IDS = [s['sku'] for s in SKUS]

# ============================================================
# 原始输入3：10 个代表州销售税与 Shopify Nexus 实绩（附件04）
# ============================================================
STATES = [
    dict(st='TX', name='得克萨斯州', gen_rate=0.0820, diaper_exempt=True,
         rule_type='SALES_ONLY', thr_sales=500000, thr_orders=None,
         shopify_sales12=542000, shopify_orders12=7600, order_share=0.16,
         note='超$500k触发Nexus；育儿必需品纸尿裤免税'),
    dict(st='CA', name='加利福尼亚州', gen_rate=0.0875, diaper_exempt=False,
         rule_type='SALES_ONLY', thr_sales=500000, thr_orders=None,
         shopify_sales12=312000, shopify_orders12=4500, order_share=0.14,
         note='虽达4500单但CA仅看$500k门槛，未触发Nexus'),
    dict(st='NY', name='纽约州', gen_rate=0.0850, diaper_exempt=False,
         rule_type='SALES_AND_ORDERS', thr_sales=500000, thr_orders=100,
         shopify_sales12=240000, shopify_orders12=3400, order_share=0.12,
         note='须同时满足$500k且100单，因销售额未达标故未触发'),
    dict(st='FL', name='佛罗里达州', gen_rate=0.0700, diaper_exempt=True,
         rule_type='SALES_ONLY', thr_sales=100000, thr_orders=None,
         shopify_sales12=168000, shopify_orders12=2400, order_share=0.11,
         note='超$100k触发Nexus；婴儿纸尿裤永久免销售税'),
    dict(st='WA', name='华盛顿州', gen_rate=0.0925, diaper_exempt=False,
         rule_type='SALES_ONLY', thr_sales=100000, thr_orders=None,
         shopify_sales12=135000, shopify_orders12=1850, order_share=0.09,
         note='超$100k触发Nexus；全品类一般应税'),
    dict(st='PA', name='宾夕法尼亚州', gen_rate=0.0600, diaper_exempt=True,
         rule_type='SALES_ONLY', thr_sales=100000, thr_orders=None,
         shopify_sales12=112000, shopify_orders12=1560, order_share=0.09,
         note='超$100k触发Nexus；婴儿纸尿裤免销售税'),
    dict(st='IL', name='伊利诺伊州', gen_rate=0.0885, diaper_exempt=False,
         rule_type='SALES_OR_ORDERS', thr_sales=100000, thr_orders=200,
         shopify_sales12=92000, shopify_orders12=1290, order_share=0.08,
         note='销售额<$100k但订单1290单≥200单，靠单数触发Nexus'),
    dict(st='NJ', name='新泽西州', gen_rate=0.06625, diaper_exempt=True,
         rule_type='SALES_OR_ORDERS', thr_sales=100000, thr_orders=200,
         shopify_sales12=84000, shopify_orders12=1180, order_share=0.08,
         note='销售额<$100k但订单1180单≥200单触发Nexus；纸尿裤免税'),
    dict(st='GA', name='佐治亚州', gen_rate=0.0740, diaper_exempt=False,
         rule_type='SALES_OR_ORDERS', thr_sales=100000, thr_orders=200,
         shopify_sales12=48000, shopify_orders12=185, order_share=0.07,
         note='销售额$48k与订单185单均未达标，距离200单仅差15单(观察州)'),
    dict(st='OR', name='俄勒冈州', gen_rate=0.0000, diaper_exempt=True,
         rule_type='NO_SALES_TAX', thr_sales=0, thr_orders=None,
         shopify_sales12=67000, shopify_orders12=935, order_share=0.06,
         note='全美免销售税州(0.00%)，无Nexus代扣义务'),
]


# ============================================================
# 核心复算引擎：由原始输入逐行推算全部派生指标
# ============================================================
def compute_all():
    # 1. 计算 3 个 FBA 报关批次的总件数、单件集港分摊、FOB 总值、实际 MPF/HMF
    entry_map = {}
    for e in ENTRIES:
        eid = e['entry_id']
        items = [s for s in SKUS if s['entry'] == eid]
        tot_qty = sum(s['qty'] for s in items)
        export_alloc = e['export_fee_total'] / tot_qty
        tot_fob = sum((s['cost_usd'] + export_alloc) * s['qty'] for s in items)
        nom_mpf = tot_fob * MPF_RATE
        if nom_mpf < MPF_MIN:
            act_mpf = MPF_MIN
            mpf_status = f'触发下限${MPF_MIN:.2f}'
        elif nom_mpf > MPF_MAX:
            act_mpf = MPF_MAX
            mpf_status = f'触发上限${MPF_MAX:.2f}'
        else:
            act_mpf = round(nom_mpf, 2)
            mpf_status = '线性区间0.3464%'
        eff_mpf_rate = act_mpf / tot_fob
        act_hmf = tot_fob * HMF_RATE
        entry_map[eid] = dict(
            **e,
            sku_count=len(items),
            tot_qty=tot_qty,
            export_alloc=export_alloc,
            tot_fob=tot_fob,
            nom_mpf=nom_mpf,
            act_mpf=act_mpf,
            mpf_status=mpf_status,
            eff_mpf_rate=eff_mpf_rate,
            act_hmf=act_hmf,
        )

    # 2. 计算 10 州销售税与 Shopify Nexus 状态
    state_results = []
    for st in STATES:
        rt = st['rule_type']
        if rt == 'NO_SALES_TAX':
            trig = False
        elif rt == 'SALES_ONLY':
            trig = st['shopify_sales12'] >= st['thr_sales']
        elif rt == 'SALES_AND_ORDERS':
            trig = (st['shopify_sales12'] >= st['thr_sales']) and (st['shopify_orders12'] >= st['thr_orders'])
        elif rt == 'SALES_OR_ORDERS':
            trig = (st['shopify_sales12'] >= st['thr_sales']) or (st['shopify_orders12'] >= st['thr_orders'])
        else:
            raise ValueError(f'Unknown rule_type: {rt}')
        diaper_rate = 0.0 if st['diaper_exempt'] else st['gen_rate']
        state_results.append(dict(**st, nexus_triggered=trig, diaper_rate=diaper_rate))

    amz_gen_rate = sum(s['order_share'] * s['gen_rate'] for s in state_results)
    amz_dia_rate = sum(s['order_share'] * s['diaper_rate'] for s in state_results)
    trig_states = [s for s in state_results if s['nexus_triggered']]
    trig_order_share = sum(s['order_share'] for s in trig_states)
    shop_gen_rate = sum(s['order_share'] * s['gen_rate'] for s in trig_states)
    shop_dia_rate = sum(s['order_share'] * s['diaper_rate'] for s in trig_states)

    # 3. 逐 SKU 计算关税阶梯、FBA 整柜 vs Shopify 直邮、毛利侵蚀、提价上限与预警
    sku_results = []
    for s in SKUS:
        em = entry_map[s['entry']]
        fob = s['cost_usd'] + em['export_alloc']
        p = s['retail_usd']
        r_base = s['mfn_rate'] + s['s301_rate']
        r_new = s['mfn_rate'] + s['s301_rate'] + s['recip_rate']
        rate_delta = r_new - r_base

        # FBA 海运整柜单位税费
        duty_base = fob * r_base
        duty_new = fob * r_new
        mpf_unit = fob * em['eff_mpf_rate']
        hmf_unit = fob * HMF_RATE
        tax_base = duty_base + mpf_unit + hmf_unit
        tax_new = duty_new + mpf_unit + hmf_unit
        tax_delta = tax_new - tax_base

        # FBA 单件损益与毛利侵蚀
        fixed_base = fob + s['fba_freight'] + s['fba_fulfill'] + tax_base
        fixed_new = fob + s['fba_freight'] + s['fba_fulfill'] + tax_new
        gp_base = p * (1.0 - s['ref_fee']) - fixed_base
        gp_new = p * (1.0 - s['ref_fee']) - fixed_new
        gm_base = gp_base / p
        gm_new = gp_new / p
        erosion_pp = (gm_base - gm_new) * 100.0
        buffer_pp = (gm_new - s['m_min']) * 100.0

        # 吸收极限与必需提价幅度
        absorb_limit = max(0.0, gp_base - p * s['m_min'])
        absorb_gap = max(0.0, tax_delta - absorb_limit)
        p_floor = fixed_new / (1.0 - s['ref_fee'] - s['m_min'])
        p_keep_dollar = p + tax_delta / (1.0 - s['ref_fee'])
        p_keep_pct = fixed_new / (1.0 - s['ref_fee'] - gm_base)
        req_hike_pct = max(0.0, (p_floor - p) / p * 100.0)
        new_price_rec = max(p, p_floor)

        # Shopify 直邮通道税负（基准 $0 vs 新政商业专线 DDP vs 邮政从量保底）
        sh_ddp_duty = p * r_new
        sh_ddp_tax = sh_ddp_duty + EXPRESS_PARCEL_MPF
        sh_postal_tax = max(p * POSTAL_AD_VALOREM, POSTAL_SPECIFIC_MIN)
        sh_vs_fba_diff = sh_ddp_tax - tax_new
        sh_vs_fba_ratio = sh_ddp_tax / tax_new if tax_new > 0 else 0.0

        # Shopify 成本与 S1(直邮DDP) vs S2(美仓FCL/MCF) 利润对比
        air_freight = AIR_BASE_FEE + AIR_PER_KG * s['wt_kg']
        pay_fee = p * SHOPIFY_PAY_RATE + SHOPIFY_PAY_FIXED
        sh_s1_gp_base = p - (s['cost_usd'] + air_freight + pay_fee)  # 基准期 de minimis 免税
        sh_s1_gp_new = p - (s['cost_usd'] + air_freight + sh_ddp_tax + pay_fee)
        sh_s1_gm_new = sh_s1_gp_new / p

        mcf_fulfill = s['fba_fulfill'] + MCF_SURCHARGE
        sh_s2_gp = p - (fob + s['fba_freight'] + tax_new + mcf_fulfill + pay_fee)
        sh_s2_gm = sh_s2_gp / p

        # 州销售税边界指标
        amz_cons_rate = amz_dia_rate if s['is_diaper'] else amz_gen_rate
        shop_nexus_rate = shop_dia_rate if s['is_diaper'] else shop_gen_rate
        shop_nexus_risk_usd = p * shop_nexus_rate
        amz_cons_price_cur = p * (1.0 + amz_cons_rate)
        amz_cons_price_new = new_price_rec * (1.0 + amz_cons_rate)

        # 预警等级判定（TAX-08）
        if r_new >= 0.55 or gm_new < 0.10 or (s['m_min'] - gm_new) > 0.05 or req_hike_pct > 8.0:
            alert = '红色预警'
            action = '立即提价+复核高税链路/规格重构'
        elif gm_new < s['m_min'] or buffer_pp < 3.0:
            alert = '黄色预警'
            if req_hike_pct > 0:
                action = f'建议提价{req_hike_pct:.1f}%至${new_price_rec:.2f}并禁直邮'
            else:
                action = '暂不提价(内部吸收)但余量<3pp，严禁直邮并盯防促销让利'
        else:
            alert = '绿色安全'
            if r_new == 0:
                action = '全期零关税免提价，保持FBA主推(仅须计入MPF+HMF)'
            else:
                action = '毛利余量≥3pp可内部吸收，严控Shopify直邮切换至美仓FCL'

        # 批次总额（该 SKU 在所属报关批次的汇总金额）
        batch_duty_base = duty_base * s['qty']
        batch_duty_new = duty_new * s['qty']
        batch_mpf = mpf_unit * s['qty']
        batch_hmf = hmf_unit * s['qty']
        batch_tax_base = tax_base * s['qty']
        batch_tax_new = tax_new * s['qty']

        sku_results.append(dict(
            **s,
            cost_cny=round(s['cost_usd'] * FX_USD_CNY, 2),
            export_alloc=em['export_alloc'],
            fob=fob,
            r_base=r_base,
            r_new=r_new,
            rate_delta=rate_delta,
            duty_base=duty_base,
            duty_new=duty_new,
            mpf_unit=mpf_unit,
            hmf_unit=hmf_unit,
            tax_base=tax_base,
            tax_new=tax_new,
            tax_delta=tax_delta,
            fixed_base=fixed_base,
            fixed_new=fixed_new,
            gp_base=gp_base,
            gp_new=gp_new,
            gm_base=gm_base,
            gm_new=gm_new,
            erosion_pp=erosion_pp,
            buffer_pp=buffer_pp,
            absorb_limit=absorb_limit,
            absorb_gap=absorb_gap,
            p_floor=p_floor,
            p_keep_dollar=p_keep_dollar,
            p_keep_pct=p_keep_pct,
            req_hike_pct=req_hike_pct,
            new_price_rec=new_price_rec,
            sh_ddp_duty=sh_ddp_duty,
            sh_ddp_tax=sh_ddp_tax,
            sh_postal_tax=sh_postal_tax,
            sh_vs_fba_diff=sh_vs_fba_diff,
            sh_vs_fba_ratio=sh_vs_fba_ratio,
            air_freight=air_freight,
            pay_fee=pay_fee,
            sh_s1_gp_base=sh_s1_gp_base,
            sh_s1_gp_new=sh_s1_gp_new,
            sh_s1_gm_new=sh_s1_gm_new,
            mcf_fulfill=mcf_fulfill,
            sh_s2_gp=sh_s2_gp,
            sh_s2_gm=sh_s2_gm,
            amz_cons_rate=amz_cons_rate,
            shop_nexus_rate=shop_nexus_rate,
            shop_nexus_risk_usd=shop_nexus_risk_usd,
            amz_cons_price_cur=amz_cons_price_cur,
            amz_cons_price_new=amz_cons_price_new,
            alert=alert,
            action=action,
            batch_duty_base=batch_duty_base,
            batch_duty_new=batch_duty_new,
            batch_mpf=batch_mpf,
            batch_hmf=batch_hmf,
            batch_tax_base=batch_tax_base,
            batch_tax_new=batch_tax_new,
        ))

    # 回填批次维度聚合关税与海关税费总计
    for eid, em in entry_map.items():
        sub = [x for x in sku_results if x['entry'] == eid]
        em['duty_base_total'] = sum(x['batch_duty_base'] for x in sub)
        em['duty_new_total'] = sum(x['batch_duty_new'] for x in sub)
        em['duty_delta_total'] = em['duty_new_total'] - em['duty_base_total']
        em['tax_base_total'] = sum(x['batch_tax_base'] for x in sub)
        em['tax_new_total'] = sum(x['batch_tax_new'] for x in sub)
        em['tax_delta_total'] = em['tax_new_total'] - em['tax_base_total']

    # 多件合包摊薄测算（辅食料理机 FM-02 专题判例）
    fm = next(x for x in sku_results if x['sku'] == 'FM-02')
    consolidation = []
    for n_units in [1, 2, 3, 5]:
        mpf_per_u = EXPRESS_PARCEL_MPF / n_units
        ddp_per_u = fm['retail_usd'] * fm['r_new'] + mpf_per_u
        diff_vs_fba = ddp_per_u - fm['tax_new']
        consolidation.append(dict(
            units=n_units,
            parcel_value=round(fm['retail_usd'] * n_units, 2),
            mpf_per_unit=round(mpf_per_u, 2),
            ddp_tax_per_unit=round(ddp_per_u, 2),
            fba_tax_per_unit=round(fm['tax_new'], 2),
            diff_vs_fba=round(diff_vs_fba, 2),
        ))

    return entry_map, state_results, sku_results, dict(
        amz_gen_rate=amz_gen_rate,
        amz_dia_rate=amz_dia_rate,
        trig_states=[s['st'] for s in trig_states],
        trig_order_share=trig_order_share,
        shop_gen_rate=shop_gen_rate,
        shop_dia_rate=shop_dia_rate,
    ), consolidation


ENTRY_MAP, STATE_RESULTS, SKU_RESULTS, SALES_TAX_SUMMARY, FM_CONSOLIDATION = compute_all()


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
# 生成 5 份原始输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01：美国站SKU基础与成本售价清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows1 = []
    for s in SKUS:
        rows1.append([
            s['sku'], s['name'], s['cat1'], s['cat2'],
            round(s['cost_usd'] * FX_USD_CNY, 2), f"{s['cost_usd']:.2f}",
            f"{s['wt_kg']:.2f}", f"{s['retail_usd']:.2f}",
            f"{s['ref_fee']*100:.0f}%", f"{s['fba_freight']:.2f}",
            f"{s['fba_fulfill']:.2f}", f"{s['fba_fulfill'] + MCF_SURCHARGE:.2f}",
            f"{s['m_min']*100:.0f}%", '是' if s['is_diaper'] else '否',
        ])
    write_table(wb, 'SKU基础台账',
                f'棉朵BloomBaby 美国站12核心SKU成本与渠道费率清单（基准日 {ANCHOR_DATE}，纯USD口径）',
                ['SKU编码', '商品名称', '一级品类', '二级品类', '采购成本CNY(参考@7.10)',
                 '采购成本USD', '单件重量kg', '现美国零售价USD', 'Amazon佣金率',
                 'FBA海运头程USD', 'FBA尾程履约费USD', '美仓MCF本地派送费USD',
                 '目标净毛利率底线', '是否婴儿纸尿裤'],
                rows1, [12, 18, 10, 10, 18, 12, 10, 14, 12, 14, 16, 18, 16, 14])

    rows_param = [
        ['测算时间锚点', ANCHOR_DATE, '黑五(2025-11-28~12-02)前美国站税负重算窗口'],
        ['测算币种与汇率', f'纯USD（CNY参考汇率 {FX_USD_CNY:.2f}）', '采购价以USD结算口径为准，CNY列仅供国内工厂对账'],
        ['Amazon佣金分档', '≤$10婴童低价档8% / >$10常规档15% / 婴童服饰睡袋17%', '按附件01各SKU列示佣金率执行'],
        ['Shopify支付费率', f'{SHOPIFY_PAY_RATE*100:.1f}% + ${SHOPIFY_PAY_FIXED:.2f}/单', 'Shopify Payments/Stripe标准费率，无平台交易佣金'],
        ['Shopify直邮空运费', f'${AIR_BASE_FEE:.2f} + ${AIR_PER_KG:.2f} × 重量(kg)', '中国仓商业专线直邮美国消费者每单空运运费'],
        ['美仓MCF本地派送费', f'FBA尾程履约费 + ${MCF_SURCHARGE:.2f}/件', 'Shopify订单切换由美国海外仓/FBA-MCF本地代发'],
    ]
    write_table(wb, '平台与物流费率参数', '美国站通道基础费率与参考汇率口径',
                ['参数项', '取值/公式', '适用范围与说明'],
                rows_param, [20, 32, 64])
    wb.save(os.path.join(ATT, '附件01_美国站SKU基础与成本售价清单.xlsx'))

    # ---------- 附件02：美国HTS编码与关税阶梯政策表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows2 = []
    for s in SKUS:
        r_b = s['mfn_rate'] + s['s301_rate']
        r_n = r_b + s['recip_rate']
        rows2.append([
            s['sku'], s['name'], s['hts'], s['hts_desc'],
            f"{s['mfn_rate']*100:.1f}%", s['s301_list'], f"{s['s301_rate']*100:.1f}%",
            f"{r_b*100:.1f}%", s['recip_tier'], f"{s['recip_rate']*100:.1f}%",
            f"{r_n*100:.1f}%", f"+{s['recip_rate']*100:.1f}pp",
        ])
    write_table(wb, 'SKU关税阶梯明细',
                f'美国站12SKU HTS编码、MFN、301条款与2025-11新政对等加征税率表',
                ['SKU编码', '商品名称', 'HTS编码', 'HTS税目说明', 'MFN基础税率',
                 '301清单归属', '301加征税率', '基准期总关税率', '新政对等档位',
                 '新政对等税率', '新政后总关税率', '税率跳档增量'],
                rows2, [12, 16, 14, 34, 12, 14, 12, 14, 14, 12, 14, 12])

    rows_pol = [
        ['POL-01', '基准期税率口径', '基准期总关税率 = MFN基础税率 + 301条款加征税率。其中安全座椅(9401.80.60)与益智玩具(9503.00.00)在基准期享受301豁免(0.0%)。', '基准参照'],
        ['POL-02', '新政三档对等加征', '2025-11新政叠加对等税率分三档：A档儿童乘员安全必需品豁免(+0.0%，仅CS-200)；B档通用对等基础加征(+20.0%，含纸尿裤/湿巾/喂养/婴儿车/玩具/洗护)；C档第61-63章纺织服装与家纺高敏附加(+25.0%，含BS-4P与SW-01)。', '按HTS章节确定'],
        ['POL-03', '$800 de minimis 取消', '基准期订单价值≤$800中国直邮小包免征关税与MPF/HMF($0)。新政取消豁免后：商业专线DDP小包按零售申报价×新政总关税率+$2.62/票固定清关费；国际邮政小包按 max(零售价×54%, $25.00/包裹)从价与从量取高征收，临界包裹价值=$25/54%=$46.30。', '直邮税负剧增主因'],
        ['POL-04', 'MPF与HMF海关杂费', 'MPF(Merchandise Processing Fee)=0.3464%×FOB货值，海运整柜正式报关单票设最低$32.71、最高$634.62上下限；HMF(Harbor Maintenance Fee)=0.125%×FOB货值，仅海运整柜征收，空运/直邮小包不适用(0%)。', '整柜分摊规则'],
    ]
    write_table(wb, '2025新政关税政策', '美国2025-11关税加征、de minimis失效与海关杂费政策说明',
                ['政策编号', '政策名称', '政策正文与执行口径', '备注'],
                rows_pol, [12, 20, 96, 20])
    wb.save(os.path.join(ATT, '附件02_美国HTS编码与关税阶梯政策表.xlsx'))

    # ---------- 附件03：物流报关通道与单票批次数据 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows3_sku = []
    for x in SKU_RESULTS:
        rows3_sku.append([
            x['entry'], x['sku'], x['name'], x['qty'],
            f"{x['cost_usd']:.2f}", f"{x['export_alloc']:.2f}",
            f"{x['fob']:.2f}", f"{x['fob']*x['qty']:.2f}",
            f"{x['air_freight']:.2f}",
        ])
    write_table(wb, '整柜报关SKU批次明细',
                '2025-11黑五备货3票Amazon US FBA海运整柜SKU出货明细',
                ['报关单号', 'SKU编码', '商品名称', '备货数量(件)', '采购成本USD',
                 '单件集港分摊USD', '单件FOB完税价USD', 'SKU批次FOB货值USD', '直邮空运单件运费USD'],
                rows3_sku, [12, 12, 18, 12, 12, 16, 16, 18, 18])

    rows3_entry = []
    for eid in ['Entry-A', 'Entry-B', 'Entry-C']:
        em = ENTRY_MAP[eid]
        rows3_entry.append([
            eid, em['port'], em['container'], em['sku_count'], em['tot_qty'],
            f"{em['export_fee_total']:.2f}", f"{em['export_alloc']:.2f}",
            f"{em['tot_fob']:.2f}", f"{em['nom_mpf']:.2f}",
            em['mpf_status'], f"{em['act_mpf']:.2f}",
            f"{em['eff_mpf_rate']*100:.4f}%", f"{em['act_hmf']:.2f}",
        ])
    write_table(wb, '整柜批次汇总与MPF_HMF',
                '3票海运整柜报关单FOB货值、MPF上下限判定及HMF汇总表',
                ['报关单号', '目的港', '柜型说明', 'SKU数', '总件数',
                 '国内集港总费USD', '单件集港分摊USD', '批次FOB总值USD',
                 '名义MPF_0.3464%', 'MPF触发状态', '实际MPF总额USD',
                 '等效MPF费率', 'HMF_0.125%总额USD'],
                rows3_entry, [12, 16, 20, 8, 10, 14, 14, 16, 14, 20, 14, 14, 16])

    rows3_ch = [
        ['FBA海运整柜(FCL)', '单件FOB完税价 = 采购成本 + 集港分摊', 'MFN+301+对等', '0.3464%(单票$32.71~$634.62按FOB分摊)', '0.125%×FOB', '主力低税负入仓路径'],
        ['Shopify专线小包(DDP)', '包裹零售申报价 = Shopify现零售价', 'MFN+301+对等', '$2.62/票固定清关费', '0%(空运不征)', 'de minimis失效后税负基数膨胀'],
        ['Shopify邮政小包(Postal)', '包裹零售申报价 = Shopify现零售价', 'max(54%×P, $25/包裹)', '含于保底惩罚税内($0单列)', '0%(邮政不征)', '包裹<$46.30触发$25从量保底'],
        ['Shopify美仓FCL/MCF', '同FBA整柜FOB完税价', 'MFN+301+对等', '同所属整柜批次等效MPF', '0.125%×FOB', '推荐切换路径，叠加美仓本地派送'],
    ]
    write_table(wb, '报关通道口径对照', '四类跨境物流报关通道计税要素对比',
                ['物流报关通道', '完税价格基数', '关税税率口径', 'MPF费率口径', 'HMF口径', '业务定位'],
                rows3_ch, [22, 30, 22, 28, 16, 28])
    wb.save(os.path.join(ATT, '附件03_物流报关通道与单票批次数据.xlsx'))

    # ---------- 附件04：美国各州Nexus与销售税规则及订单分布 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows4 = []
    for s in STATE_RESULTS:
        thr_desc = (f"${s['thr_sales']:,}" if s['rule_type'] == 'SALES_ONLY' else
                    (f"${s['thr_sales']:,} 且 ≥{s['thr_orders']}单" if s['rule_type'] == 'SALES_AND_ORDERS' else
                     (f"${s['thr_sales']:,} 或 ≥{s['thr_orders']}单" if s['rule_type'] == 'SALES_OR_ORDERS' else '免税州无门槛')))
        rows4.append([
            s['st'], s['name'], f"{s['gen_rate']*100:.3f}%",
            '是' if s['diaper_exempt'] else '否', f"{s['diaper_rate']*100:.3f}%",
            s['rule_type'], thr_desc, s['shopify_sales12'], s['shopify_orders12'],
            f"{s['order_share']*100:.1f}%", '已触发' if s['nexus_triggered'] else '未触发',
            s['note'],
        ])
    write_table(wb, '10州销售税与Nexus明细',
                '美国10个代表州销售税率、婴儿纸尿裤免税政策及Shopify近12月实绩与Nexus判定表',
                ['州代码', '州名称', '一般商品综合税率', '纸尿裤免税', '纸尿裤适用税率',
                 'Nexus规则类型', 'Nexus法定阈值', 'Shopify近12月销售额USD',
                 'Shopify近12月订单数', '全美订单占比', 'Nexus状态', '判定依据说明'],
                rows4, [8, 14, 16, 10, 14, 18, 22, 18, 16, 12, 10, 42])

    rows4_sum = [
        ['Amazon US (Marketplace Facilitator)', '全部应税州100%代扣', '价外代扣代缴，$0.00卖家净毛利侵蚀',
         f"{SALES_TAX_SUMMARY['amz_gen_rate']*100:.3f}%", f"{SALES_TAX_SUMMARY['amz_dia_rate']*100:.3f}%",
         '卖家利润表不受州销售税直接扣减，但消费者端含税感知上移'],
        ['Shopify 独立站 (已触发Nexus 6州)', ', '.join(SALES_TAX_SUMMARY['trig_states']) + f" (占全站{SALES_TAX_SUMMARY['trig_order_share']*100:.1f}%)",
         '须开启分州自动代收；若漏代收则形成卖家合规补税风险',
         f"{SALES_TAX_SUMMARY['shop_gen_rate']*100:.3f}%", f"{SALES_TAX_SUMMARY['shop_dia_rate']*100:.3f}%",
         '其中NJ/IL系订单≥200单触发、CA/NY因未达$500k未触发、OR全免税'],
    ]
    write_table(wb, '平台代扣与加权税率边界', 'Amazon平台代扣与Shopify独立站Nexus加权税负边界说明',
                ['渠道口径', '覆盖范围', '卖家端税务责任', '一般商品加权税率', '纸尿裤加权税率', '核心管理启示'],
                rows4_sum, [28, 30, 34, 16, 16, 46])
    wb.save(os.path.join(ATT, '附件04_美国各州Nexus与销售税规则及订单分布.xlsx'))

    # ---------- 附件05：跨境税费测算口径与决策规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['TAX-01', '基准锚点与完税价格口径',
         f'测算基准日={ANCHOR_DATE}，全程采用纯USD口径（采购价CNY折算参考{FX_USD_CNY:.2f}）。FBA海运整柜完税价(FOB)=采购成本+单件集港分摊（不计国际海运费）；Shopify中国直邮小包申报价=现美国零售价P。',
         '统一价值基数'],
        ['TAX-02', '关税阶梯构成',
         '基准期总关税率=MFN+301；新政后总关税率=MFN+301+新政对等税率。新政对等三档：A档安全座椅豁免0%；B档通用+20.0%；C档第61-63章纺织/睡袋+25.0%。',
         '依附件02逐SKU取值'],
        ['TAX-03', 'MPF/HMF与直邮惩罚规则',
         'FBA整柜：MPF=0.3464%×FOB（单票整柜设下限$32.71与上限$634.62，按批次内FOB货值占比分摊）；HMF=0.125%×FOB。Shopify直邮：基准期($800 de minimis)总税费=$0；新政期商业专线DDP=P×新政总关税率+$2.62/票(HMF=0)；邮政惩罚税=max(P×54%, $25.00/包裹)，临界包裹价值=$46.30。',
         '含合包摊薄测算'],
        ['TAX-04', '州销售税与Nexus边界',
         f"Amazon US由Marketplace Facilitator强制价外代扣，卖家净毛利侵蚀=$0，仅计消费者加权含税率(一般{SALES_TAX_SUMMARY['amz_gen_rate']*100:.3f}%/纸尿裤{SALES_TAX_SUMMARY['amz_dia_rate']*100:.3f}%)。Shopify按附件04规则判定Nexus（仅SALES_ONLY/SALES_AND_ORDERS/SALES_OR_ORDERS达标州须代扣，{'/'.join(SALES_TAX_SUMMARY['trig_states'])}共{len(SALES_TAX_SUMMARY['trig_states'])}州触发占订单{SALES_TAX_SUMMARY['trig_order_share']*100:.1f}%），一般品未代扣合规预提风险率={SALES_TAX_SUMMARY['shop_gen_rate']*100:.3f}%、纸尿裤={SALES_TAX_SUMMARY['shop_dia_rate']*100:.3f}%。",
         '区分代扣与自担风险'],
        ['TAX-05', 'FBA损益与净毛利侵蚀',
         'FBA单件固定成本=FOB+海运头程+FBA尾程+海关总税费(关税+MPF+HMF)；单件净毛利=P×(1-佣金率)-单件固定成本；净毛利率=净毛利/P；毛利侵蚀(pp)=(基准净毛利率-新政净毛利率)×100=(新政海关总税费-基准海关总税费)/P×100。',
         '纯税费影响分离'],
        ['TAX-06', '吸收极限与必需提价反推',
         '税费吸收极限($)=max(0, 基准单件净毛利 - P×目标净毛利率底线m_min)；保底新售价 P_floor = 新政单件固定成本 / (1 - 佣金率 - m_min)；必需提价幅度(%)=max(0, (P_floor - P)/P×100%)。同时测算维持原美元毛利所需的等额转嫁售价 P_keep_dollar = P + 税费增量/(1-佣金率)。',
         '底线防守与完全转嫁对照'],
        ['TAX-07', 'Shopify通道切换测算',
         'S1(中国直邮DDP)单件固定支出=采购成本+直邮空运费($3.50+$6×kg)+DDP税费+支付费(2.9%×P+$0.30)；S2(切换美仓FCL/MCF)单件固定支出=FOB+FBA海运头程+FBA口径海关总税费+MCF派送费(FBA尾程+$0.80)+支付费。',
         '证明必须切美仓整柜'],
        ['TAX-08', '三色风险预警分类',
         '满足任一触发【红色预警】：新政总关税率≥55%、或新政净毛利率<10%、或跌破底线>5.0pp、或必需提价>8.0%；未达红警但满足【新政净毛利率<m_min 或 净毛利率缓冲余量(gm_new-m_min)<3.0pp】触发【黄色预警】；其余为【绿色安全】。',
         '条件互斥无歧义'],
        ['TAX-09', '精度与交付留痕规范',
         '所有计算中间步骤保留完整浮点精度；台账展示时美元保留2位小数（单件MPF/HMF保留4位小数以便复算批次总额），税率/毛利率保留1位小数（加权州税率保留3位/2位）。交付物须含6个工作表。',
         '可审计闭环要求'],
    ]
    write_table(wb, '测算规则总表', '美国站跨境税费测算与决策规则 TAX-01~09',
                ['规则编号', '规则名称', '公式与执行口径正文', '核心目的'],
                rules, [12, 22, 98, 22])

    formulas = [
        ['FBA单件FOB完税价', '采购成本 + 所属批次单件集港分摊', 'USD', '附件01+附件03'],
        ['批次等效MPF费率', 'clamp(批次FOB×0.3464%, 32.71, 634.62) / 批次FOB', '%', 'Entry-A下限/B线性/C上限'],
        ['FBA单件海关总税费', 'FOB × (新政总关税率 + 批次等效MPF费率 + 0.125%)', 'USD', '附件02+附件03'],
        ['Shopify DDP单件税费', '现零售价P × 新政总关税率 + $2.62', 'USD', '含固定非正式清关MPF'],
        ['Shopify邮政惩罚税', 'max(现零售价P × 54%, $25.00)', 'USD', '临界包裹价=$46.30'],
        ['税费吸收极限', 'max(0, 基准净毛利 - 现零售价P × 目标底线m_min)', 'USD', '不跌破底线可自担税增'],
        ['保底新售价 P_floor', '新政固定单件成本 / (1 - 佣金率 - m_min)', 'USD', '恢复目标毛利底线最低价'],
        ['必需提价幅度', 'max(0, (P_floor - P) / P × 100%)', '%', '超过0%须执行提价'],
        ['Shopify未代扣风险率', '∑(已触发Nexus州订单占比 × 该州SKU适用税率)', '%', '一般4.692% / 纸尿裤1.541%'],
    ]
    write_table(wb, '公式与阈值速查', '核心计算公式与参数索引',
                ['指标名称', '精确计算公式', '单位', '说明/依据'],
                formulas, [22, 54, 10, 32])

    dict_rows = [
        ['总览与预警清单', '是', '12SKU逐行税率/税费增量/毛利侵蚀/吸收极限/必需提价/直邮对比/红黄绿预警/建议+汇总行'],
        ['关税阶梯与批次MPF分摊', '是', '3个FBA报关批次MPF上下限及HMF汇总 + 12SKU MFN/301/对等/MPF/HMF逐行拆解'],
        ['渠道税负与直邮失效对比', '是', 'FBA整柜 vs Shopify DDP vs Shopify邮政 + FM-02合包摊薄测算 + S1直邮vs S2美仓MCF利润对比'],
        ['州销售税与Nexus边界', '是', '10州逐州规则与Nexus判定 + Amazon MF代扣 vs Shopify未代扣合规风险 + 纸尿裤免税差异'],
        ['毛利侵蚀与提价传导测算', '是', '12SKU损益全拆解、底线校验、吸收极限、保底提价 vs 等毛利转嫁价、含消费税零售价感知'],
        ['判例说明与口径字典', '是', '6大典型边界判例逐一复算说明 + TAX-01~09数据血缘索引'],
    ]
    write_table(wb, '交付留痕字段字典', '《美国站跨境税费影响测算台账》6工作表结构要求',
                ['工作表名称', '必填', '核心覆盖内容'],
                dict_rows, [26, 8, 86])
    wb.save(os.path.join(ATT, '附件05_跨境税费测算口径与决策规则.xlsx'))


# ============================================================
# 生成 1 份多 Sheet 可审计交付物台账
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 总览与预警清单
    ov_rows = []
    for x in SKU_RESULTS:
        ov_rows.append([
            x['sku'], x['name'], x['cat1'], x['entry'],
            f"{x['r_base']*100:.1f}%", f"{x['r_new']*100:.1f}%",
            f"{x['tax_base']:.2f}", f"{x['tax_new']:.2f}", f"{x['tax_delta']:.2f}",
            f"{x['gm_base']*100:.1f}%", f"{x['gm_new']*100:.1f}%", f"-{x['erosion_pp']:.1f}pp",
            f"{x['m_min']*100:.0f}%", f"{x['absorb_limit']:.2f}",
            f"{x['req_hike_pct']:.1f}%", f"{x['new_price_rec']:.2f}",
            f"{x['sh_ddp_tax']:.2f}", f"{x['sh_vs_fba_diff']:.2f}",
            x['alert'], x['action'],
        ])
    tot_qty_all = sum(x['qty'] for x in SKU_RESULTS)
    tot_tax_b = sum(x['batch_tax_base'] for x in SKU_RESULTS)
    tot_tax_n = sum(x['batch_tax_new'] for x in SKU_RESULTS)
    tot_delta = tot_tax_n - tot_tax_b
    growth_pct = tot_delta / tot_tax_b * 100.0
    ov_rows.append([
        '合计/汇总', f'3票FCL共{tot_qty_all:,}件', '全品类12SKU', 'A+B+C',
        '-', '-', f"${tot_tax_b:,.2f}", f"${tot_tax_n:,.2f}", f"+${tot_delta:,.2f}",
        '-', '-', '-', '-', '-',
        f"红{sum(1 for x in SKU_RESULTS if x['alert']=='红色预警')}/黄{sum(1 for x in SKU_RESULTS if x['alert']=='黄色预警')}/绿{sum(1 for x in SKU_RESULTS if x['alert']=='绿色安全')}",
        '-', '-', '-',
        f"需提价{sum(1 for x in SKU_RESULTS if x['req_hike_pct']>0)}款",
        f'{tot_qty_all:,}件整柜海关总税费由${tot_tax_b:,.2f}增至${tot_tax_n:,.2f}(+{growth_pct:.1f}%)',
    ])
    write_table(wb, '总览与预警清单',
                f'棉朵BloomBaby 美国站跨境税费影响测算总览与三色预警清单（{ANCHOR_DATE}，USD）',
                ['SKU编码', '商品名称', '品类', '报关单', '基准关税率', '新政关税率',
                 'FBA基准税费$', 'FBA新政税费$', '单件税增$', '基准净毛利率', '新政净毛利率',
                 '净毛利侵蚀', '目标底线', '吸收极限$', '必需提价幅度', '建议新售价$',
                 'Shopify直邮税$', '直邮-FBA差$', '预警等级', '决策建议'],
                ov_rows, [11, 16, 10, 10, 11, 11, 12, 12, 11, 12, 12, 11, 10, 11, 12, 12, 13, 12, 11, 40])

    # Sheet 2: 关税阶梯与批次MPF分摊
    mpf_rows = []
    for eid in ['Entry-A', 'Entry-B', 'Entry-C']:
        em = ENTRY_MAP[eid]
        mpf_rows.append([
            eid, em['port'], em['tot_qty'], f"{em['tot_fob']:,.2f}",
            f"{em['nom_mpf']:.2f}", em['mpf_status'], f"{em['act_mpf']:.2f}",
            f"{em['eff_mpf_rate']*100:.4f}%", f"{em['act_hmf']:.2f}",
            f"{em['duty_base_total']:,.2f}", f"{em['duty_new_total']:,.2f}",
            f"{em['duty_delta_total']:,.2f}", f"{em['tax_new_total']:,.2f}",
        ])
    nom_mpf_sum = sum(ENTRY_MAP[k]['nom_mpf'] for k in ENTRY_MAP)
    act_mpf_sum = sum(ENTRY_MAP[k]['act_mpf'] for k in ENTRY_MAP)
    mpf_rows.append([
        '三票合计', '全美FBA入仓', sum(ENTRY_MAP[k]['tot_qty'] for k in ENTRY_MAP),
        f"{sum(ENTRY_MAP[k]['tot_fob'] for k in ENTRY_MAP):,.2f}",
        f"{nom_mpf_sum:.2f}",
        f"上下限净节${nom_mpf_sum - act_mpf_sum:.2f}",
        f"{act_mpf_sum:.2f}",
        f"{act_mpf_sum/sum(ENTRY_MAP[k]['tot_fob'] for k in ENTRY_MAP)*100:.4f}%",
        f"{sum(ENTRY_MAP[k]['act_hmf'] for k in ENTRY_MAP):.2f}",
        f"{sum(ENTRY_MAP[k]['duty_base_total'] for k in ENTRY_MAP):,.2f}",
        f"{sum(ENTRY_MAP[k]['duty_new_total'] for k in ENTRY_MAP):,.2f}",
        f"{sum(ENTRY_MAP[k]['duty_delta_total'] for k in ENTRY_MAP):,.2f}",
        f"{sum(ENTRY_MAP[k]['tax_new_total'] for k in ENTRY_MAP):,.2f}",
    ])
    mpf_rows.append(['---', '---', '---', '---', '---', '---', '---', '---', '---', '---', '---', '---', '---'])
    mpf_rows.append(['SKU编码', '商品名称', '报关单', 'HTS编码', 'MFN%', '301%', '对等%', '新政总税率',
                     '单件FOB$', '单件新政关税$', '单件MPF$', '单件HMF$', '单件海关总税费$'])
    for x in SKU_RESULTS:
        mpf_rows.append([
            x['sku'], x['name'], x['entry'], x['hts'],
            f"{x['mfn_rate']*100:.1f}%", f"{x['s301_rate']*100:.1f}%",
            f"{x['recip_rate']*100:.1f}%", f"{x['r_new']*100:.1f}%",
            f"{x['fob']:.2f}", f"{x['duty_new']:.4f}",
            f"{x['mpf_unit']:.4f}", f"{x['hmf_unit']:.4f}", f"{x['tax_new']:.4f}",
        ])
    write_table(wb, '关税阶梯与批次MPF分摊',
                '3票海运整柜MPF上下限/HMF汇总与12SKU海关税费拆解底稿',
                ['报关单/项', '目的港/品名', '总件数/批次', 'FOB总值$/HTS', '名义MPF/MFN',
                 'MPF判定/301', '实际MPF/对等', '等效MPF/总税率', 'HMF$/单件FOB',
                 '基准关税总额$/关税', '新政关税总额$/MPF', '关税增量总额$/HMF', '新政海关总税$/单件总税'],
                mpf_rows, [12, 18, 12, 16, 12, 18, 12, 14, 12, 16, 16, 16, 18])

    # Sheet 3: 渠道税负与直邮失效对比
    ch_rows = []
    for x in SKU_RESULTS:
        ratio_str = f"{x['sh_vs_fba_ratio']:.1f}x"
        ch_rows.append([
            x['sku'], x['name'], f"{x['retail_usd']:.2f}", f"{x['fob']:.2f}",
            f"{x['tax_new']:.2f}", '$0.00', f"{x['sh_ddp_tax']:.2f}",
            f"{x['sh_postal_tax']:.2f}", f"{x['sh_vs_fba_diff']:.2f}", ratio_str,
            f"{x['sh_s1_gm_new']*100:.1f}%", f"{x['sh_s2_gm']*100:.1f}%",
            '禁止直邮→切美仓FCL/MCF' if x['sh_s2_gm'] > x['sh_s1_gm_new'] else '保持观察',
        ])
    ch_rows.append(['---', '---', '---', '---', '---', '---', '---', '---', '---', '---', '---', '---', '---'])
    ch_rows.append(['专题：FM-02合包件数', '包裹申报总价$', '单件固定MPF摊薄$', '专线DDP单件税$', 'FBA整柜单件税$',
                    '单件直邮仍多缴$', '邮政惩罚税对比', '临界包裹价$46.30说明', '', '', '', '', ''])
    fm0 = FM_CONSOLIDATION[0]
    fm_obj = next(x for x in SKU_RESULTS if x['sku'] == 'FM-02')
    for c in FM_CONSOLIDATION:
        ch_rows.append([
            f"{c['units']}件合包", f"{c['parcel_value']:.2f}", f"{c['mpf_per_unit']:.2f}",
            f"{c['ddp_tax_per_unit']:.2f}", f"{c['fba_tax_per_unit']:.2f}",
            f"+{c['diff_vs_fba']:.2f}",
            f"按54%征=${fm_obj['sh_postal_tax']:.2f}/件" if c['units'] == 1 else f"超$46.30按54%征=${fm_obj['sh_postal_tax']:.2f}/件",
            f"因申报基数=零售价(${fm_obj['retail_usd']:.0f})而非FOB(${fm_obj['fob']:.2f})，合包摊薄无法抹平${fm0['diff_vs_fba']:.2f}基数税差",
            '', '', '', '', '',
        ])
    write_table(wb, '渠道税负与直邮失效对比',
                'Amazon FBA整柜 vs Shopify直邮($800 de minimis失效) vs 美仓FCL/MCF切换收益测算',
                ['SKU编码', '商品名称', '零售价$', 'FOB$', 'FBA新政税费$',
                 '直邮基准($800豁免)', 'Shopify专线DDP税$', 'Shopify邮政惩罚税$',
                 '直邮超FBA税额$', '直邮/FBA倍数', 'S1直邮净毛利率', 'S2美仓MCF净毛利率', '通道切换建议'],
                ch_rows, [16, 18, 12, 12, 13, 16, 16, 16, 14, 12, 14, 15, 24])

    # Sheet 4: 州销售税与Nexus边界
    st_rows = []
    for s in STATE_RESULTS:
        st_rows.append([
            s['st'], s['name'], f"{s['gen_rate']*100:.3f}%",
            '免税' if s['diaper_exempt'] else '应税', f"{s['diaper_rate']*100:.3f}%",
            s['rule_type'], s['shopify_sales12'], s['shopify_orders12'],
            f"{s['order_share']*100:.1f}%", '已触发Nexus' if s['nexus_triggered'] else '未触发',
            'Amazon强制代扣($0风险)' if s['gen_rate'] > 0 else '免税州($0)',
            '须立即代扣(漏扣即侵蚀)' if s['nexus_triggered'] else '依法暂免代扣',
            s['note'],
        ])
    st_rows.append([
        '加权汇总', '10州合计100%', f"{SALES_TAX_SUMMARY['amz_gen_rate']*100:.3f}%",
        '4免6税', f"{SALES_TAX_SUMMARY['amz_dia_rate']*100:.3f}%",
        f"{len(SALES_TAX_SUMMARY['trig_states'])}州触发Nexus", sum(s['shopify_sales12'] for s in STATE_RESULTS),
        sum(s['shopify_orders12'] for s in STATE_RESULTS),
        f"触发占比{SALES_TAX_SUMMARY['trig_order_share']*100:.1f}%",
        f"{len(SALES_TAX_SUMMARY['trig_states'])}触发/{len(STATE_RESULTS)-len(SALES_TAX_SUMMARY['trig_states'])}未触发",
        f"Amazon一般{SALES_TAX_SUMMARY['amz_gen_rate']*100:.3f}% / 纸尿裤{SALES_TAX_SUMMARY['amz_dia_rate']*100:.3f}%",
        f"Shopify一般{SALES_TAX_SUMMARY['shop_gen_rate']*100:.3f}% / 纸尿裤{SALES_TAX_SUMMARY['shop_dia_rate']*100:.3f}%",
        f"纸尿裤在TX/FL/PA/NJ免税，合规预提风险仅{SALES_TAX_SUMMARY['shop_dia_rate']*100:.3f}%(远低于一般品{SALES_TAX_SUMMARY['shop_gen_rate']*100:.3f}%)",
    ])
    write_table(wb, '州销售税与Nexus边界',
                'Amazon Marketplace Facilitator 代扣 vs Shopify 10州经济联结Nexus与纸尿裤免税边界',
                ['州代码', '州名称', '一般税率', '纸尿裤政策', '纸尿裤税率',
                 'Nexus规则', 'Shopify12月销售额', 'Shopify12月订单数', '订单占比',
                 'Nexus判定', 'Amazon代扣口径', 'Shopify合规动作', '边界判例说明'],
                st_rows, [10, 14, 12, 10, 12, 18, 16, 16, 12, 12, 22, 24, 38])

    # Sheet 5: 毛利侵蚀与提价传导测算
    pr_rows = []
    for x in SKU_RESULTS:
        pr_rows.append([
            x['sku'], x['name'], f"{x['retail_usd']:.2f}", f"{x['ref_fee']*100:.0f}%",
            f"{x['fixed_base']:.2f}", f"{x['fixed_new']:.2f}",
            f"{x['gp_base']:.2f}", f"{x['gp_new']:.2f}",
            f"{x['gm_base']*100:.1f}%", f"{x['gm_new']*100:.1f}%", f"-{x['erosion_pp']:.1f}pp",
            f"{x['m_min']*100:.0f}%", f"{x['buffer_pp']:+.1f}pp",
            f"{x['absorb_limit']:.2f}", f"{x['absorb_gap']:.2f}",
            f"{x['p_floor']:.2f}", f"{x['req_hike_pct']:.1f}%",
            f"{x['p_keep_dollar']:.2f}", f"{x['amz_cons_price_cur']:.2f}", f"{x['amz_cons_price_new']:.2f}",
        ])
    write_table(wb, '毛利侵蚀与提价传导测算',
                '12SKU FBA单件毛利侵蚀、吸收极限、保底提价与消费者含税感知测算',
                ['SKU编码', '商品名称', '现售价$', '佣金率', '基准固定成本$', '新政固定成本$',
                 '基准净毛利$', '新政净毛利$', '基准净毛利率', '新政净毛利率', '侵蚀pp',
                 '目标底线', '安全余量', '吸收极限$', '超限缺口$',
                 '保底新售价$', '必需提价%', '保原美元毛利价$', '原消费者含税价$', '调价后含税价$'],
                pr_rows, [11, 16, 10, 9, 13, 13, 12, 12, 12, 12, 10, 10, 10, 11, 11, 12, 11, 14, 14, 14])

    # Sheet 6: 判例说明与口径字典
    sm = {x['sku']: x for x in SKU_RESULTS}
    ea, eb, ec = ENTRY_MAP['Entry-A'], ENTRY_MAP['Entry-B'], ENTRY_MAP['Entry-C']
    case_rows = [
        ['判例1：纺织床品/睡袋复合税率最高', 'SW-01 / BS-4P',
         f"SW-01防惊跳睡袋(6209.20.50) MFN {sm['SW-01']['mfn_rate']*100:.1f}% + 301 {sm['SW-01']['s301_rate']*100:.1f}% + C档纺织对等{sm['SW-01']['recip_rate']*100:.1f}% = {sm['SW-01']['r_new']*100:.1f}%(全场最高)，单件FBA税费${sm['SW-01']['tax_new']:.2f}(含MPF/HMF)，净毛利率由{sm['SW-01']['gm_base']*100:.1f}%跌至{sm['SW-01']['gm_new']*100:.1f}%(-{sm['SW-01']['erosion_pp']:.1f}pp)，跌破22%底线{abs(sm['SW-01']['buffer_pp']):.1f}pp触发红色预警，必需提价{sm['SW-01']['req_hike_pct']:.1f}%至${sm['SW-01']['p_floor']:.2f}；BS-4P床品4件套(6302.21.90)新政总税率{sm['BS-4P']['r_new']*100:.1f}%同触发红色预警，需提价{sm['BS-4P']['req_hike_pct']:.1f}%至${sm['BS-4P']['p_floor']:.2f}。"],
        ['判例2：辅食机直邮失效税负暴增', 'FM-02',
         f"辅食料理机现价${sm['FM-02']['retail_usd']:.2f} vs FOB ${sm['FM-02']['fob']:.2f}。基准期Shopify享$800 de minimis关税=$0(净毛利率+{sm['FM-02']['sh_s1_gp_base']/sm['FM-02']['retail_usd']*100:.1f}%)；新政取消豁免后，商业专线DDP按零售价征{sm['FM-02']['r_new']*100:.1f}%+$2.62=${sm['FM-02']['sh_ddp_tax']:.2f}(邮政54%=${sm['FM-02']['sh_postal_tax']:.2f})，较FBA整柜${sm['FM-02']['tax_new']:.2f}高出${sm['FM-02']['sh_vs_fba_diff']:.2f}({sm['FM-02']['sh_vs_fba_ratio']:.1f}倍)，直邮净毛利率暴跌至{sm['FM-02']['sh_s1_gm_new']*100:.1f}%(含Nexus风险{(sm['FM-02']['sh_s1_gm_new']-sm['FM-02']['shop_nexus_rate'])*100:.1f}%)。即使3件合包将$2.62摊薄至${FM_CONSOLIDATION[2]['mpf_per_unit']:.2f}/件，DDP单件税仍高达${FM_CONSOLIDATION[2]['ddp_tax_per_unit']:.2f}，必须切换美仓FCL/MCF(净毛利率回升至+{sm['FM-02']['sh_s2_gm']*100:.1f}%)。"],
        ['判例3：纸尿裤低关税与四州免销售税', 'NB-DB01',
         f"纸尿裤(9619.00.15) MFN 0% + 301 7.5% + B档20% = {sm['NB-DB01']['r_new']*100:.1f}%，FBA单件总税费仅${sm['NB-DB01']['tax_new']:.2f}(增量${sm['NB-DB01']['tax_delta']:.2f})，吸收极限${sm['NB-DB01']['absorb_limit']:.2f}可完全消化无需提价(新政净毛利{sm['NB-DB01']['gm_new']*100:.1f}%≥12%底线，但缓冲余量+{sm['NB-DB01']['buffer_pp']:.1f}pp<3pp列黄色预警)。州销售税上因TX/FL/PA/NJ对婴儿纸尿裤免税，Amazon消费者加权税率仅{SALES_TAX_SUMMARY['amz_dia_rate']*100:.3f}%(一般品{SALES_TAX_SUMMARY['amz_gen_rate']*100:.3f}%)，Shopify未代扣风险率仅{SALES_TAX_SUMMARY['shop_dia_rate']*100:.3f}%(一般品{SALES_TAX_SUMMARY['shop_gen_rate']*100:.3f}%)。"],
        ['判例4：MPF上下限分摊与HMF规则', 'Entry-A / B / C',
         f"Entry-A(FOB ${ea['tot_fob']:,.2f})名义MPF ${ea['nom_mpf']:.2f}<$32.71触发下限，等效MPF率升至{ea['eff_mpf_rate']*100:.4f}%；Entry-B(FOB ${eb['tot_fob']:,.2f})名义MPF ${eb['nom_mpf']:.2f}处于线性区间(0.3464%)；Entry-C(FOB ${ec['tot_fob']:,.2f})名义MPF ${ec['nom_mpf']:.2f}>$634.62触发上限封顶，单票节省${ec['nom_mpf']-ec['act_mpf']:.2f}，等效MPF率降至{ec['eff_mpf_rate']*100:.4f}%。三票合计HMF=${ea['act_hmf']+eb['act_hmf']+ec['act_hmf']:.2f}，空运/直邮小包不适用HMF。"],
        ['判例5：全期零关税边界与0%→20%跳档', 'CS-200 vs TK-100/SW-60',
         f"CS-200安全座椅(9401.80.60)全期享受MFN 0%+301豁免+A档安全豁免=0.0%零关税，但FBA整柜仍须分摊MPF+HMF ${sm['CS-200']['tax_new']:.2f}/件，Shopify DDP仍须缴${sm['CS-200']['sh_ddp_tax']:.2f}固定MPF(证明零关税≠零通关费)。TK-100与SW-60玩具基准期0.0%零关税，新政失去豁免跳档至20.0%，侵蚀-{sm['TK-100']['erosion_pp']:.1f}pp/-{sm['SW-60']['erosion_pp']:.1f}pp，幸而原毛利高({sm['TK-100']['gm_base']*100:.1f}%/{sm['SW-60']['gm_base']*100:.1f}%)仍留有+{sm['TK-100']['buffer_pp']:.1f}pp缓冲列绿色安全。"],
        ['判例6：湿巾与婴儿车红警+Nexus门槛分化', 'FW-80 / BB-1000 / CA-NY-NJ-IL',
         f"FW-80湿巾(${sm['FW-80']['retail_usd']:.2f})新政税率45.0%叠加高占比尾程费，净毛利率跌至{sm['FW-80']['gm_new']*100:.1f}%(全场最低，需提价{sm['FW-80']['req_hike_pct']:.1f}%至${sm['FW-80']['p_floor']:.2f}或改多包组合装)；BB-1000婴儿车单件税增+${sm['BB-1000']['tax_delta']:.2f}(全场最大美元增量)，侵蚀-{sm['BB-1000']['erosion_pp']:.1f}pp至{sm['BB-1000']['gm_new']*100:.1f}%，需提价{sm['BB-1000']['req_hike_pct']:.1f}%至${sm['BB-1000']['p_floor']:.2f}。Nexus上CA($312k/4500单<$500k)与NY($240k/3400单不满足AND)未触发，而IL($92k/1290单)与NJ($84k/1180单)因≥200单OR规则隐性触发Nexus。"],
        ['---', '---', '---'],
        ['口径字典：TAX-01~03 海关计税基数', '附件01/02/03/05',
         'FOB完税价=采购成本USD+所属批次集港分摊(Entry-A $0.05/B $0.20/C $0.50)；FBA总税=FOB×(MFN+301+对等+等效MPF+HMF0.125%)；直邮DDP=零售价P×新政总税率+$2.62(HMF=0)；邮政=max(P×54%,$25/包裹，临界$46.30)。'],
        ['口径字典：TAX-04 州销售税边界', '附件04/05',
         f"Amazon由Marketplace Facilitator全额代扣(卖家侵蚀=$0，消费者加权一般{SALES_TAX_SUMMARY['amz_gen_rate']*100:.3f}%/纸尿裤{SALES_TAX_SUMMARY['amz_dia_rate']*100:.3f}%)；Shopify仅已触发Nexus 6州({','.join(SALES_TAX_SUMMARY['trig_states'])}，占订单{SALES_TAX_SUMMARY['trig_order_share']*100:.1f}%)须代扣，若未代扣则卖家合规风险一般{SALES_TAX_SUMMARY['shop_gen_rate']*100:.3f}%/纸尿裤{SALES_TAX_SUMMARY['shop_dia_rate']*100:.3f}%。"],
        ['口径字典：TAX-05~08 毛利/提价/预警', '附件01/05',
         '净毛利=P×(1-佣金率)-(FOB+头程+尾程+海关总税)；吸收极限=max(0,基准净毛利-P×底线m_min)；保底新售价=新政固定成本/(1-佣金率-m_min)；红警(总税率≥55%或新毛利<10%或跌破>5pp或提价>8%)/黄警(未达红警且新毛利<底线或余量<3pp)/绿安(其余)。'],
    ]
    write_table(wb, '判例说明与口径字典',
                '六大关键税务边界判例与TAX-01~09口径血缘索引',
                ['判例名称', '涉及对象', '可复算量化分析与决策结论'],
                case_rows, [28, 22, 108])

    wb.save(os.path.join(DEL, '美国站跨境税费影响测算台账.xlsx'))


# ============================================================
# 汇总输出 stats.json（全字段单一事实源）
# ============================================================
def build_stats():
    skus_dict = {}
    for x in SKU_RESULTS:
        skus_dict[x['sku']] = dict(
            name=x['name'],
            cat1=x['cat1'],
            entry=x['entry'],
            qty=x['qty'],
            hts=x['hts'],
            cost_usd=x['cost_usd'],
            cost_cny=x['cost_cny'],
            retail_usd=x['retail_usd'],
            fob=round(x['fob'], 2),
            r_base_pct=round(x['r_base'] * 100, 1),
            r_new_pct=round(x['r_new'] * 100, 1),
            duty_base=round(x['duty_base'], 2),
            duty_new=round(x['duty_new'], 2),
            mpf_unit=round(x['mpf_unit'], 4),
            hmf_unit=round(x['hmf_unit'], 4),
            tax_base=round(x['tax_base'], 2),
            tax_new=round(x['tax_new'], 2),
            tax_delta=round(x['tax_delta'], 2),
            gm_base_pct=round(x['gm_base'] * 100, 1),
            gm_new_pct=round(x['gm_new'] * 100, 1),
            erosion_pp=round(x['erosion_pp'], 1),
            m_min_pct=round(x['m_min'] * 100, 0),
            buffer_pp=round(x['buffer_pp'], 1),
            absorb_limit=round(x['absorb_limit'], 2),
            absorb_gap=round(x['absorb_gap'], 2),
            p_floor=round(x['p_floor'], 2),
            req_hike_pct=round(x['req_hike_pct'], 1),
            new_price_rec=round(x['new_price_rec'], 2),
            p_keep_dollar=round(x['p_keep_dollar'], 2),
            sh_ddp_tax=round(x['sh_ddp_tax'], 2),
            sh_postal_tax=round(x['sh_postal_tax'], 2),
            sh_vs_fba_diff=round(x['sh_vs_fba_diff'], 2),
            sh_vs_fba_ratio=round(x['sh_vs_fba_ratio'], 1),
            sh_s1_gm_new_pct=round(x['sh_s1_gm_new'] * 100, 1),
            sh_s2_gm_pct=round(x['sh_s2_gm'] * 100, 1),
            amz_cons_rate_pct=round(x['amz_cons_rate'] * 100, 3),
            shop_nexus_rate_pct=round(x['shop_nexus_rate'] * 100, 3),
            shop_nexus_risk_usd=round(x['shop_nexus_risk_usd'], 2),
            alert=x['alert'],
        )

    entries_dict = {}
    for eid in ['Entry-A', 'Entry-B', 'Entry-C']:
        em = ENTRY_MAP[eid]
        entries_dict[eid] = dict(
            tot_qty=em['tot_qty'],
            export_alloc=round(em['export_alloc'], 2),
            tot_fob=round(em['tot_fob'], 2),
            nom_mpf=round(em['nom_mpf'], 2),
            act_mpf=round(em['act_mpf'], 2),
            mpf_status=em['mpf_status'],
            eff_mpf_rate_pct=round(em['eff_mpf_rate'] * 100, 4),
            act_hmf=round(em['act_hmf'], 2),
            duty_base_total=round(em['duty_base_total'], 2),
            duty_new_total=round(em['duty_new_total'], 2),
            duty_delta_total=round(em['duty_delta_total'], 2),
            tax_base_total=round(em['tax_base_total'], 2),
            tax_new_total=round(em['tax_new_total'], 2),
        )

    batch_tot_qty = sum(ENTRY_MAP[k]['tot_qty'] for k in ENTRY_MAP)
    batch_tot_fob = sum(ENTRY_MAP[k]['tot_fob'] for k in ENTRY_MAP)
    batch_act_mpf = sum(ENTRY_MAP[k]['act_mpf'] for k in ENTRY_MAP)
    batch_nom_mpf = sum(ENTRY_MAP[k]['nom_mpf'] for k in ENTRY_MAP)
    batch_act_hmf = sum(ENTRY_MAP[k]['act_hmf'] for k in ENTRY_MAP)
    batch_duty_base = sum(ENTRY_MAP[k]['duty_base_total'] for k in ENTRY_MAP)
    batch_duty_new = sum(ENTRY_MAP[k]['duty_new_total'] for k in ENTRY_MAP)
    batch_tax_base = sum(ENTRY_MAP[k]['tax_base_total'] for k in ENTRY_MAP)
    batch_tax_new = sum(ENTRY_MAP[k]['tax_new_total'] for k in ENTRY_MAP)

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby美国站关税阶梯与301/对等加征及州销售税边界测算',
        anchor_date=ANCHOR_DATE,
        currency='USD',
        fx_usd_cny=FX_USD_CNY,
        sku_count=len(SKUS),
        entry_count=len(ENTRIES),
        state_count=len(STATES),
        postal_critical_parcel_value=round(POSTAL_CRITICAL_VALUE, 2),
        batch_totals=dict(
            tot_qty=batch_tot_qty,
            tot_fob=round(batch_tot_fob, 2),
            nom_mpf=round(batch_nom_mpf, 2),
            act_mpf=round(batch_act_mpf, 2),
            mpf_net_saving=round(batch_nom_mpf - batch_act_mpf, 2),
            act_hmf=round(batch_act_hmf, 2),
            duty_base_total=round(batch_duty_base, 2),
            duty_new_total=round(batch_duty_new, 2),
            duty_delta_total=round(batch_duty_new - batch_duty_base, 2),
            tax_base_total=round(batch_tax_base, 2),
            tax_new_total=round(batch_tax_new, 2),
            tax_delta_total=round(batch_tax_new - batch_tax_base, 2),
            tax_growth_pct=round((batch_tax_new - batch_tax_base) / batch_tax_base * 100, 1),
        ),
        entries=entries_dict,
        sales_tax=dict(
            amz_gen_rate_pct=round(SALES_TAX_SUMMARY['amz_gen_rate'] * 100, 3),
            amz_dia_rate_pct=round(SALES_TAX_SUMMARY['amz_dia_rate'] * 100, 3),
            amz_diaper_saving_pp=round((SALES_TAX_SUMMARY['amz_gen_rate'] - SALES_TAX_SUMMARY['amz_dia_rate']) * 100, 3),
            trig_states=SALES_TAX_SUMMARY['trig_states'],
            not_trig_states=[s['st'] for s in STATE_RESULTS if not s['nexus_triggered']],
            trig_order_share_pct=round(SALES_TAX_SUMMARY['trig_order_share'] * 100, 1),
            shop_gen_rate_pct=round(SALES_TAX_SUMMARY['shop_gen_rate'] * 100, 3),
            shop_dia_rate_pct=round(SALES_TAX_SUMMARY['shop_dia_rate'] * 100, 3),
            shopify_sales12_total=sum(s['shopify_sales12'] for s in STATE_RESULTS),
            shopify_orders12_total=sum(s['shopify_orders12'] for s in STATE_RESULTS),
        ),
        alert_groups=dict(
            red=[x['sku'] for x in SKU_RESULTS if x['alert'] == '红色预警'],
            yellow=[x['sku'] for x in SKU_RESULTS if x['alert'] == '黄色预警'],
            green=[x['sku'] for x in SKU_RESULTS if x['alert'] == '绿色安全'],
        ),
        hike_required_skus=[x['sku'] for x in SKU_RESULTS if x['req_hike_pct'] > 0],
        fm02_consolidation=FM_CONSOLIDATION,
        skus=skus_dict,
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
    print('batch_totals=', json.dumps(stats['batch_totals'], ensure_ascii=False))
    print('alert_groups=', json.dumps(stats['alert_groups'], ensure_ascii=False))
    print('hike_required=', stats['hike_required_skus'])
    print('sales_tax=', json.dumps(stats['sales_tax'], ensure_ascii=False))


if __name__ == '__main__':
    main()
