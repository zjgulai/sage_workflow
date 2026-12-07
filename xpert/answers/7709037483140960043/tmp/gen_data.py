#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037483140960043 测算本地补贴成本（P2 meta_hit=false）
场景：棉朵BloomBaby 2026 H2 全渠道本地补贴专项全口径成本测算
覆盖国内直营店 SH-S01 / CD-S01 + 天猫官方旗舰店 / 京东自营POP / 微信小程序私域
+ 跨境 Amazon US / Amazon DE / Mercado Libre MX（统一 CNY 汇总，固定汇率 USD/CNY=7.10、
EUR/CNY=7.80、MXN/CNY=0.41）。
产出：attachments 5份 + deliverables 1份（6个工作表，含真实 Excel 公式）+ tmp/stats.json。
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all, HDR_FONT, HDR_FILL  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037483140960043'
PERIOD = '2026-07-01 ~ 2026-12-31'
SETTLE_DATE = '2026-12-31'

FX = {'CNY': 1.00, 'USD': 7.10, 'EUR': 7.80, 'MXN': 0.41}
VAT_RATE = {'CN': 0.13, 'US': 0.00, 'DE': 0.19, 'MX': 0.16}


def eround(val, n=2):
    """与 Excel ROUND(val, n) 严格一致的四舍五入（远离零进位）。"""
    d = Decimal(repr(float(val)))
    q = Decimal('1') if n == 0 else Decimal('1.' + '0' * n)
    if d >= 0:
        return float(d.quantize(q, rounding=ROUND_HALF_UP))
    return -float((-d).quantize(q, rounding=ROUND_HALF_UP))


# ============================================================
# 主数据定义（全部为原始业务输入；衍生指标由脚本与 Excel 公式共同复算）
# ============================================================
CHANNELS = [
    dict(channel='SH-S01', market='国内', sub_market='国内线下', currency='CNY', reg='CN',
         desc='上海静安旗舰店（线下直营，同城消费券联动）'),
    dict(channel='CD-S01', market='国内', sub_market='国内线下', currency='CNY', reg='CN',
         desc='成都春熙旗舰店（线下直营，门店亲子节立减）'),
    dict(channel='天猫官方旗舰店', market='国内', sub_market='国内电商', currency='CNY', reg='CN',
         desc='天猫品牌官方旗舰店（品类券 + 双11百亿补贴）'),
    dict(channel='京东自营/POP', market='国内', sub_market='国内电商', currency='CNY', reg='CN',
         desc='京东母婴自营/POP联合满减渠道'),
    dict(channel='微信小程序私域', market='国内', sub_market='国内私域', currency='CNY', reg='CN',
         desc='棉朵BloomBaby会员小程序私域渠道'),
    dict(channel='Amazon US', market='跨境', sub_market='跨境北美', currency='USD', reg='US',
         desc='美国站自营+FBA（Prime专享券 + 黑五LD叠加）'),
    dict(channel='Amazon DE', market='跨境', sub_market='跨境欧洲', currency='EUR', reg='DE',
         desc='德国站自营+FBA（19% VAT价内税制）'),
    dict(channel='Mercado Libre MX', market='跨境', sub_market='跨境拉美', currency='MXN', reg='MX',
         desc='墨西哥站本地Full仓（16% IVA不可冲减税制）'),
]

CAMPAIGNS = [
    dict(cmp='CMP-01', name='静安育儿同城消费券联动', channel='SH-S01', market='国内',
         period='2026-07~2026-12', months=['2026-07', '2026-08', '2026-09', '2026-10', '2026-11', '2026-12'],
         currency='CNY', reg='CN', tool='同城政府/商圈联动满减券', pshare=0.30, proc_fee=0.00,
         fixed_slot=0.00, clawback=1.00, tax_mode='可抵减销项',
         bill_status='已对账确认', bill_note='静安商圈月度核销账单全额冲抵30%',
         tax_note='门店同票价内直降开票，品牌承担部分直接抵减13%销项税基'),
    dict(cmp='CMP-02', name='春熙亲子节门店立减券', channel='CD-S01', market='国内',
         period='2026-08~2026-12', months=['2026-08', '2026-09', '2026-10', '2026-11', '2026-12'],
         currency='CNY', reg='CN', tool='直营门店专享立减券', pshare=0.00, proc_fee=0.00,
         fixed_slot=0.00, clawback=1.00, tax_mode='可抵减销项',
         bill_status='已对账确认', bill_note='品牌100%自主承担，收银POS系统整单冲正',
         tax_note='门店POS价内直降，100%抵减13%销项税基'),
    dict(cmp='CMP-03', name='天猫育儿品牌品类券', channel='天猫官方旗舰店', market='国内',
         period='2026-07~2026-10', months=['2026-07', '2026-08', '2026-09', '2026-10'],
         currency='CNY', reg='CN', tool='平台联合品类满减券', pshare=0.25, proc_fee=0.00,
         fixed_slot=0.00, clawback=0.80, tax_mode='可抵减销项',
         bill_status='已对账确认', bill_note='天猫母婴亲子节联合出资25%，整单退回冲正但拆单耗损20%',
         tax_note='店铺优惠券随同票折让开票，抵减13%销项税基'),
    dict(cmp='CMP-04', name='天猫双11百亿补贴直降', channel='天猫官方旗舰店', market='国内',
         period='2026-11~2026-11', months=['2026-11'],
         currency='CNY', reg='CN', tool='官方百亿补贴联合直降', pshare=0.40, proc_fee=0.00,
         fixed_slot=0.00, clawback=0.80, tax_mode='6%服务专票抵扣',
         bill_status='已对账确认', bill_note='平台出资40%，品牌60%补贴以平台推广服务费账扣结算',
         tax_note='平台按原价确认商家销项13%并就扣款开具6%现代服务专票，产生税盾漏损'),
    dict(cmp='CMP-05', name='京东母婴联合满减券', channel='京东自营/POP', market='国内',
         period='2026-09~2026-12', months=['2026-09', '2026-10', '2026-11', '2026-12'],
         currency='CNY', reg='CN', tool='采销联合满减与价保券', pshare=0.35, proc_fee=0.00,
         fixed_slot=0.00, clawback=0.50, tax_mode='6%服务专票抵扣',
         bill_status='已对账确认(含价保条款)', bill_note='协议出资35%；跨品类凑单退货仅50%品牌券可冲回',
         tax_note='采销返利/账扣模式仅获6%现代服务专票进项抵扣，存在7pp税率差额漏损'),
    dict(cmp='CMP-06', name='小程序会员阶梯满减券', channel='微信小程序私域', market='国内',
         period='2026-07~2026-12', months=['2026-07', '2026-08', '2026-09', '2026-10', '2026-11', '2026-12'],
         currency='CNY', reg='CN', tool='私域小程序阶梯立减券', pshare=0.00, proc_fee=0.00,
         fixed_slot=0.00, clawback=0.80, tax_mode='可抵减销项',
         bill_status='已对账确认', bill_note='品牌100%自担，微信支付通道费0.60%含于常规佣金口径',
         tax_note='小程序自开折后发票，品牌补贴100%抵减13%销项税基'),
    dict(cmp='CMP-07', name='Amazon US Prime专享券', channel='Amazon US', market='跨境',
         period='2026-07~2026-10', months=['2026-07', '2026-08', '2026-09', '2026-10'],
         currency='USD', reg='US', tool='Prime Exclusive Coupon', pshare=0.00, proc_fee=0.60,
         fixed_slot=0.00, clawback=0.00, tax_mode='不可抵减销项',
         bill_status='已对账确认', bill_note='品牌100%承担面额+$0.60/单核销费；退货不退券且不退核销费',
         tax_note='美国销售税由平台代收代缴(品牌VAT=0%)，无VAT税盾可抵减'),
    dict(cmp='CMP-08', name='Amazon US黑五LD+券叠加', channel='Amazon US', market='跨境',
         period='2026-11~2026-12', months=['2026-11', '2026-12'],
         currency='USD', reg='US', tool='Lightning Deal+Coupon叠加', pshare=0.20, proc_fee=0.60,
         fixed_slot=300.00, clawback=0.00, tax_mode='不可抵减销项',
         bill_status='已对账确认(含固定坑位费)', bill_note='平台补贴20%+固定LD坑位费$300不可退+$0.60/单核销费+退货零冲回',
         tax_note='美国销售税由平台代收代缴(品牌VAT=0%)，无VAT税盾可抵减'),
    dict(cmp='CMP-09', name='Amazon DE Prime育儿专享券', channel='Amazon DE', market='跨境',
         period='2026-09~2026-12', months=['2026-09', '2026-10', '2026-11', '2026-12'],
         currency='EUR', reg='DE', tool='Prime Coupon (DE站)', pshare=0.20, proc_fee=0.50,
         fixed_slot=0.00, clawback=0.00, tax_mode='可抵减销项',
         bill_status='已对账确认', bill_note='平台补贴20%+€0.50/单核销费；退货不退券与核销费',
         tax_note='德国19% VAT价内折扣按折后价申报OSS，品牌补贴享有19% VAT税盾抵减'),
    dict(cmp='CMP-10', name='Mercado Libre MX Buen Fin满减', channel='Mercado Libre MX', market='跨境',
         period='2026-11~2026-12', months=['2026-11', '2026-12'],
         currency='MXN', reg='MX', tool='Buen Fin Full联合满减', pshare=0.30, proc_fee=0.00,
         fixed_slot=0.00, clawback=0.00, tax_mode='不可抵减销项',
         bill_status='已对账确认(全价IVA口径)', bill_note='平台出资30%；Full仓退货补贴100%不可追回且拆封折损极高',
         tax_note='墨西哥税局按原价预扣16% IVA且满减不冲减税基，形成16% IVA税盾漏损'),
]

# 24条 SKU×活动明细原始输入
# (line_id, cmp, sku, name, cat, price, cogs, comm, outb, face, fixed_alloc,
#  issued, redeemed, ret, revship, scrap, reason_weights=(质尺,套利,破损,无理由))
RAW_LINES = [
    ('LINE-01', 'CMP-01', 'BB-1000', '轻便婴儿车', '出行', 1399.0, 560.0, 0.000, 15.0, 200.0, 0.0,
     320, 264, 5, 20.0, 0.10, (2, 0, 1, 2)),
    ('LINE-02', 'CMP-01', 'CS-200', '提篮式安全座椅', '出行', 989.0, 385.0, 0.000, 12.0, 150.0, 0.0,
     280, 230, 4, 18.0, 0.10, (2, 0, 1, 1)),
    ('LINE-03', 'CMP-02', 'MB-300', '新生儿提篮', '出行', 829.0, 295.0, 0.000, 10.0, 100.0, 0.0,
     300, 246, 5, 15.0, 0.12, (2, 0, 1, 2)),
    ('LINE-04', 'CMP-02', 'CM-90', '护脊婴儿床垫90×190', '家居', 699.0, 248.0, 0.000, 18.0, 90.0, 0.0,
     250, 205, 5, 22.0, 0.15, (2, 0, 1, 2)),
    ('LINE-05', 'CMP-03', 'BS-4P', '婴儿床品4件套', '家居', 289.0, 86.0, 0.050, 9.0, 40.0, 0.0,
     3200, 1920, 96, 14.0, 0.18, (32, 24, 12, 28)),
    ('LINE-06', 'CMP-03', 'FM-02', '辅食料理机', '喂养', 499.0, 172.0, 0.050, 12.0, 70.0, 0.0,
     2000, 1160, 70, 18.0, 0.25, (18, 20, 14, 18)),
    ('LINE-07', 'CMP-03', 'SW-01', '防惊跳睡袋', '家居', 199.0, 62.0, 0.050, 8.0, 30.0, 0.0,
     4000, 2480, 124, 12.0, 0.20, (44, 30, 14, 36)),
    ('LINE-08', 'CMP-04', 'NB-Pull', '拉拉裤NB', '消耗品', 89.0, 41.0, 0.050, 6.0, 42.0, 0.0,
     12000, 5400, 378, 10.0, 0.40, (92, 136, 48, 102)),
    ('LINE-09', 'CMP-04', 'NB-DB01', '纸尿裤日用NB', '消耗品', 72.0, 33.0, 0.050, 6.0, 34.0, 0.0,
     14000, 6580, 460, 10.0, 0.40, (112, 166, 58, 124)),
    ('LINE-10', 'CMP-04', 'BF-150', '防胀气奶瓶150ml', '喂养', 66.0, 28.0, 0.050, 6.0, 32.0, 0.0,
     8000, 3600, 288, 10.0, 0.35, (68, 102, 40, 78)),
    ('LINE-11', 'CMP-05', 'PT-03', '恒温水壶1.5L', '喂养', 239.0, 72.0, 0.060, 10.0, 45.0, 0.0,
     2600, 1560, 94, 14.0, 0.25, (24, 32, 16, 22)),
    ('LINE-12', 'CMP-05', 'TP-02', '婴儿体温计额温枪', '健康', 215.0, 66.0, 0.060, 8.0, 40.0, 0.0,
     3000, 1740, 104, 12.0, 0.30, (28, 34, 18, 24)),
    ('LINE-13', 'CMP-06', 'BS-300', '二类婴儿洗发沐浴', '洗护', 69.0, 17.0, 0.006, 7.0, 10.0, 0.0,
     5000, 4100, 102, 10.0, 0.45, (26, 16, 22, 38)),
    ('LINE-14', 'CMP-06', 'CM-50', '护臀膏50ml', '洗护', 59.0, 13.0, 0.006, 6.0, 8.0, 0.0,
     4500, 3780, 76, 9.0, 0.45, (18, 12, 18, 28)),
    ('LINE-15', 'CMP-06', 'TK-100', '早教积木100pcs', '玩具', 179.0, 52.0, 0.006, 10.0, 25.0, 0.0,
     2200, 1760, 53, 12.0, 0.20, (14, 10, 11, 18)),
    ('LINE-16', 'CMP-07', 'CS-200', '提篮式安全座椅', '出行', 139.0, 67.0, 0.150, 11.5, 18.0, 0.0,
     1600, 880, 79, 15.0, 0.18, (26, 14, 15, 24)),
    ('LINE-17', 'CMP-07', 'FM-02', '辅食料理机', '喂养', 69.0, 27.5, 0.150, 6.8, 10.0, 0.0,
     2200, 1144, 92, 9.5, 0.25, (28, 18, 20, 26)),
    ('LINE-18', 'CMP-07', 'SW-01', '防惊跳睡袋', '家居', 27.9, 8.9, 0.150, 4.5, 4.0, 0.0,
     3000, 1620, 113, 6.2, 0.20, (42, 18, 15, 38)),
    # CMP-08 固定坑位费 $300 按核销件数2:1分摊为 $200 / $100
    ('LINE-19', 'CMP-08', 'BB-1000', '轻便婴儿车', '出行', 199.0, 100.0, 0.150, 18.0, 55.0, 200.0,
     900, 420, 55, 22.0, 0.25, (16, 18, 9, 12)),
    ('LINE-20', 'CMP-08', 'MB-300', '新生儿提篮', '出行', 119.0, 52.0, 0.150, 13.0, 35.0, 100.0,
     600, 210, 27, 16.0, 0.22, (8, 9, 4, 6)),
    ('LINE-21', 'CMP-09', 'BB-1100', '双人折叠婴儿车', '出行', 279.0, 138.0, 0.150, 21.0, 35.0, 0.0,
     500, 285, 23, 25.0, 0.15, (8, 4, 4, 7)),
    ('LINE-22', 'CMP-09', 'BS-4P', '婴儿床品4件套', '家居', 39.9, 12.2, 0.150, 5.2, 6.0, 0.0,
     1800, 1044, 73, 6.8, 0.22, (24, 12, 11, 26)),
    ('LINE-23', 'CMP-10', 'SC-250', '吸管杯250ml', '喂养', 269.0, 78.0, 0.175, 45.0, 60.0, 0.0,
     2400, 1200, 156, 52.0, 0.45, (42, 46, 32, 36)),
    ('LINE-24', 'CMP-10', 'TK-100', '早教积木100pcs', '玩具', 499.0, 158.0, 0.175, 62.0, 110.0, 0.0,
     1600, 768, 96, 68.0, 0.35, (28, 26, 20, 22)),
]

CMP_MAP = {c['cmp']: c for c in CAMPAIGNS}
CH_MAP = {c['channel']: c for c in CHANNELS}


def split_monthly(total_qty, months, line_idx):
    """确定性把核销件数分摊到活动所属月份，严禁自旋循环，保证加总严格等于 total_qty。"""
    n = len(months)
    if n == 1:
        return [(months[0], total_qty)]
    weights = [10 + ((line_idx * 7 + i * 5) % 9) for i in range(n)]
    wsum = sum(weights)
    out = []
    acc = 0
    for i, m in enumerate(months):
        if i == n - 1:
            q = total_qty - acc
        else:
            q = int(total_qty * weights[i] / wsum)
            acc += q
        out.append((m, q))
    assert sum(q for _, q in out) == total_qty
    return out


def eval_line(raw, d_red=0.0, d_ret=0.0, fx_mult=1.0):
    (lid, cmp_id, sku, name, cat, price, cogs, comm, outb, face, fixed_alloc,
     issued, red0, ret0, revship, scrap, reason_tuple) = raw
    c = CMP_MAP[cmp_id]
    cur = c['currency']
    reg = c['reg']
    mkt = c['market']
    fx = FX[cur] * (fx_mult if mkt == '跨境' else 1.0)
    vat = VAT_RATE[reg]
    pshare = c['pshare']
    bshare = 1.0 - pshare
    proc = c['proc_fee']
    claw = c['clawback']
    tax_mode = c['tax_mode']

    red_rate = min(1.0, max(0.0, red0 / issued + d_red))
    ret_rate = min(1.0, max(0.0, ret0 / red0 + d_ret))
    red = int(eround(issued * red_rate, 0))
    ret = int(eround(red * ret_rate, 0))
    unred = issued - red
    net = red - ret

    issued_cny = eround(issued * face * fx, 2)
    red_cny = eround(red * face * fx, 2)
    breakage_cny = eround(unred * face * fx, 2)
    plat_net_cny = eround(net * face * pshare * fx, 2)
    plat_red_cny = eround(red * face * pshare * fx, 2)
    brand_gross_cny = eround(red * face * bshare * fx, 2)
    eff_sub_cny = eround(net * face * bshare * fx, 2)
    proc_fee_cny = eround(red * proc * fx, 2)
    fixed_cny = eround(fixed_alloc * fx, 2)
    explicit_cny = eround(eff_sub_cny + proc_fee_cny + fixed_cny, 2)

    irrev_cny = eround(ret * face * bshare * (1.0 - claw) * fx, 2)
    ret_brand_total = eround(ret * face * bshare * fx, 2)
    claw_rec_cny = eround(ret_brand_total - irrev_cny, 2)
    rev_cost_cny = eround(ret * (revship + scrap * cogs) * fx, 2)
    implicit_cny = eround(irrev_cny + rev_cost_cny, 2)

    if tax_mode == '可抵减销项':
        vat_adj_cny = -eround(eff_sub_cny / (1.0 + vat) * vat, 2)
        tax_leak_cny = 0.0
    elif tax_mode == '6%服务专票抵扣':
        vat_adj_cny = -eround(eff_sub_cny / 1.06 * 0.06, 2)
        theo_shield = eround(eff_sub_cny / (1.0 + vat) * vat, 2)
        tax_leak_cny = eround(theo_shield + vat_adj_cny, 2)
    else:
        vat_adj_cny = 0.0
        tax_leak_cny = eround(eff_sub_cny / (1.0 + vat) * vat, 2)

    pretax_cny = eround(explicit_cny + implicit_cny, 2)
    aftertax_cny = eround(pretax_cny + vat_adj_cny, 2)
    inc_gmv_cny = eround(net * price * fx, 2)
    ex_gmv_cny = eround(inc_gmv_cny / (1.0 + vat), 2)
    base_gp_cny = eround(net * (price / (1.0 + vat) * (1.0 - comm) - cogs - outb) * fx, 2)
    post_gp_cny = eround(base_gp_cny - aftertax_cny, 2)

    return dict(
        lid=lid, cmp=cmp_id, channel=c['channel'], market=mkt, sku=sku, name=name, cat=cat,
        currency=cur, reg=reg, fx=fx, price=price, cogs=cogs, comm=comm, outb=outb,
        face=face, pshare=pshare, bshare=bshare, proc=proc, fixed_alloc=fixed_alloc,
        claw=claw, revship=revship, scrap=scrap, vat=vat, tax_mode=tax_mode,
        issued=issued, red=red, unred=unred, ret=ret, net=net,
        red_rate_qty=red / issued if issued else 0.0,
        ret_rate_qty=ret / red if red else 0.0,
        issued_cny=issued_cny, red_cny=red_cny, breakage_cny=breakage_cny,
        plat_net_cny=plat_net_cny, plat_red_cny=plat_red_cny,
        brand_gross_cny=brand_gross_cny, eff_sub_cny=eff_sub_cny,
        proc_fee_cny=proc_fee_cny, fixed_cny=fixed_cny, explicit_cny=explicit_cny,
        claw_rec_cny=claw_rec_cny, irrev_cny=irrev_cny, rev_cost_cny=rev_cost_cny,
        implicit_cny=implicit_cny, vat_adj_cny=vat_adj_cny, tax_leak_cny=tax_leak_cny,
        pretax_cny=pretax_cny, aftertax_cny=aftertax_cny,
        inc_gmv_cny=inc_gmv_cny, ex_gmv_cny=ex_gmv_cny,
        base_gp_cny=base_gp_cny, post_gp_cny=post_gp_cny,
        reason_tuple=reason_tuple,
    )


def agg_rows(rows):
    fields = [
        'issued', 'red', 'unred', 'ret', 'net',
        'issued_cny', 'red_cny', 'breakage_cny', 'plat_net_cny', 'plat_red_cny',
        'brand_gross_cny', 'eff_sub_cny', 'proc_fee_cny', 'fixed_cny', 'explicit_cny',
        'claw_rec_cny', 'irrev_cny', 'rev_cost_cny', 'implicit_cny',
        'vat_adj_cny', 'tax_leak_cny', 'pretax_cny', 'aftertax_cny',
        'inc_gmv_cny', 'ex_gmv_cny', 'base_gp_cny', 'post_gp_cny',
    ]
    out = {f: eround(sum(r[f] for r in rows), 2) if f.endswith('_cny') else sum(r[f] for r in rows)
           for f in fields}
    out['red_rate_amt'] = out['red_cny'] / out['issued_cny'] if out['issued_cny'] else 0.0
    out['red_rate_qty'] = out['red'] / out['issued'] if out['issued'] else 0.0
    out['ret_rate'] = out['ret'] / out['red'] if out['red'] else 0.0
    out['implicit_share'] = out['implicit_cny'] / out['aftertax_cny'] if out['aftertax_cny'] else 0.0
    out['net_margin_pct'] = out['post_gp_cny'] / out['ex_gmv_cny'] if out['ex_gmv_cny'] else 0.0
    out['fee_ratio_pct'] = out['aftertax_cny'] / out['inc_gmv_cny'] if out['inc_gmv_cny'] else 0.0
    # 盈亏平衡封闭解（COST-07）：临界补贴倍数 alpha* 与临界退货率 r*
    denom_alpha = out['eff_sub_cny'] + out['vat_adj_cny'] + out['irrev_cny']
    numer_alpha = out['base_gp_cny'] - out['rev_cost_cny'] - out['proc_fee_cny'] - out['fixed_cny']
    out['alpha_be'] = numer_alpha / denom_alpha if denom_alpha else 0.0
    if out['net'] > 0 and out['ret'] > 0 and out['red'] > 0:
        a_avg = (out['base_gp_cny'] - out['eff_sub_cny'] - out['vat_adj_cny']) / out['net']
        b_avg = (out['irrev_cny'] + out['rev_cost_cny']) / out['ret']
        c_fix = out['proc_fee_cny'] + out['fixed_cny']
        r_star = (out['red'] * a_avg - c_fix) / (out['red'] * (a_avg + b_avg))
    else:
        r_star = 0.0
    out['r_star'] = r_star
    out['ret_buffer_pp'] = (r_star - out['ret_rate']) * 100.0
    if out['post_gp_cny'] < 0:
        out['health'] = '红色熔断(亏损倒挂)'
    elif out['net_margin_pct'] < 0.08 or out['fee_ratio_pct'] >= 0.22:
        out['health'] = '黄色预警(薄利/高费)'
    else:
        out['health'] = '绿色健康'
    return out


def write_table(wb, sheet_name, title, headers, rows, widths, num_fmts=None):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    if num_fmts:
        for r in range(3, 3 + len(rows)):
            for col_idx, fmt in num_fmts.items():
                ws.cell(row=r, column=col_idx).number_format = fmt
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 5 份原始输入附件生成
# ============================================================
def generate_attachments(base_lines):
    # ---------- 附件01 全渠道活动主档与SKU经济参数 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    cmp_rows = [
        [c['cmp'], c['name'], c['channel'], c['market'], c['period'], c['currency'],
         FX[c['currency']], c['tool'], c['pshare'], 1.0 - c['pshare'], c['proc_fee'],
         c['fixed_slot'], c['clawback'], VAT_RATE[c['reg']], c['tax_mode']]
        for c in CAMPAIGNS
    ]
    write_table(wb, '活动主档', f'2026 H2 全渠道本地补贴活动主档（{PERIOD}，共10项活动）',
                ['活动编码', '活动名称', '渠道', '市场归属', '活动周期', '原币种', '固定汇率',
                 '补贴工具', '平台出资比例', '品牌出资比例', '单张核销费_原币',
                 '固定坑位费_原币', '退货可追回率', 'VAT_IVA税率', 'VAT抵扣方式'],
                cmp_rows,
                [10, 28, 18, 10, 18, 8, 10, 24, 14, 14, 16, 16, 14, 12, 18],
                {7: '0.00', 9: '0.0%', 10: '0.0%', 11: '0.00', 12: '#,##0.00', 13: '0.0%', 14: '0.0%'})

    sku_rows = [
        [r['lid'], r['cmp'], r['channel'], r['sku'], r['name'], r['cat'], r['currency'],
         r['price'], r['cogs'], r['comm'], r['outb'], r['face']]
        for r in base_lines
    ]
    write_table(wb, 'SKU活动经济参数', 'SKU×活动经济参数与单件面额明细（共24条）',
                ['明细行号', '活动编码', '渠道', 'SKU编码', '商品名称', '一级品类', '原币种',
                 '原售价_原币', '单件落地成本_原币', '常规佣金率', '正向履约费_原币', '单件补贴面额_原币'],
                sku_rows,
                [10, 10, 18, 10, 22, 10, 8, 14, 18, 12, 16, 18],
                {8: '#,##0.00', 9: '#,##0.00', 10: '0.0%', 11: '#,##0.00', 12: '#,##0.00'})

    ch_rows = [
        [ch['channel'], ch['market'], ch['sub_market'], ch['currency'], FX[ch['currency']],
         VAT_RATE[ch['reg']], ch['desc']]
        for ch in CHANNELS
    ]
    write_table(wb, '汇率与渠道口径', '全渠道固定汇率锚与税区口径（CNY统一汇总基准）',
                ['渠道', '市场归属', '细分市场', '原币种', '固定汇率锚', '当地VAT_IVA税率', '渠道说明'],
                ch_rows, [18, 10, 12, 8, 12, 16, 54],
                {5: '0.00', 6: '0.0%'})
    wb.save(os.path.join(ATT, '附件01_全渠道活动主档与SKU经济参数.xlsx'))

    # ---------- 附件02 补贴发放核销与沉淀流水 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sum_rows = [
        [r['lid'], r['cmp'], r['channel'], r['sku'], r['name'], r['currency'],
         r['face'], r['issued'], r['red'], r['unred'], r['red_rate_qty']]
        for r in base_lines
    ]
    write_table(wb, 'SKU活动发放核销汇总', '2026 H2 补贴券发放、核销与未核销沉淀件数汇总（24条明细）',
                ['明细行号', '活动编码', '渠道', 'SKU编码', '商品名称', '原币种',
                 '单件补贴面额_原币', '发放预算件数', '核销成交件数', '未核销失效件数', '件数核销率'],
                sum_rows, [10, 10, 18, 10, 22, 8, 18, 14, 14, 16, 12],
                {7: '#,##0.00', 8: '#,##0', 9: '#,##0', 10: '#,##0', 11: '0.00%'})

    monthly_rows = []
    for idx, r in enumerate(base_lines):
        c = CMP_MAP[r['cmp']]
        splits = split_monthly(r['red'], c['months'], idx)
        for m, q in splits:
            monthly_rows.append([r['lid'], r['cmp'], r['channel'], r['sku'], m, q,
                                 r['currency'], r['face'], eround(q * r['face'], 2)])
    write_table(wb, '月度核销分布明细', '2026-07~2026-12 月度核销流水（按明细行加总严格等于核销成交件数）',
                ['明细行号', '活动编码', '渠道', 'SKU编码', '核销月份', '当月核销件数',
                 '原币种', '单件面额_原币', '当月核销总面额_原币'],
                monthly_rows, [10, 10, 18, 10, 10, 14, 8, 14, 20],
                {6: '#,##0', 8: '#,##0.00', 9: '#,##0.00'})

    write_table(wb, '核销与沉淀口径', '核销率与未核销沉淀释放口径说明',
                ['口径项', '公式/定义', '会计处理说明'], [
                    ['件数核销率', '核销成交件数 ÷ 发放预算件数', '衡量各SKU单券转化效率'],
                    ['金额综合核销率', 'Σ(核销成交件数×面额×汇率) ÷ Σ(发放预算件数×面额×汇率)', '全盘预算消化率基准口径'],
                    ['未核销沉淀释放', '(发放预算件数 - 核销成交件数) × 单件补贴面额 × 汇率', '活动到期未用完自动释放回预算池，不计入实际补贴支出'],
                    ['固定活动坑位费', '如CMP-08黑五LD固定坑位费$300', '活动锁定刚性支出，不随未核销或退货释放'],
                ], [20, 48, 52])
    wb.save(os.path.join(ATT, '附件02_补贴发放核销与沉淀流水.xlsx'))

    # ---------- 附件03 退货明细与逆向履约成本台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ret_rows = [
        [r['lid'], r['cmp'], r['channel'], r['sku'], r['name'], r['currency'],
         r['red'], r['ret'], r['ret_rate_qty'], r['claw'], r['revship'], r['scrap']]
        for r in base_lines
    ]
    write_table(wb, 'SKU活动退货与折损明细', '2026 H2 补贴核销订单退货件数与逆向履约参数（24条明细）',
                ['明细行号', '活动编码', '渠道', 'SKU编码', '商品名称', '原币种',
                 '核销成交件数', '退货件数', '实际退货率', '退货补贴可追回率',
                 '单件逆向物流处理费_原币', '拆封报废折损率'],
                ret_rows, [10, 10, 18, 10, 22, 8, 14, 12, 12, 16, 22, 16],
                {7: '#,##0', 8: '#,##0', 9: '0.00%', 10: '0.0%', 11: '#,##0.00', 12: '0.0%'})

    reason_names = ['尺码/质感不符', '恶意凑单退主品', '物流破损/延迟', '未拆封无理由退货']
    reason_rows = []
    for r in base_lines:
        assert sum(r['reason_tuple']) == r['ret']
        for rname, rq in zip(reason_names, r['reason_tuple']):
            note = '凑单退货导致品牌已贴补贴部分无法冲回' if (rname == '恶意凑单退主品' and r['claw'] < 1.0) else \
                   ('跨境退货平台100%不退品牌券' if r['claw'] == 0.0 else '按渠道规则处理')
            reason_rows.append([r['lid'], r['cmp'], r['channel'], r['sku'], rname, rq,
                                1.0 - r['claw'], note])
    write_table(wb, '退货原因分项流水', '退货原因分项明细（加总严格等于退货件数，共96条）',
                ['明细行号', '活动编码', '渠道', 'SKU编码', '退货原因分类', '退货件数',
                 '不可逆券损比例', '券损与履约备注'],
                reason_rows, [10, 10, 18, 10, 18, 12, 16, 44],
                {6: '#,##0', 7: '0.0%'})

    write_table(wb, '退货与券损口径', '退货不可逆券损与逆向履约口径',
                ['口径项', '公式/定义', '说明'], [
                    ['净成交件数', '核销成交件数 - 退货件数', '形成有效净GMV与基准毛利的实销件数'],
                    ['品牌有效显性补贴', '净成交件数 × 单件补贴面额 × 品牌出资比例 × 汇率', '留存有效订单对应的显性补贴'],
                    ['退货冲正收回', '退货件数 × 单件补贴面额 × 品牌出资比例 × 可追回率 × 汇率', '门店POS或平台整单退货返还的额度，不计成本'],
                    ['退货不可逆券损', '退货件数 × 单件补贴面额 × 品牌出资比例 × (1 - 可追回率) × 汇率', '已承担却未能收回的补贴沉没成本，计入隐性成本'],
                    ['逆向物流与拆封折损', '退货件数 × (单件逆向物流处理费 + 拆封报废折损率 × 单件落地成本) × 汇率', '含退货头程/仓配检测及拆封损毁，计入隐性履约成本'],
                ], [22, 64, 42])
    wb.save(os.path.join(ATT, '附件03_退货明细与逆向履约成本台账.xlsx'))

    # ---------- 附件04 平台分摊账单与税负结算规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bill_rows = [
        [c['cmp'], c['name'], c['channel'], c['currency'], c['pshare'], 1.0 - c['pshare'],
         c['proc_fee'], c['fixed_slot'], c['clawback'], c['bill_status'], c['bill_note']]
        for c in CAMPAIGNS
    ]
    write_table(wb, '平台分摊与手续费账单', '平台联合出资比例与手续费结算账单核对表（10项活动）',
                ['活动编码', '活动名称', '渠道', '原币种', '平台协议出资比例', '品牌出资比例',
                 '单张核销手续费_原币', '固定坑位费_原币', '退货可追回率', '对账状态', '账单核算备注'],
                bill_rows, [10, 28, 18, 8, 16, 14, 18, 16, 14, 20, 48],
                {5: '0.0%', 6: '0.0%', 7: '0.00', 8: '#,##0.00', 9: '0.0%'})

    tax_rows = [
        [c['cmp'], c['channel'], c['reg'], VAT_RATE[c['reg']], c['tax_mode'],
         '-有效品牌补贴/(1+VAT)×VAT' if c['tax_mode'] == '可抵减销项' else
         ('-有效品牌补贴/1.06×0.06' if c['tax_mode'] == '6%服务专票抵扣' else '0（无VAT税盾）'),
         '0' if c['tax_mode'] == '可抵减销项' else '理论同票VAT税盾 - 实际获得VAT税盾',
         c['tax_note']]
        for c in CAMPAIGNS
    ]
    write_table(wb, '税负与VAT结算规则表', '各活动增值税/VAT/IVA 税盾与漏损核算规则',
                ['活动编码', '渠道', '税区', 'VAT_IVA税率', '补贴税基属性',
                 'VAT税盾抵减公式', 'VAT税盾漏损公式', '税务审计说明'],
                tax_rows, [10, 18, 8, 12, 18, 28, 32, 54],
                {4: '0.0%'})

    write_table(wb, '税负结算原理说明', '四类税区与补贴税基处理规则',
                ['税基属性', '适用活动', '会计与税务机制'], [
                    ['可抵减销项(CN 13% / DE 19%)', 'CMP-01/02/03/06/09', '补贴直接扣减含税售价开票或OSS报税，实际少缴销项VAT，税盾=-有效品牌补贴/(1+VAT)×VAT，税盾漏损=0'],
                    ['6%服务专票抵扣(CN 13%销项 vs 6%进项)', 'CMP-04/05', '商家需按原价确认13%销项税，平台就商家承担补贴部分开具6%现代服务专票抵扣进项，税盾=-有效品牌补贴/1.06×0.06，形成额外7pp税率差额漏损'],
                    ['不可抵减销项(MX 16% IVA)', 'CMP-10', '墨西哥满减按原价预扣16% IVA且平台满减不冲减销项税基，实际获得税盾=0，产生有效补贴×16%/1.16的IVA税盾漏损'],
                    ['US销售税代收(0% VAT)', 'CMP-07/08', '美国站销售税由Amazon代收代缴且报价不含消费税，品牌端VAT税率=0%，税盾与税盾漏损均为0'],
                ], [32, 22, 80])
    wb.save(os.path.join(ATT, '附件04_平台分摊账单与税负结算规则.xlsx'))

    # ---------- 附件05 补贴成本测算口径与盈亏平衡规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['COST-01', '统一汇兑与精度口径',
         '统一汇总币种为CNY。固定汇率：CNY=1.00、USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41。每条SKU×活动明细行先乘以固定汇率折算CNY并用ROUND(...,2)保留两位小数，再通过SUM/SUMIFS自下而上汇总至活动/渠道/总盘，确保分项与总盘零尾差。',
         '严禁改动固定汇率'],
        ['COST-02', '预算占用与显性补贴',
         '未核销沉淀释放=(发放件数-核销件数)×单件面额×汇率，冲回预算池不计成本。显性补贴成本合计=品牌有效显性补贴(净成交件数×面额×品牌出资比例×汇率)+平台核销手续费(核销件数×单张核销费×汇率)+固定活动坑位费(固定坑位费×汇率)。',
         '核销手续费按全部核销单计'],
        ['COST-03', '隐性履约成本拆分',
         '隐性履约成本合计=退货不可逆券损+逆向物流与拆封折损。退货不可逆券损=退货件数×面额×品牌比例×(1-可追回率)×汇率；逆向物流与拆封折损=退货件数×(单件逆向物流费+拆封报废折损率×单件落地成本)×汇率。',
         '可追回补贴不计入成本'],
        ['COST-04', 'VAT/IVA税负与全口径成本',
         '全口径税前成本=显性补贴成本+隐性履约成本。VAT税盾抵减为负数(可抵减销项=-有效补贴/(1+VAT)×VAT；6%专票=-有效补贴/1.06×0.06；不可抵减/US=0)。全口径税后净成本=全口径税前成本+VAT税盾抵减。税盾漏损=理论同票VAT税盾-实际税盾。',
         '退货不可逆券损不享受VAT税盾'],
        ['COST-05', '基准毛利与净贡献毛利',
         '补贴前基准毛利=净成交件数×[原售价/(1+VAT)×(1-常规佣金率)-单件落地成本-单件正向履约费]×汇率。补贴后净贡献毛利=补贴前基准毛利-全口径税后净成本。净贡献率=补贴后净贡献毛利÷不含税净成交GMV；全口径费销比=全口径税后净成本÷含税净成交GMV。',
         '严禁与常规采购成本重复扣减'],
        ['COST-06', '活动健康度分级红线',
         '绿色健康：净贡献率≥8.0% 且 全口径费销比<22.0%；黄色预警(薄利/高费)：净贡献毛利≥0 但 (净贡献率<8.0% 或 费销比≥22.0%)；红色熔断(亏损倒挂)：补贴后净贡献毛利<0，须立即停投或重设门槛。',
         '按活动批次与总盘分别判定'],
        ['COST-07', '毛利盈亏平衡边界',
         '① 临界补贴倍数alpha*=(基准毛利-逆向物流折损-核销手续费-固定坑位费)÷(有效品牌补贴+VAT税盾抵减+退货不可逆券损)，alpha*<1代表当前已亏损需压降面额；② 临界退货率r*=(核销件数×A_avg - 固定与核销费)÷[核销件数×(A_avg+B_avg)]，其中A_avg=(基准毛利-有效品牌补贴-VAT税盾)÷净成交件数、B_avg=隐性履约成本÷退货件数；安全垫=r*-实际退货率。',
         '封闭解析解，代入r*净毛利为0'],
        ['COST-08', '三维敏感性压力测试',
         '① 二维敏感性(核销率波动-10pp/基准/+10pp × 退货率冲击基准/+3pp/+5pp)：逐明细行重算核销件数=ROUND(发放×MIN(1,MAX(0,原核销率+Δ核销)),0)、退货件数=ROUND(新核销×MIN(1,MAX(0,原退货率+Δ退货)),0)，固定坑位费不变；② 汇率敏感性：国内CNY固定，跨境三币按Translation口径±3%/±5%同比例重估。',
         '禁止用线性拍脑袋替代逐行重算'],
    ]
    write_table(wb, '成本测算规则总表', '2026 H2 全渠道本地补贴成本测算口径 COST-01~COST-08',
                ['规则编号', '规则名称', '规则正文与计算公式', '审计红线'],
                rules, [12, 22, 108, 28])

    p_rows = [
        [c['cmp'], c['channel'], c['currency'], FX[c['currency']], VAT_RATE[c['reg']],
         c['pshare'], c['proc_fee'], c['fixed_slot'], c['clawback'], c['tax_mode']]
        for c in CAMPAIGNS
    ]
    write_table(wb, '渠道参数速查表', '10项活动核心费率与税制参数速查',
                ['活动编码', '渠道', '原币种', '固定汇率', 'VAT税率', '平台出资',
                 '核销费_原币', '坑位费_原币', '可追回率', 'VAT抵扣方式'],
                p_rows, [10, 18, 8, 10, 10, 10, 12, 12, 10, 18],
                {4: '0.00', 5: '0.0%', 6: '0.0%', 7: '0.00', 8: '#,##0.00', 9: '0.0%'})

    write_table(wb, '交付物字段字典', '《2026H2全渠道本地补贴成本测算台账.xlsx》结构与字段规范',
                ['工作表名', '核心内容', '公式与复算要求'], [
                    ['执行摘要与总盘汇总', '国内/跨境/全渠道总盘KPI与健康度统计', '全部引用渠道成本汇总与活动批次汇总公式'],
                    ['渠道成本汇总', '8渠道+国内/跨境小计+全渠道总计', '全字段使用SUMIFS汇总SKU级成本与毛利明细'],
                    ['活动批次盈亏与平衡点', 'CMP-01~CMP-10盈亏、alpha*倍数与健康判定', '使用SUMIFS汇总明细并用IF公式输出健康度'],
                    ['SKU级成本与毛利明细', 'LINE-01~LINE-24全参数与全指标底稿', '22列衍生指标全部采用Excel ROUND/IF公式'],
                    ['盈亏平衡与敏感性测算', 'r*/alpha*盈亏平衡 + 3×3压力测试 + FX敏感性', '内置24行×9情景明细公式网格与FX动态公式'],
                    ['风险判例与降本建议', '亏损熔断/VAT漏损/高退货/低核销沉淀判例与行动', '引用实算数据并附口径与数据血缘表'],
                ], [24, 48, 56])
    wb.save(os.path.join(ATT, '附件05_补贴成本测算口径与盈亏平衡规则.xlsx'))


# ============================================================
# 交付物工作簿生成（6 Sheet，全实时 Excel 公式）
# ============================================================
def generate_deliverable(base_lines, ch_agg, cmp_agg, grand_agg, dom_agg, xbd_agg, sens_grid, fx_sens):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------- Sheet 4 先规划行号以便跨表引用 ----------
    # Sheet names:
    S_EXEC = '执行摘要与总盘汇总'
    S_CH = '渠道成本汇总'
    S_CMP = '活动批次盈亏与平衡点'
    S_SKU = 'SKU级成本与毛利明细'
    S_SENS = '盈亏平衡与敏感性测算'
    S_RISK = '风险判例与降本建议'

    ws_exec = wb.create_sheet(S_EXEC)
    ws_ch = wb.create_sheet(S_CH)
    ws_cmp = wb.create_sheet(S_CMP)
    ws_sku = wb.create_sheet(S_SKU)
    ws_sens = wb.create_sheet(S_SENS)
    ws_risk = wb.create_sheet(S_RISK)

    # ==========================================================
    # 1. SKU级成本与毛利明细 (Rows 3..26 = LINE-01..24, Row 27 = 合计)
    # ==========================================================
    sku_headers = [
        '明细行号', '活动编码', '渠道', '市场属性', 'SKU编码', '商品名称', '原币种', '固定汇率',
        '原售价_原币', '单件落地成本_原币', '常规佣金率', '正向履约费_原币', '单件面额_原币',
        '平台出资比例', '核销费_原币每单', '固定坑位费_原币', '发放件数', '核销件数', '退货件数',
        '退货可追回率', '逆向物流费_原币', '拆封报废率', 'VAT税率', 'VAT抵扣方式',
        # 公式区 Y(25) .. AX(50)
        '未核销件数', '件数核销率', '净成交件数', '退货率',
        '发放总额_CNY', '已核销总额_CNY', '未核销沉淀释放_CNY',
        '平台出资(净成交)_CNY', '品牌有效显性补贴_CNY', '平台核销手续费_CNY',
        '固定活动坑位费_CNY', '显性补贴成本合计_CNY',
        '退货冲正收回_CNY', '退货不可逆券损_CNY', '逆向物流与折损_CNY', '隐性履约成本合计_CNY',
        'VAT税盾抵减_CNY', 'VAT税盾漏损_CNY', '全口径税前成本_CNY', '全口径税后净成本_CNY',
        '净成交含税GMV_CNY', '净成交不含税GMV_CNY', '补贴前基准毛利_CNY',
        '补贴后净贡献毛利_CNY', '净贡献率', '全口径费销比',
    ]
    write_title(ws_sku, '2026 H2 全渠道本地补贴 SKU×活动成本与毛利明细底稿（24条明细，Y列起为实时公式）', len(sku_headers))
    ws_sku.append(sku_headers)
    style_header(ws_sku, 2, len(sku_headers))

    for idx, r in enumerate(base_lines):
        row_num = 3 + idx
        vals = [
            r['lid'], r['cmp'], r['channel'], r['market'], r['sku'], r['name'], r['currency'], r['fx'],
            r['price'], r['cogs'], r['comm'], r['outb'], r['face'], r['pshare'], r['proc'], r['fixed_alloc'],
            r['issued'], r['red'], r['ret'], r['claw'], r['revship'], r['scrap'], r['vat'], r['tax_mode'],
            # Y..AX live Excel formulas
            f'=Q{row_num}-R{row_num}',
            f'=IFERROR(R{row_num}/Q{row_num},0)',
            f'=R{row_num}-S{row_num}',
            f'=IFERROR(S{row_num}/R{row_num},0)',
            f'=ROUND(Q{row_num}*M{row_num}*H{row_num},2)',
            f'=ROUND(R{row_num}*M{row_num}*H{row_num},2)',
            f'=ROUND(Y{row_num}*M{row_num}*H{row_num},2)',
            f'=ROUND(AA{row_num}*M{row_num}*N{row_num}*H{row_num},2)',
            f'=ROUND(AA{row_num}*M{row_num}*(1-N{row_num})*H{row_num},2)',
            f'=ROUND(R{row_num}*O{row_num}*H{row_num},2)',
            f'=ROUND(P{row_num}*H{row_num},2)',
            f'=ROUND(AG{row_num}+AH{row_num}+AI{row_num},2)',
            f'=ROUND(S{row_num}*M{row_num}*(1-N{row_num})*H{row_num},2)-AL{row_num}',
            f'=ROUND(S{row_num}*M{row_num}*(1-N{row_num})*(1-T{row_num})*H{row_num},2)',
            f'=ROUND(S{row_num}*(U{row_num}+V{row_num}*J{row_num})*H{row_num},2)',
            f'=ROUND(AL{row_num}+AM{row_num},2)',
            f'=IF(X{row_num}="可抵减销项",-ROUND(AG{row_num}/(1+W{row_num})*W{row_num},2),IF(X{row_num}="6%服务专票抵扣",-ROUND(AG{row_num}/1.06*0.06,2),0))',
            f'=IF(X{row_num}="可抵减销项",0,ROUND(AG{row_num}/(1+W{row_num})*W{row_num},2)+AO{row_num})',
            f'=ROUND(AJ{row_num}+AN{row_num},2)',
            f'=ROUND(AQ{row_num}+AO{row_num},2)',
            f'=ROUND(AA{row_num}*I{row_num}*H{row_num},2)',
            f'=ROUND(AS{row_num}/(1+W{row_num}),2)',
            f'=ROUND(AA{row_num}*(I{row_num}/(1+W{row_num})*(1-K{row_num})-J{row_num}-L{row_num})*H{row_num},2)',
            f'=ROUND(AU{row_num}-AR{row_num},2)',
            f'=IFERROR(AV{row_num}/AT{row_num},0)',
            f'=IFERROR(AR{row_num}/AS{row_num},0)',
        ]
        ws_sku.append(vals)

    # Row 27: 合计/综合
    tot_row_sku = ['总计/综合', '-', '全渠道', '-', '24条明细', '-', '-', '-'] + ['-' for _ in range(8)] + [
        '=SUM(Q3:Q26)', '=SUM(R3:R26)', '=SUM(S3:S26)', '-', '-', '-', '-', '-',
        '=SUM(Y3:Y26)', '=IFERROR(R27/Q27,0)', '=SUM(AA3:AA26)', '=IFERROR(S27/R27,0)',
        '=SUM(AC3:AC26)', '=SUM(AD3:AD26)', '=SUM(AE3:AE26)', '=SUM(AF3:AF26)',
        '=SUM(AG3:AG26)', '=SUM(AH3:AH26)', '=SUM(AI3:AI26)', '=SUM(AJ3:AJ26)',
        '=SUM(AK3:AK26)', '=SUM(AL3:AL26)', '=SUM(AM3:AM26)', '=SUM(AN3:AN26)',
        '=SUM(AO3:AO26)', '=SUM(AP3:AP26)', '=SUM(AQ3:AQ26)', '=SUM(AR3:AR26)',
        '=SUM(AS3:AS26)', '=SUM(AT3:AT26)', '=SUM(AU3:AU26)', '=SUM(AV3:AV26)',
        '=IFERROR(AV27/AT27,0)', '=IFERROR(AR27/AS27,0)',
    ]
    ws_sku.append(tot_row_sku)
    style_header(ws_sku, 27, len(sku_headers))
    sku_widths = [10, 10, 18, 8, 10, 18, 8, 9,
                  12, 14, 10, 13, 12, 12, 13, 13, 10, 10, 10, 12, 13, 11, 10, 16,
                  10, 11, 10, 10, 14, 14, 15, 16, 16, 15, 15, 16, 15, 15, 15, 16,
                  14, 14, 16, 16, 16, 16, 16, 16, 11, 12]
    autowidth(ws_sku, sku_widths)
    wrap_all(ws_sku, min_row=2)
    ws_sku.freeze_panes = 'D3'
    for rr in range(3, 28):
        for ci in [8, 9, 10, 12, 13, 15, 16, 21]:
            ws_sku.cell(rr, ci).number_format = '#,##0.00'
        for ci in [11, 14, 20, 22, 23, 26, 28, 49, 50]:
            ws_sku.cell(rr, ci).number_format = '0.00%'
        for ci in [17, 18, 19, 25, 27]:
            ws_sku.cell(rr, ci).number_format = '#,##0'
        for ci in range(29, 49):
            ws_sku.cell(rr, ci).number_format = '#,##0.00'

    # ==========================================================
    # 2. 渠道成本汇总 (Rows 3..7 国内, Row 8 国内小计, Rows 9..11 跨境, Row 12 跨境小计, Row 13 总计)
    # ==========================================================
    ch_headers = [
        '渠道', '市场归属', '原币种', '固定汇率',
        '发放件数', '核销件数', '件数核销率', '退货件数', '退货率', '净成交件数',
        '发放总额_CNY', '已核销总额_CNY', '未核销沉淀释放_CNY', '平台出资(净成交)_CNY',
        '显性补贴成本合计_CNY', '隐性履约成本合计_CNY', 'VAT税盾抵减_CNY', 'VAT税盾漏损_CNY',
        '全口径税后净成本_CNY', '隐性成本占比', '净成交含税GMV_CNY', '净成交不含税GMV_CNY',
        '补贴前基准毛利_CNY', '补贴后净贡献毛利_CNY', '净贡献率', '全口径费销比',
    ]
    write_title(ws_ch, '2026 H2 分渠道本地补贴全口径成本与毛利汇总（CNY，全字段 SUMIFS 自下而上引用明细）', len(ch_headers))
    ws_ch.append(ch_headers)
    style_header(ws_ch, 2, len(ch_headers))

    def build_ch_row(ch_obj, rnum):
        name = ch_obj['channel']
        rng_c = f"'{S_SKU}'!$C$3:$C$26"
        return [
            name, ch_obj['sub_market'], ch_obj['currency'], FX[ch_obj['currency']],
            f"=SUMIFS('{S_SKU}'!$Q$3:$Q$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$R$3:$R$26,{rng_c},A{rnum})",
            f"=IFERROR(F{rnum}/E{rnum},0)",
            f"=SUMIFS('{S_SKU}'!$S$3:$S$26,{rng_c},A{rnum})",
            f"=IFERROR(H{rnum}/F{rnum},0)",
            f"=SUMIFS('{S_SKU}'!$AA$3:$AA$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AC$3:$AC$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AD$3:$AD$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AE$3:$AE$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AF$3:$AF$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AJ$3:$AJ$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AN$3:$AN$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AO$3:$AO$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AP$3:$AP$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AR$3:$AR$26,{rng_c},A{rnum})",
            f"=IFERROR(P{rnum}/S{rnum},0)",
            f"=SUMIFS('{S_SKU}'!$AS$3:$AS$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AT$3:$AT$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AU$3:$AU$26,{rng_c},A{rnum})",
            f"=SUMIFS('{S_SKU}'!$AV$3:$AV$26,{rng_c},A{rnum})",
            f"=IFERROR(X{rnum}/V{rnum},0)",
            f"=IFERROR(S{rnum}/U{rnum},0)",
        ]

    dom_chs = [c for c in CHANNELS if c['market'] == '国内']
    xbd_chs = [c for c in CHANNELS if c['market'] == '跨境']
    for i, c in enumerate(dom_chs):
        ws_ch.append(build_ch_row(c, 3 + i))
    # Row 8 国内小计
    ws_ch.append([
        '国内渠道小计', '国内合计', 'CNY', 1.00,
        '=SUM(E3:E7)', '=SUM(F3:F7)', '=IFERROR(F8/E8,0)', '=SUM(H3:H7)', '=IFERROR(H8/F8,0)', '=SUM(J3:J7)',
        '=SUM(K3:K7)', '=SUM(L3:L7)', '=SUM(M3:M7)', '=SUM(N3:N7)', '=SUM(O3:O7)', '=SUM(P3:P7)',
        '=SUM(Q3:Q7)', '=SUM(R3:R7)', '=SUM(S3:S7)', '=IFERROR(P8/S8,0)', '=SUM(U3:U7)', '=SUM(V3:V7)',
        '=SUM(W3:W7)', '=SUM(X3:X7)', '=IFERROR(X8/V8,0)', '=IFERROR(S8/U8,0)',
    ])
    style_header(ws_ch, 8, len(ch_headers))
    for i, c in enumerate(xbd_chs):
        ws_ch.append(build_ch_row(c, 9 + i))
    # Row 12 跨境小计
    ws_ch.append([
        '跨境渠道小计', '跨境合计', '外币折CNY', '-',
        '=SUM(E9:E11)', '=SUM(F9:F11)', '=IFERROR(F12/E12,0)', '=SUM(H9:H11)', '=IFERROR(H12/F12,0)', '=SUM(J9:J11)',
        '=SUM(K9:K11)', '=SUM(L9:L11)', '=SUM(M9:M11)', '=SUM(N9:N11)', '=SUM(O9:O11)', '=SUM(P9:P11)',
        '=SUM(Q9:Q11)', '=SUM(R9:R11)', '=SUM(S9:S11)', '=IFERROR(P12/S12,0)', '=SUM(U9:U11)', '=SUM(V9:V11)',
        '=SUM(W9:W11)', '=SUM(X9:X11)', '=IFERROR(X12/V12,0)', '=IFERROR(S12/U12,0)',
    ])
    style_header(ws_ch, 12, len(ch_headers))
    # Row 13 全渠道总计
    ws_ch.append([
        '全渠道总计', '全部市场', 'CNY汇总', '-',
        '=E8+E12', '=F8+F12', '=IFERROR(F13/E13,0)', '=H8+H12', '=IFERROR(H13/F13,0)', '=J8+J12',
        '=K8+K12', '=L8+L12', '=M8+M12', '=N8+N12', '=O8+O12', '=P8+P12',
        '=Q8+Q12', '=R8+R12', '=S8+S12', '=IFERROR(P13/S13,0)', '=U8+U12', '=V8+V12',
        '=W8+W12', '=X8+X12', '=IFERROR(X13/V13,0)', '=IFERROR(S13/U13,0)',
    ])
    style_header(ws_ch, 13, len(ch_headers))
    autowidth(ws_ch, [18, 12, 10, 10, 11, 11, 11, 11, 10, 11, 15, 15, 16, 16, 16, 16, 14, 14, 16, 12, 16, 16, 16, 16, 11, 12])
    wrap_all(ws_ch, min_row=2)
    ws_ch.freeze_panes = 'B3'
    for rr in range(3, 14):
        ws_ch.cell(rr, 4).number_format = '0.00'
        for ci in [5, 6, 8, 10]:
            ws_ch.cell(rr, ci).number_format = '#,##0'
        for ci in [7, 9, 20, 25, 26]:
            ws_ch.cell(rr, ci).number_format = '0.00%'
        for ci in [11, 12, 13, 14, 15, 16, 17, 18, 19, 21, 22, 23, 24]:
            ws_ch.cell(rr, ci).number_format = '#,##0.00'

    # ==========================================================
    # 3. 活动批次盈亏与平衡点 (Rows 3..12 = CMP-01..10, Row 13 = 总计)
    # ==========================================================
    cmp_headers = [
        '活动编码', '活动名称', '渠道', '原币种', '固定汇率', '平台出资比例', '退货可追回率', 'VAT抵扣方式',
        '发放件数', '核销件数', '件数核销率', '退货件数', '实际退货率',
        '未核销沉淀释放_CNY', '显性补贴成本_CNY', '隐性履约成本_CNY',
        'VAT税盾抵减_CNY', 'VAT税盾漏损_CNY', '全口径税后净成本_CNY',
        '补贴前基准毛利_CNY', '补贴后净贡献毛利_CNY', '净贡献率', '全口径费销比',
        '临界补贴倍数_alpha*', '健康度判定',
    ]
    write_title(ws_cmp, '2026 H2 10项本地补贴活动批次盈亏分析与健康度红线判定', len(cmp_headers))
    ws_cmp.append(cmp_headers)
    style_header(ws_cmp, 2, len(cmp_headers))

    rng_b = f"'{S_SKU}'!$B$3:$B$26"
    for i, c in enumerate(CAMPAIGNS):
        rn = 3 + i
        # alpha* 分子 = 基准毛利 - 逆向物流 - 核销费 - 坑位费; 分母 = 有效品牌补贴 + VAT税盾 + 不可逆券损
        alpha_f = (
            f"=IFERROR((T{rn}-SUMIFS('{S_SKU}'!$AM$3:$AM$26,{rng_b},A{rn})"
            f"-SUMIFS('{S_SKU}'!$AH$3:$AH$26,{rng_b},A{rn})"
            f"-SUMIFS('{S_SKU}'!$AI$3:$AI$26,{rng_b},A{rn}))/"
            f"(SUMIFS('{S_SKU}'!$AG$3:$AG$26,{rng_b},A{rn})+Q{rn}"
            f"+SUMIFS('{S_SKU}'!$AL$3:$AL$26,{rng_b},A{rn})),0)"
        )
        ws_cmp.append([
            c['cmp'], c['name'], c['channel'], c['currency'], FX[c['currency']],
            c['pshare'], c['clawback'], c['tax_mode'],
            f"=SUMIFS('{S_SKU}'!$Q$3:$Q$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$R$3:$R$26,{rng_b},A{rn})",
            f"=IFERROR(J{rn}/I{rn},0)",
            f"=SUMIFS('{S_SKU}'!$S$3:$S$26,{rng_b},A{rn})",
            f"=IFERROR(L{rn}/J{rn},0)",
            f"=SUMIFS('{S_SKU}'!$AE$3:$AE$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$AJ$3:$AJ$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$AN$3:$AN$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$AO$3:$AO$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$AP$3:$AP$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$AR$3:$AR$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$AU$3:$AU$26,{rng_b},A{rn})",
            f"=SUMIFS('{S_SKU}'!$AV$3:$AV$26,{rng_b},A{rn})",
            f"=IFERROR(U{rn}/SUMIFS('{S_SKU}'!$AT$3:$AT$26,{rng_b},A{rn}),0)",
            f"=IFERROR(S{rn}/SUMIFS('{S_SKU}'!$AS$3:$AS$26,{rng_b},A{rn}),0)",
            alpha_f,
            f'=IF(U{rn}<0,"红色熔断(亏损倒挂)",IF(OR(V{rn}<0.08,W{rn}>=0.22),"黄色预警(薄利/高费)","绿色健康"))',
        ])
    # Row 13 总计
    ws_cmp.append([
        '总计/综合', '2026 H2 全盘10项活动汇总', '全渠道', '-', '-', '-', '-', '-',
        '=SUM(I3:I12)', '=SUM(J3:J12)', '=IFERROR(J13/I13,0)', '=SUM(L3:L12)', '=IFERROR(L13/J13,0)',
        '=SUM(N3:N12)', '=SUM(O3:O12)', '=SUM(P3:P12)', '=SUM(Q3:Q12)', '=SUM(R3:R12)', '=SUM(S3:S12)',
        '=SUM(T3:T12)', '=SUM(U3:U12)',
        f"=IFERROR(U13/'{S_SKU}'!AT27,0)", f"=IFERROR(S13/'{S_SKU}'!AS27,0)",
        f"=IFERROR((T13-'{S_SKU}'!AM27-'{S_SKU}'!AH27-'{S_SKU}'!AI27)/('{S_SKU}'!AG27+Q13+'{S_SKU}'!AL27),0)",
        '=IF(U13<0,"红色熔断(亏损倒挂)",IF(OR(V13<0.08,W13>=0.22),"黄色预警(薄利/高费)","绿色健康"))',
    ])
    style_header(ws_cmp, 13, len(cmp_headers))
    autowidth(ws_cmp, [10, 28, 18, 8, 9, 12, 12, 16, 11, 11, 11, 10, 11, 16, 15, 15, 14, 14, 16, 16, 16, 11, 12, 15, 20])
    wrap_all(ws_cmp, min_row=2)
    ws_cmp.freeze_panes = 'C3'
    for rr in range(3, 14):
        ws_cmp.cell(rr, 5).number_format = '0.00'
        for ci in [6, 7, 11, 13, 22, 23]:
            ws_cmp.cell(rr, ci).number_format = '0.00%'
        for ci in [9, 10, 12]:
            ws_cmp.cell(rr, ci).number_format = '#,##0'
        for ci in range(14, 22):
            ws_cmp.cell(rr, ci).number_format = '#,##0.00'
        ws_cmp.cell(rr, 24).number_format = '0.00"x"'

    # ==========================================================
    # 4. 执行摘要与总盘汇总 (引用 渠道成本汇总 Row 8/12/13 & 活动批次)
    # ==========================================================
    write_title(ws_exec, '棉朵BloomBaby 2026 H2 全渠道本地补贴全口径成本测算执行摘要（CNY）', 6)
    ws_exec.append(['指标项目', '国内渠道(CNY)', '跨境渠道(CNY)', '全渠道总计(CNY)', '比率/结构', '口径与审计说明'])
    style_header(ws_exec, 2, 6)

    exec_rows = [
        ['预算发放总面额（预算占用）', f"='{S_CH}'!K8", f"='{S_CH}'!K12", f"='{S_CH}'!K13", '=D3/D3', '发放预算件数×单件面额×固定汇率'],
        ['实际已核销总面额', f"='{S_CH}'!L8", f"='{S_CH}'!L12", f"='{S_CH}'!L13", '=IFERROR(D4/D3,0)', '右列比率=金额综合核销率（核销面额÷发放面额）'],
        ['未核销沉淀释放额（不计成本）', f"='{S_CH}'!M8", f"='{S_CH}'!M12", f"='{S_CH}'!M13", '=IFERROR(D5/D3,0)', '未核销失效释放回预算池，不计入实际补贴支出'],
        ['平台/商圈联合出资（净成交口径）', f"='{S_CH}'!N8", f"='{S_CH}'!N12", f"='{S_CH}'!N13", '=IFERROR(D6/(D6+D7),0)', '右列比率=平台出资占净成交总面额比重'],
        ['品牌有效显性补贴（净成交口径）', f"=SUMIFS('{S_SKU}'!$AG$3:$AG$26,'{S_SKU}'!$D$3:$D$26,\"国内\")",
         f"=SUMIFS('{S_SKU}'!$AG$3:$AG$26,'{S_SKU}'!$D$3:$D$26,\"跨境\")", f"='{S_SKU}'!AG27", '=IFERROR(D7/D16,0)', '净成交件数×面额×品牌出资比例×汇率'],
        ['平台核销手续费+固定坑位费', f"=SUMIFS('{S_SKU}'!$AH$3:$AH$26,'{S_SKU}'!$D$3:$D$26,\"国内\")+SUMIFS('{S_SKU}'!$AI$3:$AI$26,'{S_SKU}'!$D$3:$D$26,\"国内\")",
         f"=SUMIFS('{S_SKU}'!$AH$3:$AH$26,'{S_SKU}'!$D$3:$D$26,\"跨境\")+SUMIFS('{S_SKU}'!$AI$3:$AI$26,'{S_SKU}'!$D$3:$D$26,\"跨境\")",
         f"='{S_SKU}'!AH27+'{S_SKU}'!AI27", '=IFERROR(D8/D16,0)', '含Amazon US $0.60/单、DE €0.50/单及LD固定坑位费$300'],
        ['显性补贴成本合计', f"='{S_CH}'!O8", f"='{S_CH}'!O12", f"='{S_CH}'!O13", '=IFERROR(D9/D16,0)', '品牌有效显性补贴+核销手续费+固定坑位费'],
        ['退货冲正收回（不计成本）', f"=SUMIFS('{S_SKU}'!$AK$3:$AK$26,'{S_SKU}'!$D$3:$D$26,\"国内\")",
         f"=SUMIFS('{S_SKU}'!$AK$3:$AK$26,'{S_SKU}'!$D$3:$D$26,\"跨境\")", f"='{S_SKU}'!AK27", '=IFERROR(D10/(D10+D11),0)', '退货冲回品牌部分，跨境为0%'],
        ['退货不可逆券损（隐性）', f"=SUMIFS('{S_SKU}'!$AL$3:$AL$26,'{S_SKU}'!$D$3:$D$26,\"国内\")",
         f"=SUMIFS('{S_SKU}'!$AL$3:$AL$26,'{S_SKU}'!$D$3:$D$26,\"跨境\")", f"='{S_SKU}'!AL27", '=IFERROR(D11/D16,0)', '退货未退回的品牌已贴面额，计入隐性履约成本'],
        ['逆向物流与拆封折损（隐性）', f"=SUMIFS('{S_SKU}'!$AM$3:$AM$26,'{S_SKU}'!$D$3:$D$26,\"国内\")",
         f"=SUMIFS('{S_SKU}'!$AM$3:$AM$26,'{S_SKU}'!$D$3:$D$26,\"跨境\")", f"='{S_SKU}'!AM27", '=IFERROR(D12/D16,0)', '退货逆向运费/FBA退货处理费+拆封报废折损'],
        ['隐性履约成本合计', f"='{S_CH}'!P8", f"='{S_CH}'!P12", f"='{S_CH}'!P13", '=IFERROR(D13/D16,0)', '退货不可逆券损+逆向物流与拆封折损'],
        ['全口径税前补贴总成本', '=B9+B13', '=C9+C13', '=D9+D13', '=IFERROR(D14/D16,0)', '显性补贴成本合计+隐性履约成本合计'],
        ['VAT/IVA税盾抵减（负数冲减）', f"='{S_CH}'!Q8", f"='{S_CH}'!Q12", f"='{S_CH}'!Q13", '=IFERROR(D15/D14,0)', '可抵销项减税与6%专票抵扣冲减成本（负数）'],
        ['全口径税后净补贴成本', f"='{S_CH}'!S8", f"='{S_CH}'!S12", f"='{S_CH}'!S13", '=IFERROR(D16/D18,0)', '右列比率=全口径综合费销比（净成本÷含税GMV）'],
        ['附加审计：VAT税盾漏损', f"='{S_CH}'!R8", f"='{S_CH}'!R12", f"='{S_CH}'!R13", '=IFERROR(D17/D16,0)', '因6%专票或MX 16% IVA不可冲减损失的税盾'],
        ['净成交含税原价GMV', f"='{S_CH}'!U8", f"='{S_CH}'!U12", f"='{S_CH}'!U13", '=IFERROR(D18/D18,0)', '净成交件数×原售价×汇率'],
        ['净成交不含税原价GMV', f"='{S_CH}'!V8", f"='{S_CH}'!V12", f"='{S_CH}'!V13", '=IFERROR(D19/D18,0)', '含税GMV÷(1+VAT税率)'],
        ['补贴前基准毛利', f"='{S_CH}'!W8", f"='{S_CH}'!W12", f"='{S_CH}'!W13", '=IFERROR(D20/D19,0)', '右列比率=补贴前基准毛利率'],
        ['补贴后净贡献毛利', f"='{S_CH}'!X8", f"='{S_CH}'!X12", f"='{S_CH}'!X13", '=IFERROR(D21/D19,0)', '右列比率=补贴后综合净贡献率（÷不含税GMV）'],
    ]
    for er in exec_rows:
        ws_exec.append(er)

    # 重点行加粗底纹
    for bold_r in [9, 13, 16, 21]:
        for cc in range(1, 7):
            ws_exec.cell(bold_r, cc).font = HDR_FONT
            ws_exec.cell(bold_r, cc).fill = HDR_FILL

    # 健康度分布表 (Rows 23..27)
    ws_exec.append([])
    ws_exec.append(['活动健康度分档', '活动数量', '全口径税后净成本(CNY)', '补贴后净贡献毛利(CNY)', '占比', '判定标准（COST-06）'])
    style_header(ws_exec, 23, 6)
    for tag, cond_note in [
        ('绿色健康', '净贡献率≥8.0% 且 费销比<22.0%'),
        ('黄色预警(薄利/高费)', '净贡献≥0 但 (净贡献率<8.0% 或 费销比≥22.0%)'),
        ('红色熔断(亏损倒挂)', '补贴后净贡献毛利<0，立即熔断停投/重设门槛'),
    ]:
        rn = ws_exec.max_row + 1
        ws_exec.append([
            tag,
            f"=COUNTIF('{S_CMP}'!$Y$3:$Y$12,A{rn})",
            f"=SUMIF('{S_CMP}'!$Y$3:$Y$12,A{rn},'{S_CMP}'!$S$3:$S$12)",
            f"=SUMIF('{S_CMP}'!$Y$3:$Y$12,A{rn},'{S_CMP}'!$U$3:$U$12)",
            f"=IFERROR(B{rn}/$B$27,0)",
            cond_note,
        ])
    ws_exec.append(['合计', '=SUM(B24:B26)', '=SUM(C24:C26)', '=SUM(D24:D26)', '=SUM(E24:E26)', '全部10项活动批次'])
    style_header(ws_exec, 27, 6)

    autowidth(ws_exec, [28, 18, 18, 18, 14, 46])
    wrap_all(ws_exec, min_row=2)
    ws_exec.freeze_panes = 'A3'
    for rr in range(3, 22):
        for ci in [2, 3, 4]:
            ws_exec.cell(rr, ci).number_format = '#,##0.00'
        ws_exec.cell(rr, 5).number_format = '0.00%'
    for rr in range(24, 28):
        ws_exec.cell(rr, 2).number_format = '#,##0'
        ws_exec.cell(rr, 3).number_format = '#,##0.00'
        ws_exec.cell(rr, 4).number_format = '#,##0.00'
        ws_exec.cell(rr, 5).number_format = '0.00%'

    # ==========================================================
    # 5. 盈亏平衡与敏感性测算
    # ==========================================================
    write_title(ws_sens, '2026 H2 本地补贴盈亏平衡边界（COST-07）与三维敏感性压力测试（COST-08）', 10)
    ws_sens.append(['表1：各活动批次毛利盈亏平衡边界（全部引用明细汇总实时公式）', '', '', '', '', '', '', '', '', ''])
    ws_sens.merge_cells('A2:J2')
    style_header(ws_sens, 2, 10)
    ws_sens.append([
        '活动编码', '活动名称', '渠道', '实际退货率', '临界退货率_r*',
        '退货率安全垫(pp)', '当前补贴倍数', '临界补贴倍数_alpha*', '盈亏平衡判定', '调优指引',
    ])
    style_header(ws_sens, 3, 10)
    for i, c in enumerate(CAMPAIGNS):
        rn = 4 + i
        cmp_rn = 3 + i
        # r* = (R*A_avg - C_fix) / (R*(A_avg + B_avg))
        # A_avg = (AU - AG - AO)/AA ; B_avg = (AL + AM)/S ; C_fix = AH + AI
        a_expr = f"((SUMIFS('{S_SKU}'!$AU$3:$AU$26,{rng_b},A{rn})-SUMIFS('{S_SKU}'!$AG$3:$AG$26,{rng_b},A{rn})-SUMIFS('{S_SKU}'!$AO$3:$AO$26,{rng_b},A{rn}))/SUMIFS('{S_SKU}'!$AA$3:$AA$26,{rng_b},A{rn}))"
        b_expr = f"((SUMIFS('{S_SKU}'!$AL$3:$AL$26,{rng_b},A{rn})+SUMIFS('{S_SKU}'!$AM$3:$AM$26,{rng_b},A{rn}))/SUMIFS('{S_SKU}'!$S$3:$S$26,{rng_b},A{rn}))"
        r_expr = f"SUMIFS('{S_SKU}'!$R$3:$R$26,{rng_b},A{rn})"
        cfix_expr = f"(SUMIFS('{S_SKU}'!$AH$3:$AH$26,{rng_b},A{rn})+SUMIFS('{S_SKU}'!$AI$3:$AI$26,{rng_b},A{rn}))"
        rstar_f = f"=IFERROR(({r_expr}*{a_expr}-{cfix_expr})/({r_expr}*({a_expr}+{b_expr})),0)"
        guide = '红色熔断：停止LD+券叠加，取消固定坑位或降券面额≥30%' if c['cmp'] == 'CMP-08' else \
                ('黄色预警：压缩券面额或转价内直降消除VAT漏损' if c['cmp'] in ('CMP-04', 'CMP-10') else
                 '保持健康水位，防范退货率上行')
        ws_sens.append([
            c['cmp'], c['name'], c['channel'],
            f"='{S_CMP}'!M{cmp_rn}", rstar_f,
            f"=(E{rn}-D{rn})*100", 1.00, f"='{S_CMP}'!X{cmp_rn}",
            f"='{S_CMP}'!Y{cmp_rn}", guide,
        ])
    # Row 14 全盘平衡汇总
    a_tot = f"(('{S_SKU}'!AU27-'{S_SKU}'!AG27-'{S_SKU}'!AO27)/'{S_SKU}'!AA27)"
    b_tot = f"(('{S_SKU}'!AL27+'{S_SKU}'!AM27)/'{S_SKU}'!S27)"
    cfix_tot = f"('{S_SKU}'!AH27+'{S_SKU}'!AI27)"
    ws_sens.append([
        '全盘综合', '全渠道10项活动综合', '全渠道',
        f"='{S_CMP}'!M13",
        f"=IFERROR(('{S_SKU}'!R27*{a_tot}-{cfix_tot})/('{S_SKU}'!R27*({a_tot}+{b_tot})),0)",
        '=(E14-D14)*100', 1.00, f"='{S_CMP}'!X13", f"='{S_CMP}'!Y13",
        '全盘总体稳健，但局部亏损与薄利预警须专项整治',
    ])
    style_header(ws_sens, 14, 10)

    # 表2：二维敏感性压力测试矩阵（Rows 16..21，引用下方 Rows 35..59 的 24行情景引擎）
    ws_sens.append([])
    ws_sens.append(['表2：二维敏感性压力测试矩阵（核销率波动 × 退货率冲击，全口径税后净成本 & 补贴后净贡献毛利，单位：CNY）',
                    '', '', '', '', '', '', '', '', ''])
    ws_sens.merge_cells('A16:J16')
    style_header(ws_sens, 16, 10)
    ws_sens.append([
        '核销率情景 \\ 退货率情景',
        '税后净成本@退货基准', '税后净成本@退货+3pp', '税后净成本@退货+5pp',
        '净贡献毛利@退货基准', '净贡献毛利@退货+3pp', '净贡献毛利@退货+5pp',
        '净贡献率@退货基准', '净贡献率@退货+3pp', '净贡献率@退货+5pp',
    ])
    style_header(ws_sens, 17, 10)

    # 9 scenarios occupy cols in auxiliary grid at Rows 36..59 (Header at 34..35)
    # 9 scenarios: s_idx = 0..8
    # Scenario col layout in Rows 36..59:
    # A: lid, B..J (cols 2..10): 9 scenarios 税后净成本_CNY
    # K..S (cols 11..19): 9 scenarios 补贴后净贡献毛利_CNY
    # T..AB (cols 20..28): 9 scenarios 不含税净GMV_CNY
    for i_red, red_lbl in enumerate(['核销率 -10pp', '核销率 基准(0pp)', '核销率 +10pp']):
        cost_refs = [f"=SUM({get_column_letter(2 + i_red * 3 + j_ret)}36:{get_column_letter(2 + i_red * 3 + j_ret)}59)" for j_ret in range(3)]
        gp_refs = [f"=SUM({get_column_letter(11 + i_red * 3 + j_ret)}36:{get_column_letter(11 + i_red * 3 + j_ret)}59)" for j_ret in range(3)]
        rn_mat = 18 + i_red
        mr_refs = [f"=IFERROR({get_column_letter(5 + j_ret)}{rn_mat}/SUM({get_column_letter(20 + i_red * 3 + j_ret)}36:{get_column_letter(20 + i_red * 3 + j_ret)}59),0)" for j_ret in range(3)]
        ws_sens.append([red_lbl] + cost_refs + gp_refs + mr_refs)

    # 表3：跨境汇率敏感性矩阵 (Rows 23..29)
    ws_sens.append([])
    ws_sens.append(['表3：跨境汇率波动敏感性测试（CNY 总盘口径，国内不变，跨境按 Translation ±3%/±5% 重估）',
                    '', '', '', '', '', '', '', '', ''])
    ws_sens.merge_cells('A22:J22')
    style_header(ws_sens, 22, 10)
    ws_sens.append([
        '汇率变动情景', '汇率乘数', 'USD/CNY', 'EUR/CNY', 'MXN/CNY',
        '国内净成本(固定)', '跨境税后净成本(CNY)', '全口径税后净成本(CNY)',
        '全盘净贡献毛利(CNY)', '较基准净毛利变动(CNY)',
    ])
    style_header(ws_sens, 23, 10)
    for idx_fx, (fx_lbl, dfx) in enumerate([
        ('人民币升值 -5%', -0.05), ('人民币升值 -3%', -0.03), ('基准汇率 (0%)', 0.00),
        ('人民币贬值 +3%', 0.03), ('人民币贬值 +5%', 0.05),
    ]):
        rn_fx = 24 + idx_fx
        ws_sens.append([
            fx_lbl, 1.0 + dfx, f"=7.10*B{rn_fx}", f"=7.80*B{rn_fx}", f"=0.41*B{rn_fx}",
            f"='{S_CH}'!S8",
            f"=ROUND('{S_CH}'!S12*B{rn_fx},2)",
            f"=ROUND(F{rn_fx}+G{rn_fx},2)",
            f"=ROUND('{S_CH}'!X8+'{S_CH}'!X12*B{rn_fx},2)",
            f"=ROUND(I{rn_fx}-'{S_CH}'!X13,2)",
        ])

    # 空白隔离行后，放置表4：24行×9情景明细计算引擎（Rows 34..60，确保表2全真公式可复算）
    for _ in range(5):
        ws_sens.append([])
    # Row 34 title, Row 35 headers
    scen_labels = []
    for dr in [-0.10, 0.00, 0.10]:
        for dt in [0.00, 0.03, 0.05]:
            scen_labels.append(f"dRed{dr:+.0%}_dRet{dt:+.0%}")
    eng_headers = ['明细行号'] + [f"净成本_{s}" for s in scen_labels] + \
                  [f"净毛利_{s}" for s in scen_labels] + [f"不含税GMV_{s}" for s in scen_labels]
    ws_sens.append(['表4（底稿计算引擎）：24条SKU明细 × 9压力测试情景逐行重算表（驱动上方表2矩阵）'] + [''] * (len(eng_headers) - 1))
    assert ws_sens.max_row == 34, f"expected row 34 for Table 4 title, got {ws_sens.max_row}"
    ws_sens.merge_cells(start_row=34, start_column=1, end_row=34, end_column=len(eng_headers))
    style_header(ws_sens, 34, len(eng_headers))
    ws_sens.append(eng_headers)
    style_header(ws_sens, 35, len(eng_headers))

    # 在 Col 29..37 (AC..AK) 放情景参数引用太长，直接把 Δ核销、Δ退货 写进公式简洁又可靠
    for idx in range(len(base_lines)):
        sr = 3 + idx  # row in S_SKU
        row_cells = [f"='{S_SKU}'!A{sr}"]
        cost_list, gp_list, gmv_list = [], [], []
        for dr in [-0.10, 0.00, 0.10]:
            for dt in [0.00, 0.03, 0.05]:
                q_red = f"ROUND('{S_SKU}'!Q{sr}*MIN(1,MAX(0,'{S_SKU}'!Z{sr}+({dr}))),0)"
                q_ret = f"ROUND(({q_red})*MIN(1,MAX(0,'{S_SKU}'!AB{sr}+({dt}))),0)"
                q_net = f"(({q_red})-({q_ret}))"
                eff_s = f"ROUND({q_net}*'{S_SKU}'!M{sr}*(1-'{S_SKU}'!N{sr})*'{S_SKU}'!H{sr},2)"
                proc_s = f"ROUND(({q_red})*'{S_SKU}'!O{sr}*'{S_SKU}'!H{sr},2)"
                fix_s = f"'{S_SKU}'!AI{sr}"
                irr_s = f"ROUND(({q_ret})*'{S_SKU}'!M{sr}*(1-'{S_SKU}'!N{sr})*(1-'{S_SKU}'!T{sr})*'{S_SKU}'!H{sr},2)"
                rev_s = f"ROUND(({q_ret})*('{S_SKU}'!U{sr}+'{S_SKU}'!V{sr}*'{S_SKU}'!J{sr})*'{S_SKU}'!H{sr},2)"
                vat_s = (
                    f"IF('{S_SKU}'!X{sr}=\"可抵减销项\",-ROUND(({eff_s})/(1+'{S_SKU}'!W{sr})*'{S_SKU}'!W{sr},2),"
                    f"IF('{S_SKU}'!X{sr}=\"6%服务专票抵扣\",-ROUND(({eff_s})/1.06*0.06,2),0))"
                )
                nc_f = f"=ROUND(({eff_s})+({proc_s})+({fix_s})+({irr_s})+({rev_s})+({vat_s}),2)"
                bg_f = f"ROUND({q_net}*('{S_SKU}'!I{sr}/(1+'{S_SKU}'!W{sr})*(1-'{S_SKU}'!K{sr})-'{S_SKU}'!J{sr}-'{S_SKU}'!L{sr})*'{S_SKU}'!H{sr},2)"
                # 注意直接指向已算出净成本格避免重复写超长公式
                c_col = get_column_letter(2 + len(cost_list))
                eng_rn = 36 + idx
                gp_f = f"=ROUND({bg_f}-{c_col}{eng_rn},2)"
                gmv_f = f"=ROUND(ROUND({q_net}*'{S_SKU}'!I{sr}*'{S_SKU}'!H{sr},2)/(1+'{S_SKU}'!W{sr}),2)"
                cost_list.append(nc_f)
                gp_list.append(gp_f)
                gmv_list.append(gmv_f)
        ws_sens.append(row_cells + cost_list + gp_list + gmv_list)

    ws_sens.append(
        ['合计'] + [f"=SUM({get_column_letter(c)}36:{get_column_letter(c)}59)" for c in range(2, 29)]
    )
    style_header(ws_sens, 60, len(eng_headers))

    autowidth(ws_sens, [22, 24, 18, 13, 14, 15, 13, 16, 18, 34] + [18] * 18)
    wrap_all(ws_sens, min_row=2)
    ws_sens.freeze_panes = 'B4'
    for rr in range(4, 15):
        ws_sens.cell(rr, 4).number_format = '0.00%'
        ws_sens.cell(rr, 5).number_format = '0.00%'
        ws_sens.cell(rr, 6).number_format = '0.00'
        ws_sens.cell(rr, 7).number_format = '0.00"x"'
        ws_sens.cell(rr, 8).number_format = '0.00"x"'
    for rr in range(18, 21):
        for ci in range(2, 8):
            ws_sens.cell(rr, ci).number_format = '#,##0.00'
        for ci in range(8, 11):
            ws_sens.cell(rr, ci).number_format = '0.00%'
    for rr in range(24, 29):
        ws_sens.cell(rr, 2).number_format = '0.00'
        ws_sens.cell(rr, 3).number_format = '0.000'
        ws_sens.cell(rr, 4).number_format = '0.000'
        ws_sens.cell(rr, 5).number_format = '0.0000'
        for ci in range(6, 11):
            ws_sens.cell(rr, ci).number_format = '#,##0.00'
    for rr in range(36, 61):
        for ci in range(2, 29):
            ws_sens.cell(rr, ci).number_format = '#,##0.00'

    # ==========================================================
    # 6. 风险判例与降本建议
    # ==========================================================
    write_title(ws_risk, '2026 H2 全渠道本地补贴成本风险判例、税负陷阱与降本增效建议', 4)
    ws_risk.append(['判例/主题分类', '涉及活动/渠道', '核心量化事实（可从前面工作表复算）', '管控与降本行动建议'])
    style_header(ws_risk, 2, 4)

    c08 = cmp_agg['CMP-08']
    c04 = cmp_agg['CMP-04']
    c10 = cmp_agg['CMP-10']
    c09 = cmp_agg['CMP-09']
    c01 = cmp_agg['CMP-01']
    c02 = cmp_agg['CMP-02']
    c06 = cmp_agg['CMP-06']
    risk_rows = [
        ['1. 红色熔断：叠加补贴亏损倒挂', 'CMP-08 (Amazon US黑五LD+券)',
         f"表面仅补贴80%品牌份额，但因大件婴儿车/提篮叠加高退货({c08['ret_rate']*100:.2f}%>临界r*{c08['r_star']*100:.2f}%)、100%退货不可逆券损({c08['irrev_cny']:,.2f}元)、FBA逆向物流折损({c08['rev_cost_cny']:,.2f}元)、固定坑位费2,130.00元及$0.60/单核销费，导致全口径净成本{c08['aftertax_cny']:,.2f}元超过基准毛利{c08['base_gp_cny']:,.2f}元，净亏损{c08['post_gp_cny']:,.2f}元（临界倍数alpha*={c08['alpha_be']:.2f}x<1），悄然吞噬CMP-07利润约{abs(c08['post_gp_cny'])/cmp_agg['CMP-07']['post_gp_cny']*100:.1f}%。",
         '立即熔断Lightning Deal与站内Coupon双叠加机制；2027黑五禁止大件耐用品(>100USD)同时叠加LD与满减券，面额下调至少25%~30%并设置FBA退货率>8%自动下线阀门。'],
        ['2. 黄色预警：6%服务专票税盾漏损', 'CMP-04 (天猫双11百亿补贴)',
         f"虽获平台40%联合出资，但深折扣+消耗品/奶瓶低毛利+退货率{c04['ret_rate']*100:.2f}%，净贡献毛利仅{c04['post_gp_cny']:,.2f}元(净贡献率{c04['net_margin_pct']*100:.2f}%、费销比{c04['fee_ratio_pct']*100:.2f}%)；且因仅取得6%服务专票产生VAT税盾漏损{c04['tax_leak_cny']:,.2f}元（已超过全部净贡献毛利！）。按表2压力测试，退货率仅上升+3pp即转亏为{sens_grid[(0.0, 0.03)]['cmp']['CMP-04']['post_gp_cny']:,.2f}元。",
         '与平台谈判将百亿补贴结算方式由「服务费账扣(6%进项)」改为「同票货款折让(抵减13%销项)」，可直接释放1.84万元纯利；同时对纸尿裤/拉拉裤设置「2件以上满减」抑制单包凑单套利。'],
        ['3. 黄色预警：16% IVA不可抵扣+高逆向损耗', 'CMP-10 (Mercado Libre MX)',
         f"墨西哥站Buen Fin表面平台出资30%，但退货率高达{c10['ret_rate']*100:.2f}%且100%不可追回券损，叠加高额Full逆向运费与35%~45%拆封报废，隐性履约成本达{c10['implicit_cny']:,.2f}元（占税后净成本{c10['implicit_share']*100:.1f}%，全渠道最高！），外加16% IVA不可冲减导致税盾漏损{c10['tax_leak_cny']:,.2f}元，净贡献率压低至{c10['net_margin_pct']*100:.2f}%。",
         '在墨西哥站剔除高拆封报废率的吸管杯等低客单喂养品参与Full大促，改为仅对防摔/非贴身耐用品给券；或将部分预算转为平台外立减折扣以规避全价IVA预扣。'],
        ['4. 税制正向红利：19% VAT价内税盾支撑', 'CMP-09 (Amazon DE)',
         f"德国站退货不可逆且隐性履约占比达{c09['implicit_share']*100:.1f}%，但由于德国19% VAT按折后价申报产生{c09['vat_adj_cny']:,.2f}元税盾抵减，成功将税前成本压低至税后{c09['aftertax_cny']:,.2f}元，保住{c09['net_margin_pct']*100:.2f}%净贡献率（恰高于8%健康红线）。",
         '确保欧洲站所有Coupon后台设置与ERP开票系统保持折后价OSS申报一致，严防税基回溯失盾；监控DE退货率不得突破临界值r*。'],
        ['5. 预算虚胖与未核销沉淀释放管理', '全盘10项活动 (尤其CMP-04/07/08)',
         f"全盘预算发放总面额{grand_agg['issued_cny']:,.2f}元，实际已核销{grand_agg['red_cny']:,.2f}元（金额核销率{grand_agg['red_rate_amt']*100:.2f}%），未核销沉淀释放达{grand_agg['breakage_cny']:,.2f}元。其中CMP-04发放核销率不足46%，沉淀释放占预算大头。",
         '建立T+7动态预算回收机制（参考监控工作流），对核销率<50%的券池在活动期中段释放冗余额度，避免长期占用公司现金与渠道信用授信额度。'],
        ['6. 高效标杆渠道：门店联动与私域复盘', 'CMP-01 / CMP-02 / CMP-06',
         f"国内直营店SH-S01(净贡献率{c01['net_margin_pct']*100:.2f}%)、CD-S01({c02['net_margin_pct']*100:.2f}%)与微信小程序私域({c06['net_margin_pct']*100:.2f}%)合计贡献净毛利{c01['post_gp_cny']+c02['post_gp_cny']+c06['post_gp_cny']:,.2f}元，隐性履约占比仅1%~5%，退货可追回率80%~100%且享完整13% VAT税盾。",
         '2027 H1补贴预算优先向高留存的门店消费券联动与私域阶梯券倾斜，提升同城自提与高毛利大件出行品占比。'],
    ]
    for rr in risk_rows:
        ws_risk.append(rr)

    ws_risk.append([])
    ws_risk.append(['口径与数据血缘声明', '依据文件', '核心字段与规则编号', '审计验证方法'])
    style_header(ws_risk, 10, 4)
    for krow in [
        ['活动主档与SKU经济参数', '附件01_全渠道活动主档与SKU经济参数.xlsx', '10活动×24明细行、汇率(7.10/7.80/0.41)、售价/成本/佣金/面额', '与SKU级成本与毛利明细A~X列逐行一致'],
        ['发放核销与月度流水', '附件02_补贴发放核销与沉淀流水.xlsx', '发放件数、核销件数、2026-07~12月度分布明细', '月度流水加总严格等于SKU核销件数'],
        ['退货原因与逆向履约', '附件03_退货明细与逆向履约成本台账.xlsx', '退货件数、4类退货原因96条流水、可追回率、逆向运费与报废率', '原因流水加总严格等于退货件数'],
        ['平台分摊与VAT税制', '附件04_平台分摊账单与税负结算规则.xlsx', '平台出资比例、核销手续费、固定坑位费、3类VAT抵扣方式', '决定显性分摊与VAT税盾/漏损公式'],
        ['规则阈值与敏感性', '附件05_补贴成本测算口径与盈亏平衡规则.xlsx', 'COST-01~COST-08（健康度红线/alpha*与r*公式/压力测试）', '全工作簿所有公式严格依COST-01~08构建'],
    ]:
        ws_risk.append(krow)

    autowidth(ws_risk, [26, 28, 64, 58])
    wrap_all(ws_risk, min_row=2)
    ws_risk.freeze_panes = 'A3'

    wb.save(os.path.join(DEL, '2026H2全渠道本地补贴成本测算台账.xlsx'))


# ============================================================
# 校验 & stats.json 产出
# ============================================================
def run_all():
    base_lines = [eval_line(raw) for raw in RAW_LINES]

    # 校验分项恒等式
    for r in base_lines:
        assert r['issued'] == r['red'] + r['unred']
        assert r['red'] == r['net'] + r['ret']
        assert abs(r['issued_cny'] - (r['red_cny'] + r['breakage_cny'])) < 1e-6
        assert abs(r['brand_gross_cny'] - (r['eff_sub_cny'] + r['claw_rec_cny'] + r['irrev_cny'])) < 1e-6
        assert abs(r['pretax_cny'] - (r['explicit_cny'] + r['implicit_cny'])) < 1e-6
        assert abs(r['aftertax_cny'] - (r['pretax_cny'] + r['vat_adj_cny'])) < 1e-6
        assert abs(r['post_gp_cny'] - (r['base_gp_cny'] - r['aftertax_cny'])) < 1e-6

    ch_agg = {c['channel']: agg_rows([r for r in base_lines if r['channel'] == c['channel']]) for c in CHANNELS}
    cmp_agg = {c['cmp']: agg_rows([r for r in base_lines if r['cmp'] == c['cmp']]) for c in CAMPAIGNS}
    dom_agg = agg_rows([r for r in base_lines if r['market'] == '国内'])
    xbd_agg = agg_rows([r for r in base_lines if r['market'] == '跨境'])
    grand_agg = agg_rows(base_lines)

    # 校验总盘一致性
    assert abs(grand_agg['aftertax_cny'] - eround(sum(v['aftertax_cny'] for v in ch_agg.values()), 2)) < 1e-6
    assert abs(grand_agg['aftertax_cny'] - eround(sum(v['aftertax_cny'] for v in cmp_agg.values()), 2)) < 1e-6
    assert abs(grand_agg['post_gp_cny'] - eround(dom_agg['post_gp_cny'] + xbd_agg['post_gp_cny'], 2)) < 1e-6

    # 校验临界退货率 r* 封闭解：用 r* 重算单活动连续净毛利必为 0
    for c in CAMPAIGNS:
        d = cmp_agg[c['cmp']]
        if d['net'] > 0 and d['ret'] > 0:
            a_avg = (d['base_gp_cny'] - d['eff_sub_cny'] - d['vat_adj_cny']) / d['net']
            b_avg = (d['irrev_cny'] + d['rev_cost_cny']) / d['ret']
            c_fix = d['proc_fee_cny'] + d['fixed_cny']
            r_s = d['r_star']
            check_zero = d['red'] * (1.0 - r_s) * a_avg - c_fix - d['red'] * r_s * b_avg
            assert abs(check_zero) < 1e-4, f"{c['cmp']} breakeven check failed: {check_zero}"

    # 9 情景敏感性计算（与 Excel 表4 严格一致）
    sens_grid = {}
    for dr in [-0.10, 0.00, 0.10]:
        for dt in [0.00, 0.03, 0.05]:
            s_lines = [eval_line(raw, dr, dt, 1.0) for raw in RAW_LINES]
            s_grand = agg_rows(s_lines)
            s_cmp = {c['cmp']: agg_rows([r for r in s_lines if r['cmp'] == c['cmp']]) for c in CAMPAIGNS}
            sens_grid[(dr, dt)] = dict(grand=s_grand, cmp=s_cmp)

    # 校验基准情景(0, 0)与 grand_agg 严格一致
    assert abs(sens_grid[(0.0, 0.0)]['grand']['aftertax_cny'] - grand_agg['aftertax_cny']) < 1e-6
    assert abs(sens_grid[(0.0, 0.0)]['grand']['post_gp_cny'] - grand_agg['post_gp_cny']) < 1e-6

    # 汇率敏感性
    fx_sens = {}
    for dfx in [-0.05, -0.03, 0.00, 0.03, 0.05]:
        mult = 1.0 + dfx
        x_cost = eround(xbd_agg['aftertax_cny'] * mult, 2)
        tot_cost = eround(dom_agg['aftertax_cny'] + x_cost, 2)
        tot_gp = eround(dom_agg['post_gp_cny'] + xbd_agg['post_gp_cny'] * mult, 2)
        diff_gp = eround(tot_gp - grand_agg['post_gp_cny'], 2)
        fx_sens[f"{dfx:+.0%}"] = dict(
            mult=mult, usd_cny=round(7.10 * mult, 3), eur_cny=round(7.80 * mult, 3), mxn_cny=round(0.41 * mult, 4),
            dom_cost=dom_agg['aftertax_cny'], xbd_cost=x_cost, total_aftertax_cost=tot_cost,
            total_post_gp=tot_gp, delta_gp=diff_gp,
        )

    generate_attachments(base_lines)
    generate_deliverable(base_lines, ch_agg, cmp_agg, grand_agg, dom_agg, xbd_agg, sens_grid, fx_sens)

    # 整理紧凑且精确的 stats.json
    def round_dict(d):
        out = {}
        for k, v in d.items():
            if isinstance(v, float):
                if k in ('alpha_be',):
                    out[k] = round(v, 4)
                elif k in ('red_rate_amt', 'red_rate_qty', 'ret_rate', 'implicit_share', 'net_margin_pct', 'fee_ratio_pct', 'r_star'):
                    out[k] = round(v, 6)
                else:
                    out[k] = round(v, 2)
            else:
                out[k] = v
        return out

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026 H2 全渠道本地补贴专项全口径成本测算',
        period=PERIOD,
        settle_date=SETTLE_DATE,
        fx_anchors=FX,
        vat_rates=VAT_RATE,
        counts=dict(channels=len(CHANNELS), campaigns=len(CAMPAIGNS), sku_lines=len(RAW_LINES)),
        grand_total=round_dict(grand_agg),
        domestic_total=round_dict(dom_agg),
        crossborder_total=round_dict(xbd_agg),
        channels={k: round_dict(v) for k, v in ch_agg.items()},
        campaigns={k: round_dict(v) for k, v in cmp_agg.items()},
        health_distribution=dict(
            green=[k for k, v in cmp_agg.items() if v['health'] == '绿色健康'],
            yellow=[k for k, v in cmp_agg.items() if v['health'].startswith('黄色预警')],
            red=[k for k, v in cmp_agg.items() if v['health'].startswith('红色熔断')],
        ),
        sensitivity_2d={
            f"dRed_{dr:+.0%}_dRet_{dt:+.0%}": dict(
                aftertax_cny=sens_grid[(dr, dt)]['grand']['aftertax_cny'],
                post_gp_cny=sens_grid[(dr, dt)]['grand']['post_gp_cny'],
                net_margin_pct=round(sens_grid[(dr, dt)]['grand']['net_margin_pct'], 6),
                cmp04_post_gp=sens_grid[(dr, dt)]['cmp']['CMP-04']['post_gp_cny'],
                cmp08_post_gp=sens_grid[(dr, dt)]['cmp']['CMP-08']['post_gp_cny'],
                cmp10_post_gp=sens_grid[(dr, dt)]['cmp']['CMP-10']['post_gp_cny'],
            )
            for dr in [-0.10, 0.00, 0.10] for dt in [0.00, 0.03, 0.05]
        },
        sensitivity_fx=fx_sens,
        sku_lines=[{k: r[k] for k in [
            'lid', 'cmp', 'channel', 'sku', 'name', 'currency', 'fx',
            'issued', 'red', 'unred', 'ret', 'net',
            'issued_cny', 'red_cny', 'breakage_cny', 'plat_net_cny',
            'eff_sub_cny', 'proc_fee_cny', 'fixed_cny', 'explicit_cny',
            'claw_rec_cny', 'irrev_cny', 'rev_cost_cny', 'implicit_cny',
            'vat_adj_cny', 'tax_leak_cny', 'pretax_cny', 'aftertax_cny',
            'inc_gmv_cny', 'ex_gmv_cny', 'base_gp_cny', 'post_gp_cny',
        ]} for r in base_lines],
    )

    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print('generated attachments=5 deliverables=1 stats=', sp)
    print('GRAND:', json.dumps(stats['grand_total'], ensure_ascii=False))
    print('DOMESTIC:', json.dumps(stats['domestic_total'], ensure_ascii=False))
    print('CROSSBORDER:', json.dumps(stats['crossborder_total'], ensure_ascii=False))
    print('HEALTH:', json.dumps(stats['health_distribution'], ensure_ascii=False))
    for k, v in stats['campaigns'].items():
        print(f"  {k}: net_cost={v['aftertax_cny']:,.2f}, post_gp={v['post_gp_cny']:,.2f}, "
              f"margin={v['net_margin_pct']*100:.2f}%, fee_ratio={v['fee_ratio_pct']*100:.2f}%, "
              f"r*={v['r_star']*100:.2f}%, alpha*={v['alpha_be']:.2f}x -> {v['health']}")


if __name__ == '__main__':
    run_all()
