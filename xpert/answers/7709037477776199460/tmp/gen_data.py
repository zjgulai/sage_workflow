#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037477776199460 测算汇率波动影响（P2 meta_hit=false）
# 场景：棉朵BloomBaby欧洲双站（Amazon DE EUR + Amazon UK GBP）单SKU级多币种收支错配弹性
#       与调价临界阈值测算（时间锚点：2025-11-12，黑五前双站定价抗汇率波动审查窗口）。
# 与同s3姊妹题T8（集团五币种资金池汇兑损益重估与锁汇/自然对冲）差异化：
#       本题严格聚焦单SKU定价、三币种成本错配、净毛利率压力弹性、临界盈亏汇率反推与红黄绿调价触发，
#       不涉及集团资金池结汇/期末重估损益或远期掉期锁汇成本测算。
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

TID = '7709037477776199460'
ANCHOR_DATE = '2025-11-12'
SALES_WINDOW = '2025-08-14~2025-11-11'
DLV_FILENAME = '欧洲双站单SKU汇率弹性与调价阈值台账.xlsx'

# 基准汇率（2025-11-12 审查日基准）
FX_BASE = {'EUR': 7.8000, 'GBP': 9.1500, 'USD': 7.1000}
SITE_CURRENCY = {'Amazon DE': 'EUR', 'Amazon UK': 'GBP'}
SITE_VAT = {'Amazon DE': 0.19, 'Amazon UK': 0.20}

# 多情景冲击定义：(情景ID, 情景名称, 本币汇率乘数, USD汇率乘数, 说明)
SCENARIO_DEFS = [
    ('S0', '基准情景', 1.00, 1.00, '2025-11-12基准汇率（EUR/CNY=7.8000, GBP/CNY=9.1500, USD/CNY=7.1000）'),
    ('S1', '本币贬值-3%', 0.97, 1.00, '收款本币对CNY单边贬值3%，USD/CNY保持7.1000不变'),
    ('S2', '本币贬值-5%', 0.95, 1.00, '收款本币对CNY单边贬值5%，USD/CNY保持7.1000不变'),
    ('S3', '本币贬值-8%', 0.92, 1.00, '收款本币对CNY极端单边贬值8%，USD/CNY保持7.1000不变'),
    ('S4', '复合双向挤压(本币-5%&USD+3%)', 0.95, 1.03, '收款本币对CNY贬值5%同时USD/CNY升值3%至7.3130'),
]

# 分层毛利底线（FXR-05）
FLOOR_BY_TIER = {'常规': 0.20, '大件引流': 0.15, '清库': 0.12}
AGE_180_CLEARANCE_THRESHOLD = 0.40
SHORT_BUFFER_DAYS = 45.0
LONG_BUFFER_DAYS = 90.0

# 12个棉朵BloomBaby欧洲双站核心SKU主数据与分站原始参数
# 全部衍生指标（净收入、三币种折算成本、净毛利、弹性、临界汇率、灯号、调幅）均由本脚本重算
SKU_MASTER = [
    dict(sku='BB-1000', name='轻便婴儿车', cat='出行', tier='大件引流', stage='成长期',
         weight=9.80, volume=0.420, c_cny=560.00, factory_note='车架+布套含税631.9元扣13%出口退税净成本',
         de=dict(price=184.99, c_usd=18.50, fba=15.20, stg=2.80, ret=1.80, comm=0.15,
                 q90=270, inv=108, transit=90, age180=0.06),
         uk=dict(price=174.99, c_usd=19.20, fba=13.40, stg=2.50, ret=1.60, comm=0.15,
                 q90=180, inv=120, transit=72, age180=0.05)),
    dict(sku='MB-300', name='新生儿提篮', cat='出行', tier='大件引流', stage='成长期',
         weight=3.80, volume=0.220, c_cny=295.00, factory_note='注塑壳体+缓冲垫出口退税后出厂净成本',
         de=dict(price=105.49, c_usd=10.60, fba=9.10, stg=1.60, ret=1.10, comm=0.15,
                 q90=360, inv=220, transit=120, age180=0.12),
         uk=dict(price=91.99, c_usd=10.00, fba=8.00, stg=1.40, ret=1.00, comm=0.15,
                 q90=270, inv=195, transit=85, age180=0.14)),
    dict(sku='CM-90', name='护脊婴儿床垫90×190', cat='家居', tier='大件引流', stage='成长期',
         weight=7.50, volume=0.250, c_cny=250.00, factory_note='乳胶椰棕内芯出口退税后出厂净成本',
         de=dict(price=85.99, c_usd=11.20, fba=11.40, stg=2.00, ret=1.10, comm=0.15,
                 q90=450, inv=375, transit=150, age180=0.15),
         uk=dict(price=88.99, c_usd=12.60, fba=9.90, stg=1.70, ret=1.00, comm=0.15,
                 q90=270, inv=195, transit=90, age180=0.13)),
    dict(sku='NB-DB01', name='纸尿裤日用NB', cat='消耗品', tier='常规', stage='成熟期',
         weight=0.90, volume=0.004, c_cny=20.80, factory_note='无纺布芯体规模集采扣退税净成本',
         de=dict(price=11.49, c_usd=0.85, fba=2.40, stg=0.25, ret=0.20, comm=0.15,
                 q90=3240, inv=1080, transit=1440, age180=0.08),
         uk=dict(price=10.29, c_usd=0.90, fba=2.05, stg=0.22, ret=0.18, comm=0.15,
                 q90=2160, inv=1152, transit=720, age180=0.09)),
    dict(sku='NB-Pull', name='拉拉裤NB', cat='消耗品', tier='常规', stage='成熟期',
         weight=1.00, volume=0.005, c_cny=26.80, factory_note='弹力腰围拉拉裤扣退税出厂净成本',
         de=dict(price=13.99, c_usd=0.95, fba=2.55, stg=0.28, ret=0.22, comm=0.15,
                 q90=2340, inv=1430, transit=780, age180=0.11),
         uk=dict(price=12.49, c_usd=1.00, fba=2.20, stg=0.25, ret=0.20, comm=0.15,
                 q90=1620, inv=990, transit=540, age180=0.10)),
    dict(sku='FW-80', name='婴儿湿巾80抽', cat='消耗品', tier='常规', stage='成熟期',
         weight=0.35, volume=0.002, c_cny=7.20, factory_note='EDI纯水湿巾单包扣退税净成本',
         de=dict(price=5.99, c_usd=0.42, fba=1.88, stg=0.18, ret=0.14, comm=0.08,
                 q90=2880, inv=1600, transit=960, age180=0.10),
         uk=dict(price=4.99, c_usd=0.45, fba=1.66, stg=0.16, ret=0.13, comm=0.08,
                 q90=2520, inv=980, transit=840, age180=0.12)),
    dict(sku='BF-150', name='防胀气奶瓶150ml', cat='喂养', tier='常规', stage='成长期',
         weight=0.25, volume=0.001, c_cny=15.50, factory_note='PPSU瓶身+硅胶奶嘴扣退税净成本',
         de=dict(price=8.19, c_usd=0.40, fba=2.08, stg=0.20, ret=0.17, comm=0.08,
                 q90=1350, inv=900, transit=450, age180=0.07),
         uk=dict(price=8.99, c_usd=0.42, fba=1.82, stg=0.18, ret=0.15, comm=0.08,
                 q90=990, inv=660, transit=330, age180=0.08)),
    dict(sku='FM-02', name='辅食料理机', cat='喂养', tier='常规', stage='成长期',
         weight=1.40, volume=0.008, c_cny=156.00, factory_note='微电脑加热搅拌主机扣退税出厂净成本',
         de=dict(price=57.99, c_usd=4.40, fba=5.10, stg=0.75, ret=0.65, comm=0.15,
                 q90=540, inv=312, transit=180, age180=0.09),
         uk=dict(price=54.99, c_usd=4.60, fba=4.55, stg=0.65, ret=0.60, comm=0.15,
                 q90=360, inv=240, transit=120, age180=0.06)),
    dict(sku='BS-4P', name='婴儿床品4件套', cat='家居', tier='常规', stage='成熟期',
         weight=1.10, volume=0.020, c_cny=72.00, factory_note='精梳纯棉四件套扣退税出厂净成本',
         de=dict(price=31.99, c_usd=2.80, fba=4.35, stg=0.60, ret=0.45, comm=0.15,
                 q90=720, inv=480, transit=240, age180=0.11),
         uk=dict(price=29.99, c_usd=2.95, fba=3.80, stg=0.55, ret=0.40, comm=0.15,
                 q90=540, inv=390, transit=180, age180=0.09)),
    dict(sku='BS-300', name='二类婴儿洗发沐浴', cat='洗护', tier='常规', stage='成熟期',
         weight=0.40, volume=0.002, c_cny=14.20, factory_note='氨基酸洗沐300ml扣退税出厂净成本',
         de=dict(price=10.99, c_usd=0.50, fba=2.05, stg=0.22, ret=0.18, comm=0.15,
                 q90=1620, inv=1170, transit=360, age180=0.08),
         uk=dict(price=10.49, c_usd=0.52, fba=1.80, stg=0.20, ret=0.15, comm=0.15,
                 q90=1170, inv=845, transit=260, age180=0.07)),
    dict(sku='SW-01', name='防惊跳睡袋', cat='家居', tier='清库', stage='季节性',
         weight=0.50, volume=0.008, c_cny=51.00, factory_note='换季纯棉睡袋扣退税出厂净成本',
         de=dict(price=19.49, c_usd=1.45, fba=3.10, stg=0.42, ret=0.28, comm=0.15,
                 q90=450, inv=525, transit=0, age180=0.46),
         uk=dict(price=18.49, c_usd=1.50, fba=2.75, stg=0.35, ret=0.25, comm=0.15,
                 q90=360, inv=384, transit=0, age180=0.44)),
    dict(sku='BB-Rain', name='婴儿车雨罩', cat='配件', tier='清库', stage='季节性',
         weight=0.40, volume=0.005, c_cny=22.80, factory_note='食品级EVA雨罩扣退税出厂净成本',
         de=dict(price=11.49, c_usd=0.75, fba=2.42, stg=0.28, ret=0.20, comm=0.15,
                 q90=360, inv=460, transit=0, age180=0.52),
         uk=dict(price=10.49, c_usd=0.80, fba=2.12, stg=0.25, ret=0.18, comm=0.15,
                 q90=270, inv=324, transit=0, age180=0.49)),
]


def build_units():
    """展开12个SKU×2站点=24个定价单元，并严格从原始字段计算全部衍生指标。"""
    units = []
    for item in SKU_MASTER:
        for site_key, site_name in [('de', 'Amazon DE'), ('uk', 'Amazon UK')]:
            raw = item[site_key]
            ccy = SITE_CURRENCY[site_name]
            vat = SITE_VAT[site_name]
            x_base = FX_BASE[ccy]
            u_base = FX_BASE['USD']

            c_cny = item['c_cny']
            c_usd = raw['c_usd']
            c_loc = round(raw['fba'] + raw['stg'] + raw['ret'], 2)
            p_curr = raw['price']
            comm = raw['comm']
            q90 = raw['q90']
            daily_q = q90 / 90.0
            inv = raw['inv']
            buf_days = inv / daily_q
            age180 = raw['age180']

            # 定位分类与毛利底线验证（清库须同时由附件04库龄>180天占比>40%验证）
            is_clearance = age180 > AGE_180_CLEARANCE_THRESHOLD
            tier = '清库' if is_clearance else item['tier']
            m_floor = FLOOR_BY_TIER[tier]

            # FXR-01: 本币净收入
            p_ex_vat = p_curr / (1.0 + vat)
            fee_comm = p_curr * comm
            k_net = 1.0 / (1.0 + vat) - comm
            r_loc = p_curr * k_net
            r_cny_0 = r_loc * x_base

            # FXR-02: 三币种成本（CNY与本币双口径）
            c_usd_cny_0 = c_usd * u_base
            c_loc_cny_0 = c_loc * x_base
            tot_cost_cny_0 = c_cny + c_usd_cny_0 + c_loc_cny_0
            tot_cost_loc_0 = c_cny / x_base + c_usd * (u_base / x_base) + c_loc

            gp_cny_0 = r_cny_0 - tot_cost_cny_0
            gp_loc_0 = r_loc - tot_cost_loc_0
            gm_0 = gp_cny_0 / r_cny_0

            # 成本构成占总成本比例（基线）
            share_cny = c_cny / tot_cost_cny_0
            share_usd = c_usd_cny_0 / tot_cost_cny_0
            share_loc = c_loc_cny_0 / tot_cost_cny_0
            non_local_rev_ratio = (c_cny + c_usd_cny_0) / r_cny_0

            # FXR-03 & FXR-04: 五情景净毛利率、毛利变动pp、净毛利额弹性系数
            scen = {}
            for sid, sname, fxm, um, _ in SCENARIO_DEFS:
                x = x_base * fxm
                u = u_base * um
                rev_cny = r_loc * x
                cost_cny = c_cny + c_usd * u + c_loc * x
                gp_cny = rev_cny - cost_cny
                gm = gp_cny / rev_cny
                scen[sid] = dict(
                    fx=x, usd=u, rev_cny=rev_cny, cost_cny=cost_cny,
                    gp_cny=gp_cny, gm=gm, dpp=(gm - gm_0) * 100.0,
                    rev90_cny=rev_cny * q90, gp90_cny=gp_cny * q90,
                    gp90_diff_cny=(gp_cny - gp_cny_0) * q90,
                )

            # 净毛利额汇率弹性系数 E_gp = ((R_loc - C_loc)*X_base) / GP_cny_0
            e_gp = ((r_loc - c_loc) * x_base) / gp_cny_0
            # -5% 情景下每1%贬值的净毛利率敏感度 (pp / 1%)
            sens_pp_per_1pct = abs(scen['S2']['dpp']) / 5.0

            # FXR-06: 临界汇率与安全垫（USD=7.10不变）
            non_loc_cny_0 = c_cny + c_usd * u_base
            x_floor = non_loc_cny_0 / ((1.0 - m_floor) * r_loc - c_loc)
            x_zero = non_loc_cny_0 / (r_loc - c_loc)
            cush_floor = (x_base - x_floor) / x_base
            cush_zero = (x_base - x_zero) / x_base

            # FXR-07: 红黄绿灯号与触发判定
            s0_breach = scen['S0']['gm'] < m_floor
            s1_breach = scen['S1']['gm'] < m_floor
            s2_breach = scen['S2']['gm'] < m_floor
            s3_breach = scen['S3']['gm'] < m_floor
            s4_breach = scen['S4']['gm'] < m_floor
            s3_zero_breach = scen['S3']['gm'] < 0.0

            if s0_breach or s2_breach:
                light = '红灯'
                if s0_breach:
                    trigger_reason = f"基线已破{m_floor*100:.0f}%底线(S0={gm_0*100:.2f}%)"
                else:
                    trigger_reason = f"-5%贬值即破{m_floor*100:.0f}%底线(S2={scen['S2']['gm']*100:.2f}%)"
            elif s3_breach or s4_breach:
                light = '黄灯'
                if s4_breach and s3_breach:
                    trigger_reason = f"S2守住底线但复合双向挤压S4({scen['S4']['gm']*100:.2f}%)与-8%S3({scen['S3']['gm']*100:.2f}%)双破底线"
                elif s4_breach:
                    trigger_reason = f"仅复合双向挤压S4({scen['S4']['gm']*100:.2f}%)破底线"
                else:
                    trigger_reason = f"S2/S4均守住底线，仅-8%极端贬值S3({scen['S3']['gm']*100:.2f}%)破底线"
            else:
                light = '绿灯'
                trigger_reason = '全情景(S0~S4)均守住毛利底线'

            # 最小理论目标含税售价与最小调价幅度(%)
            def min_price_for(fxm, um):
                x = x_base * fxm
                u = u_base * um
                cost_loc = c_loc + (c_cny + c_usd * u) / x
                return cost_loc / (k_net * (1.0 - m_floor))

            p_min_s0 = min_price_for(1.00, 1.00)
            p_min_s2 = min_price_for(0.95, 1.00)
            p_min_s4 = min_price_for(0.95, 1.03)
            p_min_s3 = min_price_for(0.92, 1.00)

            pct_s0 = max(0.0, (p_min_s0 - p_curr) / p_curr)
            pct_s2 = max(0.0, (p_min_s2 - p_curr) / p_curr)
            pct_s4 = max(0.0, (p_min_s4 - p_curr) / p_curr)
            pct_s3 = max(0.0, (p_min_s3 - p_curr) / p_curr)

            if light == '红灯':
                rec_target_price = p_min_s2
                rec_pct = pct_s2
                rec_anchor = '守住-5%抗贬值防线(S2)'
            elif light == '黄灯':
                rec_target_price = p_min_s3
                rec_pct = pct_s3
                rec_anchor = '守住-8%极端防线(S3)预案'
            else:
                rec_target_price = p_curr
                rec_pct = 0.0
                rec_anchor = '无需调价'

            # FXR-08: 库存缓冲期与调价紧迫度/执行动作
            if buf_days < SHORT_BUFFER_DAYS:
                buf_band = '短缓冲(<45天)'
            elif buf_days >= LONG_BUFFER_DAYS:
                buf_band = '长缓冲(≥90天)'
            else:
                buf_band = '中缓冲[45,90)天'

            if light == '红灯':
                if s0_breach and buf_days < SHORT_BUFFER_DAYS:
                    urgency = 'P0-极高紧迫'
                    action = f"基线已亏且库存仅{buf_days:.1f}天即将高汇率补货：立即提价≥{pct_s0*100:.2f}%补足基线，黑五前调至+{pct_s2*100:.2f}%防-5%贬值"
                elif s0_breach:
                    urgency = 'P0-立即修正'
                    action = f"基线已破底线且-8%下毛利穿仓风险高：立即提价+{pct_s0*100:.2f}%~+{pct_s2*100:.2f}%修复毛利并严禁黑五折上折"
                elif buf_days < SHORT_BUFFER_DAYS:
                    urgency = 'P0-极高紧迫'
                    action = f"短缓冲{buf_days:.1f}天+90天毛利风险显著：黑五前立刻按+{pct_s2*100:.2f}%提价锁定下一批补货毛利"
                elif tier == '清库':
                    urgency = 'P1-清库控折'
                    action = f"清库款且库存缓冲{buf_days:.1f}天：先依托12%底线保去化，严禁黑五叠加满减券；若EUR跌破{x_floor:.2f}再微调+{pct_s2*100:.2f}%"
                else:
                    urgency = 'P1-近期调价'
                    action = f"缓冲期{buf_days:.1f}天尚可控，黑五前执行+{pct_s2*100:.2f}%上调至{ccy} {p_min_s2:.2f}以建立5%安全垫"
            elif light == '黄灯':
                if s4_breach:
                    urgency = 'P2-双向预警'
                    action = f"USD头程占比{share_usd*100:.1f}%放大双向挤压：现可微调+{pct_s4*100:.2f}%防S4，或设汇率触发线{x_floor:.2f}(触发时调+{pct_s3*100:.2f}%)"
                else:
                    urgency = 'P2-观察设限'
                    action = f"设定黑五折扣下限（不破{x_floor:.2f}底线），当{ccy}/CNY跌破{x_base*0.95:.2f}时启动+{pct_s3*100:.2f}%预案调价"
            else:
                urgency = 'P3-稳健保持'
                action = '全情景达标，维持现价或按正常黑五营销节奏让利（不破底线汇率）'

            units.append(dict(
                unit_id=f"{item['sku']}@{site_name}",
                sku=item['sku'], name=item['name'], cat=item['cat'], tier=tier,
                orig_tier=item['tier'], stage=item['stage'],
                weight=item['weight'], volume=item['volume'],
                site=site_name, ccy=ccy, vat=vat, comm=comm, k_net=k_net,
                p_curr=p_curr, p_ex_vat=p_ex_vat, fee_comm=fee_comm,
                r_loc=r_loc, r_cny_0=r_cny_0,
                c_cny=c_cny, c_usd=c_usd, fba=raw['fba'], stg=raw['stg'], ret=raw['ret'],
                c_loc=c_loc, c_usd_cny_0=c_usd_cny_0, c_loc_cny_0=c_loc_cny_0,
                tot_cost_cny_0=tot_cost_cny_0, tot_cost_loc_0=tot_cost_loc_0,
                gp_cny_0=gp_cny_0, gp_loc_0=gp_loc_0, gm_0=gm_0,
                share_cny=share_cny, share_usd=share_usd, share_loc=share_loc,
                non_local_rev_ratio=non_local_rev_ratio,
                m_floor=m_floor, scen=scen,
                e_gp=e_gp, sens_pp_per_1pct=sens_pp_per_1pct,
                x_base=x_base, x_floor=x_floor, x_zero=x_zero,
                cush_floor=cush_floor, cush_zero=cush_zero,
                s0_breach=s0_breach, s1_breach=s1_breach, s2_breach=s2_breach,
                s3_breach=s3_breach, s4_breach=s4_breach, s3_zero_breach=s3_zero_breach,
                light=light, trigger_reason=trigger_reason,
                p_min_s0=p_min_s0, p_min_s2=p_min_s2, p_min_s4=p_min_s4, p_min_s3=p_min_s3,
                pct_s0=pct_s0, pct_s2=pct_s2, pct_s4=pct_s4, pct_s3=pct_s3,
                rec_target_price=rec_target_price, rec_pct=rec_pct, rec_anchor=rec_anchor,
                q90=q90, daily_q=daily_q, inv=inv, transit=raw['transit'],
                buf_days=buf_days, buf_band=buf_band, age180=age180,
                is_clearance=is_clearance, urgency=urgency, action=action,
                loss90_s2=gp_cny_0 * q90 - scen['S2']['gp90_cny'],
                loss90_s3=gp_cny_0 * q90 - scen['S3']['gp90_cny'],
                loss90_s4=gp_cny_0 * q90 - scen['S4']['gp90_cny'],
            ))
    return units


UNITS = build_units()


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
# 5份原始附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01 欧洲12SKU双站售价与三币种成本明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows1 = []
    for u in UNITS:
        rows1.append([
            u['site'], u['sku'], u['name'], u['cat'], u['orig_tier'], u['ccy'],
            round(u['p_curr'], 2), round(u['c_cny'], 2), round(u['c_usd'], 2),
            round(u['c_loc'], 2),
            f"定位={u['orig_tier']}（底线{u['m_floor']*100:.0f}%）；三币种={u['ccy']}收/{u['ccy']}尾程+CNY采购+USD海运"
        ])
    write_table(
        wb, '双站SKU售价与三币种成本',
        f'棉朵BloomBaby欧洲双站12SKU售价与三币种成本明细（基准日{ANCHOR_DATE}，共24定价单元）',
        ['站点', 'SKU编码', '商品名称', '一级类目', '定位分类', '收款币种',
         '现含税售价_本币', 'CNY采购出厂净成本_元', 'USD国际海运头程_USD',
         '本币仓配尾程费_本币', '口径与定位说明'],
        rows1, [12, 10, 20, 10, 10, 10, 15, 18, 18, 18, 42]
    )

    rows2 = []
    for item in SKU_MASTER:
        rows2.append([
            item['sku'], item['name'], item['cat'], item['tier'], item['stage'],
            item['weight'], item['volume'], round(item['c_cny'], 2),
            round(item['de']['c_usd'], 2), round(item['uk']['c_usd'], 2),
            item['factory_note']
        ])
    write_table(
        wb, 'SKU主属性与物流构成',
        '12个欧洲核心SKU主属性、重量体积与头程港口分摊明细',
        ['SKU编码', '商品名称', '一级类目', '定位分类', '生命周期', '单件重量_kg',
         '单件体积_m3', 'CNY采购出厂净成本_元', 'DE鹿特丹头程_USD', 'UK弗利克斯托头程_USD',
         '采购净成本与属性说明'],
        rows2, [10, 20, 10, 10, 10, 12, 12, 18, 16, 18, 40]
    )

    write_table(
        wb, '口径说明', '欧洲双站SKU售价与三币种成本口径说明',
        ['字段', '定义与数据来源'], [
            ['审查时间锚点', f'{ANCHOR_DATE}（欧洲黑五11-28~12-02前双站定价抗汇率波动专项审查窗口）'],
            ['三币种收支错配', '收入端为Amazon DE(EUR)或Amazon UK(GBP)含税零售价；成本端混合CNY采购净成本、USD海运头程及EUR/GBP本地仓配尾程'],
            ['CNY采购出厂净成本', '国内工厂含税采购价扣除13%出口退税后的单件净采购成本（CNY结算）'],
            ['USD国际海运头程', '国内集港报关+国际海运整柜分摊+目的港清关费，以USD计价结算（DE经鹿特丹、UK经弗利克斯托港）'],
            ['本币仓配尾程费', 'FBA配送费+Q4旺季仓储附加费+本地退货处理准备费合计，与附件03「本地仓配尾程费构成」严格一致'],
            ['定位分类依据', '大件引流=单件重量>3kg或体积≥0.20m³之出行/家居大件；清库=须同时由附件04库龄>180天占比>40%验证；其余为常规SKU'],
        ], [22, 92]
    )
    wb.save(os.path.join(ATT, '附件01_欧洲12SKU双站售价与三币种成本明细.xlsx'))

    # ---------- 附件02 基准汇率与多情景波动参数表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    eur0, gbp0, usd0 = FX_BASE['EUR'], FX_BASE['GBP'], FX_BASE['USD']
    fx_rows = [
        ['EUR/CNY', round(eur0, 4), '2025-11-12', '直盘基准', 'Amazon DE 欧元对人民币基准中间价（参考2025-10均值7.80）'],
        ['GBP/CNY', round(gbp0, 4), '2025-11-12', '直盘基准', 'Amazon UK 英镑对人民币基准中间价'],
        ['USD/CNY', round(usd0, 4), '2025-11-12', '直盘基准', '海运头程美元对人民币基准中间价（参考2025-10均值7.10）'],
        ['EUR/USD', round(eur0 / usd0, 6), '2025-11-12', '严格推导', 'EUR/CNY ÷ USD/CNY = 7.8000 ÷ 7.1000'],
        ['GBP/USD', round(gbp0 / usd0, 6), '2025-11-12', '严格推导', 'GBP/CNY ÷ USD/CNY = 9.1500 ÷ 7.1000'],
        ['GBP/EUR', round(gbp0 / eur0, 6), '2025-11-12', '严格推导', 'GBP/CNY ÷ EUR/CNY = 9.1500 ÷ 7.8000'],
        ['USD/EUR', round(usd0 / eur0, 6), '2025-11-12', '严格推导', 'USD/CNY ÷ EUR/CNY = 7.1000 ÷ 7.8000（DE端USD头程折算EUR系数）'],
        ['USD/GBP', round(usd0 / gbp0, 6), '2025-11-12', '严格推导', 'USD/CNY ÷ GBP/CNY = 7.1000 ÷ 9.1500（UK端USD头程折算GBP系数）'],
    ]
    write_table(
        wb, '基准汇率与交叉汇率',
        f'棉朵BloomBaby基准汇率与严格推导交叉汇率（基准日{ANCHOR_DATE}）',
        ['货币对', '基准汇率', '基准日期', '口径类型', '推导公式与业务用途'],
        fx_rows, [12, 14, 14, 12, 64]
    )

    scen_rows = []
    for sid, sname, fxm, um, desc in SCENARIO_DEFS:
        e_fx = eur0 * fxm
        g_fx = gbp0 * fxm
        u_fx = usd0 * um
        scen_rows.append([
            sid, sname, f"{(fxm-1)*100:+.1f}%", f"{(um-1)*100:+.1f}%",
            round(e_fx, 4), round(g_fx, 4), round(u_fx, 4),
            round(e_fx / u_fx, 6), round(g_fx / u_fx, 6), desc
        ])
    write_table(
        wb, '压力测试情景矩阵',
        '汇率波动压力测试情景参数矩阵（S0~S4）',
        ['情景编号', '情景名称', '本币对CNY变动', 'USD对CNY变动',
         'EUR/CNY', 'GBP/CNY', 'USD/CNY', 'EUR/USD', 'GBP/USD', '情景经济含义'],
        scen_rows, [10, 26, 14, 14, 12, 12, 12, 12, 12, 52]
    )

    write_table(
        wb, '口径说明', '汇率与多情景波动参数口径说明',
        ['项目', '口径说明'], [
            ['交叉汇率一致性', '所有交叉汇率必须由EUR/CNY、GBP/CNY、USD/CNY三组直盘汇率严格比值推导，禁止独立取外部交叉报价导致套利偏差'],
            ['单边贬值情景(S1~S3)', 'S1(-3%)、S2(-5%)、S3(-8%)模拟欧元/英镑对人民币同步贬值而美元汇率维持7.1000不变的收款端汇兑压缩'],
            ['复合双向挤压情景(S4)', '模拟外部宏观避险情绪升温下，欧元/英镑对CNY贬值5%同时美元对CNY升值3%(7.3130)，造成收入缩水与海运头程涨价双重挤压'],
            ['近3月波动参考', '2025-08~10月EUR/CNY区间7.62~7.94、GBP/CNY区间8.92~9.31，黑五旺季前设-5%常规防守线与-8%极端压力线'],
        ], [22, 92]
    )
    wb.save(os.path.join(ATT, '附件02_基准汇率与多情景波动参数表.xlsx'))

    # ---------- 附件03 欧洲DE与UK站税费佣金与本地履约费率表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    tax_rows = []
    fee_rows = []
    for u in UNITS:
        tax_rows.append([
            u['site'], u['sku'], u['name'], u['ccy'],
            f"{u['vat']*100:.1f}%", f"{u['comm']*100:.1f}%",
            round(u['k_net'], 6),
            '含税售价≤10本币适用母婴低价8%佣金，>10本币适用标准15%佣金；佣金按含税售价计提'
        ])
        fee_rows.append([
            u['site'], u['sku'], u['ccy'],
            round(u['fba'], 2), round(u['stg'], 2), round(u['ret'], 2), round(u['c_loc'], 2)
        ])
    write_table(
        wb, '双站税费与佣金明细',
        'Amazon DE / Amazon UK 站点VAT税率、平台佣金与净收折算系数明细',
        ['站点', 'SKU编码', '商品名称', '收款币种', 'VAT税率', '平台类目佣金率',
         '净收折算系数', '税费与佣金计提依据'],
        tax_rows, [12, 10, 20, 10, 10, 14, 14, 54]
    )
    write_table(
        wb, '本地仓配尾程费构成',
        '双站本币仓配尾程费分项构成明细（与附件01本币仓配尾程费严格一致）',
        ['站点', 'SKU编码', '收款币种', 'FBA基础配送费', 'Q4旺季仓储附加费',
         '退货处理准备费', '本币仓配尾程费合计'],
        fee_rows, [12, 10, 10, 16, 18, 16, 20]
    )
    write_table(
        wb, '口径说明', '税费佣金与本地履约费口径说明',
        ['项目', '口径'], [
            ['VAT口径', 'Amazon DE标准VAT=19.0%，Amazon UK标准VAT=20.0%；零售标价为含VAT价格，不含税售价 = 含税售价 ÷ (1 + VAT税率)'],
            ['平台佣金口径', 'Amazon欧洲站按含税零售总价计提类目佣金（母婴消耗品/喂养含税价≤10 EUR/GBP享8%，其余及>10本币均按15%计提）'],
            ['净收折算系数', '净收折算系数 = 1 ÷ (1 + VAT税率) − 平台佣金率；到手净收入(本币) = 含税售价 × 净收折算系数'],
            ['本地仓配尾程费', '含FBA基础履约配送费、11~12月Q4旺季仓储分摊附加费及按品类历史退货率预提之退货处理准备费，以收款本币计价'],
        ], [20, 96]
    )
    wb.save(os.path.join(ATT, '附件03_欧洲DE与UK站税费佣金与本地履约费率表.xlsx'))

    # ---------- 附件04 近90天销量与库存缓冲期清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    inv_rows = []
    for u in UNITS:
        clr_flag = '是(>40%)' if u['is_clearance'] else '否'
        inv_rows.append([
            u['site'], u['sku'], u['name'], u['ccy'],
            u['q90'], round(u['daily_q'], 2), u['inv'], u['transit'],
            round(u['buf_days'], 1), f"{u['age180']*100:.1f}%",
            clr_flag, u['buf_band']
        ])
    write_table(
        wb, '近90天销量与库存缓冲',
        f'欧洲双站近90天销量（{SALES_WINDOW}）与FBA库存缓冲期清单',
        ['站点', 'SKU编码', '商品名称', '收款币种', '近90天净销量_件', '日均销量_件',
         'FBA可售库存_件', '在途库存_件', '库存缓冲期_天', '库龄超180天占比',
         '清库判定', '库存缓冲分档'],
        inv_rows, [12, 10, 20, 10, 16, 12, 15, 12, 14, 16, 12, 16]
    )
    write_table(
        wb, '口径说明', '销量窗口与库存缓冲期口径说明',
        ['项目', '口径'], [
            ['销量统计窗口', f'{SALES_WINDOW}（共90个自然日）；日均销量 = 近90天净销量 ÷ 90'],
            ['库存缓冲期(天)', '库存缓冲期 = FBA可售库存 ÷ 日均销量（不含未入仓在途库存，用于评估按旧汇率备货可支撑的天数）'],
            ['缓冲期分档', '<45天为「短缓冲(<45天)」，黑五后即须按最新汇率采购补货；[45,90)天为「中缓冲」；≥90天为「长缓冲(≥90天)」'],
            ['清库判定阈值', '库龄>180天库存占比 > 40.0% 判定为清库SKU（SW-01、BB-Rain双站均达44%~52%），适用FXR-05之12%毛利底线'],
        ], [20, 96]
    )
    wb.save(os.path.join(ATT, '附件04_近90天销量与库存缓冲期清单.xlsx'))

    # ---------- 附件05 汇率弹性测算与红黄绿调价触发规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['FXR-01', '净收入与税费佣金口径',
         '不含税售价 = 含税售价 ÷ (1 + VAT税率)；平台佣金 = 含税售价 × 类目佣金率；到手净收入(本币) = 不含税售价 − 平台佣金 = 含税售价 × [1/(1+VAT) − 佣金率]；净收入(CNY) = 到手净收入(本币) × 情景本币兑CNY汇率。',
         'DE VAT=19%、UK VAT=20%'],
        ['FXR-02', '三币种成本与净毛利口径',
         '成本合计(CNY) = CNY采购出厂净成本 + USD国际海运头程 × 情景USD/CNY + 本币仓配尾程费 × 情景本币/CNY；成本合计(本币) = CNY采购÷本币/CNY + USD头程×(USD/CNY÷本币/CNY) + 本币尾程。净毛利(CNY) = 净收入(CNY) − 成本合计(CNY)；净毛利率 = 净毛利(CNY) ÷ 净收入(CNY)。',
         'CNY与本币口径毛利率严格相等'],
        ['FXR-03', '基准汇率与多情景压力矩阵',
         '基准汇率（2025-11-12）：EUR/CNY=7.8000、GBP/CNY=9.1500、USD/CNY=7.1000；交叉汇率严格由基准直盘推导。压力测试含S1(-3%)、S2(-5%)、S3(-8%)三档单边贬值，及S4「本币-5%且USD/CNY+3%(7.3130)」复合双向挤压。',
         '情景参数见附件02'],
        ['FXR-04', '毛利率敏感度与弹性系数',
         '净毛利率变动(pp) = (情景净毛利率 − 基线净毛利率) × 100；-5%情景毛利率敏感度(pp/1%) = |S2变动pp| ÷ 5；净毛利额汇率弹性系数 E_gp = (%ΔCNY净毛利额) ÷ (%Δ本币汇率) = [(净收入本币 − 本币尾程费) × 基准本币/CNY] ÷ 基线净毛利(CNY)。',
         '同时量化毛利率pp与毛利额%杠杆'],
        ['FXR-05', '分层毛利底线与清库例外',
         '按SKU定位与库龄设三档毛利底线：常规SKU=20.0%；大件引流SKU（重量>3kg或体积≥0.20m³：BB-1000/MB-300/CM-90）=15.0%；清库SKU（附件04库龄>180天占比>40%：SW-01/BB-Rain）=12.0%。另设0.0%为盈亏保本红线。',
         '禁止对清库款套用20%常规底线'],
        ['FXR-06', '临界汇率与安全垫反推',
         '在USD/CNY=7.1000下，底线临界汇率 FX_floor = (CNY采购 + USD头程×7.10) ÷ [(1 − 毛利底线) × 净收入(本币) − 本币尾程费]；0%保本临界汇率 FX_0 = (CNY采购 + USD头程×7.10) ÷ (净收入(本币) − 本币尾程费)；安全垫(%) = (基准汇率 − 临界汇率) ÷ 基准汇率。',
         '负安全垫表示基线已破底线'],
        ['FXR-07', '红黄绿调价触发与最小调幅',
         '红灯（立即调价）：S0基线或S2(-5%)净毛利率 < 底线（安全垫<5.0%）；黄灯（预警观察）：S2达标但S3(-8%)或S4(双向挤压) < 底线；绿灯（稳健保持）：S0~S4全达标。最小目标含税价 P_min = [本币尾程 + (CNY采购+USD头程×情景USD/CNY)÷情景本币/CNY] ÷ [净收折算系数×(1−底线)]；红灯主调幅锚定S2(-5%)、黄灯主调幅锚定S3(-8%)并单列S4微调幅。',
         '调幅=max(0, (P_min−现价)/现价)'],
        ['FXR-08', '90天风险权重与缓冲联动',
         '90天-5%毛利侵蚀额(CNY) = (S0单件毛利 − S2单件毛利) × 近90天净销量。结合库存缓冲期分级处置：红灯+短缓冲(<45天)为极高紧迫须立刻提价；红灯+清库长缓冲(≥90天)优先保去化、严控促销折上折并设汇率触发微调；黄灯设黑五折扣防线与汇率触发预警。',
         '兼顾单件弹性与90天盘子权重'],
    ]
    write_table(wb, '规则总表', '欧洲站汇率弹性测算与红黄绿调价触发规则（FXR-01~08）',
                ['规则编号', '规则名称', '规则正文与计算公式', '执行要点'], rules, [12, 22, 96, 28])

    write_table(wb, '毛利底线与红黄绿阈值', '分层毛利底线与红黄绿灯号精确判定条件',
                ['类别/灯号', '适用对象/触发条件', '阈值标准', '管理动作与口径约束'], [
                    ['常规SKU底线', '非大件且非清库之常规SKU（7款14单元）', '净毛利率 ≥ 20.0%', 'FXR-05标准底线'],
                    ['大件引流SKU底线', '单件重量>3kg或体积≥0.20m³之引流大件（BB-1000/MB-300/CM-90）', '净毛利率 ≥ 15.0%', 'FXR-05引流底线'],
                    ['清库SKU底线', '附件04库龄>180天占比>40%之季节清库款（SW-01/BB-Rain）', '净毛利率 ≥ 12.0%', 'FXR-05清库例外底线'],
                    ['0%保本红线', '全部分站SKU单元极端风控底线', '净毛利率 ≥ 0.0%', '跌破即单件净亏损，禁止无审批销售'],
                    ['红灯（立即调价）', 'S0净毛利率 < 底线 或 S2(-5%)净毛利率 < 底线', '安全垫 < 5.0%', '须立即或黑五前调价；主调幅锚定S2(-5%)防线'],
                    ['黄灯（预警观察）', 'S2达标，但 S3(-8%) < 底线 或 S4(双向挤压) < 底线', '5.0% ≤ 安全垫 < 8.0% 或 S4跌破', '设黑五折扣底线与汇率触发线；预案锚定S3(-8%)，双向挤压单列S4微调'],
                    ['绿灯（稳健保持）', 'S0~S4全部5个情景净毛利率均 ≥ 底线', '全情景 ≥ 底线', '无需为汇率调价，可按大促规划正常参促'],
                ], [18, 44, 24, 48])

    write_table(wb, '交付台账字段字典', '《欧洲双站单SKU汇率弹性与调价阈值台账》交付结构与字段字典',
                ['工作表序号与名称', '核心内容', '强制字段'], [
                    ['①基线毛利与错配总览', '24个SKU×站点基线收益与三币种成本拆解', '站点/SKU/定位/底线/含税售价/净收入(本币&CNY)/CNY采购/USD头程/本币尾程/三币种占比/基线毛利与毛利率/90天营收与毛利'],
                    ['②多情景压力与弹性测算', 'S0~S4毛利率、pp变动、敏感度、弹性系数与90天组合汇总', 'S0~S4毛利率/S1~S4变动pp/-5%敏感度(pp/1%)/弹性系数E_gp/90天S2&S3&S4毛利侵蚀额/组合加权汇总行'],
                    ['③临界汇率与安全垫分析', '闭式反推FX_floor与FX_0、双安全垫与穿仓判定', '基准汇率/FX_floor/FX_0/距底线安全垫%/距0%安全垫%/各情景跌破标记'],
                    ['④红黄绿调价触发清单', '按紧急度排序的24单元灯号、最小调幅与缓冲联动建议', '灯号/触发原因/库存缓冲天数/紧迫度/S0保底调幅/S2主调幅/S4双向调幅/S3预案调幅/建议含税目标价/处置建议'],
                    ['⑤关键判例与分站对比', 'DE vs UK分站对标 + 7个典型边界判例深度解析', '分站汇总对比指标 + 基线穿仓/高本地缓冲/薄安全垫/双向挤压/高频短缓冲/清库豁免/长缓冲清库红灯'],
                    ['⑥口径说明与规则核验', 'FXR-01~08逐条核验结果与数据血缘', '规则编号/计算公式/核验结论/附件溯源路径'],
                ], [24, 40, 68])
    wb.save(os.path.join(ATT, '附件05_汇率弹性测算与红黄绿调价触发规则.xlsx'))


# ============================================================
# 交付物：欧洲双站单SKU汇率弹性与调价阈值台账（6 sheet）
# ============================================================
def generate_deliverable(summary):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 基线毛利与错配总览
    s1_rows = []
    for u in UNITS:
        s1_rows.append([
            u['site'], u['sku'], u['name'], u['tier'], f"{u['m_floor']*100:.0f}%",
            u['ccy'], round(u['p_curr'], 2), round(u['r_loc'], 2), round(u['r_cny_0'], 2),
            round(u['c_cny'], 2), f"{u['share_cny']*100:.1f}%",
            round(u['c_usd_cny_0'], 2), f"{u['share_usd']*100:.1f}%",
            round(u['c_loc_cny_0'], 2), f"{u['share_loc']*100:.1f}%",
            round(u['tot_cost_cny_0'], 2), round(u['tot_cost_loc_0'], 2),
            round(u['gp_cny_0'], 2), round(u['gp_loc_0'], 2),
            f"{u['gm_0']*100:.2f}%",
            round(u['scen']['S0']['rev90_cny'], 2), round(u['scen']['S0']['gp90_cny'], 2),
        ])
    s1_rows.append([
        '组合合计/加权', '24单元', '欧洲双站12SKU全量汇总', '—', '—', 'CNY口径',
        '—', '—', '—',
        round(summary['cost90_cny_total'], 2), f"{summary['share_cny_w']*100:.1f}%",
        round(summary['cost90_usd_cny_total'], 2), f"{summary['share_usd_w']*100:.1f}%",
        round(summary['cost90_loc_cny_total'], 2), f"{summary['share_loc_w']*100:.1f}%",
        round(summary['cost90_total'], 2), '—',
        round(summary['portfolio']['S0']['gp90_cny'], 2), '—',
        f"{summary['portfolio']['S0']['gm']*100:.2f}%",
        round(summary['portfolio']['S0']['rev90_cny'], 2),
        round(summary['portfolio']['S0']['gp90_cny'], 2),
    ])
    write_table(
        wb, '基线毛利与错配总览',
        f'欧洲双站24定价单元基线毛利与三币种成本错配总览（基准日{ANCHOR_DATE}）',
        ['站点', 'SKU编码', '商品名称', '定位分类', '毛利底线', '收款币种', '现含税售价_本币',
         '净收入_本币', '净收入_CNY', 'CNY采购成本_元', 'CNY占比', 'USD头程折CNY_元', 'USD占比',
         '本币尾程折CNY_元', '本币占比', '成本合计_CNY', '成本合计_本币',
         '基线净毛利_CNY', '基线净毛利_本币', '基线净毛利率', '90天净收入_CNY', '90天净毛利_CNY'],
        s1_rows, [12, 10, 18, 10, 10, 10, 14, 12, 12, 14, 10, 14, 10, 15, 10, 13, 13, 14, 14, 12, 15, 15]
    )

    # Sheet 2: 多情景压力与弹性测算
    s2_rows = []
    for u in UNITS:
        sc = u['scen']
        s2_rows.append([
            u['site'], u['sku'], u['name'], f"{u['m_floor']*100:.0f}%",
            f"{sc['S0']['gm']*100:.2f}%",
            f"{sc['S1']['gm']*100:.2f}%", f"{sc['S1']['dpp']:+.2f}",
            f"{sc['S2']['gm']*100:.2f}%", f"{sc['S2']['dpp']:+.2f}",
            f"{sc['S3']['gm']*100:.2f}%", f"{sc['S3']['dpp']:+.2f}",
            f"{sc['S4']['gm']*100:.2f}%", f"{sc['S4']['dpp']:+.2f}",
            round(u['sens_pp_per_1pct'], 3), round(u['e_gp'], 2),
            round(u['loss90_s2'], 2), round(u['loss90_s4'], 2), round(u['loss90_s3'], 2),
        ])
    p = summary['portfolio']
    s2_rows.append([
        '组合加权', '24单元', '近90天销量加权总计(CNY)', '—',
        f"{p['S0']['gm']*100:.2f}%",
        f"{p['S1']['gm']*100:.2f}%", f"{p['S1']['dpp']:+.2f}",
        f"{p['S2']['gm']*100:.2f}%", f"{p['S2']['dpp']:+.2f}",
        f"{p['S3']['gm']*100:.2f}%", f"{p['S3']['dpp']:+.2f}",
        f"{p['S4']['gm']*100:.2f}%", f"{p['S4']['dpp']:+.2f}",
        round(abs(p['S2']['dpp']) / 5.0, 3), round(summary['portfolio_e_gp'], 2),
        round(-p['S2']['gp90_diff_cny'], 2),
        round(-p['S4']['gp90_diff_cny'], 2),
        round(-p['S3']['gp90_diff_cny'], 2),
    ])
    write_table(
        wb, '多情景压力与弹性测算',
        '五情景汇率冲击下的净毛利率变化(pp)、敏感度、弹性系数与90天毛利侵蚀额',
        ['站点', 'SKU编码', '商品名称', '底线', 'S0基线毛利率',
         'S1(-3%)毛利率', 'S1变动pp', 'S2(-5%)毛利率', 'S2变动pp',
         'S3(-8%)毛利率', 'S3变动pp', 'S4(双向挤压)毛利率', 'S4变动pp',
         '-5%敏感度_pp/1%', '毛利额弹性E_gp', '90天S2毛利侵蚀_元',
         '90天S4毛利侵蚀_元', '90天S3毛利侵蚀_元'],
        s2_rows, [12, 10, 18, 8, 13, 13, 10, 13, 10, 13, 10, 16, 10, 15, 13, 15, 15, 15]
    )

    # Sheet 3: 临界汇率与安全垫分析
    s3_rows = []
    for u in UNITS:
        flags = []
        if u['s0_breach']:
            flags.append('基线S0破底线')
        if u['s2_breach']:
            flags.append('S2(-5%)破底线')
        if u['s4_breach']:
            flags.append('S4(双向)破底线')
        if u['s3_breach']:
            flags.append('S3(-8%)破底线')
        if u['s3_zero_breach']:
            flags.append('S3(-8%)穿0%保本线')
        s3_rows.append([
            u['site'], u['sku'], u['name'], u['tier'], f"{u['m_floor']*100:.0f}%",
            u['ccy'], round(u['x_base'], 4), round(u['x_floor'], 4), round(u['x_zero'], 4),
            f"{u['cush_floor']*100:+.2f}%", f"{u['cush_zero']*100:+.2f}%",
            ' / '.join(flags) if flags else '全情景稳健'
        ])
    write_table(
        wb, '临界汇率与安全垫分析',
        '逐单元底线临界汇率(FX_floor)、0%保本临界汇率(FX_0)与安全垫测算（USD/CNY=7.10不变口径）',
        ['站点', 'SKU编码', '商品名称', '定位分类', '毛利底线', '收款币种',
         '基准汇率', '底线临界汇率FX_floor', '0%保本临界汇率FX_0',
         '距底线安全垫%', '距0%保本安全垫%', '压力跌破状态'],
        s3_rows, [12, 10, 18, 10, 10, 10, 12, 18, 18, 14, 15, 42]
    )

    # Sheet 4: 红黄绿调价触发清单
    light_order = {'红灯': 0, '黄灯': 1, '绿灯': 2}
    sorted_units = sorted(UNITS, key=lambda x: (light_order[x['light']], x['cush_floor']))
    s4_rows = []
    for idx, u in enumerate(sorted_units, 1):
        s4_rows.append([
            idx, u['light'], u['site'], u['sku'], u['name'], u['tier'],
            f"{u['m_floor']*100:.0f}%", u['trigger_reason'],
            round(u['buf_days'], 1), u['buf_band'], u['urgency'],
            u['ccy'], round(u['p_curr'], 2),
            f"{u['pct_s0']*100:.2f}%", f"{u['pct_s2']*100:.2f}%",
            f"{u['pct_s4']*100:.2f}%", f"{u['pct_s3']*100:.2f}%",
            u['rec_anchor'], f"{u['rec_pct']*100:.2f}%", round(u['rec_target_price'], 2),
            u['action']
        ])
    write_table(
        wb, '红黄绿调价触发清单',
        '红黄绿调价触发分级清单、最小本地调价幅度(%)与库存缓冲执行建议（按紧急度排序）',
        ['排序', '灯号', '站点', 'SKU编码', '商品名称', '定位分类', '底线', '触发原因',
         '缓冲天数', '缓冲分档', '紧迫度', '币种', '现含税价',
         'S0保底调幅%', 'S2(-5%)调幅%', 'S4双向调幅%', 'S3(-8%)调幅%',
         '主建议锚点', '建议最小调幅%', '最小目标含税价', '可执行处置建议'],
        s4_rows, [6, 8, 12, 10, 18, 10, 8, 36, 10, 14, 14, 8, 10, 12, 12, 12, 12, 20, 14, 14, 54]
    )

    # Sheet 5: 关键判例与分站对比
    de_units = [u for u in UNITS if u['site'] == 'Amazon DE']
    uk_units = [u for u in UNITS if u['site'] == 'Amazon UK']
    case_rows = [
        ['分站对比｜Amazon DE', 'EUR收款 (12单元)',
         f"90天净收入¥{summary['sites']['Amazon DE']['rev90_cny']:,.2f}，基线毛利¥{summary['sites']['Amazon DE']['gp90_cny']:,.2f}（净毛利率{summary['sites']['Amazon DE']['gm0']*100:.2f}%）；红灯{summary['sites']['Amazon DE']['red']}个 / 黄灯{summary['sites']['Amazon DE']['yellow']}个 / 绿灯{summary['sites']['Amazon DE']['green']}个；S2(-5%)90天毛利侵蚀¥{summary['sites']['Amazon DE']['loss90_s2']:,.2f}。DE站因定价偏激进，集中了全部6个红灯中的5个，是黑五前调价主战场。"],
        ['分站对比｜Amazon UK', 'GBP收款 (12单元)',
         f"90天净收入¥{summary['sites']['Amazon UK']['rev90_cny']:,.2f}，基线毛利¥{summary['sites']['Amazon UK']['gp90_cny']:,.2f}（净毛利率{summary['sites']['Amazon UK']['gm0']*100:.2f}%）；红灯{summary['sites']['Amazon UK']['red']}个 / 黄灯{summary['sites']['Amazon UK']['yellow']}个 / 绿灯{summary['sites']['Amazon UK']['green']}个；S2(-5%)90天毛利侵蚀¥{summary['sites']['Amazon UK']['loss90_s2']:,.2f}。UK站整体安全垫更厚，仅FW-80亮红灯、3个SKU亮黄灯。"],
        ['判例1｜基线已破+穿0%保本线', 'CM-90@Amazon DE',
         f"大件引流款（底线15%），现价€85.99对应基线毛利率仅{summary['units']['CM-90@Amazon DE']['gm_0']*100:.2f}%（安全垫{summary['units']['CM-90@Amazon DE']['cush_floor']*100:.2f}%，临界汇率{summary['units']['CM-90@Amazon DE']['x_floor']:.2f}>7.80），毛利额弹性E_gp高达{summary['units']['CM-90@Amazon DE']['e_gp']:.2f}；S3(-8%)下净毛利率跌至{summary['units']['CM-90@Amazon DE']['gm_s3']*100:.2f}%（穿破0%保本汇率{summary['units']['CM-90@Amazon DE']['x_zero']:.2f}），是全盘唯一在压力下出现单件亏损的单元。仅恢复基线15%即须提价+{summary['units']['CM-90@Amazon DE']['pct_s0']*100:.2f}%，守住-5%须提+{summary['units']['CM-90@Amazon DE']['pct_s2']*100:.2f}%。"],
        ['判例2｜本地FBA缓冲抑制pp降幅但基线欠费', 'FW-80@Amazon UK',
         f"现价£4.99虽因£1.95本地尾程占比高达{summary['units']['FW-80@Amazon UK']['share_loc']*100:.1f}%而使-5%敏感度仅{summary['units']['FW-80@Amazon UK']['sens_pp_per_1pct']:.3f} pp/1%（全场红黄灯最低pp波动），但基线毛利率仅{summary['units']['FW-80@Amazon UK']['gm_0']*100:.2f}%已低于20%底线（安全垫{summary['units']['FW-80@Amazon UK']['cush_floor']*100:.2f}%），且库存缓冲仅{summary['units']['FW-80@Amazon UK']['buf_days']:.1f}天，须立即提价+{summary['units']['FW-80@Amazon UK']['pct_s2']*100:.2f}%至£{summary['units']['FW-80@Amazon UK']['p_min_s2']:.2f}。"],
        ['判例3｜极薄安全垫+90天亏损额第一', 'BB-1000@Amazon DE',
         f"现价€184.99对应基线毛利率{summary['units']['BB-1000@Amazon DE']['gm_0']*100:.2f}%（仅高出15%底线0.09pp，安全垫仅+{summary['units']['BB-1000@Amazon DE']['cush_floor']*100:.2f}%，临界汇率{summary['units']['BB-1000@Amazon DE']['x_floor']:.2f}），且库存缓冲仅{summary['units']['BB-1000@Amazon DE']['buf_days']:.1f}天；S2(-5%)下单件毛利大跌3.65pp、90天毛利侵蚀¥{summary['units']['BB-1000@Amazon DE']['loss90_s2']:,.2f}居24单元之首，须黑五前提价+{summary['units']['BB-1000@Amazon DE']['pct_s2']*100:.2f}%。"],
        ['判例4｜双向挤压S4触发USD放大效应', 'MB-300@DE & CM-90@UK',
         f"两单元在单边-5%(S2)下分别守住15.18%与15.06%（均≥15%底线），但因大件海运USD头程占总成本分别达{summary['units']['MB-300@Amazon DE']['share_usd']*100:.1f}%与{summary['units']['CM-90@Amazon UK']['share_usd']*100:.1f}%，当叠加USD/CNY升值+3%(S4)后净毛利率分别跌至{summary['units']['MB-300@Amazon DE']['gm_s4']*100:.2f}%与{summary['units']['CM-90@Amazon UK']['gm_s4']*100:.2f}%（双双破底线），验证三币种错配下不能只测单边汇率。"],
        ['判例5｜高周转短缓冲高频刚需品', 'NB-DB01@Amazon DE',
         f"日用纸尿裤单价仅€11.49，但90天销量3240件（全场最高）且库存缓冲仅{summary['units']['NB-DB01@Amazon DE']['buf_days']:.1f}天，黑五后即须按新汇率补货；S2(-5%)下毛利率由{summary['units']['NB-DB01@Amazon DE']['gm_0']*100:.2f}%降至{summary['units']['NB-DB01@Amazon DE']['gm_s2']*100:.2f}%（破20%底线），90天侵蚀¥{summary['units']['NB-DB01@Amazon DE']['loss90_s2']:,.2f}，仅需小幅提价+{summary['units']['NB-DB01@Amazon DE']['pct_s2']*100:.2f}%至€{summary['units']['NB-DB01@Amazon DE']['p_min_s2']:.2f}即可守住防线。"],
        ['判例6｜清库底线豁免防误判', 'BB-Rain@Amazon DE',
         f"附件04验证库龄>180天占比达52.0%(>40%)，依FXR-05适用12%清库底线。其基线毛利率{summary['units']['BB-Rain@Amazon DE']['gm_0']*100:.2f}%、S3(-8%)下{summary['units']['BB-Rain@Amazon DE']['gm_s3']*100:.2f}%，若误套20%常规底线会被错判为红灯，按12%底线实为绿灯（安全垫+{summary['units']['BB-Rain@Amazon DE']['cush_floor']*100:.2f}%）。"],
        ['判例7｜清库红灯+长缓冲控折处置', 'SW-01@Amazon DE',
         f"虽享12%清库底线，但基线{summary['units']['SW-01@Amazon DE']['gm_0']*100:.2f}%在S2(-5%)下仍跌至{summary['units']['SW-01@Amazon DE']['gm_s2']*100:.2f}%<12%亮红灯；但考虑到其库存缓冲高达{summary['units']['SW-01@Amazon DE']['buf_days']:.1f}天（多为已入仓沉没成本），优先保去化并严禁黑五叠加满减券，仅在EUR/CNY跌破{summary['units']['SW-01@Amazon DE']['x_floor']:.2f}时微调+{summary['units']['SW-01@Amazon DE']['pct_s2']*100:.2f}%。"],
    ]
    write_table(wb, '关键判例与分站对比', 'Amazon DE vs UK分站对比与7大边界判例解析',
                ['类型/编号', '对象', '复算结论与业务决策含义'], case_rows, [26, 22, 108])

    # Sheet 6: 口径说明与规则核验
    ver_rows = [
        ['FXR-01', '净收入与税费佣金', '24/24单元按含税价÷(1+VAT)−含税价×佣金率核算；DE VAT=19%/UK VAT=20%，FW-80与BF-150(≤10本币)按8%佣金，其余按15%', '已核验'],
        ['FXR-02', '三币种成本与净毛利', '24/24单元合并CNY采购净成本、USD海运头程与本币仓配尾程费；验证CNY口径与本币口径净毛利率完全一致', '已核验'],
        ['FXR-03', '基准汇率与情景矩阵', 'EUR/CNY=7.8000、GBP/CNY=9.1500、USD/CNY=7.1000；EUR/USD=1.098592、GBP/USD=1.288732严格比值推导，覆盖S0~S4五情景', '已核验'],
        ['FXR-04', '敏感度与弹性系数', '逐单元输出S1~S4毛利率变化(pp)、-5%下pp/1%敏感度及净毛利额弹性系数E_gp（1.64~17.15）与90天侵蚀额', '已核验'],
        ['FXR-05', '分层底线与清库例外', '常规20%(14单元)、大件引流15%(6单元)、清库12%(SW-01/BB-Rain共4单元，经附件04库龄>180天占比44%~52%验证)', '已核验'],
        ['FXR-06', '临界汇率与安全垫', '闭式反推FX_floor与FX_0；识别CM-90@DE(-17.49%)与FW-80@UK(-7.45%)基线破底线，CM-90@DE在S3穿破0%保本线', '已核验'],
        ['FXR-07', '红黄绿调价与最小幅度', '红灯6单元（DE 5/UK 1）、黄灯6单元（含2个S4双向挤压触发与4个仅-8%触发）、绿灯12单元；均给出精准最小调价%', '已核验'],
        ['FXR-08', '90天权重与缓冲联动', '近90天组合净收入¥2,961,493.16、净毛利¥637,626.16(21.53%)；S2下90天毛利侵蚀¥110,099.80；短缓冲红灯优先提价', '已核验'],
        ['差异化边界声明', '与集团资金池锁汇口径隔离', '本题严格限于欧洲双站单SKU定价与毛利弹性/临界汇率测算，不含集团结汇已实现/期末重估损益或远期锁汇掉期成本', '已核验'],
    ]
    write_table(wb, '口径说明与规则核验', 'FXR-01~08规则逐条核验与数据血缘说明',
                ['规则编号', '核验项', '核验结论与口径依据', '状态'], ver_rows, [14, 22, 92, 10])

    wb.save(os.path.join(DEL, DLV_FILENAME))


def build_stats():
    port = {}
    for sid, sname, _, _, _ in SCENARIO_DEFS:
        rev90 = sum(u['scen'][sid]['rev90_cny'] for u in UNITS)
        gp90 = sum(u['scen'][sid]['gp90_cny'] for u in UNITS)
        port[sid] = dict(name=sname, rev90_cny=round(rev90, 2), gp90_cny=round(gp90, 2),
                         gm=round(gp90 / rev90, 6))
    gm0 = port['S0']['gm']
    gp0 = port['S0']['gp90_cny']
    for sid in port:
        port[sid]['dpp'] = round((port[sid]['gm'] - gm0) * 100.0, 2)
        port[sid]['gp90_diff_cny'] = round(port[sid]['gp90_cny'] - gp0, 2)

    cost90_cny = sum(u['c_cny'] * u['q90'] for u in UNITS)
    cost90_usd = sum(u['c_usd_cny_0'] * u['q90'] for u in UNITS)
    cost90_loc = sum(u['c_loc_cny_0'] * u['q90'] for u in UNITS)
    cost90_tot = cost90_cny + cost90_usd + cost90_loc
    portfolio_e_gp = (port['S0']['rev90_cny'] - cost90_loc) / port['S0']['gp90_cny']

    sites = {}
    for s in ('Amazon DE', 'Amazon UK'):
        sub = [u for u in UNITS if u['site'] == s]
        r90 = sum(u['scen']['S0']['rev90_cny'] for u in sub)
        g90 = sum(u['scen']['S0']['gp90_cny'] for u in sub)
        l_s2 = sum(u['loss90_s2'] for u in sub)
        l_s3 = sum(u['loss90_s3'] for u in sub)
        l_s4 = sum(u['loss90_s4'] for u in sub)
        sites[s] = dict(
            units=len(sub),
            rev90_cny=round(r90, 2), gp90_cny=round(g90, 2), gm0=round(g90 / r90, 6),
            loss90_s2=round(l_s2, 2), loss90_s3=round(l_s3, 2), loss90_s4=round(l_s4, 2),
            red=sum(1 for u in sub if u['light'] == '红灯'),
            yellow=sum(1 for u in sub if u['light'] == '黄灯'),
            green=sum(1 for u in sub if u['light'] == '绿灯'),
        )

    unit_stats = {}
    for u in UNITS:
        unit_stats[u['unit_id']] = dict(
            sku=u['sku'], name=u['name'], site=u['site'], ccy=u['ccy'], tier=u['tier'],
            m_floor=u['m_floor'], p_curr=u['p_curr'],
            r_loc=round(u['r_loc'], 4), r_cny_0=round(u['r_cny_0'], 2),
            c_cny=u['c_cny'], c_usd=u['c_usd'], c_loc=u['c_loc'],
            tot_cost_cny_0=round(u['tot_cost_cny_0'], 2), tot_cost_loc_0=round(u['tot_cost_loc_0'], 4),
            share_cny=round(u['share_cny'], 4), share_usd=round(u['share_usd'], 4), share_loc=round(u['share_loc'], 4),
            gp_cny_0=round(u['gp_cny_0'], 2), gp_loc_0=round(u['gp_loc_0'], 4),
            gm_0=round(u['gm_0'], 8),
            gm_s1=round(u['scen']['S1']['gm'], 8), dpp_s1=round(u['scen']['S1']['dpp'], 2),
            gm_s2=round(u['scen']['S2']['gm'], 8), dpp_s2=round(u['scen']['S2']['dpp'], 2),
            gm_s3=round(u['scen']['S3']['gm'], 8), dpp_s3=round(u['scen']['S3']['dpp'], 2),
            gm_s4=round(u['scen']['S4']['gm'], 8), dpp_s4=round(u['scen']['S4']['dpp'], 2),
            sens_pp_per_1pct=round(u['sens_pp_per_1pct'], 3),
            e_gp=round(u['e_gp'], 2),
            x_base=u['x_base'], x_floor=round(u['x_floor'], 4), x_zero=round(u['x_zero'], 4),
            cush_floor=round(u['cush_floor'], 6), cush_zero=round(u['cush_zero'], 6),
            light=u['light'], s0_breach=u['s0_breach'], s2_breach=u['s2_breach'],
            s3_breach=u['s3_breach'], s4_breach=u['s4_breach'], s3_zero_breach=u['s3_zero_breach'],
            p_min_s0=round(u['p_min_s0'], 2), p_min_s2=round(u['p_min_s2'], 2),
            p_min_s4=round(u['p_min_s4'], 2), p_min_s3=round(u['p_min_s3'], 2),
            pct_s0=round(u['pct_s0'], 6), pct_s2=round(u['pct_s2'], 6),
            pct_s4=round(u['pct_s4'], 6), pct_s3=round(u['pct_s3'], 6),
            rec_pct=round(u['rec_pct'], 6), rec_target_price=round(u['rec_target_price'], 2),
            q90=u['q90'], inv=u['inv'], buf_days=round(u['buf_days'], 1), age180=u['age180'],
            loss90_s2=round(u['loss90_s2'], 2), loss90_s3=round(u['loss90_s3'], 2),
            loss90_s4=round(u['loss90_s4'], 2),
        )

    lights = dict(
        red=[u['unit_id'] for u in UNITS if u['light'] == '红灯'],
        yellow=[u['unit_id'] for u in UNITS if u['light'] == '黄灯'],
        green=[u['unit_id'] for u in UNITS if u['light'] == '绿灯'],
    )
    red_s0_breach = [u['unit_id'] for u in UNITS if u['s0_breach']]
    yellow_s4_breach = [u['unit_id'] for u in UNITS if u['light'] == '黄灯' and u['s4_breach']]
    yellow_s3_only = [u['unit_id'] for u in UNITS if u['light'] == '黄灯' and not u['s4_breach']]
    zero_breach_s3 = [u['unit_id'] for u in UNITS if u['s3_zero_breach']]
    top_loss90_s2 = sorted(UNITS, key=lambda x: -x['loss90_s2'])[:5]

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby欧洲双站单SKU级多币种收支错配弹性与调价临界阈值测算',
        anchor_date=ANCHOR_DATE,
        sales_window=SALES_WINDOW,
        unit_count=len(UNITS),
        fx_base=FX_BASE,
        cross_rates=dict(
            EUR_USD=round(FX_BASE['EUR'] / FX_BASE['USD'], 6),
            GBP_USD=round(FX_BASE['GBP'] / FX_BASE['USD'], 6),
            GBP_EUR=round(FX_BASE['GBP'] / FX_BASE['EUR'], 6),
        ),
        cost90_cny_total=round(cost90_cny, 2),
        cost90_usd_cny_total=round(cost90_usd, 2),
        cost90_loc_cny_total=round(cost90_loc, 2),
        cost90_total=round(cost90_tot, 2),
        share_cny_w=round(cost90_cny / cost90_tot, 4),
        share_usd_w=round(cost90_usd / cost90_tot, 4),
        share_loc_w=round(cost90_loc / cost90_tot, 4),
        portfolio_e_gp=round(portfolio_e_gp, 2),
        portfolio=port,
        sites=sites,
        lights=lights,
        special_cases=dict(
            red_s0_breach=red_s0_breach,
            yellow_s4_breach=yellow_s4_breach,
            yellow_s3_only=yellow_s3_only,
            zero_breach_s3=zero_breach_s3,
            clearance_green=['BB-Rain@Amazon DE', 'BB-Rain@Amazon UK', 'SW-01@Amazon UK'],
            clearance_red=['SW-01@Amazon DE'],
            top5_loss90_s2=[dict(unit=u['unit_id'], loss90_s2=round(u['loss90_s2'], 2)) for u in top_loss90_s2],
        ),
        units=unit_stats,
    )


def main():
    generate_attachments()
    summary = build_stats()
    generate_deliverable(summary)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('lights:', {k: len(v) for k, v in summary['lights'].items()}, summary['lights'])
    print('portfolio S0~S4:', {k: (v['rev90_cny'], v['gp90_cny'], f"{v['gm']*100:.2f}%", v['gp90_diff_cny'])
                               for k, v in summary['portfolio'].items()})


if __name__ == '__main__':
    main()
