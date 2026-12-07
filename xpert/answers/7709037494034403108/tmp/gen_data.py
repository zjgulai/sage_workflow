#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037494034403108 制定采购谈判策略（P2 meta_hit=false）
场景：棉朵BloomBaby 2026 跨境智能喂养电器与婴儿监测硬件独家/半独家 ODM 供应商
      涨价应对与二次开发权谈判策略（USD 主口径 + USD/CNY=7.10 对照）。
      聚焦 BOM 成本水分拆解、交期爬坡与账期隐性损失、模具摊销补偿、排他保护条款、
      二次开发权 NRE 减免、双源切换成本与 1年/2年 BATNA 可信威胁博弈、ZOPA 与让步矩阵。
      与 T6（国内包材原料 CNY 多源锁价竞争）形成实质区隔。
产出：attachments/ x 5 + deliverables/ x 1（含真实 Excel 公式）+ tmp/stats.json。
"""
from decimal import Decimal, ROUND_HALF_UP
import json
import os
import sys

import openpyxl

def r2(val):
    return float(Decimal(str(val)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037494034403108'
ANCHOR_DATE = '2025-11-15'
FX_USD_CNY = 7.10
COST_OF_CAPITAL = 0.06  # 年化资金成本率 6.0%（NEG-01/05/06）

# ============================================================
# 原始输入数据：4 个跨境智能喂养与婴儿监测硬件 SKU
# 所有衍生指标（BOM公允底价、BATNA、ZOPA、目标成交价、4维降本收益）均由底层明细实时汇总计算
# ============================================================
SKUS = [
    dict(
        sku='FM-02',
        name='智能辅食料理机Pro',
        category='智能喂养电器',
        mode='独家ODM',
        incumbent_id='S-01',
        incumbent_name='智科精密电器（深圳）',
        backup_id='B-01',
        backup_name='粤丰智能厨电（佛山）',
        channels='Amazon US/DE/UK + Shopify + 北美门店(LA-P01/NY-P01)',
        q_demand=[3600, 4200, 4500, 5700],  # sum = 18,000
        retail_usd=69.00,
        margin_floor_pct=0.465,
        walk_away_margin_usd=25.42,  # 品牌保留毛利上限价
        base_fob_usd=24.00,
        quote_fob_usd=26.88,         # +12.00%
        quote_reason='宣称NTC温控升级、食品级硅胶涨价及人工能耗上涨',
        curr_dpo=45,
        prop_dpo=15,                 # 拟缩短30天
        curr_lead_days=35,
        prop_lead_days=45,           # 拟延长10天
        tooling_invest_usd=48000.00,
        tooling_amort_per_unit=1.60,
        tooling_threshold_units=30000,
        hist_cum_units=18000,        # 距门槛差12,000台；2026年采18,000台后累计36,000台，后6,000台免摊
        tooling_note='原合同约定满30,000台后停止摊销并移交模具所有权，现距门槛差12,000台',
        bom_items=[
            ('NTC高精度温控传感模组', 3.40, 0.95, 0.45, '1688/核心元器件行情核验实涨+0.45'),
            ('食品级铂金硅胶密封组件', 2.10, 0.52, 0.27, '硅胶大宗价核验实涨+0.27'),
            ('直流减速电机与刀头总成', 7.80, 0.48, 0.00, '铜/钢材季度均值持平，虚报+0.48驳回'),
            ('食品级PP/Tritan杯体外壳', 4.60, 0.35, 0.00, '注塑粒子环比微降，虚报+0.35驳回'),
            ('PCBA主控与电源线束', 3.20, 0.28, 0.00, '通用MCU价格稳定，虚报+0.28驳回'),
            ('组装人工制造费与模具摊销', 2.90, 0.30, 0.00, '含原1.60/台模具摊销，人工能耗虚报+0.30驳回'),
        ],
        backup_fob_usd=23.90,
        backup_cert_status='无UL1082/FDA接触整机报告，需开私模并重新送检',
        switch_weeks=16,
        ramp_weeks=5,
        weekly_demand_ramp=360,
        ramp_achieve_rate=0.60,      # 缺口40% -> 5*360*0.40 = 720台
        remedy_loss_per_unit=25.00,  # 空运补差+缺货毛利折损 -> 720*25 = 18,000
        switch_cost_items=[
            ('复制双腔蒸煮私模开模费', 34000.00, 'B-01需重开高精度蒸汽阀私模'),
            ('UL1082/CE-LVD/FDA食品接触认证费', 14000.00, '北美UL与欧盟欧盟食品级整机测试'),
            ('首件试产报废与温控标定费', 6000.00, '3批次小批试产及可靠性老化损耗'),
        ],
        ip_lock_desc='外壳外观ID专利归棉朵，但温控曲线PID参数及语音提示固件源码归S-01',
        excl_region='Amazon US/CA',
        excl_expiry='2026-06-30',
        excl_risk='中（欧盟Amazon DE/UK未覆盖排他，存在竞品贴牌换壳风险）',
        nre_per_rev_usd=8000.00,
        planned_revs_2026=1,
        nre_discount_target=0.50,    # 减免50%，节约4,000
        concession_give='承诺2026年保底锁量18,000台（2年滚动38,000台框架）；若单价压至$24.72底价可微调账期至Net 30',
        concession_get='目标价锁定$25.00（较报价降$1.88）；累计满30,000台后后6,000台剥离$1.60摊销（省$9,600）并移交模具产权；开放语音固件改版NRE减半；排他扩至EU/UK至2027-12',
        break_trigger='若S-01拒低于$25.42或拒绝30,000台满额转权条款，立即启动B-01 15%试产导入并在Q3分流',
    ),
    dict(
        sku='BM-500',
        name='2K智能婴儿看护监测仪',
        category='婴儿监测硬件',
        mode='独家ODM',
        incumbent_id='S-02',
        incumbent_name='联芯视讯科技（深圳）',
        backup_id='B-02',
        backup_name='敏视达电子（东莞）',
        channels='Amazon US/DE/UK + Shopify + TikTok Shop US/UK + 北美门店(LA-P01/NY-P01/SEA-P01)',
        q_demand=[2400, 2800, 3200, 3600],  # sum = 12,000
        retail_usd=119.00,
        margin_floor_pct=0.490,
        walk_away_margin_usd=40.80,
        base_fob_usd=38.00,
        quote_fob_usd=42.56,         # +12.00%
        quote_reason='宣称Wi-Fi6/BLE芯片与2K CMOS传感器紧缺涨价，并追加软件维护摊销',
        curr_dpo=60,
        prop_dpo=30,                 # 拟缩短30天
        curr_lead_days=40,
        prop_lead_days=55,           # 拟延长15天
        tooling_invest_usd=60000.00,
        tooling_amort_per_unit=0.00,
        tooling_threshold_units=0,   # 2024年已一次性NRE买断开模，无单台摊销争议
        hist_cum_units=16000,
        tooling_note='2024年已一次性结清$60,000开模费，单台不含摊销；核心矛盾为固件SDK锁死与排他到期',
        bom_items=[
            ('Wi-Fi6/BLE双模主控芯片', 9.20, 1.85, 0.92, '原厂代理商阶梯价实涨+0.92，余为虚报'),
            ('2K夜视CMOS图像传感器模组', 8.40, 1.15, 0.60, '光学sensor模组实涨+0.60'),
            ('双向语音与温湿度传感单元', 4.50, 0.36, 0.00, '国产替代方案稳价，虚报+0.36驳回'),
            ('阻燃ABS外壳与云台结构件', 6.10, 0.40, 0.00, '注塑件价格平稳，虚报+0.40驳回'),
            ('Type-C供电与加密芯片配件', 3.80, 0.25, 0.00, '常规器件无涨价，虚报+0.25驳回'),
            ('SMT贴片组装与加密烧录人工', 6.00, 0.55, 0.00, '未见人工调薪凭证，软件维护费不重复计入'),
        ],
        backup_fob_usd=38.60,
        backup_cert_status='具备通用安防PCBA，但需重做FCC/CE-RED射频与儿童隐私加密合规及App重构',
        switch_weeks=20,
        ramp_weeks=8,
        weekly_demand_ramp=250,
        ramp_achieve_rate=0.50,      # 缺口50% -> 8*250*0.50 = 1000台
        remedy_loss_per_unit=36.00,  # 1000*36 = 36,000
        switch_cost_items=[
            ('双目云台私模开模费', 50000.00, '含精密齿轮防夹手结构模具'),
            ('FCC ID/CE-RED/UKCA射频与隐私合规认证', 26000.00, '美欧英无线射频与GDPR/COPPA数据安全测试'),
            ('App SDK重构与云端推流联调费', 20000.00, '跨端SDK接口重写与200台工程样机路测'),
        ],
        ip_lock_desc='S-02控制底层MCU固件源码与哭声识别算法，禁止棉朵自主OTA二次开发（每次改版收$15,000 NRE）',
        excl_region='仅北美（美国）',
        excl_expiry='2026-03-31',
        excl_risk='极高（北美排他2026-03-31到期且欧洲无排他，S-02已向海外展商展示同款公模方案）',
        nre_per_rev_usd=15000.00,
        planned_revs_2026=2,
        nre_discount_target=0.70,    # 减免70%，节约21,000
        concession_give='放弃不现实的短期切源威胁，承诺2026–2027两年采购框架（保底26,000台），接受合理BOM涨幅至$40.16（≤$40.80红线）',
        concession_get='强制移交App SDK与OTA二次开发授权，2次改版NRE减免70%（省$21,000）；北美+欧洲排他期续签24个月；维持Net 60与40天交期（设15天芯片VMI备料池）并签180天退场BOM托管条款',
        break_trigger='若S-02拒签全球24个月排他或拒放SDK二次开发权，在维持过渡订单同时立项B-02做下一代二代机彻底替代',
    ),
    dict(
        sku='PT-03',
        name='恒温调奶水壶1.5L（智能控温款）',
        category='智能喂养电器',
        mode='半独家ODM',
        incumbent_id='S-03',
        incumbent_name='暖阳电器实业（中山）',
        backup_id='B-03',
        backup_name='润达小家电（顺德）',
        channels='Amazon US/DE/UK + TikTok Shop US + 天猫国际/京东国际 + 国内体验店(SH-S01/CD-S01)',
        q_demand=[7200, 7600, 8000, 9200],  # sum = 32,000
        retail_usd=32.90,
        margin_floor_pct=0.475,
        walk_away_margin_usd=8.95,
        base_fob_usd=8.40,
        quote_fob_usd=9.24,          # +10.00%
        quote_reason='宣称316L不锈钢与高硼硅玻璃及珠三角组装人工上涨',
        curr_dpo=30,
        prop_dpo=0,                  # 拟改为货到即付(Net 0)，缩短30天
        curr_lead_days=25,
        prop_lead_days=35,           # 拟延长10天
        tooling_invest_usd=22000.00,
        tooling_amort_per_unit=0.00,
        tooling_threshold_units=0,   # 棉朵全资开模拥有产权，无摊销争议
        hist_cum_units=42000,
        tooling_note='棉朵全额出资开模并持有所有权（模具仅存放在S-03工厂）；具备可信切换B-03能力',
        bom_items=[
            ('316L医用级不锈钢发热底盘', 2.35, 0.34, 0.14, '镍价与不锈钢卷板指数核算实涨+0.14'),
            ('高硼硅耐热玻璃壶身', 1.85, 0.22, 0.07, '玻璃管料实涨+0.07'),
            ('英国Strix同级温控器与NTC探头', 1.45, 0.12, 0.00, '集采长约稳价，虚报+0.12驳回'),
            ('阻燃底座与触摸显示PCBA', 1.55, 0.08, 0.00, '通用显示板无上涨，虚报+0.08驳回'),
            ('彩盒包装与组装人工费', 1.20, 0.08, 0.00, '纸箱包材稳中有降，虚报+0.08驳回'),
        ],
        backup_fob_usd=8.21,
        backup_cert_status='B-03已有成熟ETL/CE加热底座平台，仅需复制外观模并做整机食品级复测',
        switch_weeks=8,              # <=12周！强可信威胁
        ramp_weeks=4,
        weekly_demand_ramp=625,
        ramp_achieve_rate=0.68,      # 缺口32% -> 4*625*0.32 = 800台
        remedy_loss_per_unit=8.00,   # 800*8 = 6,400
        switch_cost_items=[
            ('复制玻璃壶盖与底座注塑模', 18000.00, '结构简单，4周可出T1样件'),
            ('ETL/CE/FDA食品接触整机复测', 9600.00, '借用B-03底层安规报告做衍生认证'),
            ('产线夹具与首单检具试产费', 4400.00, '治具调试与老化工装投入'),
        ],
        ip_lock_desc='温控逻辑简单，但S-03封锁底座按键触控板多语言语音菜单接口',
        excl_region='全球电商渠道',
        excl_expiry='2026-09-30',
        excl_risk='中低（棉朵持外观模具产权，但须防S-03微调底座后供货白牌）',
        nre_per_rev_usd=5000.00,
        planned_revs_2026=1,
        nre_discount_target=0.60,    # 减免60%，节约3,000
        concession_give='承诺给予S-03 70%主力份额（22,400台）且不立即全量转厂，换取平稳交期衔接',
        concession_get='利用2年期BATNA $8.81强压价至目标$8.66（较报价降$0.58），维持Net 30与25天交期；开放多语言菜单接口且NRE减免60%；保留随时切分30%给B-03权力',
        break_trigger='若S-03最终报价>$8.81（突破2年期BATNA）或坚持Net 0，Q1立即执行B-03 30%（9,600台）甚至100%全切',
    ),
    dict(
        sku='TP-02',
        name='智能蓝牙红外额温耳温枪',
        category='婴儿监测硬件',
        mode='半独家ODM',
        incumbent_id='S-04',
        incumbent_name='康泰传感电子（苏州）',
        backup_id='B-04',
        backup_name='捷瑞医疗电子（深圳）',
        channels='Amazon US/DE/UK + Shopify + Mercado Libre MX + 天猫国际 + 国内体验店(SH-S01/CD-S01)',
        q_demand=[5600, 5200, 6000, 7200],  # sum = 24,000
        retail_usd=29.90,
        margin_floor_pct=0.495,
        walk_away_margin_usd=7.44,
        base_fob_usd=7.20,
        quote_fob_usd=7.78,          # 名义+8.06%；剔除隐含0.40模具摊销后实涨+14.41%
        quote_reason='宣称红外热电堆传感器涨价与二类医疗体系年审费分摊',
        curr_dpo=45,
        prop_dpo=30,                 # 拟缩短15天
        curr_lead_days=30,
        prop_lead_days=40,           # 拟延长10天
        tooling_invest_usd=14000.00,
        tooling_amort_per_unit=0.40,
        tooling_threshold_units=35000,
        hist_cum_units=40000,        # 关键异常：已超免摊门槛5,000台！S-04未停收0.40/台且欠返5000*0.40=2,000
        tooling_note='【异常审计项】模具$14,000按$0.40/台摊销满35,000台即应免除，现已累采40,000台，S-04仍隐含收取$0.40/台且欠返超采5,000台=$2,000',
        bom_items=[
            ('医用级红外热电堆传感器', 2.45, 0.42, 0.26, '德国海曼替代料核算实涨+0.26'),
            ('蓝牙BLE5.2模组与抗干扰优化', 1.35, 0.06, -0.12, '新版单芯片SOC集成降本-0.12（原厂未扣减反报涨）'),
            ('LCD背光显示屏与按键组件', 1.05, 0.04, 0.00, '显示屏降价持平，虚报+0.04驳回'),
            ('ABS抗菌外壳与光学滤镜', 0.95, 0.03, 0.00, '料价稳定，虚报+0.03驳回'),
            ('标定校准人工与原隐含模具摊销', 1.40, 0.03, 0.00, '原价含$0.40超期模具摊销必须全额剥离，医疗年审属固定管理费不予单台转嫁'),
        ],
        backup_fob_usd=6.90,
        backup_cert_status='B-04已有FDA 510(k)/CE MDR二类医疗基底，需做OEM变更加注与蓝牙协议联调',
        switch_weeks=14,             # >12周且2年BATNA 7.90 > 7.78
        ramp_weeks=4,
        weekly_demand_ramp=450,
        ramp_achieve_rate=0.60,      # 缺口40% -> 4*450*0.40 = 720台
        remedy_loss_per_unit=10.00,  # 720*10 = 7,200
        switch_cost_items=[
            ('医疗级防尘光学外壳改型开模', 15000.00, '确保传感器腔体气密性一致'),
            ('FDA 510(k) OEM转注与CE MDR文档审核', 21000.00, '美欧二类医疗器械注册变更加注周期成本'),
            ('蓝牙App广播协议适配与校准治具', 4800.00, '体温补偿算法校准工装与SDK联调'),
        ],
        ip_lock_desc='医疗注册证（FDA 510(k)/CE MDR）挂靠S-04名下且未签LOA授权复用，蓝牙广播协议未公开',
        excl_region='北美+欧洲',
        excl_expiry='2026-08-31',
        excl_risk='中高（医疗注册证在S-04名下，若未获LOA授权将影响Amazon医疗器械合规审核）',
        nre_per_rev_usd=6000.00,
        planned_revs_2026=1,
        nre_discount_target=0.50,    # 减免50%，节约3,000
        concession_give='允许以名义微降/近乎平价的$7.19结算（实则在剔除$0.40摊销后给予S-04 $0.25合理利润缓冲），不立即切换主供',
        concession_get='先追回历史超采5,000台模具补偿$2,000并永久剥离$0.40摊销；强制签署FDA/CE LOA转授权与蓝牙协议开放（NRE减半省$3,000）；维持Net 45与30天交期',
        break_trigger='若S-04拒绝返还$2,000超采摊销或拒绝签署LOA，立即投入$12,000先行启动B-04二类证OEM预挂靠做远期替代',
    ),
]


# ============================================================
# 核心规则引擎（严格对应附件05 NEG-01 ~ NEG-08）
# ============================================================
def analyze_sku(s):
    demand = sum(s['q_demand'])
    # BOM 核验
    bom_base_sum = r2(sum(x[1] for x in s['bom_items']))
    assert abs(bom_base_sum - s['base_fob_usd']) < 1e-6, f"{s['sku']} BOM基数不平"
    bom_claimed_chg = r2(sum(x[2] for x in s['bom_items']))
    assert abs(s['base_fob_usd'] + bom_claimed_chg - s['quote_fob_usd']) < 1e-6, f"{s['sku']} 报价不平"
    bom_actual_chg = r2(sum(x[3] for x in s['bom_items']))

    # NEG-02：超期模具摊销剥离（历史累采 > 免摊门槛时，先剥离单台隐含摊销）
    over_units = max(0, s['hist_cum_units'] - s['tooling_threshold_units']) if s['tooling_threshold_units'] > 0 else 0
    strip_amort = s['tooling_amort_per_unit'] if over_units > 0 else 0.00
    hist_clawback_usd = r2(over_units * s['tooling_amort_per_unit'])

    # 2026 年跨门槛后免摊收益（历史未达标但 2026 年内累计跨过门槛）
    future_free_units = 0
    if s['tooling_threshold_units'] > 0 and s['hist_cum_units'] < s['tooling_threshold_units']:
        if s['hist_cum_units'] + demand > s['tooling_threshold_units']:
            future_free_units = s['hist_cum_units'] + demand - s['tooling_threshold_units']
    future_amort_save_usd = r2(future_free_units * s['tooling_amort_per_unit'])
    tooling_audit_total_usd = r2(hist_clawback_usd + future_amort_save_usd)

    fair_floor_usd = r2(s['base_fob_usd'] - strip_amort + bom_actual_chg)
    padding_per_unit = r2(s['quote_fob_usd'] - fair_floor_usd)

    # NEG-03：双源切换成本与 1年/2年 BATNA
    one_time_switch_usd = r2(sum(x[1] for x in s['switch_cost_items']))
    gap_units = int(round(s['ramp_weeks'] * s['weekly_demand_ramp'] * (1.0 - s['ramp_achieve_rate'])))
    ramp_loss_usd = r2(gap_units * s['remedy_loss_per_unit'])
    total_switch_cost_usd = r2(one_time_switch_usd + ramp_loss_usd)
    batna_1y_usd = r2(s['backup_fob_usd'] + total_switch_cost_usd / demand)
    batna_2y_usd = r2(s['backup_fob_usd'] + total_switch_cost_usd / (2 * demand))

    if batna_2y_usd < s['quote_fob_usd'] and s['switch_weeks'] <= 12:
        strategy_type = '双源竞争压价型'
        credibility = '强可信威胁(可立即70/30分流)'
        zopa_coef = 0.25
    elif batna_2y_usd < s['quote_fob_usd']:
        strategy_type = '阶梯锁量培育型'
        credibility = '中长期可信威胁(2年锁量+二源培育)'
        zopa_coef = 0.40
    elif strip_amort > 0:
        strategy_type = '审计反制赎买型'
        credibility = '弱BATNA(禁空喊切源，走主权/审计赎买)'
        zopa_coef = 0.50
    else:
        strategy_type = '技术锁死赎买型'
        credibility = '弱BATNA(禁空喊切源，走主权/审计赎买)'
        zopa_coef = 0.50

    # NEG-04：Walk-Away 与 ZOPA
    walk_away_usd = min(s['walk_away_margin_usd'], batna_2y_usd)
    zopa_width_usd = r2(walk_away_usd - fair_floor_usd)
    assert zopa_width_usd >= 0, f"{s['sku']} 无ZOPA"
    opening_offer_usd = r2(fair_floor_usd * 0.98)
    target_price_usd = r2(fair_floor_usd + zopa_coef * zopa_width_usd)
    target_price_cny = r2(target_price_usd * FX_USD_CNY)

    # 金额汇总
    base_spend_usd = r2(s['base_fob_usd'] * demand)
    quote_spend_usd = r2(s['quote_fob_usd'] * demand)
    target_spend_usd = r2(target_price_usd * demand)
    unit_cut_usd = r2(s['quote_fob_usd'] - target_price_usd)
    price_saving_usd = r2(unit_cut_usd * demand)

    # NEG-05/06：账期缩短与交期延长隐性成本
    dpo_shrink_days = s['curr_dpo'] - s['prop_dpo']
    lead_ext_days = s['prop_lead_days'] - s['curr_lead_days']
    dpo_defend_usd = r2(quote_spend_usd * dpo_shrink_days / 365.0 * COST_OF_CAPITAL)
    lead_defend_usd = r2(quote_spend_usd * lead_ext_days / 365.0 * COST_OF_CAPITAL)
    terms_defend_usd = r2(dpo_defend_usd + lead_defend_usd)

    # 二次开发 NRE 节约
    nre_baseline_usd = r2(s['nre_per_rev_usd'] * s['planned_revs_2026'])
    nre_saving_usd = r2(nre_baseline_usd * s['nre_discount_target'])

    total_benefit_usd = r2(price_saving_usd + tooling_audit_total_usd + terms_defend_usd + nre_saving_usd)
    total_benefit_cny = r2(total_benefit_usd * FX_USD_CNY)

    return dict(
        sku=s['sku'],
        name=s['name'],
        mode=s['mode'],
        incumbent_id=s['incumbent_id'],
        incumbent_name=s['incumbent_name'],
        backup_id=s['backup_id'],
        backup_name=s['backup_name'],
        demand=demand,
        base_fob_usd=s['base_fob_usd'],
        quote_fob_usd=s['quote_fob_usd'],
        quote_pct=round((s['quote_fob_usd'] - s['base_fob_usd']) / s['base_fob_usd'] * 100, 2),
        bom_claimed_chg=bom_claimed_chg,
        bom_actual_chg=bom_actual_chg,
        strip_amort=strip_amort,
        over_units=over_units,
        hist_clawback_usd=hist_clawback_usd,
        future_free_units=future_free_units,
        future_amort_save_usd=future_amort_save_usd,
        tooling_audit_total_usd=tooling_audit_total_usd,
        fair_floor_usd=fair_floor_usd,
        padding_per_unit=padding_per_unit,
        walk_away_margin_usd=s['walk_away_margin_usd'],
        one_time_switch_usd=one_time_switch_usd,
        gap_units=gap_units,
        ramp_loss_usd=ramp_loss_usd,
        total_switch_cost_usd=total_switch_cost_usd,
        batna_1y_usd=batna_1y_usd,
        batna_2y_usd=batna_2y_usd,
        walk_away_usd=walk_away_usd,
        zopa_width_usd=zopa_width_usd,
        zopa_coef=zopa_coef,
        opening_offer_usd=opening_offer_usd,
        target_price_usd=target_price_usd,
        target_price_cny=target_price_cny,
        unit_cut_usd=unit_cut_usd,
        cut_pct_vs_quote=round(unit_cut_usd / s['quote_fob_usd'] * 100, 2),
        net_pct_vs_base=round((target_price_usd - s['base_fob_usd']) / s['base_fob_usd'] * 100, 2),
        strategy_type=strategy_type,
        credibility=credibility,
        base_spend_usd=base_spend_usd,
        quote_spend_usd=quote_spend_usd,
        target_spend_usd=target_spend_usd,
        price_saving_usd=price_saving_usd,
        dpo_shrink_days=dpo_shrink_days,
        lead_ext_days=lead_ext_days,
        dpo_defend_usd=dpo_defend_usd,
        lead_defend_usd=lead_defend_usd,
        terms_defend_usd=terms_defend_usd,
        nre_baseline_usd=nre_baseline_usd,
        nre_saving_usd=nre_saving_usd,
        total_benefit_usd=total_benefit_usd,
        total_benefit_cny=total_benefit_cny,
    )


ANALYSIS = {s['sku']: analyze_sku(s) for s in SKUS}
SKU_IDS = [s['sku'] for s in SKUS]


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
# 5 份原始输入附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01 硬件采购需求与现有合同台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    req_rows = []
    for s in SKUS:
        a = ANALYSIS[s['sku']]
        req_rows.append([
            s['sku'], s['name'], s['category'], s['channels'],
            s['q_demand'][0], s['q_demand'][1], s['q_demand'][2], s['q_demand'][3],
            a['demand'], s['retail_usd'], f"{s['margin_floor_pct']*100:.1f}%",
            s['walk_away_margin_usd'], round(s['walk_away_margin_usd'] * FX_USD_CNY, 2)
        ])
    write_table(
        wb, '2026采购需求预测',
        f'棉朵BloomBaby 2026跨境智能硬件采购需求与保留毛利上限（基准日 {ANCHOR_DATE}，USD/CNY={FX_USD_CNY:.2f}）',
        ['SKU编码', '商品名称', '品类', '跨境主销渠道', '2026Q1需求', '2026Q2需求',
         '2026Q3需求', '2026Q4需求', '年需求总量(台)', '建议零售价(USD)', '目标毛利率底线',
         '保留毛利上限价(USD)', '保留毛利上限价(CNY)'],
        req_rows, [10, 24, 14, 42, 11, 11, 11, 11, 13, 14, 14, 18, 18]
    )

    con_rows = []
    for s in SKUS:
        con_rows.append([
            s['sku'], s['incumbent_id'], s['incumbent_name'], s['mode'],
            s['base_fob_usd'], round(s['base_fob_usd'] * FX_USD_CNY, 2),
            f"Net {s['curr_dpo']}", s['curr_lead_days'],
            s['tooling_invest_usd'], s['tooling_amort_per_unit'], s['tooling_threshold_units'],
            s['hist_cum_units'], s['tooling_note']
        ])
    write_table(
        wb, '现有ODM合同与模具台账',
        '在合作ODM供应商现行合同条款与模具摊销台账（截至2025-11）',
        ['SKU编码', '供应商ID', '在合作供应商', '供应模式', '2025基准FOB(USD)',
         '2025基准FOB(CNY)', '现行账期', '基准交期(天)', '模具总投入(USD)',
         '单台摊销(USD)', '免摊门槛(台)', '历史累计已采(台)', '模具与合同状态备注'],
        con_rows, [10, 10, 22, 12, 16, 16, 10, 12, 15, 14, 14, 16, 52]
    )

    write_table(
        wb, '口径说明', '需求预测与合同台账口径说明',
        ['口径项', '定义说明'],
        [
            ['汇率锚点', f'主口径为 FOB USD；人民币对照统一按 USD/CNY = {FX_USD_CNY:.2f} 折算'],
            ['保留毛利上限价', '扣除平台佣金、头程物流、目的地关税及售后损耗后，守住品类毛利率底线的最高可承受FOB采购价'],
            ['模具摊销门槛', '约定单台摊销的SKU在累计采购量达到免摊门槛后，须立即停止单台加收并处理超采返还/产权移交'],
            ['跨境渠道范围', 'Amazon US/DE/UK、Shopify独立站、TikTok Shop US/UK、Mercado Libre MX及北美门店(LA-P01/NY-P01/SEA-P01)'],
        ], [20, 92]
    )
    wb.save(os.path.join(ATT, '附件01_硬件采购需求与现有合同台账.xlsx'))

    # ---------- 附件02 供应商涨价诉求与BOM成本核验 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    qt_rows = []
    for s in SKUS:
        a = ANALYSIS[s['sku']]
        qt_rows.append([
            s['sku'], s['incumbent_id'], s['incumbent_name'],
            s['base_fob_usd'], s['quote_fob_usd'], f"+{a['quote_pct']:.2f}%",
            round(s['quote_fob_usd'] * FX_USD_CNY, 2),
            f"Net {s['curr_dpo']}", f"Net {s['prop_dpo']}" if s['prop_dpo'] > 0 else '货到即付(Net 0)',
            s['curr_lead_days'], s['prop_lead_days'], s['quote_reason']
        ])
    write_table(
        wb, '原厂2026涨价与条款诉求',
        '原厂提交的2026年度涨价报价与账期/交期调整诉求汇总',
        ['SKU编码', '供应商ID', '在合作供应商', '2025基准FOB(USD)', '原厂2026报价(USD)',
         '名义涨幅', '原厂报价(CNY)', '现行账期', '拟调整账期', '现行交期(天)', '拟调整交期(天)', '涨价宣称理由'],
        qt_rows, [10, 10, 22, 16, 16, 10, 14, 10, 16, 12, 14, 48]
    )

    bom_rows = []
    for s in SKUS:
        for item, base_c, claim_c, act_c, note in s['bom_items']:
            bom_rows.append([
                s['sku'], item, base_c, claim_c, round(base_c + claim_c, 2),
                act_c, round(base_c + act_c, 2), round(claim_c - act_c, 2), note
            ])
    write_table(
        wb, 'BOM分项成本拆解核验',
        '采购工程团队对4款智能硬件BOM分项涨价水分核验明细（单位：USD/台）',
        ['SKU编码', 'BOM成本分项', '2025基准成本(USD)', '原厂宣称变动(USD)', '原厂报价分项(USD)',
         '工程核验实际变动(USD)', '核验公允分项(USD)', '虚报水分(USD)', '工程核验依据'],
        bom_rows, [10, 26, 16, 16, 16, 18, 16, 14, 48]
    )

    term_rows = []
    for s in SKUS:
        a = ANALYSIS[s['sku']]
        term_rows.append([
            s['sku'], a['demand'], s['quote_fob_usd'], a['quote_spend_usd'],
            a['dpo_shrink_days'], a['dpo_defend_usd'],
            a['lead_ext_days'], a['lead_defend_usd'], a['terms_defend_usd']
        ])
    write_table(
        wb, '交期与账期附加影响',
        f'原厂账期缩短与交期延长隐性资金损失测算基础表（年化资金成本率 {COST_OF_CAPITAL*100:.1f}%）',
        ['SKU编码', '年需求量(台)', '原厂报价(USD)', '原厂报价年采购额(USD)',
         '账期缩短天数(天)', '账期缩短年资金损失(USD)', '交期延长天数(天)',
         '交期延长库存资金损失(USD)', '商务条款隐性损失合计(USD)'],
        term_rows, [10, 13, 14, 20, 16, 22, 16, 24, 24]
    )
    wb.save(os.path.join(ATT, '附件02_供应商涨价诉求与BOM成本核验.xlsx'))

    # ---------- 附件03 双源切换评估与BATNA基准数据 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bk_rows = []
    for s in SKUS:
        a = ANALYSIS[s['sku']]
        bk_rows.append([
            s['sku'], s['backup_id'], s['backup_name'], s['backup_fob_usd'],
            round(s['backup_fob_usd'] * FX_USD_CNY, 2),
            s['switch_weeks'], s['ramp_weeks'], f"{s['ramp_achieve_rate']*100:.0f}%",
            s['backup_cert_status']
        ])
    write_table(
        wb, '备选供应商报价与认证评估',
        '备选ODM供应商报价、安规认证缺口与切换周期评估',
        ['SKU编码', '备选ID', '备选供应商', '备选裸机报价(USD)', '备选报价(CNY)',
         '切源总周期(周)', '爬坡期(周)', '爬坡期产能达成率', '认证与导入前置条件'],
        bk_rows, [10, 10, 22, 18, 14, 14, 12, 16, 56]
    )

    sw_rows = []
    for s in SKUS:
        for cost_item, amt, note in s['switch_cost_items']:
            sw_rows.append([s['sku'], s['backup_id'], cost_item, amt, round(amt * FX_USD_CNY, 2), note])
    write_table(
        wb, '一次性切换成本明细',
        '切源开模、安规/医疗认证与试产一次性切换成本明细',
        ['SKU编码', '备选ID', '一次性切换费用项', '费用金额(USD)', '费用金额(CNY)', '测算说明'],
        sw_rows, [10, 10, 32, 15, 15, 48]
    )

    rp_rows = []
    for s in SKUS:
        a = ANALYSIS[s['sku']]
        rp_rows.append([
            s['sku'], a['demand'], s['ramp_weeks'], s['weekly_demand_ramp'],
            f"{(1-s['ramp_achieve_rate'])*100:.0f}%", a['gap_units'],
            s['remedy_loss_per_unit'], a['ramp_loss_usd'], a['one_time_switch_usd'],
            a['total_switch_cost_usd'], a['batna_1y_usd'], a['batna_2y_usd']
        ])
    write_table(
        wb, '爬坡期产能缺口与BATNA基准',
        '爬坡期断货/空运补救损失与1年期/2年期BATNA等效单价汇总',
        ['SKU编码', '年需求量(台)', '爬坡期(周)', '爬坡周均需求(台)', '产能缺口率',
         '爬坡欠产台数(台)', '单台补救损失(USD)', '爬坡中断损失(USD)', '一次性切换成本(USD)',
         '总切换成本(USD)', '1年期BATNA(USD)', '2年期BATNA(USD)'],
        rp_rows, [10, 13, 11, 16, 11, 15, 16, 16, 18, 16, 16, 16]
    )
    wb.save(os.path.join(ATT, '附件03_双源切换评估与BATNA基准数据.xlsx'))

    # ---------- 附件04 二次开发权与排他条款风险评估 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ip_rows = []
    for s in SKUS:
        a = ANALYSIS[s['sku']]
        ip_rows.append([
            s['sku'], s['incumbent_id'], s['ip_lock_desc'],
            s['nre_per_rev_usd'], s['planned_revs_2026'], a['nre_baseline_usd'],
            f"{s['nre_discount_target']*100:.0f}%", a['nre_saving_usd']
        ])
    write_table(
        wb, '二次开发权与IP锁死清单',
        '各SKU固件/SDK/协议二次开发权锁死现状与2026 NRE降费目标',
        ['SKU编码', '供应商ID', '二次开发权与IP现状描述', '单次改版NRE报价(USD)',
         '2026计划迭代次数', 'NRE原预算总额(USD)', '目标减免比例', '可节约NRE(USD)'],
        ip_rows, [10, 10, 60, 18, 16, 18, 14, 16]
    )

    ex_rows = []
    for s in SKUS:
        ex_rows.append([
            s['sku'], s['incumbent_id'], s['excl_region'], s['excl_expiry'],
            s['excl_risk'], s['concession_get']
        ])
    write_table(
        wb, '排他保护与合规认证壁垒',
        '区域排他保护到期风险、认证转授权(LOA)与条款谈判诉求',
        ['SKU编码', '供应商ID', '现行排他区域', '排他到期日', '竞品截胡/合规风险', '排他与IP条款谈判目标'],
        ex_rows, [10, 10, 18, 12, 46, 56]
    )
    wb.save(os.path.join(ATT, '附件04_二次开发权与排他条款风险评估.xlsx'))

    # ---------- 附件05 采购谈判策略规则与ZOPA决策口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['NEG-01', '汇率与资金成本口径',
         f'主口径为FOB USD；辅助人民币对照按统一锚点 USD/CNY={FX_USD_CNY:.2f} 折算。企业年化资金成本率 r={COST_OF_CAPITAL*100:.1f}%。',
         '全表统一锚点'],
        ['NEG-02', '公允目标底价与模具摊销剥离',
         '当历史累计采购量>免摊门槛时（如TP-02累采40,000>35,000），须先从基准价剥离单台隐含模具摊销费，并追回超采台数×单台摊销的欠返金额；再加工程核验BOM净变动得公允目标底价：公允底价=基准FOB-超期剥离摊销+BOM实际净变动。对2026年内跨门槛SKU（如FM-02），须锁定跨门槛后剩余台数免收摊销。',
         '防虚高基数涨价'],
        ['NEG-03', 'BATNA等效单价与可信威胁分型',
         '切源总切换成本=一次性切换成本（开模+认证+试产）+爬坡期中断损失（欠产台数×单台补救损失）。1年期BATNA=备选报价+总切换成本/年需求量；2年期BATNA=备选报价+总切换成本/(2×年需求量)。分型规则：① 2年期BATNA<原厂报价且切换周期<=12周→「双源竞争压价型（强可信威胁）」；② 2年期BATNA<原厂报价且切换周期>12周→「阶梯锁量培育型（中长期可信威胁）」；③ 2年期BATNA>=原厂报价且存在超期摊销→「审计反制赎买型（弱BATNA）」；④ 其余2年期BATNA>=原厂报价→「技术锁死赎买型（弱BATNA）」。',
         '严禁弱BATNA空喊切源'],
        ['NEG-04', 'Walk-Away上限、ZOPA与目标成交价',
         'Walk-Away有效上限=MIN(保留毛利上限价, 2年期BATNA)。ZOPA宽度=Walk-Away有效上限-公允目标底价。开局锚定还盘价=ROUND(公允底价×0.98, 2)。目标成交价按策略分型动态落点：双源竞争压价型取公允底价+0.25×ZOPA；阶梯锁量培育型取公允底价+0.40×ZOPA；技术锁死赎买型与审计反制赎买型取公允底价+0.50×ZOPA（以合理成本换取IP/排他/LOA主权）。',
         '全部价格保留2位小数'],
        ['NEG-05', '账期缩短资金损失核算',
         f'账期缩短年资金损失(USD)=ROUND(原厂报价年采购额×(现行DPO-拟定DPO)/365×{COST_OF_CAPITAL:.2f}, 2)。坚守现行账期即形成对应防退让收益。',
         '与单价联动让步'],
        ['NEG-06', '交期延长库存资金损失核算',
         f'交期延长库存资金损失(USD)=ROUND(原厂报价年采购额×(拟定交期-现行交期)/365×{COST_OF_CAPITAL:.2f}, 2)。原则上坚守现行交期底线，对长周期芯片类要求VMI半成品备料池。',
         '保旺季供应链韧性'],
        ['NEG-07', '二次开发权与排他条款规则',
         '拒绝接受「只涨价不开放IP/不延展排他」。强/中可信威胁SKU强制开放接口并减免50%~60% NRE；弱BATNA SKU通过2年锁量换取SDK/OTA授权、70% NRE减免、24个月排他续期及180天退场BOM托管/FDA LOA授权。',
         '防止长期技术绑架'],
        ['NEG-08', '四维综合降本避险总收益口径',
         '四维综合收益=单价谈判降本（(原厂报价-目标成交价)×年需求量）+模具审计收益（超采追回+年内跨门槛剥离）+条款防退让保卫（账期保卫+交期保卫）+二次开发NRE减免节约。',
         '可审计总绩效指标'],
    ]
    write_table(
        wb, '策略规则总表', '2026跨境智能硬件ODM采购谈判规则总表（NEG-01~NEG-08）',
        ['规则编号', '规则名称', '规则公式与决策标准', '管控目的'],
        rules, [12, 24, 96, 24]
    )

    write_table(
        wb, '策略分型矩阵', 'BATNA分型→ZOPA落点系数→执行策略速查',
        ['策略分型', '判定条件', 'ZOPA落点系数', '核心打法', '备胎/份额部署'],
        [
            ['双源竞争压价型', '2年期BATNA<原厂报价 且 切换周期<=12周', '0.25', '强可信威胁压价+多语菜单接口开放', '保留70%主供，随时切分30%~100%给B厂'],
            ['阶梯锁量培育型', '2年期BATNA<原厂报价 且 切换周期>12周', '0.40', '2年框架锁量+达门槛模具剥离转权', '保留85%主供，Q3导入B厂试产15%培育二源'],
            ['审计反制赎买型', '2年期BATNA>=原厂报价 且 存在超期摊销>0', '0.50', '追回超采欠返+剥离虚高摊销+强制LOA授权', '主供100%过渡，先行预挂靠B厂二类医疗证'],
            ['技术锁死赎买型', '2年期BATNA>=原厂报价 且 无超期摊销', '0.50', '让渡部分BOM成本换SDK/OTA与24月全球排他+180天退场托管', '主供100%稳供，同步立项二代机去锁定'],
        ], [18, 34, 14, 44, 38]
    )
    wb.save(os.path.join(ATT, '附件05_采购谈判策略规则与ZOPA决策口径.xlsx'))


# ============================================================
# 交付工作簿生成（6个Sheet，真实Excel公式驱动）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------- Sheet 1: 策略总览（公式引用 Sheet 2/3/4） ----------
    s1_headers = [
        'SKU编码', '商品名称', '供应模式', '年需求量(台)',
        '2025基准采购额(USD)', '原厂报价总额(USD)', '目标成交价(USD)', '目标成交总额(USD)',
        '单价谈判降本(USD)', '模具审计收益(USD)', '条款防退让保卫(USD)', '二次开发NRE降费(USD)',
        '四维综合收益(USD)', '四维综合收益(CNY)', '切源威胁可信度', '谈判策略分型'
    ]
    s1_rows = []
    for idx, s in enumerate(SKUS, start=3):
        s1_rows.append([
            f"='BOM核验与ZOPA测算'!A{idx}",
            f"='BOM核验与ZOPA测算'!B{idx}",
            s['mode'],
            f"='BOM核验与ZOPA测算'!C{idx}",
            f"=ROUND('BOM核验与ZOPA测算'!D{idx}*D{idx},2)",
            f"=ROUND('BOM核验与ZOPA测算'!E{idx}*D{idx},2)",
            f"='BOM核验与ZOPA测算'!Q{idx}",
            f"=ROUND(G{idx}*D{idx},2)",
            f"='BOM核验与ZOPA测算'!T{idx}",
            f"='模具条款与让步矩阵'!H{idx}",
            f"='模具条款与让步矩阵'!M{idx}",
            f"='模具条款与让步矩阵'!N{idx}",
            f"=ROUND(I{idx}+J{idx}+K{idx}+L{idx},2)",
            f"=ROUND(M{idx}*{FX_USD_CNY},2)",
            f"='双源切换与BATNA博弈'!O{idx}",
            f"='BOM核验与ZOPA测算'!O{idx}",
        ])
    # Row 7 合计行
    s1_rows.append([
        '合计', '4款智能喂养与监测硬件', '独家×2/半独家×2',
        '=SUM(D3:D6)', '=SUM(E3:E6)', '=SUM(F3:F6)', '-', '=SUM(H3:H6)',
        '=SUM(I3:I6)', '=SUM(J3:J6)', '=SUM(K3:K6)', '=SUM(L3:L6)',
        '=SUM(M3:M6)', '=SUM(N3:N6)', '分型治理闭环', '四维联合降本避险'
    ])
    # Row 8-10 经营汇总指标行
    s1_rows.append(['关键口径校验', '原厂名义涨价总冲击(USD)', '', '', '', '=F7-E7', '名义涨幅(%)', '=ROUND((F7-E7)/E7,4)', '', '', '', '', '', '', '', ''])
    s1_rows.append(['关键口径校验', '目标成交净采购额(扣除模具审计收益后 USD)', '', '', '', '', '净采购总额(USD)', '=H7-J7', '相对2025净涨幅(%)', '=ROUND((H7-J7-E7)/E7,4)', '', '', '', '', '', ''])
    write_table(
        wb, '策略总览',
        f'棉朵BloomBaby 2026跨境智能硬件ODM采购谈判策略总览（USD主口径 + USD/CNY={FX_USD_CNY:.2f}）',
        s1_headers, s1_rows, [12, 24, 14, 12, 18, 18, 14, 18, 16, 16, 18, 18, 18, 18, 30, 18]
    )

    # ---------- Sheet 2: BOM核验与ZOPA测算 ----------
    s2_headers = [
        'SKU编码', '商品名称', '年需求量(台)', '2025基准FOB(USD)', '原厂2026报价(USD)',
        '原厂名义涨幅', '核验BOM净变动(USD)', '超期模具剥离(USD)', '公允目标底价(USD)',
        '原厂虚报水分(USD)', '保留毛利上限(USD)', '2年期BATNA(USD)', 'Walk-Away上限(USD)',
        'ZOPA宽度(USD)', '谈判策略类型', '开局锚定还盘(USD)', '目标成交价(USD)',
        '目标成交价(CNY)', '单台压降(USD)', '单价年降本(USD)'
    ]
    s2_rows = []
    for idx, s in enumerate(SKUS, start=3):
        a = ANALYSIS[s['sku']]
        s2_rows.append([
            s['sku'], s['name'], a['demand'], s['base_fob_usd'], s['quote_fob_usd'],
            f"=ROUND((E{idx}-D{idx})/D{idx},4)",
            a['bom_actual_chg'], a['strip_amort'],
            f"=ROUND(D{idx}-H{idx}+G{idx},2)",
            f"=ROUND(E{idx}-I{idx},2)",
            s['walk_away_margin_usd'],
            f"='双源切换与BATNA博弈'!L{idx}",
            f"=MIN(K{idx},L{idx})",
            f"=ROUND(M{idx}-I{idx},2)",
            f"='双源切换与BATNA博弈'!N{idx}",
            f"=ROUND(I{idx}*0.98,2)",
            f"=ROUND(I{idx}+IF(O{idx}=\"双源竞争压价型\",0.25,IF(O{idx}=\"阶梯锁量培育型\",0.40,0.50))*N{idx},2)",
            f"=ROUND(Q{idx}*{FX_USD_CNY},2)",
            f"=ROUND(E{idx}-Q{idx},2)",
            f"=ROUND(S{idx}*C{idx},2)"
        ])
    s2_rows.append([
        '合计', '4款硬件合计', '=SUM(C3:C6)', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '=SUM(T3:T6)'
    ])
    write_table(
        wb, 'BOM核验与ZOPA测算',
        'BOM工程核验、公允目标底价、Walk-Away上限与ZOPA目标成交价测算（NEG-02/NEG-04）',
        s2_headers, s2_rows, [10, 22, 12, 16, 16, 12, 16, 16, 16, 16, 16, 16, 16, 14, 18, 16, 16, 16, 14, 16]
    )

    # ---------- Sheet 3: 双源切换与BATNA博弈 ----------
    s3_headers = [
        'SKU编码', '备选供应商', '年需求量(台)', '原厂2026报价(USD)', '备选裸机报价(USD)',
        '一次性切换成本(USD)', '切源周期(周)', '爬坡欠产台数(台)', '单台补救损失(USD)',
        '爬坡中断损失(USD)', '总切换成本(USD)', '2年期BATNA(USD)', '1年期BATNA(USD)',
        '策略分型', '切源威胁可信度', '建议份额与二源部署'
    ]
    s3_rows = []
    for idx, s in enumerate(SKUS, start=3):
        a = ANALYSIS[s['sku']]
        share_note = {
            'FM-02': '主供S-01占85%，Q3起导入B-01试产15%作为二源培育',
            'BM-500': '主供S-02占100%，签24个月排他+SDK托管；同步立项B-02做二代机',
            'PT-03': f"主供S-03占70%+备选B-03占30%动态制衡（若拒${ANALYSIS['PT-03']['target_price_usd']:.2f}则全面切换）",
            'TP-02': '主供S-04占100%过渡，先行$12,000启动B-04二类证预挂靠备胎',
        }[s['sku']]
        s3_rows.append([
            s['sku'], f"{s['backup_id']} {s['backup_name']}",
            f"='BOM核验与ZOPA测算'!C{idx}",
            f"='BOM核验与ZOPA测算'!E{idx}",
            s['backup_fob_usd'], a['one_time_switch_usd'], s['switch_weeks'],
            a['gap_units'], s['remedy_loss_per_unit'],
            f"=ROUND(H{idx}*I{idx},2)",
            f"=F{idx}+J{idx}",
            f"=ROUND(E{idx}+K{idx}/(2*C{idx}),2)",
            f"=ROUND(E{idx}+K{idx}/C{idx},2)",
            f"=IF(AND(L{idx}<D{idx},G{idx}<=12),\"双源竞争压价型\",IF(L{idx}<D{idx},\"阶梯锁量培育型\",IF('BOM核验与ZOPA测算'!H{idx}>0,\"审计反制赎买型\",\"技术锁死赎买型\")))",
            f"=IF(AND(L{idx}<D{idx},G{idx}<=12),\"强可信威胁(可立即70/30分流)\",IF(L{idx}<D{idx},\"中长期可信威胁(2年锁量+二源培育)\",\"弱BATNA(禁空喊切源，走主权/审计赎买)\"))",
            share_note
        ])
    s3_rows.append([
        '合计', '4款备选评估', '=SUM(C3:C6)', '-', '-', '=SUM(F3:F6)', '-', '=SUM(H3:H6)', '-',
        '=SUM(J3:J6)', '=SUM(K3:K6)', '-', '-', '-', '-', '按1年与2年BATNA分型决策'
    ])
    write_table(
        wb, '双源切换与BATNA博弈',
        '双源切换总成本核算与1年期/2年期BATNA可信威胁判定（NEG-03）',
        s3_headers, s3_rows, [10, 24, 12, 16, 16, 18, 12, 16, 16, 16, 16, 16, 16, 18, 30, 44]
    )

    # ---------- Sheet 4: 模具条款与让步矩阵 ----------
    s4_headers = [
        'SKU编码', '在合作供应商', '历史累采(台)', '免摊门槛(台)', '单台摊销(USD)',
        '历史超采追回(USD)', '2026跨门槛剥离(USD)', '模具审计收益合计(USD)',
        '账期缩短天数(天)', '交期延长天数(天)', '账期保卫收益(USD)',
        '交期保卫收益(USD)', '条款保卫合计(USD)', '二次开发NRE降费(USD)'
    ]
    s4_rows = []
    for idx, s in enumerate(SKUS, start=3):
        a = ANALYSIS[s['sku']]
        s4_rows.append([
            s['sku'], s['incumbent_name'], s['hist_cum_units'], s['tooling_threshold_units'],
            s['tooling_amort_per_unit'],
            f"=IF(AND(D{idx}>0,C{idx}>D{idx}),ROUND((C{idx}-D{idx})*E{idx},2),0)",
            f"=IF(AND(D{idx}>0,C{idx}<D{idx},C{idx}+'BOM核验与ZOPA测算'!C{idx}>D{idx}),ROUND((C{idx}+'BOM核验与ZOPA测算'!C{idx}-D{idx})*E{idx},2),0)",
            f"=F{idx}+G{idx}",
            a['dpo_shrink_days'], a['lead_ext_days'],
            f"=ROUND(('BOM核验与ZOPA测算'!C{idx}*'BOM核验与ZOPA测算'!E{idx})*I{idx}/365*{COST_OF_CAPITAL},2)",
            f"=ROUND(('BOM核验与ZOPA测算'!C{idx}*'BOM核验与ZOPA测算'!E{idx})*J{idx}/365*{COST_OF_CAPITAL},2)",
            f"=K{idx}+L{idx}",
            a['nre_saving_usd']
        ])
    s4_rows.append([
        '合计', '4款合同条款核算', '-', '-', '-', '=SUM(F3:F6)', '=SUM(G3:G6)', '=SUM(H3:H6)',
        '-', '-', '=SUM(K3:K6)', '=SUM(L3:L6)', '=SUM(M3:M6)', '=SUM(N3:N6)'
    ])
    ws4 = write_table(
        wb, '模具条款与让步矩阵',
        '模具摊销补偿审计、账期/交期隐性条款保卫与四维联动让步矩阵（NEG-02/05/06/07）',
        s4_headers, s4_rows, [10, 22, 13, 13, 14, 16, 18, 18, 15, 15, 16, 16, 16, 18]
    )
    # 下半部分：四维联动让步矩阵
    ws4.append([])
    ws4.append(['四维联动让步矩阵（Concession Matrix）'])
    ws4.cell(row=9, column=1).font = openpyxl.styles.Font(bold=True, size=11)
    cm_headers = ['SKU编码', '我方可交换让步筹码', '强制换取对方让步项', '不可突破底线', '熔断触发动作']
    ws4.append(cm_headers)
    style_header(ws4, 10, len(cm_headers))
    for s in SKUS:
        a = ANALYSIS[s['sku']]
        ws4.append([
            s['sku'], s['concession_give'], s['concession_get'],
            f"单价≤${a['walk_away_usd']:.2f}；账期底线Net {s['curr_dpo']}（FM-02换底价可至Net 30）；交期≤{s['curr_lead_days']}天",
            s['break_trigger']
        ])
    wrap_all(ws4, min_row=2)

    # ---------- Sheet 5: 分阶段谈判剧本与执行路线 ----------
    grand_usd = r2(sum(ANALYSIS[k]['total_benefit_usd'] for k in SKU_IDS))
    grand_cny = r2(sum(ANALYSIS[k]['total_benefit_cny'] for k in SKU_IDS))
    floors_str = '/'.join(f"${ANALYSIS[k]['fair_floor_usd']:.2f}" for k in SKU_IDS)
    opens_str = '/'.join(f"${ANALYSIS[k]['opening_offer_usd']:.2f}" for k in SKU_IDS)
    targets_str = '/'.join(f"${ANALYSIS[k]['target_price_usd']:.2f}" for k in SKU_IDS)
    st_headers = ['阶段', '时间窗口', '主责团队', '核心谈判动作与策略', '阶段交付与验收标准']
    st_rows = [
        ['第一阶段：审计摸底与备胎启动', '2025-11-18 ~ 2025-11-30', '采购工程+成本财务+法务',
         '向4家原厂发送BOM核验质疑函及历史模具台账审计函；同步向B-03(PT-03)发样件复测RFQ，向B-04(TP-02)询二类医疗证挂靠报价。',
         f'锁定公允底价({floors_str})与TP-02 $2,000超采铁证。'],
        ['第二阶段：首轮开局锚定与发难', '2025-12-01 ~ 2025-12-12', '跨境硬件采购经理',
         f'亮出开局锚定还盘价({opens_str})；对S-04先拍出$2,000模具返还要求与$0.40摊销剥离；对S-03明确出示B-03 8周切源时间表。',
         '打破原厂+8%~+12%涨价预期，把谈判拉回ZOPA区间内。'],
        ['第三阶段：筹码交换与分流施压', '2025-12-13 ~ 2025-12-26', '供应链总监+法务+研发',
         f'对S-02/S-01打「2年锁量换IP主权与排他」牌（换SDK/OTA减免70% NRE、全球24月排他、满3万台模具产权移交）；对S-03发70/30分流通知书。',
         f'完成单价逼近目标成交价({targets_str})与排他/LOA草案确认。'],
        ['第四阶段：收官锁约与熔断执行', '2025-12-27 ~ 2026-01-15', '采购总监+VP审批',
         '正式签署2026年度补充协议与IP/排他附件；对拒不妥协条目按熔断开关启动B-03 30%分流或B-01/B-04备胎导入。',
         f'实现四维降本避险${grand_usd:,.2f}（CNY {grand_cny:,.2f}）正式落地锁定。'],
    ]
    ws5 = write_table(
        wb, '分阶段谈判剧本与执行路线',
        '2026跨境智能硬件ODM谈判四阶段执行剧本与异常判例复盘',
        st_headers, st_rows, [22, 22, 22, 62, 48]
    )
    ws5.append([])
    ws5.append(['关键异常与博弈判例说明'])
    ws5.cell(row=8, column=1).font = openpyxl.styles.Font(bold=True, size=11)
    ws5.append(['SKU编码', '判例类型', '策略与数据复算逻辑'])
    style_header(ws5, 9, 3)
    case_notes = [
        ['TP-02', '异常审计：超额模具摊销未剥离',
         f"原合同模具$14,000按$0.40/台摊销满35,000台免除，但截至2025-11已采40,000台（超采5,000台）。S-04未退$2,000且在$7.20基价中仍藏$0.40摊销。先剥离后真实基价仅$6.80，加BOM实涨$0.14得公允底价${ANALYSIS['TP-02']['fair_floor_usd']:.2f}；目标价${ANALYSIS['TP-02']['target_price_usd']:.2f}看似平价实则给足合理缓冲，同时追回$2,000并拿FDA/CE LOA授权。"],
        ['BM-500', '弱BATNA技术锁死与主权赎买',
         f"1年期BATNA(${ANALYSIS['BM-500']['batna_1y_usd']:.2f})和2年期BATNA(${ANALYSIS['BM-500']['batna_2y_usd']:.2f})均高于原厂报价${ANALYSIS['BM-500']['quote_fob_usd']:.2f}，且切换需20周、一次性+中断总成本达$132,000。若盲目威胁切厂会被看穿。正确打法是在Walk-Away(${ANALYSIS['BM-500']['walk_away_usd']:.2f})内落点${ANALYSIS['BM-500']['target_price_usd']:.2f}（ZOPA 50%），用2年锁量换取SDK/OTA开放（NRE省$21,000）+北美/欧洲24月排他+180天退场BOM托管。"],
        ['PT-03', '强可信威胁：70/30双源压价',
         f"备选B-03报价${SKUS[2]['backup_fob_usd']:.2f}，切换仅8周、总切换成本$38,400。2年期BATNA=${ANALYSIS['PT-03']['batna_2y_usd']:.2f}低于原厂报价${ANALYSIS['PT-03']['quote_fob_usd']:.2f}及我方毛利上限${SKUS[2]['walk_away_margin_usd']:.2f}！故以0.25系数强势锚定目标价${ANALYSIS['PT-03']['target_price_usd']:.2f}，并以70/30分流施压。"],
        ['FM-02', '中长期可信威胁与跨门槛转权',
         f"1年期BATNA(${ANALYSIS['FM-02']['batna_1y_usd']:.2f})>报价(${ANALYSIS['FM-02']['quote_fob_usd']:.2f})不可切，但2年期BATNA(${ANALYSIS['FM-02']['batna_2y_usd']:.2f})<报价(${ANALYSIS['FM-02']['quote_fob_usd']:.2f})具备中长期威胁。通过2年锁量压价至${ANALYSIS['FM-02']['target_price_usd']:.2f}，且2026年采满12,000台即跨过30,000台免摊门槛，后6,000台直接剥离$1.60/台摊销再省$9,600并取回模具产权。"],
    ]
    for cn in case_notes:
        ws5.append(cn)
    wrap_all(ws5, min_row=2)

    # ---------- Sheet 6: 口径说明与数据血缘 ----------
    cal_rows = [
        ['汇率与资金成本（NEG-01）', f'FOB USD主口径；CNY对照按USD/CNY={FX_USD_CNY:.2f}；年化资金成本率r={COST_OF_CAPITAL*100:.1f}%', '附件01/05'],
        ['公允目标底价（NEG-02）', '公允底价 = 2025基准FOB - 超期剥离模具摊销 + 工程核验BOM净变动', '附件02/05'],
        ['BATNA等效单价（NEG-03）', '总切换成本 = 一次性切换成本 + 爬坡欠产台数×单台补救损失；1年期=备选报价+总切换/年需求；2年期=备选报价+总切换/(2×年需求)', '附件03/05'],
        ['ZOPA与目标价（NEG-04）', 'Walk-Away=MIN(保留毛利上限, 2年BATNA)；ZOPA=Walk-Away-公允底价；目标价=公允底价+分型系数(0.25/0.40/0.50)×ZOPA', '附件01/03/05'],
        ['条款保卫收益（NEG-05/06）', '账期保卫=年报价采购额×缩短天数/365×6%；交期保卫=年报价采购额×延长天数/365×6%', '附件02/05'],
        ['二次开发与NRE（NEG-07）', '可节约NRE = 单次改版NRE × 2026迭代次数 × 协议减免比例', '附件04/05'],
        ['四维综合收益（NEG-08）', '单价谈判降本 + 模具审计收益（超采追回+跨门槛剥离） + 条款防退让保卫 + 二次开发NRE降费', '策略总览Sheet'],
    ]
    write_table(
        wb, '口径说明与数据血缘',
        '指标计算口径与附件01~05数据血缘映射表',
        ['口径项目', '公式与判定规则定义', '溯源依据'],
        cal_rows, [24, 86, 22]
    )

    out_path = os.path.join(DEL, '2026跨境智能硬件ODM采购谈判策略与ZOPA决策台账.xlsx')
    wb.save(out_path)


def build_stats():
    total_demand = sum(ANALYSIS[k]['demand'] for k in SKU_IDS)
    total_base_spend = r2(sum(ANALYSIS[k]['base_spend_usd'] for k in SKU_IDS))
    total_quote_spend = r2(sum(ANALYSIS[k]['quote_spend_usd'] for k in SKU_IDS))
    total_target_spend = r2(sum(ANALYSIS[k]['target_spend_usd'] for k in SKU_IDS))
    total_price_saving = r2(sum(ANALYSIS[k]['price_saving_usd'] for k in SKU_IDS))
    total_tooling_audit = r2(sum(ANALYSIS[k]['tooling_audit_total_usd'] for k in SKU_IDS))
    total_terms_defend = r2(sum(ANALYSIS[k]['terms_defend_usd'] for k in SKU_IDS))
    total_nre_saving = r2(sum(ANALYSIS[k]['nre_saving_usd'] for k in SKU_IDS))
    grand_benefit_usd = r2(sum(ANALYSIS[k]['total_benefit_usd'] for k in SKU_IDS))
    grand_benefit_cny_sum = r2(sum(ANALYSIS[k]['total_benefit_cny'] for k in SKU_IDS))
    grand_benefit_cny_mul = r2(grand_benefit_usd * FX_USD_CNY)
    net_target_spend_usd = r2(total_target_spend - total_tooling_audit)

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026跨境智能喂养电器与婴儿监测硬件独家/半独家ODM涨价应对与二次开发权谈判策略',
        anchor_date=ANCHOR_DATE,
        fx_usd_cny=FX_USD_CNY,
        cost_of_capital=COST_OF_CAPITAL,
        sku_count=len(SKUS),
        total_demand=total_demand,
        totals=dict(
            base_spend_usd=total_base_spend,
            base_spend_cny=r2(total_base_spend * FX_USD_CNY),
            quote_spend_usd=total_quote_spend,
            quote_spend_cny=r2(total_quote_spend * FX_USD_CNY),
            nominal_hike_usd=r2(total_quote_spend - total_base_spend),
            nominal_hike_pct=r2((total_quote_spend - total_base_spend) / total_base_spend * 100),
            target_spend_usd=total_target_spend,
            target_spend_cny=r2(total_target_spend * FX_USD_CNY),
            net_target_spend_usd=net_target_spend_usd,
            net_target_spend_cny=r2(net_target_spend_usd * FX_USD_CNY),
            net_hike_pct_after_tooling=r2((net_target_spend_usd - total_base_spend) / total_base_spend * 100),
            price_saving_usd=total_price_saving,
            price_saving_cny=r2(total_price_saving * FX_USD_CNY),
            tooling_audit_usd=total_tooling_audit,
            tooling_audit_cny=r2(total_tooling_audit * FX_USD_CNY),
            terms_defend_usd=total_terms_defend,
            terms_defend_cny=r2(total_terms_defend * FX_USD_CNY),
            nre_saving_usd=total_nre_saving,
            nre_saving_cny=r2(total_nre_saving * FX_USD_CNY),
            grand_benefit_usd=grand_benefit_usd,
            grand_benefit_cny=grand_benefit_cny_sum,
            grand_benefit_cny_by_total=grand_benefit_cny_mul,
            total_switch_cost_all_skus_usd=r2(sum(ANALYSIS[k]['total_switch_cost_usd'] for k in SKU_IDS)),
        ),
        skus=ANALYSIS,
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
    for k in SKU_IDS:
        a = ANALYSIS[k]
        print(
            k, a['name'],
            f"dem={a['demand']}",
            f"base={a['base_fob_usd']}",
            f"quote={a['quote_fob_usd']}",
            f"floor={a['fair_floor_usd']}",
            f"walk={a['walk_away_usd']}",
            f"batna1={a['batna_1y_usd']}",
            f"batna2={a['batna_2y_usd']}",
            f"zopa={a['zopa_width_usd']}",
            f"open={a['opening_offer_usd']}",
            f"target={a['target_price_usd']}(CNY {a['target_price_cny']})",
            f"type={a['strategy_type']}",
            f"benefit={a['total_benefit_usd']}"
        )
    print('TOTALS:', json.dumps(stats['totals'], ensure_ascii=False))


if __name__ == '__main__':
    main()
