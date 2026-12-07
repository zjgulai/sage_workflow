#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056716091035434 资本项目与投资者沟通工作流 > 评估资本项目回报
场景：MX-WH-AUTO 墨西哥海外仓（蒙特雷）自动化分拣升级项目回报评估。
      基准情形NPV为负/IRR<WACC→建议暂缓或优化重报；含三情景与敏感性。
生成 attachments(5份xlsx) + deliverables(1份) + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave72_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = '2025-11-05'

BASE_M = W.mx_metrics()
BULL_M = W.mx_metrics(ship_list=[int(s * 1.15) for s in W.MX_SHIP_FORE], err_loss=12.0, labor_cost=W.MX_LABOR_COST * 1.08)
BEAR_M = W.mx_metrics(ship_list=[int(s * 0.90) for s in W.MX_SHIP_FORE], err_loss=7.0)
# 敏感性（基准FCF）：折现率±2pct / 出库量±10% / 错拣损失±30%
def npv_of(cfs, r): return sum(cf / (1 + r) ** (i + 1) for i, cf in enumerate(cfs))
BASE_CFS = W.mx_fcf()
SENS = {
 'wacc10': npv_of(BASE_CFS, 0.10), 'wacc14': npv_of(BASE_CFS, 0.14),
 'ship_dn10': W.mx_metrics(ship_list=[int(s * 0.90) for s in W.MX_SHIP_FORE])['npv'],
 'err_dn30': W.mx_metrics(err_loss=W.MX_ERR_LOSS * 0.7)['npv'],
 'ship_up10': W.mx_metrics(ship_list=[int(s * 1.10) for s in W.MX_SHIP_FORE])['npv'],
}

# ============ 附件01 项目说明与投资明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '项目说明'
hdr = ['项目要素', '内容']
data = [
 ['项目编号', 'MX-WH-AUTO-2026'],
 ['项目名称', '墨西哥海外仓（蒙特雷）自动化分拣升级'],
 ['发起部门', '供应链中心-海外仓运营'],
 ['仓库概况', '蒙特雷租赁仓3,200㎡，2025年实际出库440,000件，现有分拣人工12人'],
 ['项目目标', '自动分拣线+WMS升级，分拣人工12人→6人，错拣率0.80%→0.30%，产能480,000→700,000件/年'],
 ['总投资', 480000],
 ['投产计划', '2026-01~06设备采购安装，2026-07-01投产，试运行30天验收'],
 ['预测期', '2026-2030（2026年按半年度收益口径）'],
 ['评估基准', '折现率WACC=12%；回报门槛=NPV>0且IRR≥12%'],
 ['评估范围', '基准/乐观/悲观三情景+单因素敏感性+替代方案对比'],
]
style_sheet(ws, hdr, data, [16, 120],
 '棉朵BloomBaby · 附件01 MX-WH-AUTO项目说明与投资明细（基准日2025-11-05）',
 notes=['口径说明：①金额均为USD；②出库量预测见附件02；③收益测算参数见附件02/03；④评估规则见附件04。'], freeze=2)

ws2 = wb.create_sheet('投资明细')
hdr2 = ['序号', '预算科目', '金额USD', '资本化口径', '说明']
data2 = []
for i, (cid, nm, amt, cap, note) in enumerate(W.MX_CAPEX_ITEMS, 1):
    data2.append([cid, nm, amt, cap, note])
data2.append(['合计', '—', W.MX_CAPEX_TOTAL, '—', '与项目总投资一致'])
style_sheet(ws2, hdr2, data2, [8, 44, 14, 18, 40],
 '棉朵BloomBaby · 附件01 项目投资明细',
 notes=['口径：固定资产部分（分拣线268,000+WMS90,000+充电周转78,000=436,000）按5年直线摊销，培训试运行44,000费用化；摊销自2026-08验收次月起。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_项目说明与投资明细.xlsx'))

# ============ 附件02 收益测算依据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '收益参数'
hdr = ['参数', '基准值', '口径/来源', '敏感区间']
data = [
 ['预测出库量（件/年）', '2026:500,000 / 2027:560,000 / 2028:620,000 / 2029:680,000 / 2030:740,000', '供应链中心预测（Mercado Libre MX订单趋势外推）', '±10%'],
 ['分拣人工节省', '6人×18,600 USD/年=111,600 USD/年', '人工12人→6人；单人年综合用工成本18,600（墨西哥含社保）', '人工单价±10%'],
 ['错拣率改善', '0.80%→0.30%（降幅0.50pct）', '设备商承诺+同类项目实测', '—'],
 ['单件错拣损失', '9.50 USD/件', '退货运费+补发+平台罚款+差评成本（财务口径）', '±30%'],
 ['手工产能上限', '480,000件/年', '现有12人两班制实测', '—'],
 ['自动化产能上限', '700,000件/年', '设备商产能报告', '—'],
 ['溢出外租成本', '0.48 USD/件', '临时仓租赁+外包分拣综合单价（附件05可比方案）', '—'],
 ['年维保+软件+能耗', '84,000 USD/年', '维保42,000+软件许可24,000+能耗增量18,000', '—'],
 ['2026年收益口径', '半年度（2026-07-01投产）', '人工/错拣/产能收益按50%折算，维保按半年度42,000', '—'],
]
style_sheet(ws, hdr, data, [22, 56, 52, 14],
 '棉朵BloomBaby · 附件02 MX-WH-AUTO收益测算依据',
 notes=['口径说明：①错拣损失节省=(错拣率差0.50pct)×出库量×单件损失9.50；②产能价值=手工产能溢出成本-自动化产能溢出成本，溢出=出库量-产能上限（下限0）×0.48；③2026年为半年度口径。'], freeze=4)

ws2 = wb.create_sheet('出库量预测')
hdr2 = ['年份', '预测出库量(件)', '同比', '依据']
data2 = [
 [2025, 440000, '—', '实际（ERP出库统计）'],
 [2026, 500000, '+13.6%', 'ML MX站GMV+12%外推+旺季备货'],
 [2027, 560000, '+12.0%', 'ML扩品+独立站西语站上线'],
 [2028, 620000, '+10.7%', '拉美多站点铺货'],
 [2029, 680000, '+9.7%', '区域履约中心化'],
 [2030, 740000, '+8.8%', '成熟期增速收敛'],
]
style_sheet(ws2, hdr2, data2, [10, 18, 10, 60],
 '棉朵BloomBaby · 附件02 出库量预测（件/年）',
 notes=['口径：出库量=仓库实际出库件数（不含退货入库）；预测为基准情形，乐观/悲观情景调整见附件04。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_收益测算依据.xlsx'))

# ============ 附件03 历史运营数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史运营'
hdr = ['指标', '数值', '口径', '期间']
data = [
 ['年出库量', '440,000件', 'ERP出库统计', '2025全年'],
 ['月均出库量', '约36,700件', '440,000÷12', '2025全年'],
 ['分拣人工', '12人', '两班制', '2025-10-31'],
 ['单人月产能', '约3,060件/月', '440,000÷12人÷12月', '2025实测'],
 ['错拣率', '0.80%', '错拣数/出库数', '2025全年（平台抽检+退货记录）'],
 ['错拣损失构成', '退货运费40%+补发25%+平台罚款20%+差评赔付15%', '财务口径', '2025全年'],
 ['手工产能上限', '480,000件/年', '12人×3,060件/月×13周×2班折算', '2025实测上限'],
 ['仓库租赁', '3,200㎡', '蒙特雷工业园', '2024-2027租约'],
 ['Mercado Libre MX占比', '仓库出库量62%', '按渠道拆分', '2025全年'],
 ['旺季峰值月', '11月（双11）约58,000件', '月度出库', '2025-11'],
]
style_sheet(ws, hdr, data, [20, 30, 50, 16],
 '棉朵BloomBaby · 附件03 墨西哥海外仓历史运营数据（2025年度）',
 notes=['口径说明：①错拣率=错拣订单数/出库订单数；②单件错拣损失9.50美元为财务口径（退货运费+补发+平台罚款+差评赔付加权）；③产能上限为两班制满负荷实测值。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_历史运营数据.xlsx'))

# ============ 附件04 回报评估规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
hdr = ['规则编号', '规则名称', '口径', '说明']
data = [
 ['EV-01', '折现率', 'WACC=12%', '财务部资本成本统一口径'],
 ['EV-02', '回报门槛', 'NPV>0且IRR≥WACC 12%→通过；NPV≤0或IRR<12%→不通过', '资本项目统一门槛'],
 ['EV-03', '自由现金流', 'FCF=年净收益-资本开支（2026年净收益按半年度口径）', '收益=人工节省+错拣节省+产能价值-维保能耗'],
 ['EV-04', '情景定义', '基准=附件02参数；乐观=出库量×1.15+错拣损失12.0+人工单价+8%；悲观=出库量×0.90+错拣损失7.0', '三情景必须全部测算'],
 ['EV-05', '敏感性', '对折现率±2pct、出库量±10%、错拣损失-30%做单因素敏感性', '输出NPV变动'],
 ['EV-06', '静态回收期', '累计FCF首次转正时点（年+小数）；永不转正记为"不回收"', '不折现口径'],
 ['EV-07', '结论分级', '基准通过→建议立项；基准不通过但乐观通过→"暂缓/优化重报"并列触发条件；三情景均不通过→"不建议立项"', '结论须给出条件与触发指标'],
 ['EV-08', '替代方案对比', '须与附件05替代方案（继续手工+外租溢出）对比增量效益', '产能价值即增量对比结果'],
]
style_sheet(ws, hdr, data, [10, 16, 66, 44],
 '棉朵BloomBaby · 附件04 资本项目回报评估规则 EV-01~08（2025-11版）',
 notes=['说明：本规则适用于FY2026资本项目回报评估；情景参数以附件02/04为准，不得自设参数。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_回报评估规则.xlsx'))

# ============ 附件05 替代方案与可比 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '替代方案'
hdr = ['方案', '内容', '年成本USD', '说明']
data = [
 ['方案A-维持现状', '手工分拣12人+产能溢出外租', '人工223,200+溢出外租（按出库量-480,000×0.48）', '2026年溢出20,000件=9,600；2027年80,000件=38,400；2028年140,000件=67,200；2029年200,000件=96,000；2030年260,000件=124,800'],
 ['方案B-自动化升级', '本项目：人工6人+自动产能700,000+维保84,000', '人工111,600+维保84,000+残余溢出（2030年40,000件=19,200）', '见附件02收益测算'],
 ['方案C-分期采购', '先购分拣线268,000（2026），WMS/充电设备缓建（2027视效果）', 'capex分两期480,000', '降低首年现金压力，收益递延'],
 ['方案D-二手设备', '进口翻新分拣线+新主机，报价约320,000', 'capex-160,000', '质保期短（12个月），维保成本+20%'],
]
style_sheet(ws, hdr, data, [16, 56, 40, 60],
 '棉朵BloomBaby · 附件05 替代方案与可比分析',
 notes=['口径：方案A溢出外租成本=0.48USD/件（附件02）；方案B残余溢出=出库量-700,000（下限0）×0.48；人工成本单价18,600USD/人/年。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_替代方案与可比分析.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '评估结论'
hdr = ['评估项', '基准情形', '乐观情形', '悲观情形']
data = [
 ['情景假设', '出库量基准+错拣损失9.5+人工18,600', '出库量×1.15+错拣损失12.0+人工+8%', '出库量×0.90+错拣损失7.0'],
 ['NPV@12%(USD)', round(BASE_M['npv']), round(BULL_M['npv']), round(BEAR_M['npv'])],
 ['IRR', f"{BASE_M['irr']*100:.2f}%", f"{BULL_M['irr']*100:.2f}%", '不回收（IRR<0）'],
 ['静态回收期', f"{BASE_M['payback']:.2f}年", f"{BULL_M['payback']:.2f}年", '不回收'],
 ['门槛判定（NPV>0且IRR≥12%）', '不通过', '通过', '不通过'],
 ['评估结论', '暂缓/优化重报', '—', '—'],
]
style_sheet(ws, hdr, data, [26, 34, 34, 30], 'MX-WH-AUTO回报评估·三情景结论总表（基准日2025-11-05）',
 notes=['口径：EV-02门槛=NPV>0且IRR≥WACC12%；悲观情景累计FCF永不转正。'], freeze=4)

ws2 = wb.create_sheet('收益与现金流测算')
hdr2 = ['项目', '2026', '2027', '2028', '2029', '2030']
data2 = [
 ['预测出库量(件)', *W.MX_SHIP_FORE],
 ['人工节省', 55800, 111600, 111600, 111600, 111600],
 ['错拣损失节省', 11875, 26600, 29450, 32300, 35150],
 ['产能价值（避免外租）', 4800, 38400, 67200, 96000, 105600],
 ['维保能耗', -42000, -84000, -84000, -84000, -84000],
 ['年净收益', *[round(x) for x in BASE_M['benefits']]],
 ['资本开支', -480000, 0, 0, 0, 0],
 ['自由现金流FCF', *[round(x) for x in BASE_M['cfs']]],
 ['累计FCF', *[round(sum(BASE_M['cfs'][:i+1])) for i in range(5)]],
]
style_sheet(ws2, hdr2, data2, [22, 12, 12, 12, 12, 12],
 'MX-WH-AUTO回报评估·基准情形收益与现金流（USD）',
 notes=['口径：2026年半年度（7月投产）；产能价值=手工溢出成本480,000件上限-自动化溢出成本700,000件上限之差；错拣节省=(0.80%-0.30%)×出库量×9.50。'], freeze=4)

ws3 = wb.create_sheet('敏感性分析')
hdr3 = ['情景', 'NPV@12%(USD)', 'IRR', '说明']
data3 = [
 ['基准', round(BASE_M['npv']), f"{BASE_M['irr']*100:.2f}%", '—'],
 ['折现率10%', round(SENS['wacc10']), f"{BASE_M['irr']*100:.2f}%", '资本成本下行'],
 ['折现率14%', round(SENS['wacc14']), f"{BASE_M['irr']*100:.2f}%", '资本成本上行'],
 ['出库量-10%', round(SENS['ship_dn10']), '—', '需求不及预期'],
 ['出库量+10%', round(SENS['ship_up10']), '—', '需求超预期'],
 ['错拣损失-30%', round(SENS['err_dn30']), '—', '单件损失口径下调'],
]
style_sheet(ws3, hdr3, data3, [18, 18, 10, 30], 'MX-WH-AUTO回报评估·单因素敏感性', freeze=4)

ws4 = wb.create_sheet('替代方案对比')
hdr4 = ['方案', '2026-2030累计净成本(USD)', '说明']
# 方案A维持现状累计成本 = 人工223,200*5 + 溢出外租累计 + 错拣损失(0.8%*ship*9.5)? 
# 简化：对比"维持现状年均总成本"vs"自动化年均总成本"
# 维持现状年成本 = 人工223,200 + 溢出外租 + 错拣损失(0.008*ship*9.5)
# 自动化年成本 = 人工111,600 + 维保84,000 + 残余溢出 + 错拣损失(0.003*ship*9.5)
ship = W.MX_SHIP_FORE
stay = [223200 + max(0, s - W.MX_CAP_MANUAL) * W.MX_OVERFLOW_RATE + W.MX_ERR_BEFORE * s * W.MX_ERR_LOSS for s in ship]
auto = [111600 + W.MX_OPEX_YEAR + max(0, s - W.MX_CAP_AUTO) * W.MX_OVERFLOW_RATE + W.MX_ERR_AFTER * s * W.MX_ERR_LOSS for s in ship]
data4 = [
 ['方案A 维持现状（手工12人+外租溢出）', round(sum(stay)), '人工223,200/年+溢出外租+错拣损失0.80%×出库量×9.50；5年合计'],
 ['方案B 自动化升级（本项目）', round(sum(auto) + W.MX_CAPEX_TOTAL), 'capex480,000+人工111,600/年+维保84,000/年+错拣损失0.30%×出库量×9.50；5年合计'],
 ['增量效益（A-B，正=自动化更省）', round(sum(stay) - sum(auto) - W.MX_CAPEX_TOTAL), '方案A成本-方案B总成本（含capex）；与NPV口径方向一致但未折现'],
]
style_sheet(ws4, hdr4, data4, [40, 20, 70], 'MX-WH-AUTO回报评估·替代方案成本对比（2026-2030，USD）',
 notes=['口径：错拣损失=错拣率×出库量×9.50；溢出外租=出库量-产能上限（下限0）×0.48；方案A人工223,200=12人×18,600；方案B人工111,600=6人×18,600。'], freeze=4)

ws5 = wb.create_sheet('评估结论与建议')
notes5 = [
 '1. 基准情形：NPV@12%=-44,499美元、IRR=7.11%、静态回收期4.46年——NPV<0且IRR<WACC 12%，不满足EV-02回报门槛。',
 '2. 乐观情形（出库量×1.15+错拣损失12.0+人工+8%）：NPV=+107,550美元、IRR=24.45%、回收期3.44年——通过门槛。',
 '3. 悲观情形（出库量×0.90+错拣损失7.0）：NPV=-152,808美元、IRR=-5.12%、永不回收——显著不达标。',
 '4. 敏感性：折现率10%/14%下NPV仍为负（-27,765/-59,461）；出库量-10%情景NPV进一步恶化；基准结论对折现率不敏感但对出库量高度敏感。',
 '5. 结论（EV-07）：基准不通过但乐观通过→"暂缓/优化重报"。建议：①以2026H2实际出库量≥52万件（年化）且错拣率维持≥0.7%为二次评审触发条件；②或压缩投资规模——capex降至400,000以内（如分期采购/二手设备方案D）可使基准NPV转正；③签订设备商产能保底与错拣率承诺条款对冲悲观风险。',
 '6. 与替代方案对比（EV-08）：维持现状5年总成本高于自动化方案（含capex），但差额不足以覆盖投资的折现回收要求——产能价值是真实但单薄的收益来源，项目经济性依赖出库量增长兑现。',
]
for i, n in enumerate(notes5, 1):
    ws5.cell(i, 1, n).alignment = __import__('openpyxl').styles.Alignment(wrap_text=True, vertical='top')
ws5.column_dimensions['A'].width = 130
wb.save(os.path.join(DEL, 'MX-WH-AUTO墨西哥海外仓自动化升级项目回报评估报告.xlsx'))

# ============ derived.json ============
derived = dict(
    asof=ASOF, base=dict(npv=BASE_M['npv'], irr=BASE_M['irr'], pb=BASE_M['payback'], cfs=BASE_M['cfs'], benefits=BASE_M['benefits']),
    bull=dict(npv=BULL_M['npv'], irr=BULL_M['irr'], pb=BULL_M['payback'], cfs=BULL_M['cfs']),
    bear=dict(npv=BEAR_M['npv'], irr=BEAR_M['irr'], pb=BEAR_M['payback'], cfs=BEAR_M['cfs']),
    sens=SENS, stay_sum=round(sum(stay)), auto_sum=round(sum(auto) + W.MX_CAPEX_TOTAL),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('BASE NPV=%.0f IRR=%.2f%% PB=%.2f' % (BASE_M['npv'], BASE_M['irr'] * 100, BASE_M['payback']))
print('BULL NPV=%.0f IRR=%.2f%% PB=%.2f' % (BULL_M['npv'], BULL_M['irr'] * 100, BULL_M['payback']))
print('BEAR NPV=%.0f IRR=%.2f%% PB=%s' % (BEAR_M['npv'], BEAR_M['irr'] * 100, BEAR_M['payback']))
print('SENS', {k: round(v) for k, v in SENS.items()})
print('stay_sum', round(sum(stay)), 'auto_sum', round(sum(auto) + W.MX_CAPEX_TOTAL))
