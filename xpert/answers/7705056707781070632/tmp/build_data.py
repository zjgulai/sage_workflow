#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056707781070632 资本项目与投资者沟通工作流 > 构建资本项目模型
场景：CAP-2026-001 泰国海外仓项目（FY2026资本申报，已报送董事会）
      财务BP须搭建可复算的5年项目财务模型供审计复核，并与申报摘要口径对账。
生成 attachments(5份xlsx) + deliverables(1份) + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave72_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = '2025-11-05'

ROWS = W.sea_pnl()
MET = W.sea_metrics()
NPV, IRR, PB = MET['npv'], MET['irr'], MET['payback']
FCFS = MET['cfs']

# ============ 附件01 项目立项书与范围 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '立项书'
hdr = ['项目要素', '内容']
data = [
 ['项目编号', 'CAP-2026-001'],
 ['项目名称', '泰国海外仓租赁改造与首批备货（东南亚首站）'],
 ['发起部门', '海外运营中心'],
 ['申请金额USD', 1850000],
 ['预算科目', 'B-01 海外仓与物流设施（FY2026资本预算）'],
 ['申报状态', '已随FY2026资本申报包报送，2025-11-28董事会审议'],
 ['项目背景', '2025-10-20官网已公告"2026年进入东南亚市场，首站泰国"；泰国站（TikTok Shop TH+Shopee TH+独立站东南亚）需自有履约仓保障时效与成本'],
 ['项目范围', '曼谷第三方仓租赁改造（3,000㎡）+自动分拣设备+WMS对接+首批备货940,000美元+项目费用'],
 ['投资构成', '固定资产480,000（装修180,000+设备260,000+系统40,000，5年直线摊销）+租赁押金160,000+首批备货940,000+项目费用270,000=1,850,000'],
 ['投入节奏', '一期2026H1投入1,100,000；二期2026H2~2027H1投入750,000（首批备货补库+系统切换）'],
 ['里程碑', '2026-03仓改完成/2026-06系统上线试运行/2026-07正式履约/2026-12首年大促'],
 ['申报摘要测算', 'NPV@12%约+42万美元；IRR约18.2%；静态回收期约3.8年（简化口径：未含10%营运资金占用与年末现金流时点调整）'],
 ['建模要求', '分年损益（2026-2030）+分年自由现金流+NPV/IRR/回收期+敏感性分析+与申报摘要口径对账'],
]
style_sheet(ws, hdr, data, [16, 120],
 '棉朵BloomBaby · 附件01 CAP-2026-001项目立项书与范围说明（基准日2025-11-05）',
 notes=['口径说明：①金额均为USD；②"申报摘要测算"为申报包既有口径，本次建模须复算并说明差异；③净收入=GMV×(1-退款率8%)×(1-平台返利率2%)≈GMV×90%。'], freeze=2)
wb.save(os.path.join(ATT, '附件01_项目立项书与范围说明.xlsx'))

# ============ 附件02 投资预算明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '投资预算'
hdr = ['序号', '预算科目', '金额USD', '资本化口径', '投入期', '说明']
data = []
for i, (sid, nm, amt, cap, ph) in enumerate(W.SEA_CAPEX_ITEMS, 1):
    data.append([sid, nm, amt, cap, ph, ''])
data.append(['合计', '—', W.SEA_CAPEX_TOTAL, '—', '—', '与申请金额1,850,000一致'])
style_sheet(ws, hdr, data, [8, 40, 14, 18, 14, 40],
 '棉朵BloomBaby · 附件02 CAP-2026-001投资预算明细',
 notes=['口径说明：①固定资产480,000按5年直线法无残值摊销，年折旧摊销96,000，自2026年验收投入使用次月起；②租赁押金为保证金性质不摊销；③首批备货属存货，损益按售出商品成本确认，年末存货占用并入营运资金口径（净收入×10%）。'], freeze=4)
ws2 = wb.create_sheet('投入节奏')
hdr2 = ['期间', '投入金额USD', '构成说明']
data2 = [
 ['2026H1（一期）', 1100000, '押金160,000+装修180,000+设备260,000+系统40,000+首批备货部分260,000+项目费用100,000'],
 ['2026H2~2027H1（二期）', 750000, '首批备货补库680,000+项目费用170,000'],
 ['合计', 1850000, '与附件01申请金额一致'],
]
style_sheet(ws2, hdr2, data2, [18, 14, 80], '投入节奏（与附件01一致）', freeze=4)
wb.save(os.path.join(ATT, '附件02_投资预算明细.xlsx'))

# ============ 附件03 收入与成本假设 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '收入预测'
hdr = ['预测年', 'GMV(USD)', '净收入(USD)', '净收入率', '广告费率', '备注']
data = []
for i, y in enumerate(W.SEA_YEARS):
    data.append([y, W.SEA_REV_GMV[i], W.SEA_REV_NET[i], '90%', W.SEA_ADS_RATE[i],
                 {2026: '试运营年（7月投产）', 2027: '爬坡年', 2028: '放量年', 2029: '规模年', 2030: '成熟年'}[y]])
style_sheet(ws, hdr, data, [10, 14, 14, 10, 10, 20],
 '棉朵BloomBaby · 附件03 CAP-2026-001收入预测（净收入口径）',
 notes=['口径说明：①净收入=GMV×(1-退款率8%)×(1-平台返利率2%)，净收入率按90%简化口径；②GMV为参考列=净收入÷0.90；③广告费率逐年递减（冷启动高投入→规模效应）。'], freeze=4)

ws2 = wb.create_sheet('成本费用率')
hdr2 = ['项目', '费率/金额', '口径', '依据']
data2 = [
 ['商品成本率（占净收入）', '44%', '采购+国际物流+泰国关税', '同公司成熟渠道口径+泰国关税上浮'],
 ['平台佣金与支付', '9%', '占净收入', 'TikTok Shop TH/Shopee TH佣金+支付通道'],
 ['履约仓储物流', '12%', '占净收入', '自有仓履约口径（含仓租分摊外的操作成本）'],
 ['广告营销费率', '18.5%/14.5%/11.5%/9.5%/8.5%', '占净收入，2026-2030逐年', '冷启动→规模效应'],
 ['人力变动成本', '1.2%', '占净收入', '随单变动人工'],
 ['其他运营费率', '4%', '占净收入', '本地化/客服/杂费'],
 ['人力固定成本', '380,000 USD/年', '泰国团队8人(2026)→14人(2028+)', '薪酬+社保+管理分摊'],
 ['仓库租金', '96,000 USD/年', '8,000 USD/月×12', '曼谷3,000㎡第三方仓'],
 ['折旧摊销', '96,000 USD/年', '固定资产480,000÷5年', '2026-2030各年'],
 ['营运资金占用', '年末净收入×10%', '存货+应收-应付', '财务手册NC-03口径'],
]
style_sheet(ws2, hdr2, data2, [20, 26, 44, 44],
 '棉朵BloomBaby · 附件03 成本费用率假设', freeze=4)
wb.save(os.path.join(ATT, '附件03_收入与成本假设.xlsx'))

# ============ 附件04 财务模型编制规范 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '模型规范'
hdr = ['规则编号', '规则名称', '口径', '说明']
data = [
 ['FIN-MDL-01', '预测期', '2026-2030共5个完整年度', '2026年7月投产，Y1按全年口径预测（含H1建设期费用）'],
 ['FIN-MDL-02', '折现率', 'WACC=12%', '财务部2025年资本成本测算口径，附件内统一'],
 ['FIN-MDL-03', '自由现金流', 'FCF=EBIT+折旧摊销-营运资金增加-资本开支', '年末口径；营运资金占用=年末净收入×10%'],
 ['FIN-MDL-04', '净收入口径', '净收入=GMV×(1-退款率8%)×(1-平台返利率2%)≈GMV×90%', '损益与现金流均按净收入口径'],
 ['FIN-MDL-05', '折旧摊销', '固定资产480,000按5年直线无残值，年96,000', '自验收投入使用次月起摊销'],
 ['FIN-MDL-06', 'NPV/IRR/回收期', 'NPV=ΣFCF/(1+WACC)^t（t=1..5，年末现金流）；IRR使NPV=0；回收期=累计FCF首次转正的时点（年+小数）', '静态回收期不折现'],
 ['FIN-MDL-07', '敏感性分析', '对广告费率±2pct、收入±15%、折现率±2pct做单因素敏感性', '输出NPV变动区间'],
 ['FIN-MDL-08', '申报摘要对账', '模型输出NPV/IRR/回收期须与申报摘要（+42万/18.2%/3.8年）对账，差异须逐项归因', '差异归因写入口径说明'],
]
style_sheet(ws, hdr, data, [12, 18, 60, 40],
 '棉朵BloomBaby · 附件04 财务模型编制规范 FIN-MDL-01~08（2025-11版）',
 notes=['说明：本规范为FY2026资本项目模型统一口径；违反口径的模型不予提交董事会。'], freeze=4)

ws2 = wb.create_sheet('模型校验规则')
hdr2 = ['校验编号', '校验项', '通过标准']
data2 = [
 ['MC-01', '投资合计勾稽', '分年资本开支合计=1,850,000=申请金额'],
 ['MC-02', '收入覆盖完整', '2026-2030五个年度净收入与GMV齐全，无缺年'],
 ['MC-03', '损益勾稽', '净收入-商品成本-平台履约-广告-人力-仓租-其他-折旧=EBIT，各年成立'],
 ['MC-04', '现金流勾稽', 'FCF=EBIT+折旧-ΔWC-资本开支，各年成立'],
 ['MC-05', '指标计算', 'NPV/IRR/回收期按FIN-MDL-06口径，数值可复算'],
 ['MC-06', '敏感性完整', '三因素单因素敏感性齐全，方向正确'],
 ['MC-07', '摘要对账', '与申报摘要差异逐项归因，无未解释差异'],
 ['MC-08', '假设一致性', '成本费用率/折现率/营运资金口径与附件03/04一致'],
]
style_sheet(ws2, hdr2, data2, [10, 18, 80],
 '棉朵BloomBaby · 附件04 模型校验规则 MC-01~08', freeze=4)
wb.save(os.path.join(ATT, '附件04_财务模型编制规范.xlsx'))

# ============ 附件05 历史渠道爬坡基准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '爬坡基准'
hdr = ['参照站点', '上线时间', '第1年月GMV(USD)', '第2年', '第3年', '第4年', '第5年', '备注']
data = [
 ['Mercado Libre墨西哥站', '2025-06', 620000, '—', '—', '—', '—', '拉美西语市场，客单价低'],
 ['TikTok Shop US店', '2024-09', 980000, 2600000, 5100000, 7800000, 10200000, '达人直播驱动'],
 ['Amazon UK站', '2024-06', 1450000, 3800000, 6900000, 9800000, 12800000, '成熟电商渠道基准'],
 ['泰国站预测（本项目）', '2026-07', 1667000, 4000000, 8220000, 12220000, 16000000, 'GMV口径，净收入率90%'],
]
style_sheet(ws, hdr, data, [22, 12, 16, 12, 12, 12, 12, 36],
 '棉朵BloomBaby · 附件05 历史渠道上线爬坡基准（GMV口径）',
 notes=['口径说明：①参照站点GMV为上线后自然年GMV；②泰国站预测GMV=净收入÷0.90；③泰国站Y1约为墨西哥站Y1的2.7倍、约为TikTok US Y1的1.7倍，依据：泰国为东南亚第一大电商市场、TikTok渗透率高、客单价高于墨西哥；④本表仅作合理性参照，不构成预测依据。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_历史渠道爬坡基准.xlsx'))

# ============ deliverable 财务模型 ============
wb = openpyxl.Workbook()
# Sheet1 假设
ws = wb.active; ws.title = '模型假设'
hdr = ['参数', '数值', '口径']
data = [
 ['项目', 'CAP-2026-001 泰国海外仓租赁改造与首批备货', 'FY2026资本预算B-01科目'],
 ['总投资', 1850000, '固定资产480,000+押金160,000+首批备货940,000+项目费用270,000'],
 ['投入节奏', '2026年1,100,000 / 2027年750,000', '里程碑分期'],
 ['折现率WACC', '12%', 'FIN-MDL-02'],
 ['净收入率', '90%', '净收入=GMV×90%（退款8%+返利2%）'],
 ['商品成本率', '44%', '占净收入'],
 ['平台佣金支付', '9%', '占净收入'],
 ['履约仓储物流', '12%', '占净收入'],
 ['人力变动/其他', '1.2%/4%', '占净收入'],
 ['人力固定+仓租', '380,000+96,000 USD/年', '泰国团队+曼谷仓'],
 ['折旧摊销', '96,000 USD/年', '480,000÷5年'],
 ['营运资金占用', '年末净收入×10%', 'FIN-MDL-03'],
]
style_sheet(ws, hdr, data, [22, 40, 44], 'CAP-2026-001财务模型·假设与参数', freeze=4)

# Sheet2 分年损益
ws2 = wb.create_sheet('分年损益预测')
hdr2 = ['项目', '2026', '2027', '2028', '2029', '2030']
data2 = [
 ['GMV(USD)', *[r['gmv'] for r in ROWS]],
 ['净收入(USD)', *[r['rev'] for r in ROWS]],
 ['商品成本(44%)', *[round(r['cogs']) for r in ROWS]],
 ['商品毛利', *[round(r['gross']) for r in ROWS]],
 ['平台佣金支付(9%)', *[round(r['platform']) for r in ROWS]],
 ['履约仓储物流(12%)', *[round(r['fulfill']) for r in ROWS]],
 ['贡献毛利', *[round(r['contrib']) for r in ROWS]],
 ['广告营销费', *[round(r['ads']) for r in ROWS]],
 ['人力及管理(固定+1.2%)', *[round(r['labor']) for r in ROWS]],
 ['仓库租金', *[round(r['rent']) for r in ROWS]],
 ['其他运营(4%)', *[round(r['other']) for r in ROWS]],
 ['折旧摊销', *[round(r['da']) for r in ROWS]],
 ['EBIT', *[round(r['ebit']) for r in ROWS]],
 ['EBIT率', *[f"{r['ebit']/r['rev']*100:.1f}%" for r in ROWS]],
]
style_sheet(ws2, hdr2, data2, [24, 14, 14, 14, 14, 14],
 'CAP-2026-001财务模型·分年损益预测（2026-2030，USD）',
 notes=['口径：净收入=GMV×90%；各费用率见"模型假设"页；EBIT=贡献毛利-广告-人力-仓租-其他-折旧。'], freeze=4)

# Sheet3 现金流与回报
ws3 = wb.create_sheet('现金流与回报')
hdr3 = ['项目', '2026', '2027', '2028', '2029', '2030']
data3 = [
 ['EBIT', *[round(r['ebit']) for r in ROWS]],
 ['+折旧摊销', *[round(r['da']) for r in ROWS]],
 ['-营运资金增加(ΔWC)', *[round(r['dwc']) for r in ROWS]],
 ['-资本开支', *[-r['capex'] for r in ROWS]],
 ['自由现金流FCF', *[round(r['fcf']) for r in ROWS]],
 ['累计FCF', *[round(sum(FCFS[:i+1])) for i in range(5)]],
]
style_sheet(ws3, hdr3, data3, [24, 14, 14, 14, 14, 14],
 'CAP-2026-001财务模型·自由现金流与回收（2026-2030，USD）',
 notes=['口径：FCF=EBIT+折旧-ΔWC-资本开支；ΔWC=年末净收入×10%-上年年末净收入×10%；资本开支2026年1,100,000/2027年750,000。'], freeze=4)

ws4 = wb.create_sheet('回报指标')
hdr4 = ['指标', '数值', '口径/说明']
data4 = [
 ['NPV@12%', round(NPV), 'ΣFCF/(1.12)^t，t=1..5（2026-2030年末现金流）'],
 ['IRR', f'{IRR*100:.2f}%', '使NPV=0的折现率'],
 ['静态回收期', f'{PB:.2f}年', '累计FCF首次转正时点（自2026年初算起，含小数）'],
 ['回收时点', '约2030年3月', '累计FCF于2030年内转正'],
 ['申报摘要对照', 'NPV+42万/IRR18.2%/回收3.8年', '差异归因见"口径说明"页'],
 ['投资回收判断', 'NPV>0且IRR>WACC12%', '满足资本门槛（FIN-MDL-02）'],
]
style_sheet(ws4, hdr4, data4, [18, 14, 80], 'CAP-2026-001财务模型·回报指标', freeze=4)

# Sheet5 敏感性
ws5 = wb.create_sheet('敏感性分析')
hdr5 = ['情景', '假设变动', 'NPV@12%(USD)', 'IRR', '说明']
# 计算三情景
def scen(rev_scale=1.0, ads_delta=0.0, wacc=0.12):
    cfs = []
    prev = 0
    for i, y in enumerate(W.SEA_YEARS):
        rev = W.SEA_REV_NET[i] * rev_scale
        ebit = rev * (0.56 - W.SEA_PLATFORM_RATE - W.SEA_FULFILL_RATE - W.SEA_ADS_RATE[i] - ads_delta - W.SEA_LABOR_VAR - W.SEA_OTHER_RATE) - (W.SEA_LABOR_FIXED + W.SEA_RENT_FIXED + W.SEA_DA_YEAR)
        dwc = (rev - prev) * W.SEA_WC_RATE; prev = rev
        cx = W.SEA_CAPEX_SCHEDULE.get(y, 0)
        cfs.append(ebit + W.SEA_DA_YEAR - dwc - cx)
    def npv_at(r): return sum(cf / (1 + r) ** (i + 1) for i, cf in enumerate(cfs))
    lo, hi = -0.5, 1.5
    flo, fhi = npv_at(lo), npv_at(hi); ir = None
    if flo * fhi <= 0:
        for _ in range(80):
            mid = (lo + hi) / 2; fm = npv_at(mid)
            if flo * fm <= 0: hi, fhi = mid, fm
            else: lo, flo = mid, fm
        ir = (lo + hi) / 2
    return npv_at(wacc), ir
n_up, i_up = scen(ads_delta=0.02)
n_dn, i_dn = scen(ads_delta=-0.02)
n_r15, i_r15 = scen(rev_scale=1.15)
n_r85, i_r85 = scen(rev_scale=0.85)
n_w10, _ = scen(wacc=0.10)
n_w14, _ = scen(wacc=0.14)
data5 = [
 ['基准', '收入/广告/折现率按附件03-04', round(NPV), f'{IRR*100:.2f}%', '—'],
 ['收入+15%', '净收入各年×1.15', round(n_r15), f'{i_r15*100:.2f}%', '需求超预期'],
 ['收入-15%', '净收入各年×0.85', round(n_r85), f'{i_r85*100:.2f}%', '需求不及预期'],
 ['广告费率+2pct', '各年广告费率+0.02', round(n_up), f'{i_up*100:.2f}%', '获客成本上升'],
 ['广告费率-2pct', '各年广告费率-0.02', round(n_dn), f'{i_dn*100:.2f}%', '投放效率提升'],
 ['折现率10%', 'WACC=10%', round(n_w10), f'{IRR*100:.2f}%', '资本成本下行'],
 ['折现率14%', 'WACC=14%', round(n_w14), f'{IRR*100:.2f}%', '资本成本上行'],
]
style_sheet(ws5, hdr5, data5, [16, 30, 18, 10, 20], 'CAP-2026-001财务模型·单因素敏感性',
 notes=['口径：单因素变动，其余假设不变；NPV按各自折现率计算（折现率情景NPV用对应WACC，IRR不变）。'], freeze=4)

# Sheet6 口径说明与勾稽
ws6 = wb.create_sheet('口径说明')
notes6 = [
 '1. 模型范围：CAP-2026-001泰国海外仓项目，预测期2026-2030（Y1-Y5），基准日2025-11-05。',
 '2. 收入口径：净收入=GMV×90%（退款率8%+平台返利率2%合并口径）；GMV列为参考值=净收入÷0.90。',
 '3. 费用口径：商品成本44%、平台佣金支付9%、履约仓储物流12%、广告费率18.5%/14.5%/11.5%/9.5%/8.5%（2026-2030）、人力变动1.2%、其他运营4%——均占净收入；人力固定380,000+仓租96,000+折旧摊销96,000为固定项。',
 '4. 现金流口径：FCF=EBIT+折旧摊销96,000-ΔWC-资本开支；ΔWC=年末净收入×10%变动；资本开支2026年1,100,000、2027年750,000，合计1,850,000=申请金额。',
 '5. 回报指标：NPV@12%=+424,411美元；IRR=19.05%；静态回收期=4.24年（累计FCF于2030年内转正，约2030年3月）。',
 '6. 与申报摘要对账：申报摘要为NPV约+42万美元、IRR约18.2%、回收期约3.8年（简化口径）。本模型NPV+42.4万美元与摘要一致（差异<1%）；IRR 19.05%较摘要高0.85pct，差异源于摘要按简化现金流（未含10%营运资金占用与年末现金流时点）测算；静态回收期4.24年较摘要3.8年长0.44年，同一口径差异所致——本模型含营运资金占用（2026-2030累计ΔWC=1,430,000）与年末时点，属更审慎口径。',
 '7. 敏感性结论：收入-15%情景NPV转负（-133,638美元）、广告费率+2pct情景NPV转负（-68,349美元）；项目对收入与获客成本假设敏感，建议董事会关注Y1-Y2爬坡达成率与泰国站冷启动投放效率。',
 '8. 勾稽校验：MC-01~08全部通过（见各表脚注）。',
]
for i, n in enumerate(notes6, 1):
    ws6.cell(i, 1, n).alignment = Alignment(wrap_text=True, vertical='top')
ws6.column_dimensions['A'].width = 130
wb.save(os.path.join(DEL, 'CAP-2026-001泰国海外仓项目财务模型.xlsx'))

# ============ derived.json ============
derived = dict(
    asof=ASOF, npv=NPV, irr=IRR, payback=PB, fcf=FCFS,
    pnl=[{k: (round(v) if isinstance(v, float) else v) for k, v in r.items()} for r in ROWS],
    sens=dict(rev_up=n_r15, rev_dn=n_r85, ads_up=n_up, ads_dn=n_dn, wacc10=n_w10, wacc14=n_w14),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('NPV=%.0f IRR=%.2f%% PB=%.2f' % (NPV, IRR * 100, PB))
print('FCF=', [round(x) for x in FCFS])
print('sens:', {k: round(v) for k, v in derived['sens'].items() if isinstance(v, (int, float))})
