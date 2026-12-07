#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037461355826985 构建资本项目模型（P1 meta_hit=true）
# 场景：棉朵BloomBaby 财务部，基准日2025-11-19，为FY2026资本申报项目
#       CAP-2026-012「东欧（波兰）本地化仓与合规主体设立」（申请额EUR 2,800,000）
#       构建5年期资本项目财务模型，2025-12-11董事会审议。
# 口径：EUR主口径；EUR/CNY=7.80；EUR/PLN=4.30（PLN当地运营成本折算）；
#       波兰sp.z o.o. CIT=19%；折旧=仓库装修800K/8年+IT 480K/5年=196K/年。
# 产出：attachments×5 + deliverables×1（7 sheet含真实公式）+ tmp/stats.json
import io, os, sys, json, zipfile
import xml.etree.ElementTree as ET
sys.path.insert(0, '/Users/pray/project/xpert/tmp/package_template')
from xlsx_common import style_header, autowidth, write_title, wrap_all
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

TID = '7709037461355826985'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
ATT = f'{BASE}/attachments'
DEL = f'{BASE}/deliverables'
TMP = f'{BASE}/tmp'
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

SECT_FONT = Font(bold=True, size=11)
NOTE_FONT = Font(size=9, color='808080')

ASOF = '2025-11-19'
BOARD = '2025-12-11'
PROJECT = 'CAP-2026-012'
PROJECT_NAME = '东欧（波兰）本地化仓与合规主体设立'
YEARS = ['Y1(2026)', 'Y2(2027)', 'Y3(2028)', 'Y4(2029)', 'Y5(2030)']
YEAR_CAL = ['2026', '2027', '2028', '2029', '2030']

# ============ 全局参数（附件03/05同源） ============
FX_EUR_CNY = 7.80     # 2025-10均值
FX_EUR_PLN = 4.30     # 2025-10均值
WACC = 0.12           # 集团WACC，年金末折现
TAX_R = 0.19          # 波兰sp.z o.o. CIT
COGS_R = 0.45         # 营业成本率（采购CNY折EUR+国际物流+EU关税+波兰VAT处理）
RATES = {'ful': 0.09, 'ad': 0.11, 'local': 0.07, 'comp': 0.02, 'mgmt': 0.04}
# 期间费用合计33%；其中local(本地运营)与comp(合规税务)以PLN计价、按EUR/PLN=4.30折算
WC_R = 0.20           # 营运资金=收入×20%
DEP_RENOV = 800000 / 8   # 仓库装修8年直线无残值 = 100,000/年
DEP_IT = 480000 / 5      # IT系统5年直线无残值 = 96,000/年
DEP_Y = DEP_RENOV + DEP_IT  # 196,000/年

# ============ 附件01 投资估算（EUR） ============
# (投资项, 金额EUR, 分类, 备注)
INVEST_ITEMS = [
    ('波兰合规主体设立与税务登记', 90000, '费用化',
     'sp.z o.o.注册+VAT/EORI/OSS税务登记+法务尽调，Y0一次性费用'),
    ('华沙近郊仓库租赁改造与装修', 800000, '资本化',
     '华沙近郊物流园仓库租赁改造+货架/分拣/安全设施，8年直线折旧'),
    ('IT系统与波兰语/中东欧多语言本地化', 480000, '资本化',
     '独立站波兰语/捷克语+Allegro/Amazon DE/PL店铺对接+支付，5年直线折旧'),
    ('EU产品合规认证与包装适配', 330000, '费用化',
     'CE/REACH认证+EPR包装注册+波兰语标签改版，Y0一次性费用'),
    ('市场进入营销启动费', 250000, '费用化',
     '波兰/中东欧市场品牌投放与达人冷启动'),
    ('团队组建与驻外派驻', 210000, '费用化',
     '本地团队招聘/培训/驻外派驻'),
    ('首批备货（期初营运资金）', 640000, '营运资金',
     'Y1收入EUR 3,200,000×20%；采购以CNY计价按EUR/CNY=7.80折算（≈CNY 4,992,000）'),
]
INVEST_TOT = sum(i[1] for i in INVEST_ITEMS)          # 2,800,000
CAPEX_BASE = 800000 + 480000                          # 1,280,000（折旧基数）
EXPENSED = sum(i[1] for i in INVEST_ITEMS if i[2] == '费用化')  # 880,000
WC0 = 640000                                          # =Y1收入×20%，MD-02固定
assert INVEST_TOT == 2800000 and CAPEX_BASE == 1280000 and EXPENSED == 880000

# ============ 附件02 运营预测（EUR） ============
# (年份, 营收EUR, 假设说明)
REV_ASSUMPTIONS = [
    ('Y1(2026)', 3200000, '波兰站+中东欧上线年：Amazon DE/PL+Allegro+独立站波兰语，耗材为主'),
    ('Y2(2027)', 5400000, '爬坡年：复购起量+大件（婴儿车/床垫）上架捷克/斯洛伐克'),
    ('Y3(2028)', 8100000, '放量年：波兰站进入母婴类目前五目标'),
    ('Y4(2029)', 10600000, '成熟年：大件占比提升至36%'),
    ('Y5(2030)', 12800000, '稳态年：增速放缓至+20.8%'),
]
REV = [a[1] for a in REV_ASSUMPTIONS]
REV_TOT = sum(REV)  # 40,100,000
assert REV[0] * WC_R == WC0

# ============ 附件04 同类项目历史参照（EUR口径，实际vs预测） ============
HIST = [
    ('德国站本地化项目（2024-2026）', 'Y1营收预测EUR', 4200000, 4550000, '+8.3%'),
    ('德国站本地化项目（2024-2026）', 'Y2营收预测EUR', 7000000, 7480000, '+6.9%'),
    ('德国站本地化项目（2024-2026）', 'Y3营收预测EUR', 9800000, 10350000, '+5.6%'),
    ('德国站本地化项目（2024-2026）', '达产时间', '第3年', '第3年', '一致'),
    ('法国站本地化项目（2024-2026）', 'Y1营收预测EUR', 3000000, 3180000, '+6.0%'),
    ('法国站本地化项目（2024-2026）', 'Y2营收预测EUR', 5000000, 5320000, '+6.4%'),
    ('法国站本地化项目（2024-2026）', '达产时间', '第3年', '第3年', '一致'),
]

# ============ 附件05 模型规则 MD-01~08 ============
RULES = [
    ['MD-01', '估值口径',
     'FCF=净利润+折旧-Δ营运资金-资本开支；折现率=WACC 12%；年金末折现，Y0投资额不折现',
     '金额EUR；运营期无新增资本开支'],
    ['MD-02', '营运资金',
     '营运资金=收入×20%（存货+应收-应付）；期初WC_0=EUR 640,000=Y1收入×20%；ΔWC=当年WC-上年WC',
     'WC_0固定不随情景收入浮动'],
    ['MD-03', '折旧摊销',
     '资本化资产EUR 1,280,000分项：仓库装修EUR 800,000按8年直线无残值=EUR 100,000/年；IT系统EUR 480,000按5年直线无残值=EUR 96,000/年；合计EUR 196,000/年',
     '费用化与首批备货不摊销；折旧仅影响损益不影响现金'],
    ['MD-04', '税率',
     '波兰子公司（sp.z o.o.）企业所得税率19%，按EBIT计税',
     '亏损年不产生税盾结转（本模型无亏损年）；VAT为代收代缴不进损益'],
    ['MD-05', '费用率假设',
     'COGS 45%、履约9%、广告与达人11%、本地运营7%（PLN计价折EUR@4.30）、合规与税务2%（PLN计价折EUR@4.30）、管理分摊4%（占收入比，期间费用合计33%）',
     '费用率按附件03假设执行；PLN成本按EUR/PLN=4.30折算'],
    ['MD-06', '审批门槛',
     '基准情形须NPV>0且IRR≥WACC 12%且回收期≤4年；压力情形（收入-20%）IRR≥10%且NPV>-100,000 EUR',
     '全部满足才可提交董事会'],
    ['MD-07', '敏感性分析',
     '必测情景：收入-20%、收入+20%、本地运营费用率+3pp（PLN成本上行）、COGS+5pp、WACC+2pp（14%）',
     '输出各情景NPV与IRR对比表，识别主要敏感风险点'],
    ['MD-08', '报告输出',
     '投资估算/运营预测/损益与现金流/折现与回报/敏感性分析/PLN成本与汇率口径/假设与口径 七表',
     '金额EUR；PLN成本须列示折算口径'],
]

APPLY_BASE = dict(npv=+790000, irr=0.198, pb=3.7)  # FY2026申报测算基线（2025-10申报口径）

# ============ 模型计算 ============
def build_model(rev, cogs_r=COGS_R, rates=None, dep=DEP_Y, tax_r=TAX_R, wc_r=WC_R):
    if rates is None:
        rates = RATES
    wc_prev = WC0  # MD-02：期初营运资金固定，不随情景收入浮动
    rows = []
    for i, r_ in enumerate(rev):
        gp = r_ * (1 - cogs_r)
        opex = {k: r_ * v for k, v in rates.items()}
        opex_t = sum(opex.values())
        ebitda = gp - opex_t
        ebit = ebitda - dep
        tax = ebit * tax_r if ebit > 0 else 0.0
        ni = ebit - tax
        cfo = ni + dep
        wc = r_ * wc_r
        dwc = wc - wc_prev
        wc_prev = wc
        fcf = cfo - dwc
        rows.append(dict(year=YEARS[i], rev=r_, gp=gp, opex=opex, opex_t=opex_t,
                         ebitda=ebitda, ebit=ebit, tax=tax, ni=ni, cfo=cfo,
                         wc=wc, dwc=dwc, fcf=fcf))
    return rows

def npv_at(cf, r):
    return sum(c / (1 + r) ** i for i, c in enumerate(cf))

def irr_solve(cf):
    lo, hi = -0.99, 1.0
    for _ in range(200):
        m = (lo + hi) / 2
        if npv_at(cf, m) > 0:
            lo = m
        else:
            hi = m
    return (lo + hi) / 2

def payback(cf, invest):
    cum = 0.0
    for i, c in enumerate(cf[1:], 1):
        prev = cum
        cum += c
        if cum >= invest:
            return (i - 1) + (invest - prev) / c
    return None

BASE_ROWS = build_model(REV)
BASE_CF = [-INVEST_TOT] + [r['fcf'] for r in BASE_ROWS]
NPV = npv_at(BASE_CF, WACC)
IRR = irr_solve(BASE_CF)
PB = payback(BASE_CF, INVEST_TOT)

# 敏感性情景（MD-07）
SCEN = {}
scen_defs = [
    ('收入-20%', [x * 0.8 for x in REV], COGS_R, RATES, '营收各年×0.8'),
    ('收入+20%', [x * 1.2 for x in REV], COGS_R, RATES, '营收各年×1.2'),
    ('本地运营费用率+3pp', REV, COGS_R,
     dict(RATES, local=RATES['local'] + 0.03), '本地运营费用率7%→10%（PLN成本/工资上行）'),
    ('COGS+5pp', REV, COGS_R + 0.05, RATES, '营业成本率45%→50%（关税/采购冲击）'),
    ('WACC+2pp(14%)', REV, COGS_R, RATES, '折现率12%→14%'),
]
for label, revx, cr, rt, note in scen_defs:
    rows = build_model(revx, cogs_r=cr, rates=rt)
    cf = [-INVEST_TOT] + [r['fcf'] for r in rows]
    wr = WACC + 0.02 if label.startswith('WACC') else WACC
    SCEN[label] = dict(npv=npv_at(cf, wr), irr=irr_solve(cf), note=note, rows=rows)

def r2(x):
    return round(float(x), 2)

def eur_k(x):
    return f'€{x/1000:,.0f}K'

def verdict_base():
    ok_npv = NPV > 0
    ok_irr = IRR >= WACC
    ok_pb = PB <= 4
    return ok_npv and ok_irr and ok_pb, (ok_npv, ok_irr, ok_pb)

V_BASE, V_PARTS = verdict_base()

def scen_verdict(label):
    s = SCEN[label]
    if label == '收入-20%':
        # 压力门槛 MD-06：IRR≥10% 且 NPV>-100,000 EUR
        return (s['irr'] >= 0.10 and s['npv'] > -100000), '压力门槛'
    if label == 'WACC+2pp(14%)':
        # 折现率敏感性：只看NPV>0
        return (s['npv'] > 0), '折现率敏感性'
    # 常规情景按基准三项门槛中的NPV>0+IRR≥12%判定（回收期不重算差异）
    return (s['npv'] > 0 and s['irr'] >= WACC), '常规门槛'

# ============================================================
# 附件01 项目投资估算
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '投资估算'
write_title(ws, f'棉朵BloomBaby · 附件01 {PROJECT_NAME}项目投资估算（Y0，2025Q4-2026Q1，EUR）', 5)
ws.append(['序号', '投资项', '金额EUR', '资本化/费用化/营运资金', '备注'])
style_header(ws, 2, 5)
for i, it in enumerate(INVEST_ITEMS):
    ws.append([i + 1, it[0], it[1], it[2], it[3]])
ws.append(['合计', '—', INVEST_TOT, '—',
           f'与FY2026申报{PROJECT}申请额一致；折旧基数（资本化）=EUR {CAPEX_BASE:,}'])
ws.append([])
ws.append(['币种口径', 'EUR主口径；EUR/CNY=7.80、EUR/PLN=4.30（2025-10均值）；首批备货采购以CNY计价按7.80折算EUR', '', '', ''])
ws.append(['分类汇总', f'资本化EUR {CAPEX_BASE:,}（装修800K+IT480K）；费用化EUR {EXPENSED:,}（合规主体90K+合规认证330K+营销250K+团队210K）；营运资金EUR {WC0:,}（=Y1收入×20%）', '', '', ''])
autowidth(ws, [6, 34, 14, 20, 70])
wrap_all(ws, 3)
wb.save(f'{ATT}/附件01_项目投资估算.xlsx')

# ============================================================
# 附件02 项目运营预测
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '运营预测'
write_title(ws, '棉朵BloomBaby · 附件02 项目运营预测（2026-2030，EUR）', 4)
ws.append(['年份', '营收EUR', '较上年增长%', '营收假设'])
style_header(ws, 2, 4)
growth = ['—'] + [f'+{(REV[i]/REV[i-1]-1)*100:.1f}%' for i in range(1, 5)]
for a, g in zip(REV_ASSUMPTIONS, growth):
    ws.append([a[0], a[1], g, a[2]])
ws.append(['5年合计', REV_TOT, '—', '累计营收EUR 40,100,000'])
ws.append([])
ws.append(['口径', '营收为扣退货折扣后确认收入口径；增长率=(本年-上年)/上年；VAT为代收代缴不进损益', '', ''])
ws.append(['覆盖市场', '波兰站（Amazon PL/DE+Allegro+独立站波兰语）为主，辐射捷克/斯洛伐克/匈牙利中东欧市场', '', ''])
autowidth(ws, [12, 14, 14, 72])
wrap_all(ws, 3)
wb.save(f'{ATT}/附件02_项目运营预测.xlsx')

# ============================================================
# 附件03 财务假设参数表
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '财务假设'
write_title(ws, '棉朵BloomBaby · 附件03 财务假设参数表', 4)
ws.append(['参数', '取值', '说明', '备注'])
style_header(ws, 2, 4)
ASSUMPTIONS = [
    ['折现率（WACC）', '12%/年', '集团WACC，年金末折现', '—'],
    ['所得税率', '19%', '波兰子公司（sp.z o.o.）企业所得税率，按EBIT计税', '亏损年不结转税盾（本模型无亏损年）'],
    ('折旧政策', '资本化EUR 1,280,000分项折旧：仓库装修EUR 800,000按8年直线无残值=EUR 100,000/年；IT系统EUR 480,000按5年直线无残值=EUR 96,000/年；合计EUR 196,000/年Y1-Y5', '费用化与首批备货不摊销'),
    ('营业成本率', '45%', '采购成本（CNY计价按EUR/CNY=7.80折算）+国际物流+EU关税+波兰VAT处理+本地仓储履约分摊占收入比'),
    ('履约费用率', '9%', '中东欧本地配送+平台佣金仓储分摊'),
    ('广告与达人费用率', '11%', 'Amazon/Allegro/Google波兰投放+达人佣金'),
    ('本地运营费用率', '7%', 'PLN计价：仓库租金+当地团队薪酬+本地物流+办公，按EUR/PLN=4.30折算EUR'),
    ('合规与税务费用率', '2%', 'PLN计价：EPR年费+波兰税务/VAT顾问+合规服务，按EUR/PLN=4.30折算EUR'),
    ('管理分摊率', '4%', '总部职能分摊'),
    ('营运资金率', '20%', '（存货+应收账款-应付账款）/收入；期初WC_0=EUR 640,000=Y1收入×20%'),
    ('汇率锚点', 'EUR/CNY=7.80；EUR/PLN=4.30', '2025-10均值；PLN当地成本折算与CNY采购折算基准'),
    ('预测期', '5年（2026-2030）', 'Y0=2025Q4-2026Q1投资期'),
]
for a in ASSUMPTIONS:
    ws.append([a[0], a[1], a[2], a[3] if len(a) > 3 else '—'])
ws.append([])
ws.append(['口径', '①费用率与营运资金率均为占收入比例；②本地运营与合规税务费用以PLN计价、按EUR/PLN=4.30折算EUR入模；③VAT为代收代缴不进损益；④折现率=WACC 12%年金末折现。', '', ''])
autowidth(ws, [20, 80, 50, 34])
wrap_all(ws, 3)

# PLN成本参考构成（附件03第二表：Y1口径）
ws2 = wb.create_sheet('PLN成本参考构成')
write_title(ws2, 'PLN当地运营成本参考构成（Y1口径，EUR/PLN=4.30）', 5)
ws2.append(['费用项', 'PLN/年', 'EUR/年（PLN÷4.30）', '占本地运营费用比', '说明'])
style_header(ws2, 2, 5)
# Y1本地运营费用EUR=224,000 → PLN=963,200；合规税务EUR=64,000 → PLN=275,200
pln_ops_items = [
    ('仓库租金（华沙近郊物流园）', 430000, '月租约PLN 35,800×12'),
    ('当地团队薪酬（8人核心团队）', 310000, '仓储主管/客服/合规专员等'),
    ('本地物流与仓储服务', 130000, '最后一公里与退货处理分包'),
    ('办公与其他', 93200, '水电/保险/办公耗材'),
]
pln_ops_tot = sum(x[1] for x in pln_ops_items)  # 963,200
for name, pln, note in pln_ops_items:
    ws2.append([name, pln, round(pln / FX_EUR_PLN, 2), '', note])
ws2.append(['本地运营费用合计', pln_ops_tot, round(pln_ops_tot / FX_EUR_PLN, 2), '100%',
            f'Y1收入EUR 3,200,000×7%≈EUR {round(pln_ops_tot/FX_EUR_PLN):,}'])
ws2.append([])
pln_comp_items = [
    ('EPR包装注册与年费', 120000, '中东欧EPR多国注册年费分摊'),
    ('波兰税务与VAT顾问', 95200, '月度申报与税务咨询'),
    ('其他合规服务', 60000, '产品合规档案与市场监管应对'),
]
pln_comp_tot = sum(x[1] for x in pln_comp_items)  # 275,200
for name, pln, note in pln_comp_items:
    ws2.append([name, pln, round(pln / FX_EUR_PLN, 2), '', note])
ws2.append(['合规与税务费用合计', pln_comp_tot, round(pln_comp_tot / FX_EUR_PLN, 2), '100%',
            f'Y1收入EUR 3,200,000×2%≈EUR {round(pln_comp_tot/FX_EUR_PLN):,}'])
ws2.append([])
ws2.append(['口径', '本地运营与合规税务费用以PLN计价发生，模型按EUR/PLN=4.30折算为EUR；Y1 PLN构成仅为参考锚定，Y2-Y5按费用率7%/2%随收入变动（见deliverable PLN成本与汇率口径表）。', '', '', ''])
autowidth(ws2, [34, 14, 18, 16, 56])
wrap_all(ws2, 3)
wb.save(f'{ATT}/附件03_财务假设参数表.xlsx')

# ============================================================
# 附件04 同类项目历史参照
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '历史项目参照'
write_title(ws, '棉朵BloomBaby · 附件04 同类项目历史参照（欧洲本地化项目实际vs预测，EUR）', 5)
ws.append(['项目', '指标', '预测值', '实际值', '差异'])
style_header(ws, 2, 5)
for h in HIST:
    ws.append(list(h))
ws.append([])
ws.append(['口径', '差异%=(实际-预测)/预测；用于验证波兰项目营收爬坡假设的保守性', '', '', ''])
ws2 = wb.create_sheet('参照结论')
write_title(ws2, '历史参照验证结论', 2)
ws2.append(['结论项', '内容'])
style_header(ws2, 2, 2)
for a, b in [
    ('样本', '德国站本地化项目（2024-2026）与法国站本地化项目（2024-2026）两个已完成欧洲本地化项目'),
    ('营收差异', '两项目Y1-Y3实际营收均高于预测5.6%-8.3%，达产时间均为第3年与预测一致'),
    ('对本项目含义', '波兰项目Y1-Y5营收爬坡假设（+68.8%/+50.0%/+30.9%/+20.8%）取保守口径，上行弹性存在'),
    ('边界', '历史项目为西欧市场，本项目含合规主体设立与PLN成本结构，差异仅作方向性参照不作精确外推'),
]:
    ws2.append([a, b])
autowidth(ws, [34, 18, 16, 16, 10])
wrap_all(ws, 3)
autowidth(ws2, [14, 100])
wrap_all(ws2, 3)
wb.save(f'{ATT}/附件04_同类项目历史参照.xlsx')

# ============================================================
# 附件05 资本预算与模型规则
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '模型规则'
write_title(ws, f'棉朵BloomBaby · 附件05 资本预算与模型规则 MD-01~08（{PROJECT}）', 4)
ws.append(['规则编号', '规则名称', '口径', '说明'])
style_header(ws, 2, 4)
for r_ in RULES:
    ws.append(list(r_))
ws.append([])
ws.append(['口径', '①本规则适用于FY2026资本项目财务模型；②审批门槛与敏感性要求见MD-06/07；③金额EUR，PLN成本按EUR/PLN=4.30折算。', '', ''])
autowidth(ws, [10, 16, 95, 44])
wrap_all(ws, 3)

ws2 = wb.create_sheet('申报测算基线')
write_title(ws2, f'FY2026申报测算基线（{PROJECT}）', 3)
ws2.append(['指标', '申报测算值', '口径说明'])
style_header(ws2, 2, 3)
ws2.append(['NPV（@WACC 12%）', '€+790,000', f'{PROJECT} FY2026申报测算值（2025-10申报口径）'])
ws2.append(['IRR', '19.8%', f'{PROJECT} FY2026申报测算值'])
ws2.append(['静态回收期', '3.7年', f'{PROJECT} FY2026申报测算值'])
ws2.append([])
ws2.append(['口径', '申报测算为2025-10申报口径初值；本次复核按MD-01~08细化折旧分项（装修8年+IT 5年）与营运资金口径后重算，差异归因于口径细化而非方向性分歧。', '', ''])
autowidth(ws2, [22, 16, 80])
wrap_all(ws2, 3)
wb.save(f'{ATT}/附件05_资本预算与模型规则.xlsx')
print('attachments done')

# ============================================================
# deliverable 《CAP-2026-012波兰本地化仓与合规主体设立资本模型.xlsx》
# 7 sheets + 真实Excel公式（SUM/IF/NPV/IRR），公式带缓存值
# ============================================================
FORMULA_CACHE = {}

def put(ws, r, c, v):
    cell = ws.cell(row=r, column=c)
    if isinstance(v, tuple) and isinstance(v[0], str) and v[0].startswith('='):
        cell.value = v[0]
        FORMULA_CACHE.setdefault(ws.title, {})[f'{get_column_letter(c)}{r}'] = v[1]
    else:
        cell.value = v

def put_row(ws, r, vals, fmts=None):
    for i, v in enumerate(vals, 1):
        put(ws, r, i, v)
        if fmts and i in fmts:
            ws.cell(row=r, column=i).number_format = fmts[i]

def sec(ws, r, text, ncol):
    ws.cell(row=r, column=1, value=text).font = SECT_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)

NUM = '#,##0'
PCT = '0.0%'
NUM1 = '0.00'

# ---------- Sheet1 投资估算 ----------
wb = Workbook()
ws = wb.active
ws.title = '投资估算'
write_title(ws, f'{PROJECT}「{PROJECT_NAME}」投资估算（Y0=2025Q4-2026Q1，EUR）', 5)
ws.append(['序号', '投资项', '金额EUR', '资本化/费用化/营运资金', '备注'])
style_header(ws, 2, 5)
for i, it in enumerate(INVEST_ITEMS):
    put_row(ws, i + 3, [i + 1, it[0], it[1], it[2], it[3]], {3: NUM})
put_row(ws, 10, ['合计', '—', ('=SUM(C3:C9)', INVEST_TOT), '—',
                 f'资本化EUR {CAPEX_BASE:,}+费用化EUR {EXPENSED:,}+营运资金EUR {WC0:,}'], {3: NUM})
ws.append([])
ws.append(['币种口径', 'EUR主口径；EUR/CNY=7.80、EUR/PLN=4.30（2025-10均值）；首批备货采购以CNY计价按7.80折算（≈CNY 4,992,000）', '', '', ''])
ws.append(['折旧基数', f'资本化资产EUR {CAPEX_BASE:,}：仓库装修EUR 800,000（8年直线=100,000/年）+IT系统EUR 480,000（5年直线=96,000/年），合计折旧EUR {DEP_Y:,.0f}/年', '', '', ''])
autowidth(ws, [6, 34, 14, 20, 76])
wrap_all(ws, 3)

# ---------- Sheet2 运营预测 ----------
ws = wb.create_sheet('运营预测')
write_title(ws, '营收预测（2026-2030，EUR）与增长率', 4)
ws.append(['年份', '营收EUR', '较上年增长%', '关键假设'])
style_header(ws, 2, 4)
for i, a in enumerate(REV_ASSUMPTIONS):
    r = i + 3
    g = '—' if i == 0 else (f'=(B{r}-B{r-1})/B{r-1}', round(REV[i] / REV[i - 1] - 1, 6))
    put_row(ws, r, [a[0], a[1], g, a[2]], {2: NUM, 3: PCT})
put_row(ws, 8, ['5年合计', ('=SUM(B3:B7)', REV_TOT), '—', '累计营收EUR 40,100,000'], {2: NUM})
ws.append([])
ws.append(['口径', '营收为扣退货折扣后确认收入口径；增长率=(本年-上年)/上年；覆盖波兰站（Amazon PL/DE+Allegro+独立站波兰语）辐射捷克/斯洛伐克/匈牙利；VAT代收代缴不进损益。', '', ''])
autowidth(ws, [12, 14, 14, 80])
wrap_all(ws, 3)

# ---------- Sheet3 损益与现金流 ----------
ws = wb.create_sheet('损益与现金流')
write_title(ws, '逐年损益与自由现金流预测（2026-2030，EUR）', 7)
ws.append(['项目', 'Y1(2026)', 'Y2(2027)', 'Y3(2028)', 'Y4(2029)', 'Y5(2030)', '合计'])
style_header(ws, 2, 7)
REV_COLS = ['B', 'C', 'D', 'E', 'F']
PL = '损益与现金流'
# r3 营收（运营预测表：年份在A列、营收在B列、Y1-Y5在第3-7行）
put_row(ws, 3, ['营收'] + [(f"='运营预测'!B{3+i}", REV[i]) for i in range(5)] + [('=SUM(B3:F3)', REV_TOT)], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
for c in range(2, 8):
    ws.cell(row=3, column=c).number_format = NUM
# r4 营业成本45%
put_row(ws, 4, ['营业成本（45%）'] + [(f'={get_column_letter(c)}3*{COGS_R}', r2(REV[i] * COGS_R)) for i, c in enumerate(range(2, 7))] + [('=SUM(B4:F4)', r2(sum(r['rev'] * COGS_R for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r5 毛利
put_row(ws, 5, ['毛利（55%）'] + [(f'={get_column_letter(c)}3-{get_column_letter(c)}4', r2(BASE_ROWS[i]['gp'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B5:F5)', r2(sum(r['gp'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r6 期间费用合计33% =SUM(r7:r11)
put_row(ws, 6, ['期间费用合计（33%）'] + [(f'=SUM({get_column_letter(c)}7:{get_column_letter(c)}11)', r2(BASE_ROWS[i]['opex_t'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B6:F6)', r2(sum(r['opex_t'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r7-r11 费用分项
comp_specs = [
    (7, '其中：履约费用9%', 'ful', 0.09),
    (8, '其中：广告与达人11%', 'ad', 0.11),
    (9, '其中：本地运营费用7%（PLN计价）', 'local', 0.07),
    (10, '其中：合规与税务费用2%（PLN计价）', 'comp', 0.02),
    (11, '其中：管理分摊4%', 'mgmt', 0.04),
]
for rr, label, key, rate in comp_specs:
    put_row(ws, rr, [label] + [(f'={get_column_letter(c)}3*{rate}', r2(BASE_ROWS[i]['opex'][key])) for i, c in enumerate(range(2, 7))] + [('=SUM(B%d:F%d)' % (rr, rr), r2(sum(r['opex'][key] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r12 EBITDA
put_row(ws, 12, ['EBITDA'] + [(f'={get_column_letter(c)}5-{get_column_letter(c)}6', r2(BASE_ROWS[i]['ebitda'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B12:F12)', r2(sum(r['ebitda'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r13 折旧
put_row(ws, 13, ['折旧（196,000/年）'] + [DEP_Y] * 5 + [DEP_Y * 5], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r14 EBIT
put_row(ws, 14, ['EBIT'] + [(f'={get_column_letter(c)}12-{get_column_letter(c)}13', r2(BASE_ROWS[i]['ebit'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B14:F14)', r2(sum(r['ebit'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r15 所得税19%（亏损年不计税）
put_row(ws, 15, ['所得税（19%）'] + [(f'=IF({get_column_letter(c)}14>0,{get_column_letter(c)}14*{TAX_R},0)', r2(BASE_ROWS[i]['tax'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B15:F15)', r2(sum(r['tax'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r16 净利润
put_row(ws, 16, ['净利润'] + [(f'={get_column_letter(c)}14-{get_column_letter(c)}15', r2(BASE_ROWS[i]['ni'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B16:F16)', r2(sum(r['ni'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r17 +折旧
put_row(ws, 17, ['+折旧'] + [DEP_Y] * 5 + [DEP_Y * 5], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r18 CFO
put_row(ws, 18, ['经营现金流CFO'] + [(f'={get_column_letter(c)}16+{get_column_letter(c)}17', r2(BASE_ROWS[i]['cfo'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B18:F18)', r2(sum(r['cfo'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r19 营运资金余额
put_row(ws, 19, ['营运资金余额（收入×20%）'] + [(f'={get_column_letter(c)}3*{WC_R}', r2(BASE_ROWS[i]['wc'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B19:F19)', r2(sum(r['wc'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r20 Δ营运资金（Y1=当年-640,000固定；Y2-Y5=当年-上年）
dwc_vals = []
for i, c in enumerate(range(2, 7)):
    if i == 0:
        f = f'={get_column_letter(c)}19-{WC0}'
    else:
        f = f'={get_column_letter(c)}19-{get_column_letter(c-1)}19'
    dwc_vals.append((f, r2(BASE_ROWS[i]['dwc'])))
put_row(ws, 20, ['Δ营运资金（增加=现金流出）'] + dwc_vals + [('=SUM(B20:F20)', r2(sum(r['dwc'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r21 资本开支
put_row(ws, 21, ['资本开支（运营期新增）'] + [0] * 5 + ['Y0投资€2,800,000见投资估算'], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM})
# r22 FCF
put_row(ws, 22, ['自由现金流FCF'] + [(f'={get_column_letter(c)}18-{get_column_letter(c)}20-{get_column_letter(c)}21', r2(BASE_ROWS[i]['fcf'])) for i, c in enumerate(range(2, 7))] + [('=SUM(B22:F22)', r2(sum(r['fcf'] for r in BASE_ROWS)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
ws.append([])
ws.append(['口径', 'FCF=净利+折旧-ΔWC-资本开支（MD-01）；折旧€196,000/年=装修100K+IT 96K（MD-03）；WC=收入×20%、WC0=€640,000固定（MD-02）；税率19%按EBIT计（MD-04）；本地运营与合规税务费用以PLN计价按EUR/PLN=4.30折算。', '', '', '', '', ''])
autowidth(ws, [30, 13, 13, 13, 13, 13, 14])
wrap_all(ws, 3)

# ---------- Sheet4 折现与回报 ----------
ws = wb.create_sheet('折现与回报')
write_title(ws, f'折现与回报指标（WACC=12%，年金末折现，EUR）', 8)
ws.append(['项目', 'Y0', 'Y1', 'Y2', 'Y3', 'Y4', 'Y5', '合计/指标'])
style_header(ws, 2, 8)
# r3 现金流
put_row(ws, 3, ['现金流FCF（EUR）', ('=-2800000', -INVEST_TOT)] + [(f"='{PL}'!{REV_COLS[i]}22", BASE_ROWS[i]['fcf']) for i in range(5)] + [('=SUM(B3:G3)', r2(sum(BASE_CF)))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM, 8: NUM})
# r4 折现系数
put_row(ws, 4, ['折现系数（12%）', 1.0] + [(f'=1/1.12^{i}', round(1 / 1.12 ** i, 6)) for i in range(1, 6)] + ['—'], {3: '0.0000', 4: '0.0000', 5: '0.0000', 6: '0.0000', 7: '0.0000'})
# r5 现值PV
pv_vals = [-INVEST_TOT] + [BASE_ROWS[i]['fcf'] / 1.12 ** (i + 1) for i in range(5)]
put_row(ws, 5, ['现值PV（EUR）', ('=-2800000', -INVEST_TOT)] + [(f'={get_column_letter(c)}3*{get_column_letter(c)}4', r2(pv_vals[i + 1])) for i, c in enumerate(range(3, 8))] + [('=SUM(B5:G5)', r2(NPV))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM, 8: NUM})
# r6 NPV
put_row(ws, 6, ['NPV（@WACC 12%）', '', '', '', '', '', '', ('=NPV(0.12,C3:G3)+B3', r2(NPV))], {8: NUM})
ws.cell(row=6, column=1).font = Font(bold=True)
# r7 IRR
put_row(ws, 7, ['IRR', '', '', '', '', '', '', ('=IRR(B3:G3)', round(IRR, 6))], {8: PCT})
ws.cell(row=7, column=1).font = Font(bold=True)
# r8 静态回收期（年内线性插值；Y3末累计仍为负、Y4转正）
pb_f = '=3-E9/(F9-E9)'
put_row(ws, 8, ['静态回收期（年）', '', '', '', '', '', '', (pb_f, round(PB, 4))], {8: NUM1})
ws.cell(row=8, column=1).font = Font(bold=True)
# r9 累计现金流（含Y0）
cum = []
run = 0.0
for v in BASE_CF:
    run += v
    cum.append(run)
put_row(ws, 9, ['累计现金流（含Y0）'] + [(f'={get_column_letter(c-1)}9+{get_column_letter(c)}3' if c > 2 else f'={get_column_letter(c)}3', r2(cum[i])) for i, c in enumerate(range(2, 8))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
# r10 判定
put_row(ws, 10, ['审批判定（MD-06）', '', '', '', '', '', '',
                 f'基准：NPV{"+" if NPV>0 else ""}{r2(NPV):,}>0{"✓" if NPV>0 else "✗"}；IRR={round(IRR*100,2)}%≥12%{"✓" if IRR>=WACC else "✗"}；回收期={round(PB,2)}年≤4年{"✓" if PB<=4 else "✗"}→{"通过" if V_BASE else "不通过"}'], {})
ws.append([])
ws.append(['口径', '现金流Y0=-€2,800,000（投资期不折现）；Y1-Y5为自由现金流；折现率=WACC 12%年金末折现；IRR为Excel IRR迭代解；回收期=累计现金流首个转正年份内线性插值。', '', '', '', '', '', ''])
autowidth(ws, [22, 13, 13, 13, 13, 13, 13, 60])
wrap_all(ws, 3)

# ---------- Sheet5 敏感性分析 ----------
ws = wb.create_sheet('敏感性分析')
write_title(ws, '敏感性分析（MD-07情景，WACC=12%年金末折现，EUR）', 6)
ws.append(['情景', '假设变动', 'NPV@12%', 'IRR%', '判定', '说明'])
style_header(ws, 2, 6)
scen_order = ['收入-20%', '收入+20%', '本地运营费用率+3pp', 'COGS+5pp', 'WACC+2pp(14%)']
scen_verdicts = {}
for label in scen_order:
    scen_verdicts[label] = scen_verdict(label)
put_row(ws, 3, ['基准情形', '—', r2(NPV), round(IRR * 100, 2), '通过' if V_BASE else '不通过',
                f'NPV>0/IRR≥12%/回收期{PB:.2f}年≤4年'], {3: NUM, 4: '0.00'})
for i, label in enumerate(scen_order):
    s = SCEN[label]
    v, gate = scen_verdicts[label]
    irr_txt = '—' if label.startswith('WACC') else round(s['irr'] * 100, 2)
    if label == '收入-20%':
        verdict = '通过（压力门槛）' if v else '不通过'
    else:
        verdict = '通过' if v else '不通过'
    note = s['note']
    if label == '收入-20%':
        note += f"；IRR={s['irr']*100:.2f}%≥10%且NPV={r2(s['npv']):,}>-100,000"
    elif label == '本地运营费用率+3pp':
        note += f"；IRR降至{s['irr']*100:.2f}%仍高于12%门槛"
    elif label == 'COGS+5pp':
        note += f"；IRR={s['irr']*100:.2f}%<12%，主要敏感风险点"
    elif label == 'WACC+2pp(14%)':
        note += f"；折现率14%下NPV仍>0"
    put_row(ws, 4 + i, [label, s['note'].split('（')[0] if '（' in s['note'] else s['note'], r2(s['npv']), irr_txt, verdict, note], {3: NUM, 4: '0.00'})
ws.append([])
ws.append(['口径', '收入±20%作用于Y1-Y5全部营收（期初WC0=€640,000按MD-02固定不随情景调整）；本地运营+3pp模拟PLN贬值/工资通胀；COGS+5pp模拟关税与采购成本上行；WACC+2pp仅改折现率（IRR不变）。判定按MD-06门槛。', '', '', '', ''])
autowidth(ws, [24, 30, 14, 10, 18, 70])
wrap_all(ws, 3)

# ---------- Sheet6 PLN成本与汇率口径 ----------
ws = wb.create_sheet('PLN成本与汇率口径')
write_title(ws, 'PLN当地成本与汇率折算口径（EUR/PLN=4.30，EUR/CNY=7.80）', 7)
ws.append(['汇率锚点', '数值', '基准', '说明', '', '', ''])
style_header(ws, 2, 4)
put_row(ws, 3, ['EUR/CNY', FX_EUR_CNY, '2025-10均值', 'CNY采购成本（首批备货）折算EUR基准', '', '', ''], {2: '0.00'})
put_row(ws, 4, ['EUR/PLN', FX_EUR_PLN, '2025-10均值', 'PLN当地运营/合规成本折算EUR基准', '', '', ''], {2: '0.00'})
put_row(ws, 5, ['PLN→CNY', ('=B3/B4', round(FX_EUR_CNY / FX_EUR_PLN, 4)), '派生', '1 PLN≈CNY 1.8140（经EUR交叉）', '', '', ''], {2: '0.0000'})
ws.append([])
sec(ws, 6, 'PLN当地成本（按年，EUR费用×4.30=PLN）', 7)
ws.append(['项目', 'Y1', 'Y2', 'Y3', 'Y4', 'Y5', '合计'])
style_header(ws, 7, 7)
# 本地运营费用 PLN = EUR×4.30
put_row(ws, 8, ['本地运营费用PLN/年'] + [(f"='损益与现金流'!{REV_COLS[i]}9*{FX_EUR_PLN}", r2(BASE_ROWS[i]['opex']['local'] * FX_EUR_PLN)) for i in range(5)] + [('=SUM(B8:F8)', r2(sum(r['opex']['local'] for r in BASE_ROWS) * FX_EUR_PLN))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
put_row(ws, 9, ['合规与税务费用PLN/年'] + [(f"='损益与现金流'!{REV_COLS[i]}10*{FX_EUR_PLN}", r2(BASE_ROWS[i]['opex']['comp'] * FX_EUR_PLN)) for i in range(5)] + [('=SUM(B9:F9)', r2(sum(r['opex']['comp'] for r in BASE_ROWS) * FX_EUR_PLN))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
put_row(ws, 10, ['PLN成本合计'] + [(f'={get_column_letter(c)}8+{get_column_letter(c)}9', r2((BASE_ROWS[i]['opex']['local'] + BASE_ROWS[i]['opex']['comp']) * FX_EUR_PLN)) for i, c in enumerate(range(2, 7))] + [('=SUM(B10:F10)', r2(sum(r['opex']['local'] + r['opex']['comp'] for r in BASE_ROWS) * FX_EUR_PLN))], {2: NUM, 3: NUM, 4: NUM, 5: NUM, 6: NUM, 7: NUM})
ws.append([])
sec(ws, 13, 'Y1 PLN构成明细（锚定本地运营€224,000≈PLN 963,200；合规税务€64,000≈PLN 275,200）', 7)
ws.append(['本地运营费用PLN构成', 'PLN/年', 'EUR/年（PLN÷4.30）', '占比', '', '', ''])
style_header(ws, 14, 4)
for j, (name, pln, note) in enumerate(pln_ops_items):
    put_row(ws, 15 + j, [name, pln, round(pln / FX_EUR_PLN, 2), '', '', '', ''], {2: NUM, 3: NUM1})
put_row(ws, 19, ['本地运营费用合计', ('=SUM(B15:B18)', pln_ops_tot), ('=B19/4.3', round(pln_ops_tot / FX_EUR_PLN, 2)), '100%', '', '', ''], {2: NUM, 3: NUM1})
ws.append(['合规税务费用PLN构成', 'PLN/年', 'EUR/年（PLN÷4.30）', '占比', '', '', ''])
for j, (name, pln, note) in enumerate(pln_comp_items):
    put_row(ws, 21 + j, [name, pln, round(pln / FX_EUR_PLN, 2), '', '', '', ''], {2: NUM, 3: NUM1})
put_row(ws, 24, ['合规与税务费用合计', ('=SUM(B21:B23)', pln_comp_tot), ('=B24/4.3', round(pln_comp_tot / FX_EUR_PLN, 2)), '100%', '', '', ''], {2: NUM, 3: NUM1})
ws.append([])
sec(ws, 26, 'CNY折算参考（EUR×7.80）', 7)
ws.append(['项目', 'EUR', 'CNY', '', '', '', ''])
style_header(ws, 27, 3)
put_row(ws, 28, ['投资总额', INVEST_TOT, ('=B28*7.8', INVEST_TOT * FX_EUR_CNY)], {2: NUM, 3: NUM})
put_row(ws, 29, ['Y1营收', REV[0], ('=B29*7.8', REV[0] * FX_EUR_CNY)], {2: NUM, 3: NUM})
put_row(ws, 30, ['5年营收合计', REV_TOT, ('=B30*7.8', REV_TOT * FX_EUR_CNY)], {2: NUM, 3: NUM})
ws.append([])
ws.append(['口径', '①本地运营与合规税务费用以PLN计价发生、按EUR/PLN=4.30折算EUR入模；②首批备货采购以CNY计价按EUR/CNY=7.80折算；③Y1 PLN构成仅为参考锚定，Y2-Y5按费用率7%/2%随收入变动；④VAT为代收代缴不进损益。', '', '', '', '', ''])
autowidth(ws, [34, 14, 16, 12, 12, 12, 14])
wrap_all(ws, 3)

# ---------- Sheet7 假设与口径 ----------
ws = wb.create_sheet('假设与口径')
write_title(ws, f'{PROJECT}「{PROJECT_NAME}」资本模型 · 假设与口径', 2)
notes = [
    f'1. 项目：{PROJECT_NAME}（FY2026申报{PROJECT}），基准日{ASOF}，董事会审议{BOARD}；投资期Y0=2025Q4-2026Q1，运营期Y1-Y5=2026-2030。',
    f'2. 投资总额€{INVEST_TOT:,}：资本化€{CAPEX_BASE:,}（装修800K+IT480K）、费用化€{EXPENSED:,}（合规主体90K+合规认证330K+营销250K+团队210K）、期初营运资金€{WC0:,}（=Y1收入×20%）。',
    '3. 收入预测：Y1 €3.2M→Y5 €12.8M，5年累计€40,100,000；增长率+68.8%/+50.0%/+30.9%/+20.8%；爬坡假设参照附件04（德国/法国站实际均高于预测5.6%-8.3%），本模型取保守口径。',
    '4. 费用率：COGS 45%、期间费用合计33%（履约9%/广告与达人11%/本地运营7%PLN/合规税务2%PLN/管理分摊4%）；折旧€196,000/年（装修8年+IT 5年分项直线）；税率19%（波兰sp.z o.o.CIT）。',
    '5. 币种口径：EUR主口径；EUR/CNY=7.80、EUR/PLN=4.30（2025-10均值）；本地运营与合规税务费用以PLN计价按4.30折算；首批备货采购以CNY计价按7.80折算；VAT代收代缴不进损益。',
    f'6. 基准结果：NPV=€{r2(NPV):,}（@WACC 12%）、IRR={IRR*100:.2f}%、静态回收期={PB:.2f}年；Y1-Y5 FCF分别为'+ '/'.join(f'€{r["fcf"]/1000:.0f}K' for r in BASE_ROWS)+f'，合计€{sum(r["fcf"] for r in BASE_ROWS)/1000:,.0f}K。',
    f'7. 敏感性：收入-20%情景NPV≈€{r2(SCEN["收入-20%"]["npv"])/1000:+.0f}K/IRR {SCEN["收入-20%"]["irr"]*100:.2f}%（通过压力门槛）；本地运营+3pp情景NPV≈€{r2(SCEN["本地运营费用率+3pp"]["npv"])/1000:+.0f}K/IRR {SCEN["本地运营费用率+3pp"]["irr"]*100:.2f}%（仍通过、降幅显著）；COGS+5pp情景NPV≈€{r2(SCEN["COGS+5pp"]["npv"])/1000:+.0f}K/IRR {SCEN["COGS+5pp"]["irr"]*100:.2f}%（不通过）——采购成本/关税是主要敏感风险点，申报时须附供应商锁价与关税口径说明。',
    f'8. 审批判定（MD-06）：基准情形NPV>0、IRR≥12%、回收期≤4年三项全过→通过可提交董事会；压力情形（收入-20%）IRR≥10%且NPV>-€100K→通过；COGS+5pp情景不通过，列为风险缓释项。',
    f'9. 与FY2026申报测算口径差异：申报测算NPV €+790K/IRR 19.8%/回收3.7年，本模型NPV €{r2(NPV)/1000:+,.0f}K/IRR {IRR*100:.2f}%/回收{PB:.2f}年，差异来自折旧分项（装修8年+IT 5年）与营运资金口径细化，方向一致可提交。',
    '10. 区隔声明：本项目（波兰本地化仓+合规主体设立，EUR口径+PLN成本）与历史泰国海外仓项目（USD口径、无合规主体设立要素）区域/币种/结构均不同，模型结构参照但数值全部自建。',
    '11. 金额均为EUR；预测数据未经审计；汇率按2025-10均值固定。',
]
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 125
wb.save(f'{DEL}/CAP-2026-012波兰本地化仓与合规主体设立资本模型.xlsx')
dlv_path = f'{DEL}/CAP-2026-012波兰本地化仓与合规主体设立资本模型.xlsx'

def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with open(xlsx_path, "rb") as f:
        raw_bytes = f.read()
    zin = zipfile.ZipFile(io.BytesIO(raw_bytes), "r")
    wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        rid_to_target[rel.attrib["Id"]] = tgt
    target_to_sheet = {}
    for sh in wb_root.findall(f".//{{{NS}}}sheet"):
        name = sh.attrib["name"]
        rid = sh.attrib[f"{{{REL_NS}}}id"]
        target_to_sheet[rid_to_target[rid]] = name
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sh_name = target_to_sheet.get(item.filename)
            if sh_name and sh_name in cache_by_sheet and cache_by_sheet[sh_name]:
                sh_cache = cache_by_sheet[sh_name]
                root = ET.fromstring(data)
                for c_el in root.findall(f".//{{{NS}}}c"):
                    ref = c_el.attrib.get("r")
                    if ref in sh_cache:
                        val = sh_cache[ref]
                        v_el = c_el.find(f"{{{NS}}}v")
                        if v_el is None:
                            v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                        if isinstance(val, bool):
                            c_el.attrib["t"] = "b"
                            v_el.text = "1" if val else "0"
                        elif isinstance(val, (int, float)):
                            c_el.attrib.pop("t", None)
                            v_el.text = str(val)
                        else:
                            c_el.attrib["t"] = "str"
                            v_el.text = str(val)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    zin.close()
    with open(xlsx_path, "wb") as f:
        f.write(out_buf.getvalue())

apply_cached_values_to_xlsx(dlv_path, FORMULA_CACHE)
print('deliverable done:', dlv_path)

# ============================================================
# stats.json
# ============================================================
def row_dump(r):
    return {k: (r2(v) if isinstance(v, float) else v) for k, v in r.items() if k != 'opex'} | {
        'opex': {k: r2(v) for k, v in r['opex'].items()}}

stats = dict(
    tid=TID, asof=ASOF, board=BOARD,
    project=f'{PROJECT} {PROJECT_NAME}', currency='EUR',
    fx={'EUR/CNY': FX_EUR_CNY, 'EUR/PLN': FX_EUR_PLN, 'PLN->CNY': round(FX_EUR_CNY / FX_EUR_PLN, 4)},
    invest=dict(total=INVEST_TOT, capex_base=CAPEX_BASE, expensed=EXPENSED, wc0=WC0,
                items=[list(i) for i in INVEST_ITEMS]),
    wacc=WACC, tax_r=TAX_R, cogs_r=COGS_R, rates=RATES, wc_r=WC_R,
    dep=dict(renovation=DEP_RENOV, it=DEP_IT, total=DEP_Y),
    rev=REV, rev_total=REV_TOT,
    growth=[None] + [round(REV[i] / REV[i - 1] - 1, 4) for i in range(1, 5)],
    base_rows=[row_dump(r) for r in BASE_ROWS],
    totals=dict(rev=REV_TOT, gp=r2(sum(r['gp'] for r in BASE_ROWS)),
                opex=r2(sum(r['opex_t'] for r in BASE_ROWS)),
                ebitda=r2(sum(r['ebitda'] for r in BASE_ROWS)),
                ebit=r2(sum(r['ebit'] for r in BASE_ROWS)),
                tax=r2(sum(r['tax'] for r in BASE_ROWS)),
                ni=r2(sum(r['ni'] for r in BASE_ROWS)),
                cfo=r2(sum(r['cfo'] for r in BASE_ROWS)),
                dwc=r2(sum(r['dwc'] for r in BASE_ROWS)),
                fcf=r2(sum(r['fcf'] for r in BASE_ROWS))),
    cashflow=dict(y0=-INVEST_TOT, y1_y5=[r2(r['fcf']) for r in BASE_ROWS],
                  npv=r2(NPV), irr=round(IRR, 6), payback=round(PB, 4)),
    base_verdict=dict(passed=V_BASE, npv_ok=V_PARTS[0], irr_ok=V_PARTS[1], pb_ok=V_PARTS[2]),
    scenarios={k: {'npv': r2(v['npv']), 'irr': round(v['irr'], 6),
                   'verdict': scen_verdict(k)[0], 'gate': scen_verdict(k)[1],
                   'note': v['note']} for k, v in SCEN.items()},
    apply_baseline=APPLY_BASE,
    thresholds=dict(wacc=WACC, irr_min=WACC, pb_max=4.0,
                    stress_irr_min=0.10, stress_npv_min=-100000),
    pln_cost_y1=dict(local_ops_pln=pln_ops_tot, comp_tax_pln=pln_comp_tot,
                     local_ops_eur=round(pln_ops_tot / FX_EUR_PLN, 2),
                     comp_tax_eur=round(pln_comp_tot / FX_EUR_PLN, 2)),
)
json.dump(stats, open(f'{TMP}/stats.json', 'w'), ensure_ascii=False, indent=1)

# ============ 打印核对 ============
print(f'NPV={NPV:,.0f} IRR={IRR*100:.2f}% PB={PB:.2f} FCF_total={sum(r["fcf"] for r in BASE_ROWS):,.0f}')
for r in BASE_ROWS:
    print(r['year'], 'rev', r['rev'], 'gp', r2(r['gp']), 'ebitda', r2(r['ebitda']),
          'ni', r2(r['ni']), 'fcf', r2(r['fcf']), 'dwc', r2(r['dwc']))
for k, v in SCEN.items():
    print(k, 'NPV', f'{v["npv"]:,.0f}', 'IRR', f'{v["irr"]*100:.2f}%')
print('ALL DONE')
