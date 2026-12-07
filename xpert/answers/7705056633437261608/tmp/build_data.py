#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056633437261608 · 资本项目与投资者沟通工作流/构建资本项目模型
场景：棉朵BloomBaby 财务部，2025-11-12，为FY2026资本申报项目CAP-2026-001
"泰国海外仓与市场进入项目"（申请额$1,850,000）构建5年期资本项目财务模型，
输出投资估算/运营预测/损益现金流/折现回报（NPV/IRR/回收期）/敏感性分析。
基准日2025-11-12；折现率=WACC 12%。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave52_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2
r2p = lambda x: round(float(x),2)

ASOF = '2025-11-12'
WACC = 0.12
INVEST = 1850000
YEARS = ['Y1(2026)','Y2(2027)','Y3(2028)','Y4(2029)','Y5(2030)']

# ============ 项目参数 ============
REV = [2400000, 4100000, 6300000, 8200000, 9800000]
COGS_R = 0.49          # 营业成本率（采购+国际物流+泰国关税+本地仓储分摊）
RATES = dict(ful=0.10, ad=0.11, ops=0.07, mgmt=0.04)  # 期间费用率合计32%
DEP_BASE = 970000      # 固定资产原值=仓库装修620K+IT系统350K
DEP_Y = DEP_BASE/5     # 5年直线无残值 = 194,000
TAX_R = 0.20           # 泰国子公司所得税率
WC_R = 0.20            # 营运资金=收入×20%（存货+应收-应付）
WC0 = REV[0]*WC_R      # 期初备货480,000=Y1收入×20%

# ============ 附件01 项目投资估算 ============
# (投资项, 金额USD, 资本化/费用化, 备注)
INVEST_ITEMS = [
 ('仓库租赁改造与装修',620000,'资本化','曼谷仓租赁改造+货架/分拣/安全设施'),
 ('IT系统与泰语本地化',350000,'资本化','独立站泰语版+TikTok/Lazada店铺+支付对接'),
 ('营销启动费',220000,'费用化','泰国市场品牌投放与达人启动'),
 ('团队组建与培训',180000,'费用化','本地团队招聘/培训/驻外派驻'),
 ('首批备货（期初营运资金）',480000,'营运资金','=Y1收入$2.4M×20%存货占用'),
]
INVEST_TOT = sum(i[1] for i in INVEST_ITEMS)  # 1,850,000

# ============ 附件02 运营预测假设 ============
# (年份, 营收预测USD, 营收假设说明)
REV_ASSUMPTIONS = [
 ('Y1(2026)',2400000,'泰国站上线年：TikTok泰国+Lazada+独立站泰语站，耗材为主'),
 ('Y2(2027)',4100000,'爬坡年：复购起量+大件（婴儿车/床垫）上架'),
 ('Y3(2028)',6300000,'放量年：泰国站进入母婴类目Top10目标'),
 ('Y4(2029)',8200000,'成熟年：大件占比提升至35%'),
 ('Y5(2030)',9800000,'稳态年：增速放缓至+20%'),
]
GROWTH = ['—','+70.8%','+53.7%','+30.2%','+19.5%']

# ============ 附件03 财务假设参数 ============
ASSUMPTIONS = [
 ['折现率（WACC）','12%/年','集团WACC，年金末折现','—'],
 ['所得税率','20%','泰国子公司企业所得税率','—'],
 ('折旧政策','固定资产$970,000（仓库装修$620K+IT系统$350K）5年直线折旧无残值=$194,000/年；首批备货$480K为存货不摊销；营销启动$220K与团队费$180K于Y0费用化',None),
 ('营业成本率','49%','采购成本+国际物流+泰国关税+本地仓储履约分摊占收入比'),
 ('履约费用率','10%','泰国本地配送+平台佣金仓储分摊'),
 ('广告与达人费用率','11%','TikTok/Lazada/Google泰国投放+达人佣金'),
 ('本地运营费用率','7%','本地团队薪酬+办公+合规'),
 ('管理分摊率','4%','总部职能分摊'),
 ('营运资金率','20%','（存货+应收账款-应付账款）/收入；期初备货$480K=Y1收入×20%'),
 ('预测期','5年（2026-2030）','Y0=2025Q4-2026Q1投资期'),
]

# ============ 附件04 同类项目历史参照 ============
# (项目, 指标, 预测值, 实际值, 差异%)
HIST = [
 ('欧洲站放量项目（2024-2026）','Y1营收预测USD',2900000,3200000,'+10.3%'),
 ('欧洲站放量项目（2024-2026）','Y2营收预测USD',5100000,5600000,'+9.8%'),
 ('欧洲站放量项目（2024-2026）','Y3营收预测USD',7000000,7400000,'+5.7%'),
 ('欧洲站放量项目（2024-2026）','达产时间','第3年', '第3年','一致'),
 ('墨西哥站项目（2023-2025）','Y1营收预测USD',900000,980000,'+8.9%'),
 ('墨西哥站项目（2023-2025）','Y2营收预测USD',1500000,1620000,'+8.0%'),
]

# ============ 附件05 资本预算与模型规则 MD-01~08 ============
RULES = [
 ['MD-01','估值口径','FCF=净利润+折旧-Δ营运资金-资本开支；折现率=WACC 12%；期末现金流折现','年金末折现，Y0投资额不折现'],
 ['MD-02','营运资金','营运资金=收入×20%（存货+应收-应付）；期初备货$480K=Y1收入×20%；ΔWC=当年WC-上年WC','WC_0=$480,000'],
 ['MD-03','折旧摊销','固定资产$970,000（装修$620K+IT$350K）5年直线无残值=$194,000/年；备货/营销/团队费不摊销','折旧仅影响损益不影响现金'],
 ['MD-04','税率','泰国子公司所得税率20%，按EBIT计税','亏损年不产生税盾结转（本模型无亏损年）'],
 ['MD-05','费用率假设','COGS 49%、履约10%、广告11%、本地运营7%、管理分摊4%（占收入比）','费用率按附件03假设执行'],
 ['MD-06','审批门槛','基准情形须NPV>0且IRR≥WACC 12%且回收期≤4年；压力情形（收入-20%）IRR≥10%且NPV>-100K','全部满足才可提交董事会'],
 ['MD-07','敏感性分析','必测三情景：收入±20%、COGS+3pp、WACC+2pp（14%）','输出NPV与IRR对比表'],
 ['MD-08','报告输出','投资估算/运营预测/损益与现金流/折现与回报/敏感性分析/假设与口径 六表','金额USD'],
]

# ============ 模型计算 ============
def build_model(rev, cogs_r=COGS_R, rates=None, dep=DEP_Y, tax_r=TAX_R, wc_r=WC_R, wacc=WACC):
    if rates is None: rates = RATES
    wc_prev = WC0   # MD-02：期初营运资金WC_0=$480,000固定，不随情景收入浮动
    rows = []
    for i, r_ in enumerate(rev):
        gp = r_*(1-cogs_r)
        opex = {k: r_*v for k, v in rates.items()}
        opex_t = sum(opex.values())
        ebitda = gp - opex_t
        ebit = ebitda - dep
        tax = ebit*tax_r
        ni = ebit - tax
        cfo = ni + dep
        wc = r_*wc_r
        dwc = wc - wc_prev
        wc_prev = wc
        fcf = cfo - dwc
        rows.append(dict(year=YEARS[i], rev=r_, gp=gp, opex=opex, opex_t=opex_t,
                         ebitda=ebitda, ebit=ebit, tax=tax, ni=ni, cfo=cfo,
                         wc=wc, dwc=dwc, fcf=fcf))
    return rows

def npv_at(cf, r):
    return sum(c/(1+r)**i for i, c in enumerate(cf))

def irr_solve(cf):
    lo, hi = -0.99, 1.0
    for _ in range(200):
        m = (lo+hi)/2
        if npv_at(cf, m) > 0: lo = m
        else: hi = m
    return (lo+hi)/2

def payback(cf, invest):
    cum = 0
    for i, c in enumerate(cf[1:], 1):
        prev = cum; cum += c
        if cum >= invest:
            return (i-1) + (invest-prev)/c
    return None

BASE_ROWS = build_model(REV)
BASE_CF = [-INVEST] + [r['fcf'] for r in BASE_ROWS]
NPV = npv_at(BASE_CF, WACC)
IRR = irr_solve(BASE_CF)
PB = payback(BASE_CF, INVEST)

# 敏感性
SCEN = {}
for label, revx, cr, wr in [
    ('收入-20%', [x*0.8 for x in REV], COGS_R, WACC),
    ('收入+20%', [x*1.2 for x in REV], COGS_R, WACC),
    ('COGS+3pp', REV, COGS_R+0.03, WACC),
    ('WACC+2pp(14%)', REV, COGS_R, 0.14),
]:
    rows = build_model(revx, cogs_r=cr, wacc=wr)
    cf = [-INVEST] + [r['fcf'] for r in rows]
    SCEN[label] = dict(npv=npv_at(cf, wr), irr=irr_solve(cf), rows=rows)

# ============ 附件落盘 ============
# 附件01 投资估算
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '投资估算'
hdr = ['序号','投资项','金额USD','资本化/费用化/营运资金','备注']
data = [[i+1]+list(it) for i, it in enumerate(INVEST_ITEMS)]
data.append(['合计','—',INVEST_TOT,'—','与FY2026申报CAP-2026-001申请额一致'])
style_sheet(ws, hdr, data, [8,30,14,18,52],
 '棉朵BloomBaby · 附件01 泰国海外仓与市场进入项目投资估算（Y0，2025Q4-2026Q1）',
 notes=['口径：金额USD；资本化项进入固定资产按MD-03折旧；费用化项Y0一次性费用；首批备货为期初营运资金不摊销。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_项目投资估算.xlsx'))

# 附件02 运营预测
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '运营预测'
hdr = ['年份','营收预测USD','营收假设','较上年增长%']
data = [[a[0],a[1],a[2],g] for a,g in zip(REV_ASSUMPTIONS,GROWTH)]
data.append(['5年合计',sum(REV),'—','—'])
style_sheet(ws, hdr, data, [12,16,64,14],
 '棉朵BloomBaby · 附件02 项目运营预测（2026-2030，USD）',
 notes=['口径：营收为含税前确认收入口径（扣退货折扣后）；增长率=(本年-上年)/上年；预测期5年。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_项目运营预测.xlsx'))

# 附件03 财务假设
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '财务假设'
hdr = ['参数','取值','说明','备注']
data = [[a[0],a[1],a[2],a[3] if len(a)>3 else '—'] for a in ASSUMPTIONS]
style_sheet(ws, hdr, data, [18,60,44,30],
 '棉朵BloomBaby · 附件03 财务假设参数表',
 notes=['说明：①费用率与营运资金率均为占收入比例；②折旧按5年直线无残值；③折现率=WACC 12%年金末折现。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_财务假设参数表.xlsx'))

# 附件04 历史参照
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史项目参照'
hdr = ['项目','指标','预测值','实际值','差异']
data = [list(h) for h in HIST]
style_sheet(ws, hdr, data, [30,18,16,16,10],
 '棉朵BloomBaby · 附件04 同类项目历史参照（欧洲站/墨西哥站实际vs预测）',
 notes=['口径：差异%=(实际-预测)/预测；用于验证泰国项目营收爬坡假设的保守性。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_同类项目历史参照.xlsx'))

# 附件05 规则
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '模型规则'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,16,95,40],
 '棉朵BloomBaby · 附件05 资本预算与模型规则 MD-01~08',
 notes=['说明：①本规则适用于FY2026资本项目财务模型；②审批门槛与敏感性要求见MD-06/07；③金额USD。'])
# 申报测算基线：R10/golden 对照所需的 FY2026 申报测算值（CAP-2026-001）
ws2 = wb.create_sheet('申报测算基线')
style_sheet(ws2, ['指标','申报测算值','口径说明'], [
 ['NPV（@WACC 12%）','+$420,000','CAP-2026-001 FY2026申报测算值（2025-10申报口径）'],
 ['IRR','18.2%','CAP-2026-001 FY2026申报测算值'],
 ['静态回收期','3.8年','CAP-2026-001 FY2026申报测算值'],
], [26,16,62],
 '棉朵BloomBaby · FY2026申报测算基线（CAP-2026-001）',
 notes=['申报测算为2025-10申报口径初值；本次复核按MD-01~08细化折旧与营运资金分项后重算，差异归因于口径细化而非方向性分歧。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_资本预算与模型规则.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '投资估算'
hdr = ['序号','投资项','金额USD','类型','备注']
data = [[i+1]+list(it) for i, it in enumerate(INVEST_ITEMS)]
data.append(['合计','—',INVEST_TOT,'—','=FY2026申报CAP-2026-001申请额$1,850,000'])
style_sheet(ws, hdr, data, [8,30,14,18,52],
 '棉朵BloomBaby · 泰国项目投资估算（Y0）', freeze=4)

ws = wb.create_sheet('运营预测')
hdr = ['年份','营收USD','较上年增长%','关键假设']
data = [[a[0],a[1],g,a[2]] for a,g in zip(REV_ASSUMPTIONS,GROWTH)]
data.append(['5年合计',sum(REV),'—','累计营收$30,800,000'])
style_sheet(ws, hdr, data, [12,16,14,64], '棉朵BloomBaby · 运营预测（2026-2030）', freeze=4)

ws = wb.create_sheet('损益与现金流')
hdr = ['项目','Y1','Y2','Y3','Y4','Y5','合计']
def col(get): return [r2(get(r)) for r in BASE_ROWS]
rows_pl = [
 ['营收',*[r['rev'] for r in BASE_ROWS],sum(REV)],
 ['营业成本(49%)',*[r['rev']-r['gp'] for r in BASE_ROWS],sum(r['rev']-r['gp'] for r in BASE_ROWS)],
 ['毛利',*col(lambda r:r['gp']),sum(r['gp'] for r in BASE_ROWS)],
 ['期间费用合计(32%)',*col(lambda r:r['opex_t']),sum(r['opex_t'] for r in BASE_ROWS)],
 ['其中：履约10%',*[round(r['rev']*0.10) for r in BASE_ROWS],sum(round(r['rev']*0.10) for r in BASE_ROWS)],
 ['其中：广告11%',*[round(r['rev']*0.11) for r in BASE_ROWS],sum(round(r['rev']*0.11) for r in BASE_ROWS)],
 ['其中：本地运营7%',*[round(r['rev']*0.07) for r in BASE_ROWS],sum(round(r['rev']*0.07) for r in BASE_ROWS)],
 ['其中：管理分摊4%',*[round(r['rev']*0.04) for r in BASE_ROWS],sum(round(r['rev']*0.04) for r in BASE_ROWS)],
 ['EBITDA',*col(lambda r:r['ebitda']),sum(r['ebitda'] for r in BASE_ROWS)],
 ['折旧(194K/年)',*[DEP_Y]*5,DEP_Y*5],
 ['EBIT',*col(lambda r:r['ebit']),sum(r['ebit'] for r in BASE_ROWS)],
 ['所得税(20%)',*col(lambda r:r['tax']),sum(r['tax'] for r in BASE_ROWS)],
 ['净利润',*col(lambda r:r['ni']),sum(r['ni'] for r in BASE_ROWS)],
 ['+折旧',*[DEP_Y]*5,DEP_Y*5],
 ['经营现金流CFO',*col(lambda r:r['cfo']),sum(r['cfo'] for r in BASE_ROWS)],
 ['Δ营运资金（增加=现金流出）',*[r['dwc'] for r in BASE_ROWS],sum(r['dwc'] for r in BASE_ROWS)],
 ['资本开支（运营期新增）',0,0,0,0,0,'Y0投资$1,850,000见投资估算'],
 ['自由现金流FCF',*[r['fcf'] for r in BASE_ROWS],sum(r['fcf'] for r in BASE_ROWS)],
]
rows_pl = [[r2(x) if isinstance(x,float) else x for x in row] for row in rows_pl]
style_sheet(ws, hdr, rows_pl, [22,12,12,12,12,12,14],
 '棉朵BloomBaby · 损益与现金流预测（2026-2030，USD）',
 notes=['口径：FCF=净利+折旧-ΔWC-资本开支（MD-01）；折旧$194,000/年（MD-03）；营运资金=收入×20%（MD-02）；税率20%（MD-04）。'], freeze=4)

ws = wb.create_sheet('折现与回报')
hdr = ['项目','Y0','Y1','Y2','Y3','Y4','Y5','合计/指标']
cf_all = [-INVEST] + [r['fcf'] for r in BASE_ROWS]
pv_all = [-INVEST] + [r['fcf']/(1+WACC)**(i+1) for i, r in enumerate(BASE_ROWS)]
data = [
 ['现金流FCF（USD）',*cf_all,r2(sum(cf_all))],
 ['折现系数（12%）',1.0000,*[round(1/(1+WACC)**i,4) for i in range(1,6)],'—'],
 ['现值PV（USD）',*[r2(x) for x in pv_all],r2(NPV)],
]
style_sheet(ws, hdr, data, [18,14,12,12,12,12,12,16],
 '棉朵BloomBaby · 折现与回报指标（WACC=12%，年金末折现）',
 notes=[f'NPV={r2(NPV):,}；IRR={r2p(IRR*100)}%；静态回收期={r2p(PB)}年；判定：NPV>0且IRR≥12%且回收期≤4年→通过（MD-06）。'], freeze=4)

ws = wb.create_sheet('敏感性分析')
hdr = ['情景','假设变动','NPV@12% USD','IRR%','判定','说明']
data = [
 ['基准情形','—',r2(NPV),r2p(IRR*100),'通过','NPV>0/IRR≥12%/回收期≤4年'],
 ['收入-20%','营收各年×0.8',r2(SCEN['收入-20%']['npv']),r2p(SCEN['收入-20%']['irr']*100),'通过','IRR=13.50%≥10%且NPV=+82,917>-100K，满足压力门槛'],
 ['收入+20%','营收各年×1.2',r2(SCEN['收入+20%']['npv']),r2p(SCEN['收入+20%']['irr']*100),'通过','上行情景'],
 ['COGS+3pp','营业成本率49%→52%',r2(SCEN['COGS+3pp']['npv']),r2p(SCEN['COGS+3pp']['irr']*100),'不通过','IRR=10.71%<12%，敏感性风险点'],
 ['WACC+2pp','折现率12%→14%',r2(SCEN['WACC+2pp(14%)']['npv']),'—','通过','NPV仍>0'],
]
style_sheet(ws, hdr, data, [14,18,14,10,10,44],
 '棉朵BloomBaby · 敏感性分析（MD-07三情景+基准）',
 notes=['口径：收入±20%作用于Y1-Y5全部营收（期初营运资金WC_0=$480,000按MD-02固定不随情景调整）；COGS+3pp仅改营业成本率；WACC+2pp仅改折现率；判定按MD-06门槛。'], freeze=4)

ws = wb.create_sheet('假设与口径')
notes = [
 '1. 项目：泰国海外仓与市场进入项目（FY2026申报CAP-2026-001），投资期Y0=2025Q4-2026Q1，运营期Y1-Y5=2026-2030。',
 f'2. 投资总额${INVEST_TOT:,}：资本化$970,000（装修620K+IT350K）、费用化$400,000（营销220K+团队180K）、期初营运资金$480,000（=Y1收入×20%）。',
 '3. 收入预测：Y1 $2.4M→Y5 $9.8M，5年累计$30,800,000；爬坡假设参照附件04历史项目（欧洲/墨西哥实际均高于预测5-10%），本模型取保守口径。',
 '4. 费用率：COGS 49%、履约10%、广告11%、本地运营7%、管理分摊4%（合计期间费用32%）；折旧$194,000/年（970K/5年直线无残值）；税率20%。',
 f'5. 基准结果：NPV=${r2(NPV):,}（@WACC 12%）、IRR={r2p(IRR*100)}%、静态回收期={r2p(PB)}年；Y1-Y5 FCF分别为'+ '/'.join(f'${r["fcf"]/1000:.0f}K' for r in BASE_ROWS)+f'，合计${sum(r["fcf"] for r in BASE_ROWS)/1000:.0f}K。',
 '6. 敏感性：收入-20%情景NPV≈+$83K/IRR 13.50%（通过压力门槛；期初营运资金WC_0=$480,000按MD-02固定）；COGS+3pp情景NPV-$72K/IRR 10.71%（不通过）——营业成本率是关键敏感变量，申报时须附采购锁价与关税口径说明。',
 '7. 与FY2026申报测算口径差异：申报测算NPV+$420K/IRR 18.2%/回收3.8年，本模型NPV+$424K/IRR 19.09%/回收3.63年，差异来自折旧与营运资金分项口径细化，方向一致。',
 '8. 金额均为USD；折现率=WACC 12%年金末折现；预测数据未经审计。',
]
for i,n in enumerate(notes,1):
    ws.cell(i,1,n).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '泰国海外仓与市场进入项目资本模型.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, project='CAP-2026-001 泰国海外仓与市场进入项目', invest=INVEST_TOT,
    wacc=WACC, tax=0.20, dep_year=DEP_Y, wc_r=WC_R, cogs_r=COGS_R,
    rev=REV, npv=NPV, irr=IRR, payback=PB,
    base_rows=[{k:(round(v,2) if isinstance(v,float) else v) for k,v in r.items() if k!='opex'} | {'opex':{k:round(v) for k,v in r['opex'].items()}} for r in BASE_ROWS],
    scenarios={k:{'npv':v['npv'],'irr':v['irr']} for k,v in SCEN.items()},
    invest_items=[list(i) for i in INVEST_ITEMS]),
    open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

print('NPV',round(NPV),'IRR',round(IRR*100,2),'PB',round(PB,2))
for r in BASE_ROWS: print(r['year'], 'rev',r['rev'],'gp',round(r['gp']),'ebitda',round(r['ebitda']),'ni',round(r['ni']),'fcf',round(r['fcf']),'dwc',round(r['dwc']))
for k,v in SCEN.items(): print(k,'NPV',round(v['npv']),'IRR',round(v['irr']*100,2))
