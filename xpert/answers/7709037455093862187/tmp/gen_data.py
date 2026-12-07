#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037455093862187 定义客户阶段目标（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby客户运营中心，2026年度客户阶段KPI体系定义。
# 基线：2025年度阶段池（年初在册36,000=复购28,000+忠诚4,000+流失存量4,000），
# 年内新客21,000、成交48,000、流失9,000；规则 GOAL-01~10 全部内联。
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

# ============ 1. 2025 阶段池基线（附件01数据源） ============
# 年初在册 36,000 = 复购池28,000 + 忠诚池4,000 + 流失存量池4,000
POOL0 = {'复购池': 28000, '忠诚池': 4000, '流失存量池': 4000}
BASE0 = sum(POOL0.values())                                # 36,000
# 年内流转：成交留存 / 流失(召回池内为未召回)
FLOW = {
    '复购池':     {'retained': 22800, 'lost': 5200},
    '忠诚池':     {'retained': 3600,  'lost': 400},
    '流失存量池': {'retained': 600,   'lost': 3400},   # retained=召回成交
}
OLD_RETAINED = sum(v['retained'] for v in FLOW.values())   # 27,000
LOST_YEAR = sum(v['lost'] for v in FLOW.values())          # 9,000
LOST_NEW = FLOW['复购池']['lost'] + FLOW['忠诚池']['lost']  # 5,600 年内新流失
LOST_STOCK_LEFT = FLOW['流失存量池']['lost']               # 3,400 存量未召回
assert OLD_RETAINED + LOST_YEAR == BASE0
POOL_LOST_END = LOST_NEW + LOST_STOCK_LEFT                 # 9,000 年末流失池
LOYAL_KEPT = FLOW['忠诚池']['retained']                    # 3,600 忠诚保有
LOYAL_NEW = 2400                                           # 年内新晋升忠诚（复购池中GMV≥$500）
POOL_LOYAL_END = LOYAL_KEPT + LOYAL_NEW                    # 6,000 年末忠诚池

# 新客：季度分布 + 90天cohort
NEW_Q = {'Q1': 4000, 'Q2': 4500, 'Q3': 6500, 'Q4': 6000}
NEW_CUST = sum(NEW_Q.values())                             # 21,000
COHORT_90 = NEW_Q['Q1'] + NEW_Q['Q2'] + NEW_Q['Q3']        # 15,000（1-9月首单，90天暴露完整）
NEW_REP90 = 4050                                           # 90天内复购
CONV90 = NEW_REP90 / COHORT_90                             # 27.0%

CUST_TOTAL = NEW_CUST + OLD_RETAINED                       # 48,000 成交客户
REP2_CUST = 24000                                          # 年内订单≥2客户（新客复购4,050+老客19,950）
REP2_OLD = REP2_CUST - NEW_REP90                           # 19,950
GMV_K = 9600.0                                             # 成交GMV $9,600K
LOYAL_GMV_K = 3072.0                                       # 忠诚GMV → 32.0%
GMV_LOYAL_PCT = LOYAL_GMV_K / GMV_K

RETENTION = OLD_RETAINED / BASE0                           # 75.0%
LOST_RATE = LOST_YEAR / BASE0                              # 25.0%
LOYAL_KEEP = LOYAL_KEPT / POOL0['忠诚池']                  # 90.0%
WINBACK = FLOW['流失存量池']['retained'] / POOL0['流失存量池']  # 15.0%
REP2_PCT = REP2_CUST / CUST_TOTAL                          # 50.0%

# ============ 2. 2025 经营与预算（附件02数据源） ============
BUDGET25_K = 2000.0                                        # CRM总预算
BUDGET25_SPLIT = {'获客投放': 1050.0, '复购培育': 700.0, '流失挽回': 250.0}
assert sum(BUDGET25_SPLIT.values()) == BUDGET25_K
CAC25 = BUDGET25_SPLIT['获客投放'] * 1000 / NEW_CUST       # $50.0
CRM_GMV_K = 6400.0                                         # 触达贡献GMV
ROI25 = CRM_GMV_K / BUDGET25_K                             # 3.20
NEW_BY_CH = {'Amazon US': 6300, '独立站': 4200, 'TikTok Shop': 3570,
             '天猫国际': 2940, 'Amazon DE': 1890, '京东国际': 1260, 'Mercado Libre': 840}
assert sum(NEW_BY_CH.values()) == NEW_CUST

# ============ 3. 2026 框架与管理层约束（附件04/05） ============
BUDGET26_K = 2400.0                                        # = 2000×1.20 上限
BUDGET_GROWTH_CAP = 0.20
assert abs(BUDGET26_K / BUDGET25_K - 1 - BUDGET_GROWTH_CAP) < 1e-9
BUDGET26_SPLIT = {'新客获取': 0.40, '复购转化': 0.25, '忠诚维护': 0.20, '流失挽回': 0.15}
BUDGET26_AMT = {k: round(BUDGET26_K * v, 1) for k, v in BUDGET26_SPLIT.items()}  # 960/600/480/360
QW = {'Q1': 0.20, 'Q2': 0.20, 'Q3': 0.25, 'Q4': 0.35}
GMV26_K = 12000.0                                          # GMV目标 +25.0%
NEW_GROWTH_REQ = 0.10
WINBACK_COST_CAP = 240.0                                   # 召回单客成本上限（GOAL-06）

# ============ 4. KPI 基线→双档目标（GOAL-08） ============
# (key, 名称, 口径, 2025基线, 类型)  类型: qty=量类 rate=率类 cost=成本类 roi=ROI
KPIS = [
    ('KPI-01', '新客成交客户数', '年内首次成交客户去重计数', NEW_CUST, 'qty'),
    ('KPI-02', '新客90天复购率', '90天内订单≥2 ÷ 1-9月首单新客', CONV90, 'rate'),
    ('KPI-03', '老客年度留存率', '年内成交老客 ÷ 年初在册', RETENTION, 'rate'),
    ('KPI-04', '复购客户占比', '年内订单≥2客户 ÷ 成交客户总数', REP2_PCT, 'rate'),
    ('KPI-05', '忠诚客户GMV占比', '忠诚客户年GMV ÷ 总成交GMV', GMV_LOYAL_PCT, 'rate'),
    ('KPI-06', '流失召回率', '年内召回成交 ÷ 年初流失池', WINBACK, 'rate'),
    ('KPI-07', '新客CAC', '获客花费 ÷ 新客数(USD/人)', CAC25, 'cost'),
    ('KPI-08', 'CRM预算ROI', '触达贡献GMV ÷ CRM预算', ROI25, 'roi'),
]

def targets(k, base):
    """GOAL-08 双档规则 → (保底, 挑战)"""
    if k == 'qty':
        return round(base * 1.10), round(base * 1.20)
    if k == 'rate':
        return round(base + 0.02, 4), round(base + 0.05, 4)
    if k == 'cost':
        return round(base * 0.90, 2), round(base * 0.80, 2)
    if k == 'roi':
        return round(base + 0.3, 2), round(base + 0.6, 2)
    raise ValueError(k)

TGT = {}
for kid, name, kaliber, base, ktype in KPIS:
    TGT[kid] = dict(name=name, kaliber=kaliber, base=base, ktype=ktype)
    TGT[kid]['floor'], TGT[kid]['stretch'] = targets(ktype, base)

NEW_F, NEW_S = TGT['KPI-01']['floor'], TGT['KPI-01']['stretch']       # 23,100 / 25,200
CAC_F, CAC_S = TGT['KPI-07']['floor'], TGT['KPI-07']['stretch']       # 45.0 / 40.0
ROI_F, ROI_S = TGT['KPI-08']['floor'], TGT['KPI-08']['stretch']       # 3.50 / 3.80

# 校核
CAC_IMP_F = BUDGET26_AMT['新客获取'] * 1000 / NEW_F                   # 41.56 ≤45.0
CAC_IMP_S = BUDGET26_AMT['新客获取'] * 1000 / NEW_S                   # 38.10 ≤40.0
WINBACK_F_N = int(round(TGT['KPI-06']['floor'] * POOL_LOST_END))      # 1,530
WINBACK_S_N = int(round(TGT['KPI-06']['stretch'] * POOL_LOST_END))    # 1,800
WINBACK_COST = BUDGET26_AMT['流失挽回'] * 1000 / WINBACK_F_N          # 235.29 ≤240
CRM_GMV_F = BUDGET26_K * ROI_F                                        # 8,400K
CRM_GMV_S = BUDGET26_K * ROI_S                                        # 9,120K
CRM_GMV_SHARE_F = CRM_GMV_F / GMV26_K                                 # 70.0%
CRM_GMV_SHARE_S = CRM_GMV_S / GMV26_K                                 # 76.0%
CRM_GMV_SHARE25 = CRM_GMV_K / GMV_K                                   # 66.7%
LOYAL_GMV_F = GMV26_K * TGT['KPI-05']['floor']                        # 4,080K
LOYAL_GMV_S = GMV26_K * TGT['KPI-05']['stretch']                      # 4,320K

# 季度里程碑（整数闭合校验）
def qsplit(total):
    parts = {q: round(total * w) for q, w in QW.items()}
    assert sum(parts.values()) == round(total), (total, parts)
    return parts

NEW_Q_F = qsplit(NEW_F)          # 4,620/4,620/5,775/8,085
NEW_Q_S = qsplit(NEW_S)          # 5,040/5,040/6,300/8,820
GMV_Q = qsplit(GMV26_K)          # 2,400/2,400/3,000/4,200
BUD_Q = qsplit(BUDGET26_K)       # 480/480/600/840

def pc(x, d=1):
    return round(x * 100, d)

print('== 2025 基线 ==')
print('新客', NEW_CUST, '| cohort', COHORT_90, '复购', NEW_REP90, '=', pc(CONV90), '%')
print('留存', OLD_RETAINED, '/', BASE0, '=', pc(RETENTION), '% | 流失', LOST_YEAR, '=', pc(LOST_RATE), '%')
print('保有', LOYAL_KEPT, '/', POOL0['忠诚池'], '=', pc(LOYAL_KEEP), '% | 召回', pc(WINBACK), '%')
print('复购占比', REP2_CUST, '/', CUST_TOTAL, '=', pc(REP2_PCT), '% | 忠诚GMV', pc(GMV_LOYAL_PCT), '%')
print('CAC $%.2f | ROI %.2f | 年末流失池 %d | 年末忠诚池 %d' % (CAC25, ROI25, POOL_LOST_END, POOL_LOYAL_END))
print('== 2026 目标 ==')
print('新客 F/S', NEW_F, NEW_S, '| CAC隐含 F/S $%.2f/$%.2f' % (CAC_IMP_F, CAC_IMP_S))
print('召回 F/S', WINBACK_F_N, WINBACK_S_N, '| 召回成本 $%.2f' % WINBACK_COST)
print('贡献GMV F/S $%.0fK/$%.0fK 占比 %.1f%%/%.1f%%' % (CRM_GMV_F, CRM_GMV_S, pc(CRM_GMV_SHARE_F), pc(CRM_GMV_SHARE_S)))
print('季度:', NEW_Q_F, NEW_Q_S, GMV_Q, BUD_Q)

# ============ 5. 附件01 2025年度客户阶段基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '阶段池总览'
write_title(ws, '棉朵BloomBaby · 附件01 2025年度客户阶段基线 · 阶段池总览（口径见备注）', 6)
ws.append([])
hdr = ['项目', '客户数', '构成/口径', '占年初在册比(%)', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rows = [
 ['年初在册客户（2025-01-01）', BASE0, '复购池28,000+忠诚池4,000+流失存量池4,000', 100.0, '2024年底前有成交记录的全部客户'],
 ['- 复购池', POOL0['复购池'], '年初存量：累计订单≥2且近90天有成交', pc(POOL0['复购池'] / BASE0), '年内成交留存22,800、流失5,200'],
 ['- 忠诚池', POOL0['忠诚池'], '年初存量：年GMV≥$500且年订单≥3', pc(POOL0['忠诚池'] / BASE0), '年内保有成交3,600、流失400'],
 ['- 流失存量池', POOL0['流失存量池'], '年初存量：最近成交>90天未复购', pc(POOL0['流失存量池'] / BASE0), '年内召回成交600、未召回3,400'],
 ['年内新客', NEW_CUST, '2025年内首次成交客户（去重）', '—', '季度分布见「新客cohort」表'],
 ['年内成交老客', OLD_RETAINED, '复购池留存22,800+忠诚保有3,600+流失召回600', pc(RETENTION), '老客年度留存率=27,000/36,000=75.0%'],
 ['年内流失客户', LOST_YEAR, '年初在册年内0成交=36,000-27,000', pc(LOST_RATE), '含新流失5,600+存量未召回3,400'],
 ['年内成交客户合计', CUST_TOTAL, '新客21,000+老客成交27,000', '—', '成交口径，去重'],
 ['年末流失池', POOL_LOST_END, '年内新流失5,600+存量未召回3,400', '—', '2026年召回目标分母'],
 ['年末忠诚池', POOL_LOYAL_END, '保有3,600+年内新晋升2,400', '—', '新晋升=复购池成交者中达GMV≥$500门槛（晋升率2,400/22,800=10.5%）'],
]
for r in rows:
    ws.append(r)
autowidth(ws, [26, 10, 46, 16, 52]); wrap_all(ws, ws.max_row - len(rows) + 1)

ws2 = wb.create_sheet('新客cohort')
write_title(ws2, '棉朵BloomBaby · 附件01 · 2025年新客季度分布与90天复购cohort', 5)
ws2.append([])
hdr2 = ['季度', '新客数', '90天暴露完整性', '90天内复购人数', '90天复购率(%)']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
coh_rows = [
 ['Q1（1-3月首单）', NEW_Q['Q1'], '完整（≥90天）', None, None],
 ['Q2（4-6月首单）', NEW_Q['Q2'], '完整（≥90天）', None, None],
 ['Q3（7-9月首单）', NEW_Q['Q3'], '完整（9-30首单至12-31暴露≥92天）', None, None],
 ['Q4（10-12月首单）', NEW_Q['Q4'], '不完整（12月首单暴露<90天）', '不计入', '不计入'],
 ['1-9月cohort合计', COHORT_90, '90天复购率分母', NEW_REP90, pc(CONV90)],
 ['全年合计', NEW_CUST, '—', '—', '—'],
]
for r in coh_rows:
    ws2.append(r)
autowidth(ws2, [20, 10, 40, 16, 14]); wrap_all(ws2, ws2.max_row - len(coh_rows) + 1)
ws2.append([])
ws2.append(['口径', '新客90天复购率=90天内累计订单≥2的新客数 ÷ 1-9月首单新客15,000；Q4首单6,000人因90天暴露期不完整不计入分母（GOAL-02）'])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)

ws3 = wb.create_sheet('阶段迁移')
write_title(ws3, '棉朵BloomBaby · 附件01 · 2025年阶段池迁移矩阵（年初池→年内去向）', 5)
ws3.append([])
hdr3 = ['年初池', '年初数', '年内成交留存', '年内流失/未召回', '去向说明']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
mig = [
 ['复购池', POOL0['复购池'], FLOW['复购池']['retained'], FLOW['复购池']['lost'],
  '留存率22,800/28,000=81.4%；留存者中2,400人年GMV≥$500晋升忠诚（晋升率10.5%）'],
 ['忠诚池', POOL0['忠诚池'], FLOW['忠诚池']['retained'], FLOW['忠诚池']['lost'],
  '保有率3,600/4,000=90.0%（KPI辅助基线）；400人全年0成交入流失池'],
 ['流失存量池', POOL0['流失存量池'], FLOW['流失存量池']['retained'], FLOW['流失存量池']['lost'],
  '召回率600/4,000=15.0%（KPI-06基线）；未召回3,400留池'],
 ['合计', BASE0, OLD_RETAINED, LOST_YEAR,
  '留存27,000/36,000=75.0%（KPI-03基线）；流失率25.0%；年末流失池=5,600+3,400=9,000'],
]
for r in mig:
    ws3.append(r)
autowidth(ws3, [14, 10, 14, 16, 70]); wrap_all(ws3, ws3.max_row - len(mig) + 1)

ws4 = wb.create_sheet('GMV与分层')
write_title(ws4, '棉朵BloomBaby · 附件01 · 2025年成交分层与复购结构', 4)
ws4.append([])
hdr4 = ['指标', '数值', '口径', '备注']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
g_rows = [
 ['成交GMV（USD）', '$9,600.0K', '2025年全部成交订单金额合计', 'USD口径'],
 ['成交客户数', CUST_TOTAL, '年内≥1单成交客户去重', '新客21,000+老客27,000'],
 ['年内订单≥2客户数', REP2_CUST, '新客复购4,050+老客复购19,950', '复购客户占比=24,000/48,000=50.0%（KPI-04基线）'],
 ['忠诚客户数（年末口径）', POOL_LOYAL_END, '年GMV≥$500且年订单≥3', '保有3,600+新晋升2,400'],
 ['忠诚客户GMV', '$3,072.0K', '忠诚客户年内GMV合计', '忠诚GMV占比=3,072/9,600=32.0%（KPI-05基线）'],
 ['人均成交GMV', '$200.0', '9,600,000/48,000', '客单口径参考'],
]
for r in g_rows:
    ws4.append(r)
autowidth(ws4, [24, 12, 44, 60]); wrap_all(ws4, ws4.max_row - len(g_rows) + 1)
wb.save(os.path.join(ATT, '附件01_2025年度客户阶段基线.xlsx')); print('att01 done')

# ============ 6. 附件02 2025年度经营与预算执行 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算执行'
write_title(ws, '棉朵BloomBaby · 附件02 2025年度经营与预算执行 · CRM预算执行', 5)
ws.append([])
hdr = ['预算方向', '执行额($K)', '占比(%)', '主要投放内容', '联动产出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
b_rows = [
 ['获客投放', BUDGET25_SPLIT['获客投放'], pc(BUDGET25_SPLIT['获客投放'] / BUDGET25_K),
  '站外广告+渠道拉新+新客首单权益', '新客21,000人 → CAC=1,050,000/21,000=$50.0（KPI-07基线）'],
 ['复购培育', BUDGET25_SPLIT['复购培育'], pc(BUDGET25_SPLIT['复购培育'] / BUDGET25_K),
  '复购券/会员权益/触达内容/社群', '90天复购4,050人；复购客户24,000人'],
 ['流失挽回', BUDGET25_SPLIT['流失挽回'], pc(BUDGET25_SPLIT['流失挽回'] / BUDGET25_K),
  '召回短信/邮件/大额券', '召回成交600人；单客召回成本=250,000/600=$416.7'],
 ['合计', BUDGET25_K, 100.0, 'CRM年度预算', '触达贡献GMV $6,400K → ROI=6,400/2,000=3.20（KPI-08基线）'],
]
for r in b_rows:
    ws.append(r)
autowidth(ws, [14, 12, 10, 44, 62]); wrap_all(ws, ws.max_row - len(b_rows) + 1)

ws2 = wb.create_sheet('GMV与ROI')
write_title(ws2, '棉朵BloomBaby · 附件02 · 2025年GMV构成与效率指标', 4)
ws2.append([])
hdr2 = ['指标', '数值', '口径', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
r_rows = [
 ['成交GMV', '$9,600.0K', '全部成交订单金额', '见附件01 GMV与分层'],
 ['CRM触达贡献GMV', '$6,400.0K', '经CRM触达链路成交的GMV（多触点归因）', 'ROI分子'],
 ['CRM预算ROI', '3.20', '6,400/2,000', 'KPI-08基线'],
 ['新客CAC', '$50.0', '获客投放1,050,000/新客21,000', 'KPI-07基线'],
 ['获客预算占GMV比', '10.9%', '1,050/9,600', '辅助指标'],
 ['忠诚客户GMV', '$3,072.0K', '忠诚客户年GMV', '占比32.0%（KPI-05基线）'],
]
for r in r_rows:
    ws2.append(r)
autowidth(ws2, [20, 12, 52, 30]); wrap_all(ws2, ws2.max_row - len(r_rows) + 1)

ws3 = wb.create_sheet('获客渠道')
write_title(ws3, '棉朵BloomBaby · 附件02 · 2025年新客获客渠道分布', 3)
ws3.append([])
hdr3 = ['获客渠道', '新客数', '占新客比(%)']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for ch, n in NEW_BY_CH.items():
    ws3.append([ch, n, pc(n / NEW_CUST)])
ws3.append(['合计', NEW_CUST, 100.0])
autowidth(ws3, [18, 10, 14]); wrap_all(ws3, ws3.max_row - len(NEW_BY_CH) - 1 + 1)
wb.save(os.path.join(ATT, '附件02_2025年度经营与预算执行.xlsx')); print('att02 done')

# ============ 7. 附件03 KPI口径与目标设定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '目标规则GOAL'
write_title(ws, '棉朵BloomBaby · 附件03 KPI口径与目标设定规则（GOAL-01~10，2026年度版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '处置/输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['GOAL-01', '阶段池定义', '年初在册客户=复购池（累计订单≥2且近90天有成交）+忠诚池（年GMV≥$500且年订单≥3）+流失存量池（最近成交>90天未复购）；年内新客=年内首次成交客户；成交客户=年内≥1单去重客户', '阶段池为全部留存/流失/召回指标的分母来源'],
 ['GOAL-02', '新客指标口径', 'KPI-01新客成交客户数=年内首次成交去重计数；KPI-02新客90天复购率=首单后90天内累计订单≥2的新客数÷1-9月首单新客（Q4首单因暴露期<90天不计入分母）', '分母=1-9月cohort 15,000'],
 ['GOAL-03', '留存流失口径', 'KPI-03老客年度留存率=年内≥1单成交的年初在册客户÷年初在册36,000；年度流失率=1-留存率=年内0成交÷年初在册', '分母=年初在册36,000'],
 ['GOAL-04', '忠诚口径', '忠诚客户=年GMV≥$500且年订单≥3；忠诚保有率=年初忠诚池年内仍成交数÷年初忠诚池；KPI-05忠诚GMV占比=忠诚客户年GMV÷总成交GMV', '年末忠诚池=保有+年内新晋升'],
 ['GOAL-05', '流失召回口径', 'KPI-06流失召回率=流失池客户年内≥1单成交数÷期初流失池；2025基线分母=年初流失存量池4,000；2026目标分母=年末流失池9,000（年内新流失5,600+存量未召回3,400）', '分母随年度切换，手册须明示'],
 ['GOAL-06', '成本口径', 'KPI-07新客CAC=获客投放花费÷新客成交数（USD/人）；召回单客成本=流失挽回预算÷召回成交人数，上限$240/人', '召回成本超上限须调预算或目标'],
 ['GOAL-07', 'ROI口径', 'KPI-08 CRM预算ROI=CRM触达贡献GMV（多触点归因）÷CRM年度预算', '触达贡献GMV由BI归因报表提供'],
 ['GOAL-08', '双档目标规则', '目标=保底/挑战双档：量类指标 保底=基线×1.10、挑战=基线×1.20；率类指标 保底=基线+2.0pp、挑战=基线+5.0pp；成本类指标 保底=基线×0.90、挑战=基线×0.80；ROI 保底=基线+0.3、挑战=基线+0.6；率类封顶：留存/占比类≤85%、转化/召回率类≤40%、GMV占比类不设上限', '8项KPI逐项套用'],
 ['GOAL-09', '季度分解规则', '季度权重=Q1 20%/Q2 20%/Q3 25%/Q4 35%（对应年货节+38节/618/暑期+99划算节/双11+黑五+圣诞节点权重）；分解对象=新客成交数、成交GMV、CRM预算投放三项量类指标；率类与成本类指标不设季度绝对量，按季度考核达标率', '季度合计须=年度目标'],
 ['GOAL-10', '考核判定', '考核周期=季度考核+年度总评；达标判定=季度保底完成率≥100%为达标；年度总评=8项KPI保底全达标为「达标」、≥6项挑战达成为「超额」；数据源=CRM系统+BI看板；责任=客户运营中心总监，分指标责任见指标字典', '输出考核口径字典'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 16, 100, 40]); wrap_all(ws, ws.max_row - len(rules) + 1)

ws2 = wb.create_sheet('KPI指标字典')
write_title(ws2, '棉朵BloomBaby · 附件03 · KPI指标字典（8项，2026年度版）', 6)
ws2.append([])
hdr2 = ['KPI编号', '指标名称', '分子', '分母', '类型', '数据口径备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
dict_rows = [
 ['KPI-01', '新客成交客户数', '年内首次成交客户去重计数', '—（绝对量）', '量类', 'CRM订单库，首单日期判定'],
 ['KPI-02', '新客90天复购率', '首单后90天内累计订单≥2的新客数', '1-9月首单新客15,000', '率类', 'Q4首单不入分母（GOAL-02）'],
 ['KPI-03', '老客年度留存率', '年内≥1单成交的年初在册客户', '年初在册36,000', '率类', 'GOAL-03'],
 ['KPI-04', '复购客户占比', '年内累计订单≥2客户数', '年内成交客户48,000', '率类', '含新客复购与老客复购'],
 ['KPI-05', '忠诚客户GMV占比', '忠诚客户年GMV合计', '总成交GMV', '率类', '忠诚口径GOAL-04'],
 ['KPI-06', '流失召回率', '流失池客户年内≥1单成交数', '期初流失池（2025=4,000；2026=9,000）', '率类', '分母年度切换（GOAL-05）'],
 ['KPI-07', '新客CAC', '获客投放花费（USD）', '新客成交客户数', '成本类', 'USD口径'],
 ['KPI-08', 'CRM预算ROI', 'CRM触达贡献GMV', 'CRM年度预算', 'ROI', 'BI多触点归因'],
]
for r in dict_rows:
    ws2.append(r)
autowidth(ws2, [10, 18, 42, 34, 8, 44]); wrap_all(ws2, ws2.max_row - len(dict_rows) + 1)
wb.save(os.path.join(ATT, '附件03_KPI口径与目标设定规则.xlsx')); print('att03 done')

# ============ 8. 附件04 2026年度业务日历与预算框架 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算框架'
write_title(ws, '棉朵BloomBaby · 附件04 2026年度业务日历与预算框架 · 预算总额与配比', 5)
ws.append([])
hdr = ['预算方向', '配比(%)', '金额($K)', '对应KPI', '方向说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
bd = [
 ['新客获取', 40, BUDGET26_AMT['新客获取'], 'KPI-01/KPI-07', '站外投放+渠道拉新+首单权益；CAC联动校核'],
 ['复购转化', 25, BUDGET26_AMT['复购转化'], 'KPI-02/KPI-04', '复购券/培育内容/会员权益/社群运营'],
 ['忠诚维护', 20, BUDGET26_AMT['忠诚维护'], 'KPI-05', '忠诚专属权益/升级礼/高客单品类主推'],
 ['流失挽回', 15, BUDGET26_AMT['流失挽回'], 'KPI-03/KPI-06', '召回触达+唤醒券；召回成本上限$240/人（GOAL-06）'],
 ['合计', 100, BUDGET26_K, 'KPI-08', '总额$2,400K=2025年$2,000K×(1+20%)，恰达管理层增幅上限'],
]
for r in bd:
    ws.append(r)
autowidth(ws, [14, 10, 12, 16, 70]); wrap_all(ws, ws.max_row - len(bd) + 1)

ws2 = wb.create_sheet('业务日历与权重')
write_title(ws2, '棉朵BloomBaby · 附件04 · 2026年业务日历与季度权重', 5)
ws2.append([])
hdr2 = ['季度', '大促与业务节点', '季度权重(%)', '权重依据', '考核节奏']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
cal = [
 ['Q1', '年货节（1-2月）+38女神节（3月）', 20, '年货节为母婴囤货季，38节中等体量', '季度考核：保底完成率'],
 ['Q2', '618年中大促（6月）', 20, '618为上半年最大促，权重与Q1持平', '季度考核：保底完成率'],
 ['Q3', '暑期档+99划算节（9月）', 25, '母婴开学季+划算节抬升', '季度考核：保底完成率'],
 ['Q4', '双11（11月）+黑五（11月末）+圣诞（12月）', 35, '全年最大成交季，权重最高', '季度考核：保底完成率'],
 ['全年', '—', 100, '权重用于新客数/GMV/预算三项量类指标分解（GOAL-09）', '年度总评：保底达标/挑战超额'],
]
for r in cal:
    ws2.append(r)
autowidth(ws2, [8, 44, 14, 52, 24]); wrap_all(ws2, ws2.max_row - len(cal) + 1)
wb.save(os.path.join(ATT, '附件04_2026年度业务日历与预算框架.xlsx')); print('att04 done')

# ============ 9. 附件05 管理层经营目标与考核要求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '经营目标与约束'
write_title(ws, '棉朵BloomBaby · 附件05 管理层经营目标与考核要求（2026年度，管理层下达）', 4)
ws.append([])
hdr = ['条目', '目标/约束', '数值口径', '对KPI手册的要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
mgmt = [
 ['成交GMV目标', '2026年成交GMV $12,000K', '较2025年$9,600K增长+25.0%', 'KPI体系须支撑GMV目标，忠诚GMV占比与ROI目标须换算绝对额校核'],
 ['新客增长要求', '新客成交客户数同比增长≥10%', '较2025年21,000人', 'KPI-01保底目标须≥23,100'],
 ['CRM预算增幅上限', '2026年CRM预算增幅≤20%', '较2025年$2,000K，即上限$2,400K', '预算申请额不得超上限；目标值须在预算约束下可达（CAC/召回成本校核）'],
 ['双档目标要求', '全部KPI设保底/挑战双档', '保底=考核达标线；挑战=超额认定线', '按GOAL-08规则设定并做封顶复核'],
 ['考核周期', '季度考核+年度总评', '季度保底完成率≥100%为达标', '量类指标按GOAL-09季度权重给出季度里程碑'],
 ['达标判定', '年度总评规则', '8项KPI保底全达标=「达标」；≥6项挑战达成=「超额」', '手册须附考核口径字典与责任角色'],
]
for r in mgmt:
    ws.append(r)
autowidth(ws, [18, 30, 42, 64]); wrap_all(ws, ws.max_row - len(mgmt) + 1)

ws2 = wb.create_sheet('责任矩阵')
write_title(ws2, '棉朵BloomBaby · 附件05 · KPI考核责任矩阵', 3)
ws2.append([])
hdr2 = ['角色', '职责范围', '对应KPI']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
 ['客户运营中心总监', 'KPI体系审批、季度考核主持、年度总评', '全部8项KPI'],
 ['获客与投放组', '渠道投放、CAC控制、新客规模', 'KPI-01/KPI-07'],
 ['生命周期运营组', '新客培育、复购转化、留存提升', 'KPI-02/KPI-03/KPI-04'],
 ['会员与忠诚运营组', '忠诚权益、升级计划、高价值客户维护', 'KPI-05'],
 ['唤醒与召回组', '流失预警、召回触达、召回成本控制', 'KPI-06'],
 ['数据分析组（BI）', '口径维护、归因报表、考核数据出具', 'KPI-08与全部数据源'],
]:
    ws2.append(r)
autowidth(ws2, [20, 56, 30]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_管理层经营目标与考核要求.xlsx')); print('att05 done')

# ============ 10. deliverable《2026年度客户阶段KPI目标手册.xlsx》 ============
def fmt_base(ktype, v):
    if ktype == 'rate':
        return f'{v*100:.1f}%'
    if ktype == 'cost':
        return f'${v:.1f}'
    if ktype == 'roi':
        return f'{v:.2f}'
    return f'{v:,}'

def fmt_tgt(kid, ktype, v):
    if ktype == 'rate':
        return f'{v*100:.1f}%'
    if ktype == 'cost':
        return f'≤${v:.1f}'
    if ktype == 'roi':
        return f'≥{v:.2f}'
    return f'{v:,}'

EXTRA_ABS = {
    'KPI-01': '保底+10.0%/挑战+20.0%',
    'KPI-02': '保底+2.0pp/挑战+5.0pp',
    'KPI-03': '保底+2.0pp/挑战+5.0pp',
    'KPI-04': '保底+2.0pp/挑战+5.0pp',
    'KPI-05': f'保底≥${LOYAL_GMV_F:,.0f}K/挑战≥${LOYAL_GMV_S:,.0f}K（按GMV $12,000K）',
    'KPI-06': f'保底召回≥{WINBACK_F_N:,}人/挑战≥{WINBACK_S_N:,}人（分母9,000）',
    'KPI-07': f'隐含校核$41.6/$38.1（获客预算$960K÷新客目标）',
    'KPI-08': f'保底贡献≥${CRM_GMV_F:,.0f}K(70.0%)/挑战≥${CRM_GMV_S:,.0f}K(76.0%)',
}
PERIOD = {'KPI-01': '季度+年度', 'KPI-02': '季度+年度', 'KPI-03': '季度+年度',
          'KPI-04': '季度+年度', 'KPI-05': '季度+年度', 'KPI-06': '季度+年度',
          'KPI-07': '季度+年度', 'KPI-08': '季度+年度'}
ROLE = {'KPI-01': '获客与投放组', 'KPI-02': '生命周期运营组', 'KPI-03': '生命周期运营组',
        'KPI-04': '生命周期运营组', 'KPI-05': '会员与忠诚运营组', 'KPI-06': '唤醒与召回组',
        'KPI-07': '获客与投放组', 'KPI-08': '数据分析组（BI）'}

wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'KPI目标总表'
write_title(ws, '棉朵BloomBaby · 2026年度客户阶段KPI目标手册 · KPI目标总表（GOAL-08双档）', 8)
ws.append([])
hdr = ['KPI编号', '指标名称', '口径（分子/分母）', '2025基线', '2026保底', '2026挑战', '对应绝对量/校核', '责任角色']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for kid, name, kaliber, base, ktype in KPIS:
    t = TGT[kid]
    ws.append([kid, name, kaliber, fmt_base(ktype, base),
               fmt_tgt(kid, ktype, t['floor']), fmt_tgt(kid, ktype, t['stretch']),
               EXTRA_ABS[kid], ROLE[kid]])
autowidth(ws, [10, 18, 42, 12, 12, 12, 56, 18]); wrap_all(ws, ws.max_row - len(KPIS) + 1)

ws2 = wb.create_sheet('目标计算底稿')
write_title(ws2, '棉朵BloomBaby · 目标手册 · 目标计算底稿（公式→代入→结果，可审计）', 4)
ws2.append([])
hdr2 = ['KPI编号', '计算项', '公式与数字代入', '结果']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
calc = [
 ['KPI-01', '2025基线', '年内首单去重=4,000+4,500+6,500+6,000', f'{NEW_CUST:,}'],
 ['KPI-01', '保底/挑战', f'量类×1.10/×1.20：21,000×1.10 / 21,000×1.20', f'{NEW_F:,} / {NEW_S:,}'],
 ['KPI-02', '2025基线', '90天内订单≥2新客4,050 ÷ 1-9月首单15,000', '27.0%'],
 ['KPI-02', '保底/挑战', '率类+2.0pp/+5.0pp：27.0%+2.0 / 27.0%+5.0', '29.0% / 32.0%'],
 ['KPI-03', '2025基线', '年内成交老客27,000（22,800+3,600+600）÷ 年初在册36,000', '75.0%'],
 ['KPI-03', '保底/挑战', '75.0%+2.0 / +5.0（≤85%封顶复核不触顶）', '77.0% / 80.0%'],
 ['KPI-04', '2025基线', '年内订单≥2客户24,000（新客4,050+老客19,950）÷ 成交48,000', '50.0%'],
 ['KPI-04', '保底/挑战', '50.0%+2.0 / +5.0', '52.0% / 55.0%'],
 ['KPI-05', '2025基线', '忠诚GMV $3,072K ÷ 总GMV $9,600K', '32.0%'],
 ['KPI-05', '保底/挑战', f'32.0%+2.0 / +5.0；绝对额×GMV目标$12,000K', f'34.0%≥${LOYAL_GMV_F:,.0f}K / 36.0%≥${LOYAL_GMV_S:,.0f}K'],
 ['KPI-06', '2025基线', '召回成交600 ÷ 年初流失池4,000', '15.0%'],
 ['KPI-06', '保底/挑战', f'15.0%+2.0 / +5.0；2026分母=年末流失池9,000', f'17.0%→{WINBACK_F_N:,}人 / 20.0%→{WINBACK_S_N:,}人'],
 ['KPI-07', '2025基线', '获客投放$1,050K ÷ 新客21,000', '$50.0'],
 ['KPI-07', '保底/挑战', '成本类×0.90/×0.80：50.0×0.90 / ×0.80', '≤$45.0 / ≤$40.0'],
 ['KPI-08', '2025基线', '触达贡献GMV $6,400K ÷ 预算 $2,000K', '3.20'],
 ['KPI-08', '保底/挑战', f'ROI+0.3/+0.6：3.20+0.3 / +0.6', f'≥3.50→贡献≥${CRM_GMV_F:,.0f}K / ≥3.80→≥${CRM_GMV_S:,.0f}K'],
]
for r in calc:
    ws2.append(r)
autowidth(ws2, [10, 14, 74, 40]); wrap_all(ws2, ws2.max_row - len(calc) + 1)

ws3 = wb.create_sheet('预算联动校核')
write_title(ws3, '棉朵BloomBaby · 目标手册 · 预算分解与联动校核（总额$2,400K）', 5)
ws3.append([])
hdr3 = ['项目', '数值', '口径/公式', '校核结果', '结论']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
chk = [
 ['预算总额', '$2,400.0K', '$2,000K×(1+20%)=2025执行额×增幅上限', '增幅20.0%≤上限20%', '合规'],
 ['新客获取', '$960.0K', '2,400×40%', '—', '—'],
 ['复购转化', '$600.0K', '2,400×25%', '—', '—'],
 ['忠诚维护', '$480.0K', '2,400×20%', '—', '—'],
 ['流失挽回', '$360.0K', '2,400×15%', '—', '—'],
 ['校核①CAC-保底', f'${CAC_IMP_F:.1f}', '$960K÷23,100保底新客', f'$41.6≤目标$45.0', '通过'],
 ['校核①CAC-挑战', f'${CAC_IMP_S:.1f}', '$960K÷25,200挑战新客', '$38.1≤目标$40.0', '通过（预算严于目标）'],
 ['校核②ROI-保底', f'${CRM_GMV_F:,.0f}K', '$2,400K×3.50=保底贡献GMV', f'占GMV目标70.0%（基线66.7%，+3.3pp）', '通过'],
 ['校核②ROI-挑战', f'${CRM_GMV_S:,.0f}K', '$2,400K×3.80=挑战贡献GMV', '占GMV目标76.0%', '通过'],
 ['校核③召回人数-保底', f'{WINBACK_F_N:,}人', '17.0%×年末流失池9,000', '—', '—'],
 ['校核③召回人数-挑战', f'{WINBACK_S_N:,}人', '20.0%×年末流失池9,000', '—', '—'],
 ['校核③召回成本', f'${WINBACK_COST:.1f}', '$360K÷1,530保底召回', f'$235.3≤上限$240（GOAL-06）', '通过'],
]
for r in chk:
    ws3.append(r)
autowidth(ws3, [18, 12, 46, 46, 20]); wrap_all(ws3, ws3.max_row - len(chk) + 1)

ws4 = wb.create_sheet('季度里程碑')
write_title(ws4, '棉朵BloomBaby · 目标手册 · 季度里程碑（GOAL-09权重20/20/25/35）', 7)
ws4.append([])
hdr4 = ['指标', '口径', 'Q1(20%)', 'Q2(20%)', 'Q3(25%)', 'Q4(35%)', '全年合计']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
qm = [
 ['新客成交数-保底', '量类×权重', NEW_Q_F['Q1'], NEW_Q_F['Q2'], NEW_Q_F['Q3'], NEW_Q_F['Q4'], NEW_F],
 ['新客成交数-挑战', '量类×权重', NEW_Q_S['Q1'], NEW_Q_S['Q2'], NEW_Q_S['Q3'], NEW_Q_S['Q4'], NEW_S],
 ['成交GMV($K)', 'GMV目标×权重', f'{GMV_Q["Q1"]:,.0f}', f'{GMV_Q["Q2"]:,.0f}', f'{GMV_Q["Q3"]:,.0f}', f'{GMV_Q["Q4"]:,.0f}', f'{GMV26_K:,.0f}'],
 ['CRM预算($K)', '预算×权重', f'{BUD_Q["Q1"]:,.0f}', f'{BUD_Q["Q2"]:,.0f}', f'{BUD_Q["Q3"]:,.0f}', f'{BUD_Q["Q4"]:,.0f}', f'{BUDGET26_K:,.0f}'],
 ['率类/成本类指标', '不设季度绝对量', '按季度考核达标率', '同左', '同左', '同左', '年度目标值'],
]
for r in qm:
    ws4.append(r)
autowidth(ws4, [18, 16, 12, 12, 12, 12, 12]); wrap_all(ws4, ws4.max_row - len(qm) + 1)

ws5 = wb.create_sheet('考核口径说明')
write_title(ws5, '棉朵BloomBaby · 目标手册 · 考核口径说明', 2)
ws5.append([])
ws5.append(['说明项', '内容']); style_header(ws5, 1, 2)
notes = [
 ('考核周期', '季度考核+年度总评：季度保底完成率≥100%为达标；年度总评=8项KPI保底全达标为「达标」、≥6项挑战达成为「超额」（GOAL-10/附件05）'),
 ('数据源', 'CRM系统（订单/客户主数据）+BI看板（阶段池/归因报表）；CAC与ROI以财务确认口径为准'),
 ('分母口径', '90天复购分母=1-9月首单15,000；留存分母=年初在册36,000；2026召回分母=年末流失池9,000；复购占比分母=成交客户总数'),
 ('率类封顶', '留存/占比类≤85%、转化/召回率类≤40%（GOAL-08）；本期全部率类目标不触顶'),
 ('预算约束', 'CRM预算$2,400K=增幅上限；CAC隐含值$41.6(保底)/$38.1(挑战)均≤对应目标；召回成本$235.3≤上限$240'),
 ('责任矩阵', '客户运营中心总监总责；获客与投放组(KPI-01/07)、生命周期运营组(KPI-02/03/04)、会员与忠诚运营组(KPI-05)、唤醒与召回组(KPI-06)、数据分析组(KPI-08/数据源)'),
]
for a, b in notes:
    ws5.append([a, b])
autowidth(ws5, [14, 120]); wrap_all(ws5, 2)
wb.save(os.path.join(DEL, '2026年度客户阶段KPI目标手册.xlsx')); print('deliverable done')

# ============ 11. stats.json ============
stats = dict(
    base0=BASE0, pool0=POOL0, flow=FLOW,
    old_retained=OLD_RETAINED, lost_year=LOST_YEAR,
    lost_new=LOST_NEW, lost_stock_left=LOST_STOCK_LEFT, pool_lost_end=POOL_LOST_END,
    loyal_kept=LOYAL_KEPT, loyal_new=LOYAL_NEW, pool_loyal_end=POOL_LOYAL_END,
    new_cust=NEW_CUST, new_q=NEW_Q, cohort90=COHORT_90, new_rep90=NEW_REP90,
    conv90_pct=pc(CONV90), cust_total=CUST_TOTAL, rep2_cust=REP2_CUST, rep2_old=REP2_OLD,
    gmv_k=GMV_K, loyal_gmv_k=LOYAL_GMV_K, gmv_loyal_pct=pc(GMV_LOYAL_PCT),
    retention_pct=pc(RETENTION), lost_rate_pct=pc(LOST_RATE),
    loyal_keep_pct=pc(LOYAL_KEEP), winback_pct=pc(WINBACK), rep2_pct=pc(REP2_PCT),
    budget25_k=BUDGET25_K, budget25_split=BUDGET25_SPLIT,
    cac25=round(CAC25, 2), crm_gmv_k=CRM_GMV_K, roi25=ROI25, new_by_ch=NEW_BY_CH,
    budget26_k=BUDGET26_K, budget26_split_pct=BUDGET26_SPLIT, budget26_amt=BUDGET26_AMT,
    gmv26_k=GMV26_K, q_weights=QW,
    targets={k: dict(name=v['name'], base=fmt_base(v['ktype'], v['base']),
                     floor=fmt_tgt(k, v['ktype'], v['floor']),
                     stretch=fmt_tgt(k, v['ktype'], v['stretch'])) for k, v in TGT.items()},
    new_floor=NEW_F, new_stretch=NEW_S,
    cac_implied_floor=round(CAC_IMP_F, 1), cac_implied_stretch=round(CAC_IMP_S, 1),
    winback_floor_n=WINBACK_F_N, winback_stretch_n=WINBACK_S_N,
    winback_cost=round(WINBACK_COST, 1), winback_cost_cap=WINBACK_COST_CAP,
    crm_gmv_floor=CRM_GMV_F, crm_gmv_stretch=CRM_GMV_S,
    crm_gmv_share_floor_pct=pc(CRM_GMV_SHARE_F), crm_gmv_share_stretch_pct=pc(CRM_GMV_SHARE_S),
    crm_gmv_share25_pct=pc(CRM_GMV_SHARE25),
    loyal_gmv_floor_k=LOYAL_GMV_F, loyal_gmv_stretch_k=LOYAL_GMV_S,
    q_new_floor=NEW_Q_F, q_new_stretch=NEW_Q_S, q_gmv=GMV_Q, q_budget=BUD_Q,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
