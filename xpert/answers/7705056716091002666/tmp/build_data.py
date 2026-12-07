#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056716091002666 · 供应商寻源工作流/比较供应商报价条件
场景：棉朵BloomBaby SC-400防漏吸管杯升级款，5家供应商提交正式报价，基准日2025-11-01。
核心计算：landed cost（FOB+分线路海运+分线路关税+一次性费用分摊）+ 门槛G1~G6 + 评分S1~S5。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 需求与目标成本（附件01 数据源） ============
SKU = dict(code='SC-400', name='防漏吸管杯300ml（Tritan杯身+食品级硅胶吸管）升级款',
           target_price=16.90, target_margin=0.52, target_landed=8.11,
           qty1=12000, qty_annual=40000, launch='2026-04',
           note='目标零售价$16.90，目标毛利率≥52% → 目标到岸成本≤$16.90×(1-52%)=$8.11')
# 销量结构（附件01）：US 70% / EU 20% / MX 10%
LANES = [  # (lane, 销量占比, 海运$/CBM, 关税率)
    ('US西海岸(FBA)', 0.70, 88.0, 0.125),
    ('EU德仓(FBA)', 0.20, 102.0, 0.065),
    ('MX曼萨尼约(海外仓)', 0.10, 76.0, 0.10),
]
MONTH_AVG = SKU['qty_annual'] / 12          # 3333.33
CAP_GATE = MONTH_AVG * 1.2                   # 4000 可承接产能门槛
TEST_FEE = 2400.0                            # 缺{CPC,EN71,LFGB}任一→我方检测费
REQ_CERTS = {'CPC', 'EN71', 'LFGB'}
GATE_VALID_MIN = '2026-01-31'                 # 报价有效期须覆盖2026-02下单窗口
LEAD_MAX = 50                                 # 交期门槛（天）
MOQ_MAX = SKU['qty1']                         # 12000

# ============ 供应商报价（附件02/04 数据源，5家） ============
# 字段见下；报价有效期均须≥2026-01-31
Q = []
def sup(code, name, prov, fob5k, fob12k, fob40k, moq, mold, prepay, terms, lead,
        valid, carton, certs, quals, yield_rate, otp_rate, cap, load, rating, status, notes=''):
    Q.append(dict(code=code, name=name, prov=prov, fob5k=fob5k, fob12k=fob12k, fob40k=fob40k,
                  moq=moq, mold=mold, prepay=prepay, terms=terms, lead=lead, valid=valid,
                  carton=carton, certs=certs, quals=quals, yield_rate=yield_rate,
                  otp_rate=otp_rate, cap=cap, load=load, rating=rating, status=status, notes=notes))

# carton: (件/箱, 箱长cm, 箱宽cm, 箱高cm, 毛重kg/箱)
sup('SUP-Q1','恒芯智造','宁波',6.40,5.90,5.60,3000,8000,30,'T/T尾款见提单副本后30天',35,
    '2026-03-31',(24,48,40,30,7.2),['CPC','EN71','LFGB','REACH','RoHS'],
    ['ISO9001','ISO14001','BSCI'],99.4,97.2,8000,0.45,'A','已合作','现有合作SKU：SC-250吸管杯')
sup('SUP-Q2','乐蓓精密','深圳',6.60,6.20,5.95,5000,12000,30,'T/T尾款见提单副本后60天',28,
    '2026-02-28',(20,60,40,35,8.0),['CPC','EN71','REACH','RoHS'],
    ['ISO9001','ISO14001','BSCI'],99.2,96.5,7000,0.40,'A','未合作','缺LFGB食品接触认证')
sup('SUP-Q3','安贝氏制品','义乌',5.90,5.60,5.30,8000,15000,50,'LC即期（预付50%+信用证即期）',50,
    '2026-02-15',(28,50,35,28,7.8),['CPC','REACH','RoHS'],
    ['ISO9001'],98.6,94.0,9000,0.55,'B','未合作','仅CPC，缺EN71/LFGB；付款条件最差')
sup('SUP-Q4','美嘉儿童用品','汕头',7.10,6.80,6.50,2000,6000,30,'OA账期60天（货到验收后60天付款）',32,
    '2026-03-31',(30,45,35,30,7.5),['CPC','EN71','LFGB','REACH','RoHS'],
    ['ISO9001','ISO14001','BSCI'],99.5,98.0,6000,0.30,'A','已合作','现有合作SKU：BF-250奶瓶')
sup('SUP-Q5','迅捷制品','东莞',5.70,5.40,5.10,2000,5000,40,'T/T尾款见提单副本后30天',30,
    '2026-01-10',(26,50,40,32,7.0),['RoHS'],
    ['ISO9001'],97.8,92.5,7000,0.50,'C','未合作','报价有效期过早+缺CPC+产能不足')

def cbm_per_unit(s):
    n, L, W, H, _mw = s['carton']
    return (L * W * H / 1e6) / n   # m³/件

def lane_cost(fob, cbm):
    """分线路运费+关税加权和（$/件）"""
    t = 0.0
    for _lane, share, fr_rate, tariff in LANES:
        fr = cbm * fr_rate
        duty = (fob + fr) * tariff
        t += share * (fr + duty)
    return t

def test_fee(s):
    return 0.0 if REQ_CERTS <= set(s['certs']) else TEST_FEE

# ============ 门槛判定 G1~G6（归因顺序） ============
def eval_quote(s):
    fails = []
    if s['valid'] < GATE_VALID_MIN:
        fails.append(('G1', '报价有效期至%s早于下限%s' % (s['valid'], GATE_VALID_MIN)))
    if s['moq'] > MOQ_MAX:
        fails.append(('G2', 'MOQ %d件超首批量 %d件' % (s['moq'], MOQ_MAX)))
    if s['lead'] > LEAD_MAX:
        fails.append(('G3', '标准交期%d天超上限%d天' % (s['lead'], LEAD_MAX)))
    avail = s['cap'] * (1 - s['load'])
    if avail < CAP_GATE:
        fails.append(('G4', '可承接产能%.0f件/月<门槛%.0f件/月（年预测月均%.0f×1.2）' % (avail, CAP_GATE, MONTH_AVG)))
    if 'CPC' not in s['certs'] or 'ISO9001' not in s['quals']:
        fails.append(('G5', '资质不满足：须含CPC产品认证与ISO9001体系资质'))
    # G6 年化到岸成本
    cbm = cbm_per_unit(s); tf = test_fee(s)
    landedA = s['fob40k'] + lane_cost(s['fob40k'], cbm) + (s['mold'] + tf) / SKU['qty_annual']
    if landedA > SKU['target_landed']:
        fails.append(('G6', '年化到岸成本$%.2f超目标$%.2f' % (landedA, SKU['target_landed'])))
    s['avail_cap'] = avail; s['cbm'] = cbm; s['test'] = tf
    s['lane1'] = lane_cost(s['fob12k'], cbm); s['laneA'] = lane_cost(s['fob40k'], cbm)
    s['landed1'] = s['fob12k'] + s['lane1'] + (s['mold'] + tf) / SKU['qty1']
    s['landedA'] = landedA
    first = fails[0][0] if fails else None
    return (not fails), first, fails

# ============ 评分 S1~S5 ============
WEIGHTS = {'P': 0.40, 'L': 0.15, 'T': 0.15, 'Q': 0.20, 'H': 0.10}

def s_price(landedA):
    if landedA <= 6.60: return 100
    if landedA <= 7.00: return 85
    if landedA <= 7.60: return 70
    if landedA <= 8.11: return 55
    return 30

def s_lead(lead):
    if lead <= 30: return 100
    if lead <= 40: return 85
    return 70   # 门槛已保证≤50

def s_payment(prepay, terms):
    lc = 'LC' in terms or '即期' in terms
    if lc or prepay > 50: return 30
    if prepay <= 30 and ('60' in terms): return 100
    if prepay <= 30: return 85
    if prepay <= 40: return 70
    return 55

def s_quality(s):
    yr, ot = s['yield_rate'], s['otp_rate']
    y = 40 if yr >= 99.3 else (30 if yr >= 99.0 else (20 if yr >= 98.5 else 10))
    o = 30 if ot >= 97 else (20 if ot >= 95 else (10 if ot >= 93 else 0))
    cov = s['avail_cap'] / MONTH_AVG
    c = 30 if cov >= 1.5 else (20 if cov >= 1.3 else (10 if cov >= 1.2 else 0))
    return min(100, y + o + c), (y, o, c)

RATING_SCORE = {'A': 60, 'B': 40, 'C': 20}
STATUS_SCORE = {'现有合作': 30, '已合作': 20, '未合作': 0, '黑名单': 0}

for s in Q:
    passed, first, fails = eval_quote(s)
    s['passed'] = passed; s['first'] = first; s['fails'] = fails
    if passed:
        subs = {}
        subs['P'] = s_price(s['landedA'])
        subs['L'] = s_lead(s['lead'])
        subs['T'] = s_payment(s['prepay'], s['terms'])
        subs['Q'], subs['Qdetail'] = s_quality(s)
        subs['H'] = min(100, RATING_SCORE[s['rating']] + STATUS_SCORE[s['status']])
        total = round(WEIGHTS['P']*subs['P'] + WEIGHTS['L']*subs['L'] + WEIGHTS['T']*subs['T']
                      + WEIGHTS['Q']*subs['Q'] + WEIGHTS['H']*subs['H'], 1)
        s['subs'] = subs; s['total'] = total

CANDS = sorted([s for s in Q if s['passed']], key=lambda x: -x['total'])
for i, s in enumerate(CANDS):
    s['rank'] = i + 1
    s['rec'] = '主推' if i == 0 else ('备选' if i <= 2 else '观察')

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 询价需求与目标成本 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '询价需求与目标成本'
hdr = ['项目', '参数', '口径说明']
data = [
 ['SKU', 'SC-400 防漏吸管杯300ml（Tritan杯身+食品级硅胶吸管）升级款', '新品，2026-04上市'],
 ['目标零售价', '$16.90/件', 'Amazon US/EU/独立站/TikTok Shop/ML统一零售价带'],
 ['目标毛利率', '≥52%', '（售价-到岸成本）/售价'],
 ['目标到岸成本上限', '≤$8.11/件', '16.90×(1-52%)=8.112，取8.11'],
 ['首批采购量', '12,000件', '2026-02下单，2026-04到仓'],
 ['年预测采购量', '40,000件', '首年滚动预测'],
 ['销量结构', 'US 70% / EU 20% / MX 10%', 'landed cost按结构加权'],
 ['报价有效期要求', '≥2026-01-31', '覆盖2026-02下单窗口（规则G1）'],
 ['交期上限', '≤50天', 'ex-factory标准交期（规则G3）'],
 ['产能门槛', '可承接产能≥4,000件/月', '年预测月均3,333件×1.2（规则G4）'],
]
style_sheet(ws, hdr, data, [18, 46, 50],
 '棉朵BloomBaby · SC-400询价比价项目 · 附件01 询价需求与目标成本（基准日2025-11-01）',
 notes=[SKU['note'], '口径说明：①到岸成本=FOB+分线路海运+分线路关税+一次性费用分摊，公式见附件05；②首批口径按12,000件分摊一次性费用，年化口径按40,000件分摊；③目标成本线适用于年化到岸成本（采购决策按年量评估），首批到岸成本单独列示。'])
wb.save(os.path.join(ATT, '附件01_询价需求与目标成本.xlsx'))

# ---------- 附件02 供应商报价单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '报价单'
hdr = ['供应商编码', '供应商名称', '产地', 'FOB阶梯价@5000件', 'FOB阶梯价@12000件', 'FOB阶梯价@40000件',
       'MOQ(件)', '模具费(USD)', '预付款比例', '付款条款', '标准交期(天)', '报价有效期至', '贸易条款', '包装方式']
data = []
for s in Q:
    data.append([s['code'], s['name'], s['prov'], '%.2f' % s['fob5k'], '%.2f' % s['fob12k'], '%.2f' % s['fob40k'],
                 s['moq'], s['mold'], '%d%%' % s['prepay'], s['terms'], s['lead'], s['valid'],
                 'FOB深圳/宁波港（我方安排海运）', '出口彩盒+内衬，按附件02包装规格'])
style_sheet(ws, hdr, data, [11, 16, 8, 14, 14, 14, 9, 11, 10, 34, 11, 11, 30, 22],
 '棉朵BloomBaby · SC-400询价比价项目 · 附件02 供应商报价单（5家，基准日2025-11-01）',
 notes=['口径说明：①FOB价为ex-factory不含税不含运费；②阶梯价按单次采购量取档，首批按12,000件档、年化按40,000件档；③模具费为一次性费用；④付款条款含预付款比例与尾款结算方式；⑤报价有效期至为报价失效日，过期需重新询价。'])
ws2 = wb.create_sheet('包装规格')
hdr2 = ['供应商编码', '供应商名称', '件/箱', '箱规(cm)', '毛重(kg/箱)', '换算体积(m³/件)', '备注']
data2 = []
for s in Q:
    n, L, W, H, mw = s['carton']
    data2.append([s['code'], s['name'], n, '%d×%d×%d' % (L, W, H), mw,
                  '%.5f' % cbm_per_unit(s), '海运按体积CBM计费（规则见附件03）'])
style_sheet(ws2, hdr2, data2, [11, 16, 8, 14, 11, 14, 36],
 '棉朵BloomBaby · 供应商包装规格（landed cost体积换算依据）')
wb.save(os.path.join(ATT, '附件02_供应商报价单.xlsx'))

# ---------- 附件03 物流与关税费率 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '物流与关税费率'
hdr = ['目的地', '销量占比', '海运费率(USD/CBM)', '关税率', '计税口径', '备注']
data = [
 ['US西海岸(FBA美西)', '70%', '88', '12.5%', '（FOB+到岸运费）×关税率', '塑料制品HTS 3924.90综合税率（2025-10询价口径）'],
 ['EU德仓(FBA欧洲)', '20%', '102', '6.5%', '（FOB+到岸运费）×关税率', '欧盟第三国塑料制品关税率'],
 ['MX曼萨尼约(海外仓)', '10%', '76', '10.0%', '（FOB+到岸运费）×关税率', '墨西哥对华塑料制品关税率'],
]
style_sheet(ws, hdr, data, [22, 9, 16, 9, 26, 44],
 '棉朵BloomBaby · SC-400询价比价项目 · 附件03 物流与关税费率（2025-10询价口径）',
 notes=['口径说明：①海运费按40HQ整柜折算的体积费率（USD/CBM）；②关税计税价=FOB+到岸运费；③landed cost按US70%/EU20%/MX10%销量结构加权；④费率为询价基准日2025-11-01前最近有效报价，实际以签约时费率为准。'])
wb.save(os.path.join(ATT, '附件03_物流与关税费率.xlsx'))

# ---------- 附件04 供应商资质与履约摘要 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质与履约'
hdr = ['供应商编码', '供应商名称', '产品认证', '体系资质', '一次交验良品率(%)', '准时交货率(%)',
       '设计月产能(件)', '在手订单占用率', '可承接产能(件/月)', '质量评级', '合作状态', '近12月记录']
data = []
for s in Q:
    data.append([s['code'], s['name'], '/'.join(s['certs']), '/'.join(s['quals']),
                 s['yield_rate'], s['otp_rate'], s['cap'], '%.0f%%' % (s['load']*100),
                 '%.0f' % (s['cap']*(1-s['load'])), s['rating'], s['status'], s['notes']])
style_sheet(ws, hdr, data, [11, 16, 30, 26, 15, 14, 13, 13, 16, 9, 9, 36],
 '棉朵BloomBaby · SC-400询价比价项目 · 附件04 供应商资质与履约摘要（基准日2025-11-01）',
 notes=['口径说明：①可承接产能=设计月产能×(1-在手订单占用率)，为规则G4与评分S4的依据；②良品率/准时交货率为近12个月滚动均值；③产品认证须含CPC方可通过规则G5；④检测费分摊规则：产品认证未覆盖{CPC,EN71,LFGB}全集→我方承担第三方检测费$2,400一次性。'])
wb.save(os.path.join(ATT, '附件04_供应商资质与履约摘要.xlsx'))

# ---------- 附件05 报价比较与决策规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '决策规则'
hdr = ['规则编号', '门槛/规则', '判定条件', '归因说明']
rules = [
 ['G1', '报价有效期', '报价有效期至≥2026-01-31（覆盖2026-02下单窗口）', '不满足→有效期落选'],
 ['G2', 'MOQ上限', 'MOQ≤首批采购量12,000件', '不满足→MOQ落选'],
 ['G3', '交期上限', '标准交期≤50天（ex-factory）', '不满足→交期落选'],
 ['G4', '产能下限', '可承接产能=月产能×(1-在手占用率)≥4,000件/月（年预测月均3,333×1.2）', '不满足→产能落选'],
 ['G5', '资质底线', '产品认证含CPC且体系资质含ISO9001', '不满足→资质落选'],
 ['G6', '成本上限', '年化到岸成本≤$8.11/件（目标成本线）', '不满足→成本落选'],
]
style_sheet(ws, hdr, rules, [10, 16, 66, 30],
 '棉朵BloomBaby · SC-400询价比价项目 · 附件05 报价比较与决策规则（G1~G6）',
 notes=['判定顺序：按G1→G6顺序过闸，命中首个未通过门槛即归因并停止；全部通过进入评分。落选归因按此口径。'])
ws2 = wb.create_sheet('到岸成本公式')
hdr2 = ['项目', '公式/参数', '说明']
formula_rows = [
 ['体积换算', 'CBM/件 = (箱长×箱宽×箱高cm ÷1e6) ÷ 件/箱', '附件02包装规格'],
 ['分线路运费', '运费_lane = CBM/件 × 运费率_lane', '附件03：US$88、EU$102、MX$76 /CBM'],
 ['分线路关税', '关税_lane = (FOB+运费_lane) × 关税率_lane', '附件03：US12.5%、EU6.5%、MX10.0%'],
 ['加权 lane 成本', 'Σ share_lane×(运费_lane+关税_lane)', '销量结构US70%/EU20%/MX10%'],
 ['检测费', '产品认证未覆盖{CPC,EN71,LFGB}→$2,400一次性；覆盖→0', '我方自担第三方检测'],
 ['首批到岸成本', 'landed-PO1 = FOB@12000 + lane成本(FOB@12000) + (模具费+检测费)÷12000', '首批现金口径'],
 ['年化到岸成本', 'landed-ANN = FOB@40000 + lane成本(FOB@40000) + (模具费+检测费)÷40000', '决策口径（G6/评分S1）'],
 ['目标成本线', '$8.11/件', '16.90×(1-52%)=8.112取整'],
]
style_sheet(ws2, hdr2, formula_rows, [18, 70, 40],
 '棉朵BloomBaby · 到岸成本计算公式（landed cost）')
ws3 = wb.create_sheet('评分规则')
hdr3 = ['维度', '权重', '计分规则']
score_rows = [
 ['S1 价格', '40%', '按年化到岸成本landed-ANN对比：≤6.60→100；≤7.00→85；≤7.60→70；≤8.11→55；>8.11→30'],
 ['S2 交期', '15%', '标准交期：≤30天→100；≤40天→85；≤50天→70（门槛G3已保证≤50）'],
 ['S3 付款条款', '15%', '预付≤30%且账期≥60天→100；预付≤30%且账期≥30天→85；预付≤40%且账期≥30天→70；预付≤50%→55；预付>50%或LC即期→30'],
 ['S4 质量与产能', '20%', '良品率(≥99.3→40/≥99.0→30/≥98.5→20/其他→10)+准时率(≥97→30/≥95→20/≥93→10/其他→0)+产能覆盖(可承接÷月均≥1.5→30/≥1.3→20/≥1.2→10/其他→0)，封顶100'],
 ['S5 合作历史', '10%', '质量评级分(A=60/B=40/C=20)+合作状态分(现有合作=30/已合作=20/未合作=0)，封顶100'],
 ['加权总分', '100%', '总分=0.40×S1+0.15×S2+0.15×S3+0.20×S4+0.10×S5，保留1位小数'],
 ['推荐等级', '—', '按总分降序：第1名=主推，第2~3名=备选，第4名及以后=观察'],
]
style_sheet(ws3, hdr3, score_rows, [16, 8, 96],
 '棉朵BloomBaby · 报价评分规则（S1~S5）')
wb.save(os.path.join(ATT, '附件05_报价比较与决策规则.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 门槛判定
ws = wb.active; ws.title = '门槛判定'
hdr = ['供应商编码', '供应商名称', 'G1有效期', 'G2 MOQ', 'G3交期', 'G4产能', 'G5资质', 'G6成本', '判定', '首个未过门槛', '备注']
data = []
for s in Q:
    marks = []
    for g in ['G1', 'G2', 'G3', 'G4', 'G5', 'G6']:
        marks.append('—' if not any(f[0] == g for f in s['fails']) else '✗')
    # 未过门槛标✗，通过标✓
    marks = []
    for g in ['G1', 'G2', 'G3', 'G4', 'G5', 'G6']:
        marks.append('✓' if not any(f[0] == g for f in s['fails']) else '✗')
    data.append([s['code'], s['name']] + marks +
                ['通过' if s['passed'] else '落选', s['first'] or '—',
                 '；'.join(f[1] for f in s['fails']) if s['fails'] else '全部门槛通过'])
style_sheet(ws, hdr, data, [11, 16, 9, 9, 9, 9, 9, 9, 9, 12, 50],
 '棉朵BloomBaby · SC-400报价门槛判定（G1~G6，基准日2025-11-01）',
 notes=['口径说明：门槛按G1→G6顺序判定，"首个未过门槛"为归因门槛；备注列列示该供应商全部未通过项。'])
# Sheet2 到岸成本测算
ws2 = wb.create_sheet('到岸成本测算')
hdr2 = ['供应商编码', '供应商名称', 'FOB@12000', 'lane成本@12000', '一次性费用', 'landed-PO1', 'FOB@40000', 'lane成本@40000', '一次性费用/年', 'landed-ANN', '目标成本', '首批超支']
data2 = []
for s in Q:
    tf = s.get('test', 0)
    data2.append([s['code'], s['name'], '%.2f' % s['fob12k'], '%.4f' % s['lane1'],
                  '%.2f' % ((s['mold'] + tf)), '%.4f' % s['landed1'],
                  '%.2f' % s['fob40k'], '%.4f' % s['laneA'],
                  '%.4f' % ((s['mold'] + tf) / SKU['qty_annual']), '%.4f' % s['landedA'],
                  '8.11', '是' if s['landed1'] > SKU['target_landed'] else '否'])
style_sheet(ws2, hdr2, data2, [11, 16, 11, 13, 12, 11, 11, 13, 13, 11, 9, 10],
 '棉朵BloomBaby · SC-400到岸成本测算（landed cost）',
 notes=['口径说明：lane成本=Σ(US70%×(运费+关税)+EU20%×(运费+关税)+MX10%×(运费+关税))；运费=CBM/件×费率，关税=(FOB+运费)×税率；一次性费用=模具费+检测费（缺{CPC,EN71,LFGB}任一→检测费$2,400）；landed-PO1按12,000件分摊、landed-ANN按40,000件分摊；目标成本线$8.11适用于landed-ANN，首批超支仅作提示。'])
# Sheet3 评分与排序
ws3 = wb.create_sheet('评分与排序')
hdr3 = ['排名', '推荐等级', '供应商编码', '供应商名称', 'S1价格(40%)', 'S2交期(15%)', 'S3付款(15%)', 'S4质量产能(20%)', 'S5合作(10%)', '加权总分']
data3 = []
for s in CANDS:
    subs = s['subs']
    data3.append([s['rank'], s['rec'], s['code'], s['name'], subs['P'], subs['L'], subs['T'], subs['Q'], subs['H'], s['total']])
style_sheet(ws3, hdr3, data3, [6, 9, 11, 16, 12, 11, 11, 15, 11, 10],
 '棉朵BloomBaby · SC-400报价评分与排序（仅通过G1~G6者）',
 notes=['口径说明：总分=0.40×S1+0.15×S2+0.15×S3+0.20×S4+0.10×S5；S1按landed-ANN分档、S4=良品率+准时率+产能覆盖三段计分。'])
# Sheet4 落选与建议
ws4 = wb.create_sheet('落选与选定建议')
hdr4 = ['供应商编码', '供应商名称', '判定', '落选/入围说明', '选定建议']
data4 = []
for s in Q:
    if s['passed']:
        advice = {'主推': '首选供应商，建议签约并启动模具开模',
                  '备选': '第一备选，主供产能不足或质量波动时启用',
                  '观察': '列入观察名单，待产能/条款改善后重评'}[s['rec']]
        data4.append([s['code'], s['name'], '入围-' + s['rec'],
                      '总分%.1f，landed-ANN $%.2f' % (s['total'], s['landedA']), advice])
    else:
        data4.append([s['code'], s['name'], '落选',
                      '；'.join('%s:%s' % (f[0], f[1]) for f in s['fails']), '不进入本轮比价，留档备查'])
style_sheet(ws4, hdr4, data4, [11, 16, 12, 56, 40],
 '棉朵BloomBaby · SC-400落选与选定建议',
 notes=['说明：①SUP-Q2/SUP-Q4首批到岸成本超$8.11目标线（模具+检测费按12,000件分摊所致），年化口径达标，签约时应锁定年框量分摊条款；②SUP-Q3总分最低主要因付款条款（LC即期）与质量产能短板，最低FOB价未能转化为成本优势。'])
wb.save(os.path.join(DEL, 'SC-400供应商报价比较与选定报告.xlsx'))

# ---------- derived.json ----------
def ser(s):
    return dict(code=s['code'], name=s['name'], prov=s['prov'], fob5k=s['fob5k'], fob12k=s['fob12k'],
                fob40k=s['fob40k'], moq=s['moq'], mold=s['mold'], prepay=s['prepay'], terms=s['terms'],
                lead=s['lead'], valid=s['valid'], carton=s['carton'], certs=s['certs'], quals=s['quals'],
                yield_rate=s['yield_rate'], otp_rate=s['otp_rate'], cap=s['cap'], load=s['load'],
                rating=s['rating'], status=s['status'], notes=s['notes'], avail_cap=round(s['avail_cap'], 1),
                cbm=round(s['cbm'], 6), test=s['test'], lane1=round(s['lane1'], 4), laneA=round(s['laneA'], 4),
                landed1=round(s['landed1'], 4), landedA=round(s['landedA'], 4),
                passed=s['passed'], first=s['first'], fails=[[f[0], f[1]] for f in s['fails']],
                subs={k: v for k, v in s.get('subs', {}).items() if k != 'Qdetail'},
                qdetail=s.get('subs', {}).get('Qdetail'), total=s.get('total'), rec=s.get('rec'), rank=s.get('rank'))

json.dump(dict(sku=SKU, lanes=[dict(lane=l[0], share=l[1], freight=l[2], tariff=l[3]) for l in LANES],
               params=dict(month_avg=MONTH_AVG, cap_gate=CAP_GATE, test_fee=TEST_FEE,
                           req_certs=sorted(REQ_CERTS), gate_valid_min=GATE_VALID_MIN,
                           lead_max=LEAD_MAX, moq_max=MOQ_MAX, qty1=SKU['qty1'], qty_annual=SKU['qty_annual']),
               suppliers=[ser(s) for s in Q],
               cands=[s['code'] for s in CANDS]),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 打印校验 ============
print('=== 门槛判定 ===')
for s in Q:
    print(' ', s['code'], s['name'], 'PASS' if s['passed'] else 'FAIL@' + str(s['first']),
          'landed1=%.4f landedA=%.4f avail=%.0f' % (s['landed1'], s['landedA'], s['avail_cap']))
print('=== 评分排序 ===')
for s in CANDS:
    print(' ', s['rank'], s['rec'], s['code'], s['name'], s['total'], s['subs'])
assert len(CANDS) == 4
assert CANDS[0]['code'] == 'SUP-Q1' and abs(CANDS[0]['total'] - 85.5) < 0.05
print('OK: attachments=%d, suppliers=%d, cands=%d' % (len(os.listdir(ATT)), len(Q), len(CANDS)))
