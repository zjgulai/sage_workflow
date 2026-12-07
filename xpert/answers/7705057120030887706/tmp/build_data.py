#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057120030887706 · 供应商寻源工作流/评估供应商供货能力
场景：棉朵BloomBaby BB-1000轻便婴儿车2026春季翻单，现有主供产能无法覆盖峰值，
3家候选供应商进入供货能力终评，基准日2025-11-01。
规则：硬性门槛G1~G4（质量/交付/产能/财务信用）+ 加权评分S1~S5（25/25/20/15/15）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 评估需求（附件01 数据源） ============
SKU = dict(code='BB-1000', name='轻便婴儿车', category='出行/婴儿车')
MONTHLY = [('2026-01', 900), ('2026-02', 1050), ('2026-03', 1600), ('2026-04', 1200),
           ('2026-05', 950), ('2026-06', 1100)]
PEAK_MONTH, PEAK_QTY = max(MONTHLY, key=lambda x: x[1])   # 2026-03, 1600
H1_TOTAL = sum(q for _, q in MONTHLY)                      # 6800
PO_QTY = 5000          # 首批采购量（2026-01-15下单，2026-03-31前分批交付）
CAP_GATE = PEAK_QTY * 1.2                                 # 1920 台/月可承接产能门槛
YIELD_GATE = 98.5     # 一次交验良品率下限%
PPM_GATE = 3000       # 客诉PPM上限
OTP_GATE = 95.0       # 准时交货率下限%
DEBT_GATE = 65.0      # 资产负债率上限%

# ============ 供应商数据 ============
# 产能（附件02）
CAP = {
 'SUP-A': dict(name='恒驰婴童制品', prov='宁波', design=3000, booked=900, lines='注塑2条+总装1条',
               shifts='2班', equip='注塑机6台/焊接机器人4台/总装线1条',
               expand='2026-04新增总装产线，达产+500台/月'),
 'SUP-B': dict(name='乐贝车业', prov='台州', design=2600, booked=750, lines='注塑1条+总装1条',
               shifts='2班', equip='注塑机4台/焊接半自动2台/总装线1条',
               expand='无扩产计划'),
 'SUP-C': dict(name='安途童车', prov='金华', design=3200, booked=800, lines='注塑2条+焊接1条+总装1条',
               shifts='3班倒', equip='注塑机8台/焊接机器人6台/总装线2条',
               expand='2026-06新增注塑产线，达产+800台/月'),
}
# 质量与履约（附件03）
QUAL = {
 'SUP-A': dict(yield_rate=99.1, ppm=1200, otp=96.8, incoming=97.5, capa=94.0,
               audit='BSCI A级', capa_close='CAPA按期关闭率94%', incidents='0次重大质量事故',
               otp_std=1.8, moq=500, deliv_cycle='常规45天/加急30天',
               note='现有合作SKU：BB-1100双人折叠婴儿车'),
 'SUP-B': dict(yield_rate=98.2, ppm=3400, otp=94.5, incoming=95.8, capa=88.0,
               audit='BSCI B级', capa_close='CAPA按期关闭率88%', incidents='1次重大质量事故（2025-09焊接虚焊批次召回）',
               otp_std=4.6, moq=900, deliv_cycle='常规50天/加急35天',
               note='近12月1次交期延误超30天'),
 'SUP-C': dict(yield_rate=98.9, ppm=2100, otp=95.4, incoming=96.2, capa=92.0,
               audit='BSCI A级', capa_close='CAPA按期关闭率92%', incidents='0次重大质量事故',
               otp_std=3.2, moq=1400, deliv_cycle='常规42天/加急28天',
               note='未合作过，2025-10通过工厂审核'),
}
# 财务与配合（附件04）
FIN = {
 'SUP-A': dict(rev=2.8, margin=4.2, debt=58.0, terms='预付30%+T/T尾款账期30天', credit='无诉讼/失信记录',
               pay='近12月付款准时', proto_days=20, onsite='远程驻场工程师（每月到厂2次）',
               system='ERP对接+EDI订单同步', resp='8小时内响应'),
 'SUP-B': dict(rev=1.2, margin=2.1, debt=61.0, terms='预付40%+T/T尾款账期45天', credit='1起买卖合同纠纷（2025-06已和解）',
               pay='近12月付款基本准时', proto_days=26, onsite='无驻场，仅远程支持',
               system='ERP对接', resp='24小时内响应'),
 'SUP-C': dict(rev=4.5, margin=5.8, debt=63.0, terms='OA账期60天（货到验收后60天付款）', credit='无诉讼/失信记录',
               pay='近12月付款准时', proto_days=12, onsite='有驻场工程师（2人常驻）',
               system='ERP对接+EDI订单同步+PLM协同', resp='2小时内响应'),
}
ORDER = ['SUP-A', 'SUP-B', 'SUP-C']

# ============ 门槛 G1~G4（归因顺序：质量→交付→产能→财务） ============
def avail_cap(s):
    c = CAP[s]
    return c['design'] - c['booked']

def eval_gates(s):
    fails = []
    q = QUAL[s]
    # G1 质量门槛
    if q['yield_rate'] < YIELD_GATE or q['ppm'] > PPM_GATE:
        fails.append(('G1', '质量不达标：良品率%.1f%%<%.1f%%或PPM %d>%d' % (q['yield_rate'], YIELD_GATE, q['ppm'], PPM_GATE)))
    # G2 交付门槛
    if q['otp'] < OTP_GATE:
        fails.append(('G2', '准时交货率%.1f%%<%.1f%%' % (q['otp'], OTP_GATE)))
    # G3 产能门槛
    ac = avail_cap(s)
    if ac < CAP_GATE:
        fails.append(('G3', '可承接产能%d台/月<峰值月需求%d×1.2=%d台/月' % (ac, PEAK_QTY, CAP_GATE)))
    # G4 财务信用
    f = FIN[s]
    if f['debt'] > DEBT_GATE or '失信被执行' in f['credit']:
        fails.append(('G4', '财务/信用风险：负债率%.0f%%或存在失信记录' % f['debt']))
    first = fails[0][0] if fails else None
    return (not fails), first, fails

# ============ 评分 S1~S5（权重25/25/20/15/15） ============
WEIGHTS = {'C': 0.25, 'Q': 0.25, 'D': 0.20, 'F': 0.15, 'P': 0.15}

def s_capacity(s):
    """S1产能弹性：可承接产能/月 vs 峰值月1,600"""
    ac = avail_cap(s)
    if ac >= 2400: return 100
    if ac >= 2080: return 85
    if ac >= 1920: return 70
    return 0

def s_quality(s):
    """S2质量体系：良品率40+PPM30+来料20+CAPA10"""
    q = QUAL[s]
    y = 40 if q['yield_rate'] >= 99.0 else (30 if q['yield_rate'] >= 98.7 else (20 if q['yield_rate'] >= 98.5 else 0))
    p = 30 if q['ppm'] <= 1500 else (20 if q['ppm'] <= 2500 else (10 if q['ppm'] <= 3000 else 0))
    i = 20 if q['incoming'] >= 97.0 else (10 if q['incoming'] >= 96.0 else 0)
    c = 10 if q['capa'] >= 95.0 else (5 if q['capa'] >= 90.0 else 0)
    return min(100, y + p + i + c)

def s_delivery(s):
    """S3交付履约：准时率50+稳定性25+MOQ灵活度25"""
    q = QUAL[s]
    o = 50 if q['otp'] >= 97 else (35 if q['otp'] >= 95 else (20 if q['otp'] >= 93 else 0))
    st = 25 if q['otp_std'] <= 2.0 else (15 if q['otp_std'] <= 5.0 else 5)
    moq_ratio = q['moq'] / PO_QTY
    m = 25 if moq_ratio <= 0.10 else (15 if moq_ratio <= 0.25 else 5)
    return min(100, o + st + m)

def s_finance(s):
    """S4财务信用：负债率40+账期30+信用30"""
    f = FIN[s]
    d = 40 if f['debt'] <= 55 else (30 if f['debt'] <= 60 else (20 if f['debt'] <= 65 else 0))
    # 账期天数解析
    terms = f['terms']
    import re
    days = [int(x) for x in re.findall(r'(\d+)天', terms)]
    max_days = max(days) if days else 0
    t = 30 if max_days >= 60 else (20 if max_days >= 45 else (10 if max_days >= 30 else 0))
    c = 30 if f['credit'] == '无诉讼/失信记录' else (15 if '已和解' in f['credit'] else 0)
    return min(100, d + t + c)

def s_coop(s):
    """S5配合度：打样30+驻场25+系统25+响应20"""
    f = FIN[s]
    pd_ = 30 if f['proto_days'] <= 15 else (20 if f['proto_days'] <= 30 else 10)
    on = 25 if '常驻' in f['onsite'] else (15 if '驻场' in f['onsite'] else 5)
    sy = 25 if 'EDI' in f['system'] else (15 if 'ERP' in f['system'] else 5)
    import re
    resp_h = [int(x) for x in re.findall(r'(\d+)小时', f['resp'])]
    rh = min(resp_h) if resp_h else 99
    r = 20 if rh <= 4 else (10 if rh <= 24 else 5)
    return min(100, pd_ + on + sy + r)

for s in ORDER:
    passed, first, fails = eval_gates(s)
    rec = dict(passed=passed, first=first, fails=fails)
    if passed:
        subs = dict(C=s_capacity(s), Q=s_quality(s), D=s_delivery(s), F=s_finance(s), P=s_coop(s))
        total = round(WEIGHTS['C']*subs['C'] + WEIGHTS['Q']*subs['Q'] + WEIGHTS['D']*subs['D']
                      + WEIGHTS['F']*subs['F'] + WEIGHTS['P']*subs['P'], 1)
        rec.update(subs=subs, total=total)
    globals().setdefault('G', {})[s] = rec

CANDS = sorted([s for s in ORDER if G[s]['passed']], key=lambda x: -G[x]['total'])
for i, s in enumerate(CANDS):
    G[s]['rank'] = i + 1
    G[s]['rec'] = '主供' if i == 0 else ('备份' if i == 1 else '观察')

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

# ---------- 附件01 评估需求与订单预测 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估需求'
hdr = ['项目', '参数', '口径说明']
data = [
 ['评估对象', 'BB-1000 轻便婴儿车（出行/婴儿车）', '现有主供产能无法覆盖2026春季峰值，需新选主供+备份'],
 ['评估基准日', '2025-11-01', '—'],
 ['评估期', '2026-01 ~ 2026-06（6个月）', 'H1备货与春夏销售期'],
 ['月度需求预测', '01月900 / 02月1,050 / 03月1,600 / 04月1,200 / 05月950 / 06月1,100 台', '合计6,800台'],
 ['峰值月', '2026-03：1,600台', '年货节+春季备货叠加'],
 ['首批采购量', '5,000台', '2026-01-15下单，2026-03-31前分批交付'],
 ['产能门槛', '可承接月产能≥1,920台/月', '峰值月1,600×1.2（规则G3）'],
 ['质量门槛', '一次交验良品率≥98.5% 且 客诉PPM≤3,000', '规则G1'],
 ['交付门槛', '近12月准时交货率≥95%', '规则G2'],
 ['财务门槛', '资产负债率≤65% 且 无失信被执行人记录', '规则G4'],
 ['价格说明', 'FOB价格已在询价环节确认（现有成本$86/台），供货能力评估不含价格维度', '—'],
]
style_sheet(ws, hdr, data, [18, 56, 44],
 '棉朵BloomBaby · BB-1000供货能力评估项目 · 附件01 评估需求与订单预测（基准日2025-11-01）',
 notes=['口径说明：①月度需求为品牌全渠道预测合计（Amazon US/EU、独立站、TikTok Shop、Mercado Libre、天猫国际）；②可承接产能=设计月产能-在手订单占用；③峰值月需求×1.2为产能安全系数要求，保证峰值月订单可全额承接且留有20%机动。'])
wb.save(os.path.join(ATT, '附件01_评估需求与订单预测.xlsx'))

# ---------- 附件02 供应商产能与设备 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '产能与设备'
hdr = ['供应商编码', '供应商名称', '产地', '设计月产能(台)', '在手订单占用(台/月)', '可承接产能(台/月)',
       '产线配置', '班次', '关键设备', '扩产计划']
data = []
for s in ORDER:
    c = CAP[s]
    data.append([s, c['name'], c['prov'], c['design'], c['booked'], avail_cap(s),
                 c['lines'], c['shifts'], c['equip'], c['expand']])
style_sheet(ws, hdr, data, [11, 14, 8, 13, 18, 16, 24, 8, 40, 34],
 '棉朵BloomBaby · BB-1000供货能力评估 · 附件02 供应商产能与设备（基准日2025-11-01）',
 notes=['口径说明：①可承接产能=设计月产能-在手订单占用（在手订单为其他客户订单折合的月均产能占用）；②产能门槛G3=可承接产能≥峰值月需求1,600×1.2=1,920台/月；③扩产计划须已批准且给出达产时间，供评分参考。'])
wb.save(os.path.join(ATT, '附件02_供应商产能与设备.xlsx'))

# ---------- 附件03 质量与履约记录 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '质量与履约'
hdr = ['供应商编码', '供应商名称', '一次交验良品率(%)', '客诉PPM', '准时交货率(%)', '来料检验合格率(%)',
       'CAPA按期关闭率(%)', '体系审核', '重大质量事故', '准时率波动(标准差pp)', '最小起订量MOQ(台)',
       '常规交付周期', '近12月记录']
data = []
for s in ORDER:
    q = QUAL[s]
    data.append([s, CAP[s]['name'], q['yield_rate'], q['ppm'], q['otp'], q['incoming'],
                 q['capa'], q['audit'], q['incidents'], q['otp_std'], q['moq'],
                 q['deliv_cycle'], q['note']])
style_sheet(ws, hdr, data, [11, 14, 15, 9, 13, 16, 16, 10, 40, 15, 14, 18, 34],
 '棉朵BloomBaby · BB-1000供货能力评估 · 附件03 质量与履约记录（近12个月滚动，基准日2025-11-01）',
 notes=['口径说明：①良品率/PPM/准时率/来料合格率/CAPA为近12个月滚动均值；②准时率波动=近6个月准时交货率的标准差（百分点），衡量交付稳定性；③PPM=每百万件客诉数；④质量门槛G1=良品率≥98.5%且PPM≤3,000；交付门槛G2=准时率≥95%。'])
wb.save(os.path.join(ATT, '附件03_质量与履约记录.xlsx'))

# ---------- 附件04 财务信用与配合度 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '财务信用与配合'
hdr = ['供应商编码', '供应商名称', '年营收(亿元)', '净利率(%)', '资产负债率(%)', '付款条款', '信用记录',
       '近12月付款', '打样周期(天)', '工程师驻场', '系统对接', '响应速度']
data = []
for s in ORDER:
    f = FIN[s]
    data.append([s, CAP[s]['name'], f['rev'], f['margin'], f['debt'], f['terms'], f['credit'],
                 f['pay'], f['proto_days'], f['onsite'], f['system'], f['resp']])
style_sheet(ws, hdr, data, [11, 14, 11, 10, 12, 30, 30, 14, 12, 30, 30, 12],
 '棉朵BloomBaby · BB-1000供货能力评估 · 附件04 财务信用与配合度（基准日2025-11-01）',
 notes=['口径说明：①财务数据为供应商近12个月审计/报表口径；②财务信用门槛G4=资产负债率≤65%且无失信被执行人记录；③配合度指标（打样周期/驻场/系统对接/响应速度）为评分S5依据，由采购与研发团队评估给出。'])
wb.save(os.path.join(ATT, '附件04_财务信用与配合度.xlsx'))

# ---------- 附件05 评分规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分规则'
hdr = ['规则编号', '门槛/规则', '判定条件', '归因说明']
rules = [
 ['G1', '质量门槛', '一次交验良品率≥98.5% 且 客诉PPM≤3,000（近12月）', '不满足→质量落选'],
 ['G2', '交付门槛', '近12月准时交货率≥95%', '不满足→交付落选'],
 ['G3', '产能门槛', '可承接产能=设计产能-在手占用≥峰值月需求1,600×1.2=1,920台/月', '不满足→产能落选'],
 ['G4', '财务信用', '资产负债率≤65% 且 无失信被执行人记录', '不满足→财务信用落选'],
]
style_sheet(ws, hdr, rules, [10, 16, 66, 26],
 '棉朵BloomBaby · BB-1000供货能力评估 · 附件05 供货能力评分规则（G1~G4门槛 + S1~S5评分）',
 notes=['判定顺序：按G1→G4顺序过闸，命中首个未通过门槛即归因并停止；全部通过进入评分。落选归因按此口径，分母=3家候选。'])
ws2 = wb.create_sheet('评分维度')
hdr2 = ['维度', '权重', '计分规则']
score_rows = [
 ['S1 产能弹性', '25%', '可承接产能/月：≥2,400(1.5×峰值)→100；≥2,080(1.3×)→85；≥1,920(1.2×)→70；<1,920→0（门槛已保证≥1,920）'],
 ['S2 质量体系', '25%', '良品率(≥99.0→40/≥98.7→30/≥98.5→20/其他→0)+PPM(≤1500→30/≤2500→20/≤3000→10/>3000→0)+来料合格率(≥97→20/≥96→10/其他→0)+CAPA及时率(≥95→10/≥90→5/其他→0)，封顶100'],
 ['S3 交付履约', '20%', '准时率(≥97→50/≥95→35/≥93→20/其他→0)+准时率波动(≤2pp→25/≤5pp→15/>5pp→5)+MOQ灵活度(≤首批10%→25/≤25%→15/>25%→5)，封顶100'],
 ['S4 财务信用', '15%', '负债率(≤55→40/≤60→30/≤65→20/>65→0)+账期(≥60天→30/≥45→20/≥30→10/<30→0)+信用记录(无诉讼失信→30/一般纠纷已和解→15/失信或重大诉讼→0)，封顶100'],
 ['S5 配合度', '15%', '打样周期(≤15天→30/≤30→20/>30→10)+驻场(常驻→25/远程驻场→15/无→5)+系统对接(ERP+EDI→25/仅ERP→15/无→5)+响应速度(≤4h→20/≤24h→10/>24h→5)，封顶100'],
 ['加权总分', '100%', '总分=0.25×S1+0.25×S2+0.20×S3+0.15×S4+0.15×S5，保留1位小数'],
 ['推荐等级', '—', '按总分降序：第1名=主供，第2名=备份，第3名及以后=观察'],
]
style_sheet(ws2, hdr2, score_rows, [14, 8, 100],
 '棉朵BloomBaby · 供货能力评分维度与权重')
wb.save(os.path.join(ATT, '附件05_供货能力评分规则.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '门槛判定'
hdr = ['供应商编码', '供应商名称', 'G1质量', 'G2交付', 'G3产能', 'G4财务信用', '判定', '首个未过门槛', '备注']
data = []
for s in ORDER:
    marks = ['✓' if not any(f[0] == g for f in G[s]['fails']) else '✗' for g in ['G1', 'G2', 'G3', 'G4']]
    data.append([s, CAP[s]['name']] + marks +
                ['通过' if G[s]['passed'] else '淘汰', G[s]['first'] or '—',
                 '；'.join('%s:%s' % (f[0], f[1]) for f in G[s]['fails']) if G[s]['fails'] else '全部门槛通过'])
style_sheet(ws, hdr, data, [11, 14, 9, 9, 9, 12, 9, 12, 56],
 '棉朵BloomBaby · BB-1000供货能力门槛判定（G1~G4，基准日2025-11-01）',
 notes=['口径说明：门槛按G1→G4顺序判定；"首个未过门槛"为归因门槛；备注列列示全部未通过项。'])
ws2 = wb.create_sheet('评分卡')
hdr2 = ['排名', '推荐等级', '供应商编码', '供应商名称', 'S1产能(25%)', 'S2质量(25%)', 'S3交付(20%)', 'S4财务(15%)', 'S5配合(15%)', '加权总分', '关键指标']
data2 = []
for s in CANDS:
    subs = G[s]['subs']
    key = '可承接%d台/月；良品率%.1f%%/PPM%d/准时%.1f%%；负债率%.0f%%/账期%s；打样%d天' % (
        avail_cap(s), QUAL[s]['yield_rate'], QUAL[s]['ppm'], QUAL[s]['otp'],
        FIN[s]['debt'], '60天' if s == 'SUP-C' else ('45天' if s == 'SUP-B' else '30天'), FIN[s]['proto_days'])
    data2.append([G[s]['rank'], G[s]['rec'], s, CAP[s]['name'], subs['C'], subs['Q'], subs['D'], subs['F'], subs['P'],
                  G[s]['total'], key])
style_sheet(ws2, hdr2, data2, [6, 9, 11, 14, 11, 11, 11, 11, 11, 10, 60],
 '棉朵BloomBaby · BB-1000供货能力评分卡（仅通过G1~G4者）',
 notes=['口径说明：总分=0.25×S1+0.25×S2+0.20×S3+0.15×S4+0.15×S5；各维度分档见附件05。'])
ws3 = wb.create_sheet('评估结论与建议')
hdr3 = ['供应商编码', '供应商名称', '判定', '评估结论', '建议']
data3 = []
for s in ORDER:
    if s in CANDS:
        concl = '总分%.1f，%s' % (G[s]['total'], G[s]['rec'])
        if s == CANDS[0]:
            advice = '选定为BB-1000新主供；质量体系最优（S2=%.0f），建议首批%d台全量给付并约定季度审核' % (G[s]['subs']['Q'], PO_QTY)
        else:
            advice = '选定为备份供应商；产能弹性与配合度最优但质量体系（S2=%.0f）有改进空间，建议作为第二供应源并要求质量改进计划' % G[s]['subs']['Q']
        data3.append([s, CAP[s]['name'], '入围-' + G[s]['rec'], concl, advice])
    else:
        data3.append([s, CAP[s]['name'], '淘汰',
                      '首个未过门槛%s；另%s' % (G[s]['first'], '；'.join(f[0] for f in G[s]['fails'][1:]) + '亦未过' if len(G[s]['fails']) > 1 else '仅此一项'),
                      '不进入终评，留档备查；质量/产能改善后可重新评估'])
_m1, _m2 = CANDS[0], CANDS[1]
_concl_note = (f"说明：①主供{CAP[_m1]['name']}总分{G[_m1]['total']:.1f}胜出，核心优势在质量一致性"
               f"（良品率{QUAL[_m1]['yield_rate']:.1f}%/PPM{QUAL[_m1]['ppm']}/CAPA{QUAL[_m1]['capa']:.0f}%）；"
               f"②备份{CAP[_m2]['name']}总分{G[_m2]['total']:.1f}接近，产能弹性（可承接{avail_cap(_m2)}台/月={avail_cap(_m2)/PEAK_QTY:.1f}×峰值）、"
               f"财务信用与配合度全面占优，建议作为双供应源策略的第二来源并推动质量改进；"
               f"③乐贝车业三项门槛未过（质量98.2%/PPM3400、准时率94.5%、可承接产能{avail_cap('SUP-B')}<{CAP_GATE:.0f}），淘汰。")
style_sheet(ws3, hdr3, data3, [11, 14, 12, 50, 56],
 '棉朵BloomBaby · BB-1000供货能力评估结论与建议',
 notes=[_concl_note])
wb.save(os.path.join(DEL, 'BB-1000供应商供货能力评估报告.xlsx'))

# ---------- derived.json ----------
def ser(s):
    c, q, f, g = CAP[s], QUAL[s], FIN[s], G[s]
    return dict(code=s, name=c['name'], prov=c['prov'], design=c['design'], booked=c['booked'],
                avail_cap=avail_cap(s), lines=c['lines'], shifts=c['shifts'], equip=c['equip'], expand=c['expand'],
                yield_rate=q['yield_rate'], ppm=q['ppm'], otp=q['otp'], incoming=q['incoming'], capa=q['capa'],
                audit=q['audit'], incidents=q['incidents'], otp_std=q['otp_std'], moq=q['moq'],
                deliv_cycle=q['deliv_cycle'], note=q['note'],
                rev=f['rev'], margin=f['margin'], debt=f['debt'], terms=f['terms'], credit=f['credit'],
                pay=f['pay'], proto_days=f['proto_days'], onsite=f['onsite'], system=f['system'], resp=f['resp'],
                passed=g['passed'], first=g['first'], fails=[[x[0], x[1]] for x in g['fails']],
                subs=g.get('subs'), total=g.get('total'), rec=g.get('rec'), rank=g.get('rank'))

json.dump(dict(sku=SKU, monthly=MONTHLY, peak_month=PEAK_MONTH, peak_qty=PEAK_QTY,
               h1_total=H1_TOTAL, po_qty=PO_QTY, cap_gate=CAP_GATE,
               gates=dict(yield_rate=YIELD_GATE, ppm=PPM_GATE, otp=OTP_GATE, debt=DEBT_GATE),
               suppliers=[ser(s) for s in ORDER], cands=CANDS),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 打印校验 ============
print('峰值月', PEAK_MONTH, PEAK_QTY, 'H1', H1_TOTAL, '产能门槛', CAP_GATE)
for s in ORDER:
    ac = avail_cap(s)
    print(' ', s, CAP[s]['name'], 'avail=%d' % ac, 'PASS' if G[s]['passed'] else 'FAIL@' + str(G[s]['first']),
          G[s].get('total'), G[s].get('subs'))
print('CANDS:', [(s, G[s]['total'], G[s]['rec']) for s in CANDS])
assert len(CANDS) == 2
print('OK: attachments=%d' % len(os.listdir(ATT)))
