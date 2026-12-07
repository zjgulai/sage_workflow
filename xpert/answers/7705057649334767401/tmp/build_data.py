#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057649334767401 · 销售订单与回款工作流/检查客户信用额度
场景：棉朵BloomBaby 财务法务部信用管理专员，基准日2025-11-01，双11大促前
对12家B2B客户做"下单前信用额度核查"，逐户判定赊销放行/附条件放行/暂停赊销。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算，可由附件复算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ B2B客户主档（附件01 数据源） ============
# (编码, 名称, 国家, 币种, 结算方式, 账期天数, 授信额度, 信用等级, 评级分, 合作年限, 客户经理)
CUSTOMERS = [
 ('C01', 'BabyMart USA 连锁',        '美国',   'USD', '电汇',   30,  180000, 'A', 92, 4.5, 'Lily Chen'),
 ('C02', 'LittleNest Retail',        '美国',   'USD', '电汇',   30,  120000, 'A', 90, 3.0, 'Lily Chen'),
 ('C03', 'Coco&Co Kids 零售',        '美国',   'USD', '电汇',   15,   90000, 'B', 74, 2.0, 'Mike Zhao'),
 ('C04', 'EuroBaby DE 连锁',         '德国',   'EUR', '电汇',   30,  150000, 'A', 91, 3.5, 'Sophie Li'),
 ('C05', 'UK BabyDirect 连锁',       '英国',   'GBP', '电汇',   30,   80000, 'B', 76, 2.5, 'Sophie Li'),
 ('C06', 'Distribu Bebé MX 分销',    '墨西哥', 'MXN', '电汇',   15,  800000, 'A', 89, 2.0, 'Carlos Wu'),
 ('C07', '华东母婴批发',             '中国',   'CNY', '月结',   30,  600000, 'C', 55, 5.0, '王芳'),
 ('C08', '川渝母婴连锁',             '中国',   'CNY', '月结',   30,  400000, 'B', 72, 3.0, '李强'),
 ('C09', 'US Corp Gifting 企业采购', '美国',   'USD', '电汇',   30,   60000, 'B', 70, 1.5, 'Mike Zhao'),
 ('C10', 'BrightStart EU 电商',      '德国',   'EUR', '电汇',   30,  100000, 'C', 58, 1.0, 'Sophie Li'),
 ('C11', 'Pacific Kids Wholesale',   '美国',   'USD', '电汇',   30,  150000, 'A', 88, 2.5, 'Lily Chen'),
 ('C12', 'Nordic Baby Group',        '瑞典',   'EUR', '电汇',   30,   70000, 'B', 71, 1.5, 'Anna Liu'),
]

# ============ 在手订单与应收占用（附件02 数据源） ============
# (编码, 未发货订单占用额, 应收账款余额, 其中逾期应收, 逾期>30天金额, 最近回款日期, DSO天数, 2025年逾期次数, 应收笔数)
OCCUP = {
 'C01': (45000, 62000, 0, 0, '2025-10-18', 28, 0, 4),
 'C02': (30000, 48500, 0, 0, '2025-10-20', 26, 0, 3),
 'C03': (22000, 35000, 8000, 0, '2025-10-05', 34, 2, 5),
 'C04': (40000, 55000, 0, 0, '2025-10-21', 27, 0, 4),
 'C05': (25000, 30000, 0, 0, '2025-10-15', 29, 0, 3),
 'C06': (150000, 320000, 0, 0, '2025-10-19', 31, 0, 6),
 'C07': (120000, 280000, 45000, 38000, '2025-09-28', 52, 4, 7),
 'C08': (60000, 150000, 0, 0, '2025-10-16', 30, 0, 3),
 'C09': (10000, 22000, 3000, 0, '2025-09-30', 33, 1, 2),
 'C10': (35000, 42000, 12000, 12000, '2025-09-20', 58, 3, 4),
 'C11': (55000, 60000, 0, 0, '2025-10-22', 25, 0, 3),
 'C12': (20000, 28000, 0, 0, '2025-10-12', 30, 0, 2),
}

# ============ 双11下单预测（附件03 数据源） ============
# (编码, 预测下单额, 币种, 预计下单日, 主推品类, 预测依据)
ORDERS = {
 'C01': (165000, 'USD', '2025-11-03', '纸尿裤NB系列+婴儿车BB-1000', '双11备货计划+历史大促订单'),
 'C02': (40000,  'USD', '2025-11-04', '奶瓶BF-150+湿巾FW-80', '门店补货计划'),
 'C03': (70000,  'USD', '2025-11-05', '床品BS-4P+洗护BS-300', '大促选品意向'),
 'C04': (50000,  'EUR', '2025-11-03', '婴儿车BB-1000+安全座椅CS-200', '欧洲门店双11备货'),
 'C05': (65000,  'GBP', '2025-11-06', '辅食机FM-02+吸管杯SC-250', '英国站备货计划'),
 'C06': (700000, 'MXN', '2025-11-08', '纸尿裤NB系列+湿巾FW-80', '墨西哥站大促备货'),
 'C07': (550000, 'CNY', '2025-11-04', '全品类年货节组合', '年货节备货计划'),
 'C08': (180000, 'CNY', '2025-11-05', '床品BS-4P+睡袋SW-01', '川渝区域备货'),
 'C09': (25000,  'USD', '2025-11-07', '企业团购礼盒（奶瓶+湿巾）', '企业采购订单意向'),
 'C10': (110000, 'EUR', '2025-11-06', '婴儿车BB-1100+床垫CM-90', '电商大促备货'),
 'C11': (45000,  'USD', '2025-11-04', '纸尿裤NB系列+玩具TK-100', '西海岸仓补货'),
 'C12': (95000,  'EUR', '2025-11-10', '全品类常规补货', '北欧站月度补货'),
}
for c in CUSTOMERS:
    code = c[0]
    assert ORDERS[code][1] == c[3], f'{code} 币种不一致'

# ============ 判定规则（附件04 数据源） ============
# CR-01 可用额度 = 授信额度 − 已占用额度；已占用额度 = 未发货订单占用 + 应收账款余额
# CR-02 基础额度判定：需求≤可用→「额度内」；可用<需求≤授信→「超占用」；需求>授信→「超授信」
# CR-03 A类：额度内+无风险调整 → 全额赊销放行，预付0，账期=原账期
# CR-04 B类：超占用+无风险调整 → 赊销额=可用额度，超出部分(需求−赊销额)×100%预付，账期=原账期
# CR-05 C类风险调整：信用等级C或逾期应收>0 → 赊销部分预付30%；账期=min(原账期,15天)；超占用时超出部分仍100%预付
# CR-06 D类超授信：需求>授信额度 → 不得新增赊销；全额预付放行或拆单须财务总监审批；
#        等级C或逾期应收>0 → 暂停赊销，仅接受100%全款预付，逾期清零前不予恢复赊销额度
# CR-07 审批权限：A类销售总监备案；B类销售总监审批；C类财务总监审批；D类财务总监+CEO双审
# CR-08 口径：各客户币种独立核算；汇总折算按附件04汇率表；基准日2025-11-01
RISK_PREPAY = 0.30          # C类赊销部分预付比例
TERM_CAP = 15               # C类账期上限(天)

FX = {  # 附件04 汇率折算表（以CNY为基准，2025-10均值+公司财务确认）
 'USD': 7.10, 'EUR': 7.80, 'GBP': 9.35, 'MXN': 0.41, 'CNY': 1.00,
}

# ============ 判定计算 ============
def judge(code):
    c = next(x for x in CUSTOMERS if x[0] == code)
    grade, limit, term = c[7], c[6], c[5]
    unshipped, ar, overdue = OCCUP[code][0], OCCUP[code][1], OCCUP[code][2]
    used = unshipped + ar                       # 已占用额度
    avail = limit - used                        # 可用额度
    demand, ccy = ORDERS[code][0], ORDERS[code][1]
    risky = (grade == 'C') or (overdue > 0)     # CR-05 风险调整触发
    if demand <= avail:
        base = '额度内'
    elif demand <= limit:
        base = '超占用'
    else:
        base = '超授信'
    # 判定类别
    if base == '额度内' and not risky:
        cat = 'A'; credit_amt = demand; prepay = 0.0; eff_term = term; approver = '销售总监备案'
    elif base == '额度内' and risky:
        cat = 'C'; credit_amt = demand
        prepay = round(demand * RISK_PREPAY, 2); eff_term = min(term, TERM_CAP); approver = '财务总监审批'
    elif base == '超占用' and not risky:
        cat = 'B'; credit_amt = avail
        prepay = round(demand - avail, 2); eff_term = term; approver = '销售总监审批'
    elif base == '超占用' and risky:
        cat = 'C'; credit_amt = avail
        prepay = round((demand - avail) + avail * RISK_PREPAY, 2); eff_term = min(term, TERM_CAP); approver = '财务总监审批'
    else:  # 超授信
        cat = 'D'; credit_amt = 0.0; prepay = float(demand); eff_term = 0; approver = '财务总监+CEO双审'
    return dict(code=code, name=c[1], country=c[2], ccy=ccy, term_days=term,
                limit=limit, used=used, avail=avail, demand=demand, base=base,
                risky=risky, grade=grade, overdue=overdue, unshipped=unshipped, ar=ar,
                cat=cat, credit_amt=credit_amt, prepay=prepay, eff_term=eff_term,
                approver=approver, last_pay=OCCUP[code][4], dso=OCCUP[code][5],
                overdue_cnt=OCCUP[code][6], ar_cnt=OCCUP[code][7])

RESULTS = {c[0]: judge(c[0]) for c in CUSTOMERS}

# 汇总（折算CNY与USD）
def to_cny(amount, ccy): return amount * FX[ccy]
def to_usd(amount, ccy): return to_cny(amount, ccy) / FX['USD']
summary = dict(
    total=len(CUSTOMERS),
    by_cat={k: sum(1 for r in RESULTS.values() if r['cat'] == k) for k in 'ABCD'},
    demand_cny=round(sum(to_cny(r['demand'], r['ccy']) for r in RESULTS.values()), 2),
    credit_cny=round(sum(to_cny(r['credit_amt'], r['ccy']) for r in RESULTS.values()), 2),
    prepay_cny=round(sum(to_cny(r['prepay'], r['ccy']) for r in RESULTS.values()), 2),
    prepay_usd=round(sum(to_usd(r['prepay'], r['ccy']) for r in RESULTS.values()), 2),
    risky_cnt=sum(1 for r in RESULTS.values() if r['risky']),
)
print('判定汇总:', summary)
for r in RESULTS.values():
    print(r['code'], r['base'], r['cat'], '可用', r['avail'], '需求', r['demand'],
          '赊销', r['credit_amt'], '预付', r['prepay'])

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

CAT_NAME = {'A': 'A类·全额赊销放行', 'B': 'B类·部分预付放行', 'C': 'C类·附条件放行', 'D': 'D类·暂停赊销'}
BASE_NAME = {'额度内': '额度内', '超占用': '超占用', '超授信': '超授信'}

# ---------- 附件01 B2B客户主档 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主档'
hdr = ['客户编码', '客户名称', '国家/地区', '结算币种', '结算方式', '账期(天)',
       '授信额度(原币)', '信用等级', '评级分', '合作年限(年)', '客户经理', '客户类型']
CTYPE = {'C01': '连锁零售', 'C02': '连锁零售', 'C03': '连锁零售', 'C04': '连锁零售',
         'C05': '连锁零售', 'C06': '分销商', 'C07': '经销商', 'C08': '连锁零售',
         'C09': '企业采购', 'C10': '电商B2B', 'C11': '批发商', 'C12': '连锁零售'}
data = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[9], c[10], CTYPE[c[0]]]
        for c in CUSTOMERS]
style_sheet(ws, hdr, data, [10, 26, 10, 10, 10, 10, 14, 10, 8, 12, 12, 12],
 '棉朵BloomBaby · 财务法务部 · 附件01 B2B客户主档（基准日2025-11-01）',
 notes=['口径说明：①授信额度为原币口径（USD/EUR/GBP/MXN/CNY各自独立核算，不跨币种合并）；②信用等级A/B/C由年度信用评审确定（A≥85分/B 60~84/C<60），评级分为评审加权得分；③账期天数=自发货提单日/出库日起算的约定回款天数，月结30天按30天计；④客户类型用于审批权限与额度政策适用，不改变本次核查规则。'])
wb.save(os.path.join(ATT, '附件01_B2B客户主档.xlsx'))

# ---------- 附件02 在手订单与应收占用 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '占用与应收'
hdr = ['客户编码', '未发货订单占用额(原币)', '应收账款余额(原币)', '其中逾期应收(原币)',
       '逾期>30天金额(原币)', '最近回款日期', 'DSO天数', '2025年逾期次数', '应收笔数', '数据截止']
data = []
for c in CUSTOMERS:
    code = c[0]; o = OCCUP[code]
    data.append([code, o[0], o[1], o[2], o[3], o[4], o[5], o[6], o[7], '2025-10-31'])
style_sheet(ws, hdr, data, [10, 18, 18, 16, 18, 12, 10, 14, 10, 12],
 '棉朵BloomBaby · 附件02 在手订单与应收占用（基准日2025-11-01，占用数据截至2025-10-31）',
 notes=['口径说明：①未发货订单占用=已确认PO/销售订单中尚未出库部分的订单金额，按售价口径计入额度占用；②应收账款余额=已发货未回款金额（含逾期部分）；③其中逾期应收=超过约定账期未回款金额，逾期>30天金额为其中超期最深部分；④DSO=2025年1~10月平均应收周转天数；⑤已占用额度=未发货订单占用+应收账款余额（CR-01）。'])
wb.save(os.path.join(ATT, '附件02_在手订单与应收占用.xlsx'))

# ---------- 附件03 双11下单预测 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '下单预测'
hdr = ['客户编码', '双11预测下单额(原币)', '币种', '预计下单日', '主推品类', '预测依据']
data = [[code, ORDERS[code][0], ORDERS[code][1], ORDERS[code][2], ORDERS[code][3], ORDERS[code][4]]
        for code in [c[0] for c in CUSTOMERS]]
data.append(['合计', '—', '—', '—', '—', '分币种合计见"分币种汇总"页'])
style_sheet(ws, hdr, data, [10, 20, 8, 12, 34, 30],
 '棉朵BloomBaby · 附件03 双11下单预测（销售运营中心2025-10-28版）',
 notes=['口径说明：①预测下单额为客户双11期间（2025-11-01~11-21）预计新增订单总额，含已沟通意向单；②预计下单日为客户计划下单的最早日期，全部在基准日之后；③金额为税前订单金额（FOB/批发口径），不含运费与税费；④预测依据来自客户采购计划与历史大促订单外推，最终以实际PO为准。'])
ws2 = wb.create_sheet('分币种汇总')
hdr2 = ['币种', '预测下单额合计', '折算CNY(万元)', '折算USD(万元)']
data2 = []
for ccy in ['USD', 'EUR', 'GBP', 'MXN', 'CNY']:
    amt = sum(ORDERS[c[0]][0] for c in CUSTOMERS if ORDERS[c[0]][1] == ccy)
    data2.append([ccy, amt, round(to_cny(amt, ccy)/10000, 2), round(to_usd(amt, ccy)/10000, 2)])
tot_cny = sum(to_cny(ORDERS[c[0]][0], ORDERS[c[0]][1]) for c in CUSTOMERS)
data2.append(['合计(折USD)', '—', round(tot_cny/10000, 2), round(tot_cny/FX['USD']/10000, 2)])
style_sheet(ws2, hdr2, data2, [14, 18, 16, 16],
 '棉朵BloomBaby · 双11预测分币种汇总',
 notes=['口径说明：折算汇率见附件04汇率折算表（USD/CNY 7.10、EUR/CNY 7.80、GBP/CNY 9.35、MXN/CNY 0.41）；分币种核算不跨币种加总，折算仅供汇总参考。'])
wb.save(os.path.join(ATT, '附件03_双11下单预测.xlsx'))

# ---------- 附件04 信用管理办法与判定规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '信用判定规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
 ['CR-01', '可用额度公式', '可用额度 = 授信额度 − 已占用额度；已占用额度 = 未发货订单占用额 + 应收账款余额（含逾期部分）。已占用额度与应收数据以附件02为准，授信额度以附件01为准。'],
 ['CR-02', '基础额度判定', '将双11预测下单额（附件03）与可用额度/授信额度比较：需求≤可用额度→「额度内」；可用额度<需求≤授信额度→「超占用」；需求>授信额度→「超授信」。'],
 ['CR-03', 'A类·全额赊销放行', '适用：基础判定=「额度内」且无风险调整触发。处理：全额赊销放行，预付比例0%，账期=原约定账期，审批=销售总监备案。'],
 ['CR-04', 'B类·部分预付放行', '适用：基础判定=「超占用」且无风险调整触发。处理：赊销额=可用额度；超出部分（预测下单额−赊销额）×100%须预付后发货；赊销部分按原账期结算，账期=原约定账期，审批=销售总监审批。'],
 ['CR-05', 'C类·附条件放行（风险调整）', '触发条件：信用等级=C，或逾期应收>0（附件01/02）。处理：赊销部分预付比例=30%；账期=min(原账期,15天)；若同时为「超占用」，超出部分仍按100%预付（预付合计=超出部分+赊销额×30%）；若「额度内」，预付合计=预测下单额×30%；审批=财务总监审批。'],
 ['CR-06', 'D类·暂停赊销（超授信）', '适用：基础判定=「超授信」（预测下单额>授信额度）。处理：不得新增赊销额度；客户可选①全额预付放行；②申请额度上调/拆单，须财务总监+CEO双审。若客户同时触发CR-05风险调整（等级C或逾期应收>0），一律按「暂停赊销，仅接受100%全款预付，逾期应收清零前不予恢复赊销额度」执行。'],
 ['CR-07', '审批权限矩阵', 'A类→销售总监备案（系统自动放行）；B类→销售总监审批；C类→财务总监审批；D类→财务总监+CEO双审（风控委员会记录）。审批时限：接单前完成，逾期未审订单不得发货。'],
 ['CR-08', '数据口径与基准', '①各客户币种独立核算，额度比较不跨币种；②汇总折算统一用本附件汇率表；③核查基准日=2025-11-01，占用与应收数据截至2025-10-31；④信用等级与评级分以附件01年度评审结果为准，本次核查不重评等级。'],
]
style_sheet(ws, hdr, rules, [10, 20, 100],
 '棉朵BloomBaby · 财务法务部 · 附件04 信用管理办法与判定规则（2025版，双11适用）',
 notes=['口径说明：①本办法为公司级信用规则，订单级核查严格按CR-01~08执行，不得自定义阈值；②「预付」指客户在发货/出库前须支付的款项比例，预付到账后方可安排履约；③账期自发货提单日/出库日起算。'])
ws2 = wb.create_sheet('汇率折算表')
hdr2 = ['币种', '对CNY汇率', '对USD折算系数', '适用说明']
data2 = [
 ['USD', '7.10', '1.0000', '美元为外销主结算币种'],
 ['EUR', '7.80', '1.0986', '=7.80/7.10，欧元区结算'],
 ['GBP', '9.35', '1.3169', '=9.35/7.10，英国站结算'],
 ['MXN', '0.41', '0.0577', '=0.41/7.10，墨西哥站结算'],
 ['CNY', '1.00', '0.1408', '=1/7.10，境内结算'],
]
style_sheet(ws2, hdr2, data2, [10, 14, 16, 40],
 '棉朵BloomBaby · 附件04 汇率折算表（2025-10均值，公司财务确认）',
 notes=['口径说明：①汇率为2025年10月平均值，公司财务部2025-10-31确认；②核查判定按各客户原币执行，折算仅用于跨客户汇总与管理报表。'])
ws3 = wb.create_sheet('判定矩阵速查')
hdr3 = ['基础判定', '风险调整', '判定类别', '赊销额', '预付规则', '账期', '审批']
data3 = [
 ['额度内', '无', 'A类', '预测下单额', '0%', '原账期', '销售总监备案'],
 ['额度内', '有(C级或逾期>0)', 'C类', '预测下单额', '下单额×30%', 'min(原账期,15天)', '财务总监审批'],
 ['超占用', '无', 'B类', '可用额度', '(下单额−可用额度)×100%', '原账期', '销售总监审批'],
 ['超占用', '有(C级或逾期>0)', 'C类', '可用额度', '(下单额−可用额度)+(可用额度×30%)', 'min(原账期,15天)', '财务总监审批'],
 ['超授信', '无', 'D类', '0', '全额预付或拆单(财务总监+CEO双审)', '—', '财务总监+CEO双审'],
 ['超授信', '有(C级或逾期>0)', 'D类', '0', '仅接受100%全款预付，逾期清零前不恢复赊销', '—', '财务总监+CEO双审'],
]
style_sheet(ws3, hdr3, data3, [10, 22, 8, 14, 44, 18, 18],
 '棉朵BloomBaby · 附件04 判定矩阵速查（CR-02~CR-07汇总）',
 notes=['口径说明：本表为CR-01~CR-07的速查汇总，与规则正文冲突时以规则正文为准。'])
wb.save(os.path.join(ATT, '附件04_信用管理办法与判定规则.xlsx'))

# ---------- 附件05 审批流程与权限 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批权限矩阵'
hdr = ['判定类别', '审批层级', '审批人', '时限要求', '放行条件', '备注']
data = [
 ['A类·全额赊销放行', '备案制', '销售总监', '接单前完成备案', '可用额度≥预测下单额且无风险触发', '系统自动生成放行单，销售总监24小时内备案'],
 ['B类·部分预付放行', '单级审批', '销售总监', '接单前完成审批', '超出部分预付到账后方可发货', '预付发票与回款水单须随订单归档'],
 ['C类·附条件放行', '单级审批', '财务总监', '接单前完成审批', '赊销部分30%预付+超出部分100%预付到账后发货', '附条件订单进入月度信用观察清单'],
 ['D类·暂停赊销', '双审', '财务总监+CEO', '接单前完成双审', '全额预付到账，或额度上调审批通过', '逾期清零前不恢复赊销额度（CR-06）'],
]
style_sheet(ws, hdr, data, [22, 10, 18, 18, 44, 34],
 '棉朵BloomBaby · 附件05 双11订单审批流程与权限（财务法务部+海外运营中心）',
 notes=['口径说明：①本表为审批执行口径，与附件04 CR-07权限矩阵一致；②「接单前」指客户PO确认/销售订单创建前完成审批；③预付到账凭证（水单/支付记录）为放行必要附件，缺凭证不得安排发货。'])
ws2 = wb.create_sheet('核查工作流程')
hdr2 = ['步骤', '工作内容', '责任人', '时限']
data2 = [
 [1, '导出客户主档/占用应收/下单预测三表（附件01~03）', '信用专员', '2025-11-01当日'],
 [2, '按CR-01计算可用额度，按CR-02判定基础额度档位', '信用专员', '2025-11-01当日'],
 [3, '按CR-05判定风险调整触发，匹配判定类别A/B/C/D', '信用专员', '2025-11-01当日'],
 [4, '输出逐户判定结果与预付金额，提交审批（附件05权限）', '信用专员→审批人', '2025-11-02前'],
 [5, '审批结果回写订单系统，预付客户催收到账凭证', '销售运营+财务', '接单前'],
 [6, '汇总核查结论，输出《双11 B2B客户信用额度核查与放行审批建议表》', '信用专员', '2025-11-03前'],
]
style_sheet(ws2, hdr2, data2, [6, 52, 18, 16],
 '棉朵BloomBaby · 双11信用核查工作流程（SOP-CREDIT-2025-11）',
 notes=['口径说明：本流程为双11专项核查流程；常规月度信用复核按年度信用评审流程执行，不在本次射程。'])
wb.save(os.path.join(ATT, '附件05_审批流程与权限.xlsx'))

# ---------- deliverable: 双11 B2B客户信用额度核查与放行审批建议表 ----------
wb = openpyxl.Workbook()
# Sheet1 核查结论汇总
ws = wb.active; ws.title = '核查结论汇总'
hdr = ['判定类别', '客户数', '判定口径', '预付要求', '账期要求', '审批层级']
data = [
 ['A类·全额赊销放行', summary['by_cat']['A'], '可用额度≥预测下单额且无风险调整', '预付0%', '原约定账期', '销售总监备案'],
 ['B类·部分预付放行', summary['by_cat']['B'], '可用额度<预测下单额≤授信额度且无风险调整', '超出可用额度部分×100%预付', '原约定账期', '销售总监审批'],
 ['C类·附条件放行', summary['by_cat']['C'], '信用等级C或逾期应收>0（含额度内与超占用）', '赊销部分×30%预付+超出部分×100%预付', 'min(原账期,15天)', '财务总监审批'],
 ['D类·暂停赊销', summary['by_cat']['D'], '预测下单额>授信额度', '全额预付放行或拆单/额度上调双审；高风险客户仅接受全款预付', '—', '财务总监+CEO双审'],
 ['合计', summary['total'], '—', '—', '—', '—'],
]
style_sheet(ws, hdr, data, [24, 10, 46, 40, 24, 20],
 '棉朵BloomBaby · 双11 B2B客户信用额度核查与放行审批建议表（基准日2025-11-01）',
 notes=[f'核查口径：CR-01~08（附件04）；客户12家；风险触发客户{summary["risky_cnt"]}家；'
        f'预测下单额合计折CNY {summary["demand_cny"]/10000:.2f}万元 / 折USD {summary["demand_cny"]/FX["USD"]/10000:.2f}万元；'
        f'预计预付回款合计折CNY {summary["prepay_cny"]/10000:.2f}万元 / 折USD {summary["prepay_usd"]:.2f}万美元。'])
# Sheet2 逐户判定明细
ws2 = wb.create_sheet('逐户判定明细')
hdr2 = ['客户编码', '客户名称', '币种', '授信额度', '已占用额度', '可用额度',
        '预测下单额', '基础判定', '风险触发', '判定类别', '赊销额度', '预付金额',
        '账期(天)', '审批层级', '处置建议']
SUG = {
 'A': '额度内，全额赊销放行，按原账期回款；纳入双11正常履约。',
 'B': '超占用：可用额度内赊销+超出部分100%预付；预付到账后按原账期结算赊销部分。',
 'C': '附条件：赊销部分预付30%+超出部分100%预付；账期收紧至≤15天；列入月度信用观察清单。',
 'D': '暂停赊销：仅接受全额预付放行；或申请额度上调/拆单（财务总监+CEO双审）；逾期清零前不恢复赊销。',
}
data2 = []
for r in [RESULTS[c[0]] for c in CUSTOMERS]:
    data2.append([r['code'], r['name'], r['ccy'], r['limit'], r['used'], r['avail'],
                  r['demand'], r['base'], '是' if r['risky'] else '否', r['cat'],
                  r['credit_amt'], r['prepay'], r['eff_term'], r['approver'], SUG[r['cat']]])
style_sheet(ws2, hdr2, data2, [10, 24, 8, 13, 13, 13, 13, 10, 10, 10, 13, 13, 10, 18, 52],
 '棉朵BloomBaby · 逐户判定明细（金额均为原币）',
 notes=['口径说明：①已占用额度=未发货订单占用+应收账款余额（CR-01）；②可用额度=授信额度−已占用额度；③基础判定按CR-02三档划分；④风险触发=信用等级C或逾期应收>0（CR-05）；⑤预付金额=超出部分×100%+赊销部分×30%（C类）或超出部分×100%（B类）或全额（D类）；⑥账期(天)为核查后执行账期，D类无赊销故记0/—。'])
# Sheet3 分币种汇总
ws3 = wb.create_sheet('分币种汇总')
hdr3 = ['币种', '客户数', '预测下单额', '赊销额度合计', '预付金额合计', '折算CNY(万元)', '折算USD(万元)']
data3 = []
for ccy in ['USD', 'EUR', 'GBP', 'MXN', 'CNY']:
    rs = [r for r in RESULTS.values() if r['ccy'] == ccy]
    dem = sum(r['demand'] for r in rs); cred = sum(r['credit_amt'] for r in rs); pre = sum(r['prepay'] for r in rs)
    cny = to_cny(dem, ccy); pre_cny = to_cny(pre, ccy)
    data3.append([ccy, len(rs), dem, cred, pre, round(pre_cny/10000, 2), round(to_usd(pre, ccy)/10000, 2)])
data3.append(['合计', 12, '—', '—', '—', round(summary['prepay_cny']/10000, 2), round(summary['prepay_usd']/10000, 2)])
style_sheet(ws3, hdr3, data3, [8, 8, 14, 15, 15, 16, 16],
 '棉朵BloomBaby · 分币种汇总（金额为原币；折算列为预付金额）',
 notes=['口径说明：分币种核算不跨币种加总；折算汇率见附件04汇率折算表；合计行折算列为全部客户预付金额折CNY/USD。'])
# Sheet4 规则与口径说明
ws4 = wb.create_sheet('规则与口径说明')
hdr4 = ['项目', '说明']
data4 = [
 ['核查基准日', '2025-11-01；占用与应收数据截至2025-10-31'],
 ['核查范围', '12家B2B客户（附件01）；双11预测下单额合计见附件03分币种汇总'],
 ['判定依据', '附件04信用管理办法CR-01~08；附件05审批权限矩阵'],
 ['关键公式', '可用额度=授信额度−(未发货订单占用+应收账款余额)；基础判定三档：额度内/超占用/超授信'],
 ['风险调整', '信用等级C或逾期应收>0触发CR-05：赊销部分预付30%、账期≤15天'],
 ['超授信处理', 'CR-06：不得新增赊销；全额预付或拆单双审；高风险客户仅接受全款预付'],
 ['审批时限', '接单前完成审批；预付到账凭证为发货必要附件'],
 ['数据局限', '①预测下单额为意向口径，实际PO可能偏差；②信用等级沿用年度评审，本次不重评；③汇率为2025-10均值，结算日汇率差异自担'],
]
style_sheet(ws4, hdr4, data4, [16, 100],
 '棉朵BloomBaby · 核查规则与口径说明',
 notes=['本页为报告口径声明，供审计与复核引用。'])
wb.save(os.path.join(DEL, '双11_B2B客户信用额度核查与放行审批建议表.xlsx'))

# ---------- derived.json ----------
derived = dict(
    customers=[dict(code=c[0], name=c[1], country=c[2], ccy=c[3], term=c[5],
                    limit=c[6], grade=c[7], score=c[8], years=c[9], mgr=c[10])
               for c in CUSTOMERS],
    occup={k: dict(unshipped=v[0], ar=v[1], overdue=v[2], overdue30=v[3],
                  last_pay=v[4], dso=v[5], overdue_cnt=v[6], ar_cnt=v[7])
           for k, v in OCCUP.items()},
    orders={k: dict(demand=v[0], ccy=v[1], order_date=v[2], category=v[3], basis=v[4])
            for k, v in ORDERS.items()},
    results=[{k: (round(v, 2) if isinstance(v, float) else v) for k, v in r.items()}
             for r in (RESULTS[c[0]] for c in CUSTOMERS)],
    rules=dict(risk_prepay=RISK_PREPAY, term_cap=TERM_CAP, fx=FX),
    summary=summary,
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
