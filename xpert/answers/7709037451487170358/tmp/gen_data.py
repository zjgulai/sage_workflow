#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037451487170358 销售订单与回款工作流 > 创建销售订单草稿（P1，meta_hit=true）
场景：棉朵BloomBaby 加盟门店常规补货订单草稿（门店进货客户·CNY·Net-30账期）。
  与同 s3 姊妹题 T5（7709037484982898486 大促备货：峰值MOQ/库存预占）刻意差异化：
  本题=常规月度补货，申请14行→有效10行剔除4行（价目版本下架×2/MOQ×1/实时库存×1），
  折扣阶梯按折前货值≥7万→8%，城配配送费=毛重×2元/kg，价税分离税费测算（货值13%/运费9%），
  信用校验=在途应收168,400+本单68,593≤额度250,000（余量13,007），Net-30账期全额回款。
  与参考题 7705056267165486857（跨境B2B·USD·DDP Hamburg·定金+尾款）差异：
  本题=国内加盟门店·CNY·含税价目·账期Net-30·价目版本匹配（Q3申请参考价→Q4生效价）。
输入：附件01销售订单规则与字段要求、附件02门店补货申请单、附件03门店进货价目表
  MD-RP-2025Q4（含已失效Q3版对照）、附件04客户信用与实时库存快照、附件05费用与结算参数。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037451487170358")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

def D(x): return Decimal(str(x))
def r2(x): return D(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)


# ============ 客户与申请常量 ============
CUST = dict(
    code='FM-3107',
    entity='杭州禾苗母婴用品有限公司',
    store='棉朵BloomBaby·杭州湖滨银泰店',
    level='B级加盟客户',
    since='2024-06',
    credit_limit=D('250000.00'),
    credit_out=D('168400.00'),   # 在途应收（SO-2025-1058尾款98,200 + SO-2025-1072货款70,200）
)
REQ_NO = 'RP-2025-1107-006'
REQ_DATE = date(2025, 11, 7)
BASE_DT = date(2025, 11, 10)          # 下单/基准日（周一）
EXPECT_ARRIVE = date(2025, 11, 21)    # 客户期望到店日
ORDER_NO = 'SO-2025-1110-001'
PL_VER = 'MD-RP-2025Q4'
PL_VALID = '2025-10-15~2026-01-14'
PL_OLD = 'MD-RP-2025Q3'
PL_OLD_VALID = '2025-07-01~2025-10-14'

# ============ 价目表：Q4生效版（sku, 名称, Q4含税单价¥, MOQ件, 单位重量kg） ============
# (sku, 名称, q4价, moq, 重量kg, q3参考价或None)
PL4 = [
    ('NB-DB01', '纸尿裤日用NB(30片)',      D('58.00'), 50,  D('0.42'), D('55.00')),
    ('NB-DB02', '纸尿裤夜用NB+(30片)',     D('66.00'), 50,  D('0.45'), D('62.00')),
    ('NB-Pull', '拉拉裤NB(28片)',          D('72.00'), 50,  D('0.48'), D('68.00')),
    ('MF-900',  '三段奶粉900g',            D('168.00'),20,  D('1.05'), D('162.00')),
    ('MF-800',  '二段奶粉800g',            D('152.00'),20,  D('0.92'), D('148.00')),
    ('FF-RICE', '婴儿米粉(桶装400g)',      D('46.00'), 30,  D('0.55'), D('44.00')),
    ('FF-OAT',  '燕麦米粉(袋装350g)',      D('42.00'), 30,  D('0.50'), D('40.00')),
    ('FF-JUICE','果泥吸吸乐(90g×4袋)',    D('34.00'), 40,  D('0.36'), None),       # Q4新增
    ('CL-WIPES','婴儿湿巾80抽',            D('24.00'), 100, D('0.35'), D('22.00')),
    ('CL-LOTION','婴儿润肤乳200ml',        D('29.00'), 50,  D('0.28'), D('28.00')),
    ('CL-BODY','婴儿洗发沐浴二合一300ml',  D('32.00'), 50,  D('0.30'), D('30.00')),
    ('TY-RATTLE','新生儿摇铃',             D('45.00'), 30,  D('0.35'), D('43.00')),
    ('TR-CUP',  '学饮杯350ml',             D('35.00'), 30,  D('0.22'), D('33.00')),
    ('TR-BOX',  '收纳整理箱(大号)',        D('58.00'), 20,  D('1.15'), None),       # Q4新增
]
PL4D = {p[0]: p for p in PL4}
# Q3已失效版（申请单参考价来源）：含Q4下架SKU FF-BANANA/TY-TEETHER
PL3 = {p[0]: p[5] for p in PL4 if p[5] is not None}
PL3['FF-BANANA'] = D('36.00')   # 香蕉泥(6袋) Q3有Q4下架
PL3['TY-TEETHER'] = D('26.00')  # 宝牙磨牙棒3支装 Q3有Q4下架

# ============ 申请单14行：sku, 申请数量（参考单价=Q3版，见附件02） ============
REQ = [
    ('NB-DB01', 300), ('NB-DB02', 200), ('NB-Pull', 60), ('MF-900', 60),
    ('MF-800', 40), ('FF-RICE', 90), ('FF-BANANA', 80), ('FF-OAT', 25),
    ('CL-WIPES', 400), ('CL-LOTION', 120), ('CL-BODY', 280), ('TY-TEETHER', 50),
    ('TY-RATTLE', 40), ('TR-CUP', 90),
]
REQ_NAME = {
    'NB-DB01': '纸尿裤日用NB(30片)', 'NB-DB02': '纸尿裤夜用NB+(30片)',
    'NB-Pull': '拉拉裤NB(28片)', 'MF-900': '三段奶粉900g', 'MF-800': '二段奶粉800g',
    'FF-RICE': '婴儿米粉(桶装400g)', 'FF-BANANA': '香蕉泥(6袋)', 'FF-OAT': '燕麦米粉(袋装350g)',
    'CL-WIPES': '婴儿湿巾80抽', 'CL-LOTION': '婴儿润肤乳200ml',
    'CL-BODY': '婴儿洗发沐浴二合一300ml', 'TY-TEETHER': '宝宝磨牙棒3支装',
    'TY-RATTLE': '新生儿摇铃', 'TR-CUP': '学饮杯350ml',
}
STOCK = {  # 可用库存（2025-11-10，现货-已承诺在途订单占用）
    'NB-DB01': 2400, 'NB-DB02': 1800, 'NB-Pull': 900, 'MF-900': 400, 'MF-800': 350,
    'FF-RICE': 600, 'FF-OAT': 300, 'FF-JUICE': 450, 'CL-WIPES': 5000, 'CL-LOTION': 1500,
    'CL-BODY': 250, 'TY-RATTLE': 800, 'TR-CUP': 1200, 'TR-BOX': 260,
    'FF-BANANA': '-', 'TY-TEETHER': '-',
}

# ============ 费用与账期参数 ============
FREIGHT_PER_KG = D('2.00'); FREIGHT_MIN = D('60.00')
VAT_GOODS = D('0.13'); VAT_LOGI = D('0.09')
NET_DAYS = 30

def workday_add(d, n):
    step = 1 if n >= 0 else -1
    for _ in range(abs(n)):
        d += timedelta(days=step)
        while d.weekday() >= 5:
            d += timedelta(days=step)
    return d

# 时效推导：确认=下单后第2个工作日；发货=确认后第3个工作日；到店=发货后3个自然日；账期到期=签收验收次日+30
CONFIRM_DT = workday_add(BASE_DT, 2)
SHIP_DT = workday_add(CONFIRM_DT, 3)
ARRIVE_DT = SHIP_DT + timedelta(days=3)
ACCEPT_NEXT = ARRIVE_DT + timedelta(days=1)
DUE_DT = ACCEPT_NEXT + timedelta(days=NET_DAYS)

# ============ 计算：逐行有效性筛选 ============
lines, excl = [], []
for sku, qty in REQ:
    if sku not in PL4D:
        excl.append((sku, qty, f'{sku}不在{PL_VER}生效价目表内（{PL_OLD}版有售，本期已下架调出）'))
        continue
    _, _, price, moq, wt, _ = PL4D[sku]
    if qty < int(moq):
        excl.append((sku, qty, f'申请数量{qty}低于{PL_VER}版MOQ {int(moq)}'))
        continue
    if STOCK.get(sku, 0) != '-' and STOCK.get(sku, 0) < qty:
        excl.append((sku, qty, f'可用库存{STOCK.get(sku,0)}（现货-在途占用）不足以满足申请{qty}'))
        continue
    amt = r2(D(price) * qty)
    lines.append(dict(sku=sku, name=PL4D[sku][1], qty=qty, unit=D(price),
                      amt=amt, wt=PL4D[sku][4], moq=int(moq)))

gross_val = r2(sum(l['amt'] for l in lines))
# 折扣阶梯：≥70,000→8%, ≥40,000→5%, ≥20,000→3%, <20,000→0%
if gross_val >= 70000: rate = D('0.08')
elif gross_val >= 40000: rate = D('0.05')
elif gross_val >= 20000: rate = D('0.03')
else: rate = D('0')
disc = r2(gross_val * rate); net_val = r2(gross_val - disc)
kg = r2(sum(D(l['qty']) * l['wt'] for l in lines))
freight = r2(max(kg * FREIGHT_PER_KG, FREIGHT_MIN))
total_pay = r2(net_val + freight)
tax_goods = r2(net_val * VAT_GOODS / (1 + VAT_GOODS))   # 含税反算：×13/113
tax_logi = r2(freight * VAT_LOGI / (1 + VAT_LOGI))     # ×9/109
exposure = r2(CUST['credit_out'] + total_pay)
usage = r2(exposure / CUST['credit_limit'] * 100)
margin = r2(CUST['credit_limit'] - exposure)

print('Q4 SKUs:', len(PL4), '| REQ rows:', len(REQ), '| valid:', len(lines), '| excl:', len(excl))
print('gross', gross_val, 'rate', rate, 'disc', disc, 'net', net_val)
print('kg', kg, 'freight', freight, 'tax_goods', tax_goods, 'tax_logi', tax_logi)
print('total_pay', total_pay, 'exposure', exposure, 'margin', margin, 'usage%', usage)
print('dates confirm/ship/arrive/accept_next/due:', CONFIRM_DT, SHIP_DT, ARRIVE_DT, ACCEPT_NEXT, DUE_DT)
print('excl:', excl)
assert exposure <= CUST['credit_limit'], 'credit exceed!'
assert ARRIVE_DT <= EXPECT_ARRIVE, 'arrive late!'

# =====================================================
# 附件01 销售订单规则与字段要求
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单规则'
rows = [
 ['订单类型', '加盟门店常规补货订单（B端门店进货，棉朵BloomBaby供应链中心发货）；本任务产出为"草稿"，未确认前不占用库存与信用额度'],
 ['适用价目表', f'{PL_VER}门店进货价目表（有效期{PL_VALID}，币种CNY）；进货单价为含税价（已含13%增值税）；配送费为含税价（物流服务9%增值税已含）。历史版{PL_OLD}（{PL_OLD_VALID}）已失效，仅作申请单参考价对照，不得用于计价'],
 ['有效行条件', '①SKU在'+PL_VER+'生效价目表内；②申请数量≥该SKU的'+PL_VER+'版MOQ；③可用库存≥申请数量（可用库存=现货-已承诺在途订单占用，基准日'+str(BASE_DT)+'）；④下单日在价目表有效期内。任一不满足→剔除并在"剔除说明"列明原因'],
 ['价目版本口径', '申请单"参考单价"列为生成申请单时'+PL_OLD+'版价格，仅供版本比对；草稿单价一律取'+PL_VER+'生效价。'+PL_VER+'调价SKU按新价计价，并在"校验与剔除说明"标注"版本调价"；'+PL_OLD+'有而'+PL_VER+'无的SKU一律剔除'],
 ['折扣阶梯', '按"折前货值=Σ(有效行数量×'+PL_VER+'含税进货单价)"取最高适用档：≥¥70,000→8%；≥¥40,000→5%；≥¥20,000→3%；<¥20,000→0%。折扣额=折前货值×档率，四舍五入至0.01元；折后货值=折前货值-折扣额'],
 ['门店配送费', '城配仓→门店：配送费=计费毛重kg×¥2.00/kg，最低消费¥60.00；毛重=Σ(有效行数量×单位重量kg)；结果四舍五入至0.01元；含税（物流服务9%增值税已含）'],
 ['税费测算', '价税分离测算列示（不重复加计）：货值税额=折后货值×13/113（含税额反算）；运费税额=配送费×9/109；进货价与运费均为含税价，税额仅作测算备查'],
 ['订单应付合计', '订单应付合计¥ = 折后货值 + 门店配送费（均为含税口径）'],
 ['账期条款', 'B级加盟客户Net-30账期：全款于门店签收验收次日起30个自然日内付清；增值税专用发票随货同行；未获批账期的客户须发货前预付100%'],
 ['信用校验', '下单前校验：客户"在途应收¥ + 本单应付合计¥ ≤ 信用额度¥"；超限则草稿标记"待审批"且不得提交确认；本客户额度¥250,000.00、在途应收¥168,400.00（截至'+str(BASE_DT)+'）'],
 ['时效', '预计确认日=下单后第2个工作日；预计发货日=确认后第3个工作日；预计到店日=发货后3个自然日（城配）；客户期望到店'+str(EXPECT_ARRIVE)+'，草稿到店日不得晚于期望日'],
 ['草稿必填字段', '订单号(草稿)、加盟商编码/门店名称/加盟主体、申请单号、币种、预计确认/发货/到店日、账期条款、信用校验结论、明细行(SKU/名称/数量/Q4单价/金额)、折扣档率与金额、毛重/配送费/税费测算/应付合计、回款计划、校验结论(版本/MOQ/库存/信用)'],
 ['剔除规则', '不满足有效行条件的申请行不进入草稿明细，须在"校验与剔除说明"逐行列出SKU、申请数量、剔除原因；剔除行不参与折前货值、毛重、配送费与合计计算'],
]
r = 1
ws.cell(1, 1, '销售订单草稿规则 SO-RULE-2025-11').font = openpyxl.styles.Font(bold=True, size=12); r = 2
ws.cell(r, 1, '适用：棉朵BloomBaby加盟门店常规补货 · 基准日' + str(BASE_DT) + ' · 币种CNY').font = openpyxl.styles.Font(bold=True, size=10); r += 1
for k, v in rows:
    ws.cell(r, 1, k).font = openpyxl.styles.Font(bold=True, size=10)
    ws.cell(r, 1).fill = openpyxl.styles.PatternFill('solid', fgColor='DDEBF7')
    ws.cell(r, 1).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
    ws.cell(r, 2, v).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
    ws.cell(r, 2).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
    ws.row_dimensions[r].height = 44; r += 1
ws.column_dimensions['A'].width = 20; ws.column_dimensions['B'].width = 115
wb.save(os.path.join(ATT, '附件01_销售订单规则与字段要求.xlsx'))

# =====================================================
# 附件02 门店补货申请单
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '补货申请单'
hdr = [['项目', '内容'],
 ['申请单号', REQ_NO], ['申请日期', str(REQ_DATE)], ['加盟商编码', CUST['code']],
 ['加盟主体', CUST['entity']], ['门店', CUST['store']], ['客户等级', CUST['level']],
 ['申请币种', 'CNY（含税）'], ['补货类型', '11月常规月度补货（非大促/非新品首进）'],
 ['期望到店日', str(EXPECT_ARRIVE) + '（门店周末陈列前必须到货）'],
 ['付款条款意向', '按B级加盟客户Net-30账期（未申请变更）'],
 ['备注', '门店按动销周转测算提交常规补货量；参考单价列为申请生成时'+PL_OLD+'版价格，仅供版本比对，计价以生效价目表为准']]
for i, (k, v) in enumerate(hdr, 1):
    ws.cell(i, 1, k).font = openpyxl.styles.Font(bold=True, size=10)
    ws.cell(i, 1).fill = openpyxl.styles.PatternFill('solid', fgColor='DDEBF7')
    ws.cell(i, 2, v).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
    ws.column_dimensions['A'].width = 16; ws.column_dimensions['B'].width = 95
r0 = len(hdr) + 2
ws.cell(r0, 1, '申请明细（14行，参考单价=MD-RP-2025Q3已失效版）').font = openpyxl.styles.Font(bold=True, size=11)
for j, h in enumerate(['序号', 'SKU', '商品名称', '申请数量(件)', '参考单价¥(Q3版)'], 1):
    c = ws.cell(r0 + 1, j, h)
    c.fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
    c.font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
tot_qty = 0
for i, (sku, qty) in enumerate(REQ, 1):
    q3p = PL3.get(sku)
    for j, v in enumerate([i, sku, REQ_NAME[sku], qty, float(q3p) if q3p is not None else 'Q3版有售'], 1):
        c = ws.cell(r0 + 1 + i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j in (4, 5): c.number_format = '#,##0.00'
    tot_qty += qty
tr = r0 + 2 + len(REQ)
ws.cell(tr, 1, '合计').font = openpyxl.styles.Font(bold=True)
ws.cell(tr, 1).fill = openpyxl.styles.PatternFill('solid', fgColor='DDEBF7')
ws.cell(tr, 3, '申请数量合计').font = openpyxl.styles.Font(bold=True)
ws.cell(tr, 4, tot_qty).font = openpyxl.styles.Font(bold=True)
for j, w in zip(range(1, 6), [6, 12, 32, 14, 18]):
    ws.column_dimensions[get_column_letter(j)].width = w
wb.save(os.path.join(ATT, '附件02_门店补货申请单.xlsx'))

# =====================================================
# 附件03 门店进货价目表（Q4生效版 + Q3已失效对照）
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Q4生效价目'
ws.cell(1, 1, f'{PL_VER}门店进货价目表（有效期{PL_VALID}，币种CNY，进货单价为含税价已含13%增值税）').font = openpyxl.styles.Font(bold=True, size=12)
for j, h in enumerate(['SKU编码', '商品名称', '进货单价¥(含税)', 'MOQ(件)', '单位重量kg'], 1):
    c = ws.cell(2, j, h)
    c.fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
    c.font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
for i, p in enumerate(PL4, 3):
    for j, v in enumerate([p[0], p[1], float(p[2]), int(p[3]), float(p[4])], 1):
        c = ws.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j in (3, 4, 5): c.number_format = '#,##0.00'
tr = 3 + len(PL4)
ws.cell(tr, 1, '说明：FF-JUICE果泥吸吸乐与TR-BOX收纳整理箱为'+PL_VER+'新增SKU；FF-BANANA香蕉泥与TY-TEETHER磨牙棒本期已下架调出，不在本表。').alignment = openpyxl.styles.Alignment(wrap_text=True)
for j, w in zip(range(1, 6), [12, 34, 16, 10, 12]):
    ws.column_dimensions[get_column_letter(j)].width = w
ws2 = wb.create_sheet('Q3已失效对照')
ws2.cell(1, 1, f'{PL_OLD}门店进货价目表（已失效{PL_OLD_VALID}，仅供申请单参考价对照，不得用于计价）').font = openpyxl.styles.Font(bold=True, size=12)
for j, h in enumerate(['SKU编码', '商品名称', 'Q3参考单价¥(含税)'], 1):
    c = ws2.cell(2, j, h)
    c.fill = openpyxl.styles.PatternFill('solid', fgColor='808080')
    c.font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
q3rows = []
for sku, q3p in sorted(PL3.items()):
    nm = REQ_NAME.get(sku) or ('香蕉泥(6袋)' if sku == 'FF-BANANA' else '宝宝磨牙棒3支装')
    inq4 = '在Q4生效' if sku in PL4D else 'Q4已下架'
    q3rows.append([sku, nm, float(q3p), inq4])
for i, row in enumerate(q3rows, 3):
    for j, v in enumerate(row, 1):
        c = ws2.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j == 3: c.number_format = '#,##0.00'
for j, w in zip(range(1, 5), [12, 34, 16, 12]):
    ws2.column_dimensions[get_column_letter(j)].width = w
wb.save(os.path.join(ATT, '附件03_门店进货价目表.xlsx'))

# =====================================================
# 附件04 客户信用与实时库存快照
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户信用'
credit_rows = [
    ['项目', '内容'], ['加盟商编码', CUST['code']], ['加盟主体', CUST['entity']],
    ['门店', CUST['store']], ['客户等级', CUST['level'] + '（合作起始' + CUST['since'] + '）'],
    ['信用额度¥', f"{CUST['credit_limit']:,.2f}"],
    ['在途应收¥（截至' + str(BASE_DT) + '）', f"{CUST['credit_out']:,.2f}"],
    ['在途应收构成', 'SO-2025-1058尾款¥98,200.00 + SO-2025-1072货款¥70,200.00'],
    ['账期内逾期记录', '无'], ['历史违约', '无'],
    ['信用备注', f"在途应收占额度比{float(D(CUST['credit_out'])/CUST['credit_limit']*100):.2f}%（168,400/250,000）；本单应付{total_pay:,.2f}入账后占用率{usage}%；校验口径=在途应收+本单应付合计≤额度"],
]
for i, (k, v) in enumerate(credit_rows, 1):
    ws.cell(i, 1, k).font = openpyxl.styles.Font(bold=True, size=10)
    ws.cell(i, 1).fill = openpyxl.styles.PatternFill('solid', fgColor='DDEBF7')
    ws.cell(i, 2, v).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
ws.column_dimensions['A'].width = 30; ws.column_dimensions['B'].width = 80
r0 = ws.max_row + 2
ws.cell(r0, 1, '实时库存快照（' + str(BASE_DT) + '可用库存=现货-已承诺在途订单占用，件）').font = openpyxl.styles.Font(bold=True, size=11)
rows2 = [[p[0], p[1], STOCK.get(p[0], '-')] for p in PL4] + \
        [['FF-BANANA', '香蕉泥(6袋)·Q4已下架', '-'], ['TY-TEETHER', '宝宝磨牙棒3支装·Q4已下架', '-']]
for j, h in enumerate(['SKU', '商品名称', '可用库存'], 1):
    c = ws.cell(r0 + 1, j, h)
    c.fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
    c.font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
for i, row in enumerate(rows2, 1):
    for j, v in enumerate(row, 1):
        c = ws.cell(r0 + 1 + i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
for j, w in zip(range(1, 4), [12, 36, 12]):
    ws.column_dimensions[get_column_letter(j)].width = w
wb.save(os.path.join(ATT, '附件04_客户信用与库存快照.xlsx'))

# =====================================================
# 附件05 费用与结算参数
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '费用参数'
ws.cell(1, 1, '费用与结算参数表（基准日' + str(BASE_DT) + '）').font = openpyxl.styles.Font(bold=True, size=12)
rows = [
 ['门店配送费率', 'CNY/kg', '2.00', '城配仓→门店，按计费毛重kg计费，四舍五入至0.01'],
 ['配送费最低消费', 'CNY/单', '60.00', '配送费=max(毛重kg×2.00, 60.00)；含税（物流服务9%增值税已含）'],
 ['货物增值税率', '含税反算', '13%', '进货单价为含税价；税额=含税额×13/113（价税分离测算列示，不重复加计）'],
 ['物流服务增值税率', '含税反算', '9%', '配送费为含税价；税额=含税额×9/109（价税分离测算列示）'],
 ['折扣阶梯-档1', '折前货值≥¥70,000', '8%', '取最高适用档；折扣额=折前货值×档率，四舍五入0.01元'],
 ['折扣阶梯-档2', '折前货值≥¥40,000', '5%', '同上'],
 ['折扣阶梯-档3', '折前货值≥¥20,000', '3%', '同上'],
 ['折扣阶梯-档4', '折前货值<¥20,000', '0%', '无折扣'],
 ['账期条款', 'B级加盟客户', 'Net-30', '全款=签收验收次日起30个自然日内付清；发票随货同行'],
 ['预计确认日规则', '工作日', '+2', '下单后第2个工作日（周末顺延）'],
 ['预计发货日规则', '工作日', '+3', '确认后第3个工作日'],
 ['预计到店日规则', '自然日', '+3', '发货后3个自然日（城配）'],
 ['信用额度', 'CNY', '250,000.00', 'FM-3107；校验=在途应收+本单应付合计≤额度'],
 ['在途应收', 'CNY', '168,400.00', '截至' + str(BASE_DT) + '；构成=SO-2025-1058尾款98,200+SO-2025-1072货款70,200'],
 ['金额精度', '—', '0.01元', '所有CNY金额四舍五入至0.01'],
]
for j, h in enumerate(['参数项', '口径/条件', '数值', '说明/来源'], 1):
    c = ws.cell(2, j, h)
    c.fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
    c.font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
for i, row in enumerate(rows, 3):
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j == 2: c.alignment = openpyxl.styles.Alignment(horizontal='center')
for j, w in zip(range(1, 5), [18, 22, 14, 78]):
    ws.column_dimensions[get_column_letter(j)].width = w
wb.save(os.path.join(ATT, '附件05_费用与结算参数.xlsx'))

# =====================================================
# 交付物：门店补货订单草稿（六表）
# =====================================================
wb = openpyxl.Workbook()

ws1 = wb.active; ws1.title = '订单头信息'
hdr_rows = [
 ['订单号(草稿)', ORDER_NO], ['状态', '草稿（未确认）'], ['加盟商编码', CUST['code']],
 ['加盟主体', CUST['entity']], ['门店', CUST['store']], ['客户等级', CUST['level']],
 ['申请单号', REQ_NO], ['申请日期', str(REQ_DATE)], ['币种', 'CNY（含税）'],
 ['预计确认日', str(CONFIRM_DT) + '（下单后第2个工作日）'],
 ['预计发货日', str(SHIP_DT) + '（确认后第3个工作日）'],
 ['预计到店日', str(ARRIVE_DT) + '（发货后3个自然日·城配，≤期望到店' + str(EXPECT_ARRIVE) + '）'],
 ['账期条款', 'Net-30：全款于签收验收次日（' + str(ACCEPT_NEXT) + '）起30个自然日内付清，计划到账不晚于' + str(DUE_DT)],
 ['信用校验', f"通过：在途应收{CUST['credit_out']:,.2f}+本单应付{total_pay:,.2f}={exposure:,.2f}≤额度{CUST['credit_limit']:,.2f}（余量{margin:,.2f}，使用率{usage}%）"],
 ['适用价目表', f'{PL_VER}（{PL_VALID}）；计价口径=Q4生效含税价，版本调价已按新价'],
 ['计价规则', f'折扣阶梯≥70,000→8%；折后货值{net_val:,.2f}；配送费=毛重{kg}kg×2.00={freight:,.2f}；应付合计={total_pay:,.2f}'],
]
for i, (k, v) in enumerate(hdr_rows, 1):
    ws1.cell(i, 1, k).font = openpyxl.styles.Font(bold=True, size=10)
    ws1.cell(i, 1).fill = openpyxl.styles.PatternFill('solid', fgColor='DDEBF7')
    ws1.cell(i, 2, v).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
ws1.column_dimensions['A'].width = 16; ws1.column_dimensions['B'].width = 110

ws2 = wb.create_sheet('明细与计价')
hdrs = ['SKU', '商品名称', '数量(件)', 'Q4进货单价¥(含税)', '金额¥']
for j, h in enumerate(hdrs, 1):
    c = ws2.cell(1, j, h)
    c.fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
    c.font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
for i, l in enumerate(lines, 2):
    for j, v in enumerate([l['sku'], l['name'], l['qty'], float(l['unit']), float(l['amt'])], 1):
        c = ws2.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j in (4, 5): c.number_format = '#,##0.00'
tr = 2 + len(lines)
tot_qty = sum(l['qty'] for l in lines)
ws2.cell(tr, 1, '合计').font = openpyxl.styles.Font(bold=True)
ws2.cell(tr, 1).fill = openpyxl.styles.PatternFill('solid', fgColor='DDEBF7')
ws2.cell(tr, 1).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
ws2.cell(tr, 2, f'有效行{len(lines)}行·折前货值').font = openpyxl.styles.Font(bold=True)
ws2.cell(tr, 2).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
ws2.cell(tr, 3, tot_qty).font = openpyxl.styles.Font(bold=True)
ws2.cell(tr, 3).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
ws2.cell(tr, 5, float(gross_val)).font = openpyxl.styles.Font(bold=True)
ws2.cell(tr, 5).number_format = '#,##0.00'
ws2.cell(tr, 5).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
tr += 1
for k, v in [('折扣档率', f'{rate*100:.0f}%（折前货值≥70,000档）'),
             ('折扣金额¥', float(disc)), ('折后货值¥', float(net_val))]:
    ws2.cell(tr, 1, k).font = openpyxl.styles.Font(bold=True)
    ws2.cell(tr, 1).fill = openpyxl.styles.PatternFill('solid', fgColor='DDEBF7')
    ws2.cell(tr, 1).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
    ws2.cell(tr, 2, v).border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
    tr += 1
for j, w in zip(range(1, 6), [12, 34, 12, 18, 14]):
    ws2.column_dimensions[get_column_letter(j)].width = w

ws3 = wb.create_sheet('费用与合计')
rows3 = [['项目', '数值/口径', '金额¥'],
 ['有效行数量合计', f'{len(lines)}行·{tot_qty}件', '—'],
 ['计费毛重kg', f'Σ数量×单位重量={kg}', float(kg)],
 ['门店配送费', f'毛重{kg}kg×2.00={freight}（最低消费60.00未触发；含税9%物流）', float(freight)],
 ['折后货值', f'{gross_val}-{disc}', float(net_val)],
 ['货值税额(测算)', '折后货值×13/113（含税反算，备查不加计）', float(tax_goods)],
 ['运费税额(测算)', '配送费×9/109（含税反算，备查不加计）', float(tax_logi)],
 ['订单应付合计¥', '折后货值+配送费（含税口径）', float(total_pay)],
]
for i, row in enumerate(rows3, 1):
    for j, v in enumerate(row, 1):
        c = ws3.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j == 3 and i > 1 and isinstance(v, float): c.number_format = '#,##0.00'
    if i == 1:
        for j in range(1, 4):
            ws3.cell(i, j).fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
            ws3.cell(i, j).font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
for j, w in zip(range(1, 4), [16, 70, 14]):
    ws3.column_dimensions[get_column_letter(j)].width = w

ws4 = wb.create_sheet('回款计划')
rows4 = [['款项', '金额¥', '账期/计划', '说明'],
 ['货款（Net-30账期）', f'{total_pay:,.2f}', f'签收验收次日{ACCEPT_NEXT}起30个自然日，计划到账不晚于{DUE_DT}',
  'B级加盟客户账期条款；增值税专用发票随货同行；全款一笔到账'],
 ['合计', f'{total_pay:,.2f}', '—', '与订单应付合计一致'],
]
for i, row in enumerate(rows4, 1):
    for j, v in enumerate(row, 1):
        c = ws4.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
    if i == 1:
        for j in range(1, 5):
            ws4.cell(i, j).fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
            ws4.cell(i, j).font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
for j, w in zip(range(1, 5), [22, 14, 52, 50]):
    ws4.column_dimensions[get_column_letter(j)].width = w

ws5 = wb.create_sheet('校验与剔除说明')
chk = [
 ['价目版本校验', '10行计价口径=MD-RP-2025Q4生效价（申请参考价为Q3版，全部有效行均发生版本调价，已按新价计价并标注）'],
 ['MOQ校验', '1行剔除：FF-OAT申请25<MOQ30；其余10行均≥MOQ'],
 ['库存校验', '1行剔除：CL-BODY申请280>可用库存250；其余10行库存充足（最紧张TY-RATTLE：申请40/可用800）'],
 ['版本下架校验', '2行剔除：FF-BANANA、TY-TEETHER在MD-RP-2025Q3有售但MD-RP-2025Q4已下架调出'],
 ['信用校验', f"通过：在途应收{CUST['credit_out']:,.2f}+本单应付{total_pay:,.2f}={exposure:,.2f}≤额度{CUST['credit_limit']:,.2f}，余量{margin:,.2f}（使用率{usage}%）"],
]
rows5 = [r for r in chk]
for e in excl:
    rows5.append([f"剔除行·{e[0]}×{e[1]}", e[2] + '，未计入任何合计'])
for i, row in enumerate([['校验项', '结果/说明']] + rows5, 1):
    for j, v in enumerate(row, 1):
        c = ws5.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j == 2: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
    if i == 1:
        for j in range(1, 3):
            ws5.cell(i, j).fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
            ws5.cell(i, j).font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    ws5.row_dimensions[i].height = 34
for j, w in zip(range(1, 3), [22, 105]):
    ws5.column_dimensions[get_column_letter(j)].width = w

ws6 = wb.create_sheet('口径与说明')
notes = [['项目', '说明'],
 ['价格口径', 'Q4进货单价为含税价（13%增值税已含）；申请单参考单价为Q3已失效版，仅供版本比对；全部10个有效行均发生Q3→Q4调价，已按Q4新价计价'],
 ['折扣口径', f'折前货值{gross_val:,.2f}命中≥70,000档→8%；折扣={gross_val}×8%={disc:,.2f}；折后货值={net_val:,.2f}'],
 ['费用口径', f'毛重{kg}kg×¥2.00/kg={freight:,.2f}（最低消费60未触发）；税费价税分离测算：货值税额{tax_goods:,.2f}（×13/113）+运费税额{tax_logi:,.2f}（×9/109），备查不加计'],
 ['合计口径', f'订单应付合计={net_val:,.2f}+{freight:,.2f}={total_pay:,.2f}（含税）'],
 ['信用口径', f'在途应收{CUST["credit_out"]:,.2f}+本单{total_pay:,.2f}={exposure:,.2f}≤额度{CUST["credit_limit"]:,.2f}，余量{margin:,.2f}，通过'],
 ['回款口径', f'Net-30账期：签收验收次日{ACCEPT_NEXT}起30个自然日内付清，计划到账不晚于{DUE_DT}；全款一笔{total_pay:,.2f}'],
 ['剔除口径', '申请单14行中4行剔除（FF-BANANA/TY-TEETHER版本下架、FF-OAT低于MOQ、CL-BODY库存不足），剔除行不参与折前货值/毛重/配送费/合计计算；草稿仅含10个有效行'],
 ['草稿性质', '本文件为订单草稿，未确认前不占用库存与信用额度；确认后按Net-30账期安排城配发货（预计到店'+str(ARRIVE_DT)+'，不晚于期望'+str(EXPECT_ARRIVE)+'）'],
]
for i, row in enumerate(notes, 1):
    for j, v in enumerate(row, 1):
        c = ws6.cell(i, j, v)
        c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
        if j == 2: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
    if i == 1:
        for j in range(1, 3):
            ws6.cell(i, j).fill = openpyxl.styles.PatternFill('solid', fgColor='1F4E79')
            ws6.cell(i, j).font = openpyxl.styles.Font(color='FFFFFF', bold=True, size=10)
    ws6.row_dimensions[i].height = 46
ws6.column_dimensions['A'].width = 14; ws6.column_dimensions['B'].width = 115
wb.save(os.path.join(DEL, '门店补货订单草稿_' + ORDER_NO + '.xlsx'))

# ============ stats.json ============
stats = dict(
    customer=dict(code=CUST['code'], entity=CUST['entity'], store=CUST['store'],
                  level=CUST['level'], credit_limit=str(CUST['credit_limit']),
                  credit_out=str(CUST['credit_out']),
                  out_split='SO-2025-1058尾款98,200+SO-2025-1072货款70,200'),
    request=dict(no=REQ_NO, date=str(REQ_DATE), rows=len(REQ), total_qty=sum(q for _, q in REQ),
                 expect_arrive=str(EXPECT_ARRIVE), base_date=str(BASE_DT)),
    price_list=dict(current=PL_VER, valid=PL_VALID, old=PL_OLD, old_valid=PL_OLD_VALID,
                    q4_skus=len(PL4), q3_only_delisted=['FF-BANANA', 'TY-TEETHER'],
                    q4_new=['FF-JUICE', 'TR-BOX'],
                    note='全部10个有效行Q3→Q4调价，按Q4价计'),
    screening=dict(valid=len(lines), excluded=len(excl), valid_qty=tot_qty,
                   excl=[{'sku': e[0], 'qty': e[1], 'reason': e[2]} for e in excl],
                   excl_types={'版本下架': 2, 'MOQ不足': 1, '库存不足': 1}),
    pricing=dict(gross=str(gross_val), rate=str(rate), disc=str(disc), net=str(net_val),
                 line_amounts={l['sku']: str(l['amt']) for l in lines}),
    fees=dict(kg=str(kg), freight=str(freight), freight_rule='毛重×2.00/kg,最低60',
              tax_goods=str(tax_goods), tax_logi=str(tax_logi),
              tax_rule='含税反算 13/113 与 9/109,备查不加计'),
    total=dict(payable=str(total_pay), currency='CNY含税'),
    credit=dict(limit=str(CUST['credit_limit']), out=str(CUST['credit_out']),
                exposure=str(exposure), margin=str(margin), usage_pct=str(usage),
                conclusion='通过'),
    payment=dict(term='Net-30', net_days=NET_DAYS, accept_next=str(ACCEPT_NEXT),
                 due=str(DUE_DT), amount=str(total_pay), single_installment=True),
    timeline=dict(base=str(BASE_DT), confirm=str(CONFIRM_DT), ship=str(SHIP_DT),
                  arrive=str(ARRIVE_DT), expect=str(EXPECT_ARRIVE), due=str(DUE_DT)),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print(' KEY:', ORDER_NO, '| gross', gross_val, '| net', net_val, '| freight', freight,
      '| payable', total_pay, '| exposure', exposure, '| margin', margin)
