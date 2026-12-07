#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056773015883520 · 采购订单管理工作流/提交采购订单审批（B2）
场景：棉朵BloomBaby供应链中心，基准日2025-11-01，双11后置备货周。
商品中心提交12张采购订单草稿（PO-D01~D12），采购专员按规则PO-R01~R10核验
并编制《双11后置备货采购订单审批提交包》。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 基准参数 ============
BASE_D = date(2025, 11, 1)
ORDER_D = date(2025, 11, 3)          # 审批通过后下单日（周一）
SUBMIT_DEADLINE = '2025-11-07'       # 本周审批提交截止（双11开幕前）

# 审批分级（PO金额 USD，与采购订单管理工作流统一口径）
def approval_level(amount):
    if amount >= 150000: return 'T3 采购总监→财务总监→总经理'
    if amount >= 30000:  return 'T2 采购经理复核+采购总监'
    return 'T1 采购经理1级签批'
SLA_DAYS = {'T1 采购经理1级签批': 2, 'T2 采购经理复核+采购总监': 3, 'T3 采购总监→财务总监→总经理': 5}

# ============ 供应商框架合同（附件02） ============
# code,name,合同号,适用SKU,协议价{sku:单价},MOQ{sku},账期,生产周期天,贸易条款,有效期至
SUP = [
 ('SUP-01','恒康纸业','CT-KH-2025-011',
  {'NB-DB01':3.20,'NB-DB02':3.80},{'NB-DB01':5000,'NB-DB02':5000},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',25,'2026-06-30'),
 ('SUP-02','蓝天母婴','CT-LT-2025-008',
  {'NB-Pull':4.10,'FW-80':1.10},{'NB-Pull':3000,'FW-80':1000},
  'OA45天（验收合格后45天付款）','FOB宁波港',30,'2026-03-31'),
 ('SUP-03','美嘉儿童用品','CT-MJ-2025-014',
  {'BF-150':2.40,'BF-250':2.80,'SC-250':3.20},{'BF-150':5000,'BF-250':5000,'SC-250':5000},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB深圳港',20,'2026-05-31'),
 ('SUP-04','恒芯智造','CT-HX-2025-019',
  {'TK-100':6.50,'TK-Xmas':8.90,'SW-60':4.80},{'TK-100':2000,'TK-Xmas':2000,'SW-60':1500},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',28,'2026-04-30'),
 ('SUP-05','康贝家居','CT-KB-2025-006',
  {'CM-90':38.00,'BS-4P':11.00,'MP-60':2.80},{'CM-90':300,'BS-4P':500,'MP-60':800},
  'OA60天（验收合格后60天付款）','FOB广州南沙港',35,'2026-06-30'),
 ('SUP-06','安途婴童','CT-AT-2025-003',
  {'BB-1000':86.00,'BB-1100':132.00,'CS-200':58.00,'MB-300':45.00},{'BB-1000':150,'BB-1100':150,'CS-200':200,'MB-300':200},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB上海港',40,'2026-02-28'),
]
SUPD = {s[0]: s for s in SUP}

# 物流天数（下单日至目的仓可售在库，含海运+清关+尾程）
LOGI = {'FBA美西': 17, 'FBA欧洲': 28, '墨西哥海外仓': 32}

# SKU 中文名（与 SKU总表 一致）
SKU_NAME = {
 'NB-DB01':'纸尿裤日用NB','NB-DB02':'纸尿裤夜用NB+','NB-Pull':'拉拉裤NB','FW-80':'婴儿湿巾80抽',
 'BF-150':'防胀气奶瓶150ml','BF-250':'防胀气奶瓶250ml','SC-250':'吸管杯250ml',
 'TK-100':'早教积木100pcs','TK-Xmas':'圣诞主题积木120pcs','SW-60':'婴儿感统球60cm',
 'CM-90':'护脊婴儿床垫90×190','BS-4P':'婴儿床品4件套','MP-60':'隔尿床笠60×80',
 'BB-1000':'轻便婴儿车','BB-1100':'双人折叠婴儿车','CS-200':'提篮式安全座椅','MB-300':'新生儿提篮',
}

# ============ 采购订单草稿（附件01） ============
# po, sup, sku, qty, unit, price, amount(自动算), 到货要求, 付款条款, 贸易条款, 用途, 申请单, 申请部门, 仓
# 故意内嵌缺陷：D02/D04/D06/D09价超协议；D04付款条款空；D07<MOQ；D10条款不符；D03交期不可行；D11超建议补货量
PO = [
 ('PO-D01','SUP-01','NB-DB02',50000,'包',3.80,'2025-12-15','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',
  '双11后置补货-纸尿裤夜用NB+','APP-2025-1101','商品中心','FBA美西'),
 ('PO-D02','SUP-01','NB-DB01',8000,'包',3.35,'2025-12-20','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',
  '双11后置补货-纸尿裤日用NB','APP-2025-1102','商品中心','FBA美西'),
 ('PO-D03','SUP-02','NB-Pull',6000,'包',4.10,'2025-12-20','OA45天（验收合格后45天付款）','FOB宁波港',
  '圣诞季备货-拉拉裤NB','APP-2025-1103','海外运营中心','墨西哥海外仓'),
 ('PO-D04','SUP-02','FW-80',2000,'盒',1.15,'2025-12-25','', 'FOB宁波港',
  '圣诞季备货-婴儿湿巾80抽','APP-2025-1104','海外运营中心','FBA美西'),
 ('PO-D05','SUP-03','BF-150',10000,'只',2.40,'2025-12-10','T/T 30%预付+70%尾款见提单副本后30天','FOB深圳港',
  '双11后置补货-防胀气奶瓶150ml','APP-2025-1105','商品中心','FBA美西'),
 ('PO-D06','SUP-03','BF-250',5000,'只',2.95,'2025-12-25','T/T 30%预付+70%尾款见提单副本后30天','FOB深圳港',
  '圣诞季备货-防胀气奶瓶250ml','APP-2025-1106','商品中心','FBA欧洲'),
 ('PO-D07','SUP-03','SC-250',4000,'个',3.20,'2025-12-15','T/T 30%预付+70%尾款见提单副本后30天','FOB深圳港',
  '双11后置补货-吸管杯250ml','APP-2025-1107','商品中心','FBA美西'),
 ('PO-D08','SUP-04','TK-100',5000,'盒',6.50,'2025-12-29','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',
  '圣诞季备货-早教积木100pcs','APP-2025-1108','商品中心','FBA欧洲'),
 ('PO-D09','SUP-04','TK-Xmas',3000,'盒',9.20,'2025-12-20','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',
  '圣诞季备货-圣诞主题积木120pcs','APP-2025-1109','商品中心','FBA美西'),
 ('PO-D10','SUP-04','SW-60',2000,'个',4.80,'2025-12-20','OA60天（验收合格后60天付款）','FOB宁波港',
  '圣诞季备货-婴儿感统球60cm','APP-2025-1110','商品中心','FBA美西'),
 ('PO-D11','SUP-05','CM-90',600,'件',38.00,'2025-12-28','OA60天（验收合格后60天付款）','FOB广州南沙港',
  '年货节前置备货-护脊婴儿床垫','APP-2025-1111','商品中心','FBA美西'),
 ('PO-D12','SUP-06','BB-1100',450,'台',132.00,'2026-01-05','T/T 30%预付+70%尾款见提单副本后30天','FOB上海港',
  '年货节前置备货-双人折叠婴儿车','APP-2025-1112','商品中心','FBA美西'),
]
# 数量单位→中文单位映射：包/盒/只/个/件/台/套
UNIT_CN = {'包':'包','盒':'盒','只':'只','个':'个','件':'件','台':'台','套':'套'}

# ============ 库存与补货测算（附件03） ============
# sku, 名称, 可用库存, 在途, 日均销量, 可售天数, 安全库存, 建议补货量
INV = [
 ('NB-DB02','纸尿裤夜用NB+',8200,0,310,26,6200,55000),
 ('NB-DB01','纸尿裤日用NB',6100,0,285,21,5700,9000),
 ('NB-Pull','拉拉裤NB',3900,0,190,20,3800,5500),
 ('FW-80','婴儿湿巾80抽',1500,0,88,17,1760,2200),
 ('BF-150','防胀气奶瓶150ml',2800,0,62,45,1240,12000),
 ('BF-250','防胀气奶瓶250ml',1900,0,55,34,1100,5500),
 ('SC-250','吸管杯250ml',2300,0,48,47,960,5000),
 ('TK-100','早教积木100pcs',900,0,22,40,440,4500),
 ('TK-Xmas','圣诞主题积木120pcs',400,0,35,11,700,3500),
 ('SW-60','婴儿感统球60cm',1200,0,18,66,360,2200),
 ('CM-90','护脊婴儿床垫90×190',140,0,6,23,120,450),
 ('BS-4P','婴儿床品4件套',380,0,9,42,180,1200),
 ('MP-60','隔尿床笠60×80',520,0,14,37,280,1500),
 ('BB-1100','双人折叠婴儿车',85,0,3,28,60,500),
 ('BB-1000','轻便婴儿车',210,0,8,26,160,700),
]
INVD = {r[0]: r for r in INV}

# ============ 核验引擎（规则 PO-R01~R10） ============
def eval_po(po):
    """返回 (verdict, fails[list of (rule,desc)], eta, level, amount)"""
    ponum, sup, sku, qty, unit, price, reqdate, pay, trade, use, app, dept, wh = po
    s = SUPD[sup]
    fails = []
    # R1 必填字段（14项，付款条款允许空=缺失）
    req_fields = {'PO号': ponum, '供应商编码': sup, 'SKU编码': sku, '数量': qty,
                  '单位': unit, '单价': price, '币种': 'USD', '要求到货日': reqdate,
                  '付款条款': pay, '贸易条款': trade, '采购用途': use,
                  '申请单号': app, '申请部门': dept, '目的仓': wh}
    miss = [k for k, v in req_fields.items() if v in (None, '')]
    if miss:
        fails.append(('R1', '必填字段缺失：%s' % '、'.join(miss)))
    # R2 SKU 在合同适用范围
    if sku not in s[3]:
        fails.append(('R2', 'SKU %s 不在供应商 %s 合同适用范围' % (sku, s[1])))
    # R3 数量≥MOQ
    moq = s[4].get(sku)
    if moq and qty < moq:
        fails.append(('R3', '数量%d%s低于合同MOQ %d%s' % (qty, unit, moq, unit)))
    # R4 单价≤协议价
    cp = s[3].get(sku)
    if cp is not None and price > cp + 1e-9:
        fails.append(('R4', '单价$%.2f超协议价$%.2f' % (price, cp)))
    # R5 数量≤建议补货量×1.2
    inv = INVD.get(sku)
    if inv:
        cap = inv[7] * 1.2
        if qty > cap + 1e-9:
            fails.append(('R5', '数量%d%s超建议补货量%d%s×1.2=%.0f%s，需需求中心确认' % (qty, unit, inv[7], unit, cap, unit)))
    # R6 付款条款与合同一致
    if pay != s[5]:
        fails.append(('R6', '付款条款"%s"与合同"%s"不一致' % (pay or '（空）', s[5])))
    # R7 贸易条款与合同一致
    if trade != s[6]:
        fails.append(('R7', '贸易条款"%s"与合同"%s"不一致' % (trade, s[6])))
    # R8 金额=数量×单价（容差$0.01）
    amount = round(qty * price, 2)
    # R9 交期可行
    prod, logi = s[7], LOGI[wh]
    eta = ORDER_D + timedelta(days=prod + logi)
    reqd = date.fromisoformat(reqdate)
    feasible = eta <= reqd
    if not feasible:
        fails.append(('R9', '最早ETA %s（下单%s+生产%d天+物流%d天）晚于要求到货%s，交期不可行' %
                      (eta.isoformat(), ORDER_D.isoformat(), prod, logi, reqdate)))
    # 判定
    hard_fail = [f for f in fails if f[0] in ('R1','R2','R3','R4','R6','R7','R8')]
    soft_fail = [f for f in fails if f[0] in ('R5','R9')]
    if hard_fail:
        verdict = '退回补正'
    elif soft_fail:
        verdict = '暂缓'
    else:
        verdict = '可提交'
    level = approval_level(amount)
    return verdict, fails, eta.isoformat(), level, amount, feasible

rows = []
for po in PO:
    verdict, fails, eta, level, amount, feas = eval_po(po)
    rows.append(dict(po=po, verdict=verdict, fails=fails, eta=eta, level=level,
                     amount=amount, feasible=feas))

for r in rows:
    print(r['po'][0], r['po'][2], 'qty=%d price=%.2f amt=%.2f' % (r['po'][3], r['po'][5], r['amount']),
          '->', r['verdict'], '|', r['level'], '| ETA', r['eta'], '| fails:', '; '.join('%s:%s' % f for f in r['fails']) or '无')

# 汇总断言
v_cnt = {}
for r in rows: v_cnt[r['verdict']] = v_cnt.get(r['verdict'], 0) + 1
print('VERDICTS', v_cnt)
assert v_cnt.get('可提交') == 4 and v_cnt.get('暂缓') == 2 and v_cnt.get('退回补正') == 6
ok_rows = [r for r in rows if r['verdict'] == '可提交']
amt_ok = sum(r['amount'] for r in ok_rows)
print('可提交合计金额 %.2f' % amt_ok)
lv_sum = {}
for r in ok_rows: lv_sum[r['level']] = lv_sum.get(r['level'], 0) + r['amount']
print('分级金额', lv_sum)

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

# ---------- 附件01 采购订单草稿清单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'PO草稿清单'
hdr = ['PO草稿号', '供应商编码', '供应商名称', 'SKU编码', 'SKU名称', '数量', '单位',
       '单价(USD)', '币种', '金额(USD)', '要求到货日', '付款条款', '贸易条款', '采购用途', '申请单号', '申请部门', '目的仓']
data = []
for r in rows:
    po = r['po']; s = SUPD[po[1]]
    data.append([po[0], po[1], s[1], po[2], SKU_NAME[po[2]], po[3], po[4],
                 '%.2f' % po[5], 'USD', '%.2f' % r['amount'], po[6], po[7], po[8],
                 po[9], po[10], po[11], po[12]])
style_sheet(ws, hdr, data, [10, 11, 15, 10, 20, 9, 7, 9, 7, 11, 12, 40, 14, 26, 13, 11, 11],
 '棉朵BloomBaby · 双11后置备货周 · 附件01 采购订单草稿清单（12张，基准日2025-11-01）',
 notes=['口径说明：①金额=数量×单价（USD），由系统按草稿参数生成；②下单日以审批通过后2025-11-03（周一）为准；③付款条款/贸易条款须与供应商框架合同（附件02）一致；④草稿状态均为"待提交审批"，未含系统自动校验结果，须按附件04规则人工+程序核验。'])
wb.save(os.path.join(ATT, '附件01_采购订单草稿清单.xlsx'))

# ---------- 附件02 供应商框架合同与协议价 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '框架合同总览'
hdr = ['供应商编码', '供应商名称', '合同号', '适用SKU范围', '账期条款', '贸易条款', '生产周期(天)', '合同有效期至']
data = [[s[0], s[1], s[2], '/'.join(s[3].keys()), s[5], s[6], s[7], s[8]] for s in SUP]
style_sheet(ws, hdr, data, [11, 15, 15, 40, 46, 14, 12, 12],
 '棉朵BloomBaby · 附件02 供应商框架合同总览（基准日2025-11-01）',
 notes=['口径说明：①本合同为年度框架协议，具体SKU/数量/价格以协议价目表（本工作簿第二张表）为准；②生产周期为PO确认日至出厂的标准天数；③合同有效期覆盖本次下单窗口（最晚2026-02-28）。'])
ws2 = wb.create_sheet('协议价目表')
hdr2 = ['供应商编码', '供应商名称', 'SKU编码', 'SKU名称', '协议单价(USD)', '单位', '合同MOQ', '有效期至']
data2 = []
for s in SUP:
    for sku, price in s[3].items():
        data2.append([s[0], s[1], sku, SKU_NAME[sku], '%.2f' % price, '同PO单位', s[4][sku], s[8]])
style_sheet(ws2, hdr2, data2, [11, 15, 10, 20, 12, 9, 10, 12],
 '棉朵BloomBaby · 附件02 供应商协议价目表',
 notes=['口径说明：①协议价为FOB含税价（不含国际运费与关税），币种USD；②MOQ为合同约定的单 SKU 单笔最小起订量；③PO单价高于协议价即构成超价，须退回重新谈判或走价格变更审批（本规则集未含价格变更通道，一律退回）。'])
wb.save(os.path.join(ATT, '附件02_供应商框架合同与协议价.xlsx'))

# ---------- 附件03 库存与补货测算 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '库存与补货测算'
hdr = ['SKU编码', 'SKU名称', '当前可用库存', '在途数量', '日均销量', '可售天数', '安全库存', '建议补货量', '测算口径']
data = [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7],
         '建议补货量=（目标覆盖天数-可售天数）×日均销量-在途，向上取整至采购单位'] for r in INV]
style_sheet(ws, hdr, data, [10, 20, 12, 10, 10, 10, 10, 12, 50],
 '棉朵BloomBaby · 附件03 分仓可用库存与补货测算（2025-11-01快照）',
 notes=['口径说明：①可用库存为全部渠道仓合计可售库存（不含库龄>90天冻结品）；②日均销量=近28天日均出库；③可售天数=可用库存÷日均销量；④建议补货量已扣除在途数量，为本周采购需求基线；⑤PO数量超过建议补货量×1.2视为超需求，须需求中心书面确认后方可提交（规则R5）。'])
wb.save(os.path.join(ATT, '附件03_库存与补货测算.xlsx'))

# ---------- 附件04 采购订单审批规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批规则'
hdr = ['规则编号', '规则名称', '判定条件', '处置']
rules = [
 ['R1', '必填字段完整', 'PO号/供应商编码/SKU/数量/单位/单价/币种/金额/要求到货日/付款条款/贸易条款/采购用途/申请单号/申请部门/目的仓 共15项均不得为空', '任一缺失→退回补正'],
 ['R2', 'SKU合同范围', 'PO的SKU须在该供应商框架合同"适用SKU范围"内', '不符→退回补正'],
 ['R3', 'MOQ下限', 'PO数量≥该SKU合同MOQ（附件02价目表）', '低于MOQ→退回补正'],
 ['R4', '协议价上限', 'PO单价≤协议单价（同币种USD，容差$0.00）', '超价→退回补正（本规则集无价格变更通道）'],
 ['R5', '需求量上限', 'PO数量≤附件03建议补货量×1.2', '超出→暂缓，须需求中心书面确认后重新提交'],
 ['R6', '付款条款一致', 'PO付款条款文字须与框架合同账期条款完全一致', '不一致→退回补正'],
 ['R7', '贸易条款一致', 'PO贸易条款须与合同贸易条款一致（FOB港口）', '不一致→退回补正'],
 ['R8', '金额勾稽', 'PO金额=数量×单价，容差±$0.01', '不符→退回补正'],
 ['R9', '交期可行', '最早ETA=下单日2025-11-03+供应商生产周期（附件02）+物流天数（附件05）≤PO要求到货日', '不可行→暂缓，须调整要求到货日或改走加急审批'],
 ['R10', '审批分级', '单张PO金额<US$30,000→T1采购经理1级签批；US$30,000~150,000→T2采购经理复核+采购总监；≥US$150,000→T3采购总监→财务总监→总经理', '按金额分级路由审批人'],
 ['S1', '审批时效SLA', 'T1采购经理2个工作日、T2采购经理复核+采购总监3个工作日、T3采购总监→财务总监→总经理5个工作日；本周提交截止2025-11-07', '超时自动升级一级审批'],
 ['S2', '同供应商合并', '同一供应商本周多张可提交PO应合并为一张审批单提交，减少审批次数', '提示项，不影响单PO判定'],
]
style_sheet(ws, hdr, rules, [10, 16, 88, 44],
 '棉朵BloomBaby · 附件04 采购订单审批规则（PO-R01~R10/S1~S2，2025-11-01版）',
 notes=['判定顺序与归因：R1~R8为硬性合规项，任一不满足→退回补正；R5/R9为可行性项→暂缓；全部通过→可提交并按R10分级。退回补正须修正后重新走审批流程；暂缓项在条件满足后可直接转可提交，无需重新核验R1~R8。'])
wb.save(os.path.join(ATT, '附件04_采购订单审批规则.xlsx'))

# ---------- 附件05 双11后置备货窗口与业务背景 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '备货窗口'
hdr = ['项目', '参数', '说明']
data = [
 ['业务背景', '双11（11-08~11-21）备货已于10月完成；本周为"双11后置补货+圣诞季/年货节前置备货"周', '商品中心按附件03补货测算提交12张PO草稿'],
 ['下单日', '2025-11-03（周一）', '审批通过后统一于次周一集中下单，与供应商生产排期对齐'],
 ['审批提交截止', '2025-11-07（周五）', '逾期提交顺延至下一审批周，影响圣诞/年货节到货'],
 ['物流天数字典', '杭州/宁波/深圳/广州→FBA美西=17天；→FBA欧洲=28天；→墨西哥海外仓=32天', '含海运+清关+目的国尾程，港口提柜日为物流第1天'],
 ['生产周期', '按供应商框架合同（附件02）：恒康25天/蓝天30天/美嘉20天/恒芯28天/康贝35天/安途40天', '自PO确认日（下单日）起算'],
 ['重点备货节点', '圣诞季（12-15~25）玩具/家居需12月初到仓；年货节（2026-01-10~02-17）大件需2026年1月初到仓', '对应PO-D08/D09/D11/D12的要求到货日'],
 ['特别说明', 'PO-D03墨西哥线拉拉裤要求到货2025-12-20，但墨西哥海外仓物流链路32天+生产30天，正常节奏无法满足，须评估是否改FBA美西发墨西哥或接受延后', '交期不可行情形的业务背景'],
]
style_sheet(ws, hdr, data, [16, 78, 60],
 '棉朵BloomBaby · 附件05 双11后置备货窗口与业务背景（基准日2025-11-01）',
 notes=['口径说明：①物流天数自下单日（PO确认日）起算，含海运、清关与目的国尾程；②要求到货日为"目的仓可售在库"口径，不含FBA接收上架缓冲；③本附件仅提供业务背景与参数，不构成对PO草稿的预审结论。'])
wb.save(os.path.join(ATT, '附件05_双11后置备货窗口与业务背景.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批提交总表'
hdr = ['PO草稿号', '供应商', 'SKU', 'SKU名称', '数量', '单位', '金额(USD)', '判定', '未通过/提示规则', '最早ETA', '要求到货日', '审批层级', '审批SLA(工作日)']
data = []
for r in rows:
    po = r['po']; s = SUPD[po[1]]
    issue = '；'.join('%s %s' % f for f in r['fails']) if r['fails'] else '—'
    data.append([po[0], s[1], po[2], SKU_NAME[po[2]], po[3], po[4], '%.2f' % r['amount'],
                 r['verdict'], issue, r['eta'], po[6], r['level'], SLA_DAYS[r['level']]])
style_sheet(ws, hdr, data, [10, 14, 9, 19, 9, 6, 11, 9, 56, 12, 12, 15, 12],
 '棉朵BloomBaby · 双11后置备货采购订单审批提交包（基准日2025-11-01）· 审批提交总表',
 notes=['口径说明：①判定按规则R1~R10顺序执行，退回补正=硬性合规项未过，暂缓=需求量/交期可行性未过，可提交=全部通过；②金额=数量×单价USD；③最早ETA=2025-11-03+生产周期+物流天数；④审批层级按R10金额分级：<US$30,000→T1采购经理1级签批、$30,000~150,000→T2采购经理复核+采购总监、≥$150,000→T3采购总监→财务总监→总经理。'])
ws2 = wb.create_sheet('退回补正清单')
hdr2 = ['PO草稿号', '供应商', 'SKU', '金额(USD)', '退回规则', '问题描述', '补正要求']
data2 = []
fix_map = {
 'PO-D02': ('单价$3.35高于协议价$3.20/包', '按协议价$3.20重新下单（金额变为$25,600）或走价格变更审批（本规则集无此通道）'),
 'PO-D04': ('付款条款字段为空+单价$1.15高于协议价$1.10/盒', '补填付款条款"OA45天（验收合格后45天付款）"；单价按协议$1.10重报（金额变为$2,200）'),
 'PO-D06': ('单价$2.95高于协议价$2.80/只', '按协议价$2.80重新下单（金额变为$14,000）'),
 'PO-D07': ('数量4,000个低于合同MOQ 5,000个', '数量提至≥5,000个或拆分至其他供应商；注意同步复核建议补货量上限'),
 'PO-D09': ('单价$9.20高于协议价$8.90/盒', '按协议价$8.90重新下单（金额变为$26,700）'),
 'PO-D10': ('付款条款"OA60天"与恒芯合同"T/T 30%预付+70%尾款见提单副本后30天"不一致', '付款条款改为合同约定条款；恒芯无OA账期安排'),
}
for r in rows:
    if r['verdict'] != '退回补正': continue
    po = r['po']
    prob, fix = fix_map.get(po[0], ('按规则要求修正后重新提交', '按规则要求修正后重新提交'))
    for f in r['fails']:
        data2.append([po[0], SUPD[po[1]][1], po[2], '%.2f' % r['amount'], f[0], f[1], fix])
style_sheet(ws2, hdr2, data2, [10, 14, 9, 11, 9, 62, 56],
 '棉朵BloomBaby · 退回补正清单（6张PO，须修正后重新提交审批）',
 notes=['口径说明：①一张PO可命中多条规则，逐条列示；②补正后须重新走R1~R10全量核验；③协议价调整属于合同变更范畴，不在本审批流内。'])
ws3 = wb.create_sheet('暂缓事项')
hdr3 = ['PO草稿号', '供应商', 'SKU', '金额(USD)', '暂缓规则', '问题描述', '解除条件']
data3 = []
for r in rows:
    if r['verdict'] != '暂缓': continue
    po = r['po']
    for f in r['fails']:
        cond = '需求中心出具书面确认（数量≤建议补货量×1.2或说明超额理由）后重新提交' if f[0] == 'R5' else \
               '调整要求到货日≥最早ETA或申请加急物流/空运方案评审' if f[0] == 'R9' else '条件满足后重新提交'
        data3.append([po[0], SUPD[po[1]][1], po[2], '%.2f' % r['amount'], f[0], f[1], cond])
style_sheet(ws3, hdr3, data3, [10, 14, 9, 11, 9, 66, 52],
 '棉朵BloomBaby · 暂缓事项清单（2张PO）',
 notes=['口径说明：暂缓不等于退回——参数本身合规，属需求确认或交期可行性问题；条件满足后可直接转为可提交，无需重新核验R1~R8。'])
ws4 = wb.create_sheet('审批路由汇总')
hdr4 = ['审批层级', '可提交张数', '可提交金额(USD)', '审批链', '审批SLA(工作日)', '本周提交状态']
data4 = []
for lvl in ['T1 采购经理1级签批', 'T2 采购经理复核+采购总监', 'T3 采购总监→财务总监→总经理']:
    sub = [r for r in ok_rows if r['level'] == lvl]
    if not sub: continue
    data4.append([lvl, len(sub), '%.2f' % sum(r['amount'] for r in sub),
                  {'T1 采购经理1级签批': '采购经理（张敏）', 'T2 采购经理复核+采购总监': '采购经理复核（张敏）→采购总监（李伟）',
                   'T3 采购总监→财务总监→总经理': '采购总监（李伟）→财务总监（王强）→总经理（赵明）'}[lvl],
                  SLA_DAYS[lvl], '本周%d张合计$%.2f，须于2025-11-07前提交' % (len(sub), sum(r['amount'] for r in sub))])
# 同供应商合并提示
merge_note = 'S2提示：本周可提交PO中无同一供应商多张（恒康仅D01可提交，D02已退回）；退回补正后若同周多张同供应商PO复投，须合并为一张审批单。'
style_sheet(ws4, hdr4, data4, [18, 11, 16, 30, 14, 56],
 '棉朵BloomBaby · 审批路由汇总（仅统计"可提交"PO）',
 notes=['口径说明：①本表仅汇总判定为"可提交"的PO；退回补正6张与暂缓2张不进入审批路由；②同一供应商本周多张可提交PO应合并为一张审批单（规则S2）。' + merge_note])
wb.save(os.path.join(DEL, '双11后置备货采购订单审批提交包.xlsx'))

# ---------- derived.json ----------
def ser(r):
    po = r['po']
    return dict(po=po[0], sup=po[1], sup_name=SUPD[po[1]][1], sku=po[2], qty=po[3], unit=po[4],
                price=po[5], amount=r['amount'], reqdate=po[6], pay=po[7], trade=po[8],
                use=po[9], app=po[10], dept=po[11], wh=po[12], verdict=r['verdict'],
                fails=[[f[0], f[1]] for f in r['fails']], eta=r['eta'], level=r['level'],
                sla=SLA_DAYS[r['level']])
json.dump(dict(base=str(BASE_D), order_d=str(ORDER_D), deadline=SUBMIT_DEADLINE,
               pos=[ser(r) for r in rows],
               suppliers=[dict(code=s[0], name=s[1], contract=s[2], skus=list(s[3].keys()),
                                prices=s[3], moq=s[4], terms=s[5], trade=s[6], prod=s[7], valid=s[8]) for s in SUP],
               inv=[dict(sku=r[0], name=r[1], avail=r[2], transit=r[3], daily=r[4], cover=r[5],
                         safety=r[6], suggest=r[7]) for r in INV],
               logi=LOGI,
               summary=dict(verdicts=v_cnt, ok_amount=round(amt_ok, 2), level_amount={k: round(v, 2) for k, v in lv_sum.items()})),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
