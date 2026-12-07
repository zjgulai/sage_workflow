#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057031493111587 · 采购订单管理工作流/核验采购订单参数（B2）
场景：棉朵BloomBaby供应链中心，基准日2025-11-01。
双11前集中下达的15张已下达PO（PO-2025-201~215）发货前须完成参数核验，
对照采购申请单/协议价目表/包装规格/合同条款执行PV-01~PV-12。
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

BASE_D = date(2025, 11, 1)

# ============ 供应商合同（与任务1同一供应商宇宙） ============
# code,name,合同号,适用SKU{sku:协议价USD},MOQ{sku},账期,贸易条款,生产周期天,覆盖仓,有效期至
SUP = [
 ('SUP-01','恒康纸业','CT-KH-2025-011',{'NB-DB01':3.20,'NB-DB02':3.80},{'NB-DB01':5000,'NB-DB02':5000},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',25,['FBA美西','FBA欧洲','墨西哥海外仓'],'2026-06-30'),
 ('SUP-02','蓝天母婴','CT-LT-2025-008',{'NB-Pull':4.10,'FW-80':1.10},{'NB-Pull':3000,'FW-80':1000},
  'OA45天（验收合格后45天付款）','FOB宁波港',30,['FBA美西','FBA欧洲','墨西哥海外仓'],'2026-03-31'),
 ('SUP-03','美嘉儿童用品','CT-MJ-2025-014',{'BF-150':2.40,'BF-250':2.80,'SC-250':3.20},{'BF-150':5000,'BF-250':5000,'SC-250':5000},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB深圳港',20,['FBA美西','FBA欧洲','墨西哥海外仓'],'2026-05-31'),
 ('SUP-04','恒芯智造','CT-HX-2025-019',{'TK-100':6.50,'TK-Xmas':8.90,'SW-60':4.80},{'TK-100':2000,'TK-Xmas':2000,'SW-60':1500},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港',28,['FBA美西','FBA欧洲','墨西哥海外仓'],'2026-04-30'),
 ('SUP-05','康贝家居','CT-KB-2025-006',{'CM-90':38.00,'BS-4P':11.00,'MP-60':2.80},{'CM-90':300,'BS-4P':500,'MP-60':800},
  'OA60天（验收合格后60天付款）','FOB广州南沙港',35,['FBA美西','FBA欧洲','墨西哥海外仓'],'2026-06-30'),
 ('SUP-06','安途婴童','CT-AT-2025-003',{'BB-1000':86.00,'BB-1100':132.00,'CS-200':58.00,'MB-300':45.00},{'BB-1000':150,'BB-1100':150,'CS-200':200,'MB-300':200},
  'T/T 30%预付+70%尾款见提单副本后30天','FOB上海港',40,['FBA美西','FBA欧洲','墨西哥海外仓'],'2026-02-28'),
]
SUPD = {s[0]: s for s in SUP}

# 包装规格：sku -> (件/箱 or None=散装不取整, MOQ单位数量)
PACK = {
 'NB-DB01': (40,'包'), 'NB-DB02': (40,'包'), 'NB-Pull': (40,'包'), 'FW-80': (48,'盒'),
 'BF-150': (20,'只'), 'BF-250': (16,'只'), 'SC-250': (24,'个'),
 'TK-100': (24,'盒'), 'TK-Xmas': (24,'盒'), 'SW-60': (20,'个'),
 'CM-90': (4,'件'), 'BS-4P': (20,'套'), 'MP-60': (40,'件'),
 'BB-1000': (None,'台'), 'BB-1100': (None,'台'), 'CS-200': (None,'台'), 'MB-300': (None,'个'),
}

# 物流天数（下单日至目的仓可售在库）
LOGI = {'FBA美西': 17, 'FBA欧洲': 28, '墨西哥海外仓': 32, '义乌保税仓': 5}

SKU_NAME = {
 'NB-DB01':'纸尿裤日用NB','NB-DB02':'纸尿裤夜用NB+','NB-Pull':'拉拉裤NB','FW-80':'婴儿湿巾80抽',
 'BF-150':'防胀气奶瓶150ml','BF-250':'防胀气奶瓶250ml','SC-250':'吸管杯250ml',
 'TK-100':'早教积木100pcs','TK-Xmas':'圣诞主题积木120pcs','SW-60':'婴儿感统球60cm',
 'CM-90':'护脊婴儿床垫90×190','BS-4P':'婴儿床品4件套','MP-60':'隔尿床笠60×80',
 'BB-1000':'轻便婴儿车','BB-1100':'双人折叠婴儿车','CS-200':'提篮式安全座椅','MB-300':'新生儿提篮',
}

# ============ 采购申请单（附件02） ============
# app, sku, qty, unit, dept, date, use, wh, status
APP = [
 ('APP-2025-1101','NB-DB01',8000,'包','商品中心','2025-10-15','双11后置补货-纸尿裤日用','FBA美西','已审批'),
 ('APP-2025-1102','FW-80',2000,'盒','海外运营中心','2025-10-15','圣诞季备货-婴儿湿巾','FBA美西','已审批'),
 ('APP-2025-1103','NB-Pull',6000,'包','海外运营中心','2025-10-16','圣诞季备货-拉拉裤','FBA欧洲','已审批'),
 ('APP-2025-1104','SC-250',6000,'个','商品中心','2025-10-16','双11后置补货-吸管杯','FBA美西','已审批'),
 ('APP-2025-1105','BF-150',10000,'只','商品中心','2025-10-17','双11后置补货-奶瓶150ml','FBA美西','已审批'),
 ('APP-2025-1106','TK-100',9000,'盒','商品中心','2025-10-17','圣诞季备货-早教积木','FBA欧洲','已审批'),
 ('APP-2025-1107','TK-Xmas',3000,'盒','商品中心','2025-10-18','圣诞季备货-圣诞积木','FBA美西','已审批'),
 ('APP-2025-1108','NB-DB01',10000,'包','商品中心','2025-10-18','双11后置补货-纸尿裤日用','FBA美西','已审批'),
 ('APP-2025-1109','BB-1000',400,'台','商品中心','2025-10-19','年货节前置备货-婴儿车','FBA美西','已审批'),
 ('APP-2025-1110','SW-60',2500,'个','商品中心','2025-10-19','圣诞季备货-感统球','FBA美西','已审批'),
 ('APP-2025-1111','BS-4P',2000,'套','商品中心','2025-10-20','圣诞季备货-床品四件套','FBA美西','已审批'),
 ('APP-2025-1112','CM-90',600,'件','商品中心','2025-10-20','年货节前置备货-护脊床垫','FBA美西','已审批'),
 ('APP-2025-1140','MP-60',3000,'件','商品中心','2025-10-22','双11后置补货-隔尿床笠','FBA欧洲','已审批'),
]
APPD = {a[0]: a for a in APP}

# ============ 已下达PO（附件01，含内嵌参数错误） ============
# po, sup, sku, qty, unit, price, ccy, amount, 交货日期, 仓, pay, trade, app, 下单日
PO = [
 ('PO-2025-201','SUP-01','NB-DB02',8000,'包',3.80,'USD',30400,'2025-12-10','FBA美西','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港','APP-2025-9901','2025-10-20'),
 ('PO-2025-202','SUP-01','NB-DB01',6000,'包',3.20,'USD',19200,'2025-12-05','FBA美西','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港','APP-2025-1101','2025-10-20'),
 ('PO-2025-203','SUP-02','FW-80',1920,'盒',1.25,'USD',2400,'2025-12-08','FBA美西','OA45天（验收合格后45天付款）','FOB宁波港','APP-2025-1102','2025-10-21'),
 ('PO-2025-204','SUP-02','NB-Pull',5000,'包',4.10,'USD',20500,'2025-12-20','FBA欧洲','OA45天（验收合格后45天付款）','FOB宁波港','APP-2025-1103','2025-10-21'),
 ('PO-2025-205','SUP-03','SC-250',4800,'个',3.20,'USD',15360,'2025-12-10','FBA美西','T/T 30%预付+70%尾款见提单副本后30天','FOB深圳港','APP-2025-1104','2025-10-22'),
 ('PO-2025-206','SUP-03','BF-150',8000,'只',2.40,'USD',19200,'2025-12-12','FBA美西','T/T 30%预付+70%尾款见提单副本后30天','FOB深圳港','APP-2025-1105','2025-10-22'),
 ('PO-2025-207','SUP-04','TK-100',8650,'盒',6.50,'USD',56225,'2025-12-20','FBA欧洲','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港','APP-2025-1106','2025-10-23'),
 ('PO-2025-208','SUP-04','TK-Xmas',3000,'盒',8.90,'USD',26700,'2025-12-18','FBA美西','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港','APP-2025-1107','2025-10-23'),
 ('PO-2025-209','SUP-01','NB-DB01',8000,'包',3.20,'EUR',25600,'2025-12-05','FBA美西','T/T 30%预付+70%尾款见提单副本后30天','FOB宁波港','APP-2025-1108','2025-10-24'),
 ('PO-2025-210','SUP-06','BB-1000',300,'台',86.00,'USD',25800,'2026-01-05','FBA美西','T/T 30%预付+70%尾款见提单副本后30天','FOB上海港','APP-2025-1109','2025-10-24'),
 ('PO-2025-211','SUP-04','SW-60',2000,'个',4.80,'USD',9600,'2025-12-20','FBA美西','OA60天（验收合格后60天付款）','FOB宁波港','APP-2025-1110','2025-10-25'),
 ('PO-2025-212','SUP-05','BS-4P',1500,'套',11.00,'USD',16500,'2025-12-28','义乌保税仓','OA60天（验收合格后60天付款）','FOB广州南沙港','APP-2025-1111','2025-10-25'),
 ('PO-2025-213','SUP-05','CM-90',500,'件',38.00,'USD',19000,'2025-11-15','FBA美西','OA60天（验收合格后60天付款）','FOB广州南沙港','APP-2025-1112','2025-10-20'),
 ('PO-2025-214','SUP-05','MP-60',2000,'件',2.80,'USD',33800,'2025-12-30','FBA欧洲','OA60天（验收合格后60天付款）','FOB广州南沙港','APP-2025-1140','2025-10-26'),
 ('PO-2025-215','SUP-05','MP-60',2000,'件',2.80,'USD',5600,'2026-01-05','FBA美西','OA60天（验收合格后60天付款）','FOB广州南沙港','APP-2025-1140','2025-10-28'),
]

# ============ 核验引擎 PV-01~PV-12 ============
REQ_FIELDS = ['PO号','供应商编码','SKU编码','数量','单位','单价','币种','金额','交货日期','目的仓','付款条款','贸易条款','申请单号','下单日期']

def eval_po(po, all_pos):
    ponum, sup, sku, qty, unit, price, ccy, amount, deliv, wh, pay, trade, app, orderd = po
    s = SUPD[sup]
    fails = []   # (rule, field, actual, expected, source)
    # PV-01 必填字段
    vals = {'PO号':ponum,'供应商编码':sup,'SKU编码':sku,'数量':qty,'单位':unit,'单价':price,
            '币种':ccy,'金额':amount,'交货日期':deliv,'目的仓':wh,'付款条款':pay,'贸易条款':trade,
            '申请单号':app,'下单日期':orderd}
    miss = [k for k in REQ_FIELDS if vals.get(k) in (None,'')]
    if miss: fails.append(('PV-01','必填字段','、'.join(miss)+'为空','14项均不得为空','附件01/04'))
    # PV-02 申请单有效性
    a = APPD.get(app)
    if a is None:
        fails.append(('PV-02','申请单号',app,'%s不存在于采购申请单'%app,'附件02'))
    else:
        if a[1] != sku:
            fails.append(('PV-02','申请单SKU',app+'对应'+a[1],'应为'+sku,'附件02'))
        if a[8] != '已审批':
            fails.append(('PV-02','申请单状态',a[8],'须为已审批','附件02'))
    # PV-03 数量下限与包装整数倍
    moq = s[4].get(sku); pack_n = PACK[sku][0]
    sub = []
    if moq and qty < moq: sub.append('数量%d%s<MOQ %d%s'%(qty,unit,moq,unit))
    if pack_n and qty % pack_n != 0: sub.append('数量%d%s非箱规整数倍（%d%s/箱）'%(qty,unit,pack_n,unit))
    if sub: fails.append(('PV-03','数量','；'.join(sub),'≥MOQ且为最小包装整数倍','附件02/05'))
    # PV-04 数量≤申请数量
    if a is not None and a[2] is not None and qty > a[2]:
        fails.append(('PV-04','数量','%d%s'% (qty,unit),'≤申请数量%d%s'%(a[2],unit),'附件02'))
    # PV-05 单价=协议价（容差±$0.005）
    cp = s[3].get(sku)
    if cp is not None and abs(price - cp) > 0.005:
        fails.append(('PV-05','单价','%.2f'%price,'协议价%.2f'%cp,'附件03'))
    # PV-06 币种=USD
    if ccy != 'USD':
        fails.append(('PV-06','币种',ccy,'USD（合同结算币种）','附件03'))
    # PV-07 金额=数量×单价（±$0.01）
    calc = round(qty*price,2)
    if abs(amount - calc) > 0.011:
        fails.append(('PV-07','金额','%.2f'%amount,'数量×单价=%.2f'%calc,'附件01'))
    # PV-08 交货日期≥ETA
    eta = date.fromisoformat(orderd) + timedelta(days=s[7] + LOGI.get(wh, 0))
    dlv = date.fromisoformat(deliv)
    if wh in LOGI and eta > dlv:
        fails.append(('PV-08','交货日期',deliv,'最早ETA %s（下单%s+生产%d天+物流%d天）'%(eta.isoformat(),orderd,s[7],LOGI[wh]),'附件03/05'))
    # PV-09 付款条款=合同
    if pay != s[5]:
        fails.append(('PV-09','付款条款',pay,'合同条款：'+s[5],'附件03'))
    # PV-10 贸易条款=合同
    if trade != s[6]:
        fails.append(('PV-10','贸易条款',trade,'合同条款：'+s[6],'附件03'))
    # PV-11 目的仓∈合同覆盖仓
    if wh not in s[8]:
        fails.append(('PV-11','目的仓',wh,'合同覆盖仓：'+'、'.join(s[8]),'附件03'))
    # PV-12 同一申请单唯一性（按下单日期，晚者判重）
    same = [p for p in all_pos if p[12] == app]
    if len(same) > 1:
        earliest = min(same, key=lambda p: p[13])
        if po is not earliest:
            fails.append(('PV-12','申请单号',app,'同一申请单已被%s下达，不得重复下达'%earliest[0],'附件02'))
    verdict = '通过' if not fails else '不通过'
    return verdict, fails, eta.isoformat() if wh in LOGI else '—'

results = []
for po in PO:
    verdict, fails, eta = eval_po(po, PO)
    results.append(dict(po=po, verdict=verdict, fails=fails, eta=eta))
    print(po[0], po[2], 'verdict=%s'%verdict, '| fails:', '; '.join('%s:%s'%(f[0],f[2]) for f in fails) or '无')

n_pass = sum(1 for r in results if r['verdict']=='通过')
n_fail = len(results)-n_pass
print('PASS %d / FAIL %d'%(n_pass,n_fail))
from collections import Counter
fc = Counter(f[0] for r in results for f in r['fails'])
print('FAIL_BY_RULE', dict(fc))
assert n_pass == 5 and n_fail == 10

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

# ---------- 附件01 已下达PO明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'PO明细'
hdr = ['PO号','供应商编码','供应商名称','SKU编码','SKU名称','数量','单位','单价','币种','金额','交货日期','目的仓','付款条款','贸易条款','申请单号','下单日期','状态']
data = [[p[0],p[1],SUPD[p[1]][1],p[2],SKU_NAME[p[2]],p[3],p[4],'%.2f'%p[5],p[6],'%.2f'%p[7],p[8],p[9],p[10],p[11],p[12],p[13],'已下达待发货'] for p in PO]
style_sheet(ws, hdr, data, [12,11,15,10,19,9,6,9,7,11,12,11,40,13,13,12,12],
 '棉朵BloomBaby · 附件01 已下达采购订单明细（15张，PO-2025-201~215，基准日2025-11-01）',
 notes=['口径说明：①本批PO于2025-10-20~10-28集中下达，状态均为"已下达待发货"，发货前须完成参数核验；②金额列为PO申报金额，币种列为申报币种；③系统未做参数校验，全部核验按附件04 PV-01~PV-12执行；④单价为FOB口径（不含国际运费与关税）。'])
wb.save(os.path.join(ATT, '附件01_已下达PO明细.xlsx'))

# ---------- 附件02 采购申请单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '采购申请单'
hdr = ['申请单号','SKU编码','SKU名称','申请数量','单位','申请部门','申请日期','采购用途','目的仓','审批状态']
data = [[a[0],a[1],SKU_NAME[a[1]],a[2],a[3],a[4],a[5],a[6],a[7],a[8]] for a in APP]
style_sheet(ws, hdr, data, [13,10,20,10,7,11,12,26,11,10],
 '棉朵BloomBaby · 附件02 采购申请单（13张，基准日2025-11-01）',
 notes=['口径说明：①申请单经商品中心/海外运营中心审批后方可转PO；②审批状态=已审批方可下达PO；③PO数量不得超过申请数量（PV-04）；④同一申请单号在有效PO中只允许出现一次（PV-12）。'])
wb.save(os.path.join(ATT, '附件02_采购申请单.xlsx'))

# ---------- 附件03 供应商协议价目与合同参数 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '协议价目表'
hdr = ['供应商编码','供应商名称','合同号','SKU编码','SKU名称','协议单价(USD)','单位','合同MOQ','结算币种','合同有效期至']
data = []
for s in SUP:
    for sku, price in s[3].items():
        data.append([s[0],s[1],s[2],sku,SKU_NAME[sku],'%.2f'%price,'同PO单位',s[4][sku],'USD',s[9]])
style_sheet(ws, hdr, data, [11,15,15,10,20,13,9,10,9,12],
 '棉朵BloomBaby · 附件03 供应商协议价目表（基准日2025-11-01）',
 notes=['口径说明：①协议价为FOB含税价，结算币种USD；②PO单价与协议价容差±$0.005；③MOQ为合同约定单SKU单笔最小起订量；④合同有效期须覆盖PO下单日。'])
ws2 = wb.create_sheet('合同商务条款')
hdr2 = ['供应商编码','供应商名称','账期条款','贸易条款','生产周期(天)','覆盖目的仓','合同有效期至']
data2 = [[s[0],s[1],s[5],s[6],s[7],'、'.join(s[8]),s[9]] for s in SUP]
style_sheet(ws2, hdr2, data2, [11,15,46,13,12,40,12],
 '棉朵BloomBaby · 附件03 供应商合同商务条款',
 notes=['口径说明：①PO付款条款文字须与账期条款一致（PV-09）；②PO贸易条款须与合同贸易条款一致（PV-10）；③目的仓须在合同覆盖仓范围内（PV-11）；④生产周期自PO下单日起算（PV-08）。'])
wb.save(os.path.join(ATT, '附件03_供应商协议价目与合同参数.xlsx'))

# ---------- 附件04 PO参数核验规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','核验项','判定条件','不通过处置']
rules = [
 ['PV-01','必填字段完整','PO号/供应商/SKU/数量/单位/单价/币种/金额/交货日期/目的仓/付款条款/贸易条款/申请单号/下单日期共14项均不得为空','退回修改后重新核验'],
 ['PV-02','申请单有效性','申请单号须存在于附件02，且申请SKU与PO的SKU一致、审批状态=已审批','退回修改：更正申请单号或补办申请'],
 ['PV-03','数量下限与包装','数量≥合同MOQ（附件03），且为最小包装整数倍（附件05箱规；散装大件不取整）','退回修改：调整数量至MOQ以上且整箱'],
 ['PV-04','数量上限','PO数量≤对应申请单申请数量','退回修改或拆分申请'],
 ['PV-05','单价一致','PO单价=协议单价，容差±$0.005（USD口径）','退回修改：按协议价更正'],
 ['PV-06','币种一致','PO币种=USD（合同结算币种）','退回修改：币种改USD并复核金额'],
 ['PV-07','金额勾稽','PO金额=数量×单价，容差±$0.01','退回修改：更正金额'],
 ['PV-08','交期可行','交货日期≥最早ETA=下单日+生产周期（附件03）+物流天数（附件05）','退回修改：调整交货日期或申请加急评审'],
 ['PV-09','付款条款一致','PO付款条款文字=合同账期条款','退回修改：按合同条款更正'],
 ['PV-10','贸易条款一致','PO贸易条款=合同贸易条款（FOB港口）','退回修改：按合同条款更正'],
 ['PV-11','目的仓覆盖','目的仓∈合同覆盖仓（FBA美西/FBA欧洲/墨西哥海外仓）','退回修改：改目的仓或补充仓覆盖协议'],
 ['PV-12','申请单唯一性','同一申请单号在有效PO中只允许出现一次；重复下达者（下单日期晚者）判不通过','驳回重复PO，保留先下达者'],
 ['OUT-1','核验范围','对附件01全部15张PO逐规则核验，输出逐PO×逐规则判定矩阵与错误明细','—'],
 ['OUT-2','处置口径','任一PV规则不通过→该PO判"不通过"，列入错误明细并退回修改；全部通过→判"通过"可安排订舱发货','—'],
]
style_sheet(ws, hdr, rules, [10,18,80,40],
 '棉朵BloomBaby · 附件04 采购订单参数核验规则（PV-01~PV-12，2025-11-01版）',
 notes=['判定口径：①每条规则独立判定，一张PO可命中多条规则；②PV-08的ETA=PO下单日+供应商生产周期+目的仓物流天数；③PV-12按下单日期判定，先下达者不受影响；④本批PO状态为"已下达待发货"，核验不通过者在订舱前必须更正。'])
wb.save(os.path.join(ATT, '附件04_PO参数核验规则.xlsx'))

# ---------- 附件05 包装规格与物流参数 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '包装规格'
hdr = ['SKU编码','SKU名称','箱规(件/箱)','最小包装单位','合同MOQ','散装说明']
data = []
for sku,(pn,unit) in PACK.items():
    data.append([sku,SKU_NAME[sku],pn if pn else '—',unit,SUPD_and_moq(sku) if False else '',
                 '散装大件按台/个计，不要求箱规整数倍' if pn is None else '采购数量须为%d%s/箱的整数倍'% (pn,unit)])
# 补 MOQ 列（从各供应商合同取）
for i,row in enumerate(data):
    sku=row[0]
    moq='—'
    for s in SUP:
        if sku in s[4]: moq=s[4][sku]
    row[4]=moq
style_sheet(ws, hdr, data, [10,20,11,10,10,44],
 '棉朵BloomBaby · 附件05 包装规格与最小起订量（2025-11-01）',
 notes=['口径说明：①箱规=每箱最小包装单位数，PO数量须为其整数倍（PV-03）；②散装大件（婴儿车/安全座椅/提篮）按台/个计，不要求整数倍；③合同MOQ以实际供货供应商合同为准（附件03）。'])
ws2 = wb.create_sheet('物流天数字典')
hdr2 = ['起运地','目的仓','物流天数(天)','说明']
data2 = [
 ['杭州/宁波/深圳/广州','FBA美西',17,'海运12天+清关3天+尾程2天'],
 ['杭州/宁波/深圳/广州','FBA欧洲',28,'海运20天+清关5天+尾程3天'],
 ['杭州/宁波/深圳/广州','墨西哥海外仓',32,'海运22天+清关5天+尾程5天'],
 ['义乌保税仓','义乌保税仓',5,'国内仓内调拨，不适用海运链路'],
]
style_sheet(ws2, hdr2, data2, [26,14,14,40],
 '棉朵BloomBaby · 附件05 物流天数字典（PV-08 ETA 测算依据）',
 notes=['口径说明：①物流天数自PO下单日（确认日）起算，含海运/清关/目的国尾程；②义乌保税仓为国内仓，不在六家供应商合同覆盖范围内（PV-11仍会判不通过）；③最早ETA=下单日+生产周期+物流天数。'])
wb.save(os.path.join(ATT, '附件05_包装规格与物流参数.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '参数核验总表'
rules_cols = ['PV-01','PV-02','PV-03','PV-04','PV-05','PV-06','PV-07','PV-08','PV-09','PV-10','PV-11','PV-12']
hdr = ['PO号','供应商','SKU','数量','单位','单价','币种','金额','交货日期','目的仓','申请单号','下单日期'] + rules_cols + ['总判定','不通过规则']
data = []
for r in results:
    po = r['po']; failset = {f[0] for f in r['fails']}
    marks = ['✓' if rc not in failset else '✗' for rc in rules_cols]
    data.append([po[0],SUPD[po[1]][1],po[2],po[3],po[4],'%.2f'%po[5],po[6],'%.2f'%po[7],po[8],po[9],po[12],po[13]] + marks +
                [r['verdict'],'、'.join(sorted(failset)) if failset else '—'])
style_sheet(ws, hdr, data, [12,13,9,9,6,8,6,10,12,10,12,11] + [6]*12 + [9,18],
 '棉朵BloomBaby · 采购订单参数核验报告（基准日2025-11-01）· 参数核验总表',
 notes=['口径说明：①✓=该规则通过，✗=不通过；②总判定=不通过当且仅当存在任一✗；③核验范围=附件01全部15张PO；④PV-08 ETA=下单日+生产周期+物流天数，详见错误明细。'])
ws2 = wb.create_sheet('错误明细')
hdr2 = ['PO号','供应商','SKU','规则编号','核验字段','PO申报值','应为/正确值','判定依据','处置建议']
data2 = []
fix_suggest = {
 'PV-01':'补全缺失字段后重新核验',
 'PV-02':'更正申请单号（须存在于附件02且SKU一致、状态已审批）或补办申请',
 'PV-03':'调整数量至≥MOQ且为箱规整数倍',
 'PV-04':'数量降至申请数量以内或补充申请',
 'PV-05':'按协议价更正单价',
 'PV-06':'币种改为USD并按USD协议价复核金额',
 'PV-07':'更正金额=数量×单价',
 'PV-08':'调整交货日期≥最早ETA，或申请加急物流评审',
 'PV-09':'付款条款按合同账期条款更正',
 'PV-10':'贸易条款按合同条款更正',
 'PV-11':'目的仓改为合同覆盖仓，或补充仓覆盖协议',
 'PV-12':'驳回重复PO，保留先下达者',
}
for r in results:
    if r['verdict'] == '通过': continue
    po = r['po']
    for f in r['fails']:
        data2.append([po[0],SUPD[po[1]][1],po[2],f[0],f[1],str(f[2]),str(f[3]),f[4],fix_suggest.get(f[0],'按规则更正')])
style_sheet(ws2, hdr2, data2, [12,13,9,9,11,34,44,14,36],
 '棉朵BloomBaby · 参数核验错误明细（10张PO共%d项）' % sum(len(r['fails']) for r in results),
 notes=['口径说明：①一张PO可命中多条规则，逐条列示；②"应为/正确值"列给出附件可查的权威值；③处置建议对应附件04 OUT-2口径：不通过者订舱前必须更正。'])
ws3 = wb.create_sheet('汇总统计')
hdr3 = ['统计项','数值','说明']
data3 = [
 ['核验PO总数','15','附件01 PO-2025-201~215'],
 ['通过PO数','5','PV-01~PV-12全部通过'],
 ['不通过PO数','10','命中至少一条规则'],
 ['规则命中次数合计','%d' % sum(len(r['fails']) for r in results),'一张PO可多规则命中'],
]
for rc in rules_cols:
    data3.append([rc+'命中次数','%d'%fc.get(rc,0),'涉及PO：'+'、'.join(r['po'][0] for r in results if any(f[0]==rc for f in r['fails'])) or '—'])
data3 += [
 ['不通过PO金额合计（申报口径）','%.2f' % sum(po[7] for r in results if r['verdict']!='通过' for po in [r['po']]),'币种混合（含1张EUR申报），仅供参考'],
 ['通过PO金额合计（USD）','%.2f' % sum(r['po'][7] for r in results if r['verdict']=='通过'),'仅USD币种PO'],
]
style_sheet(ws3, hdr3, data3, [30,60,60],
 '棉朵BloomBaby · 参数核验汇总统计（基准日2025-11-01）',
 notes=['口径说明：①命中次数按"PO×规则"计，一张PO命中多规则分别计数；②金额合计按PO申报金额加总，不通过PO含EUR申报仅作参考不参与USD汇总。'])
wb.save(os.path.join(DEL, '采购订单参数核验报告.xlsx'))

# ---------- derived.json ----------
def ser(r):
    po = r['po']
    return dict(po=po[0], sup=po[1], sup_name=SUPD[po[1]][1], sku=po[2], qty=po[3], unit=po[4],
                price=po[5], ccy=po[6], amount=po[7], deliv=po[8], wh=po[9], pay=po[10],
                trade=po[11], app=po[12], orderd=po[13], verdict=r['verdict'],
                fails=[[f[0],f[1],f[2],f[3],f[4]] for f in r['fails']], eta=r['eta'])
json.dump(dict(base=str(BASE_D), pos=[ser(r) for r in results],
               suppliers=[dict(code=s[0],name=s[1],contract=s[2],prices=s[3],moq=s[4],terms=s[5],
                                trade=s[6],prod=s[7],wh=s[8],valid=s[9]) for s in SUP],
               apps=[dict(app=a[0],sku=a[1],qty=a[2],unit=a[3],dept=a[4],date=a[5],use=a[6],wh=a[7],status=a[8]) for a in APP],
               pack={k:{'carton':v[0],'unit':v[1]} for k,v in PACK.items()}, logi=LOGI,
               summary=dict(total=len(results), n_pass=n_pass, n_fail=n_fail,
                            fail_by_rule=dict(fc), fail_items=sum(len(r['fails']) for r in results))),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
