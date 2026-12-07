#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模拟作答交付物：solver视角的可售率监控报告xlsx（结构独立于golden deliverable）"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TMP = os.path.join(BASE, 'tmp')
OUT = os.path.join(BASE, 'simulation', 'attempt_deliverable.xlsx')
d = json.load(open(os.path.join(TMP, 'derived.json')))

HDR = PatternFill('solid', fgColor='4472C4'); HF = Font(color='FFFFFF', bold=True, size=10)
T = Font(bold=True, size=12, color='1F4E79'); THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def tbl(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR; c.font=HF; c.border=THIN
        c.alignment=Alignment(horizontal='center', vertical='center', wrap_text=True)
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

wb = Workbook()

# Sheet1 门店可售率
ws = wb.active; ws.title = '门店可售率'
ws.cell(1,1,'门店商品可售率月度监控报告（2025-10）').font=T
ws.cell(2,1,'口径AV-01~AV-09；基准日2025-10-31').font=Font(size=9, color='555555')
rows=[]
for st in d['stores']:
    s=d['summary'][st['code']]
    rows.append([s['name'], s['total'], s['sellable'], f"{s['rate']*100:.2f}%", s['level'],
                 s['total']-s['sellable'], s['oos_sku'], s['oos_days'], s['loss_cny']])
t=d['total']
rows.append(['全渠道合计', t['total'], t['sellable'], f"{t['rate']*100:.2f}%", '—',
             t['total']-t['sellable'], t['oos_sku'], t['oos_days'], t['loss_cny']])
tbl(ws,4,['门店','应售SKU','可售SKU','可售率','分级','不可售SKU','断货SKU','断货天数','损失估算CNY'],
    rows,[24,10,10,10,12,12,10,10,14])
for c in ws[ws.max_row]: c.font=Font(bold=True)
ws.append([])
for line in ['· 洛杉矶82.61%触发红色严重预警，3个工作日内提交整改清单（AV-09）。',
             '· 全渠道可售率90.24%（111/123），断货SKU 15个、断货天数124天、损失估算¥12,905.20。']:
    ws.append([line])

# Sheet2 断货SKU明细
ws = wb.create_sheet('断货SKU明细')
ws.cell(1,1,'断货SKU清单（AV-03，按断货天数降序）').font=T
ws.cell(2,1,'断货SKU=应售∧销量>0∧断货天数>0；月末已恢复可售者单独标注').font=Font(size=9,color='555555')
# rebuild detail rows from derived loss_detail + sales info embedded? derived has loss_detail only w/o qty
# use unsellable+known oos list from derived loss_detail
rows=[]
for st in d['stores']:
    s=d['summary'][st['code']]
    for ld in sorted(s['loss_detail'], key=lambda x:-x['days']):
        rows.append([s['name'], ld['sku'], ld['days'], ld['qty'], round(ld['est_cny'],2)])
tbl(ws,4,['门店','SKU编码','断货天数','10月销量(件)','损失估算(CNY)'],rows,[24,10,12,14,16])

# Sheet3 不可售SKU明细
ws = wb.create_sheet('不可售SKU明细')
ws.cell(1,1,'不可售SKU清单（AV-01，12个）').font=T
ws.cell(2,1,'不可售=应售∧(可用库存≤0 或 状态∉{在售,清仓})').font=Font(size=9,color='555555')
rows=[]
for st in d['stores']:
    s=d['summary'][st['code']]
    for u in s['unsellable']:
        rows.append([s['name'], u['sku'], u['pname'], u['cat'], u['status'], u['avail'], u['note']])
tbl(ws,4,['门店','SKU编码','商品名称','门店品类','SKU状态','可用库存','原因备注'],rows,[24,10,22,10,12,12,56])

# Sheet4 根因与建议
ws = wb.create_sheet('根因与建议')
ws.cell(1,1,'根因分类与补货整改建议').font=T
ws.cell(2,1,'根因分类：供应链缺货/质量整改/临期冻结/盘点差异/需求波动/大件调拨').font=Font(size=9,color='555555')
ROOT=[
 ['供应链缺货','LA NB-DB01海运延误12d、CS-200大件转运8d、TK-100断货未补9d；CD FM-02开学季断货7d',
  '北美T+7补货SLA；LA 11-08前NB-DB01到仓；大件美西仓安全库存≥10件'],
 ['质量整改','LA FM-02包装抽检下架15d；SEA CM-90床垫整批抽检下架20d',
  'AV-06放行后次月恢复；替代陈列SC-250+PT-03/BS-4P；质检进度每日跟踪'],
 ['临期冻结','SH NB-DB02、SEA MP-60、AUS BS-300效期<6个月',
  '退换货7个工作日闭环；临期预警提前60天；11月新批次替代'],
 ['盘点差异','SH MP-60账实差异待复核；AUS SW-60差异调整后断货',
  'AV-04实盘为准；双人复核；3个工作日内提交差异说明'],
 ['需求波动/调拨','CD FM-02开学季需求旺盛；SH BB-1000调拨CD店断货3d',
  '开学季备货模型上调；门店间调拨提前3天报备'],
]
tbl(ws,4,['根因分类','涉及SKU与证据','处置建议与时限'],ROOT,[14,70,60])
ws.append([])
ws.append(['口径说明：断货≠不可售（成都TK-100/西雅图NB-Pull断货后恢复可售仍计断货）；清仓品可售须标注；在途库存不计可用库存；损失估算=断货天数÷30×销量×USD价×7.10。'])
wb.save(OUT)
print('saved', OUT)
