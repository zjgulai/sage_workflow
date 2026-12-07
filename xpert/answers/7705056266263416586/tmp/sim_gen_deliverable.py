#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 simulation/attempt_deliverable.xlsx（黑五广告投放目标定义表）。"""
import sys
sys.path.insert(0, '/Users/pray/project/xpert/answers/7705056266263416586/tmp')
from sim_blind_calc import compute, SUM_GMV
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

budgets, res = compute()
OUT = '/Users/pray/project/xpert/answers/7705056266263416586/simulation/attempt_deliverable.xlsx'

thin = Border(*[Side(style='thin')]*4)
hdr_fill = PatternFill('solid', fgColor='D9E1F2')
tot_fill = PatternFill('solid', fgColor='FFF2CC')

def style_header(ws, ncols, row=1):
    for cell in ws[row]:
        cell.font = Font(bold=True); cell.fill = hdr_fill; cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = ws.cell(row=row+1, column=1)

wb = Workbook()

# Sheet1 口径与规则
ws = wb.active; ws.title = '口径与规则'
rows = [
 ['棉朵BloomBaby · 《黑五广告投放目标定义表》——口径与规则说明'],
 ['投放窗口','2025-11-28~12-02（5天）；历史参照窗口2025-09-01~10-31（60天）'],
 ['总预算','90,000 USD（5天合计，日均18,000）'],
 ['R-01 预算分配','预算_i=90,000×(campaign_i历史广告归因GMV/Σ历史广告归因GMV=201,860)，取整至美元，尾差6美元按小数部分从大到小补至C04/C06/C07/C09/C10/C13各+1；全部落在C-01≤20,000与C-02≥2,000区间内'],
 ['R-02 目标ROAS','max(保本ROAS×1.30, 历史ROAS×0.90)；保本ROAS=1/毛利率（用附件03表列值）；13个campaign全部由历史ROAS×0.90主导'],
 ['R-03~06 推导','目标GMV=预算×目标ROAS；目标订单=GMV/AOV(建议零售价)；目标CPA=预算/订单=AOV/ROAS；目标点击=订单/渠道CVR基准；目标曝光=点击/渠道CTR基准（Amazon SP 0.35%/12.0%、TikTok Shop 1.80%/2.8%、Google Shopping 0.90%/4.5%）'],
 ['目标类型','按SKU角色映射：BB-1000/CS-200→拉新获客，NB-DB01→复购召回，其余6个SKU→销量转化（与附件02/03预映射一致）'],
 ['数值精度','GMV/订单/CPA列示2位小数；点击/曝光按公式取整至整数；全部数字可由附件01~05复算'],
 ['合规','母婴类目广告禁止绝对化用语/医疗功效宣称，价格须为活动到手价——素材侧执行要求，不影响本表数值'],
]
for r in rows: ws.append(r)
ws['A1'].font = Font(bold=True, size=13)
ws.column_dimensions['A'].width = 18
ws.column_dimensions['B'].width = 120
for row in ws.iter_rows(min_row=2):
    row[0].font = Font(bold=True); row[0].alignment = Alignment(vertical='top')
    row[1].alignment = Alignment(vertical='top', wrap_text=True)

# Sheet2 目标定义明细
ws = wb.create_sheet('目标定义明细')
ws.append(['campaign ID','渠道','SKU编码','商品名称','目标类型','预算(USD)','历史ROAS','目标ROAS','保本ROAS×1.30','目标GMV(USD)','目标订单','目标CPA(USD)','目标点击','目标曝光(PV)','保本校验'])
for r in res:
    ok = '通过' if r['tgt_roas'] >= r['br_used']*1.30 - 1e-9 else '不通过'
    ws.append([r['cid'], r['ch'], r['sku'], r['name'], r['typ'], r['budget'], r['hroas'],
               round(r['tgt_roas'],2), round(r['br_term'],4), round(r['tgt_gmv'],2),
               round(r['tgt_orders'],2), round(r['tgt_cpa'],2), round(r['tgt_clicks']),
               round(r['tgt_impr']), ok])
# 合计行
tg=sum(r['tgt_gmv'] for r in res); to=sum(r['tgt_orders'] for r in res)
tc=sum(r['tgt_clicks'] for r in res); ti=sum(r['tgt_impr'] for r in res)
ws.append(['合计','—','—','—','—',90000,'—','—','—',round(tg,2),round(to,2),'—',round(tc),round(ti),'—'])
for c in ws[ws.max_row]: c.font=Font(bold=True); c.fill=tot_fill; c.border=thin
style_header(ws,15)
widths=[9,12,10,18,10,10,9,9,12,13,11,11,11,14,10]
for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.border=thin; cell.alignment=Alignment(vertical='center')
        if isinstance(cell.value,float):
            cell.number_format='#,##0.00'

# Sheet3 分类型汇总
ws = wb.create_sheet('分类型汇总')
ws.append(['目标类型','campaign数','预算(USD)','预算占比','目标GMV(USD)','目标订单','目标点击','目标曝光(PV)'])
from collections import defaultdict
agg=defaultdict(lambda:[0,0.0,0.0,0.0,0.0,0.0])
for r in res:
    a=agg[r['typ']]; a[0]+=1; a[1]+=r['budget']; a[2]+=r['tgt_gmv']; a[3]+=r['tgt_orders']; a[4]+=r['tgt_clicks']; a[5]+=r['tgt_impr']
order=['拉新获客','复购召回','销量转化']
for t in order:
    a=agg[t]
    ws.append([t,a[0],a[1],f"{a[1]/90000*100:.2f}%",round(a[2],2),round(a[3],2),round(a[4]),round(a[5])])
ws.append(['合计',13,90000,'100.00%',round(tg,2),round(to,2),round(tc),round(ti)])
for c in ws[ws.max_row]: c.font=Font(bold=True); c.fill=tot_fill; c.border=thin
style_header(ws,8)
for i,w in enumerate([12,11,12,10,14,11,11,14],1): ws.column_dimensions[get_column_letter(i)].width=w
for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.border=thin; cell.alignment=Alignment(vertical='center')
        if isinstance(cell.value,float): cell.number_format='#,##0.00'
ws.append([])
ws.append(['注：目标类型按SKU角色映射（附件03/05）；拉新获客=高客单大件BB-1000/CS-200，复购召回=高频耗材NB-DB01，销量转化=中低客单连带品其余6个SKU；分渠道预算：Amazon SP 42,935 / TikTok Shop 32,521 / Google Shop 14,544（合计90,000）。'])
ws.cell(row=ws.max_row,column=1).alignment=Alignment(wrap_text=True,vertical='top')
ws.merge_cells(start_row=ws.max_row,start_column=1,end_row=ws.max_row,end_column=8)
ws.row_dimensions[ws.max_row].height=30

wb.save(OUT)
print('saved', OUT)
