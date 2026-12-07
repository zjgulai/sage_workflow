#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务1 模拟交付物 attempt_deliverable.xlsx —— 模拟作答产物（按附件规则复算）"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(os.path.join(BASE, 'tmp', 'derived.json')))
OUT = os.path.join(BASE, 'simulation', 'attempt_deliverable.xlsx')

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text, note=''):
    ws.cell(1,1,text).font = TITLE_FONT
    if note: ws.cell(2,1,note).font = NOTE_FONT

wb = Workbook()

# Sheet1 审批申请总表
ws = wb.active; ws.title = '审批申请总表'
sheet_title(ws, '棉朵BloomBaby · 门店开发 —— 《2026年Q1新店开业审批申请包》（模拟作答）',
            '申请部门：区域运营中心｜申请日期：2025-11-03｜审批批次：2025-11-10区域运营审批会')
for i,(k,v) in enumerate([
    ('项目名称','2026年Q1国内新体验店开业项目'),
    ('拟开业门店','武汉楚河汉街体验店（武汉市江汉区楚河汉街万达广场B1层L122铺）'),
    ('目标开业日','2026-02-01'),
    ('审批建议','推荐WH武汉楚河汉街体验店，按AP-02属≤150万元档，由区域运营总监审批'),
    ('推荐点位总投资','124万元'),
    ('推荐点位投资回收期','1.73年（≤4.0年，AP-03通过）'),
    ('其余候选点位结论','NJ南京IFC：回收期5.38年>4.0且未达盈亏平衡安全边际，门槛不通过；HZ2杭州天目里：证照不可行（AP-07）'),
    ('材料齐套性','MAT-01~07齐备，MAT-08待区域运营总监签字，提交前补签'),
    ('风险摘要','详见风险评估表；附加条件：装修补贴15万须签约入合同、MAT-08补签、M4证照督办'),
], start=4):
    ws.cell(i,1,k).font=Font(bold=True); ws.cell(i,2,v).alignment=WRAP
ws.column_dimensions['A'].width=22; ws.column_dimensions['B'].width=110

# Sheet2 投资回收测算
ws = wb.create_sheet('投资回收测算')
sheet_title(ws, '三候选点位投资回收测算（稳定期=开业后第4个月起常态月；单位：元）',
            '公式见附件01 AP-03：回收期=总投资÷年净现金流')
hdr = ['点位','总投资(元)','月固定成本(元/月)','月销售额预测(元)','月毛利(元)','月净现金流(元)','年净现金流(元)','投资回收期(年)','AP-03判定']
rows = []
for code in ('WH','NJ','HZ2'):
    c = d['calc'][code]
    rows.append([c.get('name',code), c['total_inv'], c['fixed'], c['sales'], c['gross'], c['net_m'], c['net_y'], c['payback'], '通过' if c['payback']<=4 else '不通过'])
names = {s['code']: s['name'] for s in d['sites']}
for r in rows: r[0] = names.get(r[0], r[0])
for j,h in enumerate(hdr,1):
    cc=ws.cell(4,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,row in enumerate(rows):
    for j,v in enumerate(row,1):
        cc=ws.cell(5+i,j,v); cc.border=THIN
        if isinstance(v,float): cc.number_format='#,##0.00'
for col,w in zip('ABCDEFGHI',[22,13,16,17,14,15,15,14,10]): ws.column_dimensions[col].width=w

# Sheet3 门槛核对表
ws = wb.create_sheet('门槛核对表')
sheet_title(ws, 'AP-01~AP-10门槛逐项核对（√=通过，×=不通过）')
hdr = ['规则编号','规则名称','WH武汉楚河汉街','NJ南京IFC','HZ2杭州天目里','判定说明']
rows = [
 ['AP-01','审批材料清单','√','√','√','八项材料齐备，MAT-08待签字'],
 ['AP-02','投资分级审批权限','√','√','√','WH/HZ2≤150万档；NJ=188万属总经理档'],
 ['AP-03','投资回收期≤4.0年','√ 1.73年','× 5.38年','√ 3.60年',''],
 ['AP-04','盈亏平衡安全边际≥1.25倍','√','×','√','NJ预测392,150<407,386.36'],
 ['AP-05','坪效≥国内均值×0.85','√ 1,722.8','√ 1,634.0','√ 1,591.6','下限1,530.47'],
 ['AP-06','编制5~8人','√ 5人','√ 7人','√ 6人',''],
 ['AP-07','证照可行性','√','√','×','HZ2消防验收主体责任不清+食品经营许可不予办理'],
 ['AP-08','首批库存≤月销售额×2.0','√ 46万','√ 62万','√ 50万',''],
 ['AP-09','预测参数合理性','√','√','√','转化率≤16.04%、客单价≤359.4元'],
 ['AP-10','提交要求','√','√','√','2025-11-15前提交'],
 ['汇总','门槛通过数','10/10','8/10','9/10',''],
]
for j,h in enumerate(hdr,1):
    cc=ws.cell(4,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,row in enumerate(rows):
    for j,v in enumerate(row,1):
        cc=ws.cell(5+i,j,v); cc.border=THIN; cc.alignment=WRAP
for col,w in zip('ABCDEF',[10,20,16,16,16,52]): ws.column_dimensions[col].width=w

# Sheet4 材料齐套性检查
ws = wb.create_sheet('材料齐套性检查')
sheet_title(ws, 'MAT-01~MAT-08审批材料齐套性检查（AP-01）')
hdr = ['材料编号','材料名称','内容要求','提交状态','备注']
rows = [
 ['MAT-01','新店选址可行性报告','商圈客流+竞品+租金+证照状态','√','三点位证照状态均有实地核查'],
 ['MAT-02','投资预算与回收测算表','总投资分项+固定成本+预测+回收期','√',''],
 ['MAT-03','门店编制与人员计划','编制/岗位/薪酬/到岗时限','√',''],
 ['MAT-04','开业里程碑计划','签约→开业全节点','√','M1~M8完整'],
 ['MAT-05','证照办理清单与责任人','证照清单+责任人','√',''],
 ['MAT-06','风险评估与退出机制说明','风险+租约/转让/撤店条款','√',''],
 ['MAT-07','现有门店经营基准对照分析','预测vs现有店基准','√',''],
 ['MAT-08','审批申请表（签字版）','申请人/部门/日期/意见栏','△','已填列待区域运营总监签字'],
]
for j,h in enumerate(hdr,1):
    cc=ws.cell(4,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,row in enumerate(rows):
    for j,v in enumerate(row,1):
        cc=ws.cell(5+i,j,v); cc.border=THIN; cc.alignment=WRAP
for col,w in zip('ABCDE',[10,26,44,12,44]): ws.column_dimensions[col].width=w
ws.append([]); ws.append(['结论','MAT-01~07齐备、MAT-08待签字；按AP-01签字不全不予受理，须提交前补签'])

# Sheet5 风险评估与审批建议
ws = wb.create_sheet('风险评估与审批建议')
sheet_title(ws, '风险评估、审批建议与附加条件')
ws.append([]); ws.append(['一、主要风险与应对']); ws.cell(ws.max_row,1).font=Font(bold=True)
for i,r in enumerate(d['risks'], start=ws.max_row+1):
    ws.cell(i,1,r[0]); ws.cell(i,2,r[1]); ws.cell(i,3,r[3]).alignment=WRAP
ws.append([]); ws.append(['二、审批建议']); ws.cell(ws.max_row,1).font=Font(bold=True)
for t in [
 '1. 推荐WH武汉楚河汉街体验店：唯一10/10门槛全通过点位；总投资124万元属AP-02≤150万档，由区域运营总监审批；回收期1.73年。',
 '2. NJ南京IFC：回收期5.38年超AP-03上限且未达AP-04安全边际，本批次不通过；租金下浮≥15%可重新测算。',
 '3. HZ2杭州天目里：证照不可行（AP-07），出局。',
 '4. 附加条件：①装修补贴15万签约入合同；②MAT-08补签；③M4证照每周督办，2026-01-10前未受理启动延期开业预案。',
]: ws.append([t])
for col,w in zip('ABC',[8,16,100]): ws.column_dimensions[col].width=w

wb.save(OUT)
print('saved', OUT)
