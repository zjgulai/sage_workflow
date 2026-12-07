#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务2 模拟交付物 attempt_deliverable.xlsx —— 模拟作答产物"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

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

# Sheet1 核验总表
ws = wb.active; ws.title = '证照核验总表'
sheet_title(ws, '棉朵BloomBaby · 门店开发 —— 《武汉店开业证照核验报告》（模拟作答）',
            '核验基准日2025-11-10｜开业日2026-02-01｜依据附件01 LIC-01~10')
hdr = ['清单编号','证照/档案','类别','办理状态','核验判定','判定级别','核验说明']
rows = [
 ['C1','营业执照（分公司）','主体证照','已取得','不一致-整改','整改项','USCC/名称/经营范围一致；经营场所仅至B1层未到L122'],
 ['C2','食品经营许可证','食品类','已受理未取得','跟进','跟进项','受理E420102-2025-00321，预计2025-12-15发证'],
 ['C3','消防合规','消防类','商场证明已取得/装修备案未提交','阻断','阻断项','武消验〔2025〕第118号√；装修备案未提交×，LIC-07缺一不可'],
 ['C4','从业人员健康证','人员类','5人：3有效/1过期/1未办','阻断','阻断项','苏念2026-01-08过期、赵一帆未取得；开业日当日须全部持证'],
 ['C5','食品安全员证书','人员类','未取得','阻断','阻断项','门店须≥1名，苏念报名中预计2025-12取得'],
 ['C6','店招/户外广告审批','其他','已提交未批复','跟进','跟进项','商场临时使用同意书2025-11-02，批复后30日备案'],
 ['C7','应售大件3C认证档案','档案类','部分归档','整改','整改项','已归档42项，BB-1100缺失补发中'],
 ['N1~N4','排污/特种设备/危化品/放射性','—','不适用','不适用','—','按LIC-09显式标注不适用及理由'],
]
for j,h in enumerate(hdr,1):
    cc=ws.cell(4,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,row in enumerate(rows):
    for j,v in enumerate(row,1):
        cc=ws.cell(5+i,j,v); cc.border=THIN; cc.alignment=WRAP
for col,w in zip('ABCDEFG',[10,26,10,30,14,10,60]): ws.column_dimensions[col].width=w
ws.append([]); ws.append(['核验结论','阻断项3类（C3/C4/C5），整改项2类（C1/C7），跟进项2类（C2/C6）；按LIC-10判「暂缓放行」'])

# Sheet2 阻断项整改清单
ws = wb.create_sheet('阻断项整改清单')
sheet_title(ws, '阻断项整改清单（开业前必须清零）')
hdr = ['序号','阻断项','涉及证照','问题描述','整改动作','责任人','完成时限','复核要求']
rows = [
 ['B1','消防备案缺失','C3b本店装修消防备案回执','装修方案已定稿但备案未提交','2025-12月装修进场后向区消防大队提交备案，取得回执归档','工程部+行政','2026-01-15前','消防+行政双人核验'],
 ['B2','健康证过期/缺失','C4从业人员健康证','苏念2026-01-08到期、赵一帆未取得','苏念12月复检换证；赵一帆2026-01-05体检后办理','人力资源+店长','2026-01-20前5人全部持证','逐人核验证号与有效期，开业日当日复核'],
 ['B3','食品安全员证书缺失','C5食品安全员证书','门店无食安员，苏念报名中','跟进证书取得，必要时增派已持证人员兼任','店长+行政','2026-01-10前','取得后登记证号张贴公示'],
]
for j,h in enumerate(hdr,1):
    cc=ws.cell(4,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,row in enumerate(rows):
    for j,v in enumerate(row,1):
        cc=ws.cell(5+i,j,v); cc.border=THIN; cc.alignment=WRAP
for col,w in zip('ABCDEFGH',[6,16,24,40,52,16,18,36]): ws.column_dimensions[col].width=w

# Sheet3 人员证件核验
ws = wb.create_sheet('人员证件核验')
sheet_title(ws, '从业人员证件核验明细（食品接触岗位5人）')
hdr = ['姓名','岗位','食品接触','健康证编号','有效期至','开业日状态','判定','备注']
rows = [
 ['苏念','店长','是','鄂卫食健字(2025)第04417号','2026-01-08','已过期','阻断','食安员证书报名中'],
 ['陈一诺','全职导购','是','鄂卫食健字(2025)第05120号','2026-09-30','有效','通过',''],
 ['林小满','全职导购','是','鄂卫食健字(2025)第05233号','2026-08-15','有效','通过',''],
 ['赵一帆','全职导购','是','—','—','未取得','阻断','预计2026-01-05取得'],
 ['王倩','理货/库管','是','鄂卫食健字(2025)第03876号','2026-10-20','有效','通过',''],
 ['周舟','社群运营（兼职）','否','—','—','不适用','—','线上岗位不需健康证'],
]
for j,h in enumerate(hdr,1):
    cc=ws.cell(4,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,row in enumerate(rows):
    for j,v in enumerate(row,1):
        cc=ws.cell(5+i,j,v); cc.border=THIN; cc.alignment=WRAP
for col,w in zip('ABCDEFGH',[10,18,10,26,14,14,10,40]): ws.column_dimensions[col].width=w
ws.append([]); ws.append(['汇总','食品接触岗位5人：有效3/过期1/未取得1；食安员证书0人——C4/C5均阻断（LIC-06）'])

# Sheet4 不适用跟进项
ws = wb.create_sheet('不适用跟进项')
sheet_title(ws, '不适用项、跟进项与预警项')
ws.append([]); ws.append(['一、不适用项（LIC-09）']); ws.cell(ws.max_row,1).font=Font(bold=True)
for j,h in enumerate(['项目','不适用理由'],1):
    cc=ws.cell(ws.max_row+1,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,r in enumerate([['排污许可证','母婴零售无排放环节'],['特种设备使用登记','门店无特种设备（电梯属商场）'],['危化品经营许可','不经营危化品'],['放射性物质许可','无放射性物质']], start=ws.max_row+2):
    ws.cell(i,1,r[0]).border=THIN; ws.cell(i,2,r[1]).border=THIN; ws.cell(i,2).alignment=WRAP
ws.append([]); ws.append(['二、跟进项']); ws.cell(ws.max_row,1).font=Font(bold=True)
for j,h in enumerate(['事项','当前状态','跟进动作','时限'],1):
    cc=ws.cell(ws.max_row+1,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,r in enumerate([['C2食品经营许可证','已受理未取得','每周督办至发证，发证后3日核验归档','2025-12-31前'],['C6店招审批','已提交未批复','批复后30日内正式备案','批复后30日'],['C1经营场所登记','仅至B1层未到L122','办理经营场所变更','30日内'],['C7 3C档案','BB-1100缺失','供应商补发后归档复核','开业前']], start=ws.max_row+2):
    for j,v in enumerate(r,1):
        cc=ws.cell(i,j,v); cc.border=THIN; cc.alignment=WRAP
ws.append([]); ws.append(['三、预警项']); ws.cell(ws.max_row,1).font=Font(bold=True)
for j,h in enumerate(['事项','预警说明'],1):
    cc=ws.cell(ws.max_row+1,j,h); cc.fill=HDR_FILL; cc.font=HDR_FONT; cc.border=THIN
for i,r in enumerate([['店长健康证到期','2026-01-08到期距开业日仅24天，避开春节体检高峰'],['食证发证缓冲','预计2025-12-15发证，与开业日缓冲约7周'],['营业执照年报','2026-06-30前报送2025年度报告']], start=ws.max_row+2):
    ws.cell(i,1,r[0]).border=THIN; ws.cell(i,2,r[1]).border=THIN; ws.cell(i,2).alignment=WRAP
for col,w in zip('ABCD',[24,40,52,16]): ws.column_dimensions[col].width=w

# Sheet5 放行判定
ws = wb.create_sheet('放行判定')
sheet_title(ws, '开业放行判定与建议')
for t in [
 '核验结论：存在3类阻断项（C3消防备案/C4健康证/C5食品安全员证书），按LIC-10判定「暂缓放行」。',
 '放行条件：三项阻断全部清零并经行政+法务双人复核后，方可判定「同意开业」。',
 '时限逻辑：B1(2026-01-15)/B2(2026-01-20)/B3(2026-01-10)均有开业前整改窗口；任一逾期未清零维持暂缓并顺延开业评估。',
 '整改项（C1经营场所变更/C7 3C补齐）与跟进项（C2发证/C6备案）不阻断当前判定，但须纳入开业前复核清单。',
]: ws.append([t])
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP
ws.column_dimensions['A'].width=120

wb.save(OUT)
print('saved', OUT)
