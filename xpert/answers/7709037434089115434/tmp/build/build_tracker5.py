# -*- coding: utf-8 -*-
"""第五阶段：口径与规则说明页、页签排序、保存终稿。"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = '/Users/pray/project/xpert/answers/7709037434089115434'
OUT = BASE_DIR + '/tmp/build/BF-150受影响客户处置跟踪表_新.xlsx'

TITLE_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F3864')
H_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
CELL = Font(name='微软雅黑', size=10)
BOLD = Font(name='微软雅黑', size=10, bold=True, color='1F3864')
H_FILL = PatternFill('solid', fgColor='305496')
GRP_FILL = PatternFill('solid', fgColor='D9E1F2')
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
LFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)

wb = openpyxl.load_workbook(OUT)
s = wb.create_sheet('口径与规则说明')
s.merge_cells('A1:B1')
s['A1'] = 'BF-150受影响客户处置跟踪表 — 口径与规则说明（依据附件02 RR-2025、附件03 CC-2025、附件05数据口径）'
s['A1'].font = TITLE_FONT; s.row_dimensions[1].height = 28
s.append(['项目', '口径/规则（本表全部数字均可由附件01台账921行原始记录按此复算）'])
for c in ('A2', 'B2'):
    s[c].font = H_FONT; s[c].fill = H_FILL; s[c].alignment = CEN; s[c].border = BORDER

content = [
    ('G', '一、跟踪范围与基准'),
    ('', '跟踪对象：90天窗口全部BF-150订单921单、968件（批次无法逐单验证，全部通知）；订单粒度=一单一客户。'),
    ('', '审批编号XL-2025-058（2025-11-28批准）；跟踪基准日2025-12-15；金额币种USD，台账金额=件数×92已全量校验一致（0差异）。'),
    ('G', '二、RR-01 优先级派生（明细G/H/I列）'),
    ('', '基础分级：P0=Amazon EU（欧盟GPSR辖区）；P1=Amazon US/Shopify独立站/TikTok Shop；P2=Mercado Libre墨西哥/天猫国际/京东国际/线下门店。'),
    ('', '升档规则：订单件数≥3升一级，P2→P1、P1→P0，P0封顶。全表仅3单件数=3且均为Amazon US（BF-00001/BF-00108/BF-00220），由P1升P0；派生结果P0=180、P1=567、P2=174。'),
    ('G', '三、RR-02/03/04 批次与SLA时点'),
    ('', '通知批次日/截止日：P0=12-04/12-05；P1=12-07/12-08；P2=12-11/12-12（按派生后的优先级取数）。'),
    ('', '响应SLA（自通知日）：P0=72h（3天）、P1=5天、P2=10天；逾期未响应按RR-03升级渠道运营经理人工跟进（明细P列“响应SLA逾期”预警，共251单）。'),
    ('', '处置SLA（自通知日）：P0=7天、P1=14天、P2=21天；处置截止日=通知日期+处置SLA天数（明细T列公式）。'),
    ('G', '四、SLA判定五值与判定顺序（明细U列，权威规则=附件02“SLA判定口径”表）'),
    ('', '1) 达成：处置状态=已完成且完成日期≤处置截止日（含通知迟到但按时完成的情形）；共198单。'),
    ('', '2) 豁免-换货待到货：处置方式=换货-供应商直发且处置截止日<2026-01-15，改进批次到货前物理不可完成，不计逾期；共158单。'),
    ('', '3) 通知逾期：未通知/通知异常且末次发送-重试-排期日>该单优先级通知截止日，或已通知但通知日期>批次截止日；共69单（未通知30+重试34+迟到5）。'),
    ('', '4) 处置逾期：已通知且处置截止日已过仍未完成（含处理中/未开始/异常/完成日晚于截止日28单）；共96单。'),
    ('', '5) 进行中：已通知、处置截止日未到且未完成；共400单。五项合计198+158+69+96+400=921。'),
    ('G', '五、口径衔接的三条专项处理（在规则原文基础上的可复算执行口径，逐单可追溯）'),
    ('', '① 异常标记=1的换货单（4单：BF-00005/BF-00289/BF-00356/BF-00573）已触发RR-06升级机制，不纳入“换货待到货”豁免，按通知/处置时点正常判定（其中BF-00356处置截止12-11已过→处置逾期，BF-00005同时通知逾期，另2单进行中）。'),
    ('', '② 通知逾期与换货豁免竞合时通知逾期优先：通知合规缺陷独立揭示（BF-00006换货待发货但12-09才通知，晚于P1截止12-08→通知逾期）；该单01-15后仍须发货，在例外5附注跟踪。'),
    ('', '③ 6单“已完成但完成日期缺失”（异常标记=2，数据异常）：无完成日期无法证明按时达成，除BF-00002同时构成通知逾期判通知逾期外，其余5单暂列进行中，24h补录后按处置截止日重判；CC-2025明确其成本仍按已完成口径计提。'),
    ('G', '六、CC-2025 成本核销（成本核销CC-2025页，明细W/X/Y列）'),
    ('', '单位成本：退款件=92 USD/件；非FBA渠道（Shopify/TikTok/ML/天猫京东/线下）另加退货运费补贴8，即100/件；Amazon US/EU为FBA，平台承担逆向物流（0.5/件处理费已在审批测算，本表不重复）；换货件=62/件（新品45+物流17）。'),
    ('', '三档互斥划分并覆盖921单：已完成=处置状态“已完成”232单/247件/23,436；处理中=其余已选方式未完成单（含异常、待客户确认退货）337单/351件/27,700；未触达=未通知/通知异常/未有效响应（即处置状态“未开始”）352单/370件/35,760，未选方式一律按退款-退货口径计，为乐观下限。'),
    ('', '预计处置总成本=23,436+27,700+35,760=86,896 USD；换货2026-01-15前不可能完成，故“已核销-换货”恒为0。'),
    ('G', '七、数据噪声与质量校验'),
    ('', 'Mercado Libre墨西哥下单日期为dd/mm/yyyy（其余yyyy-mm-dd）；下单日期不参与任何SLA/成本计算，已按原样保留，不影响结果。'),
    ('', '全量校验：金额=件数×92（0差异）；响应/完成日期无早于通知日等逻辑冲突（0异常）；分渠道通知数与附件04回执逐格对账差异为0；异常标记1=29单处置异常、2=6单数据异常，与异常原因字段一一对应。'),
    ('G', '八、复算与公式说明'),
    ('', '明细表G/H/I/L/O/P/T/W/X/Y列及两张汇总页、成本页、例外总表均为Excel公式（COUNTIFS/SUMIFS/日期加法），修改台账源字段后自动重算；SLA判定（U列）与判定依据（V列）为按上述顺序对文本状态分支的派生结果，每单V列列明具体截止日与命中规则，可人工复核。'),
]
rr = 3
for kind, text in content:
    s.cell(rr, 1, '' if kind == '' else '规则项')
    s.cell(rr, 2, text)
    for cc in (1, 2):
        x = s.cell(rr, cc); x.border = BORDER; x.alignment = LFT
        x.font = BOLD if kind == 'G' else CELL
        if kind == 'G':
            x.fill = GRP_FILL
    if kind == 'G':
        s.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    rr += 1
s.column_dimensions['A'].width = 14
s.column_dimensions['B'].width = 130
s.freeze_panes = 'A3'

order = ['跟踪总览', '客户处置明细', '分层与渠道汇总', '渠道汇总与回执对账', '成本核销CC-2025',
         '例外清单总表', '例外1_处置异常', '例外2_数据异常', '例外3_P0未触达', '例外4_通知逾期',
         '例外5_换货待到货', '口径与规则说明']
wb._sheets = [wb[name] for name in order]
wb.active = 0
wb.save(OUT)
print('final saved; sheets:', wb.sheetnames)
