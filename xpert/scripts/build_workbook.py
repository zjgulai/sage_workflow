# -*- coding: utf-8 -*-
"""构建《客服知识KB-v2025.11.09.1-hotfix.1发布执行单》"""
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

REPO_ROOT = Path(__file__).resolve().parent.parent
V = json.load(open(REPO_ROOT / 'scripts' / 'verdicts.json', encoding='utf-8'))

# ---------- 调色板与样式 ----------
C_TITLE = '3370FF'   # 主题深蓝
C_SUB = '133C9A'     # 次级深蓝
C_SUM = 'E1EAFF'     # 浅蓝摘要
C_LINE = 'B8C7D9'    # 边框灰蓝
C_HEAD = 'D9E2F3'    # 表头浅蓝
C_GREEN = 'E2F0DA'; F_GREEN = '1E7B34'
C_RED = 'FCE4E4';   F_RED = 'C00000'
C_AMBER = 'FFF2CC'; F_AMBER = '9C6500'
C_GRAY = 'F2F2F2';  F_GRAY = '808080'
FONT_CN = '微软雅黑'

thin = Side(style='thin', color=C_LINE)
BORDER_ALL = Border(left=thin, right=thin, top=thin, bottom=thin)
BOTTOM = Border(bottom=Side(style='thin', color=C_LINE))
TOP_BOTTOM = Border(top=Side(style='thin', color=C_LINE), bottom=Side(style='thin', color=C_LINE))

F_BASE = Font(name=FONT_CN, size=10, color='333333')
F_BOLD = Font(name=FONT_CN, size=10, bold=True, color='333333')
F_TITLE = Font(name=FONT_CN, size=15, bold=True, color='FFFFFF')
F_SECT = Font(name=FONT_CN, size=11, bold=True, color='FFFFFF')
F_WHITE_BOLD = Font(name=FONT_CN, size=10, bold=True, color='FFFFFF')
F_NOTE = Font(name=FONT_CN, size=9, color='808080')

AL_C = Alignment(horizontal='center', vertical='center', wrap_text=True)
AL_L = Alignment(horizontal='left', vertical='center', wrap_text=True)

FILL_TITLE = PatternFill('solid', fgColor=C_TITLE)
FILL_SUB = PatternFill('solid', fgColor=C_SUB)
FILL_SUM = PatternFill('solid', fgColor=C_SUM)
FILL_HEAD = PatternFill('solid', fgColor=C_HEAD)
FILL_GREEN = PatternFill('solid', fgColor=C_GREEN)
FILL_RED = PatternFill('solid', fgColor=C_RED)
FILL_AMBER = PatternFill('solid', fgColor=C_AMBER)
FILL_GRAY = PatternFill('solid', fgColor=C_GRAY)

wb = Workbook()
wb.remove(wb.active)

def style_cell(c, font=F_BASE, fill=None, align=AL_L, border=BORDER_ALL):
    c.font = font
    if fill: c.fill = fill
    c.alignment = align
    c.border = border

def title_block(ws, text, ncols, row=1, height=30):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = F_TITLE; c.fill = FILL_TITLE; c.alignment = AL_C
    for j in range(1, ncols + 1):
        ws.cell(row, j).fill = FILL_TITLE
    ws.row_dimensions[row].height = height

def section(ws, text, ncols, row):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = F_SECT; c.fill = FILL_SUB; c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    for j in range(1, ncols + 1):
        ws.cell(row, j).fill = FILL_SUB
    ws.row_dimensions[row].height = 22

def header_row(ws, headers, row):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        style_cell(c, font=F_WHITE_BOLD, fill=FILL_TITLE, align=AL_C)
    ws.row_dimensions[row].height = 28

def set_widths(ws, widths):
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

def gate_style(val):
    if val is True:  return FILL_GREEN, Font(name=FONT_CN, size=10, bold=True, color=F_GREEN), '通过'
    if val is False: return FILL_RED,   Font(name=FONT_CN, size=10, bold=True, color=F_RED), '不通过'
    return FILL_GRAY, Font(name=FONT_CN, size=10, color=F_GRAY), '—'

def conclusion_style(v):
    return {'发布': (FILL_GREEN, F_GREEN), '排除': (FILL_RED, F_RED), '延期': (FILL_AMBER, F_AMBER)}[v]

BOT = {
    'Amazon US': 'KB-BOT-AMZ-US', 'Amazon DE': 'KB-BOT-AMZ-DE', 'Amazon UK': 'KB-BOT-AMZ-UK',
    'TikTok Shop US': 'KB-BOT-TT-US', 'TikTok Shop UK': 'KB-BOT-TT-UK',
    'Mercado Libre MX': 'KB-BOT-ML-MX', '独立站US': 'KB-BOT-SF-US', '独立站EU': 'KB-BOT-SF-EU',
}
def bots_of(channels):
    return '、'.join(BOT[x.strip()] for x in channels.split('、'))

DEST = {
    'KB-HF-003': '退回补齐二级审核；审核通过后转入v2025.11.22常规版本候选池重新排期，审核未完成前不得发布',
    'KB-HF-005': '退回西语客服组修改并重新通过西语复核；复核通过后转入v2025.11.22候选池，未通过前整条冻结',
    'KB-HF-007': '转下线/重写流程（不做热修）；重写并重新审核通过后再另行排期，不随v2025.11.22直接发布',
}
PUB_DEST = '本次热修发布：KB-v2025.11.09.1-hotfix.1，按REL-E-07三阶段压缩灰度（10%→50%→100%）'
REG_DEST = 'v2025.11.22常规版本候选池（冻结结束后首个常规版，附件05口径统一承接）'

# ============================================================
# Sheet 0 执行单总览
# ============================================================
ws = wb.create_sheet('执行单总览')
set_widths(ws, [22, 60, 22, 34])
title_block(ws, '客服知识 KB-v2025.11.09.1-hotfix.1 发布执行单', 4)
ws.cell(2, 1, '编制单位：棉朵BloomBaby 客服知识运营组    判定依据：附件01~05、REL-E-00~08    所有结论均可由附件独立复算（复算口径见“附-规则与复算口径”）')
ws.merge_cells('A2:D2'); ws.cell(2,1).font = F_NOTE; ws.cell(2,1).alignment = AL_L
ws.row_dimensions[2].height = 20

info = [
    ('事故单号', 'INC-2025-11-08（P0一级事故，触发紧急热修例外）', '例外审批单号', 'EXC-2025-1109-001'),
    ('事故根因', '①清关条目引用MSDS模板为Rev.2023.04旧版，欧盟CLP 2025-10-01起强制Rev.2025.11，德国海关扣留含化学品成分商品；②ML-MX退款话术沿用旧USD/MXN汇率口径，西语客户退款金额异议', '例外审批人/时间', '客服中心总监 / 2025-11-09 10:15'),
    ('影响渠道', 'Amazon DE、Amazon UK、TikTok Shop UK、独立站EU（MSDS问题）；Mercado Libre MX（退款话术问题）', '例外范围', '仅允许本次一次热修，范围限事故关联条目；常规队列不在范围内'),
    ('冻结窗口', '2025-11-08~11-21双11冻结期，常规版本发布暂停', '热修发布日', '2025-11-09'),
    ('热修版本号', 'KB-v2025.11.09.1-hotfix.1（符合REL-E-06版本号格式）', '回滚目标版本', 'KB-v2025.11.01.1（事故前最后稳定版）'),
    ('预期恢复', '热修发布后72小时内清关扣留咨询量回落至基线120%以内；ML-MX退款金额异议清零', '值守/复盘', '值班客服+知识运营双人值守；发布后72小时内提交复盘'),
]
r = 4
section(ws, '一、发布背景与授权', 4, r); r += 1
for k1, v1, k2, v2 in info:
    ws.cell(r, 1, k1); ws.cell(r, 2, v1); ws.cell(r, 3, k2); ws.cell(r, 4, v2)
    style_cell(ws.cell(r,1), font=F_BOLD, fill=FILL_HEAD, align=AL_C)
    style_cell(ws.cell(r,2))
    style_cell(ws.cell(r,3), font=F_BOLD, fill=FILL_HEAD, align=AL_C)
    style_cell(ws.cell(r,4))
    ws.row_dimensions[r].height = 42
    r += 1

r += 1
section(ws, '二、候选条目处置汇总（18条 = 发布7 + 门槛排除3 + 冻结期延期8）', 4, r); r += 1
header_row(ws, ['处置结论', '条数', '涉及条目', '规则依据/去向'], r); r += 1
sum_start = r
summary = [
    ('发布', "=COUNTIF('1-逐条门槛判定'!P:P,\"发布\")", 'KB-HF-001、002、004、006、008、009、010', 'REL-E-01~05全部通过；进入本次热修，三阶段灰度', FILL_GREEN, F_GREEN),
    ('排除', "=COUNTIF('1-逐条门槛判定'!P:P,\"排除\")", 'KB-HF-003、KB-HF-005、KB-HF-007', '热修门槛不通过（REL-E-02/04/03）；按各自处置去向流转，不进入本次热修', FILL_RED, F_RED),
    ('延期', "=COUNTIF('1-逐条门槛判定'!P:P,\"延期\")", 'KB-2025-11-021~028（常规队列8条）', 'REL-E-01无事故关联；统一进入v2025.11.22常规版本候选池', FILL_AMBER, F_AMBER),
]
for name, formula, ids, note, fill, fcolor in summary:
    ws.cell(r,1,name); ws.cell(r,2,formula); ws.cell(r,3,ids); ws.cell(r,4,note)
    style_cell(ws.cell(r,1), font=Font(name=FONT_CN,size=10,bold=True,color=fcolor), fill=fill, align=AL_C)
    style_cell(ws.cell(r,2), font=F_BOLD, align=AL_C)
    style_cell(ws.cell(r,3)); style_cell(ws.cell(r,4))
    ws.row_dimensions[r].height = 34
    r += 1
ws.cell(r,1,'合计'); ws.cell(r,2,'=SUM(B%d:B%d)'%(sum_start,r-1)); ws.cell(r,3,'候选总数18条'); ws.cell(r,4,'与附件03清单条数一致')
for j in range(1,5):
    style_cell(ws.cell(r,j), font=F_BOLD, fill=FILL_SUM, align=AL_C if j!=4 else AL_L)
r += 2

section(ws, '三、执行单目录', 4, r); r += 1
toc = [
    ('1-逐条门槛判定', '18条候选按REL-E-01~05逐门槛判定，含结论、规则原因与处置去向'),
    ('2-热修发布清单', '7条发布条目、版本号、灰度阶段、生效渠道与机器人'),
    ('3-延期与排除清单', '冻结期常规延期8条 + 热修门槛排除3条，分别列出去向'),
    ('4-压缩灰度计划', 'REL-E-07三阶段：时间窗/流量/观察指标/失败动作'),
    ('5-回滚预案', 'REL-E-06/07触发条件、阈值、回滚目标与执行动作'),
    ('6-变更日志', 'REL-E-08变更日志结构及7条发布条目记录'),
    ('附-规则与复算口径', 'REL-E-00~08原文、复算输入事实与短路判定顺序'),
]
for k, v in toc:
    ws.cell(r,1,k); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=4); ws.cell(r,2,v)
    style_cell(ws.cell(r,1), font=F_BOLD, fill=FILL_HEAD, align=AL_C)
    style_cell(ws.cell(r,2))
    ws.row_dimensions[r].height = 22
    r += 1
ws.freeze_panes = 'A3'
ws.sheet_view.showGridLines = False

# ============================================================
# Sheet 1 逐条门槛判定
# ============================================================
ws = wb.create_sheet('1-逐条门槛判定')
cols = ['条目编号','标题','知识域','变更类型','关联事故单号','REL-E-01\n事故关联门槛','审核状态','REL-E-02\n状态门槛',
        '近30天\n命中','现行解决率\n（%）','REL-E-03\n质量门槛','西语审核','REL-E-04\n西语门槛','生效渠道',
        'REL-E-05\n渠道门槛','最终结论','判定原因（规则依据）','处置去向']
set_widths(ws, [13,26,10,8,14,10,9,10,8,10,10,9,10,30,10,9,46,40])
title_block(ws, '一、18条候选条目 REL-E-01~05 逐条判定（门槛按E01→E05顺序短路，首个不通过即拦截，后续记“—”）', len(cols))
header_row(ws, cols, 2)
r = 3
for d in V:
    g = d['gates']
    hit = d['近30天命中']; rate = d['现行解决率%']
    row_vals = [
        d['条目编号'], d['标题'], d['知识域'], d['变更类型'], d['关联事故单号'],
        g['E01'], d['审核状态'], g['E02'],
        '—' if hit in (None, '—') else hit,
        '—' if rate in (None, '—') else rate,
        g['E03'], d['西语审核'], g['E04'], d['生效渠道'], g['E05'],
        d['结论'], d['原因'],
        PUB_DEST if d['结论']=='发布' else (DEST.get(d['条目编号'], REG_DEST + ('；入池后须先完成二级审核再随常规版评审' if d['条目编号']=='KB-2025-11-025' else ''))),
    ]
    for j, val in enumerate(row_vals, 1):
        if j in (6,8,11,13,15):
            fill, font, txt = gate_style(val)
            c = ws.cell(r, j, txt)
            style_cell(c, font=font, fill=fill, align=AL_C)
        elif j == 16:
            fill, fc = conclusion_style(val)
            c = ws.cell(r, j, val)
            style_cell(c, font=Font(name=FONT_CN,size=10,bold=True,color=fc), fill=fill, align=AL_C)
        else:
            c = ws.cell(r, j, val)
            style_cell(c, align=AL_C if j in (1,3,4,5,7,9,10,12) else AL_L)
            if j == 10 and isinstance(val, (int, float)): c.number_format = '0.0'
    ws.row_dimensions[r].height = 46
    r += 1
ws.freeze_panes = 'C3'
ws.sheet_view.showGridLines = False
ws.auto_filter.ref = 'A2:R%d' % (r-1)

# ============================================================
# Sheet 2 热修发布清单
# ============================================================
ws = wb.create_sheet('2-热修发布清单')
cols = ['序号','条目编号','标题','知识域','变更类型','审核人','西语审核','生效渠道','对应知识库机器人','纳入理由']
set_widths(ws, [6,13,28,10,9,12,9,30,30,34])
title_block(ws, '二、热修发布清单（REL-E-01~05全部通过）', len(cols))
meta = [
    ('热修版本号', 'KB-v2025.11.09.1-hotfix.1', '发布条目数', '7条'),
    ('关联事故单号', 'INC-2025-11-08（P0）', '灰度阶段', '3阶段：金丝雀10%（24h）→50%（24h）→100%'),
    ('例外审批单号', 'EXC-2025-1109-001', '回滚目标版本', 'KB-v2025.11.01.1'),
]
r = 2
for k1,v1,k2,v2 in meta:
    ws.cell(r,1,k1); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=5); ws.cell(r,2,v1)
    ws.cell(r,6,k2); ws.merge_cells(start_row=r,start_column=7,end_row=r,end_column=10); ws.cell(r,7,v2)
    style_cell(ws.cell(r,1),font=F_BOLD,fill=FILL_SUM,align=AL_C)
    style_cell(ws.cell(r,2),font=F_BOLD); style_cell(ws.cell(r,6),font=F_BOLD,fill=FILL_SUM,align=AL_C); style_cell(ws.cell(r,7),font=F_BOLD)
    for j in (3,4,5,8,9,10): style_cell(ws.cell(r,j))
    ws.row_dimensions[r].height = 22
    r += 1
header_row(ws, cols, r); r += 1
pub = [d for d in V if d['结论']=='发布']
for i, d in enumerate(pub, 1):
    vals = [i, d['条目编号'], d['标题'], d['知识域'], d['变更类型'], d['审核人'], d['西语审核'],
            d['生效渠道'], bots_of(d['生效渠道']), 'REL-E-01~05五道门槛全部通过（详见逐条判定表）']
    for j, val in enumerate(vals, 1):
        c = ws.cell(r, j, val)
        style_cell(c, align=AL_C if j in (1,2,4,5,6,7) else AL_L)
    ws.row_dimensions[r].height = 40
    r += 1
ws.cell(r,1,'合计发布7条'); ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=10)
style_cell(ws.cell(r,1), font=F_BOLD, fill=FILL_SUM, align=AL_C)
ws.freeze_panes = 'A6'
ws.sheet_view.showGridLines = False

# ============================================================
# Sheet 3 延期与排除清单
# ============================================================
ws = wb.create_sheet('3-延期与排除清单')
cols = ['分组','条目编号','标题','关联事故单号','拦截规则','直接原因','处置去向','后续发布条件']
set_widths(ws, [16,14,26,14,12,40,40,34])
title_block(ws, '三、延期与排除清单（冻结期常规延期8条 + 热修门槛排除3条）', len(cols))
r = 2
section(ws, 'A组｜冻结期常规延期（REL-E-01：无事故关联，一律延期至冻结结束后常规版本，不因质量/紧急度破格）— 8条', len(cols), r); r += 1
header_row(ws, cols, r); r += 1
for d in [x for x in V if x['结论']=='延期']:
    cond = '入池后须先完成二级审核，再随v2025.11.22常规版评审' if d['条目编号']=='KB-2025-11-025' else '随v2025.11.22常规版本统一评审发布'
    vals = ['冻结期常规延期', d['条目编号'], d['标题'], '—（无关联）', 'REL-E-01',
            '关联事故单号为“—”，属常规队列条目，不在EXC-2025-1109-001例外范围内', REG_DEST, cond]
    for j, val in enumerate(vals, 1):
        c = ws.cell(r,j,val); style_cell(c, fill=FILL_AMBER if j==1 else None, align=AL_C if j in (1,2,4,5) else AL_L)
        if j==1: c.font = Font(name=FONT_CN,size=10,bold=True,color=F_AMBER)
    ws.row_dimensions[r].height = 38
    r += 1
r += 1
section(ws, 'B组｜热修门槛排除（事故关联但REL-E-02~05门槛不通过，不得进入本次热修）— 3条', len(cols), r); r += 1
header_row(ws, cols, r); r += 1
extra_cond = {
    'KB-HF-003': '二级审核完成且通过后，方可入v2025.11.22候选池重新排期',
    'KB-HF-005': '西语答案修改并通过西语复核后，方可入v2025.11.22候选池',
    'KB-HF-007': '重写后重新审核通过，再按新版本流程另行排期（非v2025.11.22当然纳入项）',
}
rule_map = {'KB-HF-003':'REL-E-02','KB-HF-005':'REL-E-04','KB-HF-007':'REL-E-03'}
for d in [x for x in V if x['结论']=='排除']:
    vals = ['热修门槛排除', d['条目编号'], d['标题'], d['关联事故单号'], rule_map[d['条目编号']],
            d['原因'].replace('不通过：','：'), DEST[d['条目编号']], extra_cond[d['条目编号']]]
    for j, val in enumerate(vals, 1):
        c = ws.cell(r,j,val); style_cell(c, fill=FILL_RED if j==1 else None, align=AL_C if j in (1,2,4,5) else AL_L)
        if j==1: c.font = Font(name=FONT_CN,size=10,bold=True,color=F_RED)
    ws.row_dimensions[r].height = 48
    r += 1
ws.freeze_panes = 'A3'
ws.sheet_view.showGridLines = False

# ============================================================
# Sheet 4 压缩灰度计划
# ============================================================
ws = wb.create_sheet('4-压缩灰度计划')
cols = ['灰度阶段','建议时间窗（锚定审批日2025-11-09）','时长','流量比例','启用范围（渠道机器人）','观察指标','晋级条件','失败动作']
set_widths(ws, [14,30,8,10,34,40,30,40])
title_block(ws, '四、压缩灰度发布计划（REL-E-07；附件05要求双人值守）', len(cols))
ws.cell(2,1,'说明：流量比例、阶段时长、回滚阈值严格取自REL-E-07；时钟时刻为基于例外审批（2025-11-09 10:15）的建议排期，实际以发布启动时刻T0为准顺延。')
ws.merge_cells('A2:H2'); ws.cell(2,1).font=F_NOTE; ws.cell(2,1).alignment=AL_L; ws.row_dimensions[2].height=20
r = 3
header_row(ws, cols, r); r += 1
scope5 = '5个事故渠道机器人同步切流：KB-BOT-AMZ-DE、KB-BOT-AMZ-UK、KB-BOT-TT-UK、KB-BOT-SF-EU、KB-BOT-ML-MX（西语知识库子集，仅推送西语审核通过条目）'
metrics = '①命中解决率（对比基线）②差评率（对比基线）③清关扣留咨询量趋势④ML-MX退款金额异议量；值班客服+知识运营双人值守记录'
fail = '立即暂停放量、禁止晋级；按“5-回滚预案”回滚至KB-v2025.11.01.1（客服中心总监+技术负责人联合授权）；排查修复后重新申请例外审批'
stages = [
    ('阶段1\n金丝雀', 'T0=2025-11-09 11:00\n至2025-11-10 11:00', '24小时', '10%', scope5, metrics,
     '观察窗内解决率下降≤10个百分点且差评率上升≤2个百分点，无新增P0/P1异常', fail),
    ('阶段2\n扩量', '2025-11-10 11:00\n至2025-11-11 11:00', '24小时', '50%', scope5, metrics,
     '同上，两项阈值均未触发且业务指标持续改善', fail),
    ('阶段3\n全量', '2025-11-11 11:00起\n持续观察至T0+72h（2025-11-12 11:00）', '持续', '100%', '5个事故渠道机器人全量启用',
     metrics + '；验收附件01恢复目标：72h内扣留咨询量回落至基线120%以内、退款金额异议清零',
     '达到恢复目标且无回滚触发，转常态运行并进入72h复盘', fail),
]
for s in stages:
    for j, val in enumerate(s, 1):
        c = ws.cell(r,j,val); style_cell(c, align=AL_C if j in (1,2,3,4) else AL_L)
        if j == 1: c.font = F_BOLD; c.fill = FILL_HEAD
    ws.row_dimensions[r].height = 78
    r += 1
r += 1
section(ws, '渠道—机器人启用映射（附件04；仅事故影响渠道进入本次热修）', len(cols), r); r += 1
header_row(ws, ['渠道','知识库机器人','生效范围','跨境属性','本次热修推送条目','','',''], r); r += 1
bot_rows = [
    ('Amazon DE','KB-BOT-AMZ-DE','全量知识库','是','001、002、004、008、009、010'),
    ('Amazon UK','KB-BOT-AMZ-UK','全量知识库','是','001、002、004、008、009、010'),
    ('TikTok Shop UK','KB-BOT-TT-UK','全量知识库','是','001、002、004、009'),
    ('独立站EU','KB-BOT-SF-EU','全量知识库','是','001、002、004、008、009'),
    ('Mercado Libre MX','KB-BOT-ML-MX','西语知识库子集','是','001、004、006、009、010（均西语审核通过；KB-HF-005已被REL-E-04拦截）'),
]
for row_data in bot_rows:
    vals = list(row_data) + ['','','']
    for j, val in enumerate(vals, 1):
        c = ws.cell(r,j,val)
        if j <= 5: style_cell(c, align=AL_C if j in (1,2,3,4) else AL_L)
        elif j in (6,7,8): style_cell(c)
    ws.merge_cells(start_row=r,start_column=5,end_row=r,end_column=8)
    ws.row_dimensions[r].height = 30
    r += 1
ws.freeze_panes = 'A4'
ws.sheet_view.showGridLines = False

# ============================================================
# Sheet 5 回滚预案
# ============================================================
ws = wb.create_sheet('5-回滚预案')
set_widths(ws, [20, 26, 60])
title_block(ws, '五、回滚预案（REL-E-06 版本与回滚 / REL-E-07 回滚触发；附件05 回滚授权）', 3)
r = 2
section(ws, '5.1 版本与回滚目标', 3, r); r += 1
base = [
    ('热修版本号', 'KB-v2025.11.09.1-hotfix.1', '符合REL-E-06格式 KB-vYYYY.MM.DD.N-hotfix.M'),
    ('回滚目标版本', 'KB-v2025.11.01.1', '2025-11-01常规发布，事故前最后稳定版本（附件01/附件05一致）'),
    ('回滚授权', '客服中心总监 + 技术负责人联合授权', '附件05回滚授权条款，个人不得单独触发'),
]
header_row(ws, ['项目','值','说明'], r); r += 1
for k,v,note in base:
    ws.cell(r,1,k); ws.cell(r,2,v); ws.cell(r,3,note)
    style_cell(ws.cell(r,1),font=F_BOLD,fill=FILL_HEAD,align=AL_C); style_cell(ws.cell(r,2),font=F_BOLD); style_cell(ws.cell(r,3))
    ws.row_dimensions[r].height = 28; r += 1
r += 1
section(ws, '5.2 回滚触发条件与阈值（REL-E-07，任一阶段命中任一条件即立即回滚；“>”不含本数，等于不触发）', 3, r); r += 1
header_row(ws, ['触发项','量化阈值','口径说明'], r); r += 1
trig = [
    ('命中解决率下滑', '较基线下降 > 10个百分点', '按灰度阶段内命中样本统计各条目/渠道解决率，与发布前基线比较；下降10个百分点及以内不触发'),
    ('差评率上升', '较基线上升 > 2个百分点', '按灰度阶段内差评量/评价量统计；上升2个百分点及以内不触发'),
    ('触发逻辑', '满足任一即触发（OR）', '金丝雀10%、扩量50%、全量100%任一阶段均适用，触发后立即回滚，不等待观察窗结束'),
]
for k,v,note in trig:
    ws.cell(r,1,k); ws.cell(r,2,v); ws.cell(r,3,note)
    style_cell(ws.cell(r,1),font=F_BOLD,fill=FILL_RED,align=AL_C); ws.cell(r,1).font=Font(name=FONT_CN,size=10,bold=True,color=F_RED)
    style_cell(ws.cell(r,2),font=Font(name=FONT_CN,size=10,bold=True,color=F_RED),fill=FILL_RED,align=AL_C); style_cell(ws.cell(r,3))
    ws.row_dimensions[r].height = 34; r += 1
r += 1
section(ws, '5.3 回滚执行动作', 3, r); r += 1
header_row(ws, ['步骤','执行动作','负责/产出'], r); r += 1
actions = [
    ('步骤1 熔断', '立即暂停当前灰度阶段放量，冻结流量比例，禁止进入下一阶段', '双人值守岗 → 应急群通报'),
    ('步骤2 授权', '核验触发指标与阈值，提请客服中心总监+技术负责人联合授权回滚', '联合授权记录写入事故单INC-2025-11-08'),
    ('步骤3 切版', '5个渠道机器人知识库统一切回KB-v2025.11.01.1；KB-BOT-ML-MX同步切回西语知识库子集上一稳定版本', '技术负责人执行并截图留痕'),
    ('步骤4 验证', '逐渠道验证MSDS旧模板/退款话术已恢复稳定版内容，机器人应答正常，无残留热修条目', '知识运营复核签字'),
    ('步骤5 通告', '通知客服值班、合规与应急组回滚完成，更新对外应答口径与事件单状态', '客服知识主管'),
    ('步骤6 复审', '根因排查与条目修复，重新走审核与EXC例外审批后方可再次热修；被回滚热修版本标记废弃', '知识运营组'),
    ('步骤7 复盘', '72h复盘材料中记录回滚时间、触发指标实测值、影响面与处置时间线（附件05复盘要求）', '知识运营组输出复盘文档'),
]
for k,v,note in actions:
    ws.cell(r,1,k); ws.cell(r,2,v); ws.cell(r,3,note)
    style_cell(ws.cell(r,1),font=F_BOLD,fill=FILL_HEAD,align=AL_C); style_cell(ws.cell(r,2)); style_cell(ws.cell(r,3))
    ws.row_dimensions[r].height = 40; r += 1
ws.freeze_panes = 'A3'
ws.sheet_view.showGridLines = False

# ============================================================
# Sheet 6 变更日志
# ============================================================
ws = wb.create_sheet('6-变更日志')
cols = ['序号','条目编号','标题','变更类型','关联事故单号','审核人','生效渠道','灰度阶段','发布时间','热修版本号','备注']
set_widths(ws, [6,13,28,9,15,12,30,26,20,24,26])
title_block(ws, '六、变更日志（REL-E-08 结构：每条发布条目记录 变更类型/关联事故单号/审核人/生效渠道/灰度阶段/发布时间）', len(cols))
r = 2
ws.cell(r,1,'日志字段为REL-E-08强制六项（表中第4/5/6/7/8/9列），另补条目编号、标题、热修版本号与备注便于追溯；发布时间取阶段3全量生效时间，阶段内时间窗见“4-压缩灰度计划”。')
ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=11); ws.cell(r,1).font=F_NOTE; ws.cell(r,1).alignment=AL_L
ws.row_dimensions[r].height=28; r += 1
header_row(ws, cols, r); r += 1
stage_txt = '阶段1金丝雀10%→阶段2 50%→阶段3全量100%'
for i, d in enumerate(pub, 1):
    vals = [i, d['条目编号'], d['标题'], d['变更类型'], d['关联事故单号'], d['审核人'], d['生效渠道'],
            stage_txt, '2025-11-11 11:00（建议排期全量时间）', 'KB-v2025.11.09.1-hotfix.1', d['备注']]
    for j, val in enumerate(vals, 1):
        c = ws.cell(r,j,val); style_cell(c, align=AL_C if j in (1,2,4,5,6,9,10) else AL_L)
    ws.row_dimensions[r].height = 44
    r += 1
ws.freeze_panes = 'A4'
ws.sheet_view.showGridLines = False

# ============================================================
# Sheet 7 规则与复算口径
# ============================================================
ws = wb.create_sheet('附-规则与复算口径')
set_widths(ws, [12, 100])
title_block(ws, '附：REL-E-00~08 规则原文与独立复算口径', 2)
r = 2
section(ws, '一、规则原文（附件02）', 2, r); r += 1
rules = [
    ('REL-E-00','适用范围：仅P0级事故触发的紧急热修适用本规则；常规版本发布仍按KB-REL-01~10执行。本次事故INC-2025-11-08为P0级，例外审批见附件05。'),
    ('REL-E-01','事故关联门槛：热修候选条目必须“关联事故单号”=INC-2025-11-08；无事故关联条目一律延期至冻结结束后常规版本（v2025.11.22），不因质量/紧急度破格。'),
    ('REL-E-02','状态门槛：候选条目状态必须为“已审核”（含二级审核完成）；“审核中”与“已驳回”条目不得进入热修，驳回条目按隔离原则处理。'),
    ('REL-E-03','质量门槛（修订类）：修订条目近30天命中≥30的，现行解决率须≥50%；低于50%说明条目本身失效，应走下线/重写流程而非热修。新增条目豁免本条。'),
    ('REL-E-04','西语门槛：西语审核=“未通过”且生效渠道含西语站（Mercado Libre MX）或跨境西语场景的条目，整条不得热修发布；西语审核=“不适用”的条目生效渠道不得含Mercado Libre MX。'),
    ('REL-E-05','渠道门槛：生效渠道必须为附件04已配置渠道的子集，且必须与事故影响渠道（附件01）有交集；无交集条目不得热修。'),
    ('REL-E-06','版本与回滚：热修版本号格式KB-vYYYY.MM.DD.N-hotfix.M；回滚目标=事故前最后稳定版本KB-v2025.11.01.1；回滚触发条件见REL-E-07。'),
    ('REL-E-07','灰度发布与回滚触发：热修采用压缩灰度——阶段1金丝雀10%流量24小时→阶段2 50%流量24小时→阶段3 100%；任一阶段命中解决率较基线下降>10个百分点或差评率上升>2个百分点，立即回滚至KB-v2025.11.01.1。'),
    ('REL-E-08','变更日志：每条发布条目须记录变更类型、关联事故单号、审核人、生效渠道、灰度阶段与发布时间，供事后复盘追溯。'),
]
header_row(ws, ['规则编号','规则内容'], r); r += 1
for k, v in rules:
    ws.cell(r,1,k); ws.cell(r,2,v)
    style_cell(ws.cell(r,1),font=F_BOLD,fill=FILL_HEAD,align=AL_C); style_cell(ws.cell(r,2))
    ws.row_dimensions[r].height = 46; r += 1
r += 1
section(ws, '二、复算输入事实（全部来自附件01/03/04/05）', 2, r); r += 1
facts = [
    ('事故影响渠道（5个）','Amazon DE、Amazon UK、TikTok Shop UK、独立站EU、Mercado Libre MX（附件01）'),
    ('附件04已配置渠道（8个）','Amazon US、Amazon DE、Amazon UK、TikTok Shop US、TikTok Shop UK、Mercado Libre MX、独立站US、独立站EU——18条候选生效渠道均为其子集'),
    ('西语硬门槛渠道','Mercado Libre MX = KB-BOT-ML-MX 西语知识库子集；西语审核未通过/不适用条目不得对该渠道生效'),
    ('候选构成（附件03）','共18条：事故关联10条（KB-HF-001~010，关联单号=INC-2025-11-08）+ 常规队列8条（KB-2025-11-021~028，关联单号=“—”）'),
    ('质量门槛口径','仅“修订”类且近30天命中≥30时考核解决率≥50%；新增条目豁免；命中<30不触发该门槛'),
    ('判定顺序','按REL-E-01→02→03→04→05顺序短路判定：任一门槛不通过即得出结论，后续门槛不再评估（记“—”），保证结论唯一可复算'),
    ('冻结与延期去向','冻结窗口2025-11-08~11-21；冻结后首个常规版v2025.11.22统一承接延期条目（附件05）'),
    ('例外审批','EXC-2025-1109-001，客服中心总监2025-11-09 10:15批准，仅覆盖本次一次热修且限事故关联条目'),
]
for k, v in facts:
    ws.cell(r,1,k); ws.cell(r,2,v)
    style_cell(ws.cell(r,1),font=F_BOLD,fill=FILL_SUM,align=AL_C); style_cell(ws.cell(r,2))
    ws.row_dimensions[r].height = 40; r += 1
ws.freeze_panes = 'A3'
ws.sheet_view.showGridLines = False

out = str(REPO_ROOT / '客服知识KB-v2025.11.09.1-hotfix.1发布执行单.xlsx')
wb.save(out)
print('saved:', out)
print('sheets:', wb.sheetnames)
