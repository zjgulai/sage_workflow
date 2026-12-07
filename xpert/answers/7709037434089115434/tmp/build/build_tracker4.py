# -*- coding: utf-8 -*-
"""第四阶段：例外清单总表+五类例外明细+口径与规则说明。"""
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = '/Users/pray/project/xpert/answers/7709037434089115434'
SRC = BASE_DIR + '/attachments/附件01_受影响客户与处置台账.xlsx'
OUT = BASE_DIR + '/tmp/build/BF-150受影响客户处置跟踪表_新.xlsx'

def D(s):
    return datetime.date.fromisoformat(s) if s else None
BASE = D('2025-12-15'); ARRIVE = D('2026-01-15')
BASE_PRI = {'Amazon EU': 'P0', 'Amazon US': 'P1', 'Shopify独立站': 'P1', 'TikTok Shop': 'P1',
            'Mercado Libre墨西哥': 'P2', '天猫国际/京东国际': 'P2', '线下门店': 'P2'}
RANK = {'P2': 2, 'P1': 1, 'P0': 0}
NOTICE_DEAD = {'P0': D('2025-12-05'), 'P1': D('2025-12-08'), 'P2': D('2025-12-12')}
PROC_SLA = {'P0': 7, 'P1': 14, 'P2': 21}

wb_src = openpyxl.load_workbook(SRC, read_only=True, data_only=False)
ws = wb_src['处置台账']; it = ws.iter_rows(values_only=True); next(it)
header = list(next(it))
rows = [dict(zip(header, r)) for r in it if r[0]]
wb_src.close()

def derive(r):
    ch, qty = r['渠道'], int(r['件数'])
    bp = BASE_PRI[ch]
    p = {'P2': 'P1', 'P1': 'P0'}[bp] if (qty >= 3 and RANK[bp] > 0) else bp
    nd, cd = D(r['通知日期']), D(r['完成日期'])
    ns, way, status = r['通知状态'], r['处置方式'], r['处置状态']
    dead = nd + datetime.timedelta(days=PROC_SLA[p]) if nd else None
    nl = False; nl_desc = ''
    if ns == '未通知':
        sched = D(r['备注'].replace('排期', '')) if r['备注'] and '排期' in r['备注'] else None
        nl = bool(sched and sched > NOTICE_DEAD[p])
        nl_desc = '未通知，排期日%s晚于通知截止日%s' % (r['备注'].replace('排期', ''), NOTICE_DEAD[p].isoformat())
    elif ns == '通知异常-重试中':
        nl = nd > NOTICE_DEAD[p]
        nl_desc = '重试中，末次发送日%s晚于通知截止日%s' % (r['通知日期'], NOTICE_DEAD[p].isoformat())
    elif ns == '已通知' and nd > NOTICE_DEAD[p]:
        nl = True
        nl_desc = '已通知但通知日%s晚于批次截止日%s' % (r['通知日期'], NOTICE_DEAD[p].isoformat())
    if status == '已完成' and cd:
        label = '达成' if cd <= dead else '处置逾期'
    elif status == '已完成':
        label = '通知逾期' if nl else '进行中'
    else:
        exempt = (way == '换货-供应商直发' and str(r['异常标记']) != '1' and dead and dead < ARRIVE)
        if exempt and not nl:
            label = '豁免-换货待到货'
        elif nl:
            label = '通知逾期'
        elif ns == '已通知' and BASE > dead:
            label = '处置逾期'
        else:
            label = '进行中'
    return p, label, nl, nl_desc, dead
for r in rows:
    r['_p'], r['_label'], r['_nl'], r['_nl_desc'], r['_dead'] = derive(r)

g1 = [r for r in rows if str(r['异常标记']) == '1']
g2 = [r for r in rows if str(r['异常标记']) == '2']
g3 = [r for r in rows if r['_p'] == 'P0' and r['通知状态'] != '已通知']
g4 = [r for r in rows if r['_nl']]
g5 = [r for r in rows if r['_label'] == '豁免-换货待到货']
ex5_other = [r for r in rows if r['处置方式'] == '换货-供应商直发' and r['_label'] != '豁免-换货待到货']

SUGG1 = {
    '退货包装破损拒收': '按RR-06升级供应链+客服，48h内完成破损举证与责任判定，安排二次取件或转全额退款，留存物流照片',
    '地址无法投递': '48h内多渠道联系客户核实有效地址并重派；无法联系则挂起处置并保留召回送达证据，防止旧机外流',
    '客户拒收换货': '客服主管48h内回访拒收原因，提供全额退款或重新约定换货，确认后24h内流转仓配执行',
    '换货缺货延迟': '按RR-06顺延至2026-01-15改进批次到货后统一发货，48h内告知客户新ETA并建立进度跟踪触点',
    '客户要求升级补偿': '升级渠道运营经理+客服主管48h内接洽，依召回政策与凭证评估补偿，沟通记录归档，必要时法务复核',
}
TITLE_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F3864')
H_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
CELL = Font(name='微软雅黑', size=10)
BOLD = Font(name='微软雅黑', size=10, bold=True)
H_FILL = PatternFill('solid', fgColor='305496')
TOT_FILL = PatternFill('solid', fgColor='FCE4D6')
WARN = PatternFill('solid', fgColor='FFF2CC')
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LFT = Alignment(horizontal='left', vertical='center', wrap_text=True)

def title(ws, text, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(1, 1, text); c.font = TITLE_FONT
    c.alignment = Alignment(horizontal='left', vertical='center'); ws.row_dimensions[1].height = 26
def head(ws, row, ncol):
    for c in range(1, ncol + 1):
        x = ws.cell(row, c); x.font = H_FONT; x.fill = H_FILL; x.alignment = CEN; x.border = BORDER
def body(ws, r1, r2, ncol, left_cols=()):
    for rr in range(r1, r2 + 1):
        for cc in range(1, ncol + 1):
            x = ws.cell(rr, cc); x.font = CELL; x.border = BORDER
            x.alignment = LFT if cc in left_cols else CEN
def setw(ws, widths):
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
def newsheet(name, cols, data_rows, widths, left_cols=(), date_cols=()):
    s = wb.create_sheet(name)
    title(s, cols[0], len(cols) - 1)
    s.append(cols[1:]); head(s, 2, len(cols) - 1)
    rr = 3
    for vals in data_rows:
        for j, v in enumerate(vals, start=1):
            cell = s.cell(rr, j, v)
            if j in date_cols and v:
                cell.number_format = 'yyyy-mm-dd'
        rr += 1
    body(s, 3, rr - 1, len(cols) - 1, left_cols=left_cols)
    setw(s, widths); s.freeze_panes = 'A3'
    return s, rr

wb = openpyxl.load_workbook(OUT)
wb.calculation.fullCalcOnLoad = True
DET = "'客户处置明细'"; R1, R2 = 3, 923

# ---------- 例外清单总表 ----------
s0 = wb.create_sheet('例外清单总表')
cols = ['例外类型', '订单数', '涉及件数', '构成与主要原因', '处置建议', '责任人', '时限']
title(s0, '五类例外清单总表（订单数/件数由明细表“例外标签”列实时统计，明细见各专表）', len(cols))
s0.append(cols); head(s0, 2, len(cols))
summary = [
    ('处置异常', '退货包装破损拒收6/客户拒收换货7/地址无法投递2/换货缺货延迟7/客户要求升级补偿7（异常标记=1）',
     '按RR-06升级供应链+客服48h内判定，分场景重派/退款/顺延换货/补偿评估，必要时法务介入', '客服主管+供应链', '48h'),
    ('数据异常', '6单均为Amazon US退款单：处置状态=已完成但完成日期缺失（异常标记=2）',
     '24h内补录退款到账确认日并按处置截止日重判SLA；CC-2025规定成本仍按已完成计提，不调整', '客服数据专员', '24h'),
    ('P0未触达', 'Amazon EU 4单（重试3+未通知1）+Amazon US件数≥3升档P0未通知1单（BF-00001，3件）',
     '24h内人工电话+平台工单双通道触达，GPSR欧盟辖区合规优先，留存送达回执，大单专人跟进', '海外运营-欧洲+客服主管', '24h'),
    ('通知逾期', '未通知30（排期12-13/12-15）+通知异常重试34（末次发送超截止）+已通知迟到5',
     '按RR-03升级渠道运营经理人工跟进，补发并切换备用通道，复盘批次排期与推送通道，留存送达证据', '渠道运营经理', '24h触达/本周复盘'),
    ('换货待到货', '158单167件，处置截止日均早于2026-01-15；另有5笔换货单因异常/通知迟到不在豁免（见专表附注）',
     '01-15改进批次到货后按通知顺序供应商直发，发货前告知ETA，签收后回填完成日并回访；豁免不计逾期', '供应链+客服', '01-15后7日内发出'),
]
rr = 3
for name, reason, sugg, owner, sla in summary:
    s0.cell(rr, 1, name)
    s0.cell(rr, 2, '=COUNTIF(%s!AC%d:AC%d,"*%s*")' % (DET, R1, R2, name))
    s0.cell(rr, 3, '=SUMIFS(%s!E%d:E%d,%s!AC%d:AC%d,"*%s*")' % (DET, R1, R2, DET, R1, R2, name))
    s0.cell(rr, 4, reason); s0.cell(rr, 5, sugg); s0.cell(rr, 6, owner); s0.cell(rr, 7, sla)
    rr += 1
body(s0, 3, rr - 1, 7, left_cols=(4, 5))
for r0 in range(3, rr):
    s0.cell(r0, 1).fill = WARN; s0.cell(r0, 1).font = BOLD
setw(s0, [16, 8, 9, 52, 52, 20, 18]); s0.freeze_panes = 'A3'

# ---------- 例外1 处置异常 ----------
d1 = []
for r in g1:
    d1.append([r['订单号'], r['渠道'], r['_p'], int(r['件数']), D(r['通知日期']), r['客户响应'], r['处置方式'],
               r['处置状态'], r['_label'], r['异常原因'], SUGG1[r['异常原因']], '客服主管+供应链', '48h'])
newsheet('例外1_处置异常',
         ['例外1：处置异常清单（异常标记=1，共29单30件，RR-06升级机制）', '订单号', '渠道', '优先级', '件数', '通知日期',
          '客户响应', '处置方式', '处置状态', 'SLA判定', '异常原因', '处置建议', '责任人', '时限'],
         d1, [10, 16, 7, 6, 11, 9, 15, 16, 15, 16, 48, 18, 8], left_cols=(11, 12), date_cols=(5,))

# ---------- 例外2 数据异常 ----------
d2 = []
for r in g2:
    d2.append([r['订单号'], r['渠道'], r['_p'], int(r['件数']), D(r['通知日期']), D(r['响应日期']), r['处置状态'],
               r['_label'], r['异常原因'] + ('；' + r['备注'] if r['备注'] else ''),
               '24h内补录退款到账确认日，补录后按处置截止日重判SLA；成本已按已完成口径计提', '客服数据专员', '24h'])
newsheet('例外2_数据异常',
         ['例外2：数据异常清单（已完成但完成日期缺失，异常标记=2，共6单7件）', '订单号', '渠道', '优先级', '件数',
          '通知日期', '响应日期', '处置状态', 'SLA判定', '异常原因/备注', '处置建议', '责任人', '时限'],
         d2, [10, 12, 7, 6, 11, 11, 10, 12, 30, 46, 14, 8], left_cols=(10, 11), date_cols=(5, 6))

# ---------- 例外3 P0未触达 ----------
d3 = []
for r in g3:
    basis = '渠道基础P0（Amazon EU/GPSR）' if BASE_PRI[r['渠道']] == 'P0' else '件数≥3由P1升档P0'
    last = D(r['通知日期']) if r['通知日期'] else (r['备注'].replace('排期', '排期日') if r['备注'] else '')
    d3.append([r['订单号'], r['渠道'], basis, int(r['件数']), r['通知状态'], last,
               NOTICE_DEAD[r['_p']], r['_label'],
               '24h内人工电话+平台工单双通道触达并留存送达回执；GPSR合规辖区优先，3件大单BF-00001指定专人跟进',
               '海外运营-欧洲+客服主管', '24h'])
s, endr = newsheet('例外3_P0未触达',
         ['例外3：P0未触达清单（派生P0且通知状态≠已通知，共5单7件）', '订单号', '渠道', 'P0派生依据', '件数',
          '通知状态', '末次发送/排期', '通知截止日', 'SLA判定', '处置建议', '责任人', '时限'],
         d3, [10, 12, 22, 6, 15, 16, 12, 10, 48, 22, 8], left_cols=(9,), date_cols=(7,))
for r0 in range(3, endr):
    s.cell(r0, 5).fill = WARN

# ---------- 例外4 通知逾期 ----------
d4 = []
for r in g4:
    last = D(r['通知日期']) if r['通知日期'] else (D(r['备注'].replace('排期', '')) if r['备注'] and '排期' in r['备注'] else '')
    d4.append([r['订单号'], r['渠道'], r['_p'], int(r['件数']), r['通知状态'], last,
               NOTICE_DEAD[r['_p']], r['客户响应'], r['处置方式'], r['处置状态'], r['_label'], r['_nl_desc'],
               '按RR-03升级渠道运营经理人工跟进：补发并切换邮件+短信+站内信/电话备用通道，排查退信，留存送达证据，本周完成批次复盘'])
s, endr = newsheet('例外4_通知逾期',
         ['例外4：通知逾期清单（满足SLA口径“通知逾期”条件，共69单77件）', '订单号', '渠道', '优先级', '件数', '通知状态',
          '末次发送/排期日', '通知截止日', '客户响应', '处置方式', '处置状态', 'SLA判定', '逾期情形', '处置建议'],
         d4, [10, 16, 7, 6, 15, 14, 12, 9, 15, 18, 12, 30, 50], left_cols=(13, 14), date_cols=(6, 7))
s.cell(endr, 1, '注：BF-00005/BF-00006为换货单，通知逾期独立成立，同时仍需在01-15后发货（见例外5附注）；BF-00002兼数据异常。')
s.merge_cells(start_row=endr, start_column=1, end_row=endr, end_column=13)
s.cell(endr, 1).font = BOLD; s.cell(endr, 1).fill = WARN; s.cell(endr, 1).alignment = LFT

# ---------- 例外5 换货待到货 ----------
d5 = []
for r in g5:
    d5.append([r['订单号'], r['渠道'], r['_p'], int(r['件数']), D(r['通知日期']), r['_dead'],
               r['客户响应'], r['处置状态'],
               '01-15改进批次到货后按通知顺序供应商直发；发货前告知ETA，签收后回填完成日并回访，豁免期间不计逾期'])
s, endr = newsheet('例外5_换货待到货',
         ['例外5：豁免-换货待到货清单（换货供应商直发且处置截止日<2026-01-15，共158单167件）', '订单号', '渠道', '优先级',
          '件数', '通知日期', '处置截止日', '客户响应', '处置状态', '处置建议'],
         d5, [10, 18, 7, 6, 11, 11, 9, 18, 48], left_cols=(9,), date_cols=(6, 7))
note_lines = ['附注：另有5笔换货单不适用豁免，按正常SLA口径判定，需单独跟进：']
for r in ex5_other:
    note_lines.append('%s（%s，%s，%s）' % (r['订单号'], r['渠道'], r['_label'], r['异常原因'] or r['_nl_desc']))
note_lines.append('其中4笔异常标记=1按RR-06升级处理；BF-00006通知晚于批次截止日判通知逾期，到货后仍需安排发货。')
for line in note_lines:
    s.cell(endr, 1, line)
    s.merge_cells(start_row=endr, start_column=1, end_row=endr, end_column=9)
    s.cell(endr, 1).font = BOLD if endr == endr and line.startswith('附注') else CELL
    s.cell(endr, 1).fill = WARN; s.cell(endr, 1).alignment = LFT
    endr += 1

wb.save(OUT)
print('stage4 exception sheets saved:', len(g1), len(g2), len(g3), len(g4), len(g5), 'non-exempt exchange:', len(ex5_other))
