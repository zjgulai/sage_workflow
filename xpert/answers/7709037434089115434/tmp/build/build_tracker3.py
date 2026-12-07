# -*- coding: utf-8 -*-
"""第三阶段：CC-2025成本核销、五类例外清单、口径与规则说明。"""
import datetime
from collections import Counter
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = '/Users/pray/project/xpert/answers/7709037434089115434'
SRC = BASE_DIR + '/attachments/附件01_受影响客户与处置台账.xlsx'
OUT = BASE_DIR + '/tmp/build/BF-150受影响客户处置跟踪表_新.xlsx'

def D(s):
    return datetime.date.fromisoformat(s) if s else None
BASE = D('2025-12-15'); ARRIVE = D('2026-01-15')
CHANNELS = ['Amazon US', 'Amazon EU', 'Shopify独立站', 'TikTok Shop',
            'Mercado Libre墨西哥', '天猫国际/京东国际', '线下门店']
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
    proc_dead = nd + datetime.timedelta(days=PROC_SLA[p]) if nd else None
    nl = False
    if ns == '未通知':
        sched = D(r['备注'].replace('排期', '')) if r['备注'] and '排期' in r['备注'] else None
        nl = bool(sched and sched > NOTICE_DEAD[p])
    elif ns == '通知异常-重试中':
        nl = nd > NOTICE_DEAD[p]
    elif ns == '已通知' and nd > NOTICE_DEAD[p]:
        nl = True
    if status == '已完成' and cd:
        label = '达成' if cd <= proc_dead else '处置逾期'
    elif status == '已完成':
        label = '通知逾期' if nl else '进行中'
    else:
        exempt = (way == '换货-供应商直发' and str(r['异常标记']) != '1' and proc_dead and proc_dead < ARRIVE)
        if exempt and not nl:
            label = '豁免-换货待到货'
        elif nl:
            label = '通知逾期'
        elif ns == '已通知' and BASE > proc_dead:
            label = '处置逾期'
        else:
            label = '进行中'
    return p, label, nl, proc_dead
for r in rows:
    r['_p'], r['_label'], r['_nl'], r['_dead'] = derive(r)

# 例外分组
g1 = [r for r in rows if str(r['异常标记']) == '1']
g2 = [r for r in rows if str(r['异常标记']) == '2']
g3 = [r for r in rows if r['_p'] == 'P0' and r['通知状态'] != '已通知']
g4 = [r for r in rows if r['_nl']]
g5 = [r for r in rows if r['_label'] == '豁免-换货待到货']
for name, g in [('处置异常', g1), ('数据异常', g2), ('P0未触达', g3), ('通知逾期', g4), ('换货待到货', g5)]:
    print(name, len(g), '件数', sum(int(x['件数']) for x in g))

SUGG1 = {
    '退货包装破损拒收': '按RR-06立即升级供应链+客服，48h内完成破损举证与责任判定，安排二次上门取件或转全额退款，留存物流照片',
    '地址无法投递': '48h内多渠道联系客户核实有效地址并重新派送；逾期无法联系则挂起处置并保留召回送达证据，避免旧机外流',
    '客户拒收换货': '客服主管48h内回访拒收原因，提供全额退款或重新约定换货两个选项，确认后24h内流转仓配执行',
    '换货缺货延迟': '按RR-06顺延至2026-01-15改进批次到货后统一发货，48h内主动告知客户新ETA并给予进度跟踪触点',
    '客户要求升级补偿': '升级渠道运营经理+客服主管48h内接洽，依召回政策与凭证评估合理补偿方案，沟通记录归档，必要时法务复核',
}
TITLE_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F3864')
H_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
CELL = Font(name='微软雅黑', size=10)
BOLD = Font(name='微软雅黑', size=10, bold=True)
H_FILL = PatternFill('solid', fgColor='305496')
TOT_FILL = PatternFill('solid', fgColor='FCE4D6')
WARN = PatternFill('solid', fgColor='FFF2CC')
PARAM_FILL = PatternFill('solid', fgColor='E2EFDA')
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

wb = openpyxl.load_workbook(OUT)
wb.calculation.fullCalcOnLoad = True
DET = "'客户处置明细'"; R1, R2 = 3, 923

# ============================================================
# Sheet 5 成本核销（CC-2025）
# ============================================================
s5 = wb.create_sheet('成本核销CC-2025')
title(s5, '客户处置成本核销与敞口测算（口径=附件03 CC-2025，币种USD，跟踪基准日2025-12-15）', 6)
s5.append(['一、成本参数（附件03原值）', '', '', '', '', '']); s5.merge_cells('A2:F2')
s5['A2'].font = BOLD; s5['A2'].fill = PARAM_FILL
params = [
    ('退款单价', '92 USD/件', '全渠道', '近90天实际成交均价（含税前）'),
    ('非FBA退货运费补贴', '+8 USD/件', 'Shopify/TikTok/ML/天猫京东/线下门店', '客户退货运费品牌承担，非FBA退款件单位成本=92+8=100'),
    ('FBA逆向物流', '0', 'Amazon US/EU', '平台承担退货运费；另0.5USD/件FBA处理费已在审批测算，本跟踪表不重复计提'),
    ('换货件成本', '62 USD/件', '换货-供应商直发（163单/172件）', '改进批次新品45+干线/尾程物流17'),
    ('换货到货时点', '2026-01-15起', '供应商改进批次', '换货SLA豁免依据，到货前换货件不可能完成'),
    ('未触达计价', '按退款-退货口径', '未通知/通知异常/未有效响应', '未选处置方式一律按92（非FBA+8）测算，为乐观情形下限'),
]
r = 3
for p in params:
    s5.append(list(p)); r += 1
for rr in range(3, r):
    for cc in range(1, 5):
        x = s5.cell(rr, cc); x.font = CELL; x.border = BORDER; x.alignment = LFT
r += 1
s5.cell(r, 1, '二、三档核销与敞口'); s5.cell(r, 1).font = BOLD; s5.cell(r, 1).fill = PARAM_FILL
s5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6); r += 1
hdr_row = r
s5.append(['类别', '订单数', '件数', '单位成本口径', '金额USD', '说明']); head(s5, r, 6); r += 1
bucket_rows = [
    ('已核销-退款（已完成）', '已完成', '退款-退货', '退款92（非FBA+8）', '完成日期缺失6单仍按已完成计（CC-2025明确）'),
    ('已核销-换货（已完成）', '已完成', '换货-供应商直发', '换货62', '2026-01-15前换货不可能完成，本行恒为0'),
    ('待处置敞口-处理中', '处理中', '', '退款92(+8)/换货62', '已选方式、截至基准日未完成订单的预计成本'),
    ('待处置敞口-未触达', '未触达', '', '退款92(+8)', '未通知/通知异常/未有效响应，乐观下限'),
]
start_b = r
for name, bucket, way, unit_desc, note in bucket_rows:
    s5.cell(r, 1, name)
    if way:
        s5.cell(r, 2, '=COUNTIFS(%s!W%d:W%d,"%s",%s!Q%d:Q%d,"%s")' % (DET, R1, R2, bucket, DET, R1, R2, way))
        s5.cell(r, 3, '=SUMIFS(%s!E%d:E%d,%s!W%d:W%d,"%s",%s!Q%d:Q%d,"%s")' % (DET, R1, R2, DET, R1, R2, bucket, DET, R1, R2, way))
        s5.cell(r, 5, '=SUMIFS(%s!Y%d:Y%d,%s!W%d:W%d,"%s",%s!Q%d:Q%d,"%s")' % (DET, R1, R2, DET, R1, R2, bucket, DET, R1, R2, way))
    else:
        s5.cell(r, 2, '=COUNTIF(%s!W%d:W%d,"%s")' % (DET, R1, R2, bucket))
        s5.cell(r, 3, '=SUMIF(%s!W%d:W%d,"%s",%s!E%d:E%d)' % (DET, R1, R2, bucket, DET, R1, R2))
        s5.cell(r, 5, '=SUMIF(%s!W%d:W%d,"%s",%s!Y%d:Y%d)' % (DET, R1, R2, bucket, DET, R1, R2))
    s5.cell(r, 4, unit_desc); s5.cell(r, 6, note)
    r += 1
s5.cell(r, 1, '预计处置总成本')
s5.cell(r, 2, '=SUM(B%d:B%d)' % (start_b, r - 1)); s5.cell(r, 3, '=SUM(C%d:C%d)' % (start_b, r - 1))
s5.cell(r, 5, '=SUM(E%d:E%d)' % (start_b, r - 1)); s5.cell(r, 6, '已核销+敞口，921单968件全量覆盖')
total_row5 = r
r += 2
# 渠道×档位矩阵（USD）
s5.cell(r, 1, '三、分渠道×成本档位矩阵（USD，公式引用明细Y列）'); s5.cell(r, 1).font = BOLD; s5.cell(r, 1).fill = PARAM_FILL
s5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5); r += 1
s5.append(['渠道', '已完成-已核销', '处理中-敞口', '未触达-敞口', '合计']); head(s5, r, 5); r += 1
m_start = r
for ch in CHANNELS:
    s5.cell(r, 1, ch)
    s5.cell(r, 2, '=SUMIFS(%s!Y%d:Y%d,%s!C%d:C%d,"%s",%s!W%d:W%d,"已完成")' % (DET, R1, R2, DET, R1, R2, ch, DET, R1, R2))
    s5.cell(r, 3, '=SUMIFS(%s!Y%d:Y%d,%s!C%d:C%d,"%s",%s!W%d:W%d,"处理中")' % (DET, R1, R2, DET, R1, R2, ch, DET, R1, R2))
    s5.cell(r, 4, '=SUMIFS(%s!Y%d:Y%d,%s!C%d:C%d,"%s",%s!W%d:W%d,"未触达")' % (DET, R1, R2, DET, R1, R2, ch, DET, R1, R2))
    s5.cell(r, 5, '=B%d+C%d+D%d' % (r, r, r)); r += 1
s5.cell(r, 1, '合计')
for cc in (2, 3, 4, 5):
    col = get_column_letter(cc)
    s5.cell(r, cc, '=SUM(%s%d:%s%d)' % (col, m_start, col, r - 1))
m_end = r
r += 2
# 件数矩阵
s5.cell(r, 1, '四、分渠道×成本档位矩阵（件数）'); s5.cell(r, 1).font = BOLD; s5.cell(r, 1).fill = PARAM_FILL
s5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5); r += 1
s5.append(['渠道', '已完成', '处理中', '未触达', '合计']); head(s5, r, 5); r += 1
q_start = r
for ch in CHANNELS:
    s5.cell(r, 1, ch)
    s5.cell(r, 2, '=SUMIFS(%s!E%d:E%d,%s!C%d:C%d,"%s",%s!W%d:W%d,"已完成")' % (DET, R1, R2, DET, R1, R2, ch, DET, R1, R2))
    s5.cell(r, 3, '=SUMIFS(%s!E%d:E%d,%s!C%d:C%d,"%s",%s!W%d:W%d,"处理中")' % (DET, R1, R2, DET, R1, R2, ch, DET, R1, R2))
    s5.cell(r, 4, '=SUMIFS(%s!E%d:E%d,%s!C%d:C%d,"%s",%s!W%d:W%d,"未触达")' % (DET, R1, R2, DET, R1, R2, ch, DET, R1, R2))
    s5.cell(r, 5, '=B%d+C%d+D%d' % (r, r, r)); r += 1
s5.cell(r, 1, '合计')
for cc in (2, 3, 4, 5):
    col = get_column_letter(cc)
    s5.cell(r, cc, '=SUM(%s%d:%s%d)' % (col, q_start, col, r - 1))
q_end = r
# 样式
body(s5, hdr_row + 1, total_row5, 6, left_cols=(1, 4, 6))
for rr in range(total_row5, total_row5 + 1):
    for cc in range(1, 7):
        s5.cell(rr, cc).fill = TOT_FILL; s5.cell(rr, cc).font = BOLD
body(s5, m_start, m_end, 5)
for cc in range(1, 6):
    s5.cell(m_end, cc).fill = TOT_FILL; s5.cell(m_end, cc).font = BOLD
body(s5, q_start, q_end, 5)
for cc in range(1, 6):
    s5.cell(q_end, cc).fill = TOT_FILL; s5.cell(q_end, cc).font = BOLD
for rr in range(hdr_row + 1, q_end + 1):
    for cc in (2, 3, 4, 5):
        c = s5.cell(rr, cc)
        if isinstance(c.value, str) and c.value.startswith('='):
            c.number_format = '#,##0'
setw(s5, [26, 16, 16, 22, 14, 46])
s5.freeze_panes = 'A3'

wb.save(OUT)
print('stage3a cost sheet saved; rows:', r)
