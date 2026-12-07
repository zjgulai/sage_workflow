# -*- coding: utf-8 -*-
"""第二阶段：分层/渠道汇总、CC-2025成本核销、五类例外清单、口径说明。"""
import datetime
from collections import OrderedDict, Counter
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
RESP_SLA = {'P0': 3, 'P1': 5, 'P2': 10}
PROC_SLA = {'P0': 7, 'P1': 14, 'P2': 21}

wb_src = openpyxl.load_workbook(SRC, read_only=True, data_only=False)
ws = wb_src['处置台账']; it = ws.iter_rows(values_only=True); next(it)
header = list(next(it))
rows = [dict(zip(header, r)) for r in it if r[0]]
wb_src.close()

def derive(r):
    ch, qty = r['渠道'], int(r['件数'])
    bp = BASE_PRI[ch]
    upgraded = qty >= 3 and RANK[bp] > 0
    p = {'P2': 'P1', 'P1': 'P0'}[bp] if upgraded else bp
    nd, rd, cd = D(r['通知日期']), D(r['响应日期']), D(r['完成日期'])
    ns, way, status = r['通知状态'], r['处置方式'], r['处置状态']
    proc_dead = nd + datetime.timedelta(days=PROC_SLA[p]) if nd else None
    notice_late = False
    if ns == '未通知':
        sched = D(r['备注'].replace('排期', '')) if r['备注'] and '排期' in r['备注'] else None
        notice_late = bool(sched and sched > NOTICE_DEAD[p])
    elif ns == '通知异常-重试中':
        notice_late = nd > NOTICE_DEAD[p]
    elif ns == '已通知' and nd > NOTICE_DEAD[p]:
        notice_late = True
    if status == '已完成' and cd:
        label = '达成' if cd <= proc_dead else '处置逾期'
    elif status == '已完成' and not cd:
        label = '通知逾期' if notice_late else '进行中'
    else:
        exempt = (way == '换货-供应商直发' and str(r['异常标记']) != '1'
                  and proc_dead is not None and proc_dead < ARRIVE)
        if exempt and not notice_late:
            label = '豁免-换货待到货'
        elif notice_late:
            label = '通知逾期'
        elif ns == '已通知' and BASE > proc_dead:
            label = '处置逾期'
        else:
            label = '进行中'
    bucket = '已完成' if status == '已完成' else ('未触达' if status == '未开始' else '处理中')
    return p, label, notice_late, bucket, proc_dead

for r in rows:
    r['_p'], r['_label'], r['_nl'], r['_bucket'], r['_dead'] = derive(r)

# ---------- 样式 ----------
TITLE_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F3864')
H_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
CELL = Font(name='微软雅黑', size=10)
BOLD = Font(name='微软雅黑', size=10, bold=True)
H_FILL = PatternFill('solid', fgColor='305496')
SUB_FILL = PatternFill('solid', fgColor='D9E1F2')
TOT_FILL = PatternFill('solid', fgColor='FCE4D6')
WARN = PatternFill('solid', fgColor='FFF2CC')
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LFT = Alignment(horizontal='left', vertical='center', wrap_text=True)

def title(ws, text, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(1, 1, text); c.font = TITLE_FONT
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 26

def head(ws, row, ncol):
    for c in range(1, ncol + 1):
        x = ws.cell(row, c); x.font = H_FONT; x.fill = H_FILL; x.alignment = CEN; x.border = BORDER

def body(ws, r1, r2, ncol, left_cols=()):
    for rr in range(r1, r2 + 1):
        for cc in range(1, ncol + 1):
            x = ws.cell(rr, cc); x.font = CELL; x.border = BORDER
            x.alignment = LFT if cc in left_cols else CEN

wb = openpyxl.load_workbook(OUT)
wb.calculation.fullCalcOnLoad = True
DET = "'客户处置明细'"
R1, R2 = 3, 923
def cf(criteria_col, criteria):
    return 'COUNTIFS(%s!%s%d:%s%d,"%s")' % (DET, criteria_col, R1, criteria_col, R2, criteria)
def cf2(c1, v1, c2, v2):
    return 'COUNTIFS(%s!%s%d:%s%d,"%s",%s!%s%d:%s%d,"%s")' % (DET, c1, R1, c1, R2, v1, DET, c2, R1, c2, R2, v2)
def sf2(sum_col, c1, v1, c2=None, v2=None):
    base = 'SUMIFS(%s!%s%d:%s%d,%s!%s%d:%s%d,"%s"' % (DET, sum_col, R1, sum_col, R2, DET, c1, R1, c1, R2, v1)
    if c2:
        base += ',%s!%s%d:%s%d,"%s")' % (DET, c2, R1, c2, R2, v2)
    else:
        base += ')'
    return base

# ============================================================
# Sheet 3 分层与渠道汇总
# ============================================================
s3 = wb.create_sheet('分层与渠道汇总')
cols3 = ['维度', '类别', '订单数', '件数', '已通知', '已响应', '已完成', '达成', '处置逾期', '通知逾期',
         '逾期合计', '进行中', '豁免-换货待到货', '响应SLA逾期', '已完成成本USD', '处理中敞口USD', '未触达敞口USD', '成本合计USD']
title(s3, '分层（RR-01派生优先级）与渠道双维度汇总（公式实时引用客户处置明细，可复算）', len(cols3))
s3.append(cols3); head(s3, 2, len(cols3))
def summary_row(ws, rr, dim, cat, key_col, key_val, total=False):
    ws.cell(rr, 1, dim); ws.cell(rr, 2, cat)
    if total:
        ws.cell(rr, 3, '=COUNTA(%s!A%d:A%d)' % (DET, R1, R2))
        ws.cell(rr, 4, '=SUM(%s!E%d:E%d)' % (DET, R1, R2))
        ws.cell(rr, 5, '=COUNTIF(%s!J%d:J%d,"已通知")' % (DET, R1, R2))
        ws.cell(rr, 6, '=COUNTIF(%s!M%d:M%d,"已响应")' % (DET, R1, R2))
        ws.cell(rr, 7, '=COUNTIF(%s!R%d:R%d,"已完成")' % (DET, R1, R2))
        for col, lab in ((8, '达成'), (9, '处置逾期'), (10, '通知逾期'), (12, '进行中'), (13, '豁免-换货待到货')):
            ws.cell(rr, col, '=COUNTIF(%s!U%d:U%d,"%s")' % (DET, R1, R2, lab))
        ws.cell(rr, 14, '=COUNTIF(%s!P%d:P%d,"是")' % (DET, R1, R2))
        ws.cell(rr, 15, "=SUMIF(%s!W%d:W%d,\"已完成\",%s!Y%d:Y%d)" % (DET, R1, R2, DET, R1, R2))
        ws.cell(rr, 16, "=SUMIF(%s!W%d:W%d,\"处理中\",%s!Y%d:Y%d)" % (DET, R1, R2, DET, R1, R2))
        ws.cell(rr, 17, "=SUMIF(%s!W%d:W%d,\"未触达\",%s!Y%d:Y%d)" % (DET, R1, R2, DET, R1, R2))
    else:
        kc = key_col
        ws.cell(rr, 3, '=' + cf2(kc, key_val, 'A', '<>'))
        ws.cell(rr, 4, '=' + sf2('E', kc, key_val))
        ws.cell(rr, 5, '=' + cf2(kc, key_val, 'J', '已通知'))
        ws.cell(rr, 6, '=' + cf2(kc, key_val, 'M', '已响应'))
        ws.cell(rr, 7, '=' + cf2(kc, key_val, 'R', '已完成'))
        for col, lab in ((8, '达成'), (9, '处置逾期'), (10, '通知逾期'), (12, '进行中'), (13, '豁免-换货待到货')):
            ws.cell(rr, col, '=' + cf2(kc, key_val, 'U', lab))
        ws.cell(rr, 14, '=' + cf2(kc, key_val, 'P', '是'))
        ws.cell(rr, 15, '=' + sf2('Y', kc, key_val, 'W', '已完成'))
        ws.cell(rr, 16, '=' + sf2('Y', kc, key_val, 'W', '处理中'))
        ws.cell(rr, 17, '=' + sf2('Y', kc, key_val, 'W', '未触达'))
    ws.cell(rr, 11, '=I%d+J%d' % (rr, rr))
    ws.cell(rr, 18, '=O%d+P%d+Q%d' % (rr, rr, rr))
rr = 3
for p in ['P0', 'P1', 'P2']:
    summary_row(s3, rr, '优先级', p, 'I', p); rr += 1
summary_row(s3, rr, '优先级', '合计', '', '', total=True); rr += 1
prio_total_row = rr - 1
for ch in CHANNELS:
    summary_row(s3, rr, '渠道', ch, 'C', ch); rr += 1
summary_row(s3, rr, '渠道', '合计', '', '', total=True); rr += 1
end3 = rr - 1
body(s3, 3, end3, len(cols3))
for x in (prio_total_row, end3):
    for cc in range(1, len(cols3) + 1):
        s3.cell(x, cc).fill = TOT_FILL; s3.cell(x, cc).font = BOLD
for r0 in range(3, end3 + 1):
    for cc in (4, 15, 16, 17, 18):
        s3.cell(r0, cc).number_format = '#,##0'
for idx, w in enumerate([8, 18, 8, 8, 8, 8, 8, 8, 9, 9, 9, 8, 14, 11, 13, 13, 13, 13], start=1):
    s3.column_dimensions[get_column_letter(idx)].width = w
s3.freeze_panes = 'C3'

# ============================================================
# Sheet 4 渠道通知回执对账（附件04）
# ============================================================
s4 = wb.create_sheet('渠道汇总与回执对账')
cols4 = ['渠道', '订单数', '件数', '已通知', '通知异常-重试中', '未通知', '送达率', '已响应', '已通知响应率',
         '已完成', '达成', '处置逾期', '通知逾期', '进行中', '豁免-换货待到货', '成本合计USD']
title(s4, '分渠道处置汇总＋与附件04《渠道通知回执汇总》对账（差异为0即账账相符，截至2025-12-15）', len(cols4) + 6)
s4.append(cols4 + ['附件04订单数', '附件04已通知', '附件04异常', '附件04未通知', '订单差异', '通知差异'])
head(s4, 2, len(cols4) + 6)
att04 = {
    'Amazon US': (339, 317, 12, 10), 'Amazon EU': (177, 173, 3, 1),
    'Shopify独立站': (125, 117, 4, 4), 'TikTok Shop': (106, 99, 4, 3),
    'Mercado Libre墨西哥': (81, 69, 4, 8), '天猫国际/京东国际': (51, 48, 2, 1),
    '线下门店': (42, 34, 5, 3)}
rr = 3
for ch in CHANNELS + ['合计']:
    s4.cell(rr, 1, ch)
    if ch == '合计':
        s4.cell(rr, 2, '=COUNTA(%s!A%d:A%d)' % (DET, R1, R2))
        s4.cell(rr, 3, '=SUM(%s!E%d:E%d)' % (DET, R1, R2))
        s4.cell(rr, 4, '=COUNTIF(%s!J%d:J%d,"已通知")' % (DET, R1, R2))
        s4.cell(rr, 5, '=COUNTIF(%s!J%d:J%d,"通知异常-重试中")' % (DET, R1, R2))
        s4.cell(rr, 6, '=COUNTIF(%s!J%d:J%d,"未通知")' % (DET, R1, R2))
        s4.cell(rr, 8, '=COUNTIF(%s!M%d:M%d,"已响应")' % (DET, R1, R2))
        s4.cell(rr, 10, '=COUNTIF(%s!R%d:R%d,"已完成")' % (DET, R1, R2))
        for col, lab in ((11, '达成'), (12, '处置逾期'), (13, '通知逾期'), (14, '进行中'), (15, '豁免-换货待到货')):
            s4.cell(rr, col, '=COUNTIF(%s!U%d:U%d,"%s")' % (DET, R1, R2, lab))
        s4.cell(rr, 16, '=SUM(%s!Y%d:Y%d)' % (DET, R1, R2))
        s4.cell(rr, 17, 921); s4.cell(rr, 18, 857); s4.cell(rr, 19, 34); s4.cell(rr, 20, 30)
    else:
        s4.cell(rr, 2, '=' + cf2('C', ch, 'A', '<>'))
        s4.cell(rr, 3, '=' + sf2('E', 'C', ch))
        s4.cell(rr, 4, '=' + cf2('C', ch, 'J', '已通知'))
        s4.cell(rr, 5, '=' + cf2('C', ch, 'J', '通知异常-重试中'))
        s4.cell(rr, 6, '=' + cf2('C', ch, 'J', '未通知'))
        s4.cell(rr, 8, '=' + cf2('C', ch, 'M', '已响应'))
        s4.cell(rr, 10, '=' + cf2('C', ch, 'R', '已完成'))
        for col, lab in ((11, '达成'), (12, '处置逾期'), (13, '通知逾期'), (14, '进行中'), (15, '豁免-换货待到货')):
            s4.cell(rr, col, '=' + cf2('C', ch, 'U', lab))
        s4.cell(rr, 16, '=' + sf2('Y', 'C', ch))
        a = att04[ch]
        s4.cell(rr, 17, a[0]); s4.cell(rr, 18, a[1]); s4.cell(rr, 19, a[2]); s4.cell(rr, 20, a[3])
    s4.cell(rr, 7, '=D%d/B%d' % (rr, rr)); s4.cell(rr, 7).number_format = '0.0%'
    s4.cell(rr, 9, '=H%d/D%d' % (rr, rr)); s4.cell(rr, 9).number_format = '0.0%'
    s4.cell(rr, 21, '=B%d-Q%d' % (rr, rr)); s4.cell(rr, 22, '=D%d-R%d' % (rr, rr))
    for cc in (3, 16):
        s4.cell(rr, cc).number_format = '#,##0'
    rr += 1
end4 = rr - 1
body(s4, 3, end4, 22)
for cc in range(1, 23):
    s4.cell(end4, cc).fill = TOT_FILL; s4.cell(end4, cc).font = BOLD
for idx, w in enumerate([18, 8, 8, 8, 13, 8, 9, 8, 11, 8, 8, 9, 9, 8, 14, 13, 11, 11, 10, 11, 9, 9], start=1):
    s4.column_dimensions[get_column_letter(idx)].width = w
s4.freeze_panes = 'B3'

wb.save(OUT)
print('stage2 sheets 3/4 saved')
