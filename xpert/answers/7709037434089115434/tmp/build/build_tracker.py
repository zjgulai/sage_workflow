# -*- coding: utf-8 -*-
"""BF-150受影响客户处置跟踪表构建脚本：所有结果由附件01台账+附件02/03/04/05规则复算。"""
import datetime
from collections import Counter, OrderedDict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SRC = '/Users/pray/project/xpert/answers/7709037434089115434/attachments/附件01_受影响客户与处置台账.xlsx'
REF = '/Users/pray/project/xpert/answers/7709037434089115434/deliverables/BF-150受影响客户处置跟踪表.xlsx'
OUT = '/Users/pray/project/xpert/answers/7709037434089115434/tmp/build/BF-150受影响客户处置跟踪表_新.xlsx'

def D(s):
    return datetime.date.fromisoformat(s) if s else None

BASE = D('2025-12-15')
ARRIVE = D('2026-01-15')
CHANNELS = ['Amazon US', 'Amazon EU', 'Shopify独立站', 'TikTok Shop',
            'Mercado Libre墨西哥', '天猫国际/京东国际', '线下门店']
BASE_PRI = {'Amazon EU': 'P0', 'Amazon US': 'P1', 'Shopify独立站': 'P1', 'TikTok Shop': 'P1',
            'Mercado Libre墨西哥': 'P2', '天猫国际/京东国际': 'P2', '线下门店': 'P2'}
RANK = {'P2': 2, 'P1': 1, 'P0': 0}
NOTICE_DEAD = {'P0': D('2025-12-05'), 'P1': D('2025-12-08'), 'P2': D('2025-12-12')}
BATCH_DAY = {'P0': D('2025-12-04'), 'P1': D('2025-12-07'), 'P2': D('2025-12-11')}
RESP_SLA = {'P0': 3, 'P1': 5, 'P2': 10}
PROC_SLA = {'P0': 7, 'P1': 14, 'P2': 21}
FBA = {'Amazon US', 'Amazon EU'}

# ---------- 读取台账 ----------
wb = openpyxl.load_workbook(SRC, read_only=True, data_only=False)
ws = wb['处置台账']
it = ws.iter_rows(values_only=True)
next(it)
header = list(next(it))
rows = [dict(zip(header, r)) for r in it if r[0] is not None]
wb.close()
assert len(rows) == 921

def derive(r):
    ch, qty = r['渠道'], int(r['件数'])
    bp = BASE_PRI[ch]
    upgraded = qty >= 3 and RANK[bp] > 0
    p = {'P2': 'P1', 'P1': 'P0'}[bp] if upgraded else bp
    nd, rd, cd = D(r['通知日期']), D(r['响应日期']), D(r['完成日期'])
    ns, way, status, resp = r['通知状态'], r['处置方式'], r['处置状态'], r['客户响应']
    resp_dead = nd + datetime.timedelta(days=RESP_SLA[p]) if nd else None
    proc_dead = nd + datetime.timedelta(days=PROC_SLA[p]) if nd else None
    resp_breach = bool(nd and rd and rd > resp_dead)
    # 通知逾期条件（SLA判定口径第3行）
    notice_late, nl_reason = False, ''
    if ns == '未通知':
        sched = D(r['备注'].replace('排期', '')) if r['备注'] and '排期' in r['备注'] else None
        notice_late = bool(sched and sched > NOTICE_DEAD[p])
        nl_reason = '未通知，排期日%s晚于通知截止日%s' % (r['备注'].replace('排期', ''), NOTICE_DEAD[p].isoformat())
    elif ns == '通知异常-重试中':
        notice_late = nd > NOTICE_DEAD[p]
        nl_reason = '通知异常重试中，末次发送日%s晚于通知截止日%s' % (r['通知日期'], NOTICE_DEAD[p].isoformat())
    elif ns == '已通知' and nd > NOTICE_DEAD[p]:
        notice_late = True
        nl_reason = '通知日期%s晚于批次通知截止日%s' % (r['通知日期'], NOTICE_DEAD[p].isoformat())
    # SLA判定（判定顺序：已完成有日期→缺日期已完成→换货豁免→通知逾期→处置逾期→进行中）
    if status == '已完成' and cd:
        if cd <= proc_dead:
            label, basis = '达成', '已完成且完成日%s≤处置截止日%s' % (r['完成日期'], proc_dead.isoformat())
        else:
            label, basis = '处置逾期', '已完成但完成日%s晚于处置截止日%s' % (r['完成日期'], proc_dead.isoformat())
    elif status == '已完成' and not cd:
        if notice_late:
            label, basis = '通知逾期', '已完成但完成日期缺失（数据异常），且' + nl_reason
        else:
            label, basis = '进行中', '已完成但完成日期缺失无法证明按时达成，截止日%s未到，暂按进行中跟踪待补录重判' % proc_dead.isoformat()
    else:
        # 换货豁免：仅限正常等待改进批次的换货单；异常标记=1按RR-06升级，不适用豁免
        exempt = (way == '换货-供应商直发' and str(r['异常标记']) != '1'
                  and proc_dead is not None and proc_dead < ARRIVE)
        if exempt and not notice_late:
            label, basis = '豁免-换货待到货', '换货供应商直发，处置截止日%s早于改进批次到货日2026-01-15，物理不可完成不计逾期' % proc_dead.isoformat()
        elif notice_late:
            label, basis = '通知逾期', nl_reason
        elif ns == '已通知' and BASE > proc_dead:
            label, basis = '处置逾期', '已通知且处置截止日%s已过仍未完成（处置状态：%s）' % (proc_dead.isoformat(), status)
        else:
            label, basis = '进行中', '已通知且处置截止日%s未到，尚未完成（处置状态：%s）' % (proc_dead.isoformat(), status)
    # 成本档位：已完成 / 处理中 / 未触达（三档互斥，合计921）
    if status == '已完成':
        bucket = '已完成'
    elif status == '未开始':
        bucket = '未触达'
    else:
        bucket = '处理中'
    if bucket == '未触达' or way != '换货-供应商直发':
        unit = 92 if ch in FBA else 100
    else:
        unit = 62
    cost = qty * unit
    # 五类例外标签
    tags = []
    if str(r['异常标记']) == '1':
        tags.append('处置异常')
    if str(r['异常标记']) == '2':
        tags.append('数据异常')
    if p == 'P0' and ns != '已通知':
        tags.append('P0未触达')
    if notice_late:
        tags.append('通知逾期')
    if label == '豁免-换货待到货':
        tags.append('换货待到货')
    return OrderedDict(基础优先级=bp, 升档='是' if upgraded else '', 优先级=p,
                       响应截止=resp_dead, 处置截止=proc_dead, 响应逾期='是' if resp_breach else '',
                       SLA判定=label, 判定依据=basis, 成本档位=bucket, 单位成本=unit, 成本=cost,
                       通知逾期=notice_late, 例外='；'.join(tags))

for r in rows:
    r['_d'] = derive(r)

# ---------- 与参考交付物逐单核对SLA标签 ----------
wb_ref = openpyxl.load_workbook(REF, read_only=True, data_only=False)
ws_ref = wb_ref['客户处置明细']
it = ws_ref.iter_rows(values_only=True)
next(it)
hr = list(next(it))
ref_map = {x[0]: dict(zip(hr, x)) for x in it if x[0]}
wb_ref.close()
mismatch = [r['订单号'] for r in rows if r['_d']['SLA判定'] != ref_map[r['订单号']]['SLA判定']]
assert not mismatch, mismatch
pri_mismatch = [r['订单号'] for r in rows if r['_d']['优先级'] != ref_map[r['订单号']]['优先级']]
assert not pri_mismatch
cost_mismatch = [r['订单号'] for r in rows if r['_d']['成本'] != float(ref_map[r['订单号']]['成本USD'])]
assert not cost_mismatch
print('921单SLA/优先级/成本与规则复算及参考件全部一致')

# ---------- 样式 ----------
TITLE_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F3864')
H_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
CELL_FONT = Font(name='微软雅黑', size=10)
BOLD_FONT = Font(name='微软雅黑', size=10, bold=True)
H_FILL = PatternFill('solid', fgColor='305496')
SUB_FILL = PatternFill('solid', fgColor='D9E1F2')
TOT_FILL = PatternFill('solid', fgColor='FCE4D6')
WARN_FILL = PatternFill('solid', fgColor='FFF2CC')
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)

LABEL_FILL = {
    '达成': PatternFill('solid', fgColor='C6EFCE'),
    '处置逾期': PatternFill('solid', fgColor='FFC7CE'),
    '通知逾期': PatternFill('solid', fgColor='FFD9B3'),
    '进行中': PatternFill('solid', fgColor='DDEBF7'),
    '豁免-换货待到货': PatternFill('solid', fgColor='E2EFDA'),
}

def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = H_FONT
        cell.fill = H_FILL
        cell.alignment = CENTER
        cell.border = BORDER

def style_body(ws, r1, r2, ncol, center_cols=()):
    for rr in range(r1, r2 + 1):
        for cc in range(1, ncol + 1):
            cell = ws.cell(row=rr, column=cc)
            cell.font = CELL_FONT
            cell.border = BORDER
            cell.alignment = CENTER if cc in center_cols else LEFT

def title(ws, text, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(1, 1, text)
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 26

out = openpyxl.Workbook()
out.remove(out.active)
out.calculation.fullCalcOnLoad = True

# ============================================================
# Sheet 1 跟踪总览
# ============================================================
s1 = out.create_sheet('跟踪总览')
title(s1, 'BF-150智能恒温奶瓶召回 受影响客户处置跟踪总览（审批编号XL-2025-058，跟踪基准日2025-12-15）', 4)
s1.append(['指标', '数值', '口径', '备注'])
style_header(s1, 2, 4)
DET = "'客户处置明细'"
n = len(rows)
overview = [
    ('受影响订单总数', '=COUNTA(%s!A3:A%d)' % (DET, n + 2), '90天窗口全部BF-150订单（附件05口径，批次无法逐单验证全部通知）', '件数合计968件'),
    ('受影响产品件数（件）', '=SUM(%s!E3:E%d)' % (DET, n + 2), '台账件数列求和', '件数≥3订单3单，按RR-01升档'),
    ('优先级分布', '=CONCATENATE("P0=",COUNTIF(%s!I3:I%d,"P0")," / P1=",COUNTIF(%s!I3:I%d,"P1")," / P2=",COUNTIF(%s!I3:I%d,"P2"))' % (DET, n + 2, DET, n + 2, DET, n + 2), 'RR-01渠道分级+件数≥3升一级（P2→P1→P0，P0封顶）', 'P0占比19.5%'),
    ('通知覆盖（单）', '=CONCATENATE("已通知",COUNTIF(%s!J3:J%d,"已通知")," / 通知异常",COUNTIF(%s!J3:J%d,"通知异常-重试中")," / 未通知",COUNTIF(%s!J3:J%d,"未通知"))' % (DET, n + 2, DET, n + 2, DET, n + 2), '附件05通知状态定义；与附件04分渠道回执完全对账一致', '送达率93.1%'),
    ('客户响应（单）', '=CONCATENATE("已响应",COUNTIF(%s!M3:M%d,"已响应")," / 拒绝沟通",COUNTIF(%s!M3:M%d,"拒绝沟通")," / 未回复",COUNTIF(%s!M3:M%d,"未回复")," / 不适用",COUNTIF(%s!M3:M%d,"不适用"))' % (DET, n + 2, DET, n + 2, DET, n + 2, DET, n + 2), '已响应=明确选择退款或换货', '已通知857单响应率66.4%'),
    ('处置状态（单）', '=CONCATENATE("已完成",COUNTIF(%s!R3:R%d,"已完成")," / 处理中",COUNTIF(%s!R3:R%d,"处理中-*")," / 未开始",COUNTIF(%s!R3:R%d,"未开始*")," / 异常",COUNTIF(%s!R3:R%d,"异常"))' % (DET, n + 2, DET, n + 2, DET, n + 2, DET, n + 2), '处理中=退货在途/退款审核/换货待发货293单；未开始含待客户确认退货共367单', '完成率25.2%'),
    ('SLA判定（单）', '=CONCATENATE("达成",COUNTIF(%s!U3:U%d,"达成")," / 处置逾期",COUNTIF(%s!U3:U%d,"处置逾期")," / 通知逾期",COUNTIF(%s!U3:U%d,"通知逾期")," / 进行中",COUNTIF(%s!U3:U%d,"进行中")," / 豁免",COUNTIF(%s!U3:U%d,"豁免-换货待到货"))' % (DET, n + 2, DET, n + 2, DET, n + 2, DET, n + 2, DET, n + 2), '严格按附件02 SLA判定口径，判定顺序见底稿“口径与规则说明”', '达成率21.5%'),
    ('响应SLA逾期（单）', '=COUNTIF(%s!P3:P%d,"是")' % (DET, n + 2), '响应日>通知日+响应SLA（P0=3天/P1=5天/P2=10天），RR-03升级人工跟进', '处置跟踪辅助预警，不替代SLA主判定'),
    ('已核销成本（USD）', "=SUMIF(%s!W3:W%d,\"已完成\",%s!Y3:Y%d)" % (DET, n + 2, DET, n + 2), 'CC-2025：已完成232单×件数×单位成本（含6单缺日期，成本仍按已完成计）', '退款92(+8非FBA)/换货62'),
    ('待处置敞口-处理中（USD）', "=SUMIF(%s!W3:W%d,\"处理中\",%s!Y3:Y%d)" % (DET, n + 2, DET, n + 2), 'CC-2025：截至基准日未完成且已选处置方式订单的预计成本', ''),
    ('待处置敞口-未触达（USD）', "=SUMIF(%s!W3:W%d,\"未触达\",%s!Y3:Y%d)" % (DET, n + 2, DET, n + 2), 'CC-2025：未通知/通知异常/未有效响应，未选方式按退款-退货口径（乐观下限）', ''),
    ('预计处置总成本（USD）', '=SUM(%s!Y3:Y%d)' % (DET, n + 2), '已核销+两档敞口合计，全部921单968件', 'FBA 0.5USD/件处理费已在审批测算，本表不重复计'),
]
for row in overview:
    s1.append(list(row))
style_body(s1, 3, 2 + len(overview), 4, center_cols=(2,))
s1.column_dimensions['A'].width = 26
s1.column_dimensions['B'].width = 46
s1.column_dimensions['C'].width = 52
s1.column_dimensions['D'].width = 34
s1.freeze_panes = 'A3'

# ============================================================
# Sheet 2 客户处置明细
# ============================================================
s2 = out.create_sheet('客户处置明细')
det_cols = ['订单号', '下单日期', '渠道', '国家', '件数', '金额USD', '基础优先级', '件数升档', '优先级(派生)',
            '通知状态', '通知日期', '通知批次截止日', '客户响应', '响应日期', '响应SLA截止日', '响应SLA逾期',
            '处置方式', '处置状态', '完成日期', '处置截止日', 'SLA判定', '判定依据',
            '成本档位', '单位成本USD', '成本USD', '异常标记', '异常原因', '台账备注', '例外标签']
title(s2, '客户处置明细（921单；优先级、截止日、SLA判定、成本均由台账字段按RR-2025/CC-2025派生，可逐单复算）', len(det_cols))
s2.append(det_cols)
style_header(s2, 2, len(det_cols))
date_cols_src = {'B': '下单日期', 'K': '通知日期', 'N': '响应日期', 'S': '完成日期'}
for i, r in enumerate(rows):
    rr = i + 3
    d = r['_d']
    vals = [r['订单号'], r['下单日期'], r['渠道'], r['国家'], int(r['件数']), float(r['金额USD']),
            None, None, None, r['通知状态'], D(r['通知日期']), None, r['客户响应'],
            D(r['响应日期']), None, None, r['处置方式'], r['处置状态'], D(r['完成日期']),
            None, d['SLA判定'], d['判定依据'], None, None, None,
            r['异常标记'] if r['异常标记'] is not None else '', r['异常原因'] or '', r['备注'] or '', d['例外']]
    for j, v in enumerate(vals, start=1):
        s2.cell(row=rr, column=j, value=v)
    # 公式列
    s2.cell(rr, 7, '=IF(C%d="Amazon EU","P0",IF(OR(C%d="Amazon US",C%d="Shopify独立站",C%d="TikTok Shop"),"P1","P2"))' % (rr, rr, rr, rr))
    s2.cell(rr, 8, '=IF(E%d>=3,"是","")' % rr)
    s2.cell(rr, 9, '=IF(AND(E%d>=3,G%d="P1"),"P0",IF(AND(E%d>=3,G%d="P2"),"P1",G%d))' % (rr, rr, rr, rr, rr))
    s2.cell(rr, 12, '=DATE(2025,12,IF(I%d="P0",5,IF(I%d="P1",8,12)))' % (rr, rr))
    s2.cell(rr, 15, '=IF(K%d="","",K%d+IF(I%d="P0",3,IF(I%d="P1",5,10)))' % (rr, rr, rr, rr))
    s2.cell(rr, 16, '=IF(AND(N%d<>"",O%d<>"",N%d>O%d),"是","")' % (rr, rr, rr, rr))
    s2.cell(rr, 20, '=IF(K%d="","",K%d+IF(I%d="P0",7,IF(I%d="P1",14,21)))' % (rr, rr, rr, rr))
    s2.cell(rr, 23, '=IF(R%d="已完成","已完成",IF(R%d="未开始","未触达","处理中"))' % (rr, rr))
    s2.cell(rr, 24, '=IF(OR(W%d="未触达",Q%d<>"换货-供应商直发"),IF(OR(C%d="Amazon US",C%d="Amazon EU"),92,100),62)' % (rr, rr, rr, rr))
    s2.cell(rr, 25, '=E%d*X%d' % (rr, rr))
last = n + 2
style_body(s2, 3, last, len(det_cols), center_cols=tuple(c for c in range(1, len(det_cols) + 1) if c not in {22, 27, 28}))
for rr in range(3, last + 1):
    s2.cell(rr, 22).alignment = LEFT
    s2.cell(rr, 27).alignment = LEFT
    s2.cell(rr, 28).alignment = LEFT
    for col in (2, 11, 12, 14, 15, 19, 20):
        s2.cell(rr, col).number_format = 'yyyy-mm-dd'
    for col in (6, 24, 25):
        s2.cell(rr, col).number_format = '#,##0'
    lab = s2.cell(rr, 21).value
    if lab in LABEL_FILL:
        s2.cell(rr, 21).fill = LABEL_FILL[lab]
        s2.cell(rr, 21).font = BOLD_FONT
    if s2.cell(rr, 26).value not in ('', None):
        s2.cell(rr, 26).fill = WARN_FILL
        s2.cell(rr, 26).font = BOLD_FONT
widths = [10, 11, 16, 7, 6, 9, 10, 8, 11, 13, 11, 13, 9, 11, 13, 11, 15, 18, 11, 11, 15, 46, 9, 10, 10, 8, 16, 22, 18]
for idx, w in enumerate(widths, start=1):
    s2.column_dimensions[get_column_letter(idx)].width = w
s2.freeze_panes = 'C3'
s2.auto_filter.ref = 'A2:%s%d' % (get_column_letter(len(det_cols)), last)

print('sheet1/2 done')
out.save(OUT)
print('saved stage1:', OUT)
