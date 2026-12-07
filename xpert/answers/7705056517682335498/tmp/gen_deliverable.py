#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 deliverable：危机处置效果跟踪报告.xlsx（判定由 d_engine 从附件机械得出）"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import d_engine as D
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from collections import defaultdict

BASE = '/Users/pray/project/xpert/answers/7705056517682335498'
OUT = f'{BASE}/deliverables'
os.makedirs(OUT, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')
OK_FILL = PatternFill('solid', fgColor='C6E0B4')
NO_FILL = PatternFill('solid', fgColor='F8CBAD')
PERIOD_CN = {'baseline': '基线期10-10~17', 'outbreak': '爆发期10-18~24', 'recovery': '恢复期10-25~11-01'}

M01, M02, M03 = D.M01, D.M02, D.M03
rev, ret_rate = D.rev, D.ret_rate
K = {
    'K-01': ('提及量回落率≥50%', D.K01, D.K01_ok, f"(爆发期日均{M01['outbreak']:.1f}-恢复期日均{M01['recovery']:.1f})÷爆发期日均={D.K01:.1f}%"),
    'K-02': ('恢复期负面占比≤基线+10pct', D.M02['recovery'], D.K02_ok, f"恢复期{D.M02['recovery']:.1f}% vs 基线{D.M02['baseline']:.1f}%+10pct={D.M02['baseline']+10:.1f}%"),
    'K-03': ('恢复期工单日均≤基线×1.5', D.M03['recovery'], D.K03_ok, f"恢复期{D.M03['recovery']:.1f}/日 vs 基线{D.M03['baseline']:.1f}/日×1.5={D.M03['baseline']*1.5:.1f}/日"),
    'K-04': ('NB-DB02恢复期≤2星占比≤基线+15pct', D.low_db02['recovery'], D.K04_ok, f"恢复期{D.low_db02['recovery']:.1f}% vs 基线{D.low_db02['baseline']:.1f}%+15pct={D.low_db02['baseline']+15:.1f}%"),
    'K-05': ('NB-DB02恢复期退货率≤基线+8pct', D.rr_db02['recovery'], D.K05_ok, f"恢复期{D.rr_db02['recovery']:.1f}% vs 基线{D.rr_db02['baseline']:.1f}%+8pct={D.rr_db02['baseline']+8:.1f}%"),
}

wb = Workbook()
# ---- Sheet1 跟踪总览 ----
ws = wb.active; ws.title = '跟踪总览'
ws.append(['棉朵BloomBaby · NB-DB02危机处置效果跟踪报告（跟踪日2025-11-01）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['期间口径与指标定义见附件06；恢复标准K-01~K-05全部满足才判定"已恢复"。'])
ws.append([])
hdr = ['指标', '基线期10-10~17', '爆发期10-18~24', '恢复期10-25~11-01', '口径/分母']
ws.append(hdr)
for c in ws[4]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
overview = [
    ('M-01 舆情日均提及量(条/日)', f"{M01['baseline']:.1f}", f"{M01['outbreak']:.1f}", f"{M01['recovery']:.1f}", '五来源合计÷期间天数'),
    ('M-02 负面占比(%)', f"{M02['baseline']:.1f}", f"{M02['outbreak']:.1f}", f"{M02['recovery']:.1f}", '负面数÷提及量'),
    ('M-03 渗漏工单日均(单/日)', f"{M03['baseline']:.1f}", f"{M03['outbreak']:.1f}", f"{M03['recovery']:.1f}", '渗漏标签工单÷期间天数'),
    ('M-04a NB-DB02评论星级均分', f"{rev[('NB-DB02','baseline')]['avg']:.2f}", f"{rev[('NB-DB02','outbreak')]['avg']:.2f}", f"{rev[('NB-DB02','recovery')]['avg']:.2f}", '星级均值'),
    ('M-04b NB-DB02 ≤2星占比(%)', f"{rev[('NB-DB02','baseline')]['low']:.1f}", f"{rev[('NB-DB02','outbreak')]['low']:.1f}", f"{rev[('NB-DB02','recovery')]['low']:.1f}", '≤2星数÷评论数'),
    ('M-04c 对照组评论星级均分(均值)', f"{sum(rev[(s,'baseline')]['avg']*rev[(s,'baseline')]['n'] for s in D.FOCUS[1:])/sum(rev[(s,'baseline')]['n'] for s in D.FOCUS[1:]):.2f}",
     f"{sum(rev[(s,'outbreak')]['avg']*rev[(s,'outbreak')]['n'] for s in D.FOCUS[1:])/sum(rev[(s,'outbreak')]['n'] for s in D.FOCUS[1:]):.2f}",
     f"{sum(rev[(s,'recovery')]['avg']*rev[(s,'recovery')]['n'] for s in D.FOCUS[1:])/sum(rev[(s,'recovery')]['n'] for s in D.FOCUS[1:]):.2f}", 'NB-DB01/NB-Pull/FW-80加权'),
    ('M-05a NB-DB02退货率(%)', f"{D.rr_db02['baseline']:.1f}", f"{D.rr_db02['outbreak']:.1f}", f"{D.rr_db02['recovery']:.1f}", '退货申请÷妥投订单'),
    ('M-05b 对照组退货率(均值%)', f"{sum(ret_rate[(s,'baseline')] for s in D.FOCUS[1:])/3:.1f}",
     f"{sum(ret_rate[(s,'outbreak')] for s in D.FOCUS[1:])/3:.1f}",
     f"{sum(ret_rate[(s,'recovery')] for s in D.FOCUS[1:])/3:.1f}", '三对照组算术均值'),
]
for r in overview:
    ws.append(list(r))
ws.append([])
hdr2 = ['恢复标准', '阈值', '实测值', '判定', '计算口径']
ws.append(hdr2)
for c in ws[ws.max_row]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for k, (name, val, ok, formula) in K.items():
    ws.append([k + ' ' + name, '', f'{val:.1f}', '达标' if ok else '未达标', formula])
    row = ws.max_row
    for c in ws[row]:
        c.alignment = WRAP
        if c.column == 4:
            c.fill = OK_FILL if ok else NO_FILL
ws.append([])
ws.append(['综合判定', f'{D.n_ok}/5项达标', D.verdict, '声量与负面声量显著回落，但负面占比/工单/评论质量/退货率未恢复至标准；建议延长监测至11-15复评，保持FAQ与客服口径，NB-DB02恢复期暂缓加投。'])
for c in ws[ws.max_row]:
    c.alignment = WRAP
    c.font = Font(bold=True)
for j, w in enumerate([34, 16, 16, 16, 46], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ---- Sheet2 分来源舆情 ----
ws2 = wb.create_sheet('分来源舆情')
ws2.append(['监测来源', '基线期日均提及', '爆发期日均提及', '恢复期日均提及', '恢复期负面占比(%)', '峰值日'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
import datetime as dt
per_map = {}
for name,(a,b,_) in D.PERIODS.items():
    for i in range((b-a).days+1):
        per_map[(a+dt.timedelta(days=i)).isoformat()] = name
sagg = defaultdict(lambda: defaultdict(lambda: [0,0]))
for r in D.crisis:
    p = per_map[str(r['日期'])[:10]]
    s = r['监测来源']
    sagg[s][p][0] += int(r['提及量']); sagg[s][p][1] += int(r['负面'])
peak_by_src = {}
for r in D.crisis:
    s = r['监测来源']
    if s not in peak_by_src or int(r['提及量']) > peak_by_src[s][1]:
        peak_by_src[s] = (str(r['日期'])[:10], int(r['提及量']))
for s in ['TikTok评论区', 'Reddit', 'X(Twitter)', 'Trustpilot', 'Amazon评论区']:
    a = sagg[s]
    ws2.append([s,
                round(a['baseline'][0]/8, 1), round(a['outbreak'][0]/7, 1), round(a['recovery'][0]/8, 1),
                round(a['recovery'][1]/a['recovery'][0]*100, 1) if a['recovery'][0] else 0,
                f"{peak_by_src[s][0]}({peak_by_src[s][1]}条)"])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
for j, w in enumerate([16, 15, 15, 15, 18, 16], 1):
    ws2.column_dimensions[chr(64 + j)].width = w

# ---- Sheet3 明细数据 ----
ws3 = wb.create_sheet('判定数据明细')
ws3.append(['数据项', '期间', '合计/样本量', '计算值', '说明'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
DETAILS = [
    ('舆情提及量', '基线期', 284, '35.5条/日', '五来源合计284条÷8天'),
    ('舆情提及量', '爆发期', 1567, '223.9条/日', '五来源合计1567条÷7天'),
    ('舆情提及量', '恢复期', 618, '77.2条/日', '五来源合计618条÷8天'),
    ('负面数', '基线期', 25, '8.8%', '25÷284'),
    ('负面数', '爆发期', 843, '53.8%', '843÷1567'),
    ('负面数', '恢复期', 138, '22.3%', '138÷618'),
    ('渗漏工单', '基线期', 45, '5.6单/日', '45单÷8天'),
    ('渗漏工单', '爆发期', 94, '13.4单/日', '94单÷7天'),
    ('渗漏工单', '恢复期', 101, '12.6单/日', '101单÷8天'),
    ('NB-DB02评论', '基线期', 31, 'avg4.35/low6.5%', '31条评论'),
    ('NB-DB02评论', '爆发期', 51, 'avg3.51/low29.4%', '51条评论'),
    ('NB-DB02评论', '恢复期', 52, 'avg3.19/low42.3%', '52条评论'),
    ('NB-DB02退货', '基线期', '13/115', '11.3%', '退货13÷妥投115'),
    ('NB-DB02退货', '爆发期', '18/92', '19.6%', '退货18÷妥投92'),
    ('NB-DB02退货', '恢复期', '26/108', '24.1%', '退货26÷妥投108'),
]
for r in DETAILS:
    ws3.append(list(r))
for row in ws3.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
for j, w in enumerate([14, 10, 14, 16, 40], 1):
    ws3.column_dimensions[chr(64 + j)].width = w

wb.save(f'{OUT}/危机处置效果跟踪报告.xlsx')
print('deliverable saved, verdict:', D.verdict)
