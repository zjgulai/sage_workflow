#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 deliverable：发布执行单.xlsx（判定由 b_engine 从附件机械得出）"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import b_engine
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from collections import Counter

BASE = '/Users/pray/project/xpert/answers/7705057115232587558'
OUT = f'{BASE}/deliverables'
os.makedirs(OUT, exist_ok=True)

R = b_engine.RESULTS
HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')
DISP_FILL = {'可直接发布': PatternFill('solid', fgColor='C6E0B4'),
             '补件后发布': PatternFill('solid', fgColor='FFE699'),
             '延期': PatternFill('solid', fgColor='BDD7EE'),
             '转人工': PatternFill('solid', fgColor='F8CBAD'),
             '取消': PatternFill('solid', fgColor='D9D9D9')}
RULE_NAME = {'P-01': '内容审核状态', 'P-02': '素材状态', 'P-03': '商品链接状态',
             'P-04': '可售库存', 'P-05': '披露标记', 'P-06': '达人授权',
             'P-07': '价格一致性', 'P-08': '渠道排期上限', 'P-09': '主题窗口匹配',
             'P-10': 'A+更新频次', 'P-11': '邮件频次', 'P-12': '直播报备时效',
             'P-13': '危机商品管控', 'P-14': '渠道形式匹配', 'P-15': '语言本地化',
             'P-16': '达人账号归属'}

def rule_of(reason):
    m = reason.split('：')[0].split('（')[0]
    return m.split('P-')[1][:3] if 'P-' in m else m

wb = Workbook()
# ---- Sheet1 发布执行总览 ----
ws = wb.active; ws.title = '发布执行总览'
ws.append(['棉朵BloomBaby · 双11内容发布执行单（基准日2025-11-01，规则PUB-STD-01）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['处置顺序：取消→转人工→补件→顺延→可发布（命中即定）；顺延/补件须给出具体执行时间或动作。'])
ws.append([])
hdr = ['任务编号', '内容类型', '投放渠道', 'SKU', '商品名', '任务标题', '计划发布时间',
       '负责人', '命中规则', '违规/待办说明', '处置分类', '建议执行时间/动作']
ws.append(hdr)
for c in ws[4]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for tid in sorted(R):
    r = R[tid]; t = r['task']
    if r['disp'] == '可直接发布':
        action = '按计划时间发布'
    elif r['disp'] == '补件后发布':
        action = '补齐后按计划时间发布（补件完成前不得排期）'
    elif r['disp'] == '延期':
        action = r['reason']
    elif r['disp'] == '转人工':
        action = '提交对应负责人核价/法务/渠道确认后再定'
    else:
        action = '关闭任务，重新制作后走新任务流程'
    rules_hit = '；'.join(sorted(set(x.split('：')[0].split('→')[0].split('（')[0]
                                     for grp in (r['cancel'], r['manual'], r['fix'], r['delay'])
                                     for x in grp)))
    ws.append([tid, t['内容类型'], t['投放渠道'], t['SKU'], t['商品名'], t['任务标题'],
               t['计划发布时间'], t['负责人'], rules_hit or '—', r['reason'],
               r['disp'], action])
for row in ws.iter_rows(min_row=5):
    for c in row:
        c.alignment = WRAP
        if c.column == 11 and c.value in DISP_FILL:
            c.fill = DISP_FILL[c.value]
for j, w in enumerate([9, 11, 16, 8, 14, 20, 16, 14, 20, 60, 11, 46], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ---- Sheet2 处置规则命中明细 ----
ws2 = wb.create_sheet('处置规则命中明细')
ws2.append(['任务编号', '命中规则', '规则名称', '违规/待办描述', '处置分类'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for tid in sorted(R):
    r = R[tid]
    allhits = r['cancel'] + r['manual'] + r['fix'] + r['delay']
    if not allhits:
        ws2.append([tid, '—', '全部通过', '未命中任何规则', '可直接发布'])
        continue
    for h in allhits:
        code = h.split('P-')[1][:3] if 'P-' in h else '—'
        ws2.append([tid, 'P-' + code if code != '—' else '—', RULE_NAME.get('P-' + code, ''),
                    h, r['disp']])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
        if c.column == 5 and c.value in DISP_FILL:
            c.fill = DISP_FILL[c.value]
for j, w in enumerate([9, 9, 16, 75, 11], 1):
    ws2.column_dimensions[chr(64 + j)].width = w

# ---- Sheet3 处置统计 ----
ws3 = wb.create_sheet('处置统计')
ws3.append(['统计维度', '项目', '数量', '口径说明'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
disp_cnt = Counter(r['disp'] for r in R.values())
rule_cnt = Counter()
for r in R.values():
    for grp in (r['cancel'], r['manual'], r['fix'], r['delay']):
        for h in grp:
            if 'P-' in h:
                rule_cnt['P-' + h.split('P-')[1][:3]] += 1
stats = [
    ('总量', '发布任务总数', len(R), '附件01任务单全量30条'),
    ('处置分布', '可直接发布', disp_cnt.get('可直接发布', 0), '全部规则通过'),
    ('处置分布', '补件后发布', disp_cnt.get('补件后发布', 0), '素材/审核/链接/库存/披露/报备/语言待补'),
    ('处置分布', '延期', disp_cnt.get('延期', 0), '排期/窗口/频次冲突顺延'),
    ('处置分布', '转人工', disp_cnt.get('转人工', 0), '价格/危机/形式/归属须人工核查'),
    ('处置分布', '取消', disp_cnt.get('取消', 0), '审核驳回/链接下架/授权过期解约'),
]
for code in sorted(rule_cnt):
    stats.append(('规则命中', RULE_NAME.get(code, code), rule_cnt[code], '命中该规则的任务数'))
ch_cnt = Counter(r['task']['投放渠道'] for r in R.values())
for ch in sorted(ch_cnt):
    stats.append(('渠道分布', ch, ch_cnt[ch], '任务数'))
for r in stats:
    ws3.append(list(r))
for j, w in enumerate([12, 24, 10, 55], 1):
    ws3.column_dimensions[chr(64 + j)].width = w

wb.save(f'{OUT}/发布执行单.xlsx')
print('deliverable saved', dict(disp_cnt))
