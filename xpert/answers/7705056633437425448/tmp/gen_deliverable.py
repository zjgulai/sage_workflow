#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 deliverable：脚本结构审校报告.xlsx（判定由 a_engine 从附件机械得出）"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import a_engine
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from collections import Counter

BASE = '/Users/pray/project/xpert/answers/7705056633437425448'
OUT = f'{BASE}/deliverables'
os.makedirs(OUT, exist_ok=True)

R = a_engine.RESULTS
HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')
DISP_FILL = {'通过': PatternFill('solid', fgColor='C6E0B4'),
             '修改后通过': PatternFill('solid', fgColor='FFE699'),
             '退回': PatternFill('solid', fgColor='F8CBAD')}

FIX = {
    'E-01': '调整分镜时长使总时长落入15~60s；注意联动后续镜号起始时间',
    'E-02': '第1分镜（前3s）改写为钩子句式，口播或字幕命中钩子词表',
    'E-03': '新增或改写分镜画面描述，使至少1个分镜命中该SKU商品关键词',
    'E-04': '在最后2个分镜的口播或字幕中加入CTA词（cart/link below/tap等）',
    'E-05': '删减口播词数或延长对应分镜时长，使语速≤阈值（中文4.5字/s、英文3.0词/s）',
    'E-06': '第1分镜字幕/口播前置披露标记（#ad/#sponsored等）',
    'E-07': '删除或替换禁用词（best/100%/guaranteed/clinically proven/治疗等）',
    'E-08': '将首个产品镜头提前至15s以内，或在前15s内插入产品画面',
    'E-09': '为口播非空但字幕为空的分镜补齐字幕文案',
    'E-10': '按目标市场重录口播：TT-US/TT-UK须英文，ML-MX须西班牙语，AMZ-DE须德语',
}
E_NAME = {'E-01': '成片总时长越界', 'E-02': '缺钩子', 'E-03': '缺产品镜头',
          'E-04': 'CTA缺失/位置不当', 'E-05': '语速超标', 'E-06': '缺广告披露',
          'E-07': '禁用词', 'E-08': '产品露出过晚', 'E-09': '缺字幕', 'E-10': '语言不匹配'}

wb = Workbook()
# ---- Sheet1 审校明细 ----
ws = wb.active; ws.title = '审校明细'
ws.append(['棉朵BloomBaby · 短视频脚本结构审校报告（基准日2025-11-01，规范CS-STD-01）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['判定口径：S-01~S-10规则机械执行；缺陷数0→通过，1~2且无E-10→修改后通过，≥3或含E-10→退回。'])
ws.append([])
hdr = ['脚本编号', '投放渠道', '内容类型', '达人/账号', 'SKU', '商品名', '计划发布日期',
       '总时长(秒)', '分镜数', '口播字符数', '口播词数', '语速', '脚本语言',
       '钩子镜', '痛点镜', '演示镜', '卖点镜', 'CTA镜',
       '缺陷码', '缺陷数', '处置建议']
ws.append(hdr)
for c in ws[4]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for sid in sorted(R):
    r = R[sid]; m = r['meta']; b = r['beats']
    unit = '字/s' if r['lang'] == 'zh' else '词/s'
    ws.append([sid, m['投放渠道'], m['内容类型'], m['达人/账号'], m['SKU'], m['商品名'],
               m['计划发布日期'], r['dur'], len(a_engine.scripts[sid]), r['chars'], r['words'],
               f"{r['rate']:.2f}{unit}", r['lang'],
               b[0], b[1], b[2], b[3], b[4],
               '、'.join(r['defects']) if r['defects'] else '—',
               len(r['defects']), r['disp']])
for row in ws.iter_rows(min_row=5):
    for c in row:
        c.alignment = WRAP
        if c.column == 21 and c.value in DISP_FILL:
            c.fill = DISP_FILL[c.value]
for j, w in enumerate([9, 13, 9, 16, 8, 14, 11, 9, 7, 10, 9, 9, 9, 8, 8, 8, 8, 8, 16, 7, 12], 1):
    ws.column_dimensions[chr(64 + j)].width = w if j <= 26 else 12
# 修正超Z列宽
for j in range(20, 22):
    ws.column_dimensions[chr(64 + j)].width = 14

# ---- Sheet2 缺陷明细 ----
ws2 = wb.create_sheet('缺陷明细')
ws2.append(['脚本编号', '缺陷码', '缺陷名称', '违规说明', '修改建议'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for sid in sorted(R):
    for code, desc in R[sid]['defects'].items():
        ws2.append([sid, code, E_NAME[code], desc, FIX[code]])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
for j, w in enumerate([9, 9, 18, 55, 60], 1):
    ws2.column_dimensions[chr(64 + j)].width = w

# ---- Sheet3 缺陷统计 ----
ws3 = wb.create_sheet('缺陷统计')
ws3.append(['统计维度', '项目', '数量', '口径说明'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
code_cnt = Counter(c for r in R.values() for c in r['defects'])
disp_cnt = Counter(r['disp'] for r in R.values())
ch_cnt = Counter(r['meta']['渠道代码'] for r in R.values())
ch_bad = Counter(r['meta']['渠道代码'] for r in R.values() if r['defects'])
stats = [
    ('总量', '脚本总数', len(R), '附件01脚本清单全量24条'),
    ('总量', '缺陷实例总数', sum(len(r['defects']) for r in R.values()), '同一脚本多缺陷分别计数'),
    ('处置分布', '通过', disp_cnt.get('通过', 0), '缺陷数=0'),
    ('处置分布', '修改后通过', disp_cnt.get('修改后通过', 0), '缺陷数1~2且无E-10'),
    ('处置分布', '退回', disp_cnt.get('退回', 0), '缺陷数≥3或含E-10'),
    ('渠道分布', 'TT-US脚本数', ch_cnt.get('TT-US', 0), 'TikTok Shop US'),
    ('渠道分布', 'TT-UK脚本数', ch_cnt.get('TT-UK', 0), 'TikTok Shop UK'),
    ('渠道分布', 'TT-US有缺陷脚本数', ch_bad.get('TT-US', 0), '命中≥1条规则'),
    ('渠道分布', 'TT-UK有缺陷脚本数', ch_bad.get('TT-UK', 0), '命中≥1条规则'),
]
for code in sorted(code_cnt):
    stats.append(('规则分布', f'{code} {E_NAME[code]}', code_cnt[code], '命中该规则的脚本数'))
for code in ['E-01','E-02','E-03','E-04','E-05','E-06','E-07','E-08','E-09','E-10']:
    if code not in code_cnt:
        stats.append(('规则分布', f'{code} {E_NAME[code]}', 0, '命中该规则的脚本数'))
for r in stats:
    ws3.append(list(r))
for j, w in enumerate([12, 26, 10, 50], 1):
    ws3.column_dimensions[chr(64 + j)].width = w

wb.save(f'{OUT}/脚本结构审校报告.xlsx')
print('deliverable saved')
print('disp:', dict(disp_cnt), 'defects:', sum(len(r['defects']) for r in R.values()))
