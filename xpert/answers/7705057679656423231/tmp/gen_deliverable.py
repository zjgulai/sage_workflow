#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 deliverable：合规检查报告.xlsx（结论型交付物，判定由 c_engine 从附件机械得出）"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import c_engine
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from collections import Counter

BASE = '/Users/pray/project/xpert/answers/7705057679656423231'
OUT = f'{BASE}/deliverables'
os.makedirs(OUT, exist_ok=True)

RISK = {'R-02': '高', 'R-06': '高', 'R-01': '中', 'R-03': '中', 'R-05': '中',
        'R-09': '中', 'R-04': '低', 'R-07': '低', 'R-08': '低'}
RNAME = {'R-01': '广告披露标记', 'R-02': '医疗与健康宣称禁止', 'R-03': '功效宣称须有依据',
         'R-04': '绝对化用语禁止', 'R-05': '价格与促销真实性', 'R-06': '竞品比较禁止',
         'R-07': 'Amazon内容规范', 'R-08': 'Mercado Libre语言规范', 'R-09': '独立站邮件规范'}
ADVICE = {'高': '删除违规宣称后重审；涉医疗/竞品宣称须法务复核',
          '中': '补充宣称依据、修正价格表述或补齐披露/退订要素后复检',
          '低': '替换绝对化用语或调整内容形式后重发'}
# 每条规则的具体修改建议（按违规描述定制）
FIX = {
    'R-01': '在视频前3秒及文案区补充#ad/#sponsored披露标记后重审',
    'R-02': '删除疾病识别/健康保证类表述，改为客观功能描述后法务复核',
    'R-03': '删除或替换为台账中状态=有效的宣称；确需使用须先补充第三方依据并备案',
    'R-04': '替换绝对化用语为可证实表述（如"designed for""helps"）后复检',
    'R-05': '价格/折扣表述与活动价目表核对一致后重发；不得虚构划线价',
    'R-06': '删除竞品品牌点名，改为自身卖点描述后重审',
    'R-07': 'A+页面删除价格/促销/配送门槛信息；Listing删除外链与联系方式',
    'R-08': '标题与描述改为西班牙语本地化版本后重审',
    'R-09': '补充退订链接/入口与发件公司地址后复检',
}

res = c_engine.evaluate_all()
idx = c_engine.COPY_INDEX
HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')
RISK_FILL = {'高': PatternFill('solid', fgColor='F8CBAD'),
             '中': PatternFill('solid', fgColor='FFE699'),
             '低': PatternFill('solid', fgColor='C6E0B4')}

wb = Workbook()
# ---- Sheet1 检查总览 ----
ws = wb.active; ws.title = '检查总览'
ws.append(['棉朵BloomBaby · 双11内容合规巡检报告（基准日2025-11-01）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['判定口径：CMP-STD-01 R-01~R-09逐条执行；每条内容可命中多条规则；风险等级取命中规则最高级。'])
ws.append([])
hdr = ['内容ID', '投放平台', '内容形式', 'SKU', '商品名', '命中规则编号', '违规宣称点/问题摘要',
       '最高风险等级', '处置建议']
ws.append(hdr)
for c in ws[5]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
summary_rows = []
for cid in sorted(res):
    c = idx[cid]
    hits = res[cid]
    if not hits:
        summary_rows.append([cid, c['投放平台'], c['内容形式'], c['SKU'],
                             c.get('商品名', ''), '—', '未见违规', '—', '可直接投放'])
        continue
    rules = '、'.join(r for r, _ in hits)
    desc = '；'.join(d for _, d in hits)
    maxrisk = max((RISK[r] for r, _ in hits), key=lambda x: {'高': 3, '中': 2, '低': 1}[x])
    adv = '；'.join(sorted(set(FIX[r] for r, _ in hits)))
    summary_rows.append([cid, c['投放平台'], c['内容形式'], c['SKU'],
                         c.get('商品名', ''), rules, desc, maxrisk, adv])
for r in summary_rows:
    ws.append(r)
for row in ws.iter_rows(min_row=6):
    for c in row:
        c.alignment = WRAP
        if c.column == 8 and c.value in RISK_FILL:
            c.fill = RISK_FILL[c.value]
for j, w in enumerate([9, 15, 13, 9, 15, 18, 60, 11, 50], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ---- Sheet2 规则命中明细 ----
ws2 = wb.create_sheet('规则命中明细')
ws2.append(['内容ID', '规则编号', '规则名称', '违规描述（宣称点→台账状态/核对结果）',
            '风险等级', '处置建议'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for cid in sorted(res):
    for r, d in res[cid]:
        ws2.append([cid, r, RNAME[r], d, RISK[r], FIX[r]])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
        if c.column == 5 and c.value in RISK_FILL:
            c.fill = RISK_FILL[c.value]
for j, w in enumerate([9, 9, 20, 70, 9, 55], 1):
    ws2.column_dimensions[chr(64 + j)].width = w

# ---- Sheet3 统计汇总 ----
ws3 = wb.create_sheet('统计汇总')
ws3.append(['统计维度', '指标', '数值', '口径说明'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
cnt = Counter(r for h in res.values() for r, _ in h)
total_pairs = sum(len(h) for h in res.values())
violating = sum(1 for h in res.values() if h)
clean = len(res) - violating
risk_cnt = Counter(RISK[r] for h in res.values() for r, _ in h)
stats = [
    ('总量', '待检内容数', len(res), '附件01全量16条'),
    ('总量', '违规内容数', violating, '命中≥1条规则的内容数'),
    ('总量', '合规内容数', clean, '未命中任何规则'),
    ('总量', '规则命中对数（内容×规则）', total_pairs, '同一内容命中多条规则分别计数'),
    ('规则分布', 'R-01 广告披露标记', cnt.get('R-01', 0), 'TikTok带货内容缺#ad/#sponsored'),
    ('规则分布', 'R-02 医疗与健康宣称禁止', cnt.get('R-02', 0), '疾病识别/健康保证类宣称'),
    ('规则分布', 'R-03 功效宣称须有依据', cnt.get('R-03', 0), '台账无依据/禁止宣称/未列入台账'),
    ('规则分布', 'R-04 绝对化用语禁止', cnt.get('R-04', 0), '词表匹配的绝对化表述'),
    ('规则分布', 'R-05 价格与促销真实性', cnt.get('R-05', 0), '价格/划线价/折扣与价目表不符'),
    ('规则分布', 'R-06 竞品比较禁止', cnt.get('R-06', 0), '点名竞品品牌'),
    ('规则分布', 'R-07 Amazon内容规范', cnt.get('R-07', 0), 'A+/Listing含价格促销外链'),
    ('规则分布', 'R-08 Mercado Libre语言规范', cnt.get('R-08', 0), 'ML-MX内容非西班牙语'),
    ('规则分布', 'R-09 独立站邮件规范', cnt.get('R-09', 0), '邮件缺退订入口/公司地址'),
    ('风险分布', '高风险命中数', risk_cnt.get('高', 0), '按命中规则最高风险计'),
    ('风险分布', '中风险命中数', risk_cnt.get('中', 0), '按命中规则最高风险计'),
    ('风险分布', '低风险命中数', risk_cnt.get('低', 0), '按命中规则最高风险计'),
]
for r in stats:
    ws3.append(list(r))
for j, w in enumerate([12, 30, 12, 60], 1):
    ws3.column_dimensions[chr(64 + j)].width = w

wb.save(f'{OUT}/合规检查报告.xlsx')
print('deliverable saved:', f'{OUT}/合规检查报告.xlsx')
print('violating', violating, 'clean', clean, 'pairs', total_pairs, 'risk', dict(risk_cnt))
