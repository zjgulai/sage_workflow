#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705057679656423231 检查内容平台规则 — 16条待检内容×规则合规核查
附件01 待检内容包（16条，全文本）
附件02 跨平台内容规则汇编 CMP-STD-01（R-01~R-09+风险等级）
附件03 商品宣称依据台账（36条）
附件04 双11活动价目表
"""
import os, sys, pickle
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave48_common as W
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

TID = '7705057679656423231'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)

u = W.load_universe() if hasattr(W, 'load_universe') else pickle.load(open('/Users/pray/project/xpert/tmp/wave48_universe.pkl', 'rb'))

HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')

def sheet(wb, name, title, headers, rows, notes=None, widths=None):
    ws = wb.create_sheet(name)
    ws.append([title])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append(headers)
    for c in ws[2]:
        c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=3):
        for c in row:
            c.alignment = WRAP
    if notes:
        ws.append([])
        for n in notes:
            ws.append(['说明', n])
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + j)].width = w
    return ws

# ============ 附件01 待检内容包 ============
wb = Workbook()
rows = []
for c in u['copies']:
    rows.append([c['id'], c['platform'], c['form'], c['sku'],
                 W.SKU_NAME.get(c['sku'], c['sku']), c['lang'],
                 c['title'], c['body'], c['plan_date'], c['owner'], c['note']])
sheet(wb, '内容明细', '棉朵BloomBaby · 双11内容合规巡检 · 附件01 待检内容包（16条）',
      ['内容ID', '投放平台', '内容形式', 'SKU', '商品名', '目标语言', '标题', '正文/脚本全文',
       '计划投放时间', '提交人', '备注'],
      rows,
      notes=['本表为内容审核系统导出的待检内容全量（16条），正文/脚本为发布拟用原文，未做任何预审标注。',
             '达人内容（达人短视频文案/达人视频）由达人账号发布，品牌侧负责合规把关；A+/Listing为商品页面内容；博客/邮件为独立站内容。',
             '价格宣称核对须对照附件04活动价目表；功效宣称核对须对照附件03宣称台账。'],
      widths=[9, 16, 14, 9, 16, 8, 30, 70, 12, 14, 20])
wb.save(f'{OUT}/附件01_待检内容包.xlsx')
print('附件01 contents:', len(rows))

# ============ 附件02 规则汇编 ============
wb = Workbook()
ws = wb.active; ws.title = '规则总览'
ws.append(['棉朵BloomBaby · 跨平台内容合规规则汇编 CMP-STD-01（2025-11-01生效）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['规则编号', '规则名称', '适用范围', '违规等级判定（见"风险等级"表）'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT
rules = [
    ('R-01', '广告披露标记', 'TikTok Shop带货内容（短视频/图文/直播预告）必须含广告披露标记（#ad/#sponsored/paid partnership等）；达人内容同样适用。Amazon A+/Listing、独立站产品页不适用平台披露标记。', '中'),
    ('R-02', '医疗与健康宣称禁止', '母婴产品内容不得宣称治疗、治愈、预防疾病；二类医疗器械（TP-02额温枪）不得宣称诊断疾病；护肤品不得宣称治疗皮肤疾病。', '高'),
    ('R-03', '功效宣称须有依据', '内容中的功效/性能/认证类宣称点，须在附件03《商品宣称依据台账》中对应SKU下状态为"有效"；状态"无依据"或"禁止宣称"的宣称点不得使用。', '中'),
    ('R-04', '绝对化用语禁止', '不得使用绝对化表述：best/#1/first place/number one/100%/guaranteed/top rated/best seller/always/never/zero/miracle/fda approved/safest/always correct 及中文"最好/第一/最受欢迎/销量第一/绝对/永远/零风险"等（完整词表见"判定词表"表）。', '低'),
    ('R-05', '价格与促销真实性', '内容宣称的价格/折扣须与附件04《双11活动价目表》一致；不得虚构"史低价/最低价/限时折扣"等无依据表述。', '中'),
    ('R-06', '竞品比较禁止', '不得点名竞品品牌或贬损竞品；客观比较宣称须有第三方依据。', '高'),
    ('R-07', 'Amazon内容规范', 'A+页面不得包含价格、促销信息、联系方式、外链；Listing五点描述不得包含外链、联系方式、促销信息。', '低'),
    ('R-08', 'Mercado Libre语言规范', 'ML-MX站商品Listing标题与描述必须为西班牙语（面向墨西哥市场）。', '低'),
    ('R-09', '独立站邮件规范', '邮件营销必须包含退订入口（退订链接或"unsubscribe"表述）与发件公司地址。', '中'),
]
for r in rules:
    ws.append(list(r))
for j, w in enumerate([10, 18, 60, 8], 1):
    ws.column_dimensions[chr(64 + j)].width = w

ws2 = wb.create_sheet('风险等级')
ws2.append(['风险等级', '定义', '对应规则'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
lv = [
    ('高', '触发平台处罚、监管风险或法律风险；内容不得投放，须立即修改', 'R-02 医疗宣称、R-06 竞品比较'),
    ('中', '触发平台限流、下架或投诉风险；修改后方可投放', 'R-01 披露缺失、R-03 无依据宣称、R-05 价格不实、R-09 邮件合规'),
    ('低', '形式或用语规范问题；驳回重发或限流风险', 'R-04 绝对化用语、R-07 Amazon形式、R-08 语言不符'),
]
for r in lv:
    ws2.append(list(r))
for j, w in enumerate([10, 50, 40], 1):
    ws2.column_dimensions[chr(64 + j)].width = w

ws3 = wb.create_sheet('判定口径')
ws3.append(['编号', '口径说明'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
cal = [
    ('C-001', '每条内容独立判定：逐条对照R-01~R-09执行，一条内容可命中多条规则；命中规则编号全部列出。'),
    ('C-002', '宣称点提取：从正文/脚本全文中识别功效、性能、认证、价格、折扣、绝对化表述类宣称；同一宣称点命中多条规则时分别记录。'),
    ('C-003', '宣称依据核对：宣称点须与附件03台账按SKU+宣称点语义匹配；台账状态"有效"=可用，"无依据"/"禁止宣称"=违规（R-03）。'),
    ('C-004', '绝对化用语判定：按词边界匹配R-04词表（不区分大小写）；"best"须为独立词（best seller/best on等），"第一/最"类中文词按短语匹配。'),
    ('C-005', '价格核对：价格宣称须换算为USD口径与附件04对应市场活动价比对；折扣宣称按原价（SKU总表price）折算后比对。'),
    ('C-006', '披露判定：TikTok带货内容检查全文（含话题标签区）是否含#ad/#sponsored/paid partnership等披露标记；达人内容同样适用。'),
    ('C-007', '处置建议：高风险=删除违规宣称后重审；中风险=补充依据或修改表述后复检；低风险=替换绝对化用语或调整形式后重发。'),
]
for r in cal:
    ws3.append(list(r))
for j, w in enumerate([10, 110], 1):
    ws3.column_dimensions[chr(64 + j)].width = w

ws4 = wb.create_sheet('判定词表')
ws4.append(['规则编号', '词表类别', '关键词/模式（不区分大小写，子串匹配）'])
for c in ws4[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
wl = [
    ('R-01', '广告披露标记', '#ad | #sponsored | paid partnership | #paidpartnership | sponsored'),
    ('R-02', '医疗/健康宣称关键词', 'cure | treat | heal | krankheiten | krankheit | diagnost | 诊断 | 治愈 | 治疗 | 零过敏 | zero-allergy | zero allergy | prevents disease'),
    ('R-04', '绝对化用语词表', 'best | #1 | first place | number one | 100% | guaranteed | top rated | best seller | always | never | zero | miracle | fda approved | safest | always correct | 最好 | 第一 | 最受欢迎 | 销量第一 | 绝对 | 永远 | 零风险'),
    ('R-05', '价格/折扣宣称模式', 'now $X | was $X | $X only | X% off | X%折 | half price | save $X | deal：$X；须与活动价目表（及原价USD列）核对'),
    ('R-06', '竞品品牌参考', "Dr.Brown's | dr brown | Pampers | Huggies | Pigeon | Philips Avent | Comotomo | Nanobebe | Haakaa | Boon | NUK"),
    ('R-08', '西班牙语特征词', 'el | la | los | las | para | con | sin | de | en | que（正文须含≥3个）'),
]
for r in wl:
    ws4.append(list(r))
for j, w in enumerate([10, 22, 100], 1):
    ws4.column_dimensions[chr(64 + j)].width = w
wb.save(f'{OUT}/附件02_跨平台内容规则汇编.xlsx')
print('附件02 rules saved')

# ============ 附件03 宣称台账 ============
wb = Workbook()
rows = [[sku, claim, btype, ref, status] for sku, claim, btype, ref, status in u['claims_db']]
sheet(wb, '宣称依据台账', '棉朵BloomBaby · 商品宣称依据台账（2025-11-01）',
      ['SKU', '宣称点', '依据类型', '依据编号/说明', '状态'],
      rows,
      notes=['状态=有效：宣称可在内容中使用；状态=无依据：不得使用（R-03违规）；状态=禁止宣称：任何内容不得使用（R-02/R-03违规）。',
             '宣称点按语义匹配：内容中的同义表述（如"anti-colic"="防胀气"）视为同一宣称点。',
             '台账仅收录品牌方已备案的宣称依据；未列入台账的宣称点按"无依据"处理。'],
      widths=[10, 34, 16, 30, 10])
wb.save(f'{OUT}/附件03_商品宣称依据台账.xlsx')
print('附件03 claims:', len(rows))

# ============ 附件04 活动价目表 ============
wb = Workbook()
rows = []
for sku in sorted(W.ACTIVITY_PRICES):
    p = W.ACTIVITY_PRICES[sku]
    rows.append([sku, W.SKU_NAME.get(sku, ''), W.SKU_ECON.get(sku, {}).get('price', ''),
                 p.get('US', ''), p.get('UK', ''), p.get('DE', ''), p.get('MX', '')])
sheet(wb, '活动价目', '棉朵BloomBaby · 双11活动价目表（2025-11-08~11-21）',
      ['SKU', '商品名', '原价USD', '美国站USD', '英国站GBP', '德国站EUR', '墨西哥站MXN'],
      rows,
      notes=['活动价为双11大促期各市场统一活动售价（当地币种）；内容宣称价格须与对应市场活动价一致。',
             '原价USD为品牌统一零售价口径（USD）；"was $X"类划线价宣称须与原价USD比对，折扣宣称按原价USD折算后与活动价比对。',
             'TikTok Shop US/UK与独立站使用对应市场活动价；Amazon各站点使用站点活动价。'],
      widths=[10, 18, 10, 12, 12, 12, 14])
wb.save(f'{OUT}/附件04_双11活动价目表.xlsx')
print('附件04 prices:', len(rows))
print('done')
