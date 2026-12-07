#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705057115232587558 发布商业内容
附件01 内容发布任务单（30条全字段）
附件02 渠道发布规则PUB-STD-01（P-01~P-16+判定口径+处置顺序+词表）
附件03 渠道排期占用与频次台账（occ/aplus/mail）
附件04 商品库存与链接状态
附件05 双11活动价目表
"""
import os, sys, pickle
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave48_common as W
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from collections import defaultdict

TID = '7705057115232587558'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)
u = pickle.load(open('/Users/pray/project/xpert/tmp/wave48_universe.pkl', 'rb'))

HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')

def widths(ws, ws_widths):
    for j, w in enumerate(ws_widths, 1):
        ws.column_dimensions[chr(64 + j)].width = w

# ============ 附件01 任务单 ============
wb = Workbook()
ws = wb.active; ws.title = '发布任务单'
ws.append(['棉朵BloomBaby · 双11内容发布任务单（30条）· 附件01'])
ws['A1'].font = Font(bold=True, size=13)
hdr = ['任务编号', '内容类型', '投放渠道', 'SKU', '商品名', '任务标题', '计划发布时间',
       '负责人', '内容审核状态', '素材状态', '商品链接状态', '披露标记', '达人授权状态',
       '价格宣称标记', '主题', '备注']
ws.append(hdr)
for c in ws[2]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for t in u['publish_tasks']:
    ws.append([t['id'], t['type'], t['channel'], t['sku'], W.SKU_NAME.get(t['sku'], t['sku']),
               t['title'], t['plan_time'], t['owner'], t['audit'], t['asset'], t['link'],
               t['disc'], t['talent'], '含价格宣称' if t['price'] else '—',
               t['theme'], t['note']])
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = WRAP
widths(ws, [9, 12, 16, 9, 15, 22, 17, 15, 11, 9, 11, 9, 11, 11, 8, 34])
ws.append([])
ws.append(['说明', '任务单为内容运营系统导出的待发布任务全量；各状态字段为系统当前值，未做预审标注。'])
ws.append(['说明', '价格宣称标记=内容含价格表述（具体宣称见备注）；披露标记仅适用于TikTok Shop带货内容，其余渠道/形式填"不适用"。'])
wb.save(f'{OUT}/附件01_内容发布任务单.xlsx')
print('附件01 tasks:', len(u['publish_tasks']))

# ============ 附件02 规则 ============
wb = Workbook()
ws = wb.active; ws.title = '规则总览'
ws.append(['棉朵BloomBaby · 渠道发布规则 PUB-STD-01（2025-11-01生效）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['规则编号', '规则名称', '判定口径', '违规处置'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
rules = [
    ('P-01', '内容审核状态', '内容审核状态须="已通过"；"审核中"→补件（待审核通过后发布）；"已驳回"→取消（原任务关闭，须重新制作）', '补件/取消'),
    ('P-02', '素材状态', '素材状态须="已上传"（达人类内容"达人已确认"亦可）；"缺失/待剪辑/待确认"→补件', '补件'),
    ('P-03', '商品链接状态', '商品链接状态须="正常"；"审核中"→补件（链接恢复后发布）；"已下架"→取消', '补件/取消'),
    ('P-04', '可售库存', '按附件04渠道备货仓口径，可售库存须>0；=0→补件（待补货，补货后顺延发布）', '补件'),
    ('P-05', '披露标记', 'TikTok Shop带货内容（短视频/图文帖子/达人短视频/直播预告）披露标记须="已标注"；"未标注"→补件；其他渠道/形式不适用', '补件'),
    ('P-06', '达人授权', '达人类内容（达人短视频）达人授权状态须="有效"；"已过期"且备注含"解约"→取消；"已过期"未解约→补件（重新签署授权）', '取消/补件'),
    ('P-07', '价格一致性', '价格宣称标记=含价格宣称的内容，备注中宣称价须与附件05对应市场活动价一致（容差±$0.05）；不一致→转人工核价', '转人工'),
    ('P-08', '渠道排期上限', '双11窗口（2025-11-08~11-21）同渠道同日全部内容≤3条（含附件03现有占用，本任务计1条）；超出→顺延至窗口内最近可用日期（顺延时重新核对占用）', '顺延'),
    ('P-09', '主题窗口匹配', '主题="双11"的内容计划发布时间须在2025-11-08~11-21窗口内；窗口外→顺延至窗口内最近可用时段', '顺延'),
    ('P-10', 'A+更新频次', 'Amazon A+页面更新每SKU每自然周（ISO周）≤1次（含附件03已更新次数）；超出→顺延至下周同一自然日', '顺延'),
    ('P-11', '邮件频次', '邮件营销每站点人群每自然周（ISO周）≤2封（含附件03已发送封数）；超出→顺延至下周同一自然日', '顺延'),
    ('P-12', '直播报备时效', '直播预告须在备注所列直播开始时间前≥24h发布；不足24h→补件（调整预告发布时间至直播前24h之前）', '补件'),
    ('P-13', '危机商品管控', '危机恢复期SKU（附件02"危机SKU名单"）的推广内容须在备注注明"已附危机处置结案证明"；未注明→转人工', '转人工'),
    ('P-14', '渠道形式匹配', '内容形式须为渠道支持形式（见"渠道形式支持表"）；不支持→转人工（改投其他渠道或调整形式）', '转人工'),
    ('P-15', '语言本地化', 'Mercado Libre MX"商品Listing"类任务标题即Listing标题，须为西班牙语（判定词表西语特征词≥3个）；非西语→补件（本地化重发）', '补件'),
    ('P-16', '达人账号归属', '达人类内容须达人账号归属明确（达人本号或官方授权号）；备注含"归属待确认/归属未明确"→转人工', '转人工'),
]
for r in rules:
    ws.append(list(r))
for j, w in enumerate([9, 16, 95, 12], 1):
    ws.column_dimensions[chr(64 + j)].width = w

ws2 = wb.create_sheet('渠道形式支持表')
ws2.append(['投放渠道', '支持内容形式'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
ch_form = [
    ('TikTok Shop US', '短视频、图文帖子、达人短视频、直播预告'),
    ('TikTok Shop UK', '短视频、图文帖子、达人短视频、直播预告'),
    ('Amazon US', 'A+页面更新、Listing优化'),
    ('Amazon DE', 'A+页面更新、Listing优化'),
    ('Amazon UK', 'A+页面更新、Listing优化'),
    ('Shopify US', '博客文章、邮件营销'),
    ('Shopify EU', '博客文章、邮件营销'),
    ('Mercado Libre MX', '商品Listing、Listing优化'),
]
for r in ch_form:
    ws2.append(list(r))
for j, w in enumerate([18, 60], 1):
    ws2.column_dimensions[chr(64 + j)].width = w

ws3 = wb.create_sheet('危机SKU名单')
ws3.append(['SKU', '商品名', '状态', '管控要求'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
ws3.append(['NB-DB02', W.SKU_NAME.get('NB-DB02', ''), '危机恢复期',
            '2025-10-18起夜用纸尿裤"闷湿渗漏"负面舆情事件恢复期；推广内容须附危机处置结案证明后方可发布'])
for j, w in enumerate([9, 16, 12, 80], 1):
    ws3.column_dimensions[chr(64 + j)].width = w

ws4 = wb.create_sheet('判定口径与处置顺序')
ws4.append(['编号', '口径说明'])
for c in ws4[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
cal = [
    ('C-001', '处置判定顺序（命中即定，不再叠加）：①取消类（P-01已驳回/P-03已下架/P-06授权过期且解约）→取消；②转人工类（P-07价格不实/P-13危机证明缺失/P-14形式不支持/P-16账号归属不明）→转人工；③补件类（P-01审核中/P-02素材/P-03链接审核中/P-04库存=0/P-05披露/P-12报备/P-15语言）→补件后发布；④顺延类（P-08排期/P-09窗口/P-10 A+/P-11邮件）→顺延至具体时间；⑤全部通过→可直接发布。'),
    ('C-002', '排期占用核对口径：同渠道同日"全部内容类型"计数；现有占用见附件03，本任务计1条；同批次其他待发任务不计入占用（各任务独立判定）；顺延时从计划日次日向后扫描窗口内最近 occ+1≤3 的日期。'),
    ('C-003', '双11窗口=2025-11-08~11-21（含端点）；窗口外计划日不适用P-08日上限，但主题="双11"仍受P-09约束。'),
    ('C-004', '自然周=ISO周（周一至周日）；A+/邮件频次含附件03已用次数，本任务计1次/1封。'),
    ('C-005', '价格核对：备注中$价格宣称按渠道映射市场（US/UK/DE/MX）与附件05活动价比对，容差±$0.05；渠道含US→美国站USD，UK→英国站GBP按USD参考价目表核对，DE→德国站EUR，MX→墨西哥站MXN。'),
    ('C-006', '库存口径：渠道→备货仓映射（Amazon US/TikTok US→FBA美西fba_us；Amazon DE/UK、TikTok UK、Shopify EU→FBA欧洲fba_eu；ML-MX→墨西哥仓mx；Shopify US→杭州仓hz），可售库存=该仓现有可售数（2025-10-31快照）。'),
    ('C-007', '达人类内容=达人短视频；达人授权"有效"通过，"已过期"按备注是否含"解约"区分取消/补件。'),
    ('C-008', '顺延结果须给出具体日期与理由（如"顺延至2025-11-10：当日占用2条+本条=3≤3"）。'),
]
for r in cal:
    ws4.append(list(r))
for j, w in enumerate([10, 115], 1):
    ws4.column_dimensions[chr(64 + j)].width = w

ws5 = wb.create_sheet('判定词表')
ws5.append(['词表类别', '适用规则', '关键词/说明'])
for c in ws5[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
wl = [
    ('西语特征词', 'P-15', 'el | la | los | las | para | con | sin | de | en | que | del | al | su | sus | por | más | bebé | para（标题须含≥3个）'),
    ('危机证明标注', 'P-13', '已附危机处置结案证明（备注须含此表述方可放行）'),
    ('账号归属异常', 'P-16', '归属待确认 | 归属未明确 | 账号归属待确认'),
    ('达人解约标注', 'P-06', '解约 | 终止合作'),
]
for r in wl:
    ws5.append(list(r))
for j, w in enumerate([18, 10, 100], 1):
    ws5.column_dimensions[chr(64 + j)].width = w
wb.save(f'{OUT}/附件02_渠道发布规则PUB-STD-01.xlsx')
print('附件02 rules saved')

# ============ 附件03 排期占用与频次 ============
wb = Workbook()
ws = wb.active; ws.title = '渠道日排期占用'
ws.append(['棉朵BloomBaby · 渠道日排期占用台账（双11窗口）· 附件03'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['投放渠道', '日期', '现有占用条数'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT
for ch in sorted(u['sched']['occ']):
    for d in sorted(u['sched']['occ'][ch]):
        ws.append([ch, d, u['sched']['occ'][ch][d]])
for row in ws.iter_rows(min_row=4):
    for c in row:
        c.alignment = WRAP
widths(ws, [18, 12, 13])

ws2 = wb.create_sheet('A+更新频次')
ws2.append(['SKU', '自然周(ISO)', '已更新次数'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
for sku in sorted(u['sched']['aplus']):
    for wk in sorted(u['sched']['aplus'][sku]):
        ws2.append([sku, wk, u['sched']['aplus'][sku][wk]])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
widths(ws2, [9, 13, 12])

ws3 = wb.create_sheet('邮件发送频次')
ws3.append(['站点', '自然周(ISO)', '已发送封数'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
for ch in sorted(u['sched']['mail']):
    for wk in sorted(u['sched']['mail'][ch]):
        ws3.append([ch, wk, u['sched']['mail'][ch][wk]])
for row in ws3.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
widths(ws3, [14, 13, 12])
wb.save(f'{OUT}/附件03_渠道排期占用与频次台账.xlsx')
print('附件03 saved')

# ============ 附件04 库存与链接 ============
wb = Workbook()
ws = wb.active; ws.title = '库存与链接'
ws.append(['棉朵BloomBaby · 商品库存与链接状态（2025-10-31快照）· 附件04'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['SKU', '商品名', '投放渠道', '备货仓', '可售库存', '商品链接状态'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT
WH_NAME = {'fba_us': 'FBA美西', 'fba_eu': 'FBA欧洲', 'mx': '墨西哥海外仓', 'hz': '杭州仓'}
seen = set()
for t in u['publish_tasks']:
    key = (t['sku'], t['channel'])
    if key in seen:
        continue
    seen.add(key)
    wh = W.CH_STOCK_MAP[t['channel']]
    stock, link = u['stock_link'][key]
    ws.append([t['sku'], W.SKU_NAME.get(t['sku'], t['sku']), t['channel'],
               WH_NAME[wh], stock, link])
for row in ws.iter_rows(min_row=4):
    for c in row:
        c.alignment = WRAP
widths(ws, [9, 16, 18, 14, 10, 12])
ws.append([])
ws.append(['说明', '渠道→备货仓映射：Amazon US/TikTok Shop US→FBA美西；Amazon DE/UK、TikTok Shop UK、Shopify EU→FBA欧洲；Mercado Libre MX→墨西哥海外仓；Shopify US→杭州仓。'])
wb.save(f'{OUT}/附件04_商品库存与链接状态.xlsx')
print('附件04 stock rows:', len(seen))

# ============ 附件05 价目表 ============
wb = Workbook()
ws = wb.active; ws.title = '活动价目'
ws.append(['棉朵BloomBaby · 双11活动价目表（2025-11-08~11-21）· 附件05'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['SKU', '商品名', '原价USD', '美国站USD', '英国站GBP', '德国站EUR', '墨西哥站MXN'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT
for sku in sorted(W.ACTIVITY_PRICES):
    p = W.ACTIVITY_PRICES[sku]
    ws.append([sku, W.SKU_NAME.get(sku, ''), W.SKU_ECON.get(sku, {}).get('price', ''),
               p.get('US', ''), p.get('UK', ''), p.get('DE', ''), p.get('MX', '')])
for row in ws.iter_rows(min_row=4):
    for c in row:
        c.alignment = WRAP
widths(ws, [10, 18, 10, 12, 12, 12, 14])
ws.append([])
ws.append(['说明', '活动价为双11大促期各市场统一活动售价（当地币种）；价格宣称核对以此为准，容差±$0.05。'])
wb.save(f'{OUT}/附件05_双11活动价目表.xlsx')
print('附件05 saved')
print('done')
