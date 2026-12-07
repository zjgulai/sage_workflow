#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705056517682335498 跟踪危机处置效果
附件01 危机事件与处置记录（时间线）
附件02 舆情监测日报（115行=23天×5来源）
附件03 渗漏相关客服工单（10-10~11-01）
附件04 重点SKU评论明细（NB-DB02+对照组）
附件05 退货申请明细+妥投订单日统计
附件06 危机跟踪评估口径（期间定义/指标口径/恢复标准/异常处理）
"""
import os, sys, pickle, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W45
import wave48_common as W48
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from collections import defaultdict

TID = '7705056517682335498'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)

u45 = pickle.load(open('/Users/pray/project/xpert/tmp/wave45_universe.pkl', 'rb'))
u48 = pickle.load(open('/Users/pray/project/xpert/tmp/wave48_universe.pkl', 'rb'))

HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')

def widths(ws, ws_widths):
    for j, w in enumerate(ws_widths, 1):
        ws.column_dimensions[chr(64 + j)].width = w

W0, W1 = dt.date(2025, 10, 10), dt.date(2025, 11, 1)
CTRL = ['NB-DB01', 'NB-Pull', 'FW-80']
FOCUS = ['NB-DB02'] + CTRL
LEAK_KW = ['渗漏', '漏尿', '闷湿', '红屁屁', '起疹', '勒痕']

# ============ 附件01 处置记录 ============
wb = Workbook()
ws = wb.active; ws.title = '处置时间线'
ws.append(['棉朵BloomBaby · NB-DB02夜用纸尿裤"闷湿渗漏"事件 · 处置记录 · 附件01'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['时间', '节点类型', '动作/事件', '责任方', '影响渠道', '备注'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
timeline = [
    ('2025-10-18', '事件爆发', 'Amazon US/DE/UK、Shopify US、TikTok US评论区集中出现NB-DB02夜间闷湿渗漏负面反馈，单日差评数较前日激增', '客服质检组', '全渠道', '首批差评集中在夜用12小时场景'),
    ('2025-10-19', '响应启动', '客服升级处理渗漏类工单；舆情监控日报机制启动（5来源日粒度）', '客服中心/海外运营', '全渠道', '渗漏类工单进入专项队列'),
    ('2025-10-20', '舆情峰值', 'TikTok评论区单日提及118条达峰值；Reddit/Trustpilot同步发酵', '舆情监测组', 'TikTok/Reddit/Trustpilot', '负面占比升至约54%'),
    ('2025-10-21', '官方声明', 'Amazon各站点与独立站发布事件说明：承认夜间渗漏反馈、说明适用场景与正确使用方式', '品牌公关/法务', 'Amazon/Shopify', '声明强调非质量缺陷批次排查中'),
    ('2025-10-22', '批次排查', '排查10月出库批次，锁定疑似吸收芯压缩批次；部分库存下架待检', '供应链/质检', 'FBA美西/欧洲仓', '下架SKU=NB-DB02特定批次'),
    ('2025-10-23', '补偿方案', '上线退款/换货补偿通道：渗漏类工单优先赔付，TikTok评论区置顶补偿说明', '客服中心', '全渠道', '补偿工单量当日激增'),
    ('2025-10-24', '内容整改', '下架/整改达人合作内容中渗漏相关负面素材；暂停NB-DB02付费推广', '内容运营/达人运营', 'TikTok Shop', '恢复期复投待评估'),
    ('2025-10-25', 'FAQ上线', '独立站FAQ与Amazon A+页更新夜用正确使用指引；客服话术统一口径', '内容运营/客服', 'Shopify/Amazon', '引导"夜用量表+侧睡姿势"场景说明'),
    ('2025-10-26', '对照观察', '对照组SKU（NB-DB01/NB-Pull/FW-80）内容加投，监测是否扩散至同类目', '内容运营', 'TikTok Shop', '对照组声量保持平稳'),
    ('2025-10-27', '机制固化', '建立危机舆情日报例会（每日10:00）：提及量/负面占比/工单量三指标跟踪', '海外运营', '全渠道', '日报数据源=附件02~05'),
    ('2025-10-28', '改进提案', '向研发提交吸收芯升级与夜间锁水结构改进提案（关联CM-50同族工艺）', '产品部/供应链', '—', '改进周期预计6-8周'),
    ('2025-11-01', '阶段跟踪', '本周跟踪报告：声量明显回落但负面占比与工单量仍高于基线，评估是否达恢复标准', '危机管理组', '全渠道', '本任务即本次跟踪'),
]
for r in timeline:
    ws.append(list(r))
for row in ws.iter_rows(min_row=4):
    for c in row:
        c.alignment = WRAP
widths(ws, [12, 12, 70, 18, 22, 40])
ws.append([])
ws.append(['说明', '本表为事件与处置动作记录（事实层）；处置效果判定须以附件02~05监测数据按附件06口径复算，不得以本表动作推断效果。'])
wb.save(f'{OUT}/附件01_危机事件与处置记录.xlsx')
print('附件01 timeline:', len(timeline))

# ============ 附件02 舆情日报 ============
wb = Workbook()
ws = wb.active; ws.title = '舆情监测日报'
ws.append(['棉朵BloomBaby · NB-DB02事件舆情监测日报（5来源×23天）· 附件02'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['日期', '监测来源', '提及量', '负面', '中性', '正面'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT
for r in u48['crisis_daily']:
    ws.append([r['date'], r['source'], r['mentions'], r['neg'], r['neu'], r['pos']])
for row in ws.iter_rows(min_row=4):
    for c in row:
        c.alignment = WRAP
widths(ws, [12, 16, 9, 8, 8, 8])
ws.append([])
ws.append(['说明', '监测口径：关键词="NB-DB02/夜用纸尿裤/渗漏/闷湿"及品牌词在5个公开渠道的每日提及量；负面/中性/正面按情感分类，三者之和=提及量。'])
wb.save(f'{OUT}/附件02_舆情监测日报.xlsx')
print('附件02 rows:', len(u48['crisis_daily']))

# ============ 附件03 渗漏工单 ============
wb = Workbook()
ws = wb.active; ws.title = '渗漏相关工单'
ws.append(['棉朵BloomBaby · 渗漏相关客服工单（2025-10-10~11-01）· 附件03'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
cols = ['工单号', '渠道', '创建时间', '首次响应时间', '解决时间', '问题分类_标签', '问题描述',
        'SKU', '商品品类', '优先级', '状态', '来源', '是否测试单', '是否垃圾邮件',
        '渠道上报FRT', '渠道上报单位', '备注', '创建日期UTC']
ws.append(cols)
for c in ws[2]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
tk_rows = []
for t in u45['tickets']:
    d = t['创建时间_utc'].date()
    if not (W0 <= d <= W1):
        continue
    if t['是否测试单'] == '是' or t['是否垃圾邮件'] == '是':
        continue
    leak = (t['_std_l2'] == '渗漏漏尿' or t['SKU'] == 'NB-DB02'
            or any(k in (t['问题描述'] or '') for k in LEAK_KW))
    if not leak:
        continue
    row = W45.ticket_export_row(t)
    row['创建日期UTC'] = d.isoformat()
    tk_rows.append(row)
for r in tk_rows:
    ws.append([r.get(c, '') for c in cols])
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = WRAP
widths(ws, [11, 13, 17, 17, 17, 14, 44, 9, 10, 8, 9, 10, 10, 11, 11, 10, 16, 12])
ws.append([])
ws.append(['说明', '筛选口径：创建日期UTC∈2025-10-10~11-01，且（问题分类_标签="渗漏漏尿" 或 SKU=NB-DB02 或 问题描述含渗漏关键词），排除测试单与垃圾邮件。'])
wb.save(f'{OUT}/附件03_渗漏相关客服工单.xlsx')
print('附件03 tickets:', len(tk_rows))

# ============ 附件04 评论明细 ============
wb = Workbook()
ws = wb.active; ws.title = '重点SKU评论'
ws.append(['棉朵BloomBaby · 重点SKU评论明细（NB-DB02+对照组，2025-10-10~11-01）· 附件04'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
rcols = ['评论ID', 'SKU', '商品名称', '品类', '渠道', '国家', '星级', '标题', '正文',
         '有用数', '日期', '已验证购买', '关联订单号']
ws.append(rcols)
for c in ws[2]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
rv_rows = []
for r in u45['reviews']:
    if r['SKU'] not in FOCUS:
        continue
    if not (W0 <= dt.date.fromisoformat(r['日期']) <= W1):
        continue
    rv_rows.append(r)
for r in rv_rows:
    ws.append([r.get(c, '') for c in rcols])
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = WRAP
widths(ws, [11, 9, 18, 9, 13, 9, 6, 26, 50, 8, 11, 11, 14])
ws.append([])
ws.append(['说明', '对照组=NB-DB01（同品牌日用纸尿裤）、NB-Pull（同品牌拉拉裤）、FW-80（同品牌湿巾）；用于区分事件影响与大盘波动。'])
wb.save(f'{OUT}/附件04_重点SKU评论明细.xlsx')
print('附件04 reviews:', len(rv_rows))

# ============ 附件05 退货+妥投 ============
wb = Workbook()
ws = wb.active; ws.title = '退货申请明细'
ws.append(['棉朵BloomBaby · 重点SKU退货申请明细（2025-10-10~11-01）· 附件05'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
rt_cols = ['退货单号', '订单号', 'SKU', '品类', '渠道', '国家', '币种', '类型', '原因码',
           '申请日期', '件数', '申请退款金额', '实际退款金额', '状态']
ws.append(rt_cols)
for c in ws[2]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
rt_rows = []
for r in u45['returns']:
    if r['SKU'] not in FOCUS:
        continue
    if not (W0 <= dt.date.fromisoformat(r['申请日期']) <= W1):
        continue
    rt_rows.append(W45.return_export_row(r))
for r in rt_rows:
    ws.append([r.get(c, '') for c in rt_cols])
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = WRAP
widths(ws, [11, 14, 9, 9, 13, 9, 7, 8, 10, 11, 7, 13, 13, 9])

ws2 = wb.create_sheet('妥投订单日统计')
ws2.append(['日期', 'SKU', '妥投订单数'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
daily = defaultdict(int)
for o in u45['orders']:
    if o['SKU'] not in FOCUS or not o['妥投时间']:
        continue
    d = o['妥投时间'].date()
    if W0 <= d <= W1:
        daily[(d.isoformat(), o['SKU'])] += 1
for (d, sku) in sorted(daily):
    ws2.append([d, sku, daily[(d, sku)]])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP
widths(ws2, [12, 9, 12])
ws2.append([])
ws2.append(['说明', '妥投订单数=当日妥投（签收）订单数，按SKU汇总；退货率分母=期间妥投订单数合计。'])
wb.save(f'{OUT}/附件05_退货与妥投订单.xlsx')
print('附件05 returns:', len(rt_rows), 'daily rows:', len(daily))

# ============ 附件06 评估口径 ============
wb = Workbook()
ws = wb.active; ws.title = '期间与指标口径'
ws.append(['棉朵BloomBaby · 危机跟踪评估口径 · 附件06'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['编号', '口径说明'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT
cal = [
    ('T-001', '期间定义（自然日，含端点）：基线期=2025-10-10~10-17（8天）；爆发期=2025-10-18~10-24（7天，事件起点10-18）；恢复期=2025-10-25~11-01（8天）。'),
    ('T-002', 'M-01舆情提及量：附件02五来源提及量合计；期间指标=期间日均提及量（期间合计÷期间天数）。'),
    ('T-003', 'M-02负面占比：期间负面数合计÷期间提及量合计×100%；分母=期间总提及量。'),
    ('T-004', 'M-03渗漏工单量：附件03按创建日期UTC归入期间，指标=期间日均工单数（期间合计÷期间天数）。'),
    ('T-005', 'M-04评论质量：附件04按SKU×期间汇总星级均分与≤2星占比（≤2星数÷期间评论数×100%）；NB-DB02为事件SKU，对照组=NB-DB01/NB-Pull/FW-80。'),
    ('T-006', 'M-05退货率：期间退货申请数÷期间妥投订单数×100%（分母=附件05妥投订单日统计按SKU汇总）；NB-DB02为主判定SKU，对照组同口径对比。'),
    ('T-007', '恢复标准（5项，全部满足才判定"已恢复"）：K-01提及量回落率=(爆发期日均-恢复期日均)÷爆发期日均≥50%；K-02恢复期负面占比≤基线期负面占比+10个百分点；K-03恢复期渗漏工单日均≤基线期日均×1.5；K-04 NB-DB02恢复期≤2星占比≤基线期+15个百分点；K-05 NB-DB02恢复期退货率≤基线期+8个百分点。'),
    ('T-008', '异常与缺失处理：监测日报缺日按实际有数据天数计日均并在报告注明；工单以创建日期UTC为准（附件03专列）；评论"日期"为评论发布日；退货以申请日期为准；妥投以妥投时间为准。'),
    ('T-009', '对照组用途：NB-DB02指标异常时须与对照组同期对比，区分事件特异性影响与大盘/季节性波动；对照组同向波动不计入事件效果判定。'),
    ('T-010', '结论分级：5项恢复标准全达标→"已恢复可正常投放"；部分达标→"部分生效，延长监测"；均未达标→"处置无效，升级重检"。'),
]
for r in cal:
    ws.append(list(r))
for j, w in enumerate([10, 115], 1):
    ws.column_dimensions[chr(64 + j)].width = w
wb.save(f'{OUT}/附件06_危机跟踪评估口径.xlsx')
print('附件06 saved')
print('done')
