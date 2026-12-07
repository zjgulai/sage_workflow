#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057609493286699 · 交付物《复杂客户问题升级处置表.xlsx》生成。
数据源：tmp/derived.json（规则引擎判定结果）+ attachments/附件01。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook, load_workbook

BASE = '/Users/pray/project/xpert/answers/7705057609493286699'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
ATT = os.path.join(BASE, 'attachments')
os.makedirs(DEL, exist_ok=True)

der = json.load(open(os.path.join(TMP, 'derived.json')))
tickets = der['tickets']
# 补充展示字段（从附件01读回 创建时间/描述/状态/SKU名）
wb0 = load_workbook(os.path.join(ATT, '附件01_客服工单待处理队列.xlsx'), read_only=True)
ws0 = wb0['工单队列']
rows0 = list(ws0.iter_rows(min_row=6, values_only=True))
wb0.close()
extra = {r[0]: dict(created=r[1], ch=r[2], customer=r[3], order=r[4], cat=r[5],
                   desc=r[6], sku_name=r[9], status=r[15]) for r in rows0}

# ============ Sheet1 处置总表 ============
wb = Workbook(); ws = wb.active; ws.title = '处置总表'
headers = ['工单号', '创建时间', '渠道', '客户ID', '订单号', '问题分类', '订单金额(USD)',
           '商品SKU', '命中规则', '升级判定', '升级级别', '路由队列', '优先级',
           '响应时限(min)', '财务复核', '重复投诉标记', 'VIP/情绪标记', '处置建议']
rows = []
for t in tickets:
    e = extra[t['tid']]
    marks = []
    if t['finance_review'] == '是':
        marks.append('财务复核')
    if t['repeat_flag'] == '是':
        marks.append('重复投诉')
    if t['vip_flag'] == '是':
        marks.append('VIP通道')
    if t['emo_up'] == '是':
        marks.append('情绪优先')
    if t['escalate'] == '是':
        advice = {'质检法务联合组': '法务+质检双人复核，暂停自助答复，15min内响应',
                  '质检专家组': '质检专家介入，大件安全问题48h内回访',
                  '支付争议专员组': '按渠道纠纷窗口时限提交证据响应',
                  'VIP专员组': 'VIP专员承接，按级别处理并优先响应',
                  '售后专家组': '售后专家组处理，按优先级时限分配'}.get(t['queue'], '')
    else:
        advice = '一线客服池按SOP自助答复' + ('；退款方案财务复核后执行' if t['finance_review'] == '是' else '')
    rows.append([t['tid'], e['created'], e['ch'], e['customer'], e['order'], e['cat'],
                 t['amt_usd'], t['sku'], t['hit_rules'], t['escalate'], t['level'],
                 t['queue'], t['priority'], t['resp_limit_min'], t['finance_review'],
                 t['repeat_flag'], '、'.join(marks) if marks else '—', advice])
W.style_sheet(ws, headers, rows,
              [15, 13, 12, 14, 19, 10, 11, 9, 22, 9, 9, 14, 8, 12, 9, 11, 16, 40],
              '棉朵BloomBaby · 复杂客户问题升级处置总表（快照2025-11-05 10:00 UTC+8）',
              notes=['判定依据：附件02升级规则ES-01~ES-09；级别L3>L2>L1；'
                     '优先级P0(15min)/P1(30min)/P2(60min)；—=不升级。'],
              freeze=4,
              warn_col=10, warn_rows={i for i, t in enumerate(tickets, 1) if t['escalate'] == '是'})

# ============ Sheet2 统计汇总 ============
ws2 = wb.create_sheet('统计汇总')
esc = [t for t in tickets if t['escalate'] == '是']
W.style_sheet(ws2, ['统计维度', '分组', '数量', '占比(分母=72工单)'], [
    ['升级判定', '需升级', len(esc), f"{len(esc)}/72={len(esc)/72*100:.1f}%"],
    ['升级判定', '不升级', 72 - len(esc), f"{72-len(esc)}/72={(72-len(esc))/72*100:.1f}%"],
    ['升级级别', 'L3·专家组', sum(1 for t in esc if t['level'] == 'L3'),
     f"{sum(1 for t in esc if t['level']=='L3')}/72"],
    ['升级级别', 'L2·高级专员', sum(1 for t in esc if t['level'] == 'L2'),
     f"{sum(1 for t in esc if t['level']=='L2')}/72"],
    ['升级级别', 'L1·一线自处理', sum(1 for t in tickets if t['level'] == 'L1'),
     f"{sum(1 for t in tickets if t['level']=='L1')}/72"],
    ['路由队列', '质检法务联合组', sum(1 for t in tickets if t['queue'] == '质检法务联合组'),
     f"{sum(1 for t in tickets if t['queue']=='质检法务联合组')}/72"],
    ['路由队列', '质检专家组', sum(1 for t in tickets if t['queue'] == '质检专家组'),
     f"{sum(1 for t in tickets if t['queue']=='质检专家组')}/72"],
    ['路由队列', '支付争议专员组', sum(1 for t in tickets if t['queue'] == '支付争议专员组'),
     f"{sum(1 for t in tickets if t['queue']=='支付争议专员组')}/72"],
    ['路由队列', '售后专家组', sum(1 for t in tickets if t['queue'] == '售后专家组'),
     f"{sum(1 for t in tickets if t['queue']=='售后专家组')}/72"],
    ['路由队列', 'VIP专员组', sum(1 for t in tickets if t['queue'] == 'VIP专员组'),
     f"{sum(1 for t in tickets if t['queue']=='VIP专员组')}/72"],
    ['路由队列', '一线客服池', sum(1 for t in tickets if t['queue'] == '一线客服池'),
     f"{sum(1 for t in tickets if t['queue']=='一线客服池')}/72"],
    ['优先级(升级工单)', 'P0·15min', sum(1 for t in esc if t['priority'] == 'P0'),
     f"{sum(1 for t in esc if t['priority']=='P0')}/{len(esc)}升级单"],
    ['优先级(升级工单)', 'P1·30min', sum(1 for t in esc if t['priority'] == 'P1'),
     f"{sum(1 for t in esc if t['priority']=='P1')}/{len(esc)}升级单"],
    ['优先级(升级工单)', 'P2·60min', sum(1 for t in esc if t['priority'] == 'P2'),
     f"{sum(1 for t in esc if t['priority']=='P2')}/{len(esc)}升级单"],
    ['复核/标记', '财务复核(ES-07)', sum(1 for t in tickets if t['finance_review'] == '是'),
     f"{sum(1 for t in tickets if t['finance_review']=='是')}/72"],
    ['复核/标记', '重复投诉(ES-03)', sum(1 for t in tickets if t['repeat_flag'] == '是'),
     f"{sum(1 for t in tickets if t['repeat_flag']=='是')}/72"],
    ['复核/标记', 'VIP通道(ES-09)', sum(1 for t in tickets if t['vip_flag'] == '是'),
     f"{sum(1 for t in tickets if t['vip_flag']=='是')}/72"],
    ['规则命中次数', 'ES-01金额≥$400', der['rule_hit_counts']['ES-01'], '—'],
    ['规则命中次数', 'ES-02大件安全', der['rule_hit_counts']['ES-02'], '—'],
    ['规则命中次数', 'ES-03重复投诉', der['rule_hit_counts']['ES-03'], '—'],
    ['规则命中次数', 'ES-04 SLA<2h', der['rule_hit_counts']['ES-04'], '—'],
    ['规则命中次数', 'ES-05人身伤害/召回', der['rule_hit_counts']['ES-05'], '—'],
    ['规则命中次数', 'ES-06渠道纠纷', der['rule_hit_counts']['ES-06'], '—'],
    ['规则命中次数', 'ES-07财务复核', der['rule_hit_counts']['ES-07'], '—'],
    ['规则命中次数', 'ES-08情绪≥4', der['rule_hit_counts']['ES-08'], '—'],
    ['规则命中次数', 'ES-09 VIP通道', der['rule_hit_counts']['ES-09'], '—'],
], [18, 22, 10, 18], '统计汇总（分母=72工单；升级工单分母=28）')

# ============ Sheet3 口径说明 ============
ws3 = wb.create_sheet('口径说明')
W.style_sheet(ws3, ['项目', '说明'], [
    ['数据快照', '2025-11-05 10:00 UTC+8，客服组待处理工单队列全量72笔'],
    ['升级触发', '命中U1~U6任一（ES-01~ES-06）即需升级；U7~U9为标记/优先级修饰不触发升级'],
    ['级别判定', 'L3=命中ES-02或ES-05；L2=其余升级工单；L1=不升级'],
    ['队列路由', '优先级序：ES-05>ES-02>ES-06>ES-09>ES-01/03/04>一线客服池；'
     'VIP/黑名单客户由VIP专员组承接（不改变级别判定）'],
    ['优先级', '基准P2；命中ES-02/ES-04或金额≥$800→P1；命中ES-05或SLA<1h→P0；'
     'ES-08/ES-09各使优先级数字-1（P0为下限）'],
    ['响应时限', 'P0→15min、P1→30min、P2→60min内完成分配；不升级工单按渠道SLA'],
    ['财务复核', '退换货退款类且退款申请占实付比>80% → 打财务复核标记（ES-07）'],
    ['大件口径', 'SKU单件重量≥3.0kg（附件05判定表）'],
    ['数据噪声说明', '背景工单属性随机生成，个别工单可能同时命中多条规则；'
     '所有判定以附件01字段+附件02规则机械执行为准'],
], [14, 90], '口径与判定说明')
wb.save(os.path.join(DEL, '复杂客户问题升级处置表.xlsx'))
print('saved:', os.path.join(DEL, '复杂客户问题升级处置表.xlsx'))
