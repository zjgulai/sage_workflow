#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056070724751119 · 交付物《本地补贴规则方案（Q4版）.xlsx》生成。"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056070724751119'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
tiers = der['tiers']; alloc = der['budget']['alloc']; caps = der['budget']['caps']

wb = Workbook()

# ============ Sheet1 补贴规则条目表 ============
ws = wb.active; ws.title = '补贴规则条目'
W.style_sheet(ws, ['规则编号', '规则名称', '判定口径/阈值', '动作与依据'], [
    ['LB-01', '适用范围', '六大渠道市场平台联合补贴计划(附件01)；预算口径=品牌实付USD，平台分担不计入总盘',
     '全部规则以品牌实付USD计价，跨币种按2025-10均值汇率折算'],
    ['LB-02', '补贴形式', '按附件01各市场政策：Amazon系价格折扣/优惠券、TikTok系平台券/免运费、ML-MX联合折扣',
     '同一SKU同一市场同一活动期仅报名一种形式，不得叠加店铺券'],
    ['LB-03', '毛利率准入', '贡献毛利率≥35%（附件02口径：售价×85%-成本-头程）',
     '低于35%不补；当前拦截BB-1000(34.8%)/BB-1100(33.1%)'],
    ['LB-04', '单件补贴上限', '单件补贴≤附件02"单件补贴上限"列；大件(≥3.0kg)另≤售价×8%(F-04)，取较小值',
     'A级按上限80%、B级按上限50%执行；订单级≤$30(F-03)'],
    ['LB-05', '亏本红线', '补贴后售价≥采购成本+头程+佣金(F-02)；单笔订单补贴≤$30(F-03)',
     '触及任一红线该SKU该市场不补'],
    ['LB-06', '生命周期与库龄', '生命周期=季节性且库龄风险=高→不补(F-05)；库龄>180天占比≥16%→清仓不补(F-06)',
     '拦截SW-01/BB-Rain/CM-Winter/TK-Xmas'],
    ['LB-07', '库存门槛', '可售库存合计≥周均销量×2（≥2周周转覆盖）',
     '拦截BB-1000(覆盖1.6周)/TK-Xmas(可售0)'],
    ['LB-08', '上期效果门槛', '上期补贴ROI≥1.0（附件03）；ROI<1.0不补',
     '拦截BB-1100(0.80)/SW-01(0.90)/BB-Rain(0.90)/TK-Xmas(0.70)'],
    ['LB-09', '分层规则', 'A级主推=贡献毛利率≥45%且上期ROI≥1.5→补贴按上限80%；B级常规=准入未达A→按上限50%；C级=任一门槛未过→不补',
     '结果：A级13个/B级8个/C级6个'],
    ['LB-10', '市场预算分配', '总盘$180,000按上期各市场实付占比初分，超cap截断，余量迭代补足',
     '结果：US60,000(触顶)/DE28,474/UK19,322/TT-US36,611/TT-UK17,288/ML-MX18,305，合计=180,000'],
    ['LB-11', '审批流程', 'L1运营拟定→L2渠道复核→L3财务复核→L4预算会签(单市场>总盘30%须总裁办会签)→L5执行核销→L6复盘',
     'US分配60,000占33.3%>30%→本方案须总裁办会签'],
    ['LB-12', '核销与评估', '按平台账期核销(T+7~T+15)；活动结束7日内出增量评估(增量订单/GMV/ROI口径同附件03)',
     '补贴订单占比>45%触发复核(F-07)；预计消耗超预算提前报备(F-08)'],
], [10, 18, 62, 56],
    '棉朵BloomBaby · 本地补贴规则条目表（Q4双11+黑五版，LB-2025-11）',
    notes=['规则编号LB-01~LB-12；财务红线F-01~F-08与风控红线以附件04/05为准，本表为设计方案条目。',
           '分层与预算分配的判定过程可由附件02/03数据复算。'], freeze=4)

# ============ Sheet2 SKU分层清单 ============
ws2 = wb.create_sheet('SKU分层清单')
order = list(tiers.keys())
rows = []
for s in order:
    t = tiers[s]; e = W.SKU_ECON[s]
    if t['tier'] == 'C':
        rows.append([s, e['name'], e['cat1'], f"{t['margin']*100:.1f}%", t['roi'],
                     f"{t['cov']:.1f}", 'C·不补', '；'.join(t['fails']), '—'])
    else:
        pct = '80%' if t['tier'] == 'A' else '50%'
        eff_cap = W.r2(t['cap'] * (0.8 if t['tier'] == 'A' else 0.5))
        eff_cap = min(eff_cap, W.r2(e['price'] * 0.08)) if t['big'] else eff_cap
        rows.append([s, e['name'], e['cat1'], f"{t['margin']*100:.1f}%", t['roi'],
                     f"{t['cov']:.1f}", f"{t['tier']}级·{'主推' if t['tier']=='A' else '常规'}",
                     f"毛利率≥45%且ROI≥1.5" if t['tier'] == 'A' else '准入通过未达A级',
                     f"{eff_cap:.2f}"])
W.style_sheet(ws2,
    ['SKU编码', '商品名称', '一级类目', '贡献毛利率', '上期ROI', '库存周转覆盖(周)',
     '分层', '分层依据', '建议单件补贴(USD,上限×档位)'],
    rows, [10, 18, 9, 11, 9, 14, 14, 40, 20],
    '本地补贴SKU分层清单（27个候选SKU全量判定）',
    notes=['A级主推13个：NB-DB01/NB-DB02/NB-Pull/FW-80/BF-150/BF-250/SC-250/PT-03/MP-60/BS-300/CM-50/TK-100/SW-60',
           'B级常规8个：CS-200/MB-300/HT-01/NP-01/FM-02/BS-4P/CM-90/TP-02',
           'C级不补6个：BB-1000/BB-1100/SW-01/BB-Rain/CM-Winter/TK-Xmas（排除原因见"分层依据"列）',
           '建议单件补贴=单件补贴上限×档位比例(A80%/B50%)；大件另受售价8%约束取较小值。'],
    freeze=4, warn_col=7, warn_rows={i for i, r in enumerate(rows, 1) if 'C·' in str(r[6])})

# ============ Sheet3 市场预算分配 ============
ws3 = wb.create_sheet('市场预算分配')
tot_spend = sum(W.SUMMER_MARKET_SPEND.values())
rows = []
for m in W.MARKETS:
    share = W.SUMMER_MARKET_SPEND[m] / tot_spend
    rows.append([W.MARKET_NAME[m], W.SUMMER_MARKET_SPEND[m], f'{share*100:.2f}%',
                 caps[m], alloc[m], f'{alloc[m]/180000*100:.2f}%',
                 '触顶' if alloc[m] >= caps[m] else '未触顶',
                 '平台分担' + f"{W.MARKET_PLATFORM_SHARE[m]*100:.0f}%"])
rows.append(['合计', tot_spend, '100.00%', int(sum(caps.values())), int(sum(alloc.values())),
             '100.00%', '—', '—'])
W.style_sheet(ws3,
    ['渠道市场', '上期实付(USD)', '上期占比(初分权重)', '本期预算上限(USD)', '本期分配(USD)',
     '占总盘', '上限状态', '平台分担比例'],
    rows, [18, 14, 16, 16, 14, 10, 10, 14],
    'Q4本地补贴市场预算分配表（总盘$180,000，品牌实付口径）',
    notes=['分配方法：按上期各市场实付占比初分→AMZ-US份额62,000>上限60,000触顶截断→'
           '余量2,000按其余市场上期占比迭代补足。',
           'AMZ-US分配60,000占总盘33.3%>30%→按附件05 L4须总裁办会签。',
           '各市场实付消耗不得超上限（F-08）；平台分担部分不占用本预算。'],
    freeze=4, warn_col=5, warn_rows={1})

# ============ Sheet4 审批流程与指标口径 ============
ws4 = wb.create_sheet('审批与口径')
W.style_sheet(ws4, ['环节', '责任角色', '内容', '时限'], [
    ['L1', '海外运营中心·补贴策略专员', '按LB-01~LB-12输出SKU分层/市场预算/补贴形式建议', '活动前7日'],
    ['L2', '各渠道负责人', '核对平台政策门槛、分担比例、listing合规', '活动前5日'],
    ['L3', '财务BP', '核对预算合计=总盘、单市场≤上限、F-01~F-08红线', '活动前3日'],
    ['L4', '品牌副总裁/总裁办', 'US占比33.3%>30%→总裁办会签；其余副总裁审批', '活动前2日'],
    ['L5', '渠道运营', '平台报名窗口内提交；活动期按监控口径跟踪消耗', '活动期每日'],
    ['L6', '补贴策略专员', '活动结束7日内出增量评估(增量订单/GMV/ROI)', '活动后7日'],
], [8, 30, 70, 14], '审批流程（与附件05一致，本表为方案内引用）', freeze=4)
W.style_sheet(wb.create_sheet('口径说明'), ['项目', '说明'], [
    ['预算口径', '全部金额为品牌实付USD；平台分担比例见附件01，平台承担部分不占用总盘。'],
    ['毛利口径', '贡献毛利=售价×(1-15%佣金)-采购成本-单件头程；贡献毛利率=贡献毛利/售价。'],
    ['补贴上限口径', '单件补贴上限=min(贡献毛利-售价×18%, 大件时售价×8%)；建议执行额=A级80%/B级50%。'],
    ['分层口径', 'A=毛利率≥45%且上期ROI≥1.5；B=通过LB-03/06/07/08未达A；C=任一门槛未过。'],
    ['效果口径', '增量订单=补贴期实际-基线日均×有效天数；ROI=增量贡献毛利/品牌实付消耗。'],
    ['数据基准', 'SKU经济/库存=2025-10-31快照；上期绩效=SUB-2025-SUMMER复盘(2025-09-30)。'],
], [14, 100], '口径说明', freeze=4)

wb.save(os.path.join(DEL, '本地补贴规则方案（Q4版）.xlsx'))
print('saved deliverable')
