#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 阶段1盲答交付物：《双11达人合作回报测算表》xlsx
import json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705056759392440106'
rows = json.load(open(f'{BASE}/tmp/calc_results.json'))
ranked = sorted(rows, key=lambda r: -r['roi'])
BUDGET = 6500

wb = Workbook()
hfill = PatternFill('solid', fgColor='D9E1F2')
recfill = PatternFill('solid', fgColor='E8F5E9')
altfill = PatternFill('solid', fgColor='FFF8E1')
rejfill = PatternFill('solid', fgColor='FFEBEE')
thin = Border(*[Side(style='thin', color='BFBFBF')]*4)

def style(ws, widths, start=2):
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = hfill; c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='center')
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

# Sheet1 提案测算明细
ws = wb.active; ws.title = '提案测算明细'
ws.append(['棉朵BloomBaby · 双11达人合作回报测算表——提案测算明细（基准日2025-11-01；金额单位USD）'])
ws.append(['提案ID','达人ID','账号','平台','内容类型','主推SKU','SKU一级类目','报价(USD)','交付条数','预估曝光','预估点击','预估订单','客单价','预估GMV','毛利率目标','贡献毛利','净回报','ROI','ROAS','结论分级','自报曝光','自报偏差率','采纳标记','未采纳原因'])
CREATOR_ACCT = {'CR-05':'@sleepy.baby.club','CR-01':'@mama.of.two','CR-08':'@nora.mumlife','CR-06':'@play.mum.uk','CR-10':'@bump.and.bloom','CR-12':'@gentle.guru','CR-03':'@mom.life.hacks','CR-07':'@mum.and.co.uk','CR-04':'@baby.gadgets.us'}
UNADOPT = {'P-07':'备选观察但按ROI降序累计报价超预算（剩余额度不足）','P-08':'备选观察但按ROI降序累计报价超预算（剩余额度不足）',
           'P-03':'ROI<0.8不建议采纳；自报曝光偏差+326.4%自报偏高','P-05':'ROI<0.8不建议采纳','P-06':'ROI<0.8不建议采纳'}
for r in ranked:
    dev = f"{r['dev']*100:.1f}%（自报{'偏高' if r['dev']>0 else '偏低'}）" if r['dev'] is not None else '—'
    reason = '' if r['mark']=='采纳' else UNADOPT.get(r['pid'],'')
    ws.append([r['pid'], r['cr'], CREATOR_ACCT[r['cr']], r['plat'], r['ct'], r['sku'], r['cat'], r['quote'], r['qty'],
               round(r['exp']), round(r['clicks'],2), round(r['orders'],2), r['price'], round(r['gmv'],2), r['margin'],
               round(r['cm'],2), round(r['net'],2), round(r['roi'],4), round(r['roas'],3), r['concl'],
               r['self_exp'] if r['self_exp'] else '未提供', dev, r['mark'], reason])
    fill = recfill if r['mark']=='采纳' else (altfill if r['concl']=='备选观察' else rejfill)
    for c in ws[ws.max_row]: c.fill = fill
style(ws, [8,8,20,10,10,10,9,9,8,11,9,9,8,10,9,10,10,8,8,11,11,14,10,44], start=3)

# Sheet2 ROI排名与采纳建议
ws2 = wb.create_sheet('ROI排名与采纳建议')
ws2.append(['棉朵BloomBaby · ROI排名与采纳建议（按ROI降序；预算上限USD 6,500）'])
ws2.append(['排名','提案ID','达人ID','平台/内容类型','主推SKU','报价(USD)','ROI','ROAS','结论分级','采纳标记','累计报价(USD)','备注'])
cum = 0
for i,r in enumerate(ranked,1):
    cum += r['quote'] if r['mark']=='采纳' else 0
    note = ''
    if r['mark']=='采纳': note='纳入预算'
    elif r['concl']=='备选观察': note='备选观察，累计报价超预算未入选'
    else: note='ROI<0.8不进入预算'
    ws2.append([i, r['pid'], r['cr'], f"{r['plat']}/{r['ct']}", r['sku'], r['quote'], round(r['roi'],4), round(r['roas'],3), r['concl'], r['mark'], cum if r['mark']=='采纳' else '', note])
    fill = recfill if r['mark']=='采纳' else (altfill if r['concl']=='备选观察' else rejfill)
    for c in ws2[ws2.max_row]: c.fill = fill
style(ws2, [6,8,8,18,10,10,9,9,11,10,14,44], start=3)

# Sheet3 预算执行汇总
ws3 = wb.create_sheet('预算执行汇总')
ws3.append(['棉朵BloomBaby · 预算执行汇总（基准日2025-11-01）'])
ws3.append(['项目','数值','说明'])
adopted = [r for r in ranked if r['mark']=='采纳']
tq = sum(r['quote'] for r in adopted); tg = sum(r['gmv'] for r in adopted)
tc = sum(r['cm'] for r in adopted); tn = sum(r['net'] for r in adopted)
ws3.append(['预算上限(USD)', BUDGET, '达人报价合计上限，不含赠品与投流（附件04）'])
ws3.append(['已采纳提案数', len(adopted), 'P-02/P-04/P-09/P-01，按ROI降序累计报价≤预算'])
ws3.append(['已采纳报价合计(USD)', tq, f'占预算{tq/BUDGET*100:.2f}%'])
ws3.append(['剩余额度(USD)', BUDGET-tq, '下一位候选P-08报价700>剩余250，无法纳入'])
ws3.append(['已采纳预估GMV合计(USD)', round(tg,2), '预估口径=订单×客单价（退款前）'])
ws3.append(['已采纳贡献毛利合计(USD)', round(tc,2), '预估GMV×主推SKU毛利率目标'])
ws3.append(['已采纳净回报合计(USD)', round(tn,2), '贡献毛利−报价'])
ws3.append(['已采纳加权平均ROI', round(tn/tq,4), 'Σ净回报÷Σ报价=22030.73÷6250'])
ws3.append(['业绩目标核对-归因GMV', f'{tg:.2f} ≥ 20,000', '达标' if tg>=20000 else '未达标'])
ws3.append(['业绩目标核对-平均ROI', f'{tn/tq:.4f} ≥ 0.8', '达标' if tn/tq>=0.8 else '未达标'])
ws3.append([])
ws3.append(['未采纳提案','结论分级','原因'])
for r in ranked:
    if r['mark']!='采纳':
        ws3.append([r['pid'], r['concl'], UNADOPT.get(r['pid'],'')])
style(ws3, [26,20,70], start=3)

# Sheet4 自报曝光校验
ws4 = wb.create_sheet('自报曝光校验')
ws4.append(['棉朵BloomBaby · 自报曝光校验（ROI-08：偏差>30%标注自报偏高/偏低）'])
ws4.append(['提案ID','达人ID','自报预估曝光','计算预估曝光','偏差率','标注','说明'])
for r in ranked:
    if r['self_exp']:
        ws4.append([r['pid'], r['cr'], r['self_exp'], round(r['exp']), f"{r['dev']*100:+.1f}%",
                    '自报偏高' if r['dev']>0 else '自报偏低',
                    '自报值仅作校验不作测算输入；偏差率=(自报-计算)/计算'])
    else:
        ws4.append([r['pid'], r['cr'], '未提供', round(r['exp']), '—', '—', '达人未提供自报曝光，无校验对象'])
style(ws4, [8,8,14,14,10,10,60], start=3)

# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
notes = [
 '1. 全部金额单位USD；测算为计划估计值非承诺业绩（附件03口径说明③）。',
 '2. 预估曝光=达人近90天单条平均曝光×交付条数×内容类型系数（短视频1.00/图文轮播0.70/直播切片1.30/长视频测评0.60，ROI-01）；达人自报曝光不作为测算输入，仅用于ROI-08校验。',
 '3. 预估点击=预估曝光×CTR基准（平台×内容类型：TT-US短视频3.2%/TT-UK短视频2.8%/TT-UK直播切片3.5%/IG-US图文轮播2.0%/YT-US长视频测评4.0%等，ROI-02）；预估订单=预估点击×CVR基准（主推SKU一级类目：消耗品6.0%/出行2.2%/喂养5.0%/家居3.0%/洗护4.5%，ROI-03）。',
 '4. 客单价=主推SKU建议零售价（ROI-04）；主推SKU=关联SKU清单首个，搭配件不进入客单价与毛利率。预估GMV=预估订单×客单价（退款前口径，ROI-05）；贡献毛利=预估GMV×主推SKU毛利率目标（不含平台佣金与履约费，ROI-06）。',
 '5. 净回报=贡献毛利−报价；ROI=净回报÷报价；ROAS=预估GMV÷报价（ROI-07）。',
 '6. 结论分级（ROI-08）：ROI≥1.5推荐采纳；0.8≤ROI<1.5备选观察；ROI<0.8不建议采纳。采纳规则=推荐+备选按ROI降序累计报价≤预算USD 6,500；ROI<0.8不进入预算。',
 '7. 自报曝光校验：偏差率=(自报曝光−计算预估曝光)÷计算预估曝光，绝对值>30%标注自报偏高/偏低。P-03偏差+326.4%（自报偏高）、P-08偏差−40.8%（自报偏低）。',
 '8. 边界提示：P-01 ROI=1.5490≥1.5判推荐采纳（接近阈值，复核时建议关注其曝光基数175,000的稳健性）；P-08/P-07为备选观察但报价700/800均超剩余额度250，标记预算未入选。',
 '9. 全部数字可由附件01提案、附件02达人基数与SKU基准、附件03规则与基准表、附件04预算独立复算；未虚构提案或基准。',
]
for i,t in enumerate(notes,1): ws5.cell(row=i,column=1,value=t)
ws5.column_dimensions['A'].width = 130
for row in ws5.iter_rows():
    for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')

wb.save(f'{BASE}/simulation/attempt_deliverable.xlsx')
print('saved')
