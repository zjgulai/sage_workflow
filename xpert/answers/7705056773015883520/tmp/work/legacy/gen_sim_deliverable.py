#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# T8 阶段1盲答交付物：《双11后置备货采购订单审批提交包》xlsx
import json
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705056773015883520'
res = json.load(open('/tmp/t8_result.json'))
V_F = {'可提交':PatternFill('solid',fgColor='E8F5E9'),'暂缓':PatternFill('solid',fgColor='FFF9C4'),'退回补正':PatternFill('solid',fgColor='FFCDD2')}
TIER_F = {'T1':PatternFill('solid',fgColor='E3F2FD'),'T2':PatternFill('solid',fgColor='BBDEFB'),'T3':PatternFill('solid',fgColor='90CAF9')}
hfill = PatternFill('solid', fgColor='D9E1F2')
thin = Border(*[Side(style='thin', color='BFBFBF')]*4)

wb = Workbook()
def style(ws, widths, start=2):
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = hfill; c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='center')
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

# Sheet1 逐PO判定
ws = wb.active; ws.title = '逐PO判定'
ws.append(['棉朵BloomBaby · 《双11后置备货采购订单审批提交包》——12张PO逐条核验（R1~R10/S1~S2；下单日2025-11-03，审批截止2025-11-07）'])
ws.append(['PO草稿号','供应商','SKU','数量','单价(USD)','金额(USD)','要求到货日','目的仓','生产周期(天)','物流天数','最早ETA','交期比对','判定','未通过/暂缓规则','规则说明','R10分级','审批链','审批SLA'])
for r in res:
    fails = '; '.join(f'{f[0]}:{f[1]}' for f in r['fails'])
    holds = '; '.join(f'{h[0]}:{h[1]}' for h in r['holds'])
    viol = fails if fails else holds
    cmp_ = 'ETA≤要求到货 ✓' if r['feas'] else 'ETA>要求到货 ✗'
    ws.append([r['pid'],f"{r['sup']} {r['supname']}",r['sku'],int(r['qty']),r['price'],r['amt'],r['req'],r['wh'],
               r['prod'],r['logi'],r['eta'],cmp_,r['verdict'],('；'.join([f[0] for f in r['fails']]+[h[0] for h in r['holds']]) or '—'),viol,
               r['tier'] if r['verdict']=='可提交' else '—', r['chain'] if r['verdict']=='可提交' else '—', r['sla'] if r['verdict']=='可提交' else '—'])
    for c in ws[ws.max_row]: c.fill = V_F[r['verdict']]
style(ws, [10,16,10,9,9,11,12,11,10,9,12,13,9,16,60,8,26,10], start=3)

# Sheet2 退回补正与暂缓明细
ws2 = wb.create_sheet('退回与暂缓明细')
ws2.append(['一、退回补正PO（R1~R8硬性合规项未通过，须修正后重新走审批流程）'])
ws2.append(['PO草稿号','供应商/SKU','违规规则','违规项明细','补正要求'])
FIX = {
 'PO-D02':[('R4','单价$3.35高于协议价$3.20（超$0.15/包）','按协议价$3.20重新报价；本规则集无价格变更通道，须供应商确认协议价后重提')],
 'PO-D04':[('R1','付款条款字段为空（15项必填缺失）','补填付款条款"OA45天（验收合格后45天付款）"（SUP-02合同账期）'),
           ('R4','单价$1.15高于协议价$1.10（超$0.05/盒）','按协议价$1.10重新报价'),
           ('R6','付款条款为空与合同账期不一致','同R1补正，补正后须与合同"OA45天（验收合格后45天付款）"逐字一致')],
 'PO-D06':[('R4','单价$2.95高于协议价$2.80（超$0.15/只）','按协议价$2.80重新报价')],
 'PO-D07':[('R3','数量4,000个低于合同MOQ 5,000个','提量至≥5,000个（建议补货量5,000，可同步评估是否提至6,000贴近×1.2上限）')],
 'PO-D09':[('R4','单价$9.20高于协议价$8.90（超$0.30/盒）','按协议价$8.90重新报价')],
 'PO-D10':[('R6','付款条款"OA60天（验收合格后60天付款）"与SUP-04合同"T/T 30%预付+70%尾款见提单副本后30天"不一致（误用SUP-05康贝账期）','改回合同账期"T/T 30%预付+70%尾款见提单副本后30天"逐字一致')],
}
for r in res:
    if r['verdict']!='退回补正': continue
    for rid,det,fix in FIX[r['pid']]:
        ws2.append([r['pid'],f"{r['sup']} {r['sku']}",rid,det,fix])
ws2.append([])
ws2.append(['二、暂缓PO（R5/R9可行性项未通过，条件满足后可直接转可提交，无需重新核验R1~R8）'])
ws2.append(['PO草稿号','供应商/SKU','暂缓规则','暂缓原因','解除条件'])
for r in res:
    if r['verdict']!='暂缓': continue
    for h in r['holds']:
        ws2.append([r['pid'],f"{r['sup']} {r['sku']}",h[0],h[1],
                    '需求中心书面确认超需求合理性后重新提交' if h[0]=='R5' else '调整要求到货日至≥2026-01-04，或改走加急审批/改FBA美西发墨西哥（附件05特别说明）'])
style(ws2, [10,18,8,60,70], start=3)

# Sheet3 审批路由汇总
ws3 = wb.create_sheet('审批路由汇总')
ws3.append(['棉朵BloomBaby · 审批路由汇总（可提交4张PO；R10金额分级+S1时效+S2合并提示）'])
ws3.append(['分级','金额区间','张数','PO明细','金额合计(USD)','审批链','审批SLA(工作日)','提交截止'])
ok = [r for r in res if r['verdict']=='可提交']
for t in ['T1','T2','T3']:
    grp=[r for r in ok if r['tier']==t]
    if not grp: continue
    ws3.append([t, {'T1':'<US$30,000','T2':'US$30,000~150,000','T3':'≥US$150,000'}[t], len(grp),
                '、'.join(r['pid'] for r in grp), sum(r['amt'] for r in grp), grp[0]['chain'], grp[0]['sla'], '2025-11-07'])
ws3.append([])
ws3.append(['S2同供应商合并提示','','','','','','',''])
ws3.append(['检查结果','可提交4张PO分属SUP-01(D01)/SUP-03(D05)/SUP-04(D08)/SUP-06(D12)四家不同供应商，每家仅1张可提交PO，不触发S2合并；若退回PO补正后同周重新提交，届时同供应商多张可提交PO应合并为一张审批单','','','','','','',''])
ws3.append([])
ws3.append(['分级汇总（全部12张草稿）','','','','','','',''])
ws3.append(['判定','张数','金额合计(USD)','','','','',''])
vd = defaultdict(lambda:[0,0])
for r in res: vd[r['verdict']][0]+=1; vd[r['verdict']][1]+=r['amt']
for k in ['可提交','暂缓','退回补正']:
    ws3.append([k, vd[k][0], round(vd[k][1],2),'','','','',''])
ws3.append(['合计',12,round(sum(r['amt'] for r in res),2),'','','','',''])
style(ws3, [8,18,7,30,14,30,12,12], start=3)

# Sheet4 最早ETA比对
ws4 = wb.create_sheet('最早ETA比对')
ws4.append(['棉朵BloomBaby · 最早ETA测算（下单日2025-11-03+生产周期+物流天数 vs 要求到货日）'])
ws4.append(['PO草稿号','供应商','SKU','目的仓','生产周期(天)','物流天数(天)','最早ETA','要求到货日','比对结果','判定影响'])
for r in res:
    ws4.append([r['pid'],f"{r['sup']} {r['supname']}",r['sku'],r['wh'],r['prod'],r['logi'],r['eta'],r['req'],
                'ETA≤要求到货' if r['feas'] else 'ETA>要求到货',
                '交期可行' if r['feas'] else 'R9暂缓（仅PO-D03）' if r['pid']=='PO-D03' else '不影响判定（已有退回项）'])
    for c in ws4[ws4.max_row]: c.fill = V_F[r['verdict']]
style(ws4, [10,16,10,13,11,11,12,12,14,26], start=3)

# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
notes = [
 '1. 判定顺序（附件04）：R1~R8硬性合规项任一不满足→退回补正（R5除外，R5为可行性项→暂缓）；R5/R9可行性项→暂缓；全部通过→可提交并按R10分级。退回补正须修正后重新走审批；暂缓条件满足后可直接转可提交无需重新核验R1~R8。',
 '2. R1必填15项：PO号/供应商编码/SKU/数量/单位/单价/币种/金额/要求到货日/付款条款/贸易条款/采购用途/申请单号/申请部门/目的仓——PO-D04付款条款为空触发R1。',
 '3. R4协议价容差$0.00：PO-D02(3.35>3.20)/D04(1.15>1.10)/D06(2.95>2.80)/D09(9.20>8.90)四张超价一律退回，本规则集无价格变更通道。',
 '4. R5需求量上限=建议补货量×1.2：PO-D11数量600>450×1.2=540超60件→暂缓须需求中心书面确认；PO-D01数量50000≤55000×1.2=66000通过。',
 '5. R9最早ETA=下单日2025-11-03+生产周期（合同）+物流天数（目的仓）：FBA美西17天/FBA欧洲28天/墨西哥海外仓32天。PO-D03墨西哥线ETA=11-03+30+32=2026-01-04>要求2025-12-20→暂缓（附件05特别说明印证：正常节奏无法满足，须评估改FBA美西发墨西哥或接受延后）。',
 '6. 边界ETA：PO-D01/D05/D08最早ETA恰等于要求到货日（12-15/12-10/12-29），按≤判定可行；PO-D12 ETA 12-30早于要求2026-01-05（年货节大件节点）。',
 '7. R10分级：<US$30,000→T1采购经理1级签批2工作日；US$30,000~150,000→T2采购经理复核+采购总监3工作日；≥US$150,000→T3采购总监→财务总监→总经理5工作日。本周提交截止2025-11-07，逾期顺延下一审批周。',
 '8. S2合并：可提交4张分属4家供应商各1张，不触发合并；退回补正PO若同周重提且同供应商多张可提交，应合并为一张审批单。',
 '9. 全部结论可由附件01~05独立复算；未虚构PO或价格记录；协议价为FOB含税价不含国际运费与关税。',
]
for i,t in enumerate(notes,1): ws5.cell(row=i,column=1,value=t)
ws5.column_dimensions['A'].width = 135
for row in ws5.iter_rows():
    for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')

wb.save(f'{BASE}/simulation/attempt_deliverable.xlsx')
print('saved')
