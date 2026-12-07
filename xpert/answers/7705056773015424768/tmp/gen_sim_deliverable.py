#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# T6 阶段1盲答交付物：《即时履约异常升级处置单》xlsx（ER-09四表）
import json
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705056773015424768'
d = json.load(open('/tmp/t6_result.json'))
anoms, excluded, valid = d['anoms'], d['excluded'], d['valid']

wb = Workbook()
hfill = PatternFill('solid', fgColor='D9E1F2')
p0f = PatternFill('solid', fgColor='FFCDD2'); p1f = PatternFill('solid', fgColor='FFE0B2')
p2f = PatternFill('solid', fgColor='FFF9C4'); obsf = PatternFill('solid', fgColor='E1F5FE')
thin = Border(*[Side(style='thin', color='BFBFBF')]*4)
LVF = {'P0':p0f,'P1':p1f,'P2':p2f,'OBS':obsf}

def style(ws, widths, start=2):
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = hfill; c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='center')
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

# Sheet1 异常明细
ws = wb.active; ws.title = '异常明细'
ws.append(['棉朵BloomBaby · 《即时履约异常升级处置单》——异常明细（评估时点2025-11-01 09:00；履约窗口2025-10-30~10-31）'])
ws.append(['序号','订单号','下单日期','区域','履约渠道','订单状态','异常类型','规则依据','超时分钟','原始等级','豁免判定','最终等级','升级路径','赔付建议','骑手取消次数','原始备注'])
anoms_sorted = sorted(anoms, key=lambda a:(a['region'], a['oid'], a['typ']))
for i,a in enumerate(anoms_sorted,1):
    rule = 'ER-02②' if a['typ']=='未指派超时' else ('ER-02③' if '在途' in a['typ'] and '取件' in a['typ'] else ('ER-02④' if '在途' in a['typ'] else ('ER-02⑤' if a['typ']=='取件超时' else 'ER-02⑥')))
    ex = '橙色预警豁免(ER-04)' if a['exempt'] else '—'
    ws.append([i,a['oid'],a['odate'],a['region'],a['channel'],a['status'],a['typ'],rule+'+'+('ER-03分级' if not a['exempt'] else 'ER-03分级+ER-04降级'),
               a['ot_min'],a['raw'],ex,a['final'],a['esc'],a['comp'],a['cancel'],a['note']])
    for c in ws[ws.max_row]: c.fill = LVF[a['final']]
style(ws, [6,11,11,7,14,9,12,22,9,9,16,9,40,32,10,26], start=3)

# Sheet2 分级汇总（等级×区域×类型）
ws2 = wb.create_sheet('分级汇总')
ws2.append(['棉朵BloomBaby · 分级汇总（异常记录92条；分母说明见汇总指标表）'])
ws2.append(['最终等级','区域','未指派超时','取件超时','取件超时(在途)','送达超时','送达超时(在途)','小计'])
types = ['未指派超时','取件超时','取件超时(在途)','送达超时','送达超时(在途)']
grid = defaultdict(Counter)
for a in anoms: grid[(a['final'],a['region'])][a['typ']] += 1
for lv in ['P0','P1','P2','OBS']:
    for reg in ['NYC','LA','CHI','SFO']:
        c = grid.get((lv,reg), Counter())
        if not c: continue
        sub = sum(c.values())
        ws2.append([lv,reg]+[c.get(t,0) for t in types]+[sub])
        for cc in ws2[ws2.max_row]: cc.fill = LVF[lv]
# 合计行
ws2.append(['合计','','']+[sum(grid[(lv,r)][t] for lv in ['P0','P1','P2','OBS'] for r in ['NYC','LA','CHI','SFO']) for t in []])
# 修正合计行：重写
ws2.delete_rows(ws2.max_row)
tot = Counter()
for (lv,reg),c in grid.items(): tot.update(c)
ws2.append(['合计（全部区域）','全部区域']+[tot.get(t,0) for t in types]+[sum(tot.values())])
for cc in ws2[ws2.max_row]: cc.font = Font(bold=True)
ws2.append([])
ws2.append(['按等级汇总','条数','占异常记录比'])
lvc = Counter(a['final'] for a in anoms)
for lv in ['P0','P1','P2','OBS']:
    ws2.append([lv, lvc[lv], f"{lvc[lv]/len(anoms)*100:.1f}%"])
ws2.append(['合计', len(anoms), '100%'])
style(ws2, [16,10,12,10,14,11,14,8], start=3)

# Sheet3 剔除与豁免清单
ws3 = wb.create_sheet('剔除与豁免清单')
ws3.append(['棉朵BloomBaby · 剔除与豁免清单（ER-04/ER-05）'])
ws3.append([])
ws3.append(['一、客户原因剔除清单（ER-05：不计入异常分母与异常清单）'])
ws3.append(['订单号','订单状态','剔除原因'])
for oid,st,note in excluded:
    ws3.append([oid,st,note or ('客户原因取消' if st=='已取消-客户' else '地址定位失败，客户原因取消')])
ws3.append([])
ws3.append(['二、橙色预警豁免清单（ER-04：CHI区域2025-10-31橙色预警，取件/送达超时降级OBS，仍登记不升级不赔付）'])
ws3.append(['订单号','异常类型','超时分钟','原始等级','最终等级','说明'])
for a in sorted([x for x in anoms if x['exempt']], key=lambda x:x['oid']):
    ws3.append([a['oid'],a['typ'],a['ot_min'],a['raw'],a['final'],'橙色预警豁免：原'+a['raw']+'降级OBS，仅登记不升级无赔付'])
ws3.append([])
ws3.append(['三、蓝色预警说明（不豁免）'])
ws3.append(['CHI 2025-10-30为蓝色预警（冬季天气提示），按ER-04不豁免；SFO 2025-10-30蓝色预警（大风15:00-21:00）同样不豁免——该区域当日超时仍按原始等级分级'])
style(ws3, [14,16,10,10,10,60], start=3)

# Sheet4 汇总指标
ws4 = wb.create_sheet('汇总指标')
ws4.append(['棉朵BloomBaby · 汇总指标（评估时点2025-11-01 09:00）'])
ws4.append(['指标','数值','口径说明'])
K = len(anoms); V = valid
anom_orders = len(set(a['oid'] for a in anoms))
metrics = [
 ('履约窗口订单总数',613,'附件01全部订单（2025-10-30~10-31）'),
 ('客户原因剔除订单',len(excluded),'ER-05：已取消-客户9+已取消-地址错误3，不计入异常分母'),
 ('有效履约订单（分母）',V,'613−12=601（含已签收593+配送中8中扣除剔除后口径）'),
 ('异常记录总数',K,'ER-02逐单判定，同一订单取件+送达超时各计一条'),
 ('异常订单数（去重）',anom_orders,'有≥1条异常记录的订单'),
 ('双记录订单数',sum(1 for k,v in Counter(a['oid'] for a in anoms).items() if v>1),'同一订单同时产生取件超时与送达超时两条记录'),
 ('异常率（订单口径）',f'{anom_orders/V*100:.2f}%','异常订单数÷有效履约订单=79÷601'),
 ('异常率（记录口径）',f'{K/V*100:.2f}%','异常记录数÷有效履约订单=92÷601'),
 ('P0重大异常',lvc['P0'],'ER-03：超时>30分钟；升级值班履约经理+客服经理'),
 ('P1严重异常',lvc['P1'],'ER-03：15<超时≤30分钟；升级区域调度主管'),
 ('P2一般异常',lvc['P2'],'ER-03：超时≤15分钟；工单48h闭环'),
 ('OBS观察级',lvc['OBS'],'ER-04橙色预警豁免降级：CHI 2025-10-31取件/送达超时11条'),
 ('豁免前原始等级分布','P0=42/P1=22/P2=28','豁免降级前按ER-03原始分级'),
 ('骑手取消改派备注订单',sum(1 for a in anoms if a['cancel']!='0' and a['cancel']!=0),'ER-06：仅备注不单独构成异常'),
]
for r in metrics: ws4.append(list(r))
ws4.append([])
ws4.append(['区域×最终等级汇总','',''])
ws4.append(['区域','P0','P1','P2','OBS','异常记录合计'])
for reg in ['NYC','LA','CHI','SFO']:
    ws4.append([reg]+[sum(1 for a in anoms if a['region']==reg and a['final']==lv) for lv in ['P0','P1','P2','OBS']]+[sum(1 for a in anoms if a['region']==reg)])
style(ws4, [30,16,80], start=3)

# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
notes = [
 '1. 评估时点固定2025-11-01 09:00（ER-01）；承诺送达截止=下单+120分钟（附件01系统字段）。',
 '2. ER-02判定优先级：客户原因剔除→未指派超时（指派时间为空）→取件超时在途（已指派未取件且评估时点>指派+45min）→送达超时在途（已取件未送达且评估时点>承诺截止）→已签收取件超时（取件>指派+45min）→已签收送达超时（送达>承诺截止）。同一订单可同时产生取件超时与送达超时两条记录分别统计。',
 '3. 未指派超时超时分钟=评估时点（或取件/送达时间取先发生者）−（下单+15分钟）；本批5条未指派订单取件/送达均为空，end=评估时点。',
 '4. ER-03分级：≤15min→P2；15<≤30→P1；>30→P0；未指派/在途超时同阈值。',
 '5. ER-04豁免：仅CHI区域2025-10-31橙色预警（冬季暴风雪全天多区域停运）当日取件/送达超时（含在途）降级OBS；蓝色预警（CHI 10-30、SFO 10-30大风）不豁免；未指派超时不适用豁免。',
 '6. ER-05剔除：已取消-客户9单+已取消-地址错误3单共12单不计入异常分母与异常清单，单列剔除清单。',
 '7. ER-06口径：骑手取消次数>0仅作备注（骑手取消改派），不单独构成异常；因取消改派导致的超时仍按ER-02正常判定。',
 '8. ER-07升级：P0→值班履约经理+客服经理（响应15min/处置30min）；P1→区域调度主管（30min/2h）；P2→工单48h闭环；OBS仅登记不升级。ER-08赔付：P0全额退款+20USD券；P1取高（50%运费退款或15USD券）；P2视情况5USD券；OBS无赔付。',
 '9. 异常率分母=有效履约订单601（613−12剔除）；订单口径13.14%、记录口径15.31%并列披露。',
 '10. 全部判定可由附件01时间戳按ER-01~10独立复算；备注列原始标注保留备查（ER-10）；附件05运力快照为根因背景参考，不改变判定口径。',
]
for i,t in enumerate(notes,1): ws5.cell(row=i,column=1,value=t)
ws5.column_dimensions['A'].width = 135
for row in ws5.iter_rows():
    for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')

wb.save(f'{BASE}/simulation/attempt_deliverable.xlsx')
print('saved; records',K,'orders',anom_orders,'valid',V)
