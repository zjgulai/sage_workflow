# -*- coding: utf-8 -*-
import json
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment,PatternFill,Border,Side
from openpyxl.utils import get_column_letter
sig=json.load(open('tmp/work_sig.json'))
wb=Workbook()
thin=Side(style='thin',color='999999');border=Border(left=thin,right=thin,top=thin,bottom=thin)
hf=PatternFill('solid',fgColor='D9E1F2');bf=Font(bold=True);wrap=Alignment(wrap_text=True,vertical='top')
def st(ws,nr,nc,start=2):
    for row in ws.iter_rows(min_row=start,max_row=nr):
        for c in row:c.border=border;c.alignment=wrap
def wd(ws,ws_):
    for i,w in enumerate(ws_,1):ws.column_dimensions[get_column_letter(i)].width=w
cnt=Counter(o['verdict'] for o in sig)
# S1 结论总览
ws=wb.active;ws.title='识别结论总览'
ws.append(['棉朵BloomBaby · Q4内容趋势话题识别报告（基准日2025-11-01）'])
ws.append(['监测窗口2025-10-02~10-31，信号40条；判定规则TR-001~009；适配矩阵附件03；Q4窗口2025-11-01~2026-02-17'])
ws.append([])
ws.append(['结论档位','条数','占比','说明'])
for c in ws[4]:c.font=bf;c.fill=hf;c.border=border
rows=[('主推',cnt['主推'],'满足TR-003全部6条件：量≥2万+增≥50%+峰值≥10-25+适配高+负面≤15%+可持续，须立即排期'),
      ('借势',cnt['借势'],'满足TR-001+适配≥中+热度/窗口条件（TR-004/TR-007），按Q4日历节点排期'),
      ('观察',cnt['观察'],'满足TR-001但不满足借势条件：适配低/峰值过早或超窗/一次性事件峰值<10-18'),
      ('不采用',cnt['不采用'],'TR-001信号不足 或 TR-002适配度=无/负面>40%')]
for r in rows:ws.append(list(r))
ws.append(['合计',40,'100%','判定顺序TR-001→TR-002→TR-003→TR-004/TR-007→TR-005→TR-006窗口校验'])
st(ws,9,4);wd(ws,[12,8,8,80])
for i in range(1,10):
    if ws.cell(row=i,column=1).value and not ws.cell(row=i,column=1).font.bold:ws.cell(row=i,column=1).font=bf
# S2 逐信号判定明细
ws2=wb.create_sheet('逐信号判定明细')
ws2.append(['信号ID','话题/关键词','平台','类目标签','适配度','30天提及量','环比增长率%','负面情绪%','峰值日期','可持续性','判定结论','命中规则','判定理由'])
for c in ws2[1]:c.font=bf;c.fill=hf;c.border=border
for o in sig:
    ws2.append([o['id'],o['topic'],o['plat'],o['cat'],o['adapt'],o['vol'],o['growth'],o['neg'],o['peak'],o['sus'],o['verdict'],o['rule'],o['reason']])
st(ws2,len(sig)+1,13);wd(ws2,[9,22,14,12,8,10,10,10,12,10,10,16,80])
# S3 主推/借势清单
ws3=wb.create_sheet('主推借势话题清单')
ws3.append(['档位','信号ID','话题','峰值日期','关联SKU建议','排期建议'])
for c in ws3[1]:c.font=bf;c.fill=hf;c.border=border
# SKU建议需要从附件01取
import openpyxl as op
wb1=op.load_workbook('attachments/附件01_趋势信号监测数据.xlsx',data_only=True)
sku={r[0]:r[11] for r in wb1['趋势信号监测'].iter_rows(min_row=4,values_only=True) if r[0] and str(r[0]).startswith('S-')}
sched={'主推':'立即排期：峰值前14天~后30天热度窗口内发布，双11期响应时效≤48h','借势':'按Q4日历节点排期：双11预热/大促/双旦/年货节/开学季对应窗口'}
for lv in ['主推','借势']:
    for o in sig:
        if o['verdict']==lv:
            ws3.append([lv,o['id'],o['topic'],o['peak'],sku.get(o['id'],'—'),sched[lv]])
st(ws3,len(sig)+1,6);wd(ws3,[8,9,24,12,20,60])
# S4 口径说明
ws4=wb.create_sheet('口径说明')
lines=[
 'Q4内容趋势话题识别报告 · 口径说明',
 '',
 '一、判定依据',
 '唯一判定依据=附件02趋势识别规则TR-001~009；判定顺序：TR-001有效性→TR-002不采用→TR-003主推→TR-004借势→TR-005观察→TR-006窗口校验→TR-007一次性事件上限→TR-008风险约束。',
 '品牌适配度以附件03矩阵为准（监测工具类目标签仅为初判）；风险词约束见附件03风险词表。',
 '',
 '二、关键口径',
 '①TR-001门槛=30天提及量≥5000且环比增长率≥20%，双条件缺一即"不采用（信号不足）"：S-21(4800)、S-34(4300/19%)、S-39(4900)因此出局。',
 '②TR-002不采用两类：适配度=无（成人穿搭/宠物/钓鱼/数码3C/美妆5条）与负面占比>40%（S-14召回65%、S-20投诉52%）。',
 '③TR-003主推6条全为适配=高+可持续+量≥2万+增≥50%+峰值≥10-25+负面≤15%。',
 '④TR-007一次性事件不得主推、最高借势：S-13(负面38%∈15-40%按TR-008最高借势+正向引导)、S-33借势；S-22峰值10-12<10-18判观察。',
 '⑤TR-006窗口：峰值须在2025-10-18~2026-03-03（可持续话题放宽至03-19）；S-30峰值2026-04-01超窗降级观察，S-29峰值2026-01-20在窗内借势。',
 '⑥TR-008：负面15%<x≤40%最高借势并正向引导——S-13(38%)、S-37(20%)按此处理；S-31负面恰15%不在(15,40]区间不受限。',
 '',
 '三、结论汇总',
 f'主推{cnt["主推"]}条：'+'、'.join(o['id']+' '+o['topic'] for o in sig if o['verdict']=='主推')+'。',
 f'借势{cnt["借势"]}条：'+'、'.join(o['id'] for o in sig if o['verdict']=='借势')+'。',
 f'观察{cnt["观察"]}条：'+'、'.join(o['id'] for o in sig if o['verdict']=='观察')+'。',
 f'不采用{cnt["不采用"]}条：'+'、'.join(o['id'] for o in sig if o['verdict']=='不采用')+'。',
 '',
 '四、边界说明',
 'S-40年货节囤货清单峰值2025-12-28虽属年货节，但峰值在Q4窗口(≤03-19可持续放宽)内且TR-003六条件全满足，判主推；年货节内容窗口2025-12-16~2026-02-17可承接。',
 'S-13梅西断货属一次性事件+竞品代言热点，借势时须规避竞品贬损与虚假背书（附件03风险词），仅做纸尿裤囤货/选码正向角度。',
]
for i,t in enumerate(lines,1):ws4.cell(row=i,column=1,value=t)
ws4.column_dimensions['A'].width=140
for row in ws4.iter_rows():
    for c in row:c.alignment=wrap
wb.save('simulation/attempt_deliverable.xlsx')
print('saved',cnt)
