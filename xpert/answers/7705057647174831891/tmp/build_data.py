#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057647174831891 · 组织与零售人力规划工作流/预测零售人力需求
场景：棉朵BloomBaby 2025-11-01 客服中心+海外运营中心联合预测
2025-11~2026-03 五个月分渠道客服坐席FTE需求，作为招聘/排班/外包增援输入。
模型：月FTE=⌈月工单量÷月人均产能⌉；月人均产能=月有效处理时长÷AHT×质量系数。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, math
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text):
    ws.cell(1,1,text).font=TITLE_FONT
    ws.cell(2,1,'口径说明见各表头行与规则附件；基准日2025-11-01；测算规则见附件01 HR-01~HR-08。').font=NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)) and not isinstance(v,bool): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

# ============ 模型参数（附件01规则） ============
WORK_DAYS=21.75; SHIFT_H=7.5; ATTEND=0.82; QUAL=0.90
EFF_MIN = WORK_DAYS*SHIFT_H*60*ATTEND          # 8,025.75 min/人/月
# 渠道: name, AHT(min), tickets{month}, orders{month}
MONTHS=['2025-11','2025-12','2026-01','2026-02','2026-03']
CHANNELS={
 'Amazon US':      dict(aht=6.5, tickets=[15800,23500,9900,8700,10200], orders=[14200,21800,9100,8000,9400]),
 'Amazon EU':      dict(aht=7.2, tickets=[9200,13400,6000,5200,6300],   orders=[8400,12100,5500,4800,5700]),
 'TikTok Shop US': dict(aht=4.8, tickets=[6300,11000,3400,2900,3900],   orders=[5600,9800,3100,2600,3500]),
 'Shopify US':     dict(aht=5.5, tickets=[4500,6700,2800,2400,3100],    orders=[3900,5800,2400,2100,2700]),
 'Mercado Libre MX':dict(aht=8.5,tickets=[1500,2200,950,800,1100],      orders=[1300,1900,820,700,950]),
 '天猫国际':        dict(aht=5.0, tickets=[2600,3900,1800,1500,2000],    orders=[2400,3600,1650,1400,1850]),
 '京东国际':        dict(aht=5.5, tickets=[1800,2700,1300,1100,1500],    orders=[1600,2400,1150,980,1320]),
}
for ch,d in CHANNELS.items():
    d['cap'] = EFF_MIN/d['aht']*QUAL           # 月人均产能(工单/人)
    d['fte']=[math.ceil(d['tickets'][i]/d['cap']) for i in range(5)]

# 当前编制（2025-10-31，坐席FTE口径；组长3人为管理岗不计入）
STAFF={
 'Amazon US':      {'正式':3,'外包':8,'兼职':0},
 'Amazon EU':      {'正式':2,'外包':7,'兼职':0},
 'TikTok Shop US': {'正式':1,'外包':4,'兼职':0},
 'Shopify US':     {'正式':1,'外包':3,'兼职':0},
 'Mercado Libre MX':{'正式':1,'外包':2,'兼职':0},
 '天猫国际':        {'正式':2,'外包':3,'兼职':0},
 '京东国际':        {'正式':2,'外包':3,'兼职':0},
}
for ch in STAFF: STAFF[ch]['合计']=sum(STAFF[ch].values())
TOTAL_STAFF=sum(s['合计'] for s in STAFF.values())
TOTAL_FORMAL=sum(s['正式'] for s in STAFF.values())
TOTAL_OUT=sum(s['外包'] for s in STAFF.values())

# 历史实测（2025-08~10月均，附件05） tickets_avg, agents_avg
HIST={
 'Amazon US':      (11300,10),
 'Amazon EU':      (9600,9),
 'TikTok Shop US': (8900,6),
 'Shopify US':     (5200,4),
 'Mercado Libre MX':(2600,3),
 '天猫国际':        (7200,5),
 '京东国际':        (6400,5),
}

# 缺口与用工建议（HR-06）
GAP={}; ADVICE={}
for ch,d in CHANNELS.items():
    sup=STAFF[ch]['合计']
    GAP[ch]=[d['fte'][i]-sup for i in range(5)]
    adv=[]
    for i,m in enumerate(MONTHS):
        g=GAP[ch][i]
        if g>2: adv.append(f'{m}:外包+{g}')
        elif g>0: adv.append(f'{m}:加班/弹性排班')
        elif g<0: adv.append(f'{m}:富余{-g}转储备')
        else: adv.append(f'{m}:持平')
    ADVICE[ch]=adv

print('EFF_MIN=%.2f'%EFF_MIN)
for ch,d in CHANNELS.items():
    print(ch,'AHT',d['aht'],'cap=%.2f'%d['cap'],'fte=',d['fte'],'staff=',STAFF[ch]['合计'],'gap=',GAP[ch])
print('total staff=',TOTAL_STAFF,'formal=',TOTAL_FORMAL,'outsource=',TOTAL_OUT)
print('monthly demand=',[sum(CHANNELS[c]['fte'][i] for c in CHANNELS) for i in range(5)])

# ============ 附件01 测算规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='测算规则'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 客服人力需求测算规则与服务标准（HR-01~HR-08，2025-10-31版）')
put_table(ws,r,['规则编号','规则名称','规则内容'],
 [['HR-01','需求模型','月FTE需求=⌈月工单量÷月人均产能⌉；月人均产能=月有效处理时长÷渠道AHT×质量系数0.90；结果向上取整到整数FTE'],
  ['HR-02','月有效处理时长','=21.75天×7.5小时×60分钟×出勤系数0.82=8,025.75分钟/人/月；7.5h=8h班次-0.5h休息；出勤系数含培训/会议/系统故障损耗'],
  ['HR-03','AHT与质量系数','各渠道平均处理时长AHT见下表（分钟/工单）；质量系数0.90为新员工培训期与质检返工损耗，预测期内恒定'],
  ['HR-04','FTE口径','全职当量(FTE)：外包坐席按1.0计；兼职按周出勤折算（每周3天=0.6）；客服组长等管理岗不计入坐席产能'],
  ['HR-05','需求口径','月FTE需求为月均编制口径；大促峰值日由加班与弹性排班吸收，不单独计算峰值编制；工单量为售前会话+售后工单合并口径'],
  ['HR-06','缺口处置','渠道级缺口>0：缺口≤2→加班/弹性排班覆盖不新增编制；缺口>2→外包增援FTE=缺口（外包按坐席包月，最短1个月）；缺口<0（富余）→不新增不裁减正式编制，富余外包优先休假/储备，1月安排年假，富余正式员工转岗支援Q1新品'],
  ['HR-07','用工约束','正式岗招聘周期45天+试用期3个月，2025-11启动的正式招聘无法在12月前到岗，大促增援只能走外包/加班/兼职；外包合同按坐席包月、最短租期1个月'],
  ['HR-08','交付口径','输出分渠道×分月FTE需求、缺口、建议用工结构；FTE向上取整；所有数字可由附件02工单量与本规则复算']],
 widths=[10,18,100])
r2=put_table(ws,r+11,['渠道','AHT(分钟/工单)','工单口径说明'],
 [['Amazon US','6.5','FBA订单售后+VC售前会话'],
  ['Amazon EU','7.2','DE/UK站合并口径，含VAT咨询'],
  ['TikTok Shop US','4.8','达人直播评论区私信+售后'],
  ['Shopify US','5.5','独立站站内聊天+邮件'],
  ['Mercado Libre MX','8.5','西语客服，含物流查询'],
  ['天猫国际','5.0','天猫跨境买家消息'],
  ['京东国际','5.5','京东跨境买家消息']],
 widths=[16,16,60])
wb.save(os.path.join(ATT,'附件01_人力需求测算规则与服务标准.xlsx'))

# ============ 附件02 月度工单量预测 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='工单量预测'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 分渠道月度工单量预测（2025-11~2026-03，客服计划组2025-10-28提交）')
hdr=['渠道','2025-11工单量','2025-12工单量','2026-01工单量','2026-02工单量','2026-03工单量','月订单量参考(11月)','工单/订单参考比']
rows=[]
for ch,d in CHANNELS.items():
    rows.append([ch]+d['tickets']+[d['orders'][0], round(d['tickets'][0]/d['orders'][0],2)])
tot_orders=sum(d['orders'][0] for d in CHANNELS.values())
tot_tickets0=sum(d['tickets'][0] for d in CHANNELS.values())
rows.append(['合计']+[sum(d['tickets'][i] for d in CHANNELS.values()) for i in range(5)]+[tot_orders, round(tot_tickets0/tot_orders,2)])
put_table(ws,r,hdr,rows,widths=[16,12,12,12,12,12,14,14])
ws.cell(r+9,1,'口径：工单量=售前会话+售后工单合并数（HR-05）；订单量为同渠道同月订单数参考列，仅用于工单率观察，不参与FTE计算；预测已含双11(11-08~21)/黑五(11-28~12-02)/圣诞(12-15~25)/年货节(2026-01-10~02-17)季节系数。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件02_分渠道月度工单量预测.xlsx'))

# ============ 附件03 当前客服编制 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='当前编制'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 当前客服坐席编制（2025-10-31快照，坐席FTE口径）')
hdr=['渠道','正式坐席(人)','外包坐席(人)','兼职(人)','坐席合计(FTE)','用工说明']
rows=[]
for ch in CHANNELS:
    s=STAFF[ch]
    note=[]
    if s['正式']: note.append('正式坐席(杭州)')
    if s['外包']: note.append('外包坐席包月')
    if s['兼职']: note.append('兼职按周出勤折算')
    rows.append([ch,s['正式'],s['外包'],s['兼职'],s['合计'],'+'.join(note)])
rows.append(['合计',TOTAL_FORMAL,TOTAL_OUT,0,TOTAL_STAFF,'正式坐席12人+客服组长3人(管理岗不计入坐席产能)+外包坐席30人；与2025-10-31编制基线一致'])
put_table(ws,r,hdr,rows,widths=[16,12,12,10,14,44])
ws.cell(r+9,1,'口径：坐席FTE=全职当量；客服中心正式编制15人中12人为坐席、3人为组长（管理岗，不计入产能，HR-04）；外包30人为常规坐席包月（见费率卡），大促加席按月度方案另计。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件03_当前客服编制与用工结构.xlsx'))

# ============ 附件04 排班与用工约束 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='用工约束'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 排班与用工约束（2025-10-31版）')
put_table(ws,r,['约束项','内容'],
 [['班次结构','客服坐席8小时双班制：早班09:00-18:00、晚班14:00-23:00(北美站点按当地时间)，单班含0.5h休息，HR-02有效处理时长7.5h/班'],
  ['周工时上限','坐席每周≤6天、单日≤1班；连续上班≤5天后必须轮休1天'],
  ['夜班政策','22:00-次日06:00时段班次按当地法定夜班补贴执行，不改变FTE口径'],
  ['外包合同','外包坐席按"人/月"包月签约，最短租期1个月，提前30天书面通知可不续；大促加席与常规坐席同一合同模板'],
  ['正式招聘','正式坐席招聘周期45天（含面试+背调），试用期3个月，薪酬社保见人力成本测算口径'],
  ['兼职用工','兼职坐席按周出勤折算FTE（每周3天=0.6），时薪制，主要用于国内渠道补充'],
  ['缺口响应时效','渠道级缺口确认后：加班/弹性排班48小时内落地；外包增援7个工作日内到岗；正式招聘按HR-07不可用于当期大促']],
 widths=[16,110])
wb.save(os.path.join(ATT,'附件04_排班与用工约束.xlsx'))

# ============ 附件05 历史实测 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史实测'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 历史工单与坐席实测（2025-08~10月均，用于模型校验）')
hdr=['渠道','月均工单量(件)','月均坐席FTE','备注']
rows=[]
for ch,(t,a) in HIST.items():
    rows.append([ch,t,a,'实测产能=月均工单量÷月均坐席FTE，可与附件01模型产能对照'])
put_table(ws,r,hdr,rows,widths=[16,14,13,60])
ws.cell(r+9,1,'口径：月均坐席FTE=当月平均在册坐席（不含组长）；实测产能=工单量÷FTE为月人均产能实测值；与模型产能偏差>15%的渠道须在报告中说明原因。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件05_历史工单与坐席实测.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
# Sheet1 FTE需求总览
ws=wb.active; ws.title='FTE需求总览'
r=sheet_title(ws,'棉朵BloomBaby · 客服人力需求预测总览（2025-11~2026-03，基准日2025-11-01）')
hdr=['渠道','月人均产能(工单/人)','2025-11需求','2025-12需求','2026-01需求','2026-02需求','2026-03需求','当前编制(FTE)','最大缺口月']
rows=[]
for ch,d in CHANNELS.items():
    gaps=GAP[ch]; maxgap=max(gaps); mg=MONTHS[gaps.index(maxgap)] if maxgap>0 else '—'
    rows.append([ch,'%.2f'%d['cap']]+[str(x) for x in d['fte']]+[STAFF[ch]['合计'],mg])
rows.append(['合计','—']+[str(sum(CHANNELS[c]['fte'][i] for c in CHANNELS)) for i in range(5)]+[TOTAL_STAFF,'2025-12缺口17'])
put_table(ws,r+1,hdr,rows,widths=[16,14,10,10,10,10,10,12,14])
ws.cell(r+10,1,'需求合计：11月40、12月59、1月26、2月22、3月29 FTE；当前常规编制42 FTE；12月缺口最大（+17），1-3月需求低于常规编制。').font=TITLE_FONT

# Sheet2 计算明细
ws=wb.create_sheet('计算明细')
r=sheet_title(ws,'棉朵BloomBaby · 分渠道FTE计算明细（公式代入）')
det=[]
for ch,d in CHANNELS.items():
    cap=d['cap']
    for i,m in enumerate(MONTHS):
        det.append([ch,m,'%.2f'%cap,d['tickets'][i],
                    '⌈%s÷%.2f⌉=%d'%(format(d['tickets'][i],','),cap,d['fte'][i]),
                    STAFF[ch]['合计'],GAP[ch][i]])
put_table(ws,r,['渠道','月份','月人均产能','月工单量','FTE=⌈工单量÷产能⌉','当前编制','缺口'],det,
          widths=[16,10,12,10,26,10,8])

# Sheet3 缺口与用工建议
ws=wb.create_sheet('缺口与用工建议')
r=sheet_title(ws,'棉朵BloomBaby · 编制缺口与用工建议（HR-06/HR-07）')
sug=[]
for ch in CHANNELS:
    sug.append([ch,'常规编制%d人'%STAFF[ch]['合计'],'｜'.join(ADVICE[ch])])
put_table(ws,r,['渠道','常规编制','分月缺口处置建议'],sug,widths=[16,14,100])
r2=r+len(sug)+3
ws.cell(r2,1,'汇总建议').font=Font(bold=True)
texts=[
 '一、需求总览：5个月分渠道FTE需求合计——11月40、12月59、1月26、2月22、3月29；当前常规编制42 FTE（正式坐席12+外包30）。',
 '二、12月缺口处置（需求59 vs 编制42，缺口17）：按HR-06，渠道级缺口>2走外包增援——Amazon US缺口11、Amazon EU缺口5、TikTok缺口3，合计外包增援19人（注：US/EU缺口大，建议US拆分为常规外包扩容+大促加席两档）；Shopify缺口2按加班/弹性排班覆盖；天猫/京东各富余2-3人转储备。',
 '三、11月缺口处置（需求40 vs 编制42）：Amazon US缺口4、Amazon EU缺口1，其余持平或富余——US走外包+4、EU走加班覆盖；双11高峰日由弹性排班吸收（HR-05）。',
 '四、1-3月富余处置（需求26/22/29 vs 编制42，富余16/20/13）：按HR-06不新增不裁减正式编制；外包坐席优先休假/储备，12月增援合同到期后按需续签；1月安排正式员工年假；富余正式坐席转岗支援2026年开学季新品（FM-02/SC-250）上架。',
 '五、用工约束提示：正式招聘周期45天+试用3个月，11月启动的招聘无法覆盖12月缺口，大促增援只能走外包（7个工作日到岗）与加班（48小时落地）；外包合同最短1个月、提前30天可不续，12月增援合同建议签至2026-01-15覆盖年货节尾声。',
 '六、模型校验：以附件05实测产能对照模型产能，偏差>15%的渠道须说明原因（详见计算明细备注）。',
]
for i,t in enumerate(texts):
    c=ws.cell(r2+1+i,1,t); c.font=TITLE_FONT if i in (0,1,4) else NOTE_FONT; c.alignment=WRAP
    ws.merge_cells(start_row=r2+1+i,start_column=1,end_row=r2+1+i,end_column=3)
    ws.row_dimensions[r2+1+i].height=28 if len(t)>80 else 20

# Sheet4 口径说明
ws=wb.create_sheet('口径说明')
r=sheet_title(ws,'棉朵BloomBaby · 测算口径说明')
put_table(ws,r,['口径项','说明'],
 [['需求模型','HR-01：月FTE=⌈月工单量÷月人均产能⌉，向上取整'],
  ['月人均产能','HR-02：8,025.75分钟÷AHT×0.90；8,025.75=21.75天×7.5h×60×0.82'],
  ['AHT','HR-03：US6.5/EU7.2/TikTok4.8/Shopify5.5/ML8.5/天猫5.0/京东5.5分钟'],
  ['FTE口径','HR-04：全职当量；外包1.0、兼职按周出勤折算、组长不计入'],
  ['工单量','HR-05：售前会话+售后工单合并；峰值日由加班弹性排班吸收不单算编制'],
  ['缺口规则','HR-06：缺口≤2加班/>2外包；富余不裁正式、外包优先休假储备'],
  ['用工约束','HR-07：正式招聘45天+试用3月不可用于当期大促；外包最短1月、7工作日到岗'],
  ['校验','附件05实测产能=月工单量÷月坐席FTE，与模型产能偏差>15%须说明']],
 widths=[14,110])
wb.save(os.path.join(DEL,'客服人力需求预测报告.xlsx'))

# ============ derived.json ============
derived={
 'channels':{ch:{'aht':d['aht'],'cap':round(d['cap'],4),'tickets':d['tickets'],'fte':d['fte'],'staff':STAFF[ch]['合计'],'gap':GAP[ch]} for ch,d in CHANNELS.items()},
 'monthly_demand':[sum(CHANNELS[c]['fte'][i] for c in CHANNELS) for i in range(5)],
 'total_staff':TOTAL_STAFF,'eff_min':EFF_MIN,
 'hist_actual':{ch:{'tickets':t,'agents':a,'actual_cap':round(t/a,2),'model_cap':round(CHANNELS[ch]['cap'],2)} for ch,(t,a) in HIST.items()},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
