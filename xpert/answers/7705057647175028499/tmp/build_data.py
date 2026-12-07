#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057647175028499 · 组织与零售人力规划工作流/规划门店人力供给
场景：棉朵BloomBaby 2025-11-01 门店运营中心为5家门店制定2025-12-01~12-28
（4个完整周一~周日周）圣诞季门店人力供给计划。
模型：班次需求=⌈班次客流÷12⌉（早班55%/晚班45%，每班≥2人）；
周在岗=⌈周需求人次÷5⌉且≥当周单日最大需求；固定编制=⌈月人次÷20⌉且≥月内单日最大需求。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, math, datetime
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
    ws.cell(2,1,'口径说明见各表头行与规则附件；基准日2025-11-01；排班与人效规则见附件01 SH-01~SH-08。').font=NOTE_FONT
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

# ============ 门店与客流参数 ============
CAPACITY = 12          # 单导购单班承载客流(组) = 4.0h×3组/h (SH-02)
AM_PM = (0.55,0.45)    # 早班/晚班客流分配 (SH-03)
MIN_STAFF = 2          # 每班最低导购数 (SH-04)
SHIFTS_PER_WEEK = 5    # 每导购每周≤5班次 (SH-05)
WEEKS = 4

STORES = {
 'BB-US-LA': dict(name='洛杉矶·美乐氏母婴店内品牌馆', city='Los Angeles, US', fmt='北美连锁店内品牌馆', area=68, sku=42,
                  base={'weekday':48,'sat':72,'sun':68,'holiday':95}, cur_guide=6),
 'BB-US-NY': dict(name='纽约·Buy Buy Baby店内品牌馆', city='New York, US', fmt='北美连锁店内品牌馆', area=74, sku=46,
                  base={'weekday':58,'sat':88,'sun':80,'holiday':112}, cur_guide=7),
 'BB-US-CHI':dict(name='芝加哥·Carriage Boutique店内品牌馆', city='Chicago, US', fmt='北美连锁店内品牌馆', area=60, sku=38,
                  base={'weekday':44,'sat':66,'sun':60,'holiday':86}, cur_guide=5),
 'BB-CN-SH': dict(name='上海静安大悦城体验店', city='上海', fmt='自营体验店', area=120, sku=85,
                  base={'weekday':85,'sat':140,'sun':125,'holiday':180}, cur_guide=9),
 'BB-CN-CD': dict(name='成都春熙体验店', city='成都', fmt='自营体验店', area=110, sku=78,
                  base={'weekday':80,'sat':130,'sun':118,'holiday':168}, cur_guide=8),
}
WEEK_FACTOR = {1:1.00, 2:1.05, 3:1.15, 4:1.20}   # W1常规/W2渐升/W3节前采购周/W4圣诞周
HOLIDAYS = {12,}  # placeholder
HOLIDAY_DAYS = {24,25,26}  # 圣诞三天(2025-12)

def day_type(d):
    if d.day in HOLIDAY_DAYS: return 'holiday'
    if d.weekday()==5: return 'sat'
    if d.weekday()==6: return 'sun'
    return 'weekday'

def week_no(d): return (d.day-1)//7 + 1   # 12-01起每7天一周

# 生成12-01~12-28每日客流(组)
DAYS=[]
d0=datetime.date(2025,12,1)
for i in range(28):
    d=d0+datetime.timedelta(days=i)
    DAYS.append(d)

TRAFFIC={}   # store -> list of 28 daily traffic
for sid,s in STORES.items():
    arr=[]
    for d in DAYS:
        t=s['base'][day_type(d)]*WEEK_FACTOR[week_no(d)]
        arr.append(int(round(t)))
    TRAFFIC[sid]=arr

# ============ 需求计算 ============
def shift_need(traffic):
    """返回(早班人数,晚班人数)"""
    am=int(math.ceil(traffic*AM_PM[0]/CAPACITY)); pm=int(math.ceil(traffic*AM_PM[1]/CAPACITY))
    return max(am,MIN_STAFF), max(pm,MIN_STAFF)

RESULT={}  # sid -> per-day list + weekly + monthly
for sid,s in STORES.items():
    daily=[]
    for i,d in enumerate(DAYS):
        t=TRAFFIC[sid][i]; am,pm=shift_need(t)
        daily.append(dict(date=str(d),dow=d.strftime('%a'),week=week_no(d),type=day_type(d),traffic=t,am=am,pm=pm,total=am+pm))
    weekly=[]
    for w in range(1,5):
        days=[x for x in daily if x['week']==w]
        rp=sum(x['total'] for x in days); maxday=max(x['total'] for x in days)
        onstaff=max(math.ceil(rp/SHIFTS_PER_WEEK), maxday)
        weekly.append(dict(week=w,days=days,rp=rp,maxday=maxday,onstaff=onstaff))
    monthly_rp=sum(x['rp'] for x in weekly); maxday_all=max(x['total'] for x in daily)
    fixed=max(math.ceil(monthly_rp/(WEEKS*SHIFTS_PER_WEEK)), maxday_all)
    RESULT[sid]=dict(daily=daily,weekly=weekly,monthly_rp=monthly_rp,maxday=maxday_all,fixed=fixed)

print('store'.ljust(10),'W1-3在岗','W4在岗','月人次','月内最大日','固定编制','现有导购','缺口')
for sid in STORES:
    r=RESULT[sid]
    print(sid.ljust(10),[w['onstaff'] for w in r['weekly']], 'rp=',r['monthly_rp'],'maxday=',r['maxday'],'fixed=',r['fixed'],'cur=',STORES[sid]['cur_guide'],'gap=',r['fixed']-STORES[sid]['cur_guide'])
tot_fixed=sum(RESULT[s]['fixed'] for s in STORES); tot_cur=sum(s['cur_guide'] for s in STORES.values())
print('TOTAL fixed=',tot_fixed,'cur=',tot_cur,'gap=',tot_fixed-tot_cur)

# ============ 附件01 排班与人效标准 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='排班与人效标准'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 门店排班与人效标准（SH-01~SH-08，2025-10-31版）')
put_table(ws,r,['规则编号','规则名称','规则内容'],
 [['SH-01','营业与班次','门店营业10:00-21:00共11小时；班次=早班10:00-16:00、晚班15:00-21:00，重叠1小时交接；导购每日只上一个班'],
  ['SH-02','班次有效接待时长','班次6小时扣除休息1小时与交接/机动1小时，有效接待时长=4.0小时；单导购接待能力=3组客/小时；单人单班承载=4.0×3=12组客'],
  ['SH-03','班次客流分配','早班承担日客流55%、晚班承担45%（2025-09~11门店POS实测均值）；节假日分配比例不变'],
  ['SH-04','班次需求公式','班次需求导购数=⌈该班客流÷12⌉，每班最低2人；日需求人次=早班+晚班；店长1名/店/日不参与接待产能核算'],
  ['SH-05','周在岗与周编制','周在岗导购数=⌈周需求人次÷5⌉且≥当周单日最大需求（每导购每周≤5班次、每日≤1班）；导购每周工作5天为基准排班'],
  ['SH-06','固定编制测算','固定导购编制=⌈计划期月需求人次÷20⌉且≥月内单日最大需求；20=4周×5班次/人/月；峰值周超出编制的在岗缺口由弹性用工覆盖'],
  ['SH-07','弹性用工','峰值增援优先级：①兼职导购（国内¥22/h、北美$16/h，单店兼职≤固定编制30%）②同区跨店调配（同时段≤2人）③加班（法定1.5倍）；跨店调配仅限同城市圈'],
  ['SH-08','交付口径','输出分店×分周客流/需求人次/建议在岗/固定编制/弹性增援；客流单位=进店客组(组)；所有数字可由附件02客流按SH-02~SH-06复算']],
 widths=[10,18,100])
wb.save(os.path.join(ATT,'附件01_门店排班与人效标准.xlsx'))

# ============ 附件02 每日客流预测 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='每日客流预测'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 圣诞季每日客流预测（2025-12-01~12-28，计划团队2025-10-30提交，单位：客组/日）')
hdr=['门店','日期','星期','日类型','预测客流(组)','周因子','备注']
rows=[]
for sid in STORES:
    for i,d in enumerate(DAYS):
        t=day_type(d); wk=week_no(d)
        note={'weekday':'常规工作日','sat':'周六','sun':'周日','holiday':'圣诞假日(12-24~26)'}[t]
        if wk==3 and t!='holiday': note+='·节前采购周'
        if wk==4 and t!='holiday': note+='·圣诞周'
        rows.append([sid,str(d),d.strftime('%a'),t,TRAFFIC[sid][i],WEEK_FACTOR[wk],note])
put_table(ws,r,hdr,rows,widths=[12,12,8,10,14,10,30])
ws.cell(r+len(rows)+2,1,'口径：客流=进店客组数（POS+门禁客流计数，2025-09~11实测校准）；日类型=工作日/周六/周日/圣诞假日(12-24~26)；周因子W1=1.00/W2=1.05/W3=1.15(节前采购周)/W4=1.20(圣诞周)；预测值已含周因子，按日类型×周因子生成后取整。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件02_圣诞季每日客流预测.xlsx'))

# ============ 附件03 门店档案与现有编制 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='门店档案'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 门店档案与现有编制（2025-10-31快照）')
hdr=['门店编码','门店名称','城市','店型','面积(㎡)','在售SKU数','营业时间','店长(人)','现有导购(人)','导购用工结构']
rows=[]
for sid,s in STORES.items():
    rows.append([sid,s['name'],s['city'],s['fmt'],s['area'],s['sku'],'10:00-21:00',1,s['cur_guide'],'全职导购（北美店为当地雇佣）'])
put_table(ws,r,hdr,rows,widths=[12,34,12,16,10,11,11,9,12,26])
ws.cell(r+7,1,'说明：5店店长各1名固定不参与接待产能核算（SH-04）；现有导购编制为2025-10-31常规期配置，未含圣诞季增补；区域督导2名（北美区1名驻巡、国内区1名驻巡）不计入门店编制，巡店排班另行安排。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件03_门店档案与现有编制.xlsx'))

# ============ 附件04 用工市场与时薪参考 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='用工市场参考'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 门店用工市场与时薪参考（2025-10）')
put_table(ws,r,['用工类型','适用范围','计价','说明'],
 [['兼职导购','国内体验店(上海/成都)','¥22/小时','时薪制，单店兼职≤固定编制30%(SH-07)；圣诞季市场价¥20-25/h'],
  ['兼职导购','北美店内品牌馆','$16/小时','时薪制，当地兼职市场价$14-18/h；签证/劳务合规由店方负责'],
  ['全职导购','国内体验店','月薪¥9,800-11,500','含社保；圣诞季招聘周期约2-3周'],
  ['全职导购','北美店内品牌馆','月薪$3,000-3,600','当地雇佣，店方或我方实体雇佣'],
  ['加班费','国内门店','法定1.5倍','导购月薪÷174×1.5×加班小时；每周≤6天约束不变'],
  ['跨店调配','同城市圈','内部调配','同时段跨店≤2人；北美3店同区、国内2店同区可互调']],
 widths=[14,20,16,80])
wb.save(os.path.join(ATT,'附件04_门店用工市场与时薪参考.xlsx'))

# ============ 附件05 历史人效实测 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史人效实测'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 历史门店客流与人效实测（2025-09~11周均，用于SH-02/03校验）')
hdr=['门店','周均客流(组)','平均在岗导购(人)','客流/人/日(组)','备注']
rows=[]
hist_traffic={'BB-US-LA':(295,6),'BB-US-NY':(350,7),'BB-US-CHI':(270,5),'BB-CN-SH':(560,9),'BB-CN-CD':(520,8)}
for sid,(t,a) in hist_traffic.items():
    # 日均客流=周均/7; 每班次承载≈客流占比×日客流÷在岗÷2班次
    daily=t/7
    per=round(daily/a/2,1)
    rows.append([sid,t,a,'%.1f'%per,'每班次人均承载=日客流÷在岗÷2班次；与SH-02标准12组/人/班对照'])
put_table(ws,r,hdr,rows,widths=[12,13,14,15,70])
ws.cell(r+7,1,'口径：周均客流=2025-09~11周均进店客组；平均在岗导购=当期排班平均值；每班次人均承载≈12组为达标线，低于8组提示排班冗余、高于14组提示人手不足。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件05_历史门店客流与人效实测.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
# Sheet1 周度测算总览
ws=wb.active; ws.title='周度测算总览'
r=sheet_title(ws,'棉朵BloomBaby · 圣诞季门店人力供给测算（2025-12-01~12-28）')
hdr=['门店','周','周客流(组)','需求人次','当周最大单日','建议在岗导购','店长','备注']
rows=[]
for sid in STORES:
    for w in RESULT[sid]['weekly']:
        rows.append([sid,'W%d'%w['week'],sum(x['traffic'] for x in w['days']),w['rp'],w['maxday'],w['onstaff'],1,
                     {1:'常规周',2:'渐升周',3:'节前采购周',4:'圣诞周(含12-24~26假日)'}[w['week']]])
put_table(ws,r+1,hdr,rows,widths=[12,6,12,10,12,12,8,26])
ws.cell(r+26,1,'建议在岗=⌈周需求人次÷5⌉且≥当周单日最大需求（SH-05）；店长每店每日1名固定不参与接待产能（SH-04）。').font=NOTE_FONT

# Sheet2 圣诞周班次明细
ws=wb.create_sheet('圣诞周班次明细')
r=sheet_title(ws,'棉朵BloomBaby · 圣诞周(12-22~12-28)每日班次需求明细')
hdr=['门店','日期','星期','日类型','客流(组)','早班(55%)','晚班(45%)','日需求人次']
rows=[]
for sid in STORES:
    for x in [d for d in RESULT[sid]['daily'] if d['week']==4]:
        rows.append([sid,x['date'],x['dow'],x['type'],x['traffic'],x['am'],x['pm'],x['total']])
put_table(ws,r,hdr,rows,widths=[12,12,8,12,11,10,10,12])

# Sheet3 编制与弹性建议
ws=wb.create_sheet('编制与弹性建议')
r=sheet_title(ws,'棉朵BloomBaby · 固定编制测算与弹性用工建议')
hdr=['门店','月需求人次','月内最大单日','固定导购编制建议','现有导购','编制缺口','W4在岗-编制(弹性增援)','兼职上限(编制30%)']
rows=[]
for sid in STORES:
    res=RESULT[sid]; s=STORES[sid]; w4=[w for w in res['weekly'] if w['week']==4][0]
    flex=w4['onstaff']-res['fixed']
    rows.append([sid,res['monthly_rp'],res['maxday'],res['fixed'],s['cur_guide'],res['fixed']-s['cur_guide'],flex,int(res['fixed']*0.3)])
put_table(ws,r,hdr,rows,widths=[12,12,12,14,10,10,16,14])
r2=r+8
texts=[
 '一、固定编制测算（SH-06）',
 '固定导购编制=⌈月需求人次÷20⌉且≥月内单日最大需求：LA=⌈184÷20⌉=10→抬至11(≥11)、NY=⌈217÷20⌉=11→抬至13(≥13)、CHI=⌈166÷20⌉=9(≥9)、SH=⌈310÷20⌉=16→抬至19(≥19)、CD=⌈291÷20⌉=15→抬至18(≥18)。合计建议12月编制导购70人（现有35人，缺口35人）。',
 '二、周在岗与峰值弹性',
 '各周建议在岗：W1(12-01~07) LA8/NY10/CHI8/SH13/CD12；W2(12-08~14) LA8/NY10/CHI8/SH14/CD13；W3节前周(12-15~21) LA9/NY11/CHI8/SH15/CD15；W4圣诞周(12-22~28) LA13/NY15/CHI11/SH21/CD20。W4在岗超出编制部分（每店2人，合计10个弹性位）由弹性用工覆盖。',
 '三、弹性用工安排（SH-07）',
 '①兼职导购优先：国内店时薪¥22/h、北美店$16/h，单店兼职≤编制30%（LA≤3/NY≤3/CHI≤2/SH≤5/CD≤5，合计≤18人）；②跨店调配：北美3店同区、国内2店同区同时段≤2人；③加班：法定1.5倍，周≤6天约束不变。',
 '四、编制缺口建议',
 '现有导购35人（常规期配置）vs建议12月编制70人，缺口35人：建议11月启动招聘（国内全职周期2-3周、北美店方渠道约3-4周），12月上旬前到岗；不足部分由兼职与跨店调配缓冲；W4峰值日若兼职到位不足，启动加班预案。',
 '五、督导与店长',
 '店长5名固定不参与接待产能；区域督导2名（北美1/国内1）按周巡店排班，不占门店编制；圣诞周建议督导全勤巡店。',
]
for i,t in enumerate(texts):
    c=ws.cell(r2+1+i,1,t); c.font=TITLE_FONT if i in (0,1,3) else NOTE_FONT; c.alignment=WRAP
    ws.merge_cells(start_row=r2+1+i,start_column=1,end_row=r2+1+i,end_column=8)
    ws.row_dimensions[r2+1+i].height=30 if len(t)>80 else 20

# Sheet4 口径说明
ws=wb.create_sheet('口径说明')
r=sheet_title(ws,'棉朵BloomBaby · 测算口径说明')
put_table(ws,r,['口径项','说明'],
 [['营业与班次','SH-01：10:00-21:00，早班10-16/晚班15-21，导购每日1班'],
  ['班次承载','SH-02：有效接待4.0h×3组/h=12组/人/班'],
  ['班次分配','SH-03：早班55%/晚班45%，节假日不变'],
  ['班次需求','SH-04：⌈班客流÷12⌉每班≥2人；店长不计产能'],
  ['周在岗','SH-05：⌈周人次÷5⌉且≥当周最大单日'],
  ['固定编制','SH-06：⌈月人次÷20⌉且≥月内最大单日=70人(11/13/9/19/18)'],
  ['弹性用工','SH-07：兼职(¥22/h·$16/h)优先、跨店≤2人、加班1.5倍；单店兼职≤编制30%'],
  ['客流口径','进店客组(POS+门禁)；日类型4类；周因子1.00/1.05/1.15/1.20'],
  ['计划期','2025-12-01~12-28四个完整周；12-29~31元旦前沿用W4模式另行确认'],
  ['校验','附件05实测每班次人均承载≈12组达标线，低于8/高于14须复核排班']],
 widths=[14,110])
wb.save(os.path.join(DEL,'门店人力供给计划.xlsx'))

# ============ derived.json ============
derived={
 'stores':{sid:{'weekly':[{'week':w['week'],'rp':w['rp'],'maxday':w['maxday'],'onstaff':w['onstaff']} for w in RESULT[sid]['weekly']],
               'monthly_rp':RESULT[sid]['monthly_rp'],'maxday':RESULT[sid]['maxday'],'fixed':RESULT[sid]['fixed'],
               'cur_guide':STORES[sid]['cur_guide']} for sid in STORES},
 'total_fixed':tot_fixed,'total_cur':tot_cur,
 'peak_week':{sid:[w for w in RESULT[sid]['weekly'] if w['week']==4][0]['onstaff'] for sid in STORES},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
