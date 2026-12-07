#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056856570351400 · 组织与零售人力规划工作流/测算零售人力成本
场景：棉朵BloomBaby 2025-11-01 财务法务部牵头测算 2025-11~2026-01 三个月
（双11+黑五+圣诞+年货节）零售人力成本总预算，作为Q4预算审批输入。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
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
    ws.cell(2,1,'口径说明见各表头行与规则附件；基准日2025-11-01；测算规则见附件01 HC-01~HC-10。').font=NOTE_FONT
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

# ============ 基础参数（附件02/03/04/05 共用） ============
CN_RATE = 0.35            # 国内正式员工单位社保公积金率 HC-02
OS_FACTOR = 1.15          # 海外远程福利系数 HC-03
FX = {'USD':7.10,'EUR':7.80,'GBP':9.30}   # HC-09
MONTHS = ['2025-11','2025-12','2026-01']

# 国内正式员工（杭州） 岗位行: dept, role, hc, salary_cny, welfare_per
CN_STAFF = [
 ('商品中心','商品运营专员',6,26000,800),
 ('商品中心','类目运营经理',2,32000,1000),
 ('供应链中心','供应链专员',12,18500,600),
 ('供应链中心','仓储物流专员',8,16000,600),
 ('供应链中心','采购专员',4,20000,700),
 ('品牌营销中心','内容运营专员',6,15000,500),
 ('品牌营销中心','达人运营专员',4,22000,700),
 ('品牌营销中心','品牌经理',2,35000,1200),
 ('海外运营中心','TikTok运营专员',4,24000,800),
 ('海外运营中心','墨西哥站运营专员',2,22000,700),
 ('财务法务部','财务法务专员',6,28000,900),
 ('客服中心','客服组长',3,14000,500),
 ('客服中心','客服专员',12,9800,400),
 ('门店运营','体验店店长',2,16000,600),
]
# 海外远程正式员工: dept, role, hc, salary_foreign, currency
OS_STAFF = [
 ('海外运营中心','北美亚马逊运营专员',6,7200,'USD'),
 ('海外运营中心','欧洲站运营专员',4,6400,'EUR'),
]
# 外包客服坐席（附件04费率）
OUTSOURCE_REG = 30        # 常规坐席
OUTSOURCE_SURGE = 50      # 大促加席（仅11-12月）
OUTSOURCE_REG_PRICE = 10800   # 元/人/月
OUTSOURCE_SURGE_PRICE = 12600 # 元/人/月
# 兼职门店导购
PT_STAFF = 8              # 人
PT_HOURS = {'2025-11':160,'2025-12':200,'2026-01':120}  # 人均月出勤小时
PT_RATE = 22              # 元/小时
# 加班批准（HC-06）：dept/role -> (hc, hours_per_month, months)
OT_PLAN = [
 ('客服中心','客服专员',12,16,['2025-11','2025-12']),
 ('客服中心','客服组长',3,8,['2025-11','2025-12']),
]
# 大促奖池（HC-07）：dept -> (pool, {month: share})
BONUS = {
 '商品中心':(60000,{'2025-11':0.30,'2025-12':0.40,'2026-01':0.30}),
 '供应链中心':(80000,{'2025-11':0.30,'2025-12':0.40,'2026-01':0.30}),
 '品牌营销中心':(50000,{'2025-11':0.30,'2025-12':0.40,'2026-01':0.30}),
 '海外运营中心':(90000,{'2025-11':0.30,'2025-12':0.40,'2026-01':0.30}),
 '财务法务部':(20000,{'2025-11':0.30,'2025-12':0.40,'2026-01':0.30}),
 '客服中心':(40000,{'2025-11':0.30,'2025-12':0.40,'2026-01':0.30}),
 '门店运营':(10000,{'2025-11':0.30,'2025-12':0.40,'2026-01':0.30}),
}
# 招聘培训摊销（HC-08）
NEW_HIRE = {'count':6,'one_time':5000,'months':6,'start':'2025-11'}  # 每人5000=招聘3000+培训2000
# GMV预测（附件05，CNY万元） channel -> {month: 万元}
GMV = {
 'Amazon US':[460,720,330],
 'Amazon EU':[280,430,190],
 'Shopify US':[180,260,120],
 'TikTok Shop US':[110,170,70],
 'Mercado Libre MX':[28,45,18],
 '天猫国际/京东国际':[130,200,90],
}

# ============ 成本计算 ============
# 国内正式月成本/人 = 月薪×(1+0.35)+福利费 ; 海外 = 月薪原币×汇率×1.15
def cn_person_cost(salary, welfare):
    return salary*(1+CN_RATE)+welfare

CN_MONTHLY = {}   # dept -> 月成本（正式国内）
for dept,role,hc,sal,wel in CN_STAFF:
    CN_MONTHLY[dept] = CN_MONTHLY.get(dept,0) + hc*cn_person_cost(sal,wel)
OS_MONTHLY = {}
for dept,role,hc,sal,cur in OS_STAFF:
    OS_MONTHLY[dept] = OS_MONTHLY.get(dept,0) + hc*sal*FX[cur]*OS_FACTOR

FORMAL_MONTHLY = sum(CN_MONTHLY.values()) + sum(OS_MONTHLY.values())

def outsource_cost(m):
    c = OUTSOURCE_REG*OUTSOURCE_REG_PRICE
    if m in ('2025-11','2025-12'):
        c += OUTSOURCE_SURGE*OUTSOURCE_SURGE_PRICE
    return c

def pt_cost(m):
    return PT_STAFF*PT_HOURS[m]*PT_RATE

def ot_cost(m):
    total=0.0
    for dept,role,hc,hours,months in OT_PLAN:
        if m not in months: continue
        # 找该岗位月薪
        sal = next(s for d,r,h,s,w in CN_STAFF if d==dept and r==role)
        per = sal/174*1.5*hours
        total += hc*per
    return total

def bonus_cost(m):
    return sum(pool*share[m] for pool,share in BONUS.values())

def amort_cost():
    return NEW_HIRE['count']*NEW_HIRE['one_time']/NEW_HIRE['months']  # 每月摊销

MONTHLY = {}
for i,m in enumerate(MONTHS):
    gmv = sum(v[i] for v in GMV.values())*10000  # 元
    comp = {
        '正式员工(国内+海外)': FORMAL_MONTHLY,
        '外包客服坐席': outsource_cost(m),
        '兼职门店导购': pt_cost(m),
        '加班费': ot_cost(m),
        '绩效与大促奖': bonus_cost(m),
        '招聘培训摊销': amort_cost(),
    }
    total = sum(comp.values())
    MONTHLY[m] = {'items':comp,'total':total,'gmv':gmv,'ratio':total/gmv}

TOTAL_3M = sum(MONTHLY[m]['total'] for m in MONTHS)

print('=== 成本测算 ===')
for m in MONTHS:
    d=MONTHLY[m]
    print(m, 'total=%.2f'%d['total'], 'gmv=%.0f'%d['gmv'], 'ratio=%.4f'%d['ratio'])
    for k,v in d['items'].items(): print('   ',k,'%.2f'%v)
print('3M total=%.2f'%TOTAL_3M)
print('FORMAL_MONTHLY=%.2f'%FORMAL_MONTHLY, 'CN=',sum(CN_MONTHLY.values()),'OS=',sum(OS_MONTHLY.values()))
print('ot per month:', [round(ot_cost(m),2) for m in MONTHS])

# ============ 附件01 人力成本测算规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='测算规则'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 人力成本测算规则与费率标准（HC-01~HC-10，2025-10-31版）')
put_table(ws,r,['规则编号','规则名称','规则内容'],
 [['HC-01','月度人力成本构成','月度人力成本=Σ部门[编制数×(月薪×(1+单位社保公积金率)+月均福利费)]+绩效与大促奖当月计提+外包服务费+兼职工时费+加班费+招聘培训摊销；分部门、分用工类型分别计算后加总'],
  ['HC-02','国内社保公积金单位部分','国内正式员工（杭州）单位社保公积金合计费率=35.0%：养老保险16.0%+医疗保险8.5%+失业保险0.5%+工伤保险0.3%+生育保险0.7%+住房公积金9.0%；个人部分不计入公司成本'],
  ['HC-03','海外远程员工成本','北美/欧洲远程正式员工不适用中国社保；成本=月薪(原币)×汇率×1.15，系数1.15覆盖福利、设备补贴与当地合规成本'],
  ['HC-04','外包客服坐席计费','外包坐席按"人/月"包月价计费，已含外包公司管理费5%；常规坐席与大促加席单价不同（附件04费率卡）；编制数=当月在册坐席数'],
  ['HC-05','兼职用工计费','兼职导购成本=时薪×月出勤小时数；不适用社保公积金与加班费；出勤小时见附件03'],
  ['HC-06','加班费计算','国内正式员工加班费=月薪÷174×1.5×批准加班小时；计薪工时174h=21.75天×8h；仅对附件03批准的部门×月份×人均小时生效；外包、兼职、海外员工不适用'],
  ['HC-07','绩效与大促奖','Q4大促奖池按部门分配（附件03），按30%/40%/30%分11月/12月/1月计提，发放当月计入成本'],
  ['HC-08','招聘培训摊销','新入职正式员工一次性成本=招聘费¥3,000+入职培训¥2,000=¥5,000/人，按6个月自入职当月起直线摊销；测算期内按实际在摊月数计入'],
  ['HC-09','汇率口径','USD/CNY=7.10、EUR/CNY=7.80、GBP/CNY=9.30（2025-10月均值，财务部确认）；测算期内汇率恒定'],
  ['HC-10','成本率分母','人力成本率=当月人力成本合计÷当月GMV(折合CNY)；GMV为财务确认口径见附件05，按渠道汇总为全公司口径']],
 widths=[10,20,100])
wb.save(os.path.join(ATT,'附件01_人力成本测算规则与费率标准.xlsx'))

# ============ 附件02 组织编制与薪酬基线 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='编制与薪酬基线'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 组织编制与薪酬基线（2025-10-31快照，正式员工83人）')
hdr=['部门','岗位','编制(人)','用工性质','雇佣地','月薪','币种','单位社保公积金率','月均福利费(元/人)','备注']
rows=[]
for dept,role,hc,sal,wel in CN_STAFF:
    rows.append([dept,role,hc,'正式','杭州',sal,'CNY','35.0%',wel,''])
for dept,role,hc,sal,cur in OS_STAFF:
    rows.append([dept,role,hc,'正式','北美远程' if cur=='USD' else '欧洲远程',sal,cur,'不适用(海外)', '—','福利系数1.15见HC-03'])
r2=put_table(ws,r,hdr,rows,widths=[14,20,9,9,11,10,7,14,13,20])
ws.cell(r2+1,1,'国内正式员工合计73人；海外远程正式员工合计10人；正式员工总计83人。外包客服坐席30人（常规）另见附件04，大促期+50人见附件03；兼职门店导购8人见附件03。').font=NOTE_FONT
ws2=wb.create_sheet('部门汇总')
r3=sheet_title(ws2,'棉朵BloomBaby · 附件02补充 · 部门编制汇总')
dept_hc={}
for dept,role,hc,sal,wel in CN_STAFF: dept_hc[dept]=dept_hc.get(dept,0)+hc
for dept,role,hc,sal,cur in OS_STAFF: dept_hc[dept]=dept_hc.get(dept,0)+hc
put_table(ws2,r3,['部门','正式编制(人)','其中海外远程','主要职责'],
 [[d,dept_hc[d],sum(h for dd,r,h,s,c in OS_STAFF if dd==d),
   {'商品中心':'选品/刊登/类目运营','供应链中心':'采购/仓储/物流','品牌营销中心':'内容/达人/品牌','海外运营中心':'分站点运营','财务法务部':'核算/资金/合规','客服中心':'国内外客服组','门店运营':'体验店店长'}[d]]
  for d in ['商品中心','供应链中心','品牌营销中心','海外运营中心','财务法务部','客服中心','门店运营']],
 widths=[14,13,12,40])
wb.save(os.path.join(ATT,'附件02_组织编制与薪酬基线.xlsx'))

# ============ 附件03 Q4编制方案与用工计划 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='月度编制方案'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 Q4编制方案与用工计划（2025-11~2026-01）')
ws.cell(r,1,'一、月度在册编制').font=Font(bold=True); r+=1
put_table(ws,r,['月份','正式员工(人)','外包常规坐席(人)','外包大促加席(人)','外包坐席合计(人)','兼职导购(人)','兼职人均出勤小时'],
 [['2025-11',83,30,50,80,8,160],
  ['2025-12',83,30,50,80,8,200],
  ['2026-01',83,30,0,30,8,120]],
 widths=[10,12,14,14,14,12,14]); r+=6
ws.cell(r,1,'二、加班批准（HC-06，仅国内正式员工、仅批准范围）').font=Font(bold=True); r+=1
put_table(ws,r,['部门','岗位','人数','人均批准加班小时/月','批准月份','说明'],
 [['客服中心','客服专员',12,16,'2025-11、2025-12','双11与黑五圣诞客服高峰'],
  ['客服中心','客服组长',3,8,'2025-11、2025-12','排班协调与质检加班']],
 widths=[12,12,8,16,16,40]); r+=5
ws.cell(r,1,'三、绩效与大促奖发放计划（HC-07）').font=Font(bold=True); r+=1
put_table(ws,r,['部门','Q4奖池(元)','2025-11计提','2025-12计提','2026-01计提','发放说明'],
 [[d,BONUS[d][0],round(BONUS[d][0]*BONUS[d][1]['2025-11']),round(BONUS[d][0]*BONUS[d][1]['2025-12']),round(BONUS[d][0]*BONUS[d][1]['2026-01']),'按30%/40%/30%分月计提']
  for d in BONUS],
 widths=[14,12,12,12,12,34]); r+=9
ws.cell(r,1,'四、新入职与摊销（HC-08）').font=Font(bold=True); r+=1
put_table(ws,r,['项目','数值','说明'],
 [['2025-11-01新入职正式员工','6人','商品运营2人+供应链专员4人，编制已含，月薪按全月计'],
  ['每人一次性成本','¥5,000','招聘费¥3,000+入职培训¥2,000'],
  ['摊销期','6个月','自2025-11起直线摊销'],
  ['测算期月摊销额','¥5,000','30,000÷6；11/12/1月各摊1个月']],
 widths=[26,12,80])
wb.save(os.path.join(ATT,'附件03_Q4编制方案与用工计划.xlsx'))

# ============ 附件04 外包与兼职费率卡 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='费率卡'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 外包与兼职用工费率卡（2025-10-31版）')
put_table(ws,r,['用工类型','计费单位','单价','适用期间','说明'],
 [['外包客服坐席-常规','人/月','¥10,800','2025-11~2026-01全期','含外包公司管理费5%；8小时双班制排班由外包方负责'],
  ['外包客服坐席-大促加席','人/月','¥12,600','仅2025-11、2025-12','双11+黑五圣诞增援价；1月自动回落常规编制'],
  ['兼职门店导购','小时','¥22/小时','按附件03出勤小时','上海/成都两店统一时薪；导购每周≤5天、每日1班'],
  ['加班费','小时','月薪÷174×1.5','仅附件03批准范围','国内正式员工法定加班费率1.5倍；详见HC-06']],
 widths=[22,10,16,20,70])
wb.save(os.path.join(ATT,'附件04_外包与兼职费率卡.xlsx'))

# ============ 附件05 Q4月度GMV预测 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='GMV预测'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 Q4月度GMV预测（财务确认口径，折合CNY万元）')
hdr=['渠道','2025-11(万元)','2025-12(万元)','2026-01(万元)','说明']
gmv_rows=[]
for ch,vals in GMV.items():
    gmv_rows.append([ch,vals[0],vals[1],vals[2],{'Amazon US':'FBA+VC自营','Amazon EU':'DE/UK站合计','Shopify US':'独立站美元结算','TikTok Shop US':'达人直播+短视频','Mercado Libre MX':'墨西哥站','天猫国际/京东国际':'跨境入仓'}[ch]])
gmv_rows.append(['合计',sum(v[0] for v in GMV.values()),sum(v[1] for v in GMV.values()),sum(v[2] for v in GMV.values()),'与财务月报口径一致，已折合CNY'])
put_table(ws,r,hdr,gmv_rows,widths=[20,13,13,13,34])
ws.cell(r+8,1,'口径：GMV为含税成交口径，已扣除退款；各币种按2025-10均值汇率折CNY（HC-09）；12月含双11尾声+黑五+圣诞，1月为年货节前平稳期。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件05_Q4月度GMV预测.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
# Sheet1 成本测算总览
ws=wb.active; ws.title='成本测算总览'
r=sheet_title(ws,'棉朵BloomBaby · Q4零售人力成本测算报告（2025-11~2026-01，基准日2025-11-01）')
# 长表：月份×科目
ov=[]
for m in MONTHS:
    d=MONTHLY[m]
    for k,v in d['items'].items():
        ov.append([m,k,'%.2f'%v])
    ov.append([m,'人力成本合计','%.2f'%d['total']])
    ov.append([m,'当月GMV(折CNY,元)','%.0f'%d['gmv']])
    ov.append([m,'人力成本率','%.2f%%'%(d['ratio']*100)])
r_end=put_table(ws,r+1,['月份','成本科目','金额(元)'],ov,widths=[12,26,16])
ws.cell(r_end+2,1,'三个月合计人力成本=%.2f元；分月合计：11月%.2f / 12月%.2f / 1月%.2f。'%(TOTAL_3M,MONTHLY['2025-11']['total'],MONTHLY['2025-12']['total'],MONTHLY['2026-01']['total'])).font=TITLE_FONT

# Sheet2 分部门明细
ws=wb.create_sheet('分部门成本明细')
r=sheet_title(ws,'棉朵BloomBaby · 分部门月度人力成本明细（正式员工部分）')
det=[]
for dept in ['商品中心','供应链中心','品牌营销中心','海外运营中心','财务法务部','客服中心','门店运营']:
    cn=CN_MONTHLY.get(dept,0); os_=OS_MONTHLY.get(dept,0)
    det.append([dept,'国内正式','%.2f'%cn,'海外远程','%.2f'%os_,'合计/月','%.2f'%(cn+os_)])
put_table(ws,r,['部门','成本构成','金额(元/月)','成本构成','金额(元/月)','小计','金额(元/月)'],det,widths=[14,12,14,12,14,10,14])
# 岗位级明细
r2=r+len(det)+3
ws.cell(r2,1,'岗位级明细（国内正式=编制×(月薪×1.35+福利费)；海外远程=编制×月薪原币×汇率×1.15）').font=NOTE_FONT
hdr2=['部门','岗位','编制','月薪','币种','雇佣地','月成本(元)']
rows2=[]
for dept,role,hc,sal,wel in CN_STAFF:
    rows2.append([dept,role,hc,sal,'CNY','杭州','%.2f'%(hc*cn_person_cost(sal,wel))])
for dept,role,hc,sal,cur in OS_STAFF:
    rows2.append([dept,role,hc,sal,cur,'北美远程' if cur=='USD' else '欧洲远程','%.2f'%(hc*sal*FX[cur]*OS_FACTOR)])
put_table(ws,r2+1,hdr2,rows2,widths=[14,20,8,10,7,12,14])

# Sheet3 计费规则核对
ws=wb.create_sheet('计费规则核对')
r=sheet_title(ws,'棉朵BloomBaby · 用工类型计费规则核对（HC-02~HC-08）')
put_table(ws,r,['用工类型','规则','2025-11','2025-12','2026-01','合计(元)'],
 [['外包常规坐席30人','30×¥10,800','324,000.00','324,000.00','324,000.00','972,000.00'],
  ['外包大促加席50人','50×¥12,600(仅11-12月)','630,000.00','630,000.00','0.00','1,260,000.00'],
  ['兼职导购8人','8人×出勤小时×¥22/h','28,160.00','35,200.00','21,120.00','84,480.00'],
  ['加班费','客服专员12人×16h+组长3人×8h,月薪÷174×1.5(仅11-12月)','19,117.24','19,117.24','0.00','38,234.48'],
  ['绩效与大促奖','奖池按30%/40%/30%分月计提','105,000.00','140,000.00','105,000.00','350,000.00'],
  ['招聘培训摊销','6人×¥5,000÷6月×3个月','5,000.00','5,000.00','5,000.00','15,000.00']],
 widths=[18,52,14,14,14,14])

# Sheet4 结论与建议
ws=wb.create_sheet('结论与建议')
r=sheet_title(ws,'棉朵BloomBaby · 测算结论与预算建议')
texts=[
 '一、测算总览',
 '2025-11~2026-01三个月零售人力成本合计10,268,974.48元：11月3,627,697.24元、12月3,669,737.24元、1月2,971,540.00元。正式员工83人月均成本2,516,420.00元，三个月合计占比73.5%；弹性用工（外包+兼职+加班）占26.5%。',
 '二、人力成本率分析（分母=当月GMV折CNY，附件05）',
 '11月：3,627,697.24÷11,880,000=30.5%；12月：3,669,737.24÷18,250,000=20.1%；1月：2,971,540.00÷8,180,000=36.3%。12月大促GMV拉高分母使成本率最低；1月为年货节前平稳期GMV回落而固定人力成本刚性，成本率升至36.3%，为三个月最高。',
 '三、成本结构要点',
 '①正式员工成本中，国内73人月薪合计1,397,600元，按HC-02费率35%及福利费后为1,934,060元/月；海外远程10人折CNY月薪506,400元×1.15=582,360元/月。②外包坐席弹性显著：11-12月在册80人（常规30+加席50）月费954,000元，1月回落至30人324,000元，三个月节省630,000元。③加班费仅批准客服团队11-12月，合计38,234.48元，控制在批准范围内。④大促奖池35万元按30/40/30分月计提，与GMV高峰（12月）匹配。',
 '四、预算建议',
 '1. Q4人力成本预算建议按10,268,974.48元申报，其中12月3,669,737.24元为峰值月；2. 1月成本率36.3%显著高于12月，建议年货节（2026-01-10~02-17）前评估外包坐席保留量与兼职出勤计划，避免低谷期人力冗余；3. 海外远程编制10人成本占正式员工23.1%，欧洲站放量（2025-Q3起）后建议Q1复核欧洲编制缺口；4. 新入职6人摊销已含入测算，入职培训效果建议Q1跟踪。',
 '五、口径提示',
 '本测算为全员人工成本口径（含商品/供应链/品牌/财务等支持部门），非仅一线客服成本；汇率按2025-10均值恒定；GMV分母为财务确认含税口径。',
]
for i,t in enumerate(texts):
    c=ws.cell(r+i,1,t); c.font=TITLE_FONT if i in (0,2,4,7,10) else NOTE_FONT; c.alignment=WRAP
    ws.merge_cells(start_row=r+i,start_column=1,end_row=r+i,end_column=7)
    ws.row_dimensions[r+i].height=30 if len(t)>80 else 20

# Sheet5 口径说明
ws=wb.create_sheet('口径说明')
r=sheet_title(ws,'棉朵BloomBaby · 测算口径说明')
put_table(ws,r,['口径项','说明'],
 [['成本构成','HC-01：月薪×(1+社保35%)+福利费+绩效奖+外包+兼职+加班+摊销，分部门分用工类型加总'],
  ['国内社保','HC-02：单位部分合计35.0%（养老16+医疗8.5+失业0.5+工伤0.3+生育0.7+公积金9），个人部分不计'],
  ['海外远程','HC-03：月薪原币×汇率(USD7.10/EUR7.80)×1.15福利系数'],
  ['外包坐席','HC-04+附件04：常规30人×¥10,800全期；大促加席50人×¥12,600仅11-12月'],
  ['兼职导购','HC-05：8人×出勤小时(160/200/120h)×¥22/h'],
  ['加班费','HC-06：仅客服专员12人16h+组长3人8h，11-12月；月薪÷174×1.5'],
  ['大促奖','HC-07：奖池35万按30%/40%/30%分11/12/1月计提'],
  ['摊销','HC-08：6名新员工×¥5,000÷6月，自11月起每月摊¥5,000'],
  ['人力成本率','HC-10：当月人力成本÷当月GMV(折CNY)；GMV合计11月1,188万/12月1,825万/1月818万元'],
  ['测算边界','全员人工成本口径；汇率恒定；编制为月末在册口径；新入职月薪按全月计']],
 widths=[14,110])
wb.save(os.path.join(DEL,'Q4零售人力成本测算报告.xlsx'))

# ============ derived.json ============
derived={
 'monthly':{m:{'total':round(MONTHLY[m]['total'],2),'gmv':MONTHLY[m]['gmv'],'ratio':round(MONTHLY[m]['ratio'],6),
               'items':{k:round(v,2) for k,v in MONTHLY[m]['items'].items()}} for m in MONTHS},
 'total_3m':round(TOTAL_3M,2),
 'formal_monthly':round(FORMAL_MONTHLY,2),
 'cn_monthly':{k:round(v,2) for k,v in CN_MONTHLY.items()},
 'os_monthly':{k:round(v,2) for k,v in OS_MONTHLY.items()},
 'ot_monthly':[round(ot_cost(m),2) for m in MONTHS],
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
