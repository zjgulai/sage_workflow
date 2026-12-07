#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055989314588459 · 组织与零售人力规划工作流/预测零售人力需求
场景：棉朵BloomBaby 2026年度零售条线人力需求预测。零售条线=跨境电商运营(ECOM)
+门店零售(STORE)+客服售后(CS)。以2026年月度订单预测为驱动，按劳动生产率系数
折算各职能FTE需求，对照编制现状输出缺口与招聘/弹性用工计划。
基准日2025-11-01；订单预测覆盖2026-01~12（含2026Q2东南亚SEA-TH/VN上线爬坡）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave81_common as W
import wave73_common as W73
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
style_sheet = W.style_sheet

HDR_FILL=PatternFill('solid',fgColor='1F4E79'); HDR_FONT=Font(color='FFFFFF',bold=True,size=10)
TITLE_FONT=Font(bold=True,size=12,color='1F4E79'); NOTE_FONT=Font(size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
GAP_FILL=PatternFill('solid',fgColor='F8CBAD'); OK_FILL=PatternFill('solid',fgColor='E2EFDA'); WARN_FILL=PatternFill('solid',fgColor='FFF2CC')

def sheet_title(ws,text,note='口径说明：订单=成交订单量(单)；FTE=全职当量；预测期2026-01~12；测算以附件01~05为准。'):
    ws.cell(1,1,text).font=TITLE_FONT
    ws.cell(2,1,note).font=NOTE_FONT
    return 4

def put_table(ws,r0,headers,rows,widths=None,fill_col=None,fill_fn=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if fill_col is not None and j==fill_col and fill_fn:
                f=fill_fn(row)
                if f: c.fill=f
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

def put_kv(ws,r0,rows,widths=(28,112)):
    for i,(k,v) in enumerate(rows):
        c1=ws.cell(r0+i,1,k); c1.border=THIN; c1.font=Font(bold=True); c1.alignment=WRAP
        c2=ws.cell(r0+i,2,v); c2.border=THIN; c2.alignment=WRAP
    ws.column_dimensions['A'].width=widths[0]; ws.column_dimensions['B'].width=widths[1]
    return r0+len(rows)

# ============================================================
# 测算规则常量（写入附件04）
# ============================================================
ECOM_CAP=700      # ECOM人均月订单承接量(单/月/人)
CS_RATE=0.20      # CS工单触达率=订单量×20%
CS_CAP=220        # CS人均月工单处理量(单/月/人)
# 编制现状（附件01/05）
CUR={'ECOM':26,'STORE':40,'CS':18}   # 在编FTE；CS另有Q4外包弹性50人
# 2026各渠道年增长率g26（附件03假设）
G26={'AMZ-US':0.010,'AMZ-EU':0.025,'DTC':0.020,'TT':0.055,'ML':0.020,'TM':0.006}
# SEA新渠道：2026Q2上线，月度订单爬坡（附件03假设，单）
SEA={
 'SEA-TH':dict(name='泰国站(SEA-TH)',aov=180,cny_usd=0.028, ramp={4:300,5:450,6:600,7:750,8:900,9:1050,10:1200,11:1500,12:1800}),
 'SEA-VN':dict(name='越南站(SEA-VN)',aov=150,cny_usd=0.040, ramp={4:200,5:350,6:500,7:650,8:800,9:950,10:1100,11:1400,12:1700}),
}
M26=[f'2026-{m:02d}' for m in range(1,13)]

def season(m,s11,s12):
    mm=int(m[-2:]); return s11 if mm==11 else (s12 if mm==12 else 1.0)

# ============================================================
# 2026订单预测：沿用wave73复利模型外推（g24→g25→g26）
# ============================================================
def forecast_orders():
    months=[f'2024-{m:02d}' for m in range(1,13)]+[f'2025-{m:02d}' for m in range(1,13)]+M26
    fc={}   # (ch,month)->orders
    for ch,cfg in W73.CHANNELS.items():
        val=cfg['base']
        for i,mo in enumerate(months):
            yr=int(mo[:4]); g=cfg['g24'] if yr==2024 else (cfg['g25'] if yr==2025 else G26[ch])
            noise=1.0+(0.012 if i%3==0 else (-0.010 if i%3==1 else 0.0))
            val=val*(1+g)*noise*season(mo,cfg['s11'],cfg['s12'])
            rev_local=round(val/10)*10
            orders=int(round(rev_local/cfg['aov']))
            if mo in M26:
                fc[(ch,mo)]=orders
    # SEA ramp orders (2026Q2上线)
    for ch,cfg in SEA.items():
        for mo in M26:
            m=int(mo[-2:]); fc[(ch,mo)]=cfg['ramp'].get(m,0)
    return fc

FC=forecast_orders()
# 月度订单合计（全部渠道含SEA）
mo_orders=defaultdict(int)
for (ch,mo),o in FC.items(): mo_orders[mo]+=o

# ============================================================
# 人力需求测算
# ============================================================
def fte_demand(orders):
    ecom=math.ceil(orders/ECOM_CAP)
    cs=math.ceil(orders*CS_RATE/CS_CAP)
    return ecom,cs

monthly=[]   # (month,total_orders,ecom,cs)
for mo in M26:
    o=mo_orders[mo]; e,c=fte_demand(o)
    monthly.append((mo,o,e,c))

# 汇总统计
tot_orders=sum(o for _,o,_,_ in monthly)
avg_orders=tot_orders/12
ecom_list=[e for _,_,e,_ in monthly]; cs_list=[c for _,_,_,c in monthly]
avg_ecom=sum(ecom_list)/12; avg_cs=sum(cs_list)/12
peak=max(monthly,key=lambda x:x[1]); peak_ecom=max(ecom_list); peak_cs=max(cs_list)
# 基准月=非大促常态月（1-10月）均值
base_orders=sum(o for mo,o,_,_ in monthly if int(mo[-2:])<=10)/10
base_ecom=sum(e for mo,_,e,_ in monthly if int(mo[-2:])<=10)/10
base_cs=sum(c for mo,_,_,c in monthly if int(mo[-2:])<=10)/10
# 永久编制需求≈基准月需求上限（取常态月90分位≈max常态月）
perm_ecom=max(e for mo,_,e,_ in monthly if int(mo[-2:])<=10)
perm_cs=max(c for mo,_,_,c in monthly if int(mo[-2:])<=10)
# 峰值弹性缺口
flex_ecom=peak_ecom-perm_ecom; flex_cs=peak_cs-perm_cs
print('2026月度:')
for mo,o,e,c in monthly: print(' ',mo,'orders',o,'ECOM',e,'CS',c)
print(f"年订单{tot_orders} 月均{avg_orders:.0f} | ECOM基准{base_ecom:.1f}/峰值{peak_ecom} 永久{perm_ecom} 弹性{flex_ecom} | CS基准{base_cs:.1f}/峰值{peak_cs} 永久{perm_cs} 弹性{flex_cs}")
print('编制现状',CUR)

# ============================================================
# 附件01 零售条线职能与编制现状
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='零售条线职能与编制'; r=sheet_title(ws,'附件01 零售条线职能与编制现状（基准2025-10）')
rows=[
 ['ECOM','跨境电商运营','Amazon US/EU、独立站、TikTok Shop、Mercado Libre、天猫国际/京东国际的运营与商品管理',CUR['ECOM'],'订单驱动：月订单量÷人均月承接量',26],
 ['STORE','门店零售','国内2家直营体验店(SH/CD)+北美3家品牌合作店(LA/NY/SEA)派驻团队',CUR['STORE'],'门店数驱动：固定编制（2026无新店）',40],
 ['CS','客服售后','全渠道客户咨询/工单/退换货客服（在编+Q4外包弹性）',CUR['CS'],'订单驱动：月订单量×触达率÷人均月工单量；超编部分外包',18],
]
r=put_table(ws,r,['职能代码','职能名称','覆盖范围','在编FTE','需求驱动方式','备注'],rows,widths=[9,14,52,9,40,20])
r+=2; ws.cell(r,1,'说明').font=Font(bold=True); r+=1
for n in ['1. 零售条线=ECOM+STORE+CS三大职能，为公司零售相关用工盘子；在编FTE合计'+str(sum(CUR.values()))+'人。',
          '2. CS客服另有Q4大促外包弹性用工（2025Q4约50人），属季节性用工不计入在编FTE。',
          '3. STORE门店团队2026年无新增门店计划，人力需求按固定编制口径，随门店客流波动由排班消化。',
          '4. 订单/GMV等经营数据见附件02历史月度与附件03预测；测算规则见附件04。']:
    ws.cell(r,1,n).font=NOTE_FONT; r+=1
wb.save(os.path.join(ATT,'附件01_零售条线职能与编制现状.xlsx'))

# ============================================================
# 附件02 历史月度经营数据
# ============================================================
hist=defaultdict(lambda:{'orders':0,'gmv':0.0,'rev':0.0})
for r0 in W.MONTHLY:
    hist[r0['month']]['orders']+=r0['orders']; hist[r0['month']]['gmv']+=r0['gmv_usd']; hist[r0['month']]['rev']+=r0['rev_usd']
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史月度经营汇总'; r=sheet_title(ws,'附件02 全渠道月度经营汇总（2024-01~2025-10，6渠道合计）')
rows=[]
for mo in sorted(hist):
    h=hist[mo]; rows.append([mo,h['orders'],round(h['gmv']),round(h['rev'])])
put_table(ws,r,['月份','订单量(单)','GMV(USD)','营收(USD)'],rows,widths=[10,12,14,14])
# 分渠道 sheet
ws2=wb.create_sheet('分渠道月度订单')
ws2.cell(1,1,'分渠道月度订单量（2024-01~2025-10）').font=TITLE_FONT
ws2.cell(2,1,'口径：各渠道当月成交订单量合计；SEA-TH/VN为2026新开渠道无历史数据。').font=NOTE_FONT
r=4
chorder=W73.CH_ORDER
put_table(ws2,r,['月份']+chorder+['合计'],
          [[mo]+[next(rr['orders'] for rr in W.MONTHLY if rr['month']==mo and rr['ch']==ch) for ch in chorder]+[hist[mo]['orders']] for mo in sorted(hist)],
          widths=[10]+[11]*7)
wb.save(os.path.join(ATT,'附件02_历史月度经营数据.xlsx'))

# ============================================================
# 附件03 2026订单预测
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='2026订单预测'; r=sheet_title(ws,'附件03 2026年度分渠道订单预测（2026-01~12）')
rows=[]
for mo in M26:
    row=[mo]
    for ch in chorder: row.append(FC[(ch,mo)])
    for ch in SEA: row.append(FC[(ch,mo)])
    row.append(mo_orders[mo]); rows.append(row)
r=put_table(ws,r,['月份']+chorder+['SEA-TH','SEA-VN','合计'],rows,widths=[10]+[10]*8)
r+=2; ws.cell(r,1,'预测假设说明').font=Font(bold=True); r+=1
assume=[
 '1. 现有6渠道沿用经营复利模型外推：2024=g24、2025=g25、2026=g26（年增长率见下表），叠加确定性噪声与11/12月大促季节系数。',
 '2. 2026年增长率g26：AMZ-US 1.0%、AMZ-EU 2.5%、独立站 2.0%、TikTok Shop 5.5%、Mercado Libre 2.0%、天猫国际 0.6%。',
 '3. 东南亚扩张：SEA-TH泰国站与SEA-VN越南站于2026Q2(4月)上线，按月度订单爬坡表给出（1-3月=0）。',
 '4. 大促季节系数沿用各渠道历史s11(11月)/s12(12月)；SEA按爬坡表内含大促抬升。',
 '5. 本表订单为预测输入，零售人力需求由附件04规则据此折算。',
]
for a in assume: ws.cell(r,1,a).font=NOTE_FONT; r+=1
# g26表
r+=1; ws.cell(r,1,'2026渠道年增长率g26').font=Font(bold=True); r+=1
for ch in chorder:
    ws.cell(r,1,ch).border=THIN; ws.cell(r,2,f'{G26[ch]*100:.1f}%').border=THIN; r+=1
wb.save(os.path.join(ATT,'附件03_2026订单预测.xlsx'))

# ============================================================
# 附件04 人力需求测算规则
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='人力需求测算规则'; r=sheet_title(ws,'附件04 零售人力需求测算规则')
rows=[
 ['M1','测算范围','零售条线=ECOM跨境电商运营+STORE门店零售+CS客服售后；以月度订单量为核心驱动','范围'],
 ['M2','ECOM需求','ECOM月FTE=ceil(月订单量÷700单/月/人)；人均月承接量=700单(覆盖listing/定价/广告/订单运营协同)','ECOM测算'],
 ['M3','CS需求','CS月FTE=ceil(月订单量×20%÷220单/月/人)；触达率20%(咨询/退换/投诉/评价)、人均月工单220单','CS测算'],
 ['M4','STORE需求','STORE月FTE=编制现状固定值(2026无新店)，不随订单波动；门店内排班由门店人力供给计划另行消化','STORE测算'],
 ['M5','编制现状','ECOM26人、STORE40人、CS18人在编；CS另有Q4外包弹性用工约50人(季节性不计在编)','基准'],
 ['M6','基准月定义','常态月=1-10月(非大促)；基准需求=常态月需求最大值，用于永久编制测算','口径'],
 ['M7','永久编制需求','各职能永久编制需求=常态月(1-10月)FTE需求最大值','编制'],
 ['M8','峰值弹性需求','大促月(11/12月)FTE需求-永久编制需求=弹性缺口，由临时工/外包/加班补足','弹性'],
 ['M9','招聘测算','永久编制缺口=永久编制需求-在编FTE；>0需在2026年内招聘到位','招聘'],
 ['M10','外包阈值','CS弹性缺口优先外包(历史Q4外包50人验证可行)；ECOM弹性缺口用兼职/临时运营','弹性'],
 ['M11','成本约束','兼职/临时时薪上限、全职按岗位带宽、大促加班1.5倍(同附件04成本口径)','成本'],
 ['M12','数据来源','订单预测见附件03、历史见附件02、编制见附件01；所有FTE可由订单÷系数复算','溯源'],
]
put_table(ws,r,['规则编号','事项','内容','适用环节'],rows,widths=[9,14,96,12])
wb.save(os.path.join(ATT,'附件04_人力需求测算规则.xlsx'))

# ============================================================
# 附件05 用工类型与弹性机制
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='用工类型与弹性机制'; r=sheet_title(ws,'附件05 用工类型与弹性机制')
rows=[
 ['全职(FTE)','正编员工','周5天为基准，月度FTE=1.0','长期编制，承担基准月需求','月薪按岗位带宽'],
 ['兼职/临时','按周/按月聘用','折算FTE=出勤天数÷21.75','承担大促弹性缺口(ECOM/CS)','时薪≤¥55/h(国内)/$22/h(北美)'],
 ['外包客服','第三方呼叫中心','按工单量计费','CS大促峰值弹性(2025Q4约50人)','按工单单价，峰值启用'],
 ['大促加班','现有员工加班','加班费1.5倍','小幅弹性缺口(<5FTE)优先加班','需工会/员工代表备案'],
 ['跨职能支援','内部转岗/借调','临时FTE','同城门店↔电商、CS↔ECOM非高峰互借','需主管审批'],
]
put_table(ws,r,['用工类型','定义','FTE折算','适用场景','成本约束'],rows,widths=[14,20,20,40,34])
wb.save(os.path.join(ATT,'附件05_用工类型与弹性机制.xlsx'))

# ============================================================
# 交付物：零售人力需求预测报告
# ============================================================
wb=openpyxl.Workbook()
# Sheet1 月度订单与人力需求
ws=wb.active; ws.title='月度订单与人力需求'; r=sheet_title(ws,'2026年度月度订单与零售人力需求预测',
    '口径：订单=附件03预测合计；ECOM=ceil(订单÷700)；CS=ceil(订单×20%÷220)；STORE固定40。')
rows=[[mo,o,e,c,CUR['STORE'],e+CUR['STORE']+c] for mo,o,e,c in monthly]
put_table(ws,r,['月份','订单量(单)','ECOM需求(FTE)','CS需求(FTE)','STORE需求(FTE)','零售条线合计(FTE)'],rows,
          widths=[10,12,14,12,14,18],
          fill_col=6,fill_fn=lambda row: GAP_FILL if row[0] in ('2026-11','2026-12') else OK_FILL)
# Sheet2 分职能需求预测
ws2=wb.create_sheet('分职能需求预测')
ws2.cell(1,1,'分职能月度人力需求预测（2026）').font=TITLE_FONT
ws2.cell(2,1,'口径：ECOM/CS随订单量波动；STORE固定；合计=三职能之和。').font=NOTE_FONT
r=4
put_table(ws2,r,['月份','订单量(单)','ECOM需求(FTE)','CS需求(FTE)','STORE需求(FTE)','合计(FTE)'],
          [[mo,o,e,c,CUR['STORE'],e+c+CUR['STORE']] for mo,o,e,c in monthly],
          widths=[10,12,14,12,14,12])
# Sheet3 编制缺口与招聘计划
ws3=wb.create_sheet('编制缺口与招聘计划')
ws3.cell(1,1,'2026零售条线编制缺口与招聘/弹性用工计划').font=TITLE_FONT
ws3.cell(2,1,'口径：永久编制需求=常态月(1-10月)FTE最大值；弹性缺口=峰值月(12月)需求-永久编制需求。').font=NOTE_FONT
r=4
plan=[]
for fn,cur,pem,peakv,avgv in [('ECOM',CUR['ECOM'],perm_ecom,peak_ecom,avg_ecom),
                            ('CS',CUR['CS'],perm_cs,peak_cs,avg_cs),
                            ('STORE',CUR['STORE'],CUR['STORE'],CUR['STORE'],CUR['STORE'])]:
    perm_gap=pem-cur; flex=peakv-pem
    plan.append([fn,cur,pem,perm_gap,peakv,flex,avgv])
r=put_table(ws3,r,['职能','在编FTE','永久编制需求','永久编制缺口','峰值月需求','弹性缺口','年均需求'],plan,
          widths=[10,10,14,14,12,12,12],
          fill_col=4,fill_fn=lambda row: GAP_FILL if row[3]>0 else OK_FILL)
r+=2
ws3.cell(r,1,'招聘与弹性用工建议').font=Font(bold=True); r+=1
sugg=[
 f"1. ECOM：永久编制缺口{perm_ecom-CUR['ECOM']}人→2026年内招聘跨境运营专员{max(0,perm_ecom-CUR['ECOM'])}名；12月峰值弹性缺口{flex_ecom}FTE→以兼职/临时运营+大促加班补足。",
 f"2. CS：永久编制缺口{perm_cs-CUR['CS']}人→招聘客服专员{max(0,perm_cs-CUR['CS'])}名；峰值弹性缺口{flex_cs}FTE→延续外包机制(2025Q4外包50人验证)，按工单量计费。",
 "3. STORE：编制固定40人，2026无新店；门店内高峰排班由《门店人力供给计划》消化，不在本预测增列。",
 "4. 东南亚SEA-TH/VN 2026Q2上线带来增量订单，已计入订单预测并传导至ECOM/CS需求；建议SEA客服前置外包英语/泰语/越南语坐席。",
]
for s in sugg: ws3.cell(r,1,s).font=NOTE_FONT; r+=1
# Sheet4 高峰月与弹性用工
ws4=wb.create_sheet('高峰月与弹性用工')
ws4.cell(1,1,'大促高峰月人力需求分析（2026-11/12）').font=TITLE_FONT
ws4.cell(2,1,'口径：峰值月=订单量最大月(2026-12)；弹性缺口=峰值需求-永久编制需求。').font=NOTE_FONT
r=4
rows=[]
for mo,o,e,c in monthly:
    if mo in ('2026-11','2026-12'):
        rows.append([mo,o,e,c,CUR['STORE'],e+c+CUR['STORE'],max(0,e-perm_ecom)+max(0,c-perm_cs)])
put_table(ws4,r,['月份','订单量(单)','ECOM需求(FTE)','CS需求(FTE)','STORE(FTE)','合计(FTE)','弹性缺口(FTE,ECOM+CS)'],rows,
          widths=[10,12,12,12,10,12,20])
# Sheet5 口径与校验
ws5=wb.create_sheet('口径与校验')
ws5.cell(1,1,'口径与校验').font=TITLE_FONT
r=4
kv=[
 ('预测期','2026-01~2026-12，月度粒度'),
 ('订单来源','附件03 2026分渠道订单预测（含SEA-TH/VN爬坡）'),
 ('ECOM公式','月FTE=ceil(月订单量÷700单/月/人)'),
 ('CS公式','月FTE=ceil(月订单量×20%÷220单/月/人)；触达率20%/人均220单'),
 ('STORE口径','固定编制40FTE，不随订单波动（2026无新店）'),
 ('编制现状','ECOM26/STORE40/CS18在编；CS另Q4外包约50人(季节性)'),
 ('永久编制需求','常态月(1-10月)FTE需求最大值：ECOM%d/CS%d/STORE40'% (perm_ecom,perm_cs)),
 ('峰值月','2026-12订单%s单，ECOM需求%d FTE、CS需求%d FTE'%(f'{peak[1]:,}',peak_ecom,peak_cs)),
 ('永久编制缺口','ECOM %d人、CS %d人（招聘目标）'%(perm_ecom-CUR['ECOM'],perm_cs-CUR['CS'])),
 ('弹性缺口','ECOM %d FTE、CS %d FTE（大促临时/外包）'%(flex_ecom,flex_cs)),
 ('年订单合计',f'{tot_orders:,}单；月均{avg_orders:.0f}单'),
 ('校验-ECOM峰值','12月订单%s÷700=%.1f→ceil=%d'%(f'{mo_orders["2026-12"]:,}',mo_orders['2026-12']/700,peak_ecom)),
 ('校验-CS峰值','12月订单%s×20%%÷220=%.1f→ceil=%d'%(f'{mo_orders["2026-12"]:,}',mo_orders['2026-12']*CS_RATE/CS_CAP,peak_cs)),
]
put_kv(ws5,r,kv)
wb.save(os.path.join(DEL,'零售人力需求预测报告.xlsx'))

# ============================================================
# derived.json
# ============================================================
derived={
 'period':'2026-01~2026-12','eccom_cap':ECOM_CAP,'cs_rate':CS_RATE,'cs_cap':CS_CAP,
 'cur':CUR,'g26':G26,'sea':{k:v['ramp'] for k,v in SEA.items()},
 'monthly':[(mo,o,e,c) for mo,o,e,c in monthly],
 'totals':{'tot_orders':tot_orders,'avg_orders':round(avg_orders),'peak_month':peak[0],'peak_orders':peak[1],
           'peak_ecom':peak_ecom,'peak_cs':peak_cs,'avg_ecom':round(avg_ecom,1),'avg_cs':round(avg_cs,1),
           'base_orders':round(base_orders),'perm_ecom':perm_ecom,'perm_cs':perm_cs,
           'perm_gap_ecom':perm_ecom-CUR['ECOM'],'perm_gap_cs':perm_cs-CUR['CS'],
           'flex_ecom':flex_ecom,'flex_cs':flex_cs,'retail_peak_total':peak_ecom+peak_cs+CUR['STORE']},
 'channel_orders_2026':{ch:{mo:FC[(ch,mo)] for mo in M26} for ch in chorder+list(SEA)},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('derived.json written; deliverable + 5 attachments saved')
