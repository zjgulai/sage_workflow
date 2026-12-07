import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import date
from collections import Counter

base = date(2025, 11, 1)
# (code,name,cat,certs{ISO,CERT,BSCI},qacc,otd,ppm,chg,pen,capD,capV,ncGen,ncMaj,ncNote)
S = [
 ('SUP-21','恒康纸尿裤','纸尿裤NB系列',{'ISO':date(2028,6,30),'CERT':date(2029,3,31),'BSCI':date(2027,3,10)},0,96,800,'无变更','无',50000,50000,0,0,'—'),
 ('SUP-22','恒芯婴童制品','母婴餐具/辅食器具',{'ISO':date(2028,9,30),'CERT':date(2028,12,31),'BSCI':date(2027,6,15)},0,95,1200,'无变更','无',8000,8000,0,0,'—'),
 ('SUP-23','乐蓓奶瓶','奶瓶/喂养',{'ISO':date(2028,4,30),'CERT':date(2028,8,31),'BSCI':date(2027,1,20)},0,88,2100,'无变更','无',12000,12000,1,0,'1一般'),
 ('SUP-24','安途婴儿车','婴儿车BB系列',{'ISO':date(2029,1,31),'CERT':date(2029,5,31),'BSCI':date(2027,9,10)},0,94,600,'无变更','无',4500,4500,0,0,'—'),
 ('SUP-25','康贝床品','床品/床垫',{'ISO':date(2028,7,31),'CERT':date(2028,10,31),'BSCI':date(2027,2,28)},0,93,3200,'无变更','无',8000,8000,1,0,'1一般'),
 ('SUP-26','智学玩具','益智玩具',{'ISO':date(2028,10,31),'CERT':date(2028,12,31),'BSCI':date(2027,8,20)},1,89,1800,'无变更','无',15000,15000,0,0,'—'),
 ('SUP-27','洗护世家','洗护/护理',{'ISO':date(2029,3,31),'CERT':date(2029,6,30),'BSCI':date(2027,11,15)},0,97,900,'无变更','无',10000,10000,0,0,'—'),
 ('SUP-28','辅食大师','辅食电器',{'ISO':date(2028,5,31),'CERT':date(2026,3,31),'BSCI':date(2027,4,30)},1,91,1500,'无变更','无',6000,7320,0,0,'—'),
 ('SUP-29','恒温水具','水具/温奶器',{'ISO':date(2028,12,31),'CERT':date(2029,4,30),'BSCI':date(2027,7,31)},0,92,1100,'未申报','无',9000,9000,1,0,'1一般'),
 ('SUP-30','软语家纺','床品/收纳',{'ISO':date(2028,8,31),'CERT':date(2026,3,1),'BSCI':date(2027,5,31)},0,90.5,3500,'无变更','无',6000,6000,2,0,'2一般'),
 ('SUP-31','视界智能','婴童监控',{'ISO':date(2028,11,30),'CERT':date(2029,1,31),'BSCI':date(2027,10,31)},1,87,2400,'无变更','无',3000,3840,0,0,'—'),
 ('SUP-32','明眸科技','辅食电器/监控',{'ISO':date(2028,3,31),'CERT':date(2026,1,30),'BSCI':date(2027,2,28)},2,90,1900,'无变更','无',3400,3400,2,1,'1一般1重大'),
 ('SUP-33','智联天下','儿童手表/安防',{'ISO':date(2028,5,31),'CERT':date(2028,9,30),'BSCI':date(2027,4,30)},0,82,1600,'无变更','无',4000,4000,1,1,'1重大'),
 ('SUP-34','童颜服饰','婴童服饰',{'ISO':date(2028,6,30),'CERT':date(2028,9,30),'BSCI':date(2027,6,30)},2,84,2800,'无变更','无',20000,20000,0,0,'—'),
 ('SUP-35','安泊睡袋','睡袋/床品',{'ISO':date(2028,7,31),'CERT':date(2025,12,31),'BSCI':date(2027,1,31)},0,91,1300,'无变更','无',7000,9450,1,0,'1一般'),
 ('SUP-36','康尼背带','背带/服饰',{'ISO':date(2025,9,30),'CERT':date(2028,1,31),'BSCI':date(2026,8,31)},0,89,2200,'无变更','无',5000,5000,0,0,'未复审'),
]

def flags_for(t):
    code,name,cat,certs,qacc,otd,ppm,chg,pen,cd,cv,ng,nmj,ncn=t
    e=min(certs.values()); d=(e-base).days
    if d<0: a1=('红',f'{e}已过期({d}天)')
    elif d<=90: a1=('橙',f'{e}剩{d}天≤90')
    elif d<=180: a1=('黄',f'{e}剩{d}天≤180')
    else: a1=('绿',f'{e}剩{d}天>180')
    a2=('橙','实控人变更未申报') if chg=='未申报' else ('绿','无变更/已申报')
    a3=('绿','近12月无行政处罚')
    if qacc==0: a4=('绿','0次')
    else: a4=({1:'黄',2:'橙'}.get(qacc,'红'),f'{qacc}次')
    a5=('橙' if otd<85 else ('黄' if otd<90 else '绿'),f'准时交货率{otd}%')
    dev=abs(cv-cd)/cd*100 if cd else 0
    a6=('橙' if dev>30 else ('黄' if dev>=20 else '绿'),f'产能偏差{dev:.1f}%({cd}vs{cv})')
    if nmj>=1: a7=('橙',ncn)
    elif '未复审' in ncn: a7=('黄','最近审核2024-10有1项一般不符合，2025年度未复审（台账nc按0计）')
    elif ng>=1: a7=('黄',ncn)
    else: a7=('绿','0不符合项')
    a8=('黄' if ppm>3000 else '绿',f'客诉{ppm}PPM')
    return {'AR-01':a1,'AR-02':a2,'AR-03':a3,'AR-04':a4,'AR-05':a5,'AR-06':a6,'AR-07':a7,'AR-08':a8},e,d

rows=[]
for t in S:
    fl,e,d=flags_for(t)
    vals=[fl[k][0] for k in ['AR-01','AR-02','AR-03','AR-04','AR-05','AR-06','AR-07','AR-08']]
    r=vals.count('红'); o=vals.count('橙'); y=vals.count('黄')
    if r>=1: concl='终止合作'
    elif o>=2: concl='暂停合作'
    elif o==1 or y>=3: concl='限期整改'
    else: concl='继续合作'
    watch='关注' if concl=='继续合作' and 1<=y<=2 else ''
    rows.append((t,fl,e,d,r,o,y,concl,watch))

out=openpyxl.Workbook()
hdr=PatternFill('solid',fgColor='D9E1F2'); thin=Border(*[Side(style='thin')]*4)
fillmap={'红':PatternFill('solid',fgColor='F8CBAD'),'橙':PatternFill('solid',fgColor='FCE4D6'),'黄':PatternFill('solid',fgColor='FFF2CC'),'绿':PatternFill('solid',fgColor='C6EFCE')}
conclfill={'终止合作':PatternFill('solid',fgColor='F8CBAD'),'暂停合作':PatternFill('solid',fgColor='FCE4D6'),'限期整改':PatternFill('solid',fgColor='FFF2CC'),'继续合作':PatternFill('solid',fgColor='C6EFCE')}
def ttl(ws,t): ws['A1']=t; ws['A1'].font=Font(bold=True,size=12)
def sh(row):
    for c in row: c.font=Font(bold=True); c.fill=hdr; c.border=thin

# Sheet1 结论总表
ws=out.active; ws.title='复审结论总表'
ttl(ws,'在供供应商2025年度资质复审报告 — 结论总表（SUP-REVIEW-2025，基准日2025-11-01，16家全量）')
ws.append([]); ws.append(['供应商编码','供应商名称','供应品类','AR-01','AR-02','AR-03','AR-04','AR-05','AR-06','AR-07','AR-08','红/橙/黄','综合结论','标记','后续动作'])
sh(ws[3])
action={'终止合作':'终止新订单、清退在库、启动替代寻源；保留质量追溯','暂停合作':'暂停新PO与样品寄送；限期30天(至2025-12-01)提交整改证据，复审通过后恢复','限期整改':'发出整改通知书，限期30天(至2025-12-01)提交整改证据（续证/整改报告/申报补正），逾期升级','继续合作':'维持合作；黄旗1~2项标注关注纳入季度跟踪'}
for t,fl,e,d,r,o,y,concl,watch in rows:
    ws.append([t[0],t[1],t[2]]+[fl[k][0] for k in ['AR-01','AR-02','AR-03','AR-04','AR-05','AR-06','AR-07','AR-08']]+[f'{r}/{o}/{y}',concl,watch or '—',action[concl]])
    row=ws.max_row
    for i,k in enumerate(['AR-01','AR-02','AR-03','AR-04','AR-05','AR-06','AR-07','AR-08']):
        ws.cell(row,4+i).fill=fillmap[fl[k][0]]
    ws.cell(row,13).fill=conclfill[concl]
    for c in ws[row]: c.border=thin
ws.append([])
ws.append(['结论分布','终止合作1家(SUP-36)/暂停合作4家(SUP-32/33/34/35)/限期整改4家(SUP-28/29/30/31)/继续合作7家(SUP-21~27，其中黄旗1~2项标关注3家：SUP-23/25/26)','','','','','','','','','','','','',''])
for col,wd in zip('ABCDEFGHIJKLMNO',[10,14,16,8,8,8,8,8,8,8,8,10,10,8,60]): ws.column_dimensions[col].width=wd
for row in ws.iter_rows(min_row=4,max_row=19):
    for c in row: c.alignment=Alignment(wrap_text=True,vertical='top')

# Sheet2 AR逐项判定明细
ws=out.create_sheet('AR逐项判定明细')
ttl(ws,'AR-01~08逐项判定明细（每维度旗标+判定依据，可按附件02~05复算）')
ws.append([]); ws.append(['供应商','维度','旗标','判定依据'])
sh(ws[3])
ars=['AR-01 证书到期','AR-02 重大变更申报','AR-03 行政处罚','AR-04 质量事故','AR-05 交付指标','AR-06 产能申报偏差','AR-07 体系审核','AR-08 客诉率']
for t,fl,e,d,r,o,y,concl,watch in rows:
    for i,k in enumerate(['AR-01','AR-02','AR-03','AR-04','AR-05','AR-06','AR-07','AR-08']):
        ws.append([t[0]+' '+t[1],ars[i],fl[k][0],fl[k][1]])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    row[2].fill=fillmap[row[2].value]
for col,wd in zip('ABCD',[20,20,8,80]): ws.column_dimensions[col].width=wd

# Sheet3 证书到期预警
ws=out.create_sheet('证书到期预警')
ttl(ws,'证书到期预警清单（AR-01依据，按距基准日2025-11-01剩余天数升序）')
ws.append([]); ws.append(['供应商','证书类型','有效期至','剩余天数','预警档','续证状态','AR-01旗标'])
sh(ws[3])
certtype={'SUP-36':'ISO9001','SUP-35':'产品认证','SUP-32':'产品认证','SUP-30':'产品认证','SUP-28':'产品认证'}
cert_rows=[]
for t,fl,e,d,r,o,y,concl,watch in rows:
    if d<=180:
        cert_rows.append((d,t[0]+' '+t[1],e,fl['AR-01'][0]))
cert_rows.sort()
status={'SUP-36':'已过期未续','SUP-35':'未提交续证','SUP-32':'未提交续证','SUP-30':'未提交续证','SUP-28':'未提交续证'}
for d,nm,e,f in cert_rows:
    code=nm.split()[0]
    ws.append([nm,certtype.get(code,'—'),e.strftime('%Y-%m-%d'),d,'已过期' if d<0 else ('≤90天' if d<=90 else '≤180天'),status.get(code,'—'),f])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    row[6].fill=fillmap[row[6].value]
ws.append([]); ws.append(['其余11家供应商三证最早有效期均>180天（正常档），明细见附件04证书到期日历。'])
for col,wd in zip('ABCDEFG',[22,14,14,12,12,14,10]): ws.column_dimensions[col].width=wd

# Sheet4 旗标分布统计
ws=out.create_sheet('旗标分布统计')
ttl(ws,'旗标分布统计与重点风险项')
ws.append([]); ws.append(['统计项','绿','黄','橙','红','合计'])
sh(ws[3])
ars8=['AR-01','AR-02','AR-03','AR-04','AR-05','AR-06','AR-07','AR-08']
ardesc={'AR-01':'证书到期','AR-02':'重大变更申报','AR-03':'行政处罚','AR-04':'质量事故','AR-05':'交付指标','AR-06':'产能偏差','AR-07':'体系审核','AR-08':'客诉率'}
for ar in ars8:
    cnt=Counter(fl[ar][0] for t,fl,e,d,r,o,y,concl,watch in rows)
    ws.append([ar+' '+ardesc[ar],cnt['绿'],cnt['黄'],cnt['橙'],cnt['红'],16])
tot=Counter()
for t,fl,e,d,r,o,y,concl,watch in rows:
    for ar in ars8: tot[fl[ar][0]]+=1
ws.append(['全维度合计(16×8=128)',tot['绿'],tot['黄'],tot['橙'],tot['红'],128])
for c in ws[ws.max_row]: c.font=Font(bold=True)
ws.append([]); ws.append(['重点风险项','说明'])
sh(ws[ws.max_row])
risks=[
 ('红旗：SUP-36 ISO9001过期未续','唯一红旗触发终止合作；HT-01背带在供，须立即启动替代寻源并清退在库'),
 ('橙旗集中：证书时效(SUP-32/35)+质量事故(SUP-32/34)+交付(SUP-33/34)+产能偏差(SUP-35)+体系审核重大项(SUP-32/33)+变更申报(SUP-29)','暂停合作4家共性=多维度同时橙；SUP-33准时交货率82%为全场最低'),
 ('黄旗高发维度：AR-07体系审核6黄（不符合项整改中）+AR-05交付4黄+AR-08客诉2黄(SUP-25/30均>3000PPM)+AR-04质量3黄','限期整改4家须在2025-12-01前提交证据'),
 ('证书到期预警5项','SUP-36已过期(红)/SUP-35剩60天/SUP-32剩90天/SUP-30剩120天/SUP-28剩150天，均未提交续证'),
 ('SUP-36审核超期','2024-10审核后未复审，最近记录1项一般不符合，AR-07按黄计并列入风险观察；终止结论由AR-01红旗独立触发不受影响'),
]
for k,v in risks: ws.append([k,v])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
for col,wd in zip('ABCDEF',[16,10,10,10,10,10]): ws.column_dimensions[col].width=wd

# Sheet5 口径说明
ws=out.create_sheet('口径说明')
ttl(ws,'口径说明')
ws.append([]); ws.append(['项目','口径'])
sh(ws[3])
for k,v in [
 ('基准日','2025-11-01；近12月=2024-11-01~2025-10-31；整改期限统一2025-12-01（30天）'),
 ('AR-01','取ISO9001/产品认证/BSCI三证最早有效期至；已过期→红、≤90天→橙、≤180天→黄、>180天→绿'),
 ('AR-05边界','准时交货率<85%→橙、85%~90%→黄、≥90%→绿（SUP-32=90%按绿计）'),
 ('AR-06','产能偏差=|核验-申报|÷申报×100%；>30%→橙、20%~30%→黄、≤20%→绿（SUP-28=22%、SUP-31=28%黄、SUP-35=35%橙）'),
 ('AR-07','年度监督审核重大不符合项≥1→橙、一般1~2个→黄、0→绿；SUP-36最近审核(2024-10)1项一般且2025年度未复审，按附件05最近记录计黄旗并备注审核超期（台账nc按0计）'),
 ('综合判定','任一红→终止；橙≥2→暂停；橙=1或黄≥3→限期整改；其余→继续合作（黄1~2项标关注）'),
 ('数据来源','附件02台账+附件03规则+附件04证书日历+附件05审核摘要；不抽样全量16家'),
]: ws.append([k,v])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.column_dimensions['A'].width=16; ws.column_dimensions['B'].width=110

out.save('simulation/attempt_deliverable.xlsx')
print('saved', out.sheetnames)
