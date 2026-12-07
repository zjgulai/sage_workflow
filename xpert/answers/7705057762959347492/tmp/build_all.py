#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Task4 识别门店经营异常 — 一体生成 v2（修正：10月=W41~W44 idx4:8，周销售额×2对齐月度规模）"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
BASE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT=f'{BASE}/attachments'; DEL=f'{BASE}/deliverables'; TMP=f'{BASE}/tmp'
TITLE=Font(bold=True,size=13); HDR=Font(bold=True); FILL=PatternFill('solid',fgColor='DDEBF7')
WRAP=Alignment(wrap_text=True,vertical='top'); THIN=Border(*[Side(style='thin')]*4)
def put(ws,r,h,rows,w):
    for j,x in enumerate(h,1):
        c=ws.cell(r,j,x); c.font=HDR; c.fill=FILL; c.border=THIN; c.alignment=WRAP
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r+1+i,j,v); c.border=THIN; c.alignment=WRAP
    for j,x in enumerate(w,1): ws.column_dimensions[chr(64+j)].width=x

# W37~W44(8周); 10月=W41~W44=idx4:8; 销售额单位千元(已×2对齐月度规模)
ST=[
('SH','上海体验店（静安大悦城）',[192,196,190,194,198,192,188,186],[4200,4300,4150,4250,4350,4280,4200,4150],[4.9,5.0,4.8,4.9,5.0,4.9,4.8,4.8]),
('CD','成都体验店（太古里）',[160,158,162,160,164,162,160,158],[3500,3450,3550,3500,3600,3520,3480,3450],[6.1,6.0,6.2,6.1,6.2,6.1,6.0,6.1]),
('LA','洛杉矶门店（Santa Monica）',[188,184,182,178,148,120,110,104],[4600,4550,4500,4450,4300,3900,3600,3400],[3.9,3.8,3.7,3.6,2.9,2.7,2.6,2.5]),
('SEA','西雅图门店（U-Village）',[140,142,146,144,142,140,138,136],[2900,2950,3000,2980,2920,2850,2800,2490],[4.1,4.2,4.2,4.1,4.0,4.0,3.9,4.0]),
('AUS','奥斯汀门店（Domain）',[104,108,110,112,114,116,118,120],[2100,2150,2200,2250,2300,2350,2400,2450],[3.4,3.5,3.5,3.6,3.5,3.5,3.4,3.5]),
]
WK=[f'W{i}' for i in range(37,45)]
MON={'SH':dict(s9=760,hrs9=420,hrs10=450,avail=92.59,oos=3,bad=14,rev=320,turn=62),
     'CD':dict(s9=640,hrs9=400,hrs10=410,avail=96.30,oos=2,bad=9,rev=500,turn=45),
     'LA':dict(s9=730,hrs9=430,hrs10=440,avail=82.61,oos=4,bad=11,rev=260,turn=58),
     'SEA':dict(s9=560,hrs9=380,hrs10=390,avail=91.30,oos=3,bad=8,rev=290,turn=57),
     'AUS':dict(s9=430,hrs9=360,hrs10=460,avail=86.96,oos=3,bad=7,rev=210,turn=49)}
NM={s[0]:s[1] for s in ST}

wb=Workbook(); ws=wb.active; ws.title='周度经营指标'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件01 门店周度经营指标（2025-W37~W44）').font=TITLE
ws.cell(2,1,'口径：销售额单位=千元人民币（北美店已按USD/CNY 7.10折算）；进店=周进店人数；转化率=周成交订单÷周进店人数；'
 'W41~W44覆盖2025年10月全月（10月销售额=W41~W44合计）').font=Font(italic=True,size=9)
rows=[]
for s in ST:
    for i,w in enumerate(WK):
        rows.append([s[1],w,f'{s[2][i]:,.0f}',f'{s[3][i]:,}',f'{s[4][i]:.1f}%'])
put(ws,4,['门店','周次','销售额(千元)','进店人数','转化率'],rows,[26,8,14,12,10])
wb.save(f'{ATT}/附件01_门店周度经营指标.xlsx')

wb=Workbook(); ws=wb.active; ws.title='月度经营指标'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件02 门店月度经营指标（2025-09/10）').font=TITLE
ws.cell(2,1,'口径：10月销售额=附件01 W41~W44合计；可售率=可售SKU÷应售SKU（10月末快照）；断货SKU=断货天数>0的SKU数；'
 '差评率=差评数÷评价数；库存周转天数=期末库存÷(10月销货成本÷30)；运营工时=门店运营任务+大促人时合计；'
 '人效=月销售额÷运营工时').font=Font(italic=True,size=9)
rows=[]
for s in ST:
    m=MON[s[0]]; s10=sum(s[2][4:])
    rows.append([s[1],f'{m["s9"]:.0f}',f'{m["hrs9"]}',f'{s10:.0f}',f'{m["hrs10"]}',
                 f'{m["avail"]:.2f}%',m['oos'],f'{m["bad"]}/{m["rev"]}',f'{m["bad"]/m["rev"]*100:.2f}%',m['turn']])
put(ws,4,['门店','9月销售额(千元)','9月运营工时(h)','10月销售额(千元)','10月运营工时(h)',
          '10月末可售率','断货SKU数','差评数/评价数','差评率','库存周转天数'],rows,[26,14,14,14,14,12,10,14,10,14])
wb.save(f'{ATT}/附件02_门店月度经营指标.xlsx')

wb=Workbook(); ws=wb.active; ws.title='异常监测规则'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件03 门店经营异常监测规则（AN-01~AN-08）').font=TITLE
ws.cell(2,1,'版本：2025-10-20版｜口径：周环比=(本周−上周)÷上周；月环比同理；人效=月销售额÷运营工时').font=Font(italic=True,size=9)
RULES=[('AN-01','销售额周环比下降','单周销售额环比下降≥15%触发；连续两周环比下降≥10%升级为红色',15,'橙','两周≥10%→红'),
('AN-02','转化率周环比下降','周转化率环比下降≥0.5个百分点触发',0.5,'橙',''),
('AN-03','进店人数周环比下降','周进店人数环比下降≥10%触发',10,'黄',''),
('AN-04','月末可售率低于阈值','可售率<90%触发橙色；<85%触发红色',90,'橙','<85%→红'),
('AN-05','断货SKU数超限','断货SKU数>2个触发',2,'黄',''),
('AN-06','差评率超标','差评率>3%触发',3,'橙',''),
('AN-07','人效月环比下降','人效(销售额÷工时)月环比下降≥10%触发',10,'橙',''),
('AN-08','库存周转天数超标','库存周转天数>60天触发',60,'黄','')]
put(ws,4,['规则编号','监测事项','触发条件','阈值','基础级别','升级条件'],[list(r) for r in RULES],[10,20,52,10,10,16])
for row in ws.iter_rows(min_row=5,max_row=12):
    for c in row: c.alignment=WRAP
wb.save(f'{ATT}/附件03_门店异常监测规则.xlsx')

wb=Workbook(); ws=wb.active; ws.title='分级与处置办法'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件04 门店经营异常分级与处置办法（EX-01~EX-05）').font=TITLE
EX=[('EX-01','异常明细','每条触发规则单独成行：门店/规则编号/监测事项/实测值/阈值/级别；同一门店同一规则多周期触发合并为一行并注明周期'),
('EX-02','门店级别','门店级别=该店触发规则中的最高级别；触发规则≥4条且含橙色及以上时，门店级别上调一级（黄→橙、橙→红）'),
('EX-03','处置时限','红色：24h内提交整改方案+3日闭环；橙色：3日内整改+周报跟踪；黄色：纳入月度例会跟踪'),
('EX-04','责任归属','门店级异常责任人=店长；规则级整改责任人按事项归口（可售率→店长+商品运营；差评→店长+客服；周转→店长+供应链）'),
('EX-05','输出要求','交付物须含：异常明细表、分店异常汇总表、处置计划表（责任人/时限/措施）、口径与复核说明；全部实测值可由附件01~03复算')]
put(ws,4,['条款','事项','内容'],[list(r) for r in EX],[10,18,120])
for row in ws.iter_rows(min_row=5,max_row=9):
    for c in row: c.alignment=WRAP
wb.save(f'{ATT}/附件04_异常分级与处置办法.xlsx')

# ---- 异常计算（EX-01合并：同店同规则取最高级别+合并周期）----
def calc():
    trig={}  # (code,rule)->[level,measured,periods]
    def add(code,rule,lv,meas,per):
        k=(code,rule)
        if k not in trig: trig[k]=[lv,meas,[per]]
        else:
            if {'黄':1,'橙':2,'红':3}[lv]>{'黄':1,'橙':2,'红':3}[trig[k][0]]: trig[k][0]=lv
            trig[k][2].append(per)
    for s in ST:
        code,nm,seq,inp,cv=s; m=MON[code]
        # AN-01 all 8周环比 (idx1..7); W标签=36+i+1
        drops=[]
        for i in range(1,8):
            chg=(seq[i]-seq[i-1])/seq[i-1]*100
            if chg<=-10: drops.append((i,chg))
        single=[d for d in drops if d[1]<=-15]; consec=False
        for i in range(2,8):
            c1=(seq[i-1]-seq[i-2])/seq[i-2]*100; c2=(seq[i]-seq[i-1])/seq[i-1]*100
            if c1<=-10 and c2<=-10: consec=True
        if consec:
            pers='、'.join(f'W{36+d[0]+1}' for d in drops)
            add(code,'AN-01','红',f'连续两周环比下降（{pers}，最深{min(d[1] for d in drops):.1f}%）',pers)
        elif single:
            d=min(single,key=lambda x:x[1]); add(code,'AN-01','橙',f'W{36+d[0]+1}环比{d[1]:.1f}%',f'W{36+d[0]+1}')
        # AN-02 转化率 W41-W44 idx4-7
        for i in range(4,8):
            d=cv[i]-cv[i-1]
            if d<=-0.5:
                add(code,'AN-02','橙',f'W{36+i+1}转化率{cv[i]:.1f}%vs上周{cv[i-1]:.1f}%（{d:+.1f}pct）',f'W{36+i+1}'); break
        # AN-03 进店 W41-W44
        for i in range(4,8):
            chg=(inp[i]-inp[i-1])/inp[i-1]*100
            if chg<=-10:
                add(code,'AN-03','黄',f'W{36+i+1}进店{inp[i]:,}vs上周{inp[i-1]:,}（{chg:.1f}%）',f'W{36+i+1}'); break
        # AN-04/05/06/08 月度
        if m['avail']<85: add(code,'AN-04','红',f'可售率{m["avail"]:.2f}%','10月末')
        elif m['avail']<90: add(code,'AN-04','橙',f'可售率{m["avail"]:.2f}%','10月末')
        if m['oos']>2: add(code,'AN-05','黄',f'断货SKU {m["oos"]}个','10月')
        dr=m['bad']/m['rev']*100
        if dr>3: add(code,'AN-06','橙',f'差评率{dr:.2f}%（{m["bad"]}/{m["rev"]}）','10月')
        if m['turn']>60: add(code,'AN-08','黄',f'库存周转{m["turn"]}天','10月末')
        # AN-07 人效
        s10=sum(seq[4:]); e9=m['s9']/m['hrs9']; e10=s10/m['hrs10']; chg=(e10-e9)/e9*100
        if chg<=-10: add(code,'AN-07','橙',f'人效{e10:.2f}vs{e9:.2f}千元/h（{chg:.1f}%）','10月vs9月')
    return trig
TR=calc()
LV={'黄':1,'橙':2,'红':3}
def sgrade(code):
    ls=[v[0] for k,v in TR.items() if k[0]==code]
    if not ls: return '绿(正常)',0,'-'
    g=max(ls,key=lambda x:LV[x]); n=len(ls)
    if n>=4 and g!='红': g={'黄':'橙','橙':'红'}[g]
    return f'{g}(异常)',n,g
print('=== anomalies ===')
for k in sorted(TR): print(k,TR[k][0],TR[k][1],TR[k][2])
for c in NM: print(c,sgrade(c))
json.dump({'trig':{f'{k[0]}|{k[1]}':v for k,v in TR.items()},
           'grade':{c:list(sgrade(c)) for c in NM}},
          open(f'{TMP}/derived.json','w'),ensure_ascii=False,indent=1)

# ---- deliverable ----
wb=Workbook()
ws=wb.active; ws.title='异常明细'
ws.cell(1,1,'2025年10月门店经营异常识别报告·异常明细').font=TITLE
ws.cell(2,1,'口径：规则AN-01~08见附件03；合并与分级口径EX-01~02见附件04').font=Font(italic=True,size=9)
rows=[[NM[k[0]],k[1],{'AN-01':'销售额周环比下降','AN-02':'转化率周环比下降','AN-03':'进店人数周环比下降','AN-04':'月末可售率','AN-05':'断货SKU数','AN-06':'差评率','AN-07':'人效月环比','AN-08':'库存周转天数'}[k[1]],
       v[1],{'AN-01':'单周≤-15%/连续两周≤-10%→红','AN-02':'下降≥0.5pct','AN-03':'下降≥10%','AN-04':'<90%橙/<85%红','AN-05':'>2个','AN-06':'>3%','AN-07':'下降≥10%','AN-08':'>60天'}[k[1]],
       '、'.join(v[2]),v[0]] for k,v in sorted(TR.items())]
put(ws,4,['门店','规则编号','监测事项','实测值','阈值/条件','触发周期','级别'],rows,[26,10,18,52,20,14,8])
ws=wb.create_sheet('分店汇总')
ws.cell(1,1,'分店异常汇总（EX-02）').font=TITLE
rows=[[NM[c],sgrade(c)[1],sgrade(c)[2], '是' if sgrade(c)[1]>=4 else '否', sgrade(c)[0]] for c in NM]
put(ws,3,['门店','触发规则数','最高规则级别','≥3条含橙升级','门店级别'],rows,[26,12,14,16,12])
ws=wb.create_sheet('处置计划')
ws.cell(1,1,'异常处置计划（EX-03/EX-04）').font=TITLE
ACT=[
('LA','红色','24h整改方案+3日闭环','店长+商品运营','可售率82.61%红色（AN-04）：断货4 SKU补货+下架SKU替代陈列；销售额W41~W42连续两周环比-16.9%/-18.9%与转化率降至2.5~2.9%须溯源；差评率4.23%同步整改'),
('AUS','红色','24h整改方案+3日闭环','店长','可售率86.96%+断货3+差评率3.33%+人效环比-14.8%（新店培训工时460h推高）：四线并行整改，重点核查人效与差评归因'),
('SH','橙色','3日整改+周报跟踪','店长+客服','差评率4.38%超标归因整改；库存周转62天>60天滞销品结构调整'),
('SEA','黄色','月度例会跟踪','店长','断货3 SKU补货；W44进店环比-11.1%关注客流，社群拉新预案'),
('CD','正常','—','—','无异常触发，标杆经验输出')]
put(ws,3,['门店','级别','处置时限','责任人','措施要点'],ACT,[10,10,18,18,95])
wb.save(f'{DEL}/2025年10月门店经营异常识别报告.xlsx')
print('deliverable saved')
