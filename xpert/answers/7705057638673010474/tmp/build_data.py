#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Task3 7705057638673010474 分析门店销售目标 — 数据构建
5店×10月目标/实际(进店×转化×客单=销售额) + 归因 + 11月目标规则
全部CNY口径；北美店按USD/CNY 7.10折算（附件注明）
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE,'attachments'); TMP = os.path.join(BASE,'tmp')

TITLE=Font(bold=True,size=13); HDR=Font(bold=True); FILL=PatternFill('solid',fgColor='DDEBF7')
WRAP=Alignment(wrap_text=True,vertical='top'); THIN=Border(*[Side(style='thin')]*4)

def put(ws,r,headers,rows,widths):
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.font=HDR; c.fill=FILL; c.border=THIN; c.alignment=WRAP
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r+1+i,j,v); c.border=THIN; c.alignment=WRAP
    for j,w in enumerate(widths,1): ws.column_dimensions[chr(64+j)].width=w

# 门店: (code,name,目标进店,目标转化%,目标客单,实际进店,实际转化%,实际客单,日均接待上限,增长指引%)
STORES=[
 ('SH','上海体验店（静安大悦城）',14000,0.050,560,13200,0.048,545,520,0.05),
 ('CD','成都体验店（太古里）', 9000,0.060,480, 9600,0.062,495,360,0.03),
 ('LA','洛杉矶门店（Santa Monica）',11000,0.038,780,11500,0.035,760,450,0.04),
 ('SEA','西雅图门店（U-Village）',8000,0.042,820, 7600,0.040,840,300,0.06),
 ('AUS','奥斯汀门店（Domain）',6500,0.035,880, 6200,0.034,860,220,0.08),
]
DAYS_OCT=31; DAYS_NOV=30
# 校验: 销售额=进店×转化×客单
def sales(inp,cv,aov): return round(inp*cv*aov,2)

wb=Workbook(); ws=wb.active; ws.title='月度销售目标与实际'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件01 门店月度销售目标与实际（2025-10）').font=TITLE
ws.cell(2,1,'口径：销售额=进店人数×转化率×客单价（四舍五入到分）；转化率=成交订单数÷进店人数；客单价=零售额÷订单数；'
 '北美门店客流/转化/客单以当地口径采集，销售额已按USD/CNY 7.10折合人民币；目标值为2025-09月度经营会锁定口径').font=Font(italic=True,size=9)
rows=[]
for s in STORES:
    code,nm,tin,tcv,taov,ain,acv,aaov,cap,g=s
    rows.append([nm, tin, f'{tcv*100:.1f}%', taov, sales(tin,tcv,taov),
                 ain, f'{acv*100:.1f}%', aaov, sales(ain,acv,aaov), DAYS_OCT])
put(ws,4,['门店','目标进店人数','目标转化率','目标客单价(¥)','目标销售额(¥)',
          '实际进店人数','实际转化率','实际客单价(¥)','实际销售额(¥)','10月营业天数'],rows,[26,12,11,13,14,12,11,13,14,12])
wb.save(f'{ATT}/附件01_门店月度销售目标与实际.xlsx')

# 附件02 客流来源构成
wb=Workbook(); ws=wb.active; ws.title='客流来源构成'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件02 门店客流来源构成（2025-10）').font=TITLE
ws.cell(2,1,'口径：进店人数按到店来源拆分，四类互斥且合计=附件01实际进店人数；会员召回=CRM定向邀约到店；'
 '社群活动=微信群/社群活动带动；线上引流=小程序/外卖平台到店核销').font=Font(italic=True,size=9)
SRC={'SH':[('自然到店',5200),('会员召回',3800),('社群活动',2400),('线上引流',1800)],
     'CD':[('自然到店',3600),('会员召回',2800),('社群活动',1900),('线上引流',1300)],
     'LA':[('自然到店',4600),('会员召回',3900),('社群活动',2100),('线上引流',900)],
     'SEA':[('自然到店',3100),('会员召回',2600),('社群活动',1400),('线上引流',500)],
     'AUS':[('自然到店',2600),('会员召回',2100),('社群活动',1100),('线上引流',400)]}
# 校验合计=实际进店
for s in STORES:
    assert sum(v for _,v in SRC[s[0]])==s[5], (s[0],sum(v for _,v in SRC[s[0]]),s[5])
rows=[]
for s in STORES:
    for nm,v in SRC[s[0]]:
        rows.append([s[1],nm,v, f'{v/s[5]*100:.1f}%'])
put(ws,4,['门店','客流来源','进店人数','占该店进店比重'],rows,[26,14,12,14])
ws.append([]); ws.append(['合计校验','各店四类来源合计=附件01实际进店人数（脚本已断言）'])
wb.save(f'{ATT}/附件02_门店客流来源构成.xlsx')

# 附件03 促销活动执行记录
wb=Workbook(); ws=wb.active; ws.title='促销活动执行'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件03 门店促销与活动执行记录（2025-10）').font=TITLE
ws.cell(2,1,'口径：活动场次为实际开展场次；覆盖人数为活动触达/参与人数（可与进店人数重叠，不互斥）；'
 '活动销售额为活动期间归因订单零售额（含非活动商品），仅作参考不作为归因依据').font=Font(italic=True,size=9)
ACT={
 'SH':[('会员日满赠','2场',1850,42800),('新品试用周','4场',1260,36200),('直播专场','3场',980,31500)],
 'CD':[('开学季套装','3场',1520,48900),('会员日满赠','2场',1680,39200),('亲子手作工坊','2场',860,27400)],
 'LA':[('Back to School','3场',1420,52600),('会员日满赠','2场',1210,41800),('万圣节主题','2场',740,23600)],
 'SEA':[('秋季囤货周','2场',980,31200),('会员日满赠','2场',860,28900),('亲子故事会','2场',620,19800)],
 'AUS':[('新店开业月','4场',1120,34600),('会员日满赠','1场',540,17200),('感恩节预热','1场',480,15600)],
}
rows=[]
for s in STORES:
    for nm,freq,cov,rev in ACT[s[0]]:
        rows.append([s[1],nm,freq,cov,rev])
put(ws,4,['门店','活动名称','场次','覆盖人数','活动销售额(¥)'],rows,[26,18,8,10,14])
wb.save(f'{ATT}/附件03_门店促销活动执行记录.xlsx')

# 附件04 管理办法与口径（规则权威）
wb=Workbook(); ws=wb.active; ws.title='销售目标管理办法'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件04 门店销售目标管理办法与口径（2025-10版）').font=TITLE
ws.cell(2,1,'版本：2025-09-25发布｜适用：月度销售目标分析与下月目标设定').font=Font(italic=True,size=9)
RULES=[
 ('ST-01','销售额口径','门店月销售额=进店人数×转化率×客单价；转化率=成交订单数÷进店人数（分母为进店人数）；客单价=零售额÷成交订单数；目标销售额同口径核定'),
 ('ST-02','达成率与分级','达成率=实际销售额÷目标销售额（分母为目标销售额）；分级：≥100%达标(绿)、95%~<100%关注(黄)、90%~<95%预警(橙)、<90%未达标(红)'),
 ('ST-03','三因素归因','销售额差异=实际销售额−目标销售额，按「目标→实际逐因替换」拆解为：客流因素=(实际进店−目标进店)×目标转化率×目标客单价；转化因素=实际进店×(实际转化率−目标转化率)×目标客单价；客单因素=实际进店×实际转化率×(实际客单价−目标客单价)；三者之和=销售额差异（精确成立）'),
 ('ST-04','诊断要求','差异绝对值≥目标销售额5%的门店须给出主因判定（|因素|最大者为主因）；5%以内判定为「基本持平」不强制归因'),
 ('ST-05','下月目标设定','11月目标销售额=10月实际销售额×(1+区域增长指引)；增长指引见附件05；目标拆解口径：转化率与客单价沿用10月实际值，隐含进店人数=目标销售额÷(实际转化率×实际客单价)'),
 ('ST-06','接待能力校验','隐含进店人数≤日均接待上限×11月营业天数（30天）；超限时按序整改：①转化率目标+0.2个百分点重算；②仍超限则客单价目标+1%重算；③仍超限则目标销售额下调至上限可支撑额并注明'),
 ('ST-07','合计口径','全渠道合计=5店加总；合计达成率=合计实际÷合计目标；合计归因=各店三因素加总'),
 ('ST-08','输出要求','交付物须含：分店达成率与分级表、三因素归因表、主因诊断、11月目标表（含隐含进店与能力校验）、风险与行动建议；全部数字可由附件01~05复算'),
]
rows=[list(r) for r in RULES]
put(ws,4,['规则编号','规则名称','规则内容'],rows,[10,16,120])
for row in ws.iter_rows(min_row=5,max_row=4+len(rows)):
    for c in row: c.alignment=WRAP
wb.save(f'{ATT}/附件04_销售目标管理办法.xlsx')

# 附件05 基础信息与增长指引
wb=Workbook(); ws=wb.active; ws.title='门店基础与指引'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件05 门店基础信息与11月增长指引').font=TITLE
ws.cell(2,1,'口径：日均接待上限=门店坪效与人力约束下的日均最大承接进店人数；11月营业天数=30天（含双11大促期11-08~11-21）；'
 '增长指引为区域运营下达的11月销售额环比增长率（ST-05）').font=Font(italic=True,size=9)
rows=[]
for s in STORES:
    rows.append([s[1],'国内体验店' if s[0] in('SH','CD') else '北美连锁店', s[8], 30, f'{s[9]*100:.0f}%'])
put(ws,4,['门店','店型','日均接待上限(人)','11月营业天数','11月销售额增长指引'],rows,[26,14,18,14,18])
wb.save(f'{ATT}/附件05_门店基础信息与增长指引.xlsx')

# ---- derived.json ----
der={'stores':[],'totals':{},'nov':[]}
tgt_sum=act_sum=0; fsum={'客流':0,'转化':0,'客单':0}
nov_targets={}
for s in STORES:
    code,nm,tin,tcv,taov,ain,acv,aaov,cap,g=s
    ts,as_=sales(tin,tcv,taov),sales(ain,acv,aaov)
    rate=as_/ts
    f_in=(ain-tin)*tcv*taov; f_cv=ain*(acv-tcv)*taov; f_aov=ain*acv*(aaov-taov)
    assert abs(f_in+f_cv+f_aov-(as_-ts))<1.0,(code,f_in+f_cv+f_aov,as_-ts)
    tgt_sum+=ts; act_sum+=as_; fsum['客流']+=f_in; fsum['转化']+=f_cv; fsum['客单']+=f_aov
    # 11月目标
    nov_t=round(as_*(1+g),2); nov_targets[code]=nov_t
    imp=nov_t/(acv*aaov); cap_m=cap*30; remediated=False; cv_t,aov_t=acv,aaov
    if imp>cap_m:
        cv_t=acv+0.002; imp2=nov_t/(cv_t*aaov)
        if imp2<=cap_m: cv_t_used=cv_t; aov_t_used=aaov; imp=imp2; remediated=True
        else:
            aov_t=aaov*1.01; imp3=nov_t/(cv_t*aov_t)
            if imp3<=cap_m: aov_t_used=aov_t; cv_t_used=cv_t; imp=imp3; remediated=True
            else:
                nov_t=round(cap_m*cv_t*aaov,2); imp=cap_m; cv_t_used=cv_t; aov_t_used=aaov; remediated=True
    else:
        cv_t_used,aov_t_used=cv_t,aov_t
    der['stores'].append(dict(code=code,name=nm,tgt_sales=ts,act_sales=as_,rate=round(rate,4),
        tgt=dict(inp=tin,cv=tcv,aov=taov),act=dict(inp=ain,cv=acv,aov=aaov),
        factors=dict(客流=round(f_in,2),转化=round(f_cv,2),客单=round(f_aov,2),diff=round(as_-ts,2)),
        cap=cap,cap_m=cap_m,g=g))
    der['nov'].append(dict(code=code,name=nm,target=nov_t,cv=cv_t_used,aov=aov_t_used,imp_in=round(imp,1),
        cap_m=cap_m,ok=imp<=cap_m+0.5,remediated=remediated,g=g,act_sales=as_))
der['totals']=dict(tgt=round(tgt_sum,2),act=round(act_sum,2),rate=round(act_sum/tgt_sum,4),
                   factors={k:round(v,2) for k,v in fsum.items()},diff=round(act_sum-tgt_sum,2))
json.dump(der,open(f'{TMP}/derived.json','w'),ensure_ascii=False,indent=1)
for s in der['stores']:
    print(s['code'],f"tgt={s['tgt_sales']:,.0f} act={s['act_sales']:,.0f} rate={s['rate']*100:.2f}%",
          f"f=({s['factors']['客流']:,.0f},{s['factors']['转化']:,.0f},{s['factors']['客单']:,.0f})")
print('TOT',der['totals'])
for n in der['nov']: print('NOV',n['code'],f"t={n['target']:,.0f} imp={n['imp_in']:,.0f}/{n['cap_m']:,.0f} ok={n['ok']} rem={n['remediated']}")
print('saved')
