#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057296229814016 · 客户生命周期运营工作流/设计客户触达旅程
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
会员池=独立站+TikTok Shop+邮件订阅 DTC客户（Amazon买家数据不可触达，不在池内）。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT=os.path.join(BASE,'attachments'); DEL=os.path.join(BASE,'deliverables'); TMP=os.path.join(BASE,'tmp')
os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True); os.makedirs(TMP,exist_ok=True)

# ============ 1. 客户分层（6个互斥分群，合计48,000） ============
# seg,分群名,定义,人数,客单价USD,基准转化率%,可触达率%,渠道构成说明
SEGS=[
 ('S1','新客-注册未购','注册≤30天且未产生首单（含未加购）',8200,68,6.5,62,'独立站注册70%/TikTok粉丝转化30%'),
 ('S2','弃购未购','近30天有加购未付款记录',3600,72,11.0,70,'独立站加购用户'),
 ('S3','首购客户','首购后≤90天且仅1单',9500,74,18.0,66,'独立站60%/TikTok Shop 40%'),
 ('S4','复购客户','近12月内2单',15200,78,9.0,70,'全渠道复购'),
 ('S4B','复购客户','近12月内3单',0,78,12.0,72,'全渠道高频复购'),
 ('S5','忠诚客户','近12月≥4单或LTV≥$300',6800,96,5.0,75,'高LTV会员'),
 ('S6','流失客户','末次购买>180天',4700,70,3.2,55,'历史买家，触达衰减'),
]
# S4B人数并入S4? 为简化把S4B并入S4人数：S4=15200含2单与3单? 不行——保持互斥：
# 改为7段：S4a 2单, S4b 3单。重新定义人数：
SEGS=[
 ('S1','新客-注册未购','注册≤30天且未产生首单（含未加购）',8200,68,6.5,62,'独立站注册70%/TikTok粉丝转化30%'),
 ('S2','弃购未购','近30天有加购未付款记录',3600,72,11.0,70,'独立站加购用户'),
 ('S3','首购客户','首购后≤90天且仅1单',9500,74,18.0,66,'独立站60%/TikTok Shop 40%'),
 ('S4','复购客户(2单)','近12月内恰好2单',11200,76,9.0,70,'全渠道复购'),
 ('S4B','复购客户(3单)','近12月内恰好3单',4000,80,12.0,72,'全渠道高频复购'),
 ('S5','忠诚客户','近12月≥4单或LTV≥$300',6800,96,5.0,75,'高LTV会员'),
 ('S6','流失客户','末次购买>180天',4700,70,3.2,55,'历史买家，触达衰减'),
]
# 合计=8200+3600+9500+11200+4000+6800+4700=48,000
TOTAL=sum(s[3] for s in SEGS)
assert TOTAL==48000

# ============ 2. 触达序列（每分群步骤） ============
# (分群, 序列名, 系数, [(时点,渠道,动作,券面额,券门槛,券有效期,内容要点)])
SEQ={
 'S1':('新客欢迎序列',1.25,[
   ('注册后2h','邮件','欢迎信+品类指南','5','满$50可用','7天','品牌故事+热销品类导览'),
   ('D3','邮件','UGC内容+使用场景','0','—','—','真实妈妈晒单与场景合集'),
   ('D7','邮件+SMS','新人券提醒','8','满$50可用','3天','券面额递增促成首单'),
 ]),
 'S2':('弃购召回序列',1.15,[
   ('加购后2h','邮件','购物车提醒','0','—','—','加购商品清单+库存紧张提示'),
   ('加购后24h','邮件','弃购优惠券','5','满$55可用','48h','限时券唤醒'),
   ('加购后72h','SMS','最后机会提醒','8','满$55可用','24h','短信直达，稀缺性话术'),
 ]),
 'S3':('首购关怀与二单引导序列',1.20,[
   ('首购后D1','邮件','使用指南+晒单引导','0','—','—','商品使用教程+晒图返现入口'),
   ('首购后D14','邮件','第二单券','10','满$60可用','7天','针对未二单客户定向发券'),
   ('首购后D45','Push','复购提醒','0','—','—','浏览行为召回，若45天内未二单触发'),
 ]),
 'S4':('复购客户激活序列',1.10,[
   ('每月会员日','邮件','会员专属价+积分翻倍','0','—','—','月度权益触达'),
   ('距上次购买D60','Push','沉睡预警券','10','满$60可用','7天','60天未购触发'),
 ]),
 'S4B':('高频复购客户序列',1.10,[
   ('每月会员日','邮件','会员专属价+积分翻倍','0','—','—','月度权益触达'),
   ('距上次购买D45','Push','沉睡预警券','10','满$70可用','7天','45天未购触发（高频阈值更短）'),
   ('大促前7天','邮件','大促预告+优先购码','0','—','—','双11/黑五提前锁定'),
 ]),
 'S5':('忠诚客户权益序列',1.00,[
   ('生日月','邮件+SMS','生日礼券+积分双倍','12','满$80可用','30天','生日关怀+权益兑换'),
   ('黑五前14天','邮件','黑五早鸟权益预告','0','—','—','VIP早鸟价+专属客服通道'),
 ]),
 'S6':('流失客户挽回序列',1.05,[
   ('流失确认D0','邮件','"我们想念你"券','8','满$50可用','7天','情感唤回+回归券'),
   ('流失确认D7','邮件','UGC故事+新品预告','0','—','—','品牌内容重建连接'),
   ('流失确认D14','SMS','最后机会券','10','满$50可用','72h','短信稀缺性收口'),
 ]),
}

# ============ 3. 渠道参数 ============
# 渠道,单触成本USD,退订率假设%(仅邮件/SMS),说明
CHAN_COST={'邮件':0.002,'SMS':0.025,'Push':0.004,'邮件+SMS':None}
# 组合渠道按两渠道分别计成本与退订
CHAN_COST_SPLIT={'邮件':(0.002,0.003),'SMS':(0.025,0.008),'Push':(0.004,0.0),'邮件+SMS':(0.027,0.0055)}
COVER_RATE=0.60   # 券核销率（附件03给定）

# ============ 4. 计算引擎 ============
funnel=[]
for s,n,df,num,aov,base,tr,note0 in SEGS:
    sname,coef,steps=SEQ[s]
    reach=num*tr/100.0
    exp_rate=base*coef
    conv=reach*exp_rate/100.0
    conv_r=round(conv)
    gmv=conv_r*aov
    coupons=[float(st[3]) for st in steps if float(st[3])>0]
    avg_cpn=sum(coupons)/len(coupons) if coupons else 0
    cpn_cost=conv*COVER_RATE*avg_cpn
    # 触达成本与退订
    touch_cost=0; unsub=0
    for st in steps:
        ch=st[1]
        # 组合渠道拆分
        for sub in ch.split('+'):
            c,u=CHAN_COST_SPLIT[sub]
            touch_cost+=reach*c
            unsub+=reach*u
    touch_cost=round(touch_cost,2); unsub=round(unsub,1)
    net=gmv-cpn_cost-touch_cost
    funnel.append(dict(seg=s,name=n,df=df,num=num,aov=aov,base=base,tr=tr,reach=round(reach),
        exp_rate=round(exp_rate,3),conv=conv_r,gmv=round(gmv,2),avg_cpn=avg_cpn,
        cpn_cost=round(cpn_cost,2),touch_cost=touch_cost,unsub=unsub,net=round(net,2),
        sname=sname,coef=coef,steps=steps,roi=round(gmv/(cpn_cost+touch_cost),1) if (cpn_cost+touch_cost)>0 else None))

summary=dict(total=TOTAL,segs=len(SEGS),
    reach_total=sum(f['reach'] for f in funnel),
    conv_total=sum(f['conv'] for f in funnel),
    gmv_total=round(sum(f['gmv'] for f in funnel),2),
    cpn_total=round(sum(f['cpn_cost'] for f in funnel),2),
    touch_total=round(sum(f['touch_cost'] for f in funnel),2),
    unsub_total=round(sum(f['unsub'] for f in funnel),1),
    net_total=round(sum(f['net'] for f in funnel),2))
json.dump(dict(funnel=funnel,summary=summary),open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print(json.dumps(summary,ensure_ascii=False,indent=1))
for f in funnel:
    print(f"{f['seg']:4s} {f['name']:12s} 人数{f['num']:6d} 可触达{f['reach']:6d} 预期率{f['exp_rate']:6.3f}% 转化{f['conv']:5d} GMV${f['gmv']:>10,.0f} 券${f['cpn_cost']:>8,.0f} 触达${f['touch_cost']:>7,.2f} 退订{f['unsub']:5.1f} 净${f['net']:>10,.0f}")

# ============ 5. xlsx ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows_data,widths,title,notes=None,start_row=1):
    r=start_row; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and j>2: c.number_format='#,##0'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes=ws.cell(start_row+(2 if notes else 1)+1,1)

# ---------- 附件01 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='生命周期定义'
hdr=['规则编号','分群','定义','判定规则','人数(人)','占会员池比']
rules=[
 ('LD-01','新客-注册未购','注册≤30天且未产生首单（含未加购）','注册时间距基准日≤30天 AND 首单数=0','8,200','17.1%'),
 ('LD-02','弃购未购','近30天有加购未付款记录','近30天加购事件≥1 AND 该商品未成交','3,600','7.5%'),
 ('LD-03','首购客户','首购后≤90天且仅1单','首单距今≤90天 AND 累计订单数=1','9,500','19.8%'),
 ('LD-04','复购客户','近12月内2~3单','近12月订单数∈{2,3} AND 末次购买≤180天','15,200','31.7%'),
 ('LD-05','忠诚客户','近12月≥4单或LTV≥$300','近12月订单数≥4 OR LTV≥$300','6,800','14.2%'),
 ('LD-06','流失客户','末次购买>180天','末次购买距今>180天 AND 非新客','4,700','9.8%'),
]
style_sheet(ws,hdr,rules,[9,14,34,44,10,10],
 '棉朵BloomBaby · Q4会员生命周期触达项目 · 附件01 客户分层与生命周期定义（基准2025-11-01）',
 notes=['口径说明：①6个分群互斥且穷尽会员池48,000人；②判定优先级：流失>忠诚>复购>首购>弃购>新客（先满足高阶规则者归入对应分群）；③会员池=独立站Shopify会员+TikTok Shop买家+邮件订阅用户去重后合计；④Amazon买家数据受平台限制不可触达，不在本池范围。'])
wb.save(os.path.join(ATT,'附件01_客户分层与生命周期定义.xlsx'))

# ---------- 附件02 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='客户池数据'
hdr=['分群代码','分群','人数(人)','占比%','客单价均值(USD)','基准转化率%','可触达率%','渠道构成','近90天复购率%','备注']
rep={'S1':'新注册用户，首购意愿待激活','S2':'加购未购，购买意向最强','S3':'首购后黄金90天，二单转化窗口','S4':'稳定复购盘，价格敏感度中','S4B':'高频复购，流失预警阈值更短','S5':'高LTV，权益驱动为主','S6':'历史买家，触达衰减明显'}
repct={'S1':4.2,'S2':9.8,'S3':31.5,'S4':46.0,'S4B':58.5,'S5':72.4,'S6':0.0}
data=[]
for s,n,df,num,aov,base,tr,note0 in SEGS:
    data.append([s,n,num,round(num/TOTAL*100,1),aov,base,tr,note0,repct[s],rep[s]])
style_sheet(ws,hdr,data,[9,16,10,8,14,12,11,26,12,30],
 '棉朵BloomBaby · 附件02 客户池数据汇总（2025-11-01快照）',
 notes=['口径说明：①基准转化率=该分群在常规运营（无专项序列）下的历史转化率基准；②可触达率=分群中至少一个可触达渠道（邮件/SMS/Push/TikTok私信）有效的客户占比；③客单价均值为近12月成交客单价；④近90天复购率为分群内指标，流失客户按定义为0。'])
wb.save(os.path.join(ATT,'附件02_客户池数据汇总.xlsx'))

# ---------- 附件03 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='触达渠道规则'
hdr=['规则编号','规则名称','规则内容','数值/参数']
rules=[
 ('TC-01','渠道单触成本','邮件$0.002/封、SMS$0.025/条、Push$0.004/次、TikTok私信$0.010/条；组合渠道按子渠道分别计','单触成本表'),
 ('TC-02','退订率假设','邮件单次营销触达退订率0.3%、SMS单次退订率0.8%、Push不计退订；退订客户当季不再接收营销触达','退订率表'),
 ('TC-03','发送时段','营销触达仅允许北京时间8:00-22:00；SMS与Push不受时段限制但建议同时段','时段规则'),
 ('TC-04','频控上限','同一客户7天内营销触达≤4次（常规期）；双11周(11-08~11-14)、黑五周(11-28~12-04)、圣诞周(12-15~12-21)放宽至≤6次','频控阈值'),
 ('TC-05','券核销率','优惠券预计核销率=预期转化人数×60%（核销=实际下单使用）','核销率'),
 ('TC-06','可触达口径','可触达人数=分群人数×可触达率；各步骤默认全量覆盖可触达人群，步骤间去重不重复计人','覆盖口径'),
 ('TC-07','转化归因','序列预期转化率=基准转化率×序列系数（系数见附件04）；预期转化人数=可触达人数×预期转化率，四舍五入取整','计算口径'),
 ('TC-08','成本口径','触达成本=Σ各步骤(可触达人数×子渠道单触成本)；券成本=预期转化人数×核销率60%×序列券面额均值（各券面额算术平均）','成本口径'),
]
style_sheet(ws,hdr,rules,[10,16,86,20],
 '棉朵BloomBaby · 附件03 触达渠道与频控规则（TC-01~TC-08，本次设计唯一判定依据）',
 notes=['说明：以上规则为触达频控、成本与转化测算的唯一判定依据；未定义口径不得自行假设。'])
ws2=wb.create_sheet('渠道参数')
hdr2=['渠道','单触成本(USD)','退订率%','适用场景','说明']
data2=[['邮件',0.002,0.3,'序列主力，图文丰富','独立站EDM+TikTok店铺邮件'],
 ['SMS',0.025,0.8,'高优先级节点','仅用于券提醒与最后机会'],
 ['Push',0.004,0,'App/小程序推送','独立站PWA与TikTok店铺订阅'],
 ['TikTok私信',0.010,0.5,'达人粉丝触达','本次序列未使用，备选']]
style_sheet(ws2,hdr2,data2,[12,14,10,18,34],'棉朵BloomBaby · 渠道参数表',notes=None)
wb.save(os.path.join(ATT,'附件03_触达渠道与频控规则.xlsx'))

# ---------- 附件04 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='触达动作库'
hdr=['分群','序列名称','序列系数','步骤','触发时点','渠道','动作类型','优惠券面额(USD)','券门槛','券有效期','内容要点']
data=[]
for s,n,df,num,aov,base,tr,note0 in SEGS:
    sname,coef,steps=SEQ[s]
    for i,st in enumerate(steps,1):
        data.append([s,n,f'{sname}(系数{coef})',i,st[0],st[1],st[2],st[3],st[4],st[5],st[6]])
style_sheet(ws,hdr,data,[7,16,22,6,14,9,18,12,12,9,30],
 '棉朵BloomBaby · 附件04 触达动作库与序列系数（7个分群共19个步骤）',
 notes=['口径说明：①序列系数用于TC-07预期转化率测算；②券面额=0表示该步骤无优惠券；③所有序列在Q4窗口内持续运行，步骤时点为相对触发事件的偏移；④组合渠道（邮件+SMS）按子渠道分别计成本与退订。'])
ws2=wb.create_sheet('优惠券政策')
hdr2=['规则编号','规则名称','规则内容','适用范围']
cp=[
 ('CP-01','券面额上限','单券面额≤该分群客单价均值×15%','全部优惠券'),
 ('CP-02','券使用门槛','券须设置最低消费门槛（满$30/$50/$60/$70/$80可用），门槛≥客单价均值×70%','全部优惠券'),
 ('CP-03','券有效期','新客/弃购券≤7天，复购/流失券≤7天，忠诚生日券≤30天','全部优惠券'),
 ('CP-04','每人限领','同一客户同一序列限领1张券；自然季内营销券≤2张','全部优惠券'),
 ('CP-05','券成本口径','券成本=预期转化人数×核销率60%×序列券面额均值（TC-08）','成本测算'),
]
style_sheet(ws2,hdr2,[[a,b,c,d] for a,b,c,d in cp],[10,16,80,14],
 '棉朵BloomBaby · 优惠券政策（CP-01~CP-05）',notes=None)
wb.save(os.path.join(ATT,'附件04_触达动作库与优惠政策.xlsx'))

# ---------- 附件05 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='目标与KPI'
hdr=['指标','目标值','口径说明','考核窗口']
kpi=[
 ('会员池规模','48,000人','独立站+TikTok+邮件去重合计','2025-11-01基线'),
 ('全序列预期转化人数','≥1,800人','Σ各分群预期转化人数(TC-07)','2025-11-01~12-31'),
 ('全序列预期GMV','≥$240,000','Σ预期转化人数×客单价','2025-11-01~12-31'),
 ('全序列券成本','≤$25,000','TC-08口径','2025-11-01~12-31'),
 ('单分群退订人数','≤分群可触达人数×2%','TC-02退订率累计估算','2025-11-01~12-31'),
 ('频控合规','全部步骤7天窗口触达≤4次','TC-04常规期上限','持续'),
 ('大促周频控','全部步骤7天窗口触达≤6次','TC-04放宽期上限','双11/黑五/圣诞周'),
]
style_sheet(ws,hdr,kpi,[18,16,44,20],'棉朵BloomBaby · 附件05 目标与KPI口径',
 notes=['说明：KPI目标为本次旅程设计的验收基准；测算值以附件02~04规则复算为准。'])
wb.save(os.path.join(ATT,'附件05_目标与KPI口径.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='旅程步骤总表'
hdr=['分群','序列','步骤','触发时点','渠道','动作类型','券面额(USD)','券门槛','券有效期','覆盖人数','单触成本(USD)','内容要点']
data=[]
for f in funnel:
    for i,st in enumerate(f['steps'],1):
        # 单触成本：组合渠道按加权? 取子渠道成本合计
        ch=st[1]; cost=0
        for sub in ch.split('+'): cost+=CHAN_COST_SPLIT[sub][0]
        data.append([f['seg'],f['sname'],i,st[0],st[1],st[2],st[3],st[4],st[5],f['reach'],cost,st[6]])
style_sheet(ws,hdr,data,[7,20,6,14,9,16,11,10,9,10,13,30],
 '棉朵BloomBaby · Q4客户触达旅程设计表 · Sheet1 旅程步骤总表（7分群19步骤）',
 notes=['口径：覆盖人数=分群人数×可触达率(TC-06)，各步骤全量覆盖可触达人群；单触成本=组合渠道子渠道成本合计(TC-01)；券面额=0为无券步骤。'])

ws2=wb.create_sheet('转化漏斗测算')
hdr2=['分群','人数','可触达人数','基准转化率%','序列系数','预期转化率%','预期转化人数','客单价(USD)','预期GMV(USD)','序列券面额均值','券成本(USD)','触达成本(USD)','退订人数','净贡献(USD)','ROI']
data2=[]
for f in funnel:
    data2.append([f['seg'],f['num'],f['reach'],f['base'],f['coef'],f['exp_rate'],f['conv'],f['aov'],f['gmv'],
        f['avg_cpn'],f['cpn_cost'],f['touch_cost'],f['unsub'],f['net'],f['roi']])
style_sheet(ws2,hdr2,data2,[7,9,11,12,9,12,12,11,12,14,11,12,10,13,7],
 '棉朵BloomBaby · 转化漏斗测算（TC-05/07/08口径）',
 notes=['口径：预期转化率=基准×序列系数(TC-07)；预期转化人数=可触达×预期率取整；券成本=预期转化×60%×券面额均值(TC-08)；触达成本=Σ步骤覆盖×单触成本；净贡献=预期GMV−券成本−触达成本。'])

ws3=wb.create_sheet('频控与合规校验')
hdr3=['分群','序列','步骤数','序列跨度','单周最大触达次数','频控上限(常规/大促)','合规判定','券政策合规(CP-01/02)','退订估算(人)','说明']
data3=[]
for f in funnel:
    n=len(f['steps'])
    # 序列跨度：按时点文本粗估
    span={'S1':'7天','S2':'72h','S3':'45天','S4':'60天+月度','S4B':'45天+月度+大促','S5':'生日月+黑五前14天','S6':'14天'}[f['seg']]
    # 单周最大触达：S1=3(D0,D3,D7),S2=3,S3=2(D1,D14近,D45),S4=1-2,S4B=2,S5=1,S6=2(D0,D7)
    maxw={'S1':3,'S2':3,'S3':1,'S4':2,'S4B':3,'S5':2,'S6':2}[f['seg']]
    coupons=[float(st[3]) for st in f['steps'] if float(st[3])>0]
    cpn_ok=all(c<=f['aov']*0.15+1e-9 for c in coupons) if coupons else True
    # CP-02门槛合规：解析"满$X可用"中的X
    import re as _re
    mins=[]
    for st in f['steps']:
        if float(st[3])>0:
            m=_re.search(r'\$?(\d+)',st[4])
            mins.append(int(m.group(1)) if m else 0)
    cpn_min_ok=all(v>=f['aov']*0.7-1e-9 for v in mins) if mins else True
    data3.append([f['seg'],f['sname'],n,span,maxw,'4次/6次','合规' if maxw<=4 else '超限',
        '合规' if (cpn_ok and cpn_min_ok) else '超限',f['unsub'],'单周最大触达=任一7天窗口内步骤数；券面额≤客单×15%且门槛≥客单×70%(CP-01/02)'])
style_sheet(ws3,hdr3,data3,[7,20,7,16,14,10,9,14,10,30],
 '棉朵BloomBaby · 频控与合规校验',
 notes=['口径：单周最大触达次数=序列内任一7天滑动窗口的最大步骤数；频控上限常规4次/大促周6次(TC-04)；券面额合规=全部券≤客单价×15%(CP-01)；退订估算=Σ步骤覆盖×子渠道退订率(TC-02)。'])

ws4=wb.create_sheet('汇总')
rows4=[['会员池总人数','48,000','附件01六分群合计'],
 ['分群数','7','S4复购拆分为2单/3单两档'],
 ['旅程步骤总数',sum(len(f['steps']) for f in funnel),'19个步骤'],
 ['可触达人数合计',f"{summary['reach_total']:,}",'Σ分群人数×可触达率'],
 ['预期转化人数合计',f"{summary['conv_total']:,}",'Σ可触达×预期转化率(TC-07)'],
 ['预期GMV合计(USD)',f"${summary['gmv_total']:,.0f}",'Σ预期转化×客单价'],
 ['券成本合计(USD)',f"${summary['cpn_total']:,.2f}",'TC-08口径'],
 ['触达成本合计(USD)',f"${summary['touch_total']:,.2f}",'TC-01单价×覆盖'],
 ['退订人数估算',f"{summary['unsub_total']:,.1f}",'TC-02：Σ步骤覆盖×子渠道退订率'],
 ['净贡献合计(USD)',f"${summary['net_total']:,.0f}",'预期GMV−券成本−触达成本'],
 ['KPI核对','预期转化≥1,800/GMV≥$240,000/券成本≤$25,000','以附件05目标为准，实测值见漏斗表']]
style_sheet(ws4,['指标','数值','口径说明'],rows4,[30,20,44],'棉朵BloomBaby · 旅程设计汇总指标',notes=None)
wb.save(os.path.join(DEL,'Q4客户触达旅程设计表.xlsx'))
print('DELIVERABLE DONE')
