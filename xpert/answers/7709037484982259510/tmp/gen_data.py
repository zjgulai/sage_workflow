#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037484982259510 · 客户生命周期运营工作流/设计客户触达旅程
孕妈人群全孕期旅程（孕早/孕中/孕晚→产后0-6月，母婴品类专属）。
生成 attachments(5份xlsx) + deliverables + tmp/stats.json。
孕妈池=独立站孕产标签+TikTok Shop母婴类目买家+邮件订阅孕产兴趣 去重36,000人（Amazon买家不可触达不在池内）。
"""
import json, os, re
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT=os.path.join(BASE,'attachments'); DEL=os.path.join(BASE,'deliverables'); TMP=os.path.join(BASE,'tmp')
os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True); os.makedirs(TMP,exist_ok=True)

# ============ 1. 孕期阶段（4个互斥阶段，合计36,000） ============
# seg,阶段名,定义,人数,客单价USD,基准转化率%,可触达率%,核心品类,备注
SEGS=[
 ('P1','孕早期','孕1-13周（按预产期倒推）',9000,58,7.0,68,'叶酸/孕期营养品/防孕吐/孕妇装','信息获取期，决策谨慎，内容驱动为主'),
 ('P2','孕中期','孕14-27周',12000,66,9.5,72,'妊娠纹护理/孕妇枕/营养品/婴儿房灵感','状态稳定期，品类拓展窗口'),
 ('P3','孕晚期','孕28-40周',9600,92,14.0,75,'待产包/纸尿裤NB/奶粉/奶瓶/婴儿床品','囤货高峰期，客单价与转化最高'),
 ('P4','产后0-6月','分娩后≤180天',5400,105,16.5,70,'纸尿裤/奶粉/哺乳用品/婴儿洗护/月龄玩具','刚需复购期，订阅制潜力'),
]
TOTAL=sum(s[3] for s in SEGS)
assert TOTAL==36000

# ============ 2. 触达序列（触发=进入该阶段，时点为相对偏移） ============
# (阶段, 序列名, 系数, [(时点,渠道,动作,券面额,券门槛,券有效期,内容要点)])
SEQ={
 'P1':('孕早期安心入门序列',1.20,[
   ('入段D0','邮件','孕期指南+孕早期品类包','5','满$42可用','7天','产检时间表+叶酸/营养品选购指南'),
   ('入段D7','邮件','孕早期Q&A+真实孕妈晒单','0','—','—','孕吐应对/饮食禁忌内容，无促销'),
   ('入段D21','Push','孕早期用品清单提醒','6','满$45可用','7天','浏览未购触发，清单式推送'),
 ]),
 'P2':('孕中期品类拓展序列',1.15,[
   ('入段D0','邮件','孕中期护理清单','8','满$48可用','7天','妊娠纹护理/孕妇枕/营养品主推'),
   ('入段D14','邮件','婴儿房灵感+大件提前看','0','—','—','婴儿床/推车/安全座椅对比内容'),
   ('入段D28','邮件','会员日孕妈专享提醒','0','—','—','月度会员日权益+积分双倍'),
 ]),
 'P3':('孕晚期待产囤货序列',1.25,[
   ('入段D0','邮件','待产包清单+新生儿囤货指南','12','满$70可用','7天','待产包/纸尿裤NB/奶粉/洗护一站购'),
   ('入段D7','邮件','TOP孕妈囤货晒单+大件对比','0','—','—','婴儿床/推车对比评测内容'),
   ('入段D14','邮件+SMS','囤货券限时提醒','10','满$65可用','72h','限时券收口，稀缺性话术'),
   ('预产期前21天','Push','最后备货提醒+极速达','0','—','—','临近预产期兜底触达，极速达通道'),
 ]),
 'P4':('产后0-6月母婴刚需序列',1.10,[
   ('产后D0','邮件','新生儿护理指南+纸尿裤试用','8','满$75可用','7天','NB纸尿裤试用装领取+护理指南'),
   ('产后D14','邮件','按月龄用品清单','10','满$75可用','7天','纸尿裤NB→S码/奶粉1段用量提醒'),
   ('产后D45','Push','纸尿裤/奶粉补货提醒','0','—','—','按消耗周期预估补货，订阅制引导'),
   ('产后D90','邮件','月龄进阶品类+忠诚计划','10','满$80可用','14天','辅食预热/月龄玩具/忠诚计划邀请'),
 ]),
}
STEPS_TOTAL=sum(len(v[2]) for v in SEQ.values())
assert STEPS_TOTAL==14

# ============ 3. 渠道参数（沿用触达口径） ============
CHAN_COST_SPLIT={'邮件':(0.002,0.003),'SMS':(0.025,0.008),'Push':(0.004,0.0)}
COVER_RATE=0.60   # 券核销率（附件03 TC-05）

# ============ 4. 计算引擎 ============
funnel=[]
for s,n,df,num,aov,base,tr,cat,note0 in SEGS:
    sname,coef,steps=SEQ[s]
    reach=num*tr/100.0
    exp_rate=base*coef
    conv=reach*exp_rate/100.0
    conv_r=round(conv)
    gmv=conv_r*aov
    coupons=[float(st[3]) for st in steps if float(st[3])>0]
    avg_cpn=sum(coupons)/len(coupons) if coupons else 0
    cpn_cost=conv*COVER_RATE*avg_cpn
    touch_cost=0; unsub=0
    for st in steps:
        for sub in st[1].split('+'):
            c,u=CHAN_COST_SPLIT[sub]
            touch_cost+=reach*c
            unsub+=reach*u
    touch_cost=round(touch_cost,2); unsub=round(unsub,1)
    net=gmv-cpn_cost-touch_cost
    funnel.append(dict(seg=s,name=n,df=df,num=num,aov=aov,base=base,tr=tr,cat=cat,note=note0,
        reach=round(reach),exp_rate=round(exp_rate,3),conv=conv_r,conv_exact=round(conv,2),
        gmv=round(gmv,2),avg_cpn=round(avg_cpn,4),cpn_cost=round(cpn_cost,2),
        touch_cost=touch_cost,unsub=unsub,net=round(net,2),
        sname=sname,coef=coef,steps=steps,
        roi=round(gmv/(cpn_cost+touch_cost),1) if (cpn_cost+touch_cost)>0 else None))

summary=dict(total=TOTAL,segs=len(SEGS),steps_total=STEPS_TOTAL,
    reach_total=sum(f['reach'] for f in funnel),
    conv_total=sum(f['conv'] for f in funnel),
    gmv_total=round(sum(f['gmv'] for f in funnel),2),
    cpn_total=round(sum(f['cpn_cost'] for f in funnel),2),
    touch_total=round(sum(f['touch_cost'] for f in funnel),2),
    unsub_total=round(sum(f['unsub'] for f in funnel),1),
    net_total=round(sum(f['net'] for f in funnel),2))

# 单周最大触达（任一7天滑动窗口内步骤数，含端点；事件触发步按最坏重叠计）
MAXW={'P1':2,'P2':1,'P3':3,'P4':1}
# 券合规：CP-01 面额≤客单价×15%；CP-02 门槛≥客单价×70%
for f in funnel:
    coupons=[float(st[3]) for st in f['steps'] if float(st[3])>0]
    f['cpn_cap']=round(f['aov']*0.15,2)
    f['cpn_min_line']=round(f['aov']*0.70,2)
    f['cpn_ok']=all(c<=f['cpn_cap']+1e-9 for c in coupons)
    mins=[]
    for st in f['steps']:
        if float(st[3])>0:
            m=re.search(r'\$(\d+)',st[4]); mins.append(int(m.group(1)))
    f['mins']=mins
    f['cpn_min_ok']=all(v>=f['cpn_min_line']-1e-9 for v in mins)
    f['unsub_pct']=round(f['unsub']/f['reach']*100,2)
    assert f['cpn_ok'] and f['cpn_min_ok'], (f['seg'],f['cpn_cap'],coupons,mins)
    assert MAXW[f['seg']]<=3
    assert f['unsub']<=f['reach']*0.02

# KPI（附件05）
KPI=dict(conv_target=1500,gmv_target=220000,cpn_cap_total=22000,freq_normal=3,freq_peak=5,unsub_pct_cap=2.0)
assert summary['conv_total']>=KPI['conv_target']
assert summary['gmv_total']>=KPI['gmv_target']
assert summary['cpn_total']<=KPI['cpn_cap_total']

stats=dict(base_date='2025-11-15',window='2025-11-15~2026-01-31',summary=summary,kpi=KPI,
    funnel=[{k:v for k,v in f.items() if k!='steps'} for f in funnel],maxw=MAXW)
json.dump(stats,open(os.path.join(TMP,'stats.json'),'w'),ensure_ascii=False,indent=1)
print(json.dumps(summary,ensure_ascii=False,indent=1))
for f in funnel:
    print(f"{f['seg']:3s} {f['name']:8s} 人数{f['num']:6d} 可触达{f['reach']:5d} 预期率{f['exp_rate']:6.3f}% 转化{f['conv']:5d} GMV${f['gmv']:>10,.0f} 券${f['cpn_cost']:>9,.2f} 触达${f['touch_cost']:>7,.2f} 退订{f['unsub']:5.1f} 净${f['net']:>11,.2f}")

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
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes=ws.cell(start_row+(2 if notes else 1)+1,1)

# ---------- 附件01 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='阶段定义与流转'
hdr=['规则编号','阶段','定义','判定规则','人数(人)','占孕妈池比']
rules=[
 ('PS-01','孕早期','孕1-13周','预产期自报或首购孕期品类回填，孕周=40-距预产期周数∈[1,13]','9,000','25.0%'),
 ('PS-02','孕中期','孕14-27周','孕周∈[14,27]','12,000','33.3%'),
 ('PS-03','孕晚期','孕28-40周','孕周∈[28,40]','9,600','26.7%'),
 ('PS-04','产后0-6月','分娩后≤180天','已回填分娩日期 AND 距分娩≤180天','5,400','15.0%'),
 ('PS-05','阶段流转','孕周推进自动流转','孕周跨阶段边界即触发下一序列；原序列未发步骤终止，已发步骤不补发','—','—'),
 ('PS-06','退出规则','标签失效/客户主动退出','预产期回填被取消且180天无孕产品类行为→退出孕妈池；客户一键退出即时生效','—','—'),
]
style_sheet(ws,hdr,rules,[9,12,26,52,10,10],
 '棉朵BloomBaby · 全孕期触达旅程项目 · 附件01 孕妈阶段定义与流转规则（基准2025-11-15）',
 notes=['口径说明：①4个阶段互斥且穷尽孕妈池36,000人（多胞胎/二胎按同一孕妈只计一次）；②判定优先级：产后>孕晚>孕中>孕早（满足高阶规则者归入高阶阶段）；③孕妈池=独立站孕产标签（预产期自报）+TikTok Shop母婴类目买家+邮件订阅勾选孕产兴趣 去重合计；④Amazon买家数据受平台限制不可触达，不在本池范围；⑤孕周数据缺失者不入池。'])
wb.save(os.path.join(ATT,'附件01_孕妈阶段定义与流转规则.xlsx'))

# ---------- 附件02 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='孕妈池数据'
hdr=['阶段代码','阶段','人数(人)','占比%','客单价均值(USD)','基准转化率%','可触达率%','核心品类需求','备注']
data=[]
for s,n,df,num,aov,base,tr,cat,note0 in SEGS:
    data.append([s,n,num,round(num/TOTAL*100,1),aov,base,tr,cat,note0])
style_sheet(ws,hdr,data,[9,12,10,8,14,12,11,40,34],
 '棉朵BloomBaby · 附件02 孕妈人群池数据与品类需求映射（2025-11-15快照）',
 notes=['口径说明：①基准转化率=该阶段在常规运营（无专项序列）下的历史30天转化率基准；②可触达率=阶段中至少一个可触达渠道（邮件/SMS/Push）有效的孕妈占比；③客单价均值为该阶段孕妈近12月成交客单价；④核心品类需求=该阶段孕妈TOP购买类目（决定序列内容方向）。'])
wb.save(os.path.join(ATT,'附件02_孕妈人群池数据与品类需求.xlsx'))

# ---------- 附件03 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='触达渠道规则'
hdr=['规则编号','规则名称','规则内容','数值/参数']
rules=[
 ('TC-01','渠道单触成本','邮件$0.002/封、SMS$0.025/条、Push$0.004/次；组合渠道按子渠道分别计','单触成本表'),
 ('TC-02','退订率假设','邮件单次营销触达退订率0.3%、SMS单次退订率0.8%、Push不计退订；退订孕妈当季不再接收营销触达','退订率表'),
 ('TC-03','发送时段','营销触达仅允许北京时间8:00-22:00；产后0-6月阶段SMS/Push在22:00-次日8:00一律禁发（哺乳与睡眠时段）','时段规则'),
 ('TC-04','频控上限','同一孕妈7天内营销触达≤3次（孕期敏感期从严，低于普通客户4次）；圣诞周(12-15~12-21)、年货节周(01-19~01-25)放宽至≤5次','频控阈值'),
 ('TC-05','券核销率','优惠券预计核销率=预期转化人数×60%（核销=实际下单使用）','核销率'),
 ('TC-06','可触达口径','可触达人数=阶段人数×可触达率；各步骤默认全量覆盖可触达孕妈，步骤间去重不重复计人','覆盖口径'),
 ('TC-07','转化归因','序列预期转化率=基准转化率×序列系数（系数见附件04）；预期转化人数=可触达人数×预期转化率，四舍五入取整','计算口径'),
 ('TC-08','成本口径','触达成本=Σ各步骤(可触达人数×子渠道单触成本)；券成本=预期转化人数×核销率60%×序列券面额均值（各券面额算术平均）','成本口径'),
]
style_sheet(ws,hdr,rules,[10,16,88,20],
 '棉朵BloomBaby · 附件03 触达渠道与频控规则（TC-01~TC-08，本次设计唯一判定依据）',
 notes=['说明：以上规则为孕期触达频控、成本与转化测算的唯一判定依据；未定义口径不得自行假设。孕期敏感期频控严于普通客户。'])
ws2=wb.create_sheet('渠道参数')
hdr2=['渠道','单触成本(USD)','退订率%','适用场景','说明']
data2=[['邮件',0.002,0.3,'序列主力，图文丰富','独立站EDM+TikTok店铺邮件'],
 ['SMS',0.025,0.8,'高优先级节点','仅用于券提醒与囤货收口'],
 ['Push',0.004,0,'App推送','清单提醒/补货/预产期兜底'],
 ['TikTok私信',0.010,0.5,'达人粉丝触达','本次序列未使用，备选']]
style_sheet(ws2,hdr2,data2,[12,14,10,18,34],'棉朵BloomBaby · 渠道参数表',notes=None)
wb.save(os.path.join(ATT,'附件03_触达渠道与频控规则.xlsx'))

# ---------- 附件04 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='触达动作库'
hdr=['阶段','序列名称','序列系数','步骤','触发时点','渠道','动作类型','优惠券面额(USD)','券门槛','券有效期','内容要点']
data=[]
for s,n,df,num,aov,base,tr,cat,note0 in SEGS:
    sname,coef,steps=SEQ[s]
    for i,st in enumerate(steps,1):
        data.append([s,n,f'{sname}(系数{coef})',i,st[0],st[1],st[2],st[3],st[4],st[5],st[6]])
style_sheet(ws,hdr,data,[7,12,24,6,14,9,26,12,12,9,32],
 '棉朵BloomBaby · 附件04 孕期触达动作库与序列系数（4个阶段共14个步骤）',
 notes=['口径说明：①序列系数用于TC-07预期转化率测算；②券面额=0表示该步骤无优惠券；③序列触发=进入该阶段(PS-05流转即触发)，时点为相对入段/分娩/预产期的偏移；④组合渠道（邮件+SMS）按子渠道分别计成本与退订。'])
ws2=wb.create_sheet('优惠券政策')
hdr2=['规则编号','规则名称','规则内容','适用范围']
cp=[
 ('CP-01','券面额上限','单券面额≤该阶段客单价均值×15%','全部优惠券'),
 ('CP-02','券使用门槛','券须设置最低消费门槛（满$42/$45/$48/$65/$70/$75/$80可用），门槛≥客单价均值×70%','全部优惠券'),
 ('CP-03','券有效期','孕期券≤7天；产后月龄券≤14天；限时收口券≤72h','全部优惠券'),
 ('CP-04','每人限领','同一孕妈在同一序列的同一发券步骤限领1次；自然季内累计营销券≤4张','全部优惠券'),
 ('CP-05','券成本口径','券成本=预期转化人数×核销率60%×序列券面额均值（TC-08）','成本测算'),
]
style_sheet(ws2,hdr2,[[a,b,c,d] for a,b,c,d in cp],[10,16,82,14],
 '棉朵BloomBaby · 优惠券政策（CP-01~CP-05）',notes=None)
wb.save(os.path.join(ATT,'附件04_孕期触达动作库与优惠政策.xlsx'))

# ---------- 附件05 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='目标与KPI'
hdr=['指标','目标值','口径说明','考核窗口']
kpi=[
 ('孕妈池规模','36,000人','独立站孕产标签+TikTok母婴买家+邮件孕产兴趣 去重合计','2025-11-15基线'),
 ('全序列预期转化人数','≥1,500人','Σ各阶段预期转化人数(TC-07)','2025-11-15~2026-01-31'),
 ('全序列预期GMV','≥$220,000','Σ预期转化人数×客单价','2025-11-15~2026-01-31'),
 ('全序列券成本','≤$22,000','TC-08口径','2025-11-15~2026-01-31'),
 ('单阶段退订人数','≤阶段可触达人数×2%','TC-02退订率累计估算','2025-11-15~2026-01-31'),
 ('频控合规','全部步骤7天窗口触达≤3次','TC-04孕期常规期上限','持续'),
 ('大促周频控','全部步骤7天窗口触达≤5次','TC-04放宽期上限','圣诞周/年货节周'),
 ('产后时段合规','产后序列22:00-08:00零Push/SMS','TC-03产后禁发时段','持续'),
]
style_sheet(ws,hdr,kpi,[22,18,46,22],'棉朵BloomBaby · 附件05 阶段目标与KPI口径',
 notes=['说明：KPI目标为本次全孕期旅程设计的验收基准；测算值以附件02~04规则复算为准。'])
wb.save(os.path.join(ATT,'附件05_阶段目标与KPI口径.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='旅程步骤总表'
hdr=['阶段','序列','步骤','触发时点','渠道','动作类型','券面额(USD)','券门槛','券有效期','覆盖人数','单触成本(USD)','内容要点']
data=[]
for f in funnel:
    for i,st in enumerate(f['steps'],1):
        cost=sum(CHAN_COST_SPLIT[sub][0] for sub in st[1].split('+'))
        data.append([f['seg'],f['sname'],i,st[0],st[1],st[2],st[3],st[4],st[5],f['reach'],round(cost,3),st[6]])
style_sheet(ws,hdr,data,[7,22,6,14,9,26,11,10,9,10,13,32],
 '棉朵BloomBaby · 全孕期客户触达旅程设计表 · Sheet1 旅程步骤总表（4阶段14步骤）',
 notes=['口径：覆盖人数=阶段人数×可触达率(TC-06)，各步骤全量覆盖可触达孕妈；单触成本=组合渠道子渠道成本合计(TC-01)；券面额=0为无券步骤。'])

ws2=wb.create_sheet('分阶段漏斗测算')
hdr2=['阶段','人数','可触达人数','基准转化率%','序列系数','预期转化率%','预期转化人数','客单价(USD)','预期GMV(USD)','序列券面额均值','券成本(USD)','触达成本(USD)','退订人数','净贡献(USD)','ROI']
data2=[]
for f in funnel:
    data2.append([f['seg'],f['num'],f['reach'],f['base'],f['coef'],f['exp_rate'],f['conv'],f['aov'],f['gmv'],
        round(f['avg_cpn'],2),f['cpn_cost'],f['touch_cost'],f['unsub'],f['net'],f['roi']])
style_sheet(ws2,hdr2,data2,[7,9,11,12,9,12,12,11,13,14,12,12,10,13,7],
 '棉朵BloomBaby · 分阶段转化漏斗测算（TC-05/07/08口径）',
 notes=['口径：预期转化率=基准×序列系数(TC-07)；预期转化人数=可触达×预期率取整；券成本=预期转化×60%×券面额均值(TC-08)；触达成本=Σ步骤覆盖×单触成本；净贡献=预期GMV−券成本−触达成本。'])

ws3=wb.create_sheet('频控与合规校验')
hdr3=['阶段','序列','步骤数','序列跨度','单周最大触达次数','频控上限(常规/大促周)','合规判定','券面额上限','券合规(CP-01/02)','退订估算(人)','退订占比','说明']
data3=[]
span={'P1':'21天','P2':'28天','P3':'14天+预产期前21天兜底','P4':'90天'}
for f in funnel:
    maxw=MAXW[f['seg']]
    data3.append([f['seg'],f['sname'],len(f['steps']),span[f['seg']],maxw,'3次/5次',
        '合规' if maxw<=3 else '超限',f"${f['cpn_cap']}（门槛≥${f['cpn_min_line']}）",
        '合规' if (f['cpn_ok'] and f['cpn_min_ok']) else '超限',f['unsub'],f"{f['unsub_pct']}%",
        '单周最大触达=任一7天窗口内步骤数（P3含预产期前21天兜底步最坏重叠）；券面额≤客单×15%且门槛≥客单×70%(CP-01/02)'])
style_sheet(ws3,hdr3,data3,[7,22,7,22,14,12,9,20,13,10,9,40],
 '棉朵BloomBaby · 频控与合规校验',
 notes=['口径：单周最大触达次数=序列内任一7天滑动窗口的最大步骤数；频控上限孕期常规3次/大促周5次(TC-04)；券面额合规=全部券≤客单价×15%(CP-01)；退订估算=Σ步骤覆盖×子渠道退订率(TC-02)；产后步骤均排入8:00-22:00窗口(TC-03)。'])

ws4=wb.create_sheet('汇总')
rows4=[['孕妈池总人数','36,000','附件01四阶段合计'],
 ['阶段数','4','孕早/孕中/孕晚/产后0-6月(PS-01~04)'],
 ['旅程步骤总数',STEPS_TOTAL,'4个序列共14个步骤'],
 ['可触达人数合计',f"{summary['reach_total']:,}",'Σ阶段人数×可触达率'],
 ['预期转化人数合计',f"{summary['conv_total']:,}",'Σ可触达×预期转化率(TC-07)'],
 ['预期GMV合计(USD)',f"${summary['gmv_total']:,.0f}",'Σ预期转化×客单价'],
 ['券成本合计(USD)',f"${summary['cpn_total']:,.2f}",'TC-08口径'],
 ['触达成本合计(USD)',f"${summary['touch_total']:,.2f}",'TC-01单价×覆盖'],
 ['退订人数估算',f"{summary['unsub_total']:,.1f}",'TC-02：Σ步骤覆盖×子渠道退订率'],
 ['净贡献合计(USD)',f"${summary['net_total']:,.0f}",'预期GMV−券成本−触达成本'],
 ['KPI核对','转化≥1,500/GMV≥$220,000/券成本≤$22,000/退订≤2%/频控≤3','以附件05目标为准，实测值见漏斗表']]
style_sheet(ws4,['指标','数值','口径说明'],rows4,[30,44,46],'棉朵BloomBaby · 全孕期旅程设计汇总指标',notes=None)
wb.save(os.path.join(DEL,'全孕期客户触达旅程设计表.xlsx'))
print('DELIVERABLE DONE')
