#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056306957700907 · 会员体系与权益工作流/核验会员权益发放（B3）
场景：棉朵BloomBaby会员体系（独立站+小程序），基准日2025-11-01。
2025年10月权益发放批次MEM-2025-10已于11-01执行，需完成发放正确性核验。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
random.seed(20251101)

N_MEM = 72
TIERS = ['黑卡','金卡','银卡','普通']
TIER_W = [0.10,0.22,0.33,0.35]          # 黑金银普权重
POINT_RATE = {'普通':5,'银卡':10,'金卡':15,'黑卡':20}   # 消费积分/美元（MB-01）
TIER_MONTH_PT = {'普通':0,'银卡':100,'金卡':300,'黑卡':500}  # 等级月度积分（MB-03）
ACTIVE_PT = 200; ACTIVE_DAYS = 10        # 活跃积分与门槛（MB-02）
BDAY_AMT = 10.0; BDAY_MONTHS = {9,10}    # 生日券$10，覆盖9/10月生日（MB-04）
UPG_COUPON = 20.0; UPG_PT = 500          # 升级礼包（MB-05）
BATCH = 'MEM-2025-10'; BATCH_DATE = '2025-11-01'

# ============ 会员主数据（附件02） ============
CHANNELS = ['Shopify独立站','小程序','天猫国际']
CH_W = [0.55,0.30,0.15]
members=[]
for i in range(N_MEM):
    mid='M-%04d'%(i+1)
    tier=random.choices(TIERS,TIER_W)[0]
    prev=tier
    # 约8人10月内升级：上一等级低于当前
    if random.random()<0.11:
        order=['普通','银卡','金卡','黑卡']; cur=order.index(tier)
        if cur>0: prev=order[random.randint(0,cur-1)]
    birth_m=random.randint(1,12)
    login=random.randint(0,28)
    status='冻结' if random.random()<0.03 else '正常'
    members.append(dict(id=mid,tier=tier,prev_tier=prev,
        ch=random.choices(CHANNELS,CH_W)[0],
        reg_date='202%d-%02d-%02d'%(random.randint(3,5),random.randint(1,12),random.randint(1,28)),
        birth_m=birth_m,login=login,status=status,
        bal=random.randint(200,9000)))
# 确保边界案例：生日月覆盖、登录恰=10天、升级、冻结
members[0].update(birth_m=10,login=10,status='正常')   # 生日+登录贴线
members[1].update(birth_m=9,tier='金卡',prev_tier='银卡',login=15)  # 升级+9月生日
members[2].update(tier='黑卡',prev_tier='金卡',login=20,status='冻结')  # 冻结升级会员
members[3].update(birth_m=10,login=9,tier='银卡')      # 生日但登录9天
# 修正重复id风险无

# ============ 会员订单明细（附件03）：10月订单 ============
orders=[]
order_n=0
for m in members:
    n_ord = 0 if m['status']=='冻结' and random.random()<0.8 else random.choices([0,1,2,3,4,5],[15,25,25,18,12,5])[0]
    for _ in range(n_ord):
        order_n+=1
        amt=round(random.uniform(8,220),2)
        orders.append(dict(mid=m['id'],date='2025-10-%02d'%random.randint(1,31),
            amt=amt,ch=random.choices(CHANNELS,[0.5,0.32,0.18])[0],
            sku_hint=random.choice(['纸尿裤NB-DB01','奶瓶BF-150','床品BS-4P','湿巾FW-80','床垫CM-90','积木TK-100','护臀膏CM-50','吸管杯SC-250'])))
# 给部分会员补单确保积分差异可见；并保证注入目标有订单/等级前提
spent_pre={}
for o in orders: spent_pre[o['mid']]=spent_pre.get(o['mid'],0)+o['amt']
for mid in ('M-0007','M-0030'):
    if spent_pre.get(mid,0)==0:
        orders.append(dict(mid=mid,date='2025-10-15',amt=round(random.uniform(50,120),2),
            ch='Shopify独立站',sku_hint='纸尿裤NB-DB01'))
members[10]['tier']='金卡'; members[10]['prev_tier']='银卡'  # M-0011 金卡（E2等级月度积分漏发）
print('会员%d 订单%d行'%(len(members),len(orders)))

# ============ 应发权益计算（MB-01~05） ============
spent={}
for o in orders: spent[o['mid']]=spent.get(o['mid'],0)+o['amt']

entitled={}   # mid -> dict of benefit->amount
for m in members:
    mid=m['id']; e={}
    if m['status']=='冻结':
        entitled[mid]=e; continue   # 冻结会员应发全为0（MB-07）
    # MB-01 消费积分
    pt=round(spent.get(mid,0)*POINT_RATE[m['tier']])
    if pt>0: e['消费积分']=pt
    # MB-02 活跃积分
    if m['login']>=ACTIVE_DAYS: e['活跃积分']=ACTIVE_PT
    # MB-03 等级月度积分
    tp=TIER_MONTH_PT[m['tier']]
    if tp>0: e['等级月度积分']=tp
    # MB-04 生日券
    if m['birth_m'] in BDAY_MONTHS: e['生日券']=BDAY_AMT
    # MB-05 升级礼包（等级序：普通<银卡<金卡<黑卡）
    order_=['普通','银卡','金卡','黑卡']
    if order_.index(m['tier'])>order_.index(m['prev_tier']):
        e['升级礼包券']=UPG_COUPON; e['升级礼包积分']=UPG_PT
    entitled[mid]=e

# ============ 实发记录生成（附件04）+ 注入差异 ============
# 正常实发=应发；注入以下错误：
#  E1 少发消费积分：M-0007 按90%发放
#  E2 漏发等级月度积分：M-0011 金卡未发300
#  E3 多发活跃积分：M-0015 发300而非200
#  E4 错发对象：M-0020 银卡生日券$10 实际发给 M-0021（M-0021生日月=5月不应发）
#  E5 重复发放生日券：M-0025 生日月=10 发了两张$10券
#  E6 冻结会员 M-0003(黑卡冻结)被错误发放等级月度积分500+生日?不，冻结会员不发任何 → 给M-0003发等级月度积分500=错发
#  E7 升级礼包漏发积分：M-0002(金卡升级)券$20发了但500积分漏发
#  E8 消费积分多发：M-0030 按110%发放
#  E9 活跃积分门槛误用：M-0033 登录9天被发200活跃积分（不应发）
ERR=dict(
 E1=('M-0007','消费积分','scale',0.90),
 E2=('M-0011','等级月度积分','zero',0),
 E3=('M-0015','活跃积分','set',300),
 E4a=('M-0020','生日券','zero',0),       # 应发对象未收到
 E4b=('M-0021','生日券','add',10.0),     # 非应发对象收到
 E5=('M-0025','生日券','dup',10.0),      # 重复发放第二张
 E6=('M-0003','等级月度积分','add',500), # 冻结会员错发
 E7=('M-0002','升级礼包积分','zero',0),  # 升级礼包积分漏发（券已发）
 E8=('M-0030','消费积分','scale',1.10),
 E9=('M-0033','活跃积分','add',200),     # 登录9天不应发活跃积分
)
# 校验注入目标存在性
idset={m['id'] for m in members}
for k,v in ERR.items():
    assert v[0] in idset, (k,v)
# M-0021生日月需≠{9,10}，M-0025生日月=10，M-0033登录=9
members[20]['birth_m']=5   # M-0021 index20
members[24]['birth_m']=10  # M-0025 index24
members[32]['login']=9     # M-0033 index32
members[19]['birth_m']=10  # M-0020 index19 生日券应发对象
members[14]['login']=12    # M-0015 index14 活跃积分应发对象
members[2]['status']='冻结' # M-0003 冻结黑卡
# 重建entitled（成员属性已改）
entitled={}
for m in members:
    mid=m['id']; e={}
    if m['status']=='冻结': entitled[mid]=e; continue
    pt=round(spent.get(mid,0)*POINT_RATE[m['tier']])
    if pt>0: e['消费积分']=pt
    if m['login']>=ACTIVE_DAYS: e['活跃积分']=ACTIVE_PT
    tp=TIER_MONTH_PT[m['tier']]
    if tp>0: e['等级月度积分']=tp
    if m['birth_m'] in BDAY_MONTHS: e['生日券']=BDAY_AMT
    order_=['普通','银卡','金卡','黑卡']
    if order_.index(m['tier'])>order_.index(m['prev_tier']):
        e['升级礼包券']=UPG_COUPON; e['升级礼包积分']=UPG_PT
    entitled[mid]=e

# 生成实发：从应发复制，再按ERR修改
actual={}  # mid -> dict benefit->list of amounts（支持重复）
for mid,e in entitled.items():
    actual[mid]={k:[v] for k,v in e.items()}

def apply(mid,benefit,mode,val):
    d=actual.setdefault(mid,{})
    if mode=='scale':
        if benefit in d and d[benefit]: d[benefit]=[round(d[benefit][0]*val)]
    elif mode=='zero':
        if benefit in d: d[benefit]=[0]
    elif mode=='set':
        d[benefit]=[val]
    elif mode in ('add','dup'):
        d.setdefault(benefit,[]).append(val)

# E4a: M-0020生日券应发但实发0 → zero; E4b: M-0021加发
apply('M-0007','消费积分','scale',0.90)
apply('M-0011','等级月度积分','zero',0)
apply('M-0015','活跃积分','set',300)
apply('M-0020','生日券','zero',0)
apply('M-0021','生日券','add',10.0)
apply('M-0025','生日券','dup',10.0)
apply('M-0003','等级月度积分','add',500)
apply('M-0002','升级礼包积分','zero',0)
apply('M-0030','消费积分','scale',1.10)
apply('M-0033','活跃积分','add',200)

# 展开为发放记录行（每个权益实例一行）
grants=[]
for mid,bd in actual.items():
    for benefit,vals in bd.items():
        for v in vals:
            if v==0 and benefit in ('消费积分','活跃积分','等级月度积分','升级礼包积分'): continue
            if v==0: continue
            grants.append(dict(mid=mid,benefit=benefit,amount=v,batch=BATCH,date=BATCH_DATE))
print('发放记录%d行'%len(grants))

# ============ 核验计算 ============
BENEFIT_ORDER=['消费积分','活跃积分','等级月度积分','生日券','升级礼包券','升级礼包积分']
issues=[]
for m in members:
    mid=m['id']; ent=entitled.get(mid,{}); act=actual.get(mid,{})
    for b in BENEFIT_ORDER:
        exp=ent.get(b,0)
        # 实发合计与次数
        vals=act.get(b,[])
        act_sum=sum(vals); act_n=len(vals)
        exp_n=1 if exp>0 else 0
        if exp==0 and act_sum==0: continue
        if exp>0 and act_sum==0:
            issues.append(dict(mid=mid,benefit=b,exp=exp,act=0,act_n=0,cls='漏发(D-05)'))
        elif exp>0 and act_sum<exp:
            issues.append(dict(mid=mid,benefit=b,exp=exp,act=act_sum,act_n=act_n,cls='少发(D-01)'))
        elif exp>0 and act_sum>exp:
            if act_n>1: issues.append(dict(mid=mid,benefit=b,exp=exp,act=act_sum,act_n=act_n,cls='重复发放(D-04)'))
            else: issues.append(dict(mid=mid,benefit=b,exp=exp,act=act_sum,act_n=act_n,cls='多发(D-02)'))
        elif exp==0 and act_sum>0:
            issues.append(dict(mid=mid,benefit=b,exp=0,act=act_sum,act_n=act_n,cls='错发对象(D-03)'))
# E7: 升级礼包券已发$20但积分应发500实发0 → 漏发已覆盖；E8 scale→act>exp 多发
# M-0007 scale0.9 → act<exp 少发
# M-0030 scale1.1 → act>exp 多发
# M-0015 set300 vs exp200 → 多发
# M-0033 exp0 act200 → 错发对象(活跃积分)
# M-0003 冻结 exp0 act500 → 错发对象
# M-0021 生日券 exp0 act10 → 错发对象
# M-0020 生日券 exp10 act0 → 漏发
# M-0025 exp10 act20(两张) → 重复发放
# M-0011 等级月度 exp300 act0 → 漏发
# M-0002 升级礼包积分 exp500 act0 → 漏发

# 差异金额口径：积分类按"分"计，券类按"美元"计 —— 分开统计
pt_diff=sum(i['act']-i['exp'] for i in issues if i['benefit'] in ('消费积分','活跃积分','等级月度积分','升级礼包积分'))
coupon_diff=sum(i['act']-i['exp'] for i in issues if i['benefit'] in ('生日券','升级礼包券'))
n_issue=len(issues)
print('差异项%d 积分净差%d 券净差$%.1f'%(n_issue,pt_diff,coupon_diff))
for i in issues: print(' ',i)

# ============ 附件01 会员权益规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='权益规则'
hdr=['规则编号','权益项','规则内容','阈值/口径','适用对象']
rules=[
 ['MB-01','消费积分','会员当月订单实付金额×等级积分系数=应发消费积分；普通5分/美元、银卡10分/美元、金卡15分/美元、黑卡20分/美元；实付=订单成交金额（已扣促销）','积分=round(实付×系数)；无订单会员应发0','全体正常会员'],
 ['MB-02','活跃积分','当月登录天数≥10天→应发活跃积分200分','登录天数以会员中心埋点口径，10-31快照','全体正常会员'],
 ['MB-03','等级月度积分','按当前等级每月定额发放：银卡100分、金卡300分、黑卡500分、普通0','按发放日(11-01)会员等级快照','正常会员(普通除外)'],
 ['MB-04','生日券','会员生日月为2025年9月或10月→本批次发放$10生日券1张','每会员每年限1张；券有效期30天','正常会员'],
 ['MB-05','升级礼包','发放日前30天内等级上调（普通<银卡<金卡<黑卡）→$20升级券1张+500积分','按上月等级vs当前等级判定；券与积分同时发放','正常会员'],
 ['MB-06','积分有效期','会员积分有效期至当年12-31；逾期未用积分清零','本批次发放积分计入2025年度池','—'],
 ['MB-07','发放对象范围','状态=冻结会员不发放任何月度权益；权益发放批次为每月1日发放上月权益','冻结会员应发=0，实发>0属错发','全体会员'],
 ['MB-08','核验口径','应发=按MB-01~07规则逐会员逐权益计算；实发=MEM-2025-10批次发放记录汇总；差异=实发-应发','差异分类见附件05 D-01~D-05','—'],
 ['OUT-1','交付要求','输出《2025年10月会员权益发放核验报告》：应发/实发/差异汇总、差异明细（会员×权益×应发×实发×分类）、异常清单与补发/追回建议','所有数字可由附件02/03/04按MB-01~08复算','—'],
]
style_sheet(ws,hdr,rules,[10,14,72,50,16],
 '棉朵BloomBaby · 附件01 会员权益规则（MB-01~08，MEM-2025-10批次适用）',
 notes=['口径说明：①积分系数按会员当前等级(发放日快照)；②生日券覆盖2025-09与2025-10两个月生日会员；③升级礼包按"上月等级→当前等级"判定；④冻结会员应发全为0；⑤券类权益单位=美元，积分类权益单位=分，核验时分开统计。'])
wb.save(os.path.join(ATT,'附件01_会员权益规则.xlsx'))

# ============ 附件02 会员主数据 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='会员主数据'
hdr=['会员ID','当前等级','上月等级','注册渠道','注册日期','生日月','10月登录天数','10-31积分余额(分)','会员状态']
data=[[m['id'],m['tier'],m['prev_tier'],m['ch'],m['reg_date'],'%d月'%m['birth_m'],'%d天'%m['login'],'%d分'%m['bal'],m['status']] for m in members]
style_sheet(ws,hdr,data,[10,9,9,13,12,8,12,15,9],
 '棉朵BloomBaby · 附件02 会员主数据（72名会员，基准日2025-11-01）',
 notes=['口径说明：①等级序：普通<银卡<金卡<黑卡；②上月等级=2025-09-30等级快照，用于MB-05升级判定；③10月登录天数为会员中心埋点口径；④积分余额为10-31快照(发放前)，不含本批次权益；⑤会员状态=冻结者不参与本批次发放(MB-07)。'])
wb.save(os.path.join(ATT,'附件02_会员主数据.xlsx'))

# ============ 附件03 会员订单明细 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='10月订单明细'
hdr=['订单ID','会员ID','订单日期','实付金额(USD)','渠道','商品摘要']
data=[]
for i,o in enumerate(orders,1):
    data.append(['O-10-%04d'%i,o['mid'],o['date'],'%.2f'%o['amt'],o['ch'],o['sku_hint']])
style_sheet(ws,hdr,data,[12,10,12,14,13,16],
 '棉朵BloomBaby · 附件03 会员10月订单明细（%d笔）'%len(orders),
 notes=['口径说明：①实付金额=订单成交金额(已扣促销/优惠券)，USD；②仅含会员账户订单，游客单不计；③退款订单已按净额计入实付(10月无大额退款)；④消费积分基数=该会员10月实付合计。'])
wb.save(os.path.join(ATT,'附件03_会员订单明细.xlsx'))

# ============ 附件04 权益发放记录 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='发放记录'
hdr=['发放记录ID','会员ID','权益类型','发放内容','数量/金额','批次号','发放时间']
data=[]
BENEFIT_UNIT={'消费积分':'分','活跃积分':'分','等级月度积分':'分','升级礼包积分':'分',
              '生日券':'USD','升级礼包券':'USD'}
for i,g in enumerate(sorted(grants,key=lambda x:(x['mid'],x['benefit'])),1):
    unit=BENEFIT_UNIT[g['benefit']]
    val='%.0f%s'%(g['amount'],unit) if unit=='分' else '$%.0f'%g['amount']
    data.append(['G-10-%04d'%i,g['mid'],g['benefit'],val,'%d'%g['amount'],g['batch'],g['date']+' 09:00'])
style_sheet(ws,hdr,data,[12,10,14,14,10,13,16],
 '棉朵BloomBaby · 附件04 MEM-2025-10权益发放记录（%d条）'%len(grants),
 notes=['口径说明：①本表为会员系统实际发放流水；②同一会员同一权益可能存在多行(重复发放)；③发放内容与数量/金额列冗余标注便于核对；④批次MEM-2025-10于2025-11-01 09:00统一执行；⑤积分类单位=分，券类单位=USD。'])
wb.save(os.path.join(ATT,'附件04_权益发放记录.xlsx'))

# ============ 附件05 发放批次与核验口径 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='批次与口径'
hdr=['项目','内容','说明']
data=[
 ['批次号','MEM-2025-10','2025年10月权益发放批次'],
 ['发放时间','2025-11-01 09:00','会员系统定时任务统一执行'],
 ['权益覆盖期','2025-10-01 ~ 2025-10-31','消费/活跃按10月行为核算'],
 ['核验基准日','2025-11-01','发放完成后T+0核验'],
 ['核验范围','72名会员×6类权益(消费积分/活跃积分/等级月度积分/生日券/升级礼包券/升级礼包积分)','冻结会员应发=0'],
 ['应发口径','按附件01 MB-01~07规则对附件02/03逐会员逐权益计算','—'],
 ['实发口径','按附件04发放记录按会员×权益汇总(券类按张数/金额，积分类按分)合计','—'],
 ['差异分类','D-01少发(0<实发<应发)/D-02多发(实发>应发且仅1次)/D-03错发对象(应发0实发>0)/D-04重复发放(同权益发放>1次)/D-05漏发(应发>0实发=0)','判定顺序：先D-05→D-01/D-02→D-04→D-03'],
 ['补发规则','少发/漏发→按差额补发并标注"补发-10"；多发/重复/错发→冻结差额权益并追回或下期抵扣','补发金额=|应发-实发|'],
 ['统计口径','积分类差异按"分"汇总，券类差异按"USD"汇总，分开列示不合并','—'],
]
style_sheet(ws,hdr,data,[16,60,50],
 '棉朵BloomBaby · 附件05 发放批次与核验口径（MEM-2025-10）',
 notes=['口径说明：①券类权益(生日券/升级礼包券)单位USD按张计；②积分类权益单位分；③D-04重复发放优先于D-02判定(同权益>1次发放即重复)；④冻结会员(MB-07)实发>0一律D-03错发对象；⑤补发建议须给出会员ID×权益×差额。'])
wb.save(os.path.join(ATT,'附件05_发放批次与核验口径.xlsx'))

# ============ deliverable 核验报告 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='核验总览'
hdr=['统计项','积分类(分)','券类(USD)','说明']
# 汇总应发/实发
def agg(dic, benefits):
    t=0
    for mid,e in dic.items():
        for b in benefits:
            if isinstance(e.get(b),list): t+=sum(e[b])
            elif e.get(b): t+=e[b]
    return t
PT_B=['消费积分','活跃积分','等级月度积分','升级礼包积分']
CP_B=['生日券','升级礼包券']
exp_pt=agg(entitled,PT_B); act_pt=0
for mid,bd in actual.items():
    for b in PT_B: act_pt+=sum(bd.get(b,[]))
exp_cp=agg(entitled,CP_B); act_cp=0
for mid,bd in actual.items():
    for b in CP_B: act_cp+=sum(bd.get(b,[]))
data=[
 ['应发权益合计','%d分'%exp_pt,'$%.0f'%exp_cp,'按MB-01~07对72会员计算'],
 ['实发权益合计','%d分'%act_pt,'$%.0f'%act_cp,'按附件04发放记录汇总'],
 ['差异净额','%+d分'%(act_pt-exp_pt),'%+.0f USD'%(act_cp-exp_cp),'实发-应发'],
 ['差异项数','%d项'%n_issue,'—','会员×权益粒度'],
 ['涉及会员数','%d名'%len(set(i['mid'] for i in issues)),'—','—'],
 ['发放记录条数','%d条'%len(grants),'—','附件04行数'],
 ['核验结论','存在%s项差异需处理'%('9' if n_issue==9 else str(n_issue)),'—','见差异明细'],
]
style_sheet(ws,hdr,data,[18,14,14,56],
 '棉朵BloomBaby · 2025年10月会员权益发放核验报告（批次MEM-2025-10，基准日2025-11-01）· 核验总览',
 notes=['口径说明：①积分类=消费/活跃/等级月度/升级礼包积分合计(分)；②券类=生日券/升级礼包券合计(USD)；③差异=实发-应发，正值=多发/错发，负值=少发/漏发；④核验范围72名会员×6类权益。'])
ws2=wb.create_sheet('差异明细')
hdr2=['会员ID','权益类型','应发','实发','差异','实发次数','差异分类','会员等级','说明']
mm={m['id']:m for m in members}
data2=[]
for i in sorted(issues,key=lambda x:(x['mid'],x['benefit'])):
    m=mm[i['mid']]
    unit='分' if i['benefit'] in PT_B else 'USD'
    data2.append([i['mid'],i['benefit'],'%d'%i['exp'] if unit=='分' else '$%.0f'%i['exp'],
        '%d'%i['act'] if unit=='分' else '$%.0f'%i['act'],
        '%+d'%(i['act']-i['exp']) if unit=='分' else '%+.0f'%(i['act']-i['exp']),
        '%d次'%i['act_n'],i['cls'],'%s/%s'%(m['tier'],m['status']),
        {'D-01':'实发<应发，按差额补发','D-02':'实发>应发，追回差额','D-03':'非应发对象/冻结会员，追回','D-04':'同权益多次发放，保留1次追回其余','D-05':'应发未发，按应发补发'}[i['cls'][-2:]] if False else {
         '少发(D-01)':'实发<应发，按差额补发','多发(D-02)':'实发>应发，追回差额','错发对象(D-03)':'非应发对象/冻结会员，追回','重复发放(D-04)':'同权益多次发放，保留1次追回其余','漏发(D-05)':'应发未发，按应发补发'}[i['cls']]])
style_sheet(ws2,hdr2,data2,[10,14,10,10,10,9,14,12,44],
 '棉朵BloomBaby · 差异明细（会员×权益粒度）',
 notes=['口径说明：①应发/实发按权益类型单位(分或USD)；②差异=实发-应发；③差异分类按附件05判定顺序；④实发次数>1即重复发放。'])
ws3=wb.create_sheet('应发实发汇总')
hdr3=['权益类型','应发会员数','应发合计','实发合计','差异会员数','差异合计','单位','核验结论']
data3=[]
for b in BENEFIT_ORDER:
    exp_n=sum(1 for e in entitled.values() if e.get(b,0)>0)
    exp_t=sum(e.get(b,0) for e in entitled.values())
    act_t=sum(sum(bd.get(b,[])) for bd in actual.values())
    diff_n=sum(1 for i in issues if i['benefit']==b)
    diff_t=act_t-exp_t
    unit='分' if b in PT_B else 'USD'
    data3.append([b,'%d名'%exp_n,'%d'%exp_t if unit=='分' else '$%.0f'%exp_t,
        '%d'%act_t if unit=='分' else '$%.0f'%act_t,
        '%d项'%diff_n,'%+d'%diff_t if unit=='分' else '%+.0f'%diff_t,unit,
        '有差异' if diff_n else '一致'])
style_sheet(ws3,hdr3,data3,[14,10,12,12,10,10,6,10],
 '棉朵BloomBaby · 分权益应发实发汇总',
 notes=['口径说明：①应发会员数=该权益应发>0的会员数；②实发合计按发放记录汇总；③券类按张数×面额合计USD；④差异合计=实发-应发。'])
ws4=wb.create_sheet('异常清单与建议')
hdr4=['序号','会员ID','权益类型','差异分类','差异金额','建议动作','责任方','时限']
data4=[]
act_map={}
for i in issues:
    act_map[(i['mid'],i['benefit'])]=i
suggest={'少发(D-01)':'补发差额至会员账户','多发(D-02)':'冻结差额积分/追回券','错发对象(D-03)':'追回券+冻结会员权益','重复发放(D-04)':'保留首次发放追回重复','漏发(D-05)':'按应发全额补发'}
for n,i in enumerate(sorted(issues,key=lambda x:x['mid']),1):
    m=mm[i['mid']]
    unit='分' if i['benefit'] in PT_B else 'USD'
    amt='%+d分'%(i['act']-i['exp']) if unit=='分' else '%+.0f USD'%(i['act']-i['exp'])
    data4.append([n,i['mid'],i['benefit'],i['cls'],amt,suggest[i['cls']],'会员运营组','2025-11-03前'])
style_sheet(ws4,hdr4,data4,[6,10,14,14,12,40,12,14],
 '棉朵BloomBaby · 异常清单与处理建议',
 notes=['口径说明：①补发/追回金额=|应发-实发|；②冻结会员错发权益须先追回再维持冻结；③处理完成后复核MEM-2025-10批次关闭。'])
wb.save(os.path.join(DEL,'2025年10月会员权益发放核验报告.xlsx'))

# ============ derived.json ============
derived=dict(
 n_mem=N_MEM,n_orders=len(orders),n_grants=len(grants),
 exp_pt=exp_pt,act_pt=act_pt,exp_cp=exp_cp,act_cp=act_cp,
 pt_diff=pt_diff,coupon_diff=coupon_diff,n_issue=n_issue,
 n_members_affected=len(set(i['mid'] for i in issues)),
 issues=[dict(mid=i['mid'],benefit=i['benefit'],exp=i['exp'],act=i['act'],act_n=i['act_n'],cls=i['cls']) for i in issues],
 cls_count={c:sum(1 for i in issues if i['cls']==c) for c in ['少发(D-01)','多发(D-02)','错发对象(D-03)','重复发放(D-04)','漏发(D-05)']},
 benefit_stat={b:{'exp_n':sum(1 for e in entitled.values() if e.get(b,0)>0),
    'exp_t':sum(e.get(b,0) for e in entitled.values()),
    'act_t':sum(sum(bd.get(b,[])) for bd in actual.values()),
    'diff_n':sum(1 for i in issues if i['benefit']==b)} for b in BENEFIT_ORDER},
 tier_count={t:sum(1 for m in members if m['tier']==t) for t in TIERS},
 frozen=[m['id'] for m in members if m['status']=='冻结'],
 upgrades=[m['id'] for m in members if m['status']!='冻结' and ['普通','银卡','金卡','黑卡'].index(m['tier'])>['普通','银卡','金卡','黑卡'].index(m['prev_tier'])],
)
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('OK files:',len(os.listdir(ATT)),'att /',len(os.listdir(DEL)),'del')
