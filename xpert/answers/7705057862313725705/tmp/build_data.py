#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057862313725705 · 平台商家结算工作流/提交商家付款审批
场景：朵芽母婴跨境平台 Dooya 财务结算组，2025-10 结算周期（订单成交期
2025-10-16~10-31，T+15，须于2025-11-15前完成付款审批）。双11启动日11-01。
测算各商家应结金额、判定冻结、分级付款审批并输出审批提交批次。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave17'))
import wave17_master as M
from wave33_common import style_sheet, save_wb, usd, r2
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PERIOD = (date(2025,10,16), date(2025,10,31))   # 成交期
ASOF = date(2025, 11, 1)
PLATFORM = '朵芽母婴跨境平台 Dooya'

# ============ 商家主数据 ============
# (code, name, category, cat_label, onboard, deposit_usd, violation_score, qual_status, settle_status, account, contact)
# 类目佣金率见规则：快消8%/大件15%/家居10%/服饰12%/玩具10%；交易手续费1%
MERCHANTS = [
 ('M-1001','婴芽日用旗舰店','快消','纸尿裤/湿巾/洗护','2024-03-12',8000,2,'正常','正常','wxpay_1001','ops@yingya.example'),
 ('M-1002','棉朵官方旗舰','快消','纸尿裤/喂养耗材','2024-01-05',12000,0,'正常','正常','wxpay_1002','ops@cottonbloom.example'),
 ('M-1003','暖阳家居专营','家居','床品/床垫/隔尿垫','2024-06-20',6000,15,'正常','正常','bank_1003','finance@nuanyang.example'),
 ('M-1004','宝贝出行馆','大件','婴儿车/安全座椅/提篮','2024-02-18',15000,3,'正常','正常','bank_1004','settle@baobeichuxing.example'),
 ('M-1005','萌萌玩具屋','玩具','益智玩具/感统玩具','2024-08-01',5000,1,'正常','正常','wxpay_1005','ops@mengmeng.example'),
 ('M-1006','小象服饰店','服饰','连体睡衣/童装','2024-05-11',4000,4,'正常','正常','wxpay_1006','ops@xiaoxiang.example'),
 ('M-1007','朵芽自营仓','快消','全品类自营','2023-11-01',20000,0,'正常','正常','bank_1007','finance@dooya.example'),
 ('M-1008','乐孕母婴馆','快消','纸尿裤/辅食','2024-09-15',7000,2,'正常','正常','wxpay_1008','ops@leyun.example'),
 ('M-1009','童趣家品汇','家居','床品/家居用品','2024-04-22',5500,5,'已过期','正常','bank_1009','settle@tongqu.example'),
 ('M-1010','安途车品专营','大件','推车/出行配件','2024-07-30',10000,2,'正常','正常','bank_1010','ops@antu.example'),
 ('M-1011','蜜芽喂养馆','快消','奶瓶/辅食机/水具','2024-10-08',6000,1,'正常','正常','wxpay_1011','ops@miya.example'),
 ('M-1012','星辰玩具工厂店','玩具','积木/益智','2024-12-01',1800,6,'正常','正常','wxpay_1012','ops@xingchen.example'),
 ('M-1013','云朵家居旗舰','家居','床垫/床品套件','2025-01-15',9000,3,'正常','正常','bank_1013','settle@yunduo.example'),
 ('M-1014','乐乐母婴甄选','快消','母婴综合','2025-02-20',7000,2,'正常','正常','wxpay_1014','ops@lele.example'),
 ('M-1015','朵芽海外专营','快消','跨境专供','2025-03-10',8000,1,'正常','正常','bank_1015','ops@overseas.example'),
]
MCH = {m[0]: m for m in MERCHANTS}
CAT_RATE = {'快消':0.08,'大件':0.15,'家居':0.10,'服饰':0.12,'玩具':0.10}
FEE_RATE = 0.01   # 交易手续费
DEPOSIT_MIN = {'快消':3000,'大件':8000,'家居':5000,'服饰':3000,'玩具':2000}  # 类目保证金下限

rng = random.Random(20251101)

# ============ 订单流水（成交期 10-16~10-31） ============
# dict: order_no, mch, gmv_usd, order_date, aftersale('正常/退款中/已退款/退货中')
# 每商家订单数按目标GMV档位设定，类别客单价带见 gmv_band
ORDERS = []
seq = 0
gmv_band = {'快消':(80,500),'大件':(350,1500),'家居':(100,600),'服饰':(50,280),'玩具':(40,240)}
N_ORD = {'M-1001':120,'M-1002':300,'M-1003':90,'M-1004':80,'M-1005':70,'M-1006':80,
         'M-1007':260,'M-1008':110,'M-1009':50,'M-1010':55,'M-1011':45,'M-1012':45,
         'M-1013':85,'M-1014':190,'M-1015':75}
for m in MERCHANTS:
    code, cat = m[0], m[2]
    lo, hi = gmv_band[cat]
    n = N_ORD[code]
    for _ in range(n):
        seq += 1
        od = PERIOD[0] + timedelta(days=rng.randint(0,15))
        gmv = round(rng.uniform(lo, hi), 2)
        # 大额订单注入：M-1014 前4笔订单为$5,000~7,500（触发ST-07人工复核）
        if code=='M-1014' and sum(1 for o in ORDERS if o['mch']=='M-1014' and o['gmv']>=5000) < 4:
            gmv = round(rng.uniform(5000, 7500), 2)
        ORDERS.append(dict(order_no=f'DY-2025-{seq:06d}', mch=code, gmv=gmv,
                           odate=od, aftersale='正常'))
# 售后状态分配：~14% 订单有售后（已退款/退款中/退货中）
af_idx = rng.sample(range(len(ORDERS)), int(len(ORDERS)*0.14))
af_status_cycle = ['已退款','退款中','退货中','已退款']
for i,ix in enumerate(af_idx):
    ORDERS[ix]['aftersale'] = af_status_cycle[i % 4]
# M-1007 制造大额售后冲回：挑2笔已退款大额单
m7_big = sorted([o for o in ORDERS if o['mch']=='M-1007'], key=lambda x:-x['gmv'])[:2]
for o in m7_big:
    o['aftersale']='已退款'

# ============ 售后冲回与罚款 ============
# 退款单：已退款订单按GMV全额冲回；退款中/退货中暂不冲回（窗口内未完成）
REFUNDS = []
for o in ORDERS:
    if o['aftersale']=='已退款':
        REFUNDS.append(dict(rid=f'RF-{len(REFUNDS)+1:04d}', mch=o['mch'], amt=o['gmv'],
                            odate=o['odate']+timedelta(days=rng.randint(1,10)),
                            reason=rng.choice(['质量问题','不想要了','发错货','物流破损']),
                            ref=o['order_no']))
# 罚款单（违规）
PENALTIES = [
 dict(pid='PF-2025-0311', mch='M-1003', amt=1200.00, date='2025-10-22', reason='类目商品描述含禁用宣称（绝对化用语）', status='已生效'),
 dict(pid='PF-2025-0318', mch='M-1005', amt=350.00,  date='2025-10-25', reason='发货时效超标（48h发货率<95%）', status='已生效'),
 dict(pid='PF-2025-0322', mch='M-1012', amt=800.00,  date='2025-10-28', reason='商品资质文件缺失上架', status='已生效'),
 dict(pid='PF-2025-0327', mch='M-1009', amt=600.00,  date='2025-10-30', reason='详情页价格与结算价不一致', status='已生效'),
 dict(pid='PF-2025-0330', mch='M-1001', amt=150.00,  date='2025-10-31', reason='包裹破损投诉超标', status='已生效'),
 dict(pid='PF-2025-0333', mch='M-1007', amt=72000.00, date='2025-10-30', reason='2025-09批次质量召回费用分摊罚款（跨期结算）', status='已生效'),
]
# 保证金扣除：违规扣分商家保证金被扣（M-1003扣2000、M-1012扣1000、M-1009扣800）
DEDUCT = {'M-1003':2000.00,'M-1012':1000.00,'M-1009':800.00}

# ============ 结算计算 ============
def settle_of(m):
    code, cat = m[0], m[2]
    rate = CAT_RATE[cat]
    orders = [o for o in ORDERS if o['mch']==code]
    gmv = sum(o['gmv'] for o in orders)
    n = len(orders)
    comm = round(gmv*rate, 2)
    fee = round(gmv*FEE_RATE, 2)
    refund = sum(r['amt'] for r in REFUNDS if r['mch']==code)
    # 售后冲回=已退款订单GMV（退款单金额=订单GMV全额）；退款中/退货中暂不冲回
    penalty = sum(p['amt'] for p in PENALTIES if p['mch']==code)
    deposit_ded = DEDUCT.get(code, 0.0)
    net = round(gmv - comm - fee - refund - penalty - deposit_ded, 2)
    # 冻结判定 ST-04
    frozen_reason = []
    if m[6] >= 12: frozen_reason.append(f"违规扣分{m[6]}≥12")
    if m[7] == '已过期': frozen_reason.append('类目资质已过期')
    if m[5] < DEPOSIT_MIN[cat]: frozen_reason.append(f"保证金余额{m[5]}<{DEPOSIT_MIN[cat]}")
    if m[8] == '冻结中': frozen_reason.append('商家申请冻结')
    # 审批级别 ST-05
    if net < 0: level = '不提交(负余额结转)'
    elif frozen_reason: level = '不提交(冻结结转)'
    elif net >= 50000: level = '财务总监'
    elif net >= 10000: level = '财务经理'
    else: level = '结算专员'
    # 大额复核 ST-07
    big_orders = [o for o in orders if o['gmv'] >= 5000]
    manual = '是' if (net >= 50000 or big_orders) else '否'
    return dict(mch=code, name=m[1], cat=cat, cat_label=m[3], gmv=round(gmv,2), n=n,
                comm=comm, fee=fee, refund=round(refund,2), penalty=round(penalty,2),
                deposit_ded=deposit_ded, net=net, frozen='、'.join(frozen_reason) or '—',
                level=level, manual=manual, big_orders=[o['order_no'] for o in big_orders],
                deposit_bal=m[5], score=m[6])

SETTLE = [settle_of(m) for m in MERCHANTS]
SETTLE.sort(key=lambda x:-x['net'])

# 汇总
tot_gmv = sum(s['gmv'] for s in SETTLE)
tot_net = sum(s['net'] for s in SETTLE)
frz = [s for s in SETTLE if s['frozen']!='—']
neg = [s for s in SETTLE if s['net']<0]
payable = [s for s in SETTLE if s['level'] not in ('不提交(负余额结转)','不提交(冻结结转)')]
by_level = {}
for s in payable: by_level[s['level']] = by_level.get(s['level'],0)+1
level_amt = {}
for s in payable: level_amt[s['level']] = round(level_amt.get(s['level'],0)+s['net'],2)
submit_total = round(sum(s['net'] for s in payable),2)
# 结转口径：不提交商家（冻结+负余额）的应结净额合计结转下期
carried = round(tot_net - submit_total, 2)
# 冻结商家应结（>0的结转下期；负余额的并入负余额结转）
frz_carry = round(sum(s['net'] for s in frz),2)
neg_carry = round(sum(s['net'] for s in neg if s['frozen']=='—'),2)
manual_list = [s['mch'] for s in SETTLE if s['manual']=='是']

derived = dict(
    n_merchants=len(MERCHANTS), n_orders=len(ORDERS), n_refunds=len(REFUNDS), n_penalties=len(PENALTIES),
    tot_gmv=round(tot_gmv,2), tot_comm=round(sum(s['comm'] for s in SETTLE),2),
    tot_fee=round(sum(s['fee'] for s in SETTLE),2), tot_refund=round(sum(s['refund'] for s in SETTLE),2),
    tot_penalty=round(sum(s['penalty'] for s in SETTLE),2), tot_deposit=round(sum(s['deposit_ded'] for s in SETTLE),2),
    tot_net=round(tot_net,2), n_frozen=len(frz), frozen=[(s['mch'],s['frozen'],s['net']) for s in frz],
    n_negative=len(neg), neg=[(s['mch'],s['net']) for s in neg],
    n_payable=len(payable), submit_total=submit_total, by_level=by_level, level_amt=level_amt,
    carried=carried, frz_carry=frz_carry, neg_carry=neg_carry, manual=manual_list, settle=SETTLE,
)
json.dump({k:v for k,v in derived.items() if k!='settle'},
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
json.dump({'settle':[{k:v for k,v in s.items() if k!='big_orders'}|{'big_orders':s['big_orders']} for s in SETTLE]},
          open(os.path.join(TMP,'derived_detail.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 商家主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家主数据'
hdr = ['商家编码','商家名称','主营类目','类目佣金率','入驻日期','保证金余额USD','违规扣分','类目资质状态','结算状态','收款账户','联系人']
data = [[m[0],m[1],f'{m[3]}（{m[2]}）',f'{CAT_RATE[m[2]]*100:.0f}%',m[4],m[5],m[6],m[7],m[8],m[9],m[10]] for m in MERCHANTS]
style_sheet(ws, hdr, data, [10,18,18,12,11,13,9,11,10,14,26],
 f'{PLATFORM} · 附件01 商家主数据（15家，2025-11-01）',
 notes=['口径说明：①类目佣金率按主营类目执行（ST-02）；②保证金余额USD为当前可用余额，违规扣分可按规则扣减；③违规扣分≥12或类目资质过期或保证金低于类目下限或结算状态=冻结中→本期冻结不付款（ST-04）；④类目保证金下限：快消$3,000/大件$8,000/家居$5,000/服饰$3,000/玩具$2,000。'])
wb.save(os.path.join(ATT,'附件01_商家主数据.xlsx'))

# ============ 附件02 结算周期订单流水 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单流水'
hdr = ['订单号','商家编码','商家名称','成交日期','GMV(USD)','售后状态','结算周期','备注']
data = [[o['order_no'],o['mch'],MCH[o['mch']][1],o['odate'].isoformat(),o['gmv'],o['aftersale'],
         'T+15（应结2025-11-15前）', '大额订单人工复核' if o['gmv']>=5000 else '—'] for o in ORDERS]
style_sheet(ws, hdr, data, [14,10,16,11,11,10,20,18],
 f'{PLATFORM} · 附件02 结算周期订单流水（成交期2025-10-16~10-31，{len(ORDERS)}笔）',
 notes=['口径说明：①GMV为订单成交金额USD；②售后状态：已退款=全额计入售后冲回、退款中/退货中=15天冲回窗口内暂不冲回、正常=无售后；③大额订单（GMV≥$5,000）按ST-07标记人工复核。'])
wb.save(os.path.join(ATT,'附件02_结算周期订单流水.xlsx'))

# ============ 附件03 售后冲回与罚款 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '售后冲回'
hdr = ['退款单号','商家编码','商家名称','退款金额USD','退款日期','关联订单','退款事由','状态']
data = [[r['rid'],r['mch'],MCH[r['mch']][1],r['amt'],r['odate'].isoformat(),r['ref'],r['reason'],'已完成'] for r in REFUNDS]
style_sheet(ws, hdr, data, [11,10,16,13,11,14,12,8],
 f'{PLATFORM} · 附件03A 售后冲回-退款单（{len(REFUNDS)}笔）',
 notes=['口径说明：①已退款订单按订单GMV全额冲回；②退款中/退货中订单在15天冲回窗口内暂不冲回，待售后完成后下期调整；③退款金额=关联订单GMV。'])
ws2 = wb.create_sheet('罚款与保证金扣除')
hdr2 = ['单据号','商家编码','商家名称','金额USD','日期','事由','类型','状态']
data2 = [[p['pid'],p['mch'],MCH[p['mch']][1],p['amt'],p['date'],p['reason'],'违规罚款',p['status']] for p in PENALTIES]
for code,amt in DEDUCT.items():
    data2.append([f'DP-2025-{code[-2:]}',code,MCH[code][1],amt,'2025-10-31','违规扣分扣减类目保证金','保证金扣除','已生效'])
style_sheet(ws2, hdr2, data2, [13,10,16,11,11,40,12,8],
 f'{PLATFORM} · 附件03B 罚款与保证金扣除（{len(PENALTIES)+len(DEDUCT)}笔）',
 notes=['口径说明：①违规罚款按平台规则从应结金额中扣除；②保证金扣除=违规扣分导致的类目保证金余额扣减（M-1003扣$2,000/M-1012扣$1,000/M-1009扣$800），同时减少商家保证金余额。'])
wb.save(os.path.join(ATT,'附件03_售后冲回与罚款.xlsx'))

# ============ 附件04 结算与审批规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '结算规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['ST-01','结算周期','订单按成交日归属结算期：本期=2025-10-16~10-31成交订单；平台T+15结算，应于2025-11-15前完成付款审批','售后冲回窗口=订单成交后15天内完成的退款/退货'],
 ['ST-02','佣金与手续费','佣金=GMV×类目佣金率（快消8%/大件15%/家居10%/服饰12%/玩具10%）；交易手续费=GMV×1%；两者均从GMV中扣除','佣金率见附件01商家类目'],
 ['ST-03','应结金额公式','应结金额=GMV合计−佣金−交易手续费−售后冲回−违规罚款−保证金扣除；售后冲回=已完成退款订单GMV全额（退款中/退货中暂不冲回）','金额单位USD，保留2位小数'],
 ['ST-04','冻结条件','满足任一即冻结不付款、应结结转下期：①违规扣分≥12分；②类目资质状态=已过期；③保证金余额<类目保证金下限（快消$3,000/大件$8,000/家居$5,000/服饰$3,000/玩具$2,000）；④结算状态=冻结中','冻结商家不提交付款审批'],
 ['ST-05','付款审批分级','应结≥$50,000→财务总监审批；$10,000~$50,000→财务经理审批；$0~$10,000→结算专员审批；负余额或冻结→不提交付款审批（负余额结转下期+通知商家，冻结结转+整改通知）','审批级别按应结金额判定'],
 ['ST-06','负余额处理','应结金额<0的商家不付款，负余额结转下期应结抵扣，并于3个工作日内通知商家财务联系人','本期负余额商家名单见交付物'],
 ['ST-07','大额人工复核','单商家本期应结≥$50,000或含GMV≥$5,000单笔订单→标记人工复核，复核通过后方可提交对应级别审批','大额订单清单见附件02备注列'],
 ['ST-08','保证金联动','违规扣分按规则扣减保证金余额（本期扣减明细见附件03B）；保证金余额低于类目下限触发ST-04冻结','保证金余额以附件01为准扣减后判定'],
]
style_sheet(ws, hdr, rules, [10,16,95,45],
 f'{PLATFORM} · 附件04 结算与付款审批规则 ST-01~08',
 notes=['说明：①本期结算周期=2025-10-16~10-31成交订单，T+15应于2025-11-15前完成付款审批；②双11大促期订单（11-01起成交）属下期结算；③所有金额USD。'])
wb.save(os.path.join(ATT,'附件04_结算与付款审批规则.xlsx'))

# ============ 附件05 审批权限与提交格式 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批权限'
hdr = ['审批级别','适用条件','审批人','SLA','提交材料']
data = [
 ['财务总监','单商家本期应结≥$50,000','CFO','提交后1个工作日内','结算明细+大额复核记录'],
 ['财务经理','$10,000≤应结<$50,000','财务经理','提交后2个工作日内','结算明细'],
 ['结算专员','$0≤应结<$10,000','结算组长','批量提交，周度复核','结算明细'],
 ['不提交','应结<0或冻结','—','结转下期/冻结整改','负余额结转通知/冻结整改通知'],
]
style_sheet(ws, hdr, data, [12,26,12,22,32],
 f'{PLATFORM} · 附件05 付款审批权限与提交格式',
 notes=['口径说明：①审批级别按ST-05判定；②冻结与负余额商家不进入付款审批批次，分别结转下期与发整改通知；③人工复核（ST-07）为前置环节，不改变审批级别但须在提交材料中标注。'])
wb.save(os.path.join(ATT,'附件05_付款审批权限与提交格式.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '付款审批总表'
hdr = ['审批级别','商家数','应结金额USD合计','占提交总额比','审批人','SLA']
data = []
for lv in ['财务总监','财务经理','结算专员']:
    n = by_level.get(lv,0); amt = level_amt.get(lv,0)
    data.append([lv, n, amt, f'{amt/submit_total*100:.1f}%', {'财务总监':'CFO','财务经理':'财务经理','结算专员':'结算组长'}[lv],
                 {'财务总监':'1个工作日','财务经理':'2个工作日','结算专员':'周度复核'}[lv]])
data.append(['不提交(冻结/负余额)', len(SETTLE)-len(payable), round(sum(s['net'] for s in SETTLE if s['net']<0 or s['frozen']!='—'),2), '—','—','结转下期'])
data.append(['合计', len(SETTLE), round(sum(s['net'] for s in payable),2), '100%','—','—'])
style_sheet(ws, hdr, data, [20,8,18,14,10,14],
 f'{PLATFORM} · 2025-10期商家付款审批提交总表（基准日2025-11-01）',
 notes=[f'口径：应结=GMV−佣金−交易手续费−售后冲回−违规罚款−保证金扣除（ST-03）；提交付款审批合计{usd(submit_total)}；冻结{len(frz)}家/负余额{len(neg)}家不提交。'])
# Sheet2 商家结算明细
ws2 = wb.create_sheet('商家结算明细')
hdr2 = ['商家编码','商家名称','类目','订单数','GMV USD','佣金USD','交易手续费USD','售后冲回USD','违规罚款USD','保证金扣除USD','应结金额USD','审批级别','人工复核','冻结/结转原因']
data2 = []
for s in SETTLE:
    data2.append([s['mch'],s['name'],s['cat'],s['n'],s['gmv'],s['comm'],s['fee'],s['refund'],
                  s['penalty'],s['deposit_ded'],s['net'],s['level'],s['manual'],s['frozen']])
style_sheet(ws2, hdr2, data2, [10,16,8,8,11,10,12,11,11,13,12,18,9,30],
 '商家结算明细（15家，按应结金额降序）',
 notes=['应结金额=GMV−佣金−手续费−售后冲回−罚款−保证金扣除（ST-03）；冻结/负余额商家应结结转下期不付款。'])
# Sheet3 冻结与结转清单
ws3 = wb.create_sheet('冻结与结转清单')
hdr3 = ['商家编码','商家名称','类型','应结金额USD','处理动作','依据规则','通知对象']
data3 = []
for s in SETTLE:
    if s['frozen']!='—':
        data3.append([s['mch'],s['name'],'冻结',s['net'],'应结结转下期，不提交付款审批','ST-04/05',s['name']+'财务联系人'])
    if s['net']<0:
        data3.append([s['mch'],s['name'],'负余额结转',s['net'],'负余额结转下期抵扣+3个工作日通知','ST-05/06',s['name']+'财务联系人'])
style_sheet(ws3, hdr3, data3, [10,16,12,14,34,12,20], '冻结与结转清单',
 notes=['冻结=ST-04条件触发；负余额=ST-06处理；两类均不进入付款审批批次。'])
# Sheet4 售后与罚款汇总
ws4 = wb.create_sheet('售后罚款汇总')
hdr4 = ['商家编码','商家名称','已退款冲回USD','退款中/退货中订单数(暂不冲回)','违规罚款USD','保证金扣除USD']
data4 = []
for s in SETTLE:
    pend = sum(1 for o in ORDERS if o['mch']==s['mch'] and o['aftersale'] in ('退款中','退货中'))
    data4.append([s['mch'],s['name'],s['refund'],pend,s['penalty'],s['deposit_ded']])
style_sheet(ws4, hdr4, data4, [10,16,16,22,12,14], '售后冲回与罚款汇总',
 notes=['已退款按订单GMV全额冲回；退款中/退货中在15天冲回窗口内暂不冲回（下期调整）；罚款与保证金扣除见附件03。'])
# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目','口径']
data5 = [
 ['结算周期','成交期2025-10-16~10-31订单，T+15应于2025-11-15前完成付款审批'],
 ['应结公式','GMV−佣金(类目率)−交易手续费1%−售后冲回(已退款全额)−违规罚款−保证金扣除'],
 ['冻结条件','违规扣分≥12/类目资质过期/保证金低于类目下限/结算状态冻结中（ST-04）'],
 ['审批分级','≥$50,000总监/$10,000~50,000经理/<$10,000专员/负余额或冻结不提交（ST-05）'],
 ['负余额','应结<0结转下期抵扣+3个工作日通知商家（ST-06）'],
 ['大额复核','应结≥$50,000或单笔GMV≥$5,000标记人工复核（ST-07）'],
 ['保证金','违规扣分扣减保证金余额，本期扣减M-1003 $2,000/M-1012 $1,000/M-1009 $800'],
 ['边界案例','①售后冲回仅计已完成退款，退款中/退货中暂不冲回；②冻结商家应结仍计算但结转不付款；③大额订单触发人工复核不改变审批级别'],
]
style_sheet(ws5, hdr5, data5, [16,100], '口径说明')
wb.save(os.path.join(DEL,'商家付款审批提交单.xlsx'))

# 打印核对
print('merchants:', len(MERCHANTS), 'orders:', len(ORDERS), 'refunds:', len(REFUNDS), 'penalties:', len(PENALTIES))
print('tot_gmv:', tot_gmv, 'tot_net:', tot_net)
print('frozen:', [(s['mch'],s['frozen'],s['net']) for s in frz])
print('negative:', [(s['mch'],s['net']) for s in neg])
print('payable:', len(payable), 'submit_total:', submit_total)
print('by_level:', by_level, 'level_amt:', level_amt)
print('carried:', carried, 'frz_carry:', frz_carry, 'manual:', manual_list)
for s in SETTLE: print(' ',s['mch'],s['name'],s['cat'],'gmv',s['gmv'],'net',s['net'],s['level'],s['manual'],s['frozen'])
