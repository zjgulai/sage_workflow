#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056376457301823 · 内部控制与审计工作流/抽取控制测试样本
场景：内部审计部2025年度跨境电商内控专项审计现场抽样阶段（审计期间2025-10-13~10-31，
抽样基准日2025-10-31，总体期间2025-07-01~09-30即Q3）。审计经理须按《控制测试抽样方案》
CS-01~08从10个控制点对应交易总体中抽取样本，供后续控制测试执行。
覆盖采购付款/订单履约结算/价格促销运营/IT权限四领域（与 wave_73 审计同宇宙）。

生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys, math, random
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave74_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet

random.seed(7401)
D0, D1 = date(2025, 7, 1), date(2025, 9, 30)
SPAN = (D1 - D0).days

def rdate():
    return (D0 + timedelta(days=random.randint(0, SPAN))).isoformat()

SUPPLIERS = [(f'SUP-{i:03d}', n) for i, n in enumerate([
 '宁波慈溪婴童用品','台州黄岩塑业','广州白云化纤','绍兴柯桥纺织','佛山南海家居',
 '义乌国际商贸','温州龙湾鞋服','青岛即墨家纺','常州武进轻工','湖州南浔家纺',
 '成都双流母婴','武汉东西湖玩具','厦门集美水产','上海松江电子','天津滨海物流',
 '苏州吴中包装','杭州余杭新材料','东莞厚街五金','中山小榄家电','无锡新吴精密',
 '南京江宁高分子','合肥包河母婴','南昌高新棉纺','郑州金水纸品','济南历城日化',
 '西安高新婴童','重庆两江服饰','长春宽城毛绒','哈尔滨平房食品','沈阳浑南玩具'], 1)]
EXP_DEPTS = ['海外运营中心','品牌营销中心','供应链中心','财务法务部','商品中心']
EXP_TYPES = ['差旅','招待','办公用品','通讯','培训','其他']
PAY_TYPES = ['货款','样品','物流费','服务费','其他']
CH = ['AMZ-US','AMZ-EU','DTC','TT-US','TT-UK','ML-MX','TMALL']
CH_W = [0.30,0.18,0.16,0.10,0.06,0.12,0.08]
REF_REASONS = ['质量问题退货','拍错/不想要','物流破损','尺码不合适','过敏/不适','其他']
REF_APPROVERS = ['专员','主管','总监','未审批']
PRM_ACTS = ['双11预售','黑五备货','开学季','万圣节','圣诞季','年货节','日常活动']
PRM_CH = ['AMZ-US','AMZ-EU','DTC','TT-US','TT-UK','ML-MX']
PLATS = ['AMZ-US','AMZ-EU','AMZ-UK','DTC','TT-US','TT-UK','ML-MX','TMALL']
IT_DEPTS = ['海外运营中心','品牌营销中心','供应链中心','财务法务部','商品中心','IT部']
IT_ROLES = ['运营专员','运营主管','采购专员','财务专员','品牌专员','仓储主管','客服主管','IT管理员','法务专员']
CERT_TYPES = ['营业执照','生产许可证','出口资质','质检报告','体系认证','其他']

def pay_amount():
    r = random.random()
    if r < 0.50: return round(random.uniform(800, 9999) / 10) * 10
    if r < 0.82: return round(random.uniform(10000, 49999) / 10) * 10
    if r < 0.96: return round(random.uniform(50000, 119999) / 10) * 10
    return round(random.uniform(120000, 200000) / 10) * 10

# ============ 附件01-表1 付款申请单 ============
payments = []
vid = 0
while vid < 250:
    vid += 1
    amt = pay_amount()
    ptype = random.choices(PAY_TYPES, weights=[0.72,0.08,0.08,0.07,0.05])[0]
    if ptype in ('服务费','样品') and random.random() < 0.5:
        match = '不适用'
    else:
        match = random.choices(['匹配','不匹配','缺失'], weights=[0.93,0.045,0.025])[0]
    budget = '不适用' if ptype == '货款' else random.choices(['是','否'], weights=[0.9,0.1])[0]
    anomaly = '是' if random.random() < 0.02 else '否'
    status = random.choices(['有效','已作废','已红冲'], weights=[0.965,0.02,0.015])[0]
    sup = random.choice(SUPPLIERS)
    payments.append(dict(no=f'PAY-2025-{vid:04d}', date=rdate(), sup=sup[0], supn=sup[1],
        ptype=ptype, ccy='USD', amt=amt, match=match, budget=budget, anomaly=anomaly,
        status=status, memo='—' if random.random() < 0.8 else '大促备货/样品补寄/运费结算'))

# ============ 附件01-表2 费用报销单 ============
expenses = []
eid = 0
while eid < 115:
    eid += 1
    etype = random.choices(EXP_TYPES, weights=[0.3,0.18,0.2,0.1,0.12,0.1])[0]
    if etype in ('差旅','招待','培训'):
        amt = round(random.uniform(200, 6000) / 10) * 10
    else:
        amt = round(random.uniform(80, 2500) / 10) * 10
    budget = '不适用' if etype in ('差旅','招待','培训') else random.choices(['是','否'], weights=[0.85,0.15])[0]
    preapp = '是' if random.random() < 0.93 else '否'
    anomaly = '是' if random.random() < 0.03 else '否'
    status = random.choices(['有效','已作废','已红冲'], weights=[0.95,0.03,0.02])[0]
    expenses.append(dict(no=f'EXP-2025-{eid:04d}', date=rdate(),
        person=random.choice(['王芳','李娜','张伟','刘洋','陈静','赵磊','孙倩','周凯','吴敏','郑爽']),
        dept=random.choice(EXP_DEPTS), etype=etype, amt=amt, budget=budget,
        preapp=preapp, anomaly=anomaly, status=status))

# ============ 附件02-表1 退款审批单 ============
refunds = []
rid = 0
while rid < 720:
    rid += 1
    r = random.random()
    if r < 0.55: amt = round(random.uniform(15, 199) / 5) * 5
    elif r < 0.83: amt = round(random.uniform(200, 499) / 5) * 5
    elif r < 0.975: amt = round(random.uniform(500, 1999) / 10) * 10
    else: amt = round(random.uniform(2000, 8000) / 10) * 10
    ch = random.choices(CH, weights=CH_W)[0]
    rate_abn = '是' if random.random() < 0.033 else '否'
    appr = random.choices(REF_APPROVERS, weights=[0.42,0.33,0.12,0.13])[0]
    if amt < 500 and appr in ('总监','未审批') and random.random() < 0.7:
        appr = '专员'
    sla = '是' if random.random() < 0.08 else '否'
    anomaly = '是' if random.random() < 0.02 else '否'
    status = random.choices(['有效','已作废','已红冲'], weights=[0.972,0.018,0.01])[0]
    refunds.append(dict(no=f'REF-2025-{rid:04d}', date=rdate(), ch=ch,
        order=f'{ch}-{random.randint(100000,999999)}', amt=amt,
        reason=random.choice(REF_REASONS), rate_abn=rate_abn, appr=appr, sla=sla,
        anomaly=anomaly, status=status))

# ============ 附件02-表2 结算差异记录 ============
settle = []
sid = 0
for per in ['2025-07','2025-08','2025-09']:
    for i in range(18):
        sid += 1
        ch = random.choices(CH, weights=CH_W)[0]
        rate = round(random.uniform(-1.4, 1.4), 2)
        if abs(rate) > 0.5 and random.random() < 0.75:
            warn = '是'
        elif abs(rate) > 0.5:
            warn = random.choices(['是','否'], weights=[0.6,0.4])[0]
        else:
            warn = '否'
        direction = random.choices(['少付','多付','其他'], weights=[0.45,0.35,0.2])[0]
        settle.append(dict(no=f'SET-2025-{sid:03d}', per=per, ch=ch,
            direction=direction, amt=round(random.uniform(300, 152000) / 100) * 100,
            rate=rate, reason=random.choice(['佣金阶梯差异','汇率折算差异','退款冲正差异','广告费分摊差异','其他']),
            warn=warn, status='有效'))

# ============ 附件03 促销折扣审批单 ============
promos = []
pid = 0
while pid < 135:
    pid += 1
    # 折扣率分布：5-15%占40%、15-25%占35%、25-35%占18%、35-45%占7%（≥30%约12%）
    dr = random.random()
    if dr < 0.40: disc = round(random.uniform(5, 15), 1)
    elif dr < 0.75: disc = round(random.uniform(15, 25), 1)
    elif dr < 0.93: disc = round(random.uniform(25, 35), 1)
    else: disc = round(random.uniform(35, 45), 1)
    ch = random.choice(PRM_CH)
    act = random.choice(PRM_ACTS)
    if disc >= 30:
        appr = random.choices(['总监','主管','专员','未审批'], weights=[0.55,0.3,0.08,0.07])[0]
    elif disc >= 15:
        appr = random.choices(['主管','专员','总监','未审批'], weights=[0.5,0.35,0.05,0.1])[0]
    elif disc >= 10:
        appr = random.choices(['主管','专员','总监','未审批'], weights=[0.4,0.45,0.03,0.12])[0]
    else:
        appr = random.choices(['专员','主管','未审批'], weights=[0.75,0.15,0.1])[0]
    cmpn = random.randint(0, 5) if disc >= 10 else random.randint(0, 2)
    anomaly = '是' if random.random() < 0.03 else '否'
    status = random.choices(['有效','已作废','已红冲'], weights=[0.96,0.025,0.015])[0]
    promos.append(dict(no=f'PRM-2025-{pid:04d}', act=act, ch=ch, date=rdate(),
        person=random.choice(['林悦','罗一','苏晴','何俊','唐颖','高翔']),
        disc=disc, appr=appr, cmpn=cmpn, anomaly=anomaly, status=status))

# ============ 附件04-表1 平台账号清单 ============
accounts = []
for i, plat in enumerate(PLATS):
    n_acc = 6 if plat != 'TMALL' else 4
    for j in range(n_acc):
        idx = i * 10 + j + 1
        departed = random.random() < 0.06
        dept = random.choice(IT_DEPTS)
        role = random.choice(IT_ROLES)
        perm = '管理员' if role in ('IT管理员','仓储主管') and random.random() < 0.6 else random.choices(['普通','主管'], weights=[0.75,0.25])[0]
        hire = f'20{random.randint(21,24)}-{random.randint(1,12):02d}-{random.randint(1,28):02d}'
        leave = f'2025-{random.randint(1,9):02d}-{random.randint(1,28):02d}' if departed else ''
        review = f'2025-{random.randint(1,10):02d}-{random.randint(1,28):02d}'
        status = '已离职' if departed else '在职'
        anomaly = '是' if random.random() < 0.03 else '否'
        accounts.append(dict(no=f'ACC-{idx:03d}', plat=plat,
            name=f'{plat.lower()}-acct-{j+1}', dept=dept, role=role, perm=perm,
            status=status, hire=hire, leave=leave, review=review, anomaly=anomaly))
# 补足到46
while len(accounts) < 46:
    plat = random.choice(PLATS)
    idx = len(accounts) + 1
    departed = random.random() < 0.06
    accounts.append(dict(no=f'ACC-{idx:03d}', plat=plat,
        name=f'{plat.lower()}-acct-x{idx}', dept=random.choice(IT_DEPTS),
        role=random.choice(IT_ROLES), perm=random.choices(['普通','主管','管理员'],weights=[0.7,0.2,0.1])[0],
        status='已离职' if departed else '在职',
        hire=f'20{random.randint(21,24)}-{random.randint(1,12):02d}-{random.randint(1,28):02d}',
        leave=f'2025-{random.randint(1,9):02d}-{random.randint(1,28):02d}' if departed else '',
        review=f'2025-{random.randint(1,10):02d}-{random.randint(1,28):02d}',
        anomaly='是' if random.random() < 0.03 else '否'))

# ============ 附件04-表2 供应商资质清单 ============
certs = []
cid = 0
for i, (scode, sname) in enumerate(SUPPLIERS[:38]):
    n_cert = 1 if i % 3 else 2
    for j in range(n_cert):
        cid += 1
        ctype = CERT_TYPES[j % len(CERT_TYPES)] if j == 0 else random.choice(CERT_TYPES[1:])
        exp = f'202{random.randint(4,6)}-{random.randint(1,12):02d}-{random.randint(1,28):02d}'
        # 让少量已过期（基准日2025-10-31）
        if random.random() < 0.09:
            exp = f'2025-{random.randint(1,9):02d}-{random.randint(1,28):02d}'
        status = '已过期' if exp < '2025-10-31' else random.choices(['有效','待更新'], weights=[0.9,0.1])[0]
        anomaly = '是' if random.random() < 0.03 else '否'
        certs.append(dict(no=f'CERT-{cid:03d}', sup=scode, supn=sname, ctype=ctype,
            certno=f'{ctype[:2].upper()}-{random.randint(10000,99999)}', exp=exp,
            verify=f'2025-{random.randint(1,10):02d}-{random.randint(1,28):02d}',
            status=status, anomaly=anomaly))

# ============ 抽样方案定义 ============
# 每个控制点: (编号, 名称, 来源sheet, 总体筛选, 方式, n, 高风险条件函数)
VALID = lambda r: r.get('status') in ('有效',) or ('status' not in r)

def pop_payments_ge10k(rs): return [r for r in rs if VALID(r) and r['amt'] >= 10000]
def pop_payments_all(rs):   return [r for r in rs if VALID(r)]
def pop_exp_all(rs):        return [r for r in rs if VALID(r)]
def pop_ref_all(rs):        return [r for r in rs if VALID(r)]
def pop_ref_ge500(rs):      return [r for r in rs if VALID(r) and r['amt'] >= 500]
def pop_settle_all(rs):     return [r for r in rs if VALID(r)]
def pop_promo_all(rs):      return [r for r in rs if VALID(r)]
def pop_promo_ge10(rs):     return [r for r in rs if VALID(r) and r['disc'] >= 10]
def pop_acc_all(rs):        return list(rs)
def pop_cert_all(rs):       return list(rs)

SHEETS = {
 'payments': payments, 'expenses': expenses, 'refunds': refunds, 'settle': settle,
 'promos': promos, 'accounts': accounts, 'certs': certs,
}
IDKEY = {'payments':'no','expenses':'no','refunds':'no','settle':'no',
         'promos':'no','accounts':'no','certs':'no'}

HR = {
 'pay80': lambda r: r['amt'] >= 80000 or r['anomaly'] == '是' or r['match'] == '不匹配',
 'pay': lambda r: r['amt'] >= 50000 or r['anomaly'] == '是' or r['match'] == '不匹配',
 'exp': lambda r: r['anomaly'] == '是' or r['amt'] >= 5000 or r['budget'] == '否',
 'ref': lambda r: r['amt'] >= 2000 or r['anomaly'] == '是' or r['rate_abn'] == '是',
 'promo': lambda r: r['disc'] >= 30 or r['anomaly'] == '是',
}

def sortkey(r, sheet):
    return r[IDKEY[sheet]]

def systematic(recs, n, key):
    """等距抽样：剔除高风险后剩余M条按单据编号升序，k=ceil(M/n)，取1,1+k,..."""
    M = len(recs)
    k = math.ceil(M / n)
    idxs = list(range(0, M, k))
    return idxs, k

# 控制点映射：(ctrl_no, name, sheet, pop_func_name, method, n, hr_key or None, desc_attr)
MAP = [
 ('PM-01','供应商付款双人复核','payments','ge10k','等距',30,'pay80','付款申请单·金额USD'),
 ('PM-02','供应商资质年审跟踪','certs','all','全查',None,None,'供应商资质清单·证书'),
 ('PM-03','付款三单匹配拦截','payments','all','等距',40,'pay','付款申请单·金额USD'),
 ('PM-04','费用报销预算占用','expenses','all','等距',25,'exp','费用报销单·金额USD'),
 ('OR-02','渠道退款率异常冻结','refunds','all','等距',50,'ref','退款审批单·金额USD'),
 ('OR-03','平台结算对账预警','settle','all','全查',None,None,'结算差异记录·差异率%'),
 ('OR-06','单笔≥US$500退款审批','refunds','ge500','等距',30,'ref','退款审批单·金额USD'),
 ('OP-01','促销折扣审批分级','promos','all','等距',30,'promo','促销审批单·折扣率%'),
 ('OP-02','促销价比价留存','promos','ge10','等距',25,'promo','促销审批单·折扣率%'),
 ('IT-01','平台账号权限季度复核','accounts','all','全查',None,None,'平台账号清单·权限等级'),
]
def get_pop(sheet, kind):
    rs = SHEETS[sheet]
    if kind == 'ge10k': return pop_payments_ge10k(rs)
    if kind == 'all':
        if sheet == 'payments': return pop_payments_all(rs)
        if sheet == 'expenses': return pop_exp_all(rs)
        if sheet == 'refunds': return pop_ref_all(rs)
        if sheet == 'settle': return pop_settle_all(rs)
        if sheet == 'promos': return pop_promo_all(rs)
        if sheet == 'accounts': return pop_acc_all(rs)
        if sheet == 'certs': return pop_cert_all(rs)
    if kind == 'ge500': return pop_ref_ge500(rs)
    if kind == 'ge10': return pop_promo_ge10(rs)
    raise ValueError(kind)

def attr_str(rec, sheet):
    if sheet == 'payments': return f"金额USD {rec['amt']:,}"
    if sheet == 'expenses': return f"金额USD {rec['amt']:,}"
    if sheet == 'refunds': return f"金额USD {rec['amt']:,}"
    if sheet == 'settle': return f"差异率 {rec['rate']}%"
    if sheet == 'promos': return f"折扣率 {rec['disc']}%"
    if sheet == 'accounts': return f"权限 {rec['perm']} / {rec['status']}"
    if sheet == 'certs': return f"{rec['ctype']} 到期 {rec['exp']}"
    return ''

def date_str(rec, sheet):
    if sheet == 'certs': return rec['exp']
    if sheet == 'accounts': return rec['review']
    if sheet == 'settle': return rec['per']
    return rec['date']

# ============ 执行抽样 ============
sample_rows = []   # deliverable 明细
summary = []       # 汇总
excluded = []      # 排除清单
all_samples = {}   # ctrl -> list of rec

for ctrl, name, sheet, kind, method, n, hrkey, attrdesc in MAP:
    pop = get_pop(sheet, kind)
    pop_sorted = sorted(pop, key=lambda r: sortkey(r, sheet))
    total_valid = len(pop_sorted)
    if method == '全查' or total_valid < 100:
        chosen = list(pop_sorted)
        for i, r in enumerate(chosen, 1):
            sample_rows.append([ctrl, name, r[IDKEY[sheet]], date_str(r, sheet), attr_str(r, sheet),
                                i, '全查（总体<100条）', '—', '—'])
        all_samples[ctrl] = chosen
        summary.append(dict(ctrl=ctrl, name=name, sheet=sheet, total=total_valid,
                            hr=0, M=total_valid, method='全查', n='—', k='—',
                            s_eq=0, S=len(chosen),
                            uniq=len({r[IDKEY[sheet]] for r in chosen})))
        continue
    hr_fn = HR[hrkey]
    rank = {r[IDKEY[sheet]]: i + 1 for i, r in enumerate(pop_sorted)}
    hr_recs = [r for r in pop_sorted if hr_fn(r)]
    rest = [r for r in pop_sorted if not hr_fn(r)]
    M = len(rest)
    k = math.ceil(M / n)
    idxs = list(range(0, M, k))
    sys_recs = [rest[i] for i in idxs]
    chosen = hr_recs + sys_recs
    # 明细行：高风险全查项（总体内原始排序号）+ 等距项（M内排序号）
    for r in hr_recs:
        sample_rows.append([ctrl, name, r[IDKEY[sheet]], date_str(r, sheet), attr_str(r, sheet),
                            rank[r[IDKEY[sheet]]], '高风险全查', '—', '—'])
    for j, r in enumerate(sys_recs, 1):
        pos = idxs[j-1] + 1   # 1-based 排序号
        sample_rows.append([ctrl, name, r[IDKEY[sheet]], date_str(r, sheet), attr_str(r, sheet),
                            pos, '等距抽样', k, j])
    all_samples[ctrl] = chosen
    summary.append(dict(ctrl=ctrl, name=name, sheet=sheet, total=total_valid,
                        hr=len(hr_recs), M=M, method='等距抽样', n=n, k=k,
                        s_eq=len(sys_recs), S=len(chosen),
                        uniq=len({r[IDKEY[sheet]] for r in chosen})))

# 排除清单（附件各表 status != 有效）
for sheet, label in [('payments','付款申请单'),('expenses','费用报销单'),
                     ('refunds','退款审批单'),('promos','促销折扣审批单')]:
    for r in SHEETS[sheet]:
        if r.get('status') != '有效':
            excluded.append([label, r['no'], r.get('date',''), r['status'],
                             attr_str(r, sheet)])

# 唯一单据去重统计（按来源sheet内编号去重；跨sheet不同编号体系不去重）
uniq_by_sheet = {}
for s in SHEETS:
    ids = set()
    for ctrl, recs in all_samples.items():
        pass
# 更简单：统计样本明细中"单据编号"去重（编号含前缀已唯一）
all_ids = [row[2] for row in sample_rows]
uniq_total = len(set(all_ids))
total_sample_rows = len(sample_rows)

print('== 样本量汇总 ==')
for s in summary:
    print(s['ctrl'], s['name'], '总体', s['total'], '高风险', s['hr'], 'M', s['M'],
          s['method'], 'n', s['n'], 'k', s['k'], 'S_eq', s['s_eq'], 'S', s['S'])
print('样本明细行数:', total_sample_rows, '唯一单据:', uniq_total, '排除:', len(excluded))

# ============ 附件落盘 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '付款申请单'
hdr = ['付款单号','申请日期','供应商编码','供应商名称','事由类型','币种','原币金额','金额USD','三单匹配状态','预算占用','异常标记','状态','备注']
data = [[p['no'],p['date'],p['sup'],p['supn'],p['ptype'],p['ccy'],p['amt'],p['amt'],p['match'],p['budget'],p['anomaly'],p['status'],p['memo']] for p in payments]
style_sheet(ws, hdr, data, [14,11,11,20,9,7,10,11,11,9,9,9,18],
 '棉朵BloomBaby · 附件01-表1 采购付款申请单总体（2025-07-01~09-30，Q3）',
 notes=['口径说明：①总体期间2025-07-01~2025-09-30，单据按申请日期归属；②"状态"=有效/已作废/已红冲，非有效记录不属于抽样总体（CS-05排除）；③金额USD为管理口径折算值；④本表不含抽样结论。'], freeze=4)
ws2 = wb.create_sheet('费用报销单')
hdr2 = ['报销单号','申请日期','申请人','部门','事由类型','金额USD','预算科目占用','事前审批','异常标记','状态']
data2 = [[e['no'],e['date'],e['person'],e['dept'],e['etype'],e['amt'],e['budget'],e['preapp'],e['anomaly'],e['status']] for e in expenses]
style_sheet(ws2, hdr2, data2, [14,11,9,14,10,11,12,9,9,9],
 '棉朵BloomBaby · 附件01-表2 费用报销单总体（2025-07-01~09-30，Q3）',
 notes=['口径说明：①总体期间2025-07-01~2025-09-30；②"预算科目占用"=事前是否占用预算科目；③"事前审批"=报销前是否完成审批；④非有效状态记录按CS-05排除。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_采购付款与报销总体.xlsx'))

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '退款审批单'
hdr = ['退款单号','退款申请日期','渠道','订单号','金额USD','退款原因','退款率异常','审批人级别','SLA超时','异常标记','状态']
data = [[r['no'],r['date'],r['ch'],r['order'],r['amt'],r['reason'],r['rate_abn'],r['appr'],r['sla'],r['anomaly'],r['status']] for r in refunds]
style_sheet(ws, hdr, data, [14,13,9,14,10,12,10,10,9,9,9],
 '棉朵BloomBaby · 附件02-表1 退款审批单总体（2025-07-01~09-30，Q3）',
 notes=['口径说明：①总体期间2025-07-01~2025-09-30；②"退款率异常"=该订单所在渠道类目退款率超渠道均值2倍；③"审批人级别"=实际办理审批的级别；④非有效状态记录按CS-05排除。'], freeze=4)
ws2 = wb.create_sheet('结算差异记录')
hdr2 = ['记录编号','结算周期','渠道','差异方向','差异金额USD','差异率%','差异原因','预警触发','状态']
data2 = [[s['no'],s['per'],s['ch'],s['direction'],s['amt'],s['rate'],s['reason'],s['warn'],s['status']] for s in settle]
style_sheet(ws2, hdr2, data2, [13,11,9,9,12,9,14,9,8],
 '棉朵BloomBaby · 附件02-表2 平台结算差异记录（2025-07~09三期）',
 notes=['口径说明：①结算周期=月结批次（2025-07/08/09）；②"差异率%"=差异金额÷该期渠道结算额；③"预警触发"=差异>0.5%阈值时系统是否预警；④本表为全查总体。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_订单履约结算总体.xlsx'))

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '促销折扣审批单'
hdr = ['审批单号','活动名称','渠道','审批日期','提报人','折扣率%','审批人级别','比价记录数','异常标记','状态']
data = [[p['no'],p['act'],p['ch'],p['date'],p['person'],p['disc'],p['appr'],p['cmpn'],p['anomaly'],p['status']] for p in promos]
style_sheet(ws, hdr, data, [14,12,9,11,9,9,10,10,9,9],
 '棉朵BloomBaby · 附件03 促销折扣审批单总体（2025-07-01~09-30，Q3）',
 notes=['口径说明：①总体期间2025-07-01~09-30，按审批日期归属；②"折扣率%"=活动最高折扣幅度；③"比价记录数"=审批附件中留存的比价记录条数；④非有效状态记录按CS-05排除。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_促销价格审批总体.xlsx'))

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '平台账号清单'
hdr = ['账号编号','平台','账号名称','部门','岗位','权限等级','账号状态','入职日期','离职日期','最近权限复核日期','异常标记']
data = [[a['no'],a['plat'],a['name'],a['dept'],a['role'],a['perm'],a['status'],a['hire'],a['leave'] or '—',a['review'],a['anomaly']] for a in accounts]
style_sheet(ws, hdr, data, [10,9,16,14,10,9,9,11,11,14,9],
 '棉朵BloomBaby · 附件04-表1 平台卖家账号清单（截至2025-10-31）',
 notes=['口径说明：①本表为时点清单（基准日2025-10-31），非期间流水；②"最近权限复核日期"=上次季度权限复核执行日；③"账号状态"含在职/已离职；④本表为全查总体。'], freeze=4)
ws2 = wb.create_sheet('供应商资质清单')
hdr2 = ['证书编号','供应商编码','供应商名称','资质类型','证书编号','到期日期','最近核验日期','状态','异常标记']
data2 = [[c['no'],c['sup'],c['supn'],c['ctype'],c['certno'],c['exp'],c['verify'],c['status'],c['anomaly']] for c in certs]
style_sheet(ws2, hdr2, data2, [11,11,20,10,14,11,13,9,9],
 '棉朵BloomBaby · 附件04-表2 供应商资质证书清单（截至2025-10-31）',
 notes=['口径说明：①本表为时点清单；②"状态"=有效/已过期/待更新（以基准日2025-10-31判断）；③一证一行，同一供应商可有多条资质；④本表为全查总体。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_权限与资质总体.xlsx'))

# ============ 附件05 抽样方案 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '抽样规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['CS-01','总体口径','总体期间2025-07-01~2025-09-30（Q3）；单据按业务发生日期归属；抽样基准日2025-10-31；总体规模以附件实际有效记录为准','—'],
 ['CS-02','高风险全查','总体内满足映射表"高风险全查条件"的记录全部纳入样本，不占等距抽样名额','高风险条件按控制点逐条列明于映射表'],
 ['CS-03','等距抽样','剔除高风险全查记录后剩余M条，按单据编号升序编号1..M；抽样间隔k=⌈M/n⌉（n=目标样本量，向上取整）；从第1条起取第1、1+k、1+2k…≤M的记录；等距抽样抽出数S_eq=实际条数（S_eq≤n，因间隔取整可能小于n，不再补抽）；控制点样本数S=高风险全查数+S_eq','起点固定为第1条，保证可复算；n仅约束等距部分'],
 ['CS-04','样本归属','同一单据可同时为多个控制点样本（各控制点分别执行测试）；报告按控制点列示样本，并给出去重后唯一单据总数','—'],
 ['CS-05','排除项','各表"状态"≠有效（已作废/已红冲）的记录不进入总体，单独列示排除清单（单据编号/状态/事由）','—'],
 ['CS-06','小总体全查','总体有效记录<100条的控制点直接全查，不再等距抽样','适用OR-03/IT-01/PM-02'],
 ['CS-07','底稿要求','抽样底稿须含全链路数字：总体数→高风险数→M→k→S，并注明抽取序号','—'],
 ['CS-08','交付结构','输出《控制测试样本抽取底稿》：样本明细（控制点/单据编号/日期/关键属性/总体内排序号/抽取方式/间隔k/抽取序号）+样本量汇总+排除清单+口径说明','—'],
]
style_sheet(ws, hdr, rules, [10,16,95,32],
 '棉朵BloomBaby · 附件05-表1 控制测试抽样方案 CS-01~08（2025年度内控专项审计）',
 notes=['说明：①本方案经审计项目经理2025-10-13批准；②总体筛选条件先行（映射表"总体筛选条件"），高风险全查在总体内判定（CS-02）；③等距抽样起点固定第1条（CS-03）。'])
ws2 = wb.create_sheet('控制点映射')
hdr2 = ['控制点编号','控制点名称','总体来源','总体筛选条件','抽样方式','目标样本量n','高风险全查条件','备注']
maprows = [
 ['PM-01','供应商付款双人复核','附件01-表1 付款申请单','金额USD≥10,000','等距抽样',30,'金额USD≥80,000 或 异常标记=是 或 三单匹配状态=不匹配','对应缺陷IC-2025-001'],
 ['PM-02','供应商资质年审跟踪','附件04-表2 供应商资质清单','全部','全查（总体<100）','—','—','对应缺陷IC-2025-002'],
 ['PM-03','付款三单匹配拦截','附件01-表1 付款申请单','全部有效记录','等距抽样',40,'金额USD≥50,000 或 异常标记=是 或 三单匹配状态=不匹配','对应缺陷IC-2025-003'],
 ['PM-04','费用报销预算占用','附件01-表2 费用报销单','全部有效记录','等距抽样',25,'异常标记=是 或 金额USD≥5,000 或 预算科目占用=否','对应缺陷IC-2025-004'],
 ['OR-02','渠道退款率异常冻结','附件02-表1 退款审批单','全部有效记录','等距抽样',50,'金额USD≥2,000 或 异常标记=是 或 退款率异常=是','对应缺陷IC-2025-006'],
 ['OR-03','平台结算对账预警','附件02-表2 结算差异记录','全部','全查（总体<100）','—','—','对应缺陷IC-2025-005'],
 ['OR-06','单笔≥US$500退款审批','附件02-表1 退款审批单','金额USD≥500','等距抽样',30,'金额USD≥2,000 或 异常标记=是 或 退款率异常=是','对应缺陷IC-2025-007'],
 ['OP-01','促销折扣审批分级','附件03 促销折扣审批单','全部有效记录','等距抽样',30,'折扣率≥30% 或 异常标记=是','对应缺陷IC-2025-010'],
 ['OP-02','促销价比价留存','附件03 促销折扣审批单','折扣率≥10%','等距抽样',25,'折扣率≥30% 或 异常标记=是','对应缺陷IC-2025-011'],
 ['IT-01','平台账号权限季度复核','附件04-表1 平台账号清单','全部','全查（总体<100）','—','—','对应缺陷IC-2025-013'],
]
style_sheet(ws2, hdr2, maprows, [10,18,20,22,14,12,52,20],
 '棉朵BloomBaby · 附件05-表2 控制点-总体映射表（10个控制点）',
 notes=['口径说明：①"总体筛选条件"先行过滤总体；②"高风险全查条件"在总体内判定；③目标样本量n仅适用于等距抽样；④备注列标注对应审计缺陷编号（缺陷清单属审计后续程序，本表仅作追踪索引）。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_控制测试抽样方案.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '样本明细'
hdr = ['控制点编号','控制点名称','单据编号','单据日期/周期','关键属性','总体内排序号','抽取方式','抽样间隔k','抽取序号']
style_sheet(ws, hdr, sample_rows, [10,18,14,13,16,11,14,9,9],
 '棉朵BloomBaby · 控制测试样本抽取底稿·样本明细（基准日2025-10-31）',
 notes=['口径：①"总体内排序号"=剔除高风险后按单据编号升序的序号（等距项）；高风险全查项序号为总体内原始排序；②"抽取序号"=等距抽样中第几个样本（1起）；③同一单据可为多个控制点样本（CS-04）。'], freeze=4)

ws = wb.create_sheet('样本量汇总')
hdr = ['控制点编号','控制点名称','总体来源','总体数','高风险全查数','剔除后M','抽样方式','目标样本量n','间隔k','等距抽出数','样本数S','样本内唯一单据数']
data = [[s['ctrl'],s['name'],s['sheet'],s['total'],s['hr'],s['M'],s['method'],
         s['n'] if s['n'] else '—', s['k'] if s['k'] else '—', s['s_eq'], s['S'], s['uniq']] for s in summary]
style_sheet(ws, hdr, data, [10,18,10,9,13,9,12,11,8,11,9,15],
 '棉朵BloomBaby · 控制测试样本抽取底稿·样本量汇总（CS-07全链路数字）',
 notes=['口径：①总体数=该控制点总体内有效记录数；②高风险全查数=CS-02命中数；③M=总体数−高风险数；④等距抽出数=S_eq（≤n，CS-03）；⑤样本数S=高风险全查数+等距抽出数（全查控制点S=总体数）；⑥样本内唯一单据数=该控制点样本去重后数量。'], freeze=4)

ws = wb.create_sheet('排除清单')
hdr = ['总体来源','单据编号','单据日期','状态','关键属性']
style_sheet(ws, hdr, excluded, [16,14,11,9,16],
 '棉朵BloomBaby · 控制测试样本抽取底稿·排除清单（CS-05）',
 notes=['口径：①状态≠有效（已作废/已红冲）的记录不进入任何抽样总体；②共%d条。' % len(excluded)], freeze=4)

ws = wb.create_sheet('口径说明')
from openpyxl.styles import Alignment as _AL
notes = [
 '1. 抽样基准日2025-10-31；总体期间2025-07-01~2025-09-30（Q3）；规则依据附件05 CS-01~08。',
 f'2. 覆盖10个控制点：等距抽样7个（PM-01/PM-03/PM-04/OR-02/OR-06/OP-01/OP-02）、全查3个（PM-02资质清单/OR-03结算差异/IT-01账号清单）。',
 f'3. 样本明细共{total_sample_rows}行（按控制点计，含跨控制点重复单据）；去重后唯一单据{uniq_total}个。',
 f'4. 排除清单{len(excluded)}条（已作废/已红冲），不进入总体。',
 '5. 等距抽样起点固定第1条，间隔k=⌈M/n⌉；等距抽出数S_eq≤n属正常（CS-03）；样本数S=高风险全查数+S_eq。',
 '6. 同一单据可为多个控制点样本，报告按控制点列示并给出去重数（CS-04）。',
 '7. 金额均为USD管理口径；比率保留附件原值。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = _AL(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '控制测试样本抽取底稿.xlsx'))

# ============ derived.json ============
ctrl_sheet = {m[0]: m[2] for m in MAP}
samples_out = {}
for c, recs in all_samples.items():
    sh = ctrl_sheet[c]
    samples_out[c] = [{'no': r[IDKEY[sh]], 'date': date_str(r, sh), 'attr': attr_str(r, sh)}
                      for r in recs]
json.dump(dict(
    asof='2025-10-31', period='2025-07-01~2025-09-30',
    pop_counts={s['ctrl']: s['total'] for s in summary},
    summary=summary,
    n_sample_rows=total_sample_rows, n_uniq=uniq_total, n_excluded=len(excluded),
    excluded_count_by_sheet={s: sum(1 for r in SHEETS[s] if r.get('status')!='有效')
                             for s in ['payments','expenses','refunds','promos']},
    samples=samples_out,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. derived.json written')
