#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057315820605184 · 内部控制与审计工作流/验证控制整改效果（整改后控制运行有效性测试）
场景：内部审计部于2026-02-05前对2025年度内控专项审计中"验收通过"的6项整改对应控制点，
在整改生效后测试窗2026-01-01~01-31内对新发生交易执行控制运行有效性测试，按《控制有效性
测试规则》ET-01~08判定控制有效性。与 wave_73 整改计划/验收复核同宇宙。

测试控制点（验收通过→进入有效性测试）：
PM-01付款双人复核(IC-001)、PM-03三单匹配(IC-003)、OR-03结算对账(IC-005)、
OR-06退款≥$500审批(IC-007)、OP-01折扣审批分级(IC-010)、IT-01账号权限复核(IC-013)。

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys, random
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave74_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet

random.seed(7404)
D0, D1 = date(2026, 1, 1), date(2026, 1, 31)
SPAN = (D1 - D0).days
def rdate(): return (D0 + timedelta(days=random.randint(0, SPAN))).isoformat()

APPLICANTS = ['王芳','李娜','张伟','刘洋','陈静','赵磊','孙倩','周凯','吴敏','郑爽','何俊','唐颖']
REVIEWERS = ['采购经理-赵鹏','采购经理-孙立','财务共享-郑楠','财务共享-周婷','仓储主管-高翔']
SUPPLIERS = ['SUP-001 宁波慈溪婴童','SUP-007 义乌国际商贸','SUP-012 武汉东西湖玩具','SUP-019 中山小榄家电',
             'SUP-023 南昌高新棉纺','SUP-027 重庆两江服饰','SUP-031 长春宽城毛绒','SUP-035 沈阳浑南玩具']
CH = ['AMZ-US','AMZ-EU','DTC','TT-US','TT-UK','ML-MX','TMALL']
CH_W = [0.30,0.18,0.16,0.10,0.06,0.12,0.08]
REF_REASONS = ['质量问题退货','拍错/不想要','物流破损','尺码不合适','过敏/不适','其他']
APPROVERS = ['专员','主管','总监','未审批']
PRM_ACTS = ['开学季','年货节','情人节','春节档','日常活动']
PRM_CH = ['AMZ-US','AMZ-EU','DTC','TT-US','TT-UK','ML-MX']
PLATS = ['AMZ-US','AMZ-EU','AMZ-UK','DTC','TT-US','TT-UK','ML-MX','TMALL']
IT_DEPTS = ['海外运营中心','品牌营销中心','供应链中心','财务法务部','商品中心','IT部']
IT_ROLES = ['运营专员','运营主管','采购专员','财务专员','品牌专员','仓储主管','客服主管','IT管理员','法务专员']

# ============ 测试总体生成 ============
# 1) PM-01 付款≥$10k 双人复核测试（46条）
pm01 = []
for i in range(46):
    amt = round(random.uniform(10000, 150000) / 10) * 10
    app = random.choice(APPLICANTS)
    # 复核人通常≠申请人；后面手工置2条偏差
    rev = random.choice([r for r in REVIEWERS])
    pm01.append(dict(no=f'PAY26-{i+1:04d}', date=rdate(), sup=random.choice(SUPPLIERS),
        amt=amt, app=app, rev=rev, rec='有'))
# 偏差1: 复核人=申请人（同一人）；偏差2: 复核记录缺失
dev_pm01 = [5, 23]
pm01[dev_pm01[0]]['rev'] = pm01[dev_pm01[0]]['app']
pm01[dev_pm01[1]]['rec'] = '无'

# 2) PM-03 三单匹配测试（44条，付款≥$5k）——全部不匹配单均被拦截→0偏差
pm03 = []
for i in range(44):
    amt = round(random.uniform(5000, 120000) / 10) * 10
    m = random.choices(['匹配','不匹配','缺失'], weights=[0.90,0.07,0.03])[0]
    intercept = '—' if m == '匹配' else '已拦截退回'
    pm03.append(dict(no=f'PAYM-{i+1:04d}', date=rdate(), amt=amt,
        po=f'PO-2026-{random.randint(1000,9999)}', grn=f'GRN-2026-{random.randint(1000,9999)}',
        inv=f'INV-2026-{random.randint(1000,9999)}', match=m, intercept=intercept))

# 3) OR-03 结算对账测试（36条，周结算差异）
or03 = []
for i in range(36):
    ch = random.choices(CH, weights=CH_W)[0]
    rate = round(random.uniform(-1.2, 1.2), 2)
    if abs(rate) > 0.5:
        warn = '是'   # 所有>0.5%均预警 → 0偏差
    else:
        warn = '否'
    or03.append(dict(no=f'SET26-{i+1:03d}', week=f'2026-W{random.randint(1,5)}', ch=ch,
        amt=round(random.uniform(200, 98000) / 100) * 100, rate=rate, warn=warn))

# 4) OR-06 退款≥$500审批测试（38条）——全部≥主管，仅手工置1条专员审批偏差
or06 = []
for i in range(38):
    amt = round(random.uniform(500, 6000) / 10) * 10
    appr = random.choices(APPROVERS[1:3], weights=[0.75,0.25])[0]  # 主管/总监
    or06.append(dict(no=f'REF26-{i+1:04d}', date=rdate(), ch=random.choice(CH),
        amt=amt, reason=random.choice(REF_REASONS), appr_person=random.choice(APPLICANTS),
        appr_level=appr))
or06[11]['appr_level'] = '专员'
or06[11]['appr_person'] = '客服专员-小刘'

# 5) OP-01 折扣审批分级测试（48条）——审批级别默认=分级要求，仅手工置5条不足级偏差
op01 = []
for i in range(48):
    dr = random.random()
    if dr < 0.42: disc = round(random.uniform(5, 10), 1)
    elif dr < 0.80: disc = round(random.uniform(10, 30), 1)
    else: disc = round(random.uniform(30, 45), 1)
    req = '专员' if disc < 10 else ('主管' if disc < 30 else '总监')
    # 15%概率高配一级（不构成偏差），其余=要求级别
    if req != '总监' and random.random() < 0.15:
        lvl = {'专员':'主管','主管':'总监'}[req]
    else:
        lvl = req
    op01.append(dict(no=f'PRM26-{i+1:04d}', date=rdate(), act=random.choice(PRM_ACTS),
        ch=random.choice(PRM_CH), disc=disc, lvl=lvl, cmpn=random.randint(0,5)))
# 手工置5条偏差：3条≥30%由主管审批（须总监）+ 2条10-30%由专员审批（须≥主管）
picked = {'hi': [], 'mid': []}
for i, r in enumerate(op01):
    if r['disc'] >= 30 and len(picked['hi']) < 3: picked['hi'].append(i)
    if 10 <= r['disc'] < 30 and len(picked['mid']) < 2: picked['mid'].append(i)
for i in picked['hi']: op01[i]['lvl'] = '主管'
for i in picked['mid']: op01[i]['lvl'] = '专员'
dev_idx = picked['hi'] + picked['mid']
print('OP-01 deviations:', [(op01[i]['no'], op01[i]['disc'], op01[i]['lvl']) for i in dev_idx])

# 6) IT-01 账号权限复核测试（46个，快照2026-01-31）
# 状态仅三类：在职（复核日期均≥2025-10-01）/已回收（离职已回收）/已离职待回收（偏差）
it01 = []
acc_n = 0
for i, plat in enumerate(PLATS):
    n_acc = 6 if plat != 'TMALL' else 4
    for j in range(n_acc):
        acc_n += 1
        # 每个平台前2个账号中第2个标记已回收（模拟季度回收动作），其余在职
        status = '已回收' if j == 1 else '在职'
        it01.append(dict(no=f'ACC26-{acc_n:03d}', plat=plat,
            name=f'{plat.lower()}-acct-{j+1}', dept=random.choice(IT_DEPTS),
            role=random.choice(IT_ROLES), perm=random.choices(['普通','主管','管理员'],weights=[0.7,0.2,0.1])[0],
            status=status,
            leave=(f'2025-{random.randint(10,12):02d}-{random.randint(1,28):02d}' if status=='已回收' else ''),
            review=f'2025-{random.randint(10,12):02d}-{random.randint(1,28):02d}'))
# 偏差2条：1条在职账号复核日期过旧（idx8=j2在职）+ 1条离职待回收（idx19）
it01[8]['review'] = '2025-08-15'
it01[19]['status'] = '已离职待回收'
it01[19]['leave'] = '2025-12-20'

# ============ 偏差判定 ============
LVL = {'未审批':0,'专员':1,'主管':2,'总监':3}
def lvl_of(s): return LVL.get(s, 0)

def dev_pm01(r): return r['rev'] == r['app'] or r['rec'] == '无'
def dev_pm03(r): return r['match'] != '匹配' and r['intercept'] == '未拦截'
def dev_or03(r): return abs(r['rate']) > 0.5 and r['warn'] == '否'
def dev_or06(r): return lvl_of(r['appr_level']) < LVL['主管']
def dev_op01(r):
    req = LVL['专员'] if r['disc'] < 10 else (LVL['主管'] if r['disc'] < 30 else LVL['总监'])
    return lvl_of(r['lvl']) < req
def dev_it01(r):
    if r['status'] == '在职' and r['review'] < '2025-10-01': return True
    if r['status'] == '已离职待回收': return True
    return False

TESTS = [
 ('PM-01','付款双人复核','pm01',dev_pm01,'付款申请单·金额USD≥10,000'),
 ('PM-03','付款三单匹配拦截','pm03',dev_pm03,'付款申请单·金额USD≥5,000'),
 ('OR-03','平台结算对账预警','or03',dev_or03,'结算差异记录·周结算'),
 ('OR-06','单笔≥US$500退款审批','or06',dev_or06,'退款审批单·金额USD≥500'),
 ('OP-01','促销折扣审批分级','op01',dev_op01,'促销折扣审批单·全部'),
 ('IT-01','平台账号权限复核','it01',dev_it01,'平台账号清单·快照2026-01-31'),
]
DATA = {'pm01':pm01,'pm03':pm03,'or03':or03,'or06':or06,'op01':op01,'it01':it01}

results = []
for ctrl, name, key, fn, scope in TESTS:
    recs = DATA[key]
    devs = [r for r in recs if fn(r)]
    n = len(recs); dn = len(devs)
    rate = round(dn / n * 100, 1)
    if rate == 0: concl = '控制有效'
    elif rate <= 5: concl = '基本有效（关注）'
    else: concl = '控制仍失效'
    results.append(dict(ctrl=ctrl, name=name, scope=scope, n=n, dn=dn, rate=rate,
                        concl=concl, devs=devs))
    print(ctrl, name, f'测试{n} 偏差{dn} 偏差率{rate}% -> {concl}')

# ============ 附件落盘 ============
# 附件01 整改完成与控制生效台账
EFFECT = [
 ['PM-01','IC-2025-001','付款≥US$10,000执行双人复核（申请人≠复核人），复核记录留痕','2025-11-20','赵鹏','验收通过','付款申请单·金额USD≥10,000'],
 ['PM-03','IC-2025-003','ERP付款审批增加PO/入库单/发票三单匹配校验，不匹配自动拦截','2026-01-10','赵鹏','验收通过','付款申请单·金额USD≥5,000'],
 ['OR-03','IC-2025-005','平台结算对账自动化，差异>0.5%自动预警推送财务法务部','2025-12-26','周婷','验收通过','结算差异记录·周结算'],
 ['OR-06','IC-2025-007','单笔≥US$500退款须客服主管审批；权限收紧+全员岗前培训','2025-11-18','陈默','验收通过','退款审批单·金额USD≥500'],
 ['OP-01','IC-2025-010','修订促销审批权限矩阵：折扣<10%专员/<30%主管/≥30%总监','2026-01-15','林悦','验收通过','促销折扣审批单·全部'],
 ['IT-01','IC-2025-013','平台账号权限季度复核；离职当日回收全部系统权限','2026-01-25','周婷','验收通过','平台账号清单·快照'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制生效台账'
hdr = ['控制点编号','对应缺陷','新控制规则描述','整改生效日期','责任人','验收状态','测试总体范围']
style_sheet(ws, hdr, EFFECT, [10,13,58,12,9,10,30],
 '棉朵BloomBaby · 附件01 整改完成与控制生效台账（6项验收通过整改）',
 notes=['口径说明：①仅列入整改验收通过的6项整改对应控制点；②"整改生效日期"=新控制开始运行日期，均≤2026-01-01故测试窗取2026-01整月；③"测试总体范围"=测试窗内纳入测试的记录筛选条件；④本表不含测试结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_整改完成与控制生效台账.xlsx'))

# 附件02 测试规则
RULES = [
 ['ET-01','测试范围','仅对验收通过的整改控制点执行运行有效性测试；测试窗=2026-01-01~2026-01-31；各控制生效日均≤2026-01-01（见附件01），测试窗内全部符合条件记录纳入','—'],
 ['ET-02','测试样本','测试样本=测试窗内符合总体范围的全部记录，全查不再抽样；记录数即测试数','—'],
 ['ET-03','偏差判定','逐条记录按新控制规则判定"符合/偏差"；偏差定义按控制点列明：PM-01=复核人=申请人或复核记录=无；PM-03=三单不匹配且未拦截；OR-03=差异率>0.5%且预警=否；OR-06=审批人级别<主管或未审批；OP-01=审批级别低于分级要求（<10%须≥专员、10-30%须≥主管、≥30%须总监）；IT-01=在职账号最近复核日期<2025-10-01或已离职账号未回收','级别序：未审批<专员<主管<总监'],
 ['ET-04','偏差率与结论','偏差率=偏差数÷测试数×100%（保留1位小数）；偏差率=0%→控制有效；0%<偏差率≤5%→基本有效（列关注事项）；偏差率>5%→控制仍失效（退回整改）','分母=测试数'],
 ['ET-05','口径','金额USD管理口径；日期按自然日；比率保留1位小数；测试数/偏差数为整数','—'],
 ['ET-06','边界','生效日前（2026-01-01前）发生的交易不纳入测试；测试窗外记录不纳入；快照类总体（IT-01）以2026-01-31时点为准','—'],
 ['ET-07','失效处理','判定"控制仍失效"的控制点退回整改，重新整改完成后再次执行有效性测试','—'],
 ['ET-08','交付结构','输出《整改后控制有效性测试报告》：测试结果总表（逐控制测试数/偏差数/偏差率/结论）+偏差明细+结论分级汇总+口径说明','—'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '测试规则'
style_sheet(ws, ['规则编号','规则名称','口径','说明'], RULES, [10,18,95,30],
 '棉朵BloomBaby · 附件02 控制有效性测试规则 ET-01~08',
 notes=['说明：①本规则经审计项目组2026-02-03批准；②偏差判定按控制点逐条列明（ET-03）；③结论分级阈值为硬性规则（ET-04）。'])
wb.save(os.path.join(ATT, '附件02_控制有效性测试规则.xlsx'))

# 附件03 测试总体（6 sheets）
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'PM-01付款双人复核'
hdr = ['付款单号','日期','供应商','金额USD','申请人','复核人','复核记录']
data = [[p['no'],p['date'],p['sup'],p['amt'],p['app'],p['rev'],p['rec']] for p in pm01]
style_sheet(ws, hdr, data, [13,11,24,11,9,16,9],
 '棉朵BloomBaby · 附件03-表1 PM-01 付款双人复核测试总体（2026-01整月，金额USD≥10,000）',
 notes=['口径：①测试窗2026-01-01~01-31；②新控制规则=付款≥US$10,000双人复核（申请人≠复核人）且复核记录留痕；③本表不含测试结论。'], freeze=4)
ws = wb.create_sheet('PM-03三单匹配')
hdr = ['付款单号','日期','金额USD','PO单号','入库单号','发票号','三单匹配状态','拦截状态']
data = [[p['no'],p['date'],p['amt'],p['po'],p['grn'],p['inv'],p['match'],p['intercept']] for p in pm03]
style_sheet(ws, hdr, data, [13,11,11,14,14,14,11,12],
 '棉朵BloomBaby · 附件03-表2 PM-03 三单匹配测试总体（2026-01整月，金额USD≥5,000）',
 notes=['口径：①测试窗2026-01-01~01-31；②新控制规则=PO/入库单/发票三单匹配，不匹配自动拦截；③"拦截状态"=系统对不匹配单的处置。'], freeze=4)
ws = wb.create_sheet('OR-03结算对账')
hdr = ['记录编号','结算周次','渠道','差异金额USD','差异率%','预警触发']
data = [[s['no'],s['week'],s['ch'],s['amt'],s['rate'],s['warn']] for s in or03]
style_sheet(ws, hdr, data, [12,11,9,13,9,9],
 '棉朵BloomBaby · 附件03-表3 OR-03 结算对账测试总体（2026-01周结算差异记录）',
 notes=['口径：①测试窗2026-01-01~01-31；②新控制规则=结算对账自动化，差异率>0.5%自动预警；③"差异率%"=差异金额÷该期渠道结算额。'], freeze=4)
ws = wb.create_sheet('OR-06退款审批')
hdr = ['退款单号','日期','渠道','金额USD','退款原因','审批人','审批人级别']
data = [[r['no'],r['date'],r['ch'],r['amt'],r['reason'],r['appr_person'],r['appr_level']] for r in or06]
style_sheet(ws, hdr, data, [13,11,9,10,12,14,10],
 '棉朵BloomBaby · 附件03-表4 OR-06 退款≥US$500审批测试总体（2026-01整月）',
 notes=['口径：①测试窗2026-01-01~01-31；②新控制规则=单笔≥US$500退款须客服主管审批（级别≥主管）；③级别序：未审批<专员<主管<总监。'], freeze=4)
ws = wb.create_sheet('OP-01折扣审批')
hdr = ['审批单号','日期','活动名称','渠道','折扣率%','审批人级别','比价记录数']
data = [[p['no'],p['date'],p['act'],p['ch'],p['disc'],p['lvl'],p['cmpn']] for p in op01]
style_sheet(ws, hdr, data, [13,11,11,9,9,11,10],
 '棉朵BloomBaby · 附件03-表5 OP-01 折扣审批分级测试总体（2026-01整月）',
 notes=['口径：①测试窗2026-01-01~01-31；②新控制规则=折扣<10%须≥专员、10%≤折扣<30%须≥主管、≥30%须总监；③级别序：未审批<专员<主管<总监。'], freeze=4)
ws = wb.create_sheet('IT-01账号权限')
hdr = ['账号编号','平台','账号名称','部门','岗位','权限等级','账号状态','离职日期','最近权限复核日期']
data = [[a['no'],a['plat'],a['name'],a['dept'],a['role'],a['perm'],a['status'],a['leave'] or '—',a['review']] for a in it01]
style_sheet(ws, hdr, data, [11,9,16,14,10,9,12,11,14],
 '棉朵BloomBaby · 附件03-表6 IT-01 账号权限复核测试总体（快照2026-01-31）',
 notes=['口径：①快照时点2026-01-31；②新控制规则=账号权限季度复核+离职当日回收；在职账号最近复核日期须≥2025-10-01，已离职账号须状态=已回收；③"已离职待回收"=已离职但权限未回收。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_整改后交易测试总体.xlsx'))

# 附件04 缺陷-控制验收对照
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '对照表'
hdr = ['控制点编号','对应缺陷','整改措施','整改生效日期','验收结论（验收复核）','纳入有效性测试']
data = [
 ['PM-01','IC-2025-001','付款≥US$10,000双人复核','2025-11-20','验收通过','是'],
 ['PM-03','IC-2025-003','三单匹配校验不匹配拦截','2026-01-10','验收通过','是'],
 ['OR-03','IC-2025-005','结算对账自动化差异预警','2025-12-26','验收通过','是'],
 ['OR-06','IC-2025-007','退款≥US$500须主管审批','2025-11-18','验收通过','是'],
 ['OP-01','IC-2025-010','折扣审批权限分级矩阵','2026-01-15','验收通过','是'],
 ['IT-01','IC-2025-013','账号季度复核+离职回收','2026-01-25','验收通过','是'],
 ['PM-02','IC-2025-002','资质台账月度复核','2025-12-08','限期补正','否（未验收通过）'],
 ['OR-02','IC-2025-006','退款率异常自动冻结','2025-12-20','退回整改','否（未验收通过）'],
 ['OR-04','IC-2025-008','SLA超时自动升级','2026-02-02','限期补正','否（未验收通过）'],
 ['OR-05','IC-2025-009','月度全仓盘点制度','2026-02-20','退回整改','否（未验收通过）'],
]
style_sheet(ws, hdr, data, [10,13,32,12,18,18],
 '棉朵BloomBaby · 附件04 缺陷-控制验收对照表（2026-02-05）',
 notes=['口径说明：①"验收结论"引自整改验收复核（基准日2026-02-25口径，验收通过6项）；②仅验收通过项纳入有效性测试（ET-01）；③限期补正/退回整改项暂不测试，待验收通过后纳入。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_缺陷-控制验收对照表.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '测试结果总表'
hdr = ['控制点编号','控制点名称','对应缺陷','测试总体范围','测试数','偏差数','偏差率%','测试结论']
data = [[r['ctrl'],r['name'],dict((e[0],e[1]) for e in EFFECT)[r['ctrl']],r['scope'],
         r['n'],r['dn'],r['rate'],r['concl']] for r in results]
style_sheet(ws, hdr, data, [10,18,13,26,8,8,9,14],
 '棉朵BloomBaby · 整改后控制有效性测试报告·测试结果总表（测试窗2026-01-01~01-31）',
 notes=['口径：①测试数=测试窗内符合总体范围的全部记录（ET-02全查）；②偏差率=偏差数÷测试数×100%（ET-04）；③结论分级：=0%有效、0-5%基本有效、>5%失效。'], freeze=4)

ws = wb.create_sheet('偏差明细')
hdr = ['控制点编号','单据编号','日期/时点','关键属性','偏差原因','偏差判定规则']
data = []
for r in results:
    for rec in r['devs']:
        if r['ctrl']=='PM-01':
            data.append(['PM-01',rec['no'],rec['date'],f"金额USD {rec['amt']:,} / 申请人{rec['app']} / 复核人{rec['rev']} / 复核记录{rec['rec']}",
                         '复核人=申请人' if rec['rev']==rec['app'] else '复核记录缺失','复核人≠申请人且复核记录=有'])
        elif r['ctrl']=='PM-03':
            data.append(['PM-03',rec['no'],rec['date'],f"金额USD {rec['amt']:,} / 匹配{rec['match']} / 拦截{rec['intercept']}",
                         '三单不匹配且未拦截','匹配=匹配或已拦截'])
        elif r['ctrl']=='OR-03':
            data.append(['OR-03',rec['no'],rec['week'],f"差异率{rec['rate']}% / 预警{rec['warn']}",
                         '差异率>0.5%且未预警','差异率≤0.5%或预警=是'])
        elif r['ctrl']=='OR-06':
            data.append(['OR-06',rec['no'],rec['date'],f"金额USD {rec['amt']:,} / 审批级别{rec['appr_level']}",
                         '审批人级别<主管','审批人级别≥主管'])
        elif r['ctrl']=='OP-01':
            req = '≥专员' if rec['disc']<10 else ('≥主管' if rec['disc']<30 else '总监')
            data.append(['OP-01',rec['no'],rec['date'],f"折扣率{rec['disc']}% / 审批级别{rec['lvl']}",
                         f'审批级别低于要求（{req}）',f'折扣{rec["disc"]}%须{req}'])
        elif r['ctrl']=='IT-01':
            reason = '在职账号最近复核日期<2025-10-01' if rec['status']=='在职' else '已离职账号未回收'
            data.append(['IT-01',rec['no'],'2026-01-31',f"状态{rec['status']} / 最近复核{rec['review']}",
                         reason,'在职复核≥2025-10-01且离职已回收'])
style_sheet(ws, hdr, data, [10,14,11,52,30,26],
 '棉朵BloomBaby · 整改后控制有效性测试报告·偏差明细',
 notes=['口径：①偏差明细=ET-03判定为偏差的全部记录；②OP-01偏差5条为控制仍失效主因；③其余偏差为个别执行偏差。'], freeze=4)

ws = wb.create_sheet('结论分级汇总')
hdr = ['测试结论','控制点数','控制点编号','偏差率范围','后续要求']
groups = {'控制有效':[], '基本有效（关注）':[], '控制仍失效':[]}
for r in results: groups[r['concl']].append(r)
data = [
 ['控制有效', len(groups['控制有效']), '、'.join(r['ctrl'] for r in groups['控制有效']), '0%', '维持运行，纳入常规监控'],
 ['基本有效（关注）', len(groups['基本有效（关注）']), '、'.join(r['ctrl'] for r in groups['基本有效（关注）']), '0%~5%', '列关注事项，下一测试窗复核'],
 ['控制仍失效', len(groups['控制仍失效']), '、'.join(r['ctrl'] for r in groups['控制仍失效']), '>5%', '退回整改，重新整改后再次有效性测试（ET-07）'],
]
style_sheet(ws, hdr, data, [16,10,40,10,44],
 '棉朵BloomBaby · 整改后控制有效性测试报告·结论分级汇总',
 notes=['口径：分级阈值按ET-04（=0%有效/0-5%基本有效/>5%失效）。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 '1. 测试窗2026-01-01~2026-01-31；测试范围=验收通过的6项整改对应控制点（ET-01/附件04）。',
 '2. 测试样本=测试窗内符合总体范围的全部记录，全查不抽样（ET-02）。',
 f"3. 测试结果：有效{len(groups['控制有效'])}项（PM-03/OR-03）、基本有效{len(groups['基本有效（关注）'])}项（PM-01/OR-06/IT-01）、失效{len(groups['控制仍失效'])}项（OP-01）。",
 '4. OP-01折扣审批分级控制仍失效：测试48条偏差5条（偏差率10.4%>5%）——3条折扣≥30%由主管审批（须总监）、2条折扣10-30%由专员审批（须≥主管），退回整改（ET-07）。',
 '5. 偏差率=偏差数÷测试数×100%保留1位小数；分母=测试数（ET-04/05）。',
 '6. IT-01为快照类总体（2026-01-31时点），在职账号复核日期须≥2025-10-01、离职账号须已回收。',
 '7. 金额USD管理口径；级别序：未审批<专员<主管<总监。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '整改后控制有效性测试报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    test_win='2026-01-01~2026-01-31',
    results=[{k: v for k, v in r.items() if k != 'devs'} | {'dev_nos': [x.get('no') for x in r['devs']]} for r in results],
    dev_details={r['ctrl']: [{k: v for k, v in rec.items()} for rec in r['devs']] for r in results},
    concl_groups={k: [r['ctrl'] for r in v] for k, v in groups.items()},
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('derived.json written')
