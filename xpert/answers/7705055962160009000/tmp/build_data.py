#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055962160009000 · 资本项目与投资者沟通工作流/提交资本事项审批
场景：棉朵BloomBaby 财务法务部，2025-11-05 双11期间，FY2026资本预算审批季，
董事会2025-11-28召开，须输出《FY2026资本事项审批提交包》：对10份资本支出
申请做材料完整性预检、审批层级路由、回报门槛判定、科目预算占用测算与重复
项目识别。基准日2025-11-05。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave52_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2

ASOF = '2025-11-05'
BOARD_DATE = '2025-11-28'
WACC = 0.12

# ============ 附件01 资本支出申请台账 ============
# (编号,项目名称,发起部门,申请金额USD,预算科目,申请日期,申请人,付款计划首期比例%,已附材料,备注)
REQUESTS = [
 ('CAP-2026-001','泰国海外仓租赁改造与首批备货','海外运营中心',1850000,'B-01', '2025-10-28','陈默',35,'M1/M2/M3/M4/M5/M6/M7/M8','NPV+42.0万美元 IRR18.2% 回收3.8年'),
 ('CAP-2026-002','越南胡志明子公司设立与首年运营','海外运营中心',620000,'B-04', '2025-10-30','陈默',40,'M1/M2/M3/M4/M5','含公司注册/办公室/首批雇员'),
 ('CAP-2026-003','TikTok Shop US直播内容基地装修','品牌营销中心',180000,'B-05', '2025-11-02','林悦',30,'M1/M2/M3','杭州仓旁600㎡直播棚改造'),
 ('CAP-2026-004','杭州仓自动化分拣线二期','供应链中心',2200000,'B-03', '2025-10-25','赵鹏',30,'M1/M2/M3/M4/M5/M6/M7/M8','NPV+18.0万美元 IRR9.5% 回收5.6年'),
 ('CAP-2026-005','ERP升级SAP S/4HANA','财务法务部',950000,'B-02', '2025-10-20','周婷',55,'M1/M2/M3/M4/M5','首期付款比例55%超50%需CFO批注'),
 ('CAP-2026-006','北美FBA头程与海外仓扩容','海外运营中心',480000,'B-01', '2025-11-01','陈默',45,'M1/M2/M3/M4','缺M5实施里程碑计划'),
 ('CAP-2026-007','辅食机FM-02产线技改','商品中心',350000,'B-03', '2025-10-29','吴桐',40,'M1/M2/M3/M4/M5','杭州工厂产线节拍提升'),
 ('CAP-2026-008','东南亚产品本地化认证（泰国FDA/越南注册）','供应链中心',260000,'B-04', '2025-10-31','赵鹏',50,'M1/M2/M3/M4/M5','纸尿裤/辅食机认证费'),
 ('CAP-2026-009','品牌视觉升级与年会物料','品牌营销中心',95000,'B-05', '2025-11-03','林悦',25,'M1/M2','缺M3供应商报价'),
 ('CAP-2026-010','越南胡志明仓二期扩建','海外运营中心',540000,'B-01', '2025-10-27','陈默',40,'M1/M2/M3/M4/M5','与在建项目CAP-2025-008实质重复'),
]

# ============ 附件02 FY2026资本预算与授权规则 ============
# (科目编码,科目名称,预算金额USD,说明)
BUDGET = [
 ('B-01','海外仓与物流设施',3000000,'泰国仓/北美FBA/墨西哥仓扩容与租赁改造'),
 ('B-02','IT系统与数字化',1100000,'ERP升级/数据中台/渠道系统对接'),
 ('B-03','产线与自动化设备',2500000,'杭州工厂产线技改/自动化设备'),
 ('B-04','东南亚市场拓展',800000,'子公司设立/本地化认证/市场进入费用'),
 ('B-05','品牌与市场资产',300000,'直播基地/品牌物料/门店形象'),
]
BUDGET_TOTAL = sum(b[2] for b in BUDGET)  # 7,700,000

# ============ 附件03 项目回报测算表 ============
# (编号,NPV@12% USD,IRR%,回收期年,测算基准,备注)
MEASURES = [
 ('CAP-2026-001',420000,18.2,3.8,'5年预测期','收入按泰国站Y1-Y5爬坡测算'),
 ('CAP-2026-002',95000,21.0,2.9,'3年预测期','子公司运营盈亏平衡测算'),
 ('CAP-2026-003',None,None,None,'—','<20万美元未单独测算'),
 ('CAP-2026-004',180000,9.5,5.6,'5年预测期','分拣效率提升假设偏保守'),
 ('CAP-2026-005',210000,14.5,3.2,'5年预测期','含SAP实施与并行期成本'),
 ('CAP-2026-006',None,None,None,'—','<20万美元未单独测算'),
 ('CAP-2026-007',88000,16.8,2.7,'3年预测期','产能利用率假设75%'),
 ('CAP-2026-008',None,None,None,'—','认证费用类项目不测算回报'),
 ('CAP-2026-009',None,None,None,'—','<20万美元未单独测算'),
 ('CAP-2026-010',None,None,None,'—','重复项目不单独测算'),
]

# ============ 附件04 审批材料清单与流程规则 ============
MATERIALS = {
 'M1':'可研摘要','M2':'预算测算表','M3':'供应商报价','M4':'风险评估',
 'M5':'实施里程碑计划','M6':'NPV/IRR测算','M7':'≥3家供应商比价','M8':'董事会申报模板',
}
RULES = [
 ['CA-01','审批权限分级','申请金额≤$200,000→部门负责人+财务总监会签；>$200,000且≤$1,000,000→CFO审批（须部门负责人+财务BP会签）；>$1,000,000→董事会审批（须CFO预审+完整可研）','按申请金额USD判定层级'],
 ['CA-02','必备材料','全部申请须附M1可研摘要/M2预算测算表/M3供应商报价；>$200,000追加M4风险评估/M5实施里程碑计划；>$1,000,000追加M6 NPV/IRR测算/M7≥3家比价/M8董事会申报模板','材料清单见附件01"已附材料"列'],
 ['CA-03','回报门槛','>$1,000,000项目须NPV>0且IRR≥WACC 12%；不满足→退回补充论证，不进入本次申报','测算见附件03；WACC=12%'],
 ['CA-04','预算占用口径','仅"材料齐全且通过预检进入审批流"的申请计入科目占用；退回补件/驳回/退回论证不占预算','占用=Σ进入审批流申请金额'],
 ['CA-05','科目预算约束','FY2026资本预算为新增额度合计$7,700,000分五科目；单科目占用>100%→须CFO特别说明并启动预算调整；占用率>80%→CFO审批时附占用说明','科目预算见附件02'],
 ['CA-06','重复项目识别','与在建/已批未结项目实质重复（同一场地同一用途或一期未投产即申报二期）→驳回','在建项目见附件05'],
 ['CA-07','付款计划','首期付款比例>50%的申请，CFO审批时须批注；董事会申报项首期比例≤40%','付款计划见附件01'],
 ['CA-08','申报时限','2025-11-28董事会前提交完整申报包；材料缺失退回补件后顺延至下次审批会','基准日2025-11-05'],
]

# ============ 附件05 在建与历史资本项目 ============
# (项目编号,项目名称,预算科目,金额USD,状态,开工/竣工,备注)
ONGOING = [
 ('CAP-2025-007','欧洲FBA仓扩容二期','B-01',1200000,'在建','2025-09开工/2026-06竣工','占用FY2025预算，不计入FY2026新增额度'),
 ('CAP-2025-008','越南胡志明海外仓一期（租赁+装修）','B-01',780000,'在建','2025-10开工/2026-03竣工','一期尚未投产，不得申报二期'),
 ('CAP-2024-011','TikTok Shop US店铺形象装修','B-05',120000,'已结项','2024-06~2024-12','历史项目，仅作参照'),
 ('CAP-2025-011','辅食机产线自动化升级一期','B-03',900000,'已结项','2025-03~2025-08','历史项目，仅作参照'),
]

# ============ 规则计算 ============
MAT_REQ = {
    'all': ['M1','M2','M3'],
    'gt200k': ['M4','M5'],
    'gt1m': ['M6','M7','M8'],
}
BUDGET_MAP = {b[0]: b[2] for b in BUDGET}

def required_materials(amount):
    req = list(MAT_REQ['all'])
    if amount > 200000: req += MAT_REQ['gt200k']
    if amount > 1000000: req += MAT_REQ['gt1m']
    return req

def attached_set(s):
    return set(x for x in s.split('/') if x)

def missing_materials(r):
    return [m for m in required_materials(r[3]) if m not in attached_set(r[8])]

MEAS_MAP = {m[0]: m for m in MEASURES}

def evaluate(r):
    """返回 dict: completeness, precheck, roi, dup, tier, route, note"""
    cid, name, dept, amt, cat, adate, owner, first_pay, mats, note = r
    miss = missing_materials(r)
    meas = MEAS_MAP[cid]
    res = dict(id=cid, name=name, dept=dept, amt=amt, cat=cat, adate=adate,
               owner=owner, first_pay=first_pay, mats=mats, note=note,
               req='、'.join(required_materials(amt)), miss=miss,
               npv=meas[1], irr=meas[2], payback=meas[3])
    # CA-06 重复识别（人工规则化：CAP-010 与 CAP-2025-008 同场地同用途二期）
    if cid == 'CAP-2026-010':
        res.update(dup=True, route='驳回', conclusion='驳回',
                   reason='与在建项目CAP-2025-008（越南仓一期未投产）实质重复，按CA-06驳回')
        return res
    # 材料完整性
    if miss:
        res.update(dup=False, route='退回补件', conclusion='退回补件',
                   reason=f'缺{"、".join(miss)}（{"、".join(MATERIALS[m] for m in miss)}），按CA-02补件后重报')
        return res
    # CA-03 ROI门槛（仅>1M强制）
    if amt > 1000000:
        if not (meas[1] is not None and meas[1] > 0 and meas[2] is not None and meas[2] >= WACC*100):
            res.update(dup=False, route='退回论证', conclusion='退回论证',
                       reason=f'IRR={meas[2]}%<WACC 12%（NPV={meas[1]:,}），按CA-03退回补充论证，不进入本次申报')
            return res
    # 路由层级
    if amt > 1000000:
        route, concl = '董事会', '提交董事会'
    elif amt > 200000:
        route, concl = 'CFO', '提交CFO'
    else:
        route, concl = '会签', '会签'
    res.update(dup=False, route=route, conclusion=concl, reason='')
    return res

rows = [evaluate(r) for r in REQUESTS]
SUBMITTED = [r for r in rows if r['conclusion'] in ('提交董事会','提交CFO','会签')]
SUB_AMT = sum(r['amt'] for r in SUBMITTED)
OCC = {}
for cat in BUDGET_MAP:
    occ = sum(r['amt'] for r in SUBMITTED if r['cat']==cat)
    OCC[cat] = dict(budget=BUDGET_MAP[cat], occ=occ, rate=r2(occ/BUDGET_MAP[cat]*100))
ROUTE_CNT = {'董事会':0,'CFO':0,'会签':0,'退回补件':0,'退回论证':0,'驳回':0}
for r in rows: ROUTE_CNT[r['route']] += 1
CFO_AMT = sum(r['amt'] for r in SUBMITTED if r['route']=='CFO')
BOARD_AMT = sum(r['amt'] for r in SUBMITTED if r['route']=='董事会')
SIGN_AMT = sum(r['amt'] for r in SUBMITTED if r['route']=='会签')

# ============ 附件落盘 ============
# 附件01
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资本支出申请台账'
hdr = ['申请编号','项目名称','发起部门','申请金额USD','预算科目','申请日期','申请人','付款计划首期比例%','已附材料','备注']
data = [list(r) for r in REQUESTS]
style_sheet(ws, hdr, data, [14,26,14,14,10,12,10,16,26,36],
 '棉朵BloomBaby · 附件01 FY2026资本支出申请台账（基准日2025-11-05）',
 notes=['口径说明：①申请金额均为USD；②预算科目对应附件02五科目；③已附材料为材料编码（M1~M8），清单见附件04；④付款计划首期比例=首期付款/申请总额；⑤本表不含审批结论，结论由申报方按附件04规则判定。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_FY2026资本支出申请台账.xlsx'))

# 附件02
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资本预算'
hdr = ['科目编码','科目名称','FY2026预算金额USD','科目说明','占用率判定口径']
data = [[b[0],b[1],b[2],b[3],'占用=进入审批流申请金额合计/预算（CA-04/05）'] for b in BUDGET]
data.append(['合计','—',BUDGET_TOTAL,'五科目合计','—'])
style_sheet(ws, hdr, data, [10,20,18,44,40],
 '棉朵BloomBaby · 附件02 FY2026资本预算与授权规则（新增额度口径）',
 notes=['口径说明：①FY2026资本预算为新增额度，合计$7,700,000；在建项目占用FY2025预算不计入（见附件05）；②占用率>80%须附占用说明、>100%须CFO特别说明并启动预算调整（CA-05）；③授权分级见附件04 CA-01。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_FY2026资本预算.xlsx'))

# 附件03
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '回报测算'
hdr = ['申请编号','NPV@12%（USD）','IRR（%）','回收期（年）','测算基准','备注']
data = [list(m) for m in MEASURES]
style_sheet(ws, hdr, data, [14,16,10,12,14,40],
 '棉朵BloomBaby · 附件03 项目回报测算表（折现率=WACC 12%）',
 notes=['口径说明：①NPV/IRR按项目5年（或3年）预测期测算，折现率=WACC 12%；②>$1M项目必须提供M6测算（CA-02/03）；③认证费用类与重复项目不单独测算回报；④IRR门槛=12%。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_项目回报测算表.xlsx'))

# 附件04
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批规则'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,16,95,40],
 '棉朵BloomBaby · 附件04 资本事项审批材料清单与流程规则 CA-01~08',
 notes=['说明：①材料编码M1~M8：M1可研摘要/M2预算测算表/M3供应商报价/M4风险评估/M5实施里程碑计划/M6 NPV/IRR测算/M7≥3家比价/M8董事会申报模板；②审批层级按申请金额USD判定；③申报截止2025-11-28董事会。'])
wb.save(os.path.join(ATT, '附件04_审批材料清单与流程规则.xlsx'))

# 附件05
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在建与历史项目'
hdr = ['项目编号','项目名称','预算科目','金额USD','状态','起止时间','备注']
data = [list(o) for o in ONGOING]
style_sheet(ws, hdr, data, [14,34,10,14,10,24,44],
 '棉朵BloomBaby · 附件05 在建与历史资本项目台账（截至2025-11-05）',
 notes=['口径说明：①在建项目占用FY2025预算，不计入FY2026新增额度；②已结项项目仅作历史参照；③实质重复判定按CA-06。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_在建与历史资本项目台账.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批路由总表'
hdr = ['申请编号','项目名称','发起部门','申请金额USD','预算科目','材料完整性','预检结果','审批层级','路由结论','判定依据']
data = []
for r in rows:
    completeness = '齐全' if not r['miss'] else '缺' + '/'.join(r['miss'])
    precheck = '通过' if not r['miss'] else '不通过'
    data.append([r['id'],r['name'],r['dept'],r['amt'],r['cat'],completeness,precheck,
                 r['route'] if r['conclusion'].startswith('提交') else '—',
                 r['conclusion'], r['reason'] if r['reason'] else ('材料齐全' if r['amt']<=1000000 else f"NPV={r['npv']:,}>0且IRR={r['irr']}%≥12%")])
style_sheet(ws, hdr, data, [14,26,14,14,10,14,10,10,12,52],
 '棉朵BloomBaby · FY2026资本事项审批路由总表（基准日2025-11-05，申报截止2025-11-28）',
 notes=['口径：①材料完整性按CA-02必备清单核对；②路由结论∈{提交董事会/提交CFO/会签/退回补件/退回论证/驳回}；③占用科目仅统计进入审批流申请（CA-04）。'], freeze=4)

ws = wb.create_sheet('材料完整性核查')
hdr = ['申请编号','项目名称','金额USD','审批层级要求材料','已附材料','缺失材料','缺失材料名称','核查结论']
data = []
for r in rows:
    lvl = '董事会级(>1M)' if r['amt']>1000000 else ('CFO级(20万~100万)' if r['amt']>200000 else '会签级(≤20万)')
    data.append([r['id'],r['name'],r['amt'],r['req'],r['mats'],
                 '/'.join(r['miss']) if r['miss'] else '无',
                 '、'.join(MATERIALS[m] for m in r['miss']) if r['miss'] else '—',
                 '齐全' if not r['miss'] else '缺件'])
style_sheet(ws, hdr, data, [14,26,14,30,26,14,30,10],
 '棉朵BloomBaby · 审批材料完整性核查表', notes=['必备材料按CA-02分级；已附材料编码见附件04。'], freeze=4)

ws = wb.create_sheet('预算占用测算')
hdr = ['科目编码','科目名称','FY2026预算USD','进入审批流金额USD','占用率%','判定','涉及申请']
data = []
for b in BUDGET:
    cat = b[0]; occ = OCC[cat]
    involved = '/'.join(r['id'] for r in SUBMITTED if r['cat']==cat)
    if occ['rate'] > 100: verdict = '超支，须CFO特别说明并启动预算调整（CA-05）'
    elif occ['rate'] > 80: verdict = '占用率>80%，CFO审批须附占用说明（CA-05）'
    else: verdict = '正常'
    data.append([cat,b[1],occ['budget'],occ['occ'],occ['rate'],verdict,involved])
data.append(['合计','—',BUDGET_TOTAL,SUB_AMT,r2(SUB_AMT/BUDGET_TOTAL*100),'占用率=进入审批流合计/预算总额','—'])
style_sheet(ws, hdr, data, [10,20,16,20,10,52,40],
 '棉朵BloomBaby · FY2026科目预算占用测算（CA-04/05口径）',
 notes=['占用=进入审批流申请金额合计（退回补件/退回论证/驳回不计入）；占用率%分母=科目预算额。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 '1. 基准日2025-11-05；申报截止2025-11-28董事会（CA-08）。',
 f'2. 申请池10份合计${sum(r[3] for r in REQUESTS):,}；进入审批流6份合计${SUB_AMT:,}，占FY2026预算${BUDGET_TOTAL:,}的{r2(SUB_AMT/BUDGET_TOTAL*100)}%。',
 f'3. 路由结果：董事会1份（{BOARD_AMT:,}）、CFO 4份（{CFO_AMT:,}）、会签1份（{SIGN_AMT:,}）；退回补件2份（CAP-2026-006缺M5、CAP-2026-009缺M3）；退回论证1份（CAP-2026-004，IRR9.5%<12%）；驳回1份（CAP-2026-010与在建CAP-2025-008重复）。',
 '4. 科目占用：B-04东南亚拓展880,000/800,000=110.0%超支80,000，须CFO特别说明并启动预算调整；B-02 IT占用86.4%>80%须附占用说明；其余科目≤61.7%正常。',
 '5. CAP-2026-005首期付款比例55%>50%，按CA-07 CFO审批时须批注。',
 '6. 金额均为USD；IRR门槛=WACC 12%（CA-03）；在建项目占用FY2025预算不计入本次占用。',
]
for i,n in enumerate(notes,1):
    ws.cell(i,1,n).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, 'FY2026资本事项审批提交包.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, board_date=BOARD_DATE, wacc=WACC,
    n_requests=len(REQUESTS), n_submitted=len(SUBMITTED),
    pool_amt=sum(r[3] for r in REQUESTS), sub_amt=SUB_AMT,
    budget_total=BUDGET_TOTAL, occ_rate=r2(SUB_AMT/BUDGET_TOTAL*100),
    route_cnt=ROUTE_CNT, cfo_amt=CFO_AMT, board_amt=BOARD_AMT, sign_amt=SIGN_AMT,
    budget_occ={k:{'budget':v['budget'],'occ':v['occ'],'rate':v['rate']} for k,v in OCC.items()},
    requests=[dict(id=r['id'],name=r['name'],dept=r['dept'],amt=r['amt'],cat=r['cat'],
                   adate=r['adate'],owner=r['owner'],first_pay=r['first_pay'],mats=r['mats'],
                   note=r['note'],req=r['req'],miss=r['miss'],npv=r['npv'],irr=r['irr'],
                   payback=r['payback'],route=r['route'],conclusion=r['conclusion'],reason=r['reason']) for r in rows]),
    open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

print('requests=',len(REQUESTS),'submitted=',len(SUBMITTED),'pool=',sum(r[3] for r in REQUESTS),'sub=',SUB_AMT)
print('routes=',ROUTE_CNT,'occ_rate=',r2(SUB_AMT/BUDGET_TOTAL*100))
for k,v in OCC.items(): print(k,v)
for r in rows: print(r['id'],r['amt'],r['cat'],r['route'],r['conclusion'],r['miss'])
