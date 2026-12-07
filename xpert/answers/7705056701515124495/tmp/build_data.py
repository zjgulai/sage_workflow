#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056701515124495 · 平台招商工作流/提交商家入驻审批（B4）
场景：朵芽母婴跨境平台 Dooya，2025-11-01（双11启动日）。
承接目标招商商家名单（14家入选），对每家核验入驻材料完整度，按审批权限矩阵
确定审批层级（L0自动/L1经理/L2总监/退回补件），输出《商家入驻审批提交表》。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave64_common.py（approval_route/mat_completeness，确定性生成）。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave64_common as W
from wave36_common import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

GAP = W.gap_analysis()
SCR = W.screen_applicants(GAP)
SEL, BY_CAT = W.allocate_targets(SCR)
SIGN_AIDS = sorted(SEL.keys())   # 14家入选目标商家
ROUTES = {aid: W.approval_route(SCR, aid) for aid in SIGN_AIDS}

# ============ 附件01 入驻审批规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批规则'
hdr = ['规则编号', '规则项', '判定口径', '结果/时效']
rules = [
 ('AP-01', '材料完整度口径', '完整度=已提交材料数÷应交材料数；应交材料=A/B/C/D/E/G必交，F品牌授权材料仅旗舰/授权品牌必交（白牌免交）；提交状态三档：已提交/待补/缺失', '0~100%'),
 ('AP-02', '退回补件', '任一关键材料（A营业执照/B法人身份证明/C银行账户证明/D保证金缴纳凭证/G类目资质证明）状态=缺失 → 退回补件，不进入审批流；待补不等于缺失', '退回补件'),
 ('AP-03', 'L0自动审批', '同时满足：资质完整度≥90% 且 计划月GMV<50,000USD 且 保证金要求<2,000USD 且 类目风险等级∈{低,中} 且 其他平台处罚=0 且 关联商家数=0 且 材料完整度=100% 且 保证金无缺口 → 系统直批', '即时生效'),
 ('AP-04', 'L1经理审批', '未触发退回补件、未满足L0自动、未触发L2任一条件 → 招商经理初审；时效=受理后1个工作日', '1个工作日'),
 ('AP-05', 'L2总监审批', '触发任一：高风险类目（C02喂养营养/C07出行孕产/C08健康监测）或 计划月GMV≥100,000USD 或 保证金缺口>0 或 其他平台处罚≥1或关联商家数≥1 或 材料完整度<100% → 招商总监审批；时效=受理后2个工作日', '2个工作日'),
 ('AP-06', '审批层级互斥', '每家商家仅归入一个审批层级：退回补件>L0自动>L2总监>L1经理；L2条件为或关系，任一触发即升级', '—'),
 ('AP-07', '高风险类目清单', 'C02喂养营养（食品）、C07出行孕产（大件出行）、C08健康监测（二类医疗器械）为高风险类目，触发L2', '3个类目'),
 ('AP-08', '保证金缺口判定', '保证金缺口=计划月GMV×类目保证金率−可缴保证金上限；>0即触发L2，须提交缴存计划', 'USD'),
 ('AP-09', '审批材料包', '提交审批须附：申请表、材料清单完整性核验单、评分结果页、类目配额分配页；退回补件商家只出具补件通知书', '—'),
 ('AP-10', '审批时效与升级', 'L0即时生效；L1/L2按AP-04/05时效；超时未审自动升级一级；审批通过后进入签约材料核验环节', '—'),
]
style_sheet(ws, hdr, rules, [10, 18, 84, 16],
            '朵芽Dooya · 附件01 入驻审批规则（AP-01~AP-10，唯一判定依据）',
            notes=['口径说明：①资质完整度沿用筛选环节口径（申请池字段，见附件02"商家与材料概况"）；②计划月GMV/保证金能力沿用申请池字段；③类目风险等级见附件03/04；④材料提交状态由招商系统材料台账给出（附件02）；⑤审批层级决定审批人角色，权限矩阵见附件03。'])
wb.save(os.path.join(ATT, '附件01_入驻审批规则.xlsx'))

# ============ 附件02 目标商家申请与材料台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '商家与材料概况'
hdr = ['申请编号', '商家名称', '申请类目', '主体类型', '品牌类型', '筛选得分', '筛选层级',
       '资质完整度(%)', '计划月GMV(USD)', '保证金要求(USD)', '保证金缺口(USD)', '其他平台处罚次数',
       '本平台关联处罚次数', '关联商家数', '类目内排序']
rows = []
for aid in SIGN_AIDS:
    s = SCR[aid]; a = W.AID[aid]
    rows.append([aid, s['name'], s['cat'], s['shop'], s['brand'], s['score'], s['tier'], s['qual'],
                 s['plan_gmv'], s['dep_req'], s['dep_gap'], a[7], a[8], a[9], SEL[aid]['rank']])
style_sheet(ws, hdr, rows, [10, 13, 9, 9, 9, 9, 9, 13, 13, 13, 13, 14, 11, 11],
            '朵芽Dooya · 附件02 目标商家申请与材料台账（14家入选目标商家）',
            notes=['口径说明：①本表为上期《2025Q4目标招商商家名单》入选商家（14家），含筛选得分/层级/资质完整度与类目内排序；②保证金要求=计划月GMV×类目保证金率（费率见附件04）；③保证金缺口=要求−可缴上限，>0须提交缴存计划；④其他平台处罚/本平台关联处罚/关联商家数为主体风险字段，AP-05主体风险触发项以此为准；⑤材料提交状态见本工作簿"材料提交状态"表；⑥筛选得分/层级为上期结论，本期不再变更。'])
ws2 = wb.create_sheet('材料提交状态')
hdr2 = ['申请编号', '商家名称', 'A营业执照', 'B法人身份证明', 'C银行账户证明', 'D保证金缴纳凭证',
        'E实控人反关联承诺书', 'F品牌授权材料', 'G类目资质证明', '应交数', '已提交数', '完整度']
rows2 = []
for aid in SIGN_AIDS:
    s = SCR[aid]; a = W.AID[aid]
    req = W.required_docs(a)
    sub_n, req_n, pct, miss, pend = W.mat_completeness(aid)
    cells = []
    for doc in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
        if doc not in req:
            cells.append('—（免交）')
        else:
            cells.append(W.mat_status(aid, doc))
    rows2.append([aid, s['name']] + cells + [req_n, sub_n, f"{pct*100:.0f}%"])
style_sheet(ws2, hdr2, rows2, [10, 13, 11, 12, 12, 13, 14, 12, 12, 8, 9, 8],
            '朵芽Dooya · 入驻材料提交状态（基准日2025-11-01）',
            notes=['口径说明：①提交状态三档：已提交/待补/缺失；②"—（免交）"=该商家品牌类型为白牌，F品牌授权材料不在应交清单；③应交数=A~E+G必交6项+（旗舰/授权品牌）F共7项；④完整度=已提交数÷应交数；⑤待补=已上传但待招商材料专员核验确认，缺失=未提交；⑥关键材料缺失判定见附件01 AP-02。'])
wb.save(os.path.join(ATT, '附件02_目标商家申请与材料台账.xlsx'))

# ============ 附件03 审批权限矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批权限矩阵'
hdr = ['审批层级', '审批角色', '审批权限范围', '金额/规模限额', '时效', '适用情形']
rows = [
 ('L0自动审批', '系统（规则引擎）', '满足AP-03全部条件的商家直批，无需人工', '计划月GMV<50,000USD且保证金<2,000USD', '即时生效', '低风险常规商家'),
 ('L1经理审批', '招商经理', '常规商家初审：材料完整性、评分复核、类目配额确认', '计划月GMV<100,000USD且非高风险类目', '受理后1个工作日', '未触发L0/L2条件的商家'),
 ('L2总监审批', '招商总监', '高风险/大额/风险标记商家终审：含费率与保证金特殊条款审批权', '无上限（含高风险类目/GMV≥10万/保证金缺口/风险标记/材料不完整）', '受理后2个工作日', '触发AP-05任一条件'),
 ('退回补件', '招商材料专员', '不进入审批流，仅发补件通知书，补件后重新提交', '—', '即时通知', '关键材料缺失（AP-02）'),
]
style_sheet(ws, hdr, rows, [12, 16, 50, 40, 14, 40],
            '朵芽Dooya · 附件03 审批权限矩阵（2025Q4招商季）',
            notes=['口径说明：①审批层级与触发条件以附件01 AP-01~AP-10为准，本表仅定义角色权限；②L2总监审批含保证金缴存计划、费率偏离等特殊条款审批权；③审批材料包构成见AP-09；④审批通过后统一进入签约材料核验环节。'])
wb.save(os.path.join(ATT, '附件03_审批权限矩阵.xlsx'))

# ============ 附件04 入驻材料清单与口径 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '材料清单'
hdr = ['材料编号', '材料名称', '适用范围', '是否关键材料', '核验要点（本环节）']
docs = [
 ('A', '营业执照', '企业/个体均必交', '关键', '主体名称与申请一致、经营状态正常'),
 ('B', '法人身份证明', '企业/个体均必交', '关键', '法人与申请联系人一致、证件在有效期内'),
 ('C', '银行账户证明', '企业=对公账户/个体=经营者个人账户', '关键', '户名与申请主体一致、账户状态正常'),
 ('D', '保证金缴纳凭证', '均必交', '关键', '缴纳金额≥保证金要求、凭证号有效'),
 ('E', '实控人反关联承诺书', '均必交', '常规', '签署完整、盖章齐全'),
 ('F', '品牌授权材料', '旗舰/授权品牌必交，白牌免交', '常规', '授权链完整、商标有效'),
 ('G', '类目资质证明', '均必交', '关键', '资质范围覆盖申请类目、证书在有效期内'),
]
rows = [[d[0], d[1], d[2], d[3], d[4]] for d in docs]
style_sheet(ws, hdr, rows, [10, 18, 40, 12, 50],
            '朵芽Dooya · 附件04 入驻材料清单与口径（2025Q4招商季）',
            notes=['口径说明：①关键材料=A/B/C/D/G五项，缺失触发退回补件（AP-02）；②F品牌授权材料仅旗舰/授权品牌应交，白牌商家显示"—（免交）"；③本环节只核验"是否提交/是否齐全"，不做证件有效性深度核验（有效期/一致性/签署详见签约材料核验环节）；④类目资质要求详见附件03类目策略。'])
wb.save(os.path.join(ATT, '附件04_入驻材料清单与口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批路由总表'
hdr = ['申请编号', '商家名称', '申请类目', '筛选层级', '综合得分', '材料完整度', '保证金缺口(USD)',
       '审批层级', '触发条件', '审批角色', '审批时效', '审批意见']
ROUTE_CN = {'L0自动审批': 'L0自动审批（系统直批）', 'L1经理审批': 'L1招商经理审批',
            'L2总监审批': 'L2招商总监审批', '退回补件': '退回补件（不进入审批流）'}
OPINION = {
    'L0自动审批': '通过（自动审批，即时生效，进入签约环节）',
    'L1经理审批': '提交招商经理审批（建议通过）',
    'L2总监审批': '提交招商总监审批（建议通过，需总监终审）',
    '退回补件': '暂缓受理（退回补件，补件后重新提交）',
}
rows = []
for aid in SIGN_AIDS:
    s = SCR[aid]
    sub_n, req_n, pct, miss, pend = W.mat_completeness(aid)
    route, why = ROUTES[aid]
    approver = {'L0自动审批': '系统规则引擎', 'L1经理审批': '招商经理',
                'L2总监审批': '招商总监', '退回补件': '招商材料专员'}[route]
    sla = {'L0自动审批': '即时', 'L1经理审批': '1个工作日', 'L2总监审批': '2个工作日',
           '退回补件': '即时通知'}[route]
    rows.append([aid, s['name'], s['cat'], s['tier'], s['score'], f"{pct*100:.0f}%",
                 s['dep_gap'], ROUTE_CN[route], why, approver, sla, OPINION[route]])
style_sheet(ws, hdr, rows, [10, 13, 9, 9, 9, 10, 13, 20, 46, 14, 12, 30],
            '朵芽Dooya · 商家入驻审批提交表（14家目标商家，基准日2025-11-01）',
            notes=['口径：审批层级按附件01 AP-01~AP-10判定；材料完整度=已提交数÷应交数；保证金缺口=要求−可缴上限；触发条件为L2/退回的判定依据；审批意见为提交建议，最终以审批人结论为准。'])

ws2 = wb.create_sheet('材料完整度明细')
hdr2 = ['申请编号', '商家名称', 'A营业执照', 'B法人身份证明', 'C银行账户证明', 'D保证金缴纳凭证',
        'E实控人反关联承诺书', 'F品牌授权材料', 'G类目资质证明', '应交数', '已提交数', '完整度', '缺失关键项', '待补项']
rows2 = []
for aid in SIGN_AIDS:
    s = SCR[aid]; a = W.AID[aid]
    req = W.required_docs(a)
    sub_n, req_n, pct, miss, pend = W.mat_completeness(aid)
    cells = []
    for doc in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
        if doc not in req:
            cells.append('—（免交）')
        else:
            cells.append(W.mat_status(aid, doc))
    rows2.append([aid, s['name']] + cells + [req_n, sub_n, f"{pct*100:.0f}%",
                  '、'.join(miss) if miss else '—', '、'.join(pend) if pend else '—'])
style_sheet(ws2, hdr2, rows2, [10, 13, 11, 12, 12, 13, 14, 12, 12, 8, 9, 8, 12, 10],
            '朵芽Dooya · 入驻材料完整度明细（14家）',
            notes=['口径：提交状态=已提交/待补/缺失；缺失关键项=关键材料中状态为缺失的编号；待补项=状态为待补的编号；完整度=已提交数÷应交数。'])

ws3 = wb.create_sheet('审批意见汇总')
from collections import Counter
rc = Counter(ROUTES[aid][0] for aid in SIGN_AIDS)
ins = [
 ['审批层级分布', f"L0自动审批{rc['L0自动审批']}家、L1经理审批{rc['L1经理审批']}家、L2总监审批{rc['L2总监审批']}家、退回补件{rc['退回补件']}家（合计14家）。"],
 ['L0自动审批2家', 'M-2017晨露母婴（综合母婴，74分备选级）、M-2026童乐园早教（玩具早教，86分优先级）：均满足资质≥90+计划GMV<5万+非高风险类目+主体干净+材料齐全+保证金充足，系统直批即时生效。'],
 ['L1经理审批4家', 'M-2001穗安母婴(84分)、M-2004小满家居(80分)、M-2009康源洗护(82分)、M-2025恒优日百(80分)：常规商家，材料齐全、无L2触发项，经理初审1个工作日。'],
 ['L2总监审批7家', 'M-2014童安出行(96分，高风险类目C07)、M-2016倍优营养(83分，C02+GMV15万)、M-2018贝壳宝贝(90分，C07)、M-2021康安监测(85分，C08+主体风险)、M-2003安澜健康(79分，C08+主体风险+材料不完整)、M-2005童木工坊(80分，材料不完整)、M-2019沐沐洗护(68分，保证金缺口250USD)。触发条件各异，均需总监终审2个工作日。'],
 ['退回补件1家', 'M-2008萌芽服饰（观察级52分）：G类目资质证明缺失（关键材料），C银行账户证明待补；完整度4/6=67%，退回补件不进入审批流，补件后重新提交。'],
 ['结构性观察', '①高风险类目（C02/C07/C08）入选5家全部触发L2，与类目风险等级设计一致；②材料不完整3家（M-2003/M-2005待补、M-2008缺失）提示申请池材料质量参差，建议下期申请环节前置材料预审；③保证金缺口仅M-2019一例（缺口250USD），其余13家保证金充足；④L0自动仅2家，因计划月GMV<5万门槛较严，符合"小额低风险才直批"的风控设计。'],
 ['口径提示', '①材料完整度只核验"是否提交/是否齐全"，证件有效期/一致性/签署深度核验在签约材料核验环节；②审批意见为提交建议，最终以审批人结论为准；③退回补件商家补件后重新走完整审批流，不保留原排序优势之外的特殊通道。'],
]
style_sheet(ws3, ['类别', '内容'], ins, [18, 130],
            '朵芽Dooya · 审批意见汇总与结构性观察',
            notes=['口径说明：本表为审批提交结论汇总，所有路由判定可由附件01~04按AP规则独立复算。'])
wb.save(os.path.join(DEL, '商家入驻审批提交表.xlsx'))

# ============ derived.json ============
json.dump(dict(
    routes={aid: dict(route=ROUTES[aid][0], why=ROUTES[aid][1],
                      completeness=W.mat_completeness(aid)[2],
                      sub_n=W.mat_completeness(aid)[0], req_n=W.mat_completeness(aid)[1],
                      miss=W.mat_completeness(aid)[3], pend=W.mat_completeness(aid)[4])
            for aid in SIGN_AIDS},
    route_dist={r: sum(1 for aid in SIGN_AIDS if ROUTES[aid][0] == r)
                for r in ('L0自动审批', 'L1经理审批', 'L2总监审批', '退回补件')},
    n_selected=len(SIGN_AIDS),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('routes:', {r: sum(1 for aid in SIGN_AIDS if ROUTES[aid][0]==r) for r in ('L0自动审批','L1经理审批','L2总监审批','退回补件')})
