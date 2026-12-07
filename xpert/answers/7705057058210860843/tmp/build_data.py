#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057058210860843 · 平台招商工作流/核验商家签约材料（B4）
场景：朵芽母婴跨境平台 Dooya，2025-11-01（双11启动日）。
审批通过的13家商家进入签约环节，需核验签约材料（证照有效性/主体一致性/签署
完整性/资质范围覆盖）与合同条款（佣金率/保证金/账期）是否符合平台标准，
输出《商家签约材料核验表》。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave64_common.py（doc_verdict/contract_check/merchant_conclusion，
        MATERIALS+CONTRACTS 原始字段，确定性生成）。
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
SIGN = W.signing_merchants(SCR)          # 13家待签约商家
CONCL = {aid: W.merchant_conclusion(aid) for aid in SIGN}

# ============ 材料台账原始字段（附件03用；字段为原始提交值，不含核验结论） ============
# 每份材料给出通用字段：编号/主体/日期/金额/签署/范围；个别商家按问题注入原始值差异
REP = {  # 法定代表人/签署人（虚构但稳定）
 'M-2001': '陈立群', 'M-2003': '林雅芝', 'M-2004': '赵启铭', 'M-2005': '孙小满',
 'M-2009': '周洁',   'M-2014': '吴国栋', 'M-2016': '郑培培', 'M-2017': '冯晓萌',
 'M-2018': '褚天成', 'M-2019': '卫来',   'M-2021': '蒋文博', 'M-2025': '沈静姝',
 'M-2026': '韩雨桐',
}
CREDIT = {  # 统一社会信用代码（虚构，18位）
 'M-2001': '91330106MA2K1Q8X4B', 'M-2003': '91330108MA27T3N6R2', 'M-2004': '91330109MA2W7P1D5',
 'M-2005': '92330106MA2J8K3F7', 'M-2009': '91330106MA2L4R9T3', 'M-2014': '91330108MA2N6Y5H8',
 'M-2016': '91330106MA2Q3W7K1', 'M-2017': '91330106MA2S8D4M6', 'M-2018': '91330106MA2T5B9N2',
 'M-2019': '92330106MA2H6J4P8', 'M-2021': '91330106MA2V3C7L5', 'M-2025': '91330106MA2X9F2R4',
 'M-2026': '91330106MA2Z4G8Q6',
}
BANK = {'M-2001': '中国工商银行杭州分行', 'M-2003': '招商银行上海分行', 'M-2004': '中国建设银行杭州分行',
        'M-2005': '中国农业银行杭州西湖支行', 'M-2009': '中国银行杭州分行', 'M-2014': '招商银行深圳分行',
        'M-2016': '中国工商银行苏州分行', 'M-2017': '平安银行杭州分行', 'M-2018': '中国民生银行上海分行',
        'M-2019': '中国邮政储蓄银行杭州分行', 'M-2021': '浦发银行上海分行', 'M-2025': '交通银行杭州分行',
        'M-2026': '宁波银行杭州分行'}
ACCT4 = {'M-2001': '8862', 'M-2003': '3391', 'M-2004': '5520', 'M-2005': '7718', 'M-2009': '2046',
         'M-2014': '9157', 'M-2016': '3380', 'M-2017': '6624', 'M-2018': '4813', 'M-2019': '5309',
         'M-2021': '7741', 'M-2025': '1296', 'M-2026': '8845'}
# 证照类默认字段
ID_EXP = {  # B身份证有效期至（均≥EVID_END）
 'M-2001': '2028-05-20', 'M-2003': '2030-02-02', 'M-2004': '2027-09-14', 'M-2005': '2028-07-07',
 'M-2009': '2029-06-21', 'M-2014': '2030-10-01', 'M-2016': '2029-12-12', 'M-2017': '2028-06-06',
 'M-2018': '2027-04-22', 'M-2019': '2028-09-09', 'M-2021': '2029-03-17', 'M-2025': '2029-07-19',
 'M-2026': '2030-05-30'}
AUTH_EXP = {  # F授权有效期至
 'M-2001': '2026-01-31', 'M-2004': '2026-12-01', 'M-2014': '2028-03-15', 'M-2016': '2028-08-01',
 'M-2017': '2026-09-30', 'M-2018': '2026-08-18', 'M-2021': '2027-01-09', 'M-2025': '2026-10-25',
 'M-2026': '2027-06-15'}
# G资质默认：证书名/编号/发证机关/有效期至/资质范围（按类目资质要求）
G_QUAL = {
 'C01': ('婴幼儿纺织品A类检验报告', 'A类婴幼儿纺织品（纸尿裤/湿巾）', 'SGS通标标准技术服务有限公司', '2026-10-25'),
 'C02': ('食品经营许可证+SC生产许可证', '食品经营+婴幼儿配方食品生产', '国家市场监督管理总局', '2027-05-20'),
 'C03': ('A类婴幼儿纺织品检验报告', 'A类婴幼儿纺织品（床品/寝具）', 'Intertek天祥检测', '2026-12-01'),
 'C04': ('化妆品备案凭证+产品质检报告', '婴童洗护用品备案与质检', '国家药品监督管理局', '2026-06-30'),
 'C06': ('CCC强制性产品认证证书', '儿童玩具CCC认证（积木/益智玩具）', '中国质量认证中心', '2027-06-15'),
 'C07': ('CCC认证+GB27807检测报告', '婴儿车CCC认证+GB27807安全检测', '中国质量认证中心', '2027-08-18'),
 'C08': ('二类医疗器械经营备案凭证', '二类医疗器械经营备案（体温计/雾化器）', '省药品监督管理局', '长期'),
 'C09': ('A类婴幼儿纺织品检验报告', 'A类婴幼儿纺织品（床品/寝具）', 'Intertek天祥检测', '2026-09-30'),
}
# 经营范围默认（覆盖申请类目）
BIZ_SCOPE = {
 'C01': '母婴用品、纸尿裤、湿巾、日用百货', 'C02': '食品、婴幼儿配方食品、营养品',
 'C03': '家纺、床上用品、家居用品', 'C04': '化妆品、洗护用品、日化产品',
 'C05': '服装、服饰、鞋帽', 'C06': '玩具、文具、体育用品',
 'C07': '母婴用品、婴儿车、儿童推车、出行用品', 'C08': '医疗器械、电子产品',
 'C09': '日用百货、母婴用品、家居用品',
}
# 材料台账行构建：返回 dict of raw fields
def mat_row(aid, doc):
    """返回该商家该材料的原始字段 dict（提交状态/编号/主体/日期/金额/签署/范围）"""
    a = W.AID[aid]; s_name = a[1]; cat_code = W.NAME2CODE[a[2]]
    m = W.MATERIALS[aid].get(doc)
    status = {'Y': '已提交', 'P': '待补', 'N': '缺失'}.get(m[0], '缺失') if m else '缺失'
    sub = m[0] if m else 'N'
    row = dict(aid=aid, name=s_name, doc=doc, status=status, sub=sub)
    if doc == 'A':
        row.update(cert_no=CREDIT[aid], holder=s_name, rep=REP[aid], biz_date='2019-03-15',
                   biz_status='存续', scope=BIZ_SCOPE[cat_code], valid='长期')
        if aid == 'M-2025':
            row['scope'] = '日用百货、纸制品、文具'   # 不含母婴用品/纸尿裤 → SCOPE
    elif doc == 'B':
        row.update(cert_no=f"3101**********{ACCT4[aid][-2:]}17", holder=REP[aid], id_type='居民身份证',
                   valid=ID_EXP[aid], scope='—')
    elif doc == 'C':
        ctype = '对公银行账户' if a[4] == '企业' else '经营者个人账户'
        row.update(cert_no=f"{ACCT4[aid]}", holder=s_name if a[4] == '企业' else REP[aid],
                   ctype=ctype, bank=BANK[aid], issue_date='2025-10-20', amount='—', valid='—',
                   seal='—', scope=f'{ctype}（{BANK[aid]}）')
    elif doc == 'D':
        req = W.dep_required(a)
        paid = req
        if aid == 'M-2025': paid = 1500
        if aid == 'M-2019': paid = 800
        row.update(cert_no=f"DJ2025{aid[-4:]}{ACCT4[aid]}", payer=s_name, pay_date='2025-11-01',
                   amount=paid, state='已到账', seal='—', scope=f'缴纳金额${paid:,}（应缴${req:,}）',
                   valid='—')
    elif doc == 'E':
        row.update(cert_no='—', signer=REP[aid], sign_date='2025-10-30',
                   sign='有', seal='无' if aid == 'M-2014' else '有',
                   scope='实控人反关联承诺（承诺无未申报关联主体）', amount='—', valid='—')
        if sub == 'P':
            row.update(status='待补', sign='—', seal='—', sign_date='—')
    elif doc == 'F':
        row.update(cert_no=f"SQ{aid[-4:]}2025", auth_from='品牌方（见授权链）', auth_to=s_name,
                   auth_scope='类目独家授权（中国区跨境电商）', valid=AUTH_EXP.get(aid, '2026-12-31'),
                   seal='品牌方公章:无；商家签章:有' if aid == 'M-2018' else '品牌方公章:有；商家签章:有',
                   amount='—', holder=s_name)
    elif doc == 'G':
        gq = G_QUAL[cat_code]
        row.update(cert_no=f"ZIZ{aid[-4:]}{cat_code[1:]}", holder=s_name, issue_date='2025-09-15',
                   cert_name=gq[0], scope=gq[1], agency=gq[2], valid=gq[3], amount='—', seal='—')
        if aid == 'M-2001':
            row['scope'] = '日用杂品、纸制品'   # 不覆盖纸尿裤 → SCOPE
        if aid == 'M-2021':
            row['scope'] = '红外式体温计、耳温枪'   # 不含接触式体温计细分 → SCOPE_G
        if aid == 'M-2009':
            row['valid'] = '2025-11-20'          # <2025-12-01 → EXPIRED
        if sub == 'P':
            row.update(status='待补', cert_no='—', scope='—', valid='—')
    return row

# ============ 附件01 签约材料核验规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号', '规则项', '判定口径', '结论分档']
rules = [
 ('CK-01', '核验范围', '对待签约商家（13家）的应交签约材料逐份核验：提交状态、证照有效性、主体一致性、签署完整性、资质范围覆盖；材料清单同入驻环节（A~G）', '—'),
 ('CK-02', '提交状态判定', '材料状态=已提交→进入有效性核验；=待补/缺失→判"需补件"（未提交不视为通过也不视为不通过，须补齐后复核）', '需补件'),
 ('CK-03', '证照有效期', '证照类材料（A执照/B身份证/F授权书/G类目资质）有效期须覆盖签约后30日，即有效期至≥2025-12-01；"长期"视为合规；早于2025-12-01→不通过（须换发有效证件）', '合规/不通过'),
 ('CK-04', '主体一致性', 'A执照商户名称、B证件姓名、C账户户名须与申请主体/法定代表人一致；不一致→不通过', '合规/不通过'),
 ('CK-05', '签署完整性', 'E承诺书须法人签字+公章齐全；F授权材料须品牌方公章+商家签章齐全；缺任一→需补件', '合规/需补件'),
 ('CK-06', '资质范围覆盖', 'G类目资质的资质范围须覆盖申请类目及其细分（如C01须覆盖纸尿裤/湿巾、C08须覆盖备案经营范围）；未覆盖→需补件（补充资质或变更备案范围）', '合规/需补件'),
 ('CK-07', '保证金凭证核验', 'D保证金缴纳凭证：缴纳金额≥应缴标准（计划月GMV×类目保证金率）、到账状态=已到账；金额不足→需补件（补缴差额）', '合规/需补件'),
 ('CK-08', '合同条款核对', '合同草稿三要素须与平台标准一致：佣金率=类目标准佣金率、保证金金额=计划月GMV×类目保证金率、结算账期=T+15；任一偏离→条款偏差（须招商总监书面审批，未批前不通过）', '合规/条款偏差'),
 ('CK-09', '材料结论分档', '单份材料：合规/需补件/不通过；商家级结论：全部合规且无条款偏差→可签约；存在需补件或条款偏差→补件/条款审批后签约；存在不通过→暂缓签约（须重新提交）', '三档'),
 ('CK-10', '核验基准', '核验基准日=2025-11-01；证照有效期判定统一以EVID_END=2025-12-01为界；本环节不替代审批环节已完成的材料完整性初审', '—'),
]
style_sheet(ws, hdr, rules, [10, 18, 86, 18],
            '朵芽Dooya · 附件01 签约材料核验规则（CK-01~CK-10，唯一判定依据）',
            notes=['口径说明：①"需补件"=可修复项（补签/补章/补范围/补差额/待补未交）；②"不通过"=根本性问题（证照过期/主体不一致）；③条款偏差单独列示，不等同材料不通过；④资质范围覆盖按申请类目一级+二级细分判定；⑤EVID_END=2025-12-01为证照有效期统一下限。'])
wb.save(os.path.join(ATT, '附件01_签约材料核验规则.xlsx'))

# ============ 附件02 待签约商家清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待签约商家清单'
hdr = ['申请编号', '商家名称', '申请类目', '主体类型', '品牌类型', '审批结论', '计划月GMV(USD)',
       '合同佣金率', '合同保证金(USD)', '合同账期(天)', '合同范本版本']
rows = []
for aid in SIGN:
    s = SCR[aid]; ct = W.CONTRACTS[aid]
    rows.append([aid, s['name'], s['cat'], s['shop'], s['brand'], '审批通过', s['plan_gmv'],
                 f"{ct['comm']*100:.0f}%", ct['dep'], ct['settle'], W.CONTRACT_STD['template']])
style_sheet(ws, hdr, rows, [10, 13, 9, 9, 9, 10, 13, 11, 13, 11, 16],
            '朵芽Dooya · 附件02 待签约商家清单与合同草稿（13家，基准日2025-11-01）',
            notes=['口径说明：①本表为审批通过进入签约环节的13家商家（剔除退回补件的M-2008）；②合同草稿三要素为商家侧提交的合同文本值，须与附件04平台标准核对；③合同范本版本V3.2为当前有效版本；④计划月GMV沿用申请池口径；⑤材料提交明细见附件03。'])
wb.save(os.path.join(ATT, '附件02_待签约商家清单.xlsx'))

# ============ 附件03 签约材料台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '材料明细'
hdr = ['申请编号', '商家名称', '材料编号', '材料名称', '提交状态', '证件/凭证编号', '主体/签署人/户名',
       '有效期至/日期', '金额(USD)', '签署与盖章', '关键范围/备注']
rows = []
DOC_LABEL = {'A': '营业执照', 'B': '法人身份证明', 'C': '银行账户证明', 'D': '保证金缴纳凭证',
             'E': '实控人反关联承诺书', 'F': '品牌授权材料', 'G': '类目资质证明'}
for aid in SIGN:
    a = W.AID[aid]
    for doc in W.required_docs(a):
        r = mat_row(aid, doc)
        if doc == 'A':
            rows.append([aid, r['name'], 'A', DOC_LABEL['A'], r['status'], r['cert_no'],
                         f"商户:{r['holder']} 法人:{r['rep']}", r['valid'], '—', f"状态:{r['biz_status']}", r['scope']])
        elif doc == 'B':
            rows.append([aid, r['name'], 'B', DOC_LABEL['B'], r['status'], r['cert_no'],
                         f"{r['holder']}（{r['id_type']}）", r['valid'], '—', '—', '—'])
        elif doc == 'C':
            rows.append([aid, r['name'], 'C', DOC_LABEL['C'], r['status'], f"尾号{r['cert_no']}",
                         r['holder'], r['issue_date'], '—', '—', r['scope']])
        elif doc == 'D':
            rows.append([aid, r['name'], 'D', DOC_LABEL['D'], r['status'], r['cert_no'],
                         r['payer'], r['pay_date'], r['amount'], f"到账:{r['state']}", r['scope']])
        elif doc == 'E':
            rows.append([aid, r['name'], 'E', DOC_LABEL['E'], r['status'], '—',
                         r['signer'], r['sign_date'], '—', f"签字:{r['sign']} 公章:{r['seal']}", r['scope']])
        elif doc == 'F':
            rows.append([aid, r['name'], 'F', DOC_LABEL['F'], r['status'], r['cert_no'],
                         r['auth_to'], r['valid'], '—', r['seal'], f"{r['auth_from']}→{r['auth_scope']}"])
        elif doc == 'G':
            rows.append([aid, r['name'], 'G', DOC_LABEL['G'], r['status'], r['cert_no'],
                         r['holder'], r['valid'], '—', '—', f"{r['cert_name']}｜{r['scope']}｜{r['agency']}"])
style_sheet(ws, hdr, rows, [10, 13, 7, 16, 9, 20, 22, 13, 10, 18, 56],
            '朵芽Dooya · 附件03 签约材料台账（13家×应交材料，原始提交字段）',
            notes=['口径说明：①提交状态=已提交/待补/缺失；②"有效期至/日期"列按材料类型存证照有效期或开具/缴纳/签署日期；③金额列仅D保证金凭证有值；④签署与盖章列记录签字/公章/到账状态；⑤关键范围列记录经营范围/资质范围/授权范围等核验要素；⑥本表为原始提交字段，不含核验结论，判定按附件01 CK规则执行。'])
wb.save(os.path.join(ATT, '附件03_签约材料台账.xlsx'))

# ============ 附件04 合同条款标准 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '费率标准'
hdr = ['类目编码', '类目名称', '类目风险', '保证金率', '佣金率', '类目资质要求']
rows = [[c, W.CATS[c]['name'], W.CATS[c]['risk'], f"{W.CATS[c]['dep']*100:.0f}%",
         f"{W.CATS[c]['comm']*100:.0f}%", W.CATS[c]['qual']] for c in W.CAT_ORDER]
style_sheet(ws, hdr, rows, [10, 12, 10, 10, 10, 56],
            '朵芽Dooya · 附件04 合同条款标准（费率表V3.2，2025-10-01生效）',
            notes=['口径说明：①保证金金额=计划月GMV×类目保证金率；②佣金率按类目GMV计提；③结算账期标准=T+15（货到回款后15个自然日）；④费率偏离标准表须招商总监书面审批，未批偏差不予签约；⑤合同范本版本V3.2为当前唯一有效版本。'])
ws2 = wb.create_sheet('合同核对口径')
hdr2 = ['核对项', '标准值', '判定规则']
rows2 = [
 ('佣金率', '类目标准佣金率（见费率表）', '合同佣金率=标准值→合规；偏低/偏高→条款偏差（费率优惠须总监审批）'),
 ('保证金金额', '计划月GMV×类目保证金率', '合同保证金=应缴标准→合规；低于标准→条款偏差'),
 ('结算账期', 'T+15', '合同账期=T+15→合规；其他值→条款偏差'),
 ('合同范本', 'V3.2(2025-10-01生效)', '非当前版本→需换版重签'),
]
style_sheet(ws2, hdr2, rows2, [14, 40, 70], '朵芽Dooya · 合同条款核对口径', notes=None)
wb.save(os.path.join(ATT, '附件04_合同条款标准.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '签约材料核验总表'
hdr = ['申请编号', '商家名称', '申请类目', '应交材料数', '合规', '需补件', '不通过',
       '条款偏差', '签约结论', '主要问题']
rows = []
for aid in SIGN:
    mc = CONCL[aid]
    a = W.AID[aid]; s = SCR[aid]
    issues = []
    for d, (v, dd) in mc['verdicts']:
        if v != '合规':
            issues.append(f"{W.DOC_NAME[d]}:{dd}")
    for dev in mc['dev']:
        issues.append(f"合同:{dev}")
    rows.append([aid, s['name'], s['cat'], len(mc['req']),
                 sum(1 for _, (v, _) in mc['verdicts'] if v == '合规'),
                 mc['n_fix'], mc['n_fail'], len(mc['dev']), mc['concl'],
                 '；'.join(issues) if issues else '全部合规'])
style_sheet(ws, hdr, rows, [10, 13, 9, 11, 8, 9, 9, 10, 18, 80],
            '朵芽Dooya · 商家签约材料核验表·核验总表（13家，基准日2025-11-01）',
            notes=['口径：材料结论按CK-01~CK-10判定；签约结论=可签约/补件·条款审批后签约/暂缓签约；条款偏差=佣金率/保证金/账期偏离平台标准；主要问题列为逐项问题摘要。'])

ws2 = wb.create_sheet('材料核验明细')
hdr2 = ['申请编号', '商家名称', '材料编号', '材料名称', '核验结论', '问题说明']
rows2 = []
for aid in SIGN:
    s = SCR[aid]; mc = CONCL[aid]
    for d, (v, dd) in mc['verdicts']:
        rows2.append([aid, s['name'], d, W.DOC_NAME[d], v, dd if dd != '证件有效、信息一致、签署齐全' else '—'])
style_sheet(ws2, hdr2, rows2, [10, 13, 8, 18, 10, 70],
            '朵芽Dooya · 材料核验明细（13家×应交材料）',
            notes=['口径：核验结论=合规/需补件/不通过；问题说明引自CK规则判定依据；合规项问题说明为"—"。'])

ws3 = wb.create_sheet('合同条款核对')
hdr3 = ['申请编号', '商家名称', '类目', '合同佣金率', '标准佣金率', '合同保证金(USD)', '应缴保证金(USD)',
        '合同账期(天)', '标准账期(天)', '条款偏差', '偏差处理']
rows3 = []
for aid in SIGN:
    s = SCR[aid]; a = W.AID[aid]; ct = W.CONTRACTS[aid]
    cat = W.CATS[W.NAME2CODE[s['cat']]]
    req = W.dep_required(a)
    devs = W.contract_check(aid)
    rows3.append([aid, s['name'], s['cat'], f"{ct['comm']*100:.0f}%", f"{cat['comm']*100:.0f}%",
                  ct['dep'], req, ct['settle'], 15,
                  '；'.join(devs) if devs else '无偏差',
                  '须总监书面审批' if devs else '—'])
style_sheet(ws3, hdr3, rows3, [10, 13, 9, 11, 11, 13, 13, 11, 11, 50, 14],
            '朵芽Dooya · 合同条款核对（佣金率/保证金/账期 vs 平台标准）',
            notes=['口径：标准佣金率/保证金率见附件04费率表V3.2；应缴保证金=计划月GMV×类目保证金率；标准账期=T+15；条款偏差须招商总监书面审批，未批前不予签约。'])

ws4 = wb.create_sheet('核验结论与建议')
from collections import Counter
cc = Counter(mc['concl'] for mc in CONCL.values())
dv = [aid for aid in SIGN if CONCL[aid]['dev']]
ins = [
 ['签约结论分布', f"可签约{cc['可签约']}家（M-2004小满家居/M-2017晨露母婴/M-2026童乐园早教）、补件/条款审批后签约{cc['补件/条款审批后签约']}家、暂缓签约{cc['暂缓签约']}家（M-2009康源洗护）。合计13家。"],
 ['暂缓签约1家', 'M-2009康源洗护：G类目资质证明有效期至2025-11-20，早于EVID_END=2025-12-01（CK-03），判不通过——须换发有效期覆盖签约后30日的资质证书后重新提交，本次签约暂缓。'],
 ['需补件9家', '材料层面需补件：M-2001(G经营范围未覆盖)、M-2003(G待补)、M-2005(E待补)、M-2014(E缺公章)、M-2018(F品牌方公章缺失)、M-2019(D保证金缴纳800<应缴1050)、M-2021(G资质范围未覆盖接触式体温计)、M-2025(A经营范围未覆盖+D缴纳1500<应缴1800)；其中M-2001/M-2003/M-2005/M-2014/M-2018/M-2019/M-2021/M-2025共8家叠加条款或材料问题，补件后复核。'],
 ['条款偏差3家', '合同层面偏差：M-2001保证金$1,800≠应缴$2,550（计划月GMV85,000×3%）；M-2016佣金率10%≠标准12%（类目C02）；M-2019结算账期T+30≠标准T+15。均须招商总监书面审批，未批前不予签约。'],
 ['可签约3家', 'M-2004小满家居（家居寝具）、M-2017晨露母婴（综合母婴）、M-2026童乐园早教（玩具早教）：材料全部合规、合同条款无偏差，可直接进入签约用印流程。'],
 ['结构性观察', '①资质类材料是主要风险点：G类目资质问题占比最高（过期1/范围不符2/待补1）；②个体户商家（M-2005/M-2019）材料与缴存能力偏弱；③合同条款偏差3家均须招商总监书面审批，其中M-2016属高风险类目C02，费率优惠合规性需重点关注；④材料台账字段完整度高，建议将有效期核验前置到审批环节减少签约返工。'],
 ['口径提示', '①材料结论三档：合规/需补件/不通过；商家级三档：可签约/补件·条款审批后签约/暂缓签约；②证照有效期统一以2025-12-01为界；③条款偏差不等同材料不通过，须走总监审批通道；④本核验不替代法务合同审查，条款偏差审批后方可签约。'],
]
style_sheet(ws4, ['类别', '内容'], ins, [18, 130],
            '朵芽Dooya · 签约材料核验结论与建议',
            notes=['口径说明：本表为核验结论汇总，所有判定可由附件01~04按CK规则独立复算。'])
wb.save(os.path.join(DEL, '商家签约材料核验表.xlsx'))

# ============ derived.json ============
json.dump(dict(
    signing=SIGN,
    conclusions={aid: dict(concl=CONCL[aid]['concl'], n_fail=CONCL[aid]['n_fail'],
                           n_fix=CONCL[aid]['n_fix'], dev=CONCL[aid]['dev'],
                           req=len(CONCL[aid]['req']),
                           verdicts={d: {'v': v, 'd': dd} for d, (v, dd) in CONCL[aid]['verdicts']})
                for aid in SIGN},
    concl_dist={c: sum(1 for aid in SIGN if CONCL[aid]['concl'] == c)
                for c in ('可签约', '补件/条款审批后签约', '暂缓签约')},
    dev_merchants=[aid for aid in SIGN if CONCL[aid]['dev']],
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('concl:', {c: sum(1 for aid in SIGN if CONCL[aid]['concl']==c) for c in ('可签约','补件/条款审批后签约','暂缓签约')})
print('dev:', [aid for aid in SIGN if CONCL[aid]['dev']])
