#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056087648538383 · 平台招商工作流/提交商家入驻审批（B4）
场景：朵芽母婴跨境平台 Dooya，2025-11-01 双11启动日。
招商团队对Q4招商季16家入驻申请完成资质审核、保证金核定与审批分级，
输出《新商家入驻审批提交单》供招商总监签发。

产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
申请池沿用 wave62_common.APPLICANTS（16家），规则为本任务专属 ON-01~08。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave62_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

APPS = W.APPLICANTS  # (mid,name,category,cat_risk,shop_type,qual_pct,ctrl_other,ctrl_doya,rel_n,biz_gmv,dep_cap,years,note)
# 字段索引
MID, NAME, CAT, CRISK, STYPE, QUAL, COTHER, CDoya, REL, BIZGMV, DEPCAP, YEARS, NOTE = range(13)

ASOF_NOTE = '2025-11-01'

# ============ 保证金核定（ON-04） ============
DEP_BASE = {'低': 2000, '中': 5000, '高': 12000}   # 类目风险基准保证金(USD)
def req_deposit(a):
    base = DEP_BASE[a[CRISK]]
    if a[CRISK] == '高':
        base *= 1.5          # 高风险类目系数×1.5
    if a[STYPE] == '个体':
        base *= 1.2          # 个体工商户系数×1.2
    return int(round(base / 100.0) * 100)  # 取整百位

def decide(a):
    """返回 (conclusion, level_or_None, reasons[list], flags[list])"""
    reasons = []; flags = []
    # ON-05 关联核查标记（不改变结论）
    if a[REL] >= 1:
        flags.append(f'ON-05：关联商家{a[REL]}家，须附《关联关系核查说明》并人工复核')
    # ON-01 硬性拒绝
    if a[CDoya] >= 1:
        reasons.append(f'ON-01：本平台关联店铺处罚记录{a[CDoya]}次（历史店铺处罚未结清）')
        return '拒绝', None, reasons, flags
    if a[COTHER] >= 3:
        reasons.append(f'ON-01：其他平台处罚记录{a[COTHER]}次≥3次阈值')
        return '拒绝', None, reasons, flags
    # ON-02 资质完整度
    if a[QUAL] < 85:
        reasons.append(f'ON-02：资质完整度{a[QUAL]}%<85%门槛')
        return '补充材料', None, reasons, flags
    # ON-03 高风险类目资质
    if a[CRISK] == '高' and a[QUAL] < 90:
        reasons.append(f'ON-03：高风险类目资质完整度{a[QUAL]}%<90%专项要求')
        return '补充材料', None, reasons, flags
    # ON-04 保证金核定
    dep = req_deposit(a)
    lvl = '招商总监' if a[CRISK] == '高' else ('招商经理' if dep > 5000 else '入驻专员')
    if a[DEPCAP] < dep:
        reasons.append(f'ON-04：应缴保证金${dep:,}＞可缴上限${a[DEPCAP]:,}，差额${dep - a[DEPCAP]:,}')
        return '有条件通过', lvl, reasons + [f'ON-04补足：14日内补足保证金差额${dep - a[DEPCAP]:,}后方可开店'], flags
    # ON-06 审批分级
    reasons.append(f'ON-06：{a[CRISK]}风险类目应缴${dep:,}→{lvl}级审批')
    return '通过', lvl, reasons, flags

DEC = {a[MID]: decide(a) for a in APPS}
SUBMIT = [a for a in APPS if DEC[a[MID]][0] in ('通过', '有条件通过')]

def lvl_sort_key(a):
    order = {'招商总监': 0, '招商经理': 1, '入驻专员': 2}
    return (order[DEC[a[MID]][1]], -req_deposit(a), a[MID])

# ============ 附件01 入驻申请池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '入驻申请池'
hdr = ['申请编号', '拟入驻商家名称', '主营类目', '类目风险等级', '主体类型', '行业年限(年)',
       '计划月GMV(USD)', '资质完整度(%)', '可缴保证金上限(USD)', '申请备注']
rows = [[a[MID], a[NAME], a[CAT], a[CRISK] + '风险', a[STYPE], a[YEARS], a[BIZGMV], a[QUAL], a[DEPCAP], a[NOTE]] for a in APPS]
style_sheet(ws, hdr, rows, [10, 18, 12, 10, 10, 12, 15, 12, 18, 52],
            '朵芽Dooya · 附件01 Q4招商季新商家入驻申请池（16家，基准日2025-11-01）',
            notes=['口径说明：①类目风险等级按平台类目风险分级（高=奶粉/辅食、健康监测、出行装备等资质敏感或大件类目；中=喂养/家居/洗护/玩具/服饰等；低=纸尿裤湿巾/日用品/清洁等）；②资质完整度=申请人已提交资质材料覆盖要求的比例（%）；③可缴保证金上限=申请人声明可缴纳的保证金金额（USD）；④计划月GMV为招商评估口径，非承诺值；⑤申请备注为招商初审记录。'])
wb.save(os.path.join(ATT, '附件01_新商家入驻申请池.xlsx'))

# ============ 附件02 类目资质与保证金标准 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '保证金标准'
hdr = ['类目风险等级', '类目范围', '基准保证金(USD)', '高风险系数', '个体工商户系数', '应缴保证金公式']
rows = [
 ('低', '纸尿裤/湿巾、日用品、家居清洁等', 2000, '×1.0', '×1.0', '基准×系数（低风险类目）'),
 ('中', '喂养、家居寝具、洗护、玩具、服饰、孕产用品等', 5000, '×1.0', '×1.2', '基准×系数（个体×1.2）'),
 ('高', '奶粉/辅食、健康监测、出行装备等资质敏感或大件类目', 12000, '×1.5', '×1.2', '基准×1.5×（个体×1.2）'),
]
style_sheet(ws, hdr, rows, [12, 52, 14, 12, 16, 40],
            '朵芽Dooya · 附件02 类目保证金标准（ON-04依据）',
            notes=['口径说明：①应缴保证金=类目基准×类目风险系数×主体类型系数，结果取整百位（USD）；②高风险类目=资质敏感或大件退货成本高类目；③个体工商户系数×1.2为经营风险溢价；④保证金在开店前实缴，缴纳凭证作为开户审批附件。'])
ws2 = wb.create_sheet('资质要求')
hdr2 = ['类目风险等级', '资质完整度门槛', '专项资质要求', '说明']
rows2 = [
 ('通用', '≥85%', '营业执照+类目经营所需全部资质', '低于85%不得进入实质审核（ON-02）'),
 ('高风险类目', '≥90%', '类目专项资质（如婴配粉SC生产许可、二类医疗器械备案、3C认证、出口资质）须全部通过初审', '资质敏感类目从严（ON-03）'),
 ('个体工商户', '—', '无额外资质门槛', '仅保证金系数上浮（ON-04）'),
]
style_sheet(ws2, hdr2, rows2, [14, 14, 66, 44],
            '朵芽Dooya · 附件02 类目资质要求（ON-02/ON-03依据）',
            notes=['口径说明：资质完整度=已提交且格式合规的资质材料数÷类目要求材料总数；专项资质未通过初审视为不完整。'])
wb.save(os.path.join(ATT, '附件02_类目资质与保证金标准.xlsx'))

# ============ 附件03 实控人与关联核查结果 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核查结果'
hdr = ['申请编号', '商家名称', '其他平台处罚次数', '处罚来源平台', '本平台关联处罚次数', '关联处罚说明', '关联商家数', '关联关系说明']
CTRL_SRC = {0: '—', 1: '天猫国际', 2: '天猫国际+亚马逊', 3: '天猫国际+亚马逊+抖音'}
DOYA_REL = {
 'M-2010': ('1', '历史店铺"星芽母婴旗舰"2025-06因售假假货被L3冻结'),
}
REL_NOTE = {
 'M-2003': '1', 'M-2007': '1', 'M-2008': '2', 'M-2010': '3', 'M-2012': '1',
}
REL_DESC = {
 'M-2003': '关联M-1012健康宝贝（同收款账户，已在营）',
 'M-2007': '关联M-1025康贝莱（同法人，已在营）',
 'M-2008': '关联M-1015小鹿妈妈+M-1026糖果屋（同注册地址）',
 'M-2010': '关联M-1023小熊日记+M-1014童趣世界+M-1008小小方块（同收款账户/同法人）',
 'M-2012': '关联M-1020康护康（同收款账户）',
}
rows = []
for a in APPS:
    mid = a[MID]
    c_other, c_doya, rel = a[COTHER], a[CDoya], a[REL]
    src = CTRL_SRC.get(c_other, '—')
    doya_note = DOYA_REL.get(mid, ('0', '无'))[1] if c_doya else '无'
    rows.append([mid, a[NAME], c_other, src, c_doya, doya_note, rel, REL_DESC.get(mid, '无关联')])
style_sheet(ws, hdr, rows, [10, 18, 14, 18, 14, 50, 10, 56],
            '朵芽Dooya · 附件03 实控人与关联核查结果（风控核查，基准日2025-11-01）',
            notes=['口径说明：①其他平台=天猫国际/亚马逊/抖音等跨境平台处罚记录；②本平台关联处罚=朵芽Dooya历史店铺处罚未结清记录；③关联商家数=同收款账户/同法人/同注册地址的已确认关联店铺数（含在营与历史）；④核查结果由风控组出具，本表为审批输入。'])
wb.save(os.path.join(ATT, '附件03_实控人与关联核查结果.xlsx'))

# ============ 附件04 入驻审批规则 ON-01~08 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批规则'
hdr = ['规则编号', '规则项', '判定口径', '处理']
rules = [
 ('ON-01', '硬性拒绝', '本平台关联店铺处罚记录≥1次；或其他平台处罚记录≥3次', '直接拒绝，不进入实质审核'),
 ('ON-02', '资质完整度门槛', '资质完整度<85%', '补充材料（补齐后重新提交）'),
 ('ON-03', '高风险类目资质', '高风险类目资质完整度<90%（专项资质未全部通过初审）', '补充材料（专项资质补正后重审）'),
 ('ON-04', '保证金核定', '应缴保证金=类目基准×风险系数×主体系数（见附件02）；可缴上限<应缴→有条件通过，14日内补足差额', '有条件通过（补足后开店）或达标'),
 ('ON-05', '关联核查标记', '关联商家数≥1', '标记人工复核+附《关联关系核查说明》，不改变审批结论'),
 ('ON-06', '审批分级', '高风险类目→招商总监；中/低风险类目按应缴保证金：≤$5,000→入驻专员，>$5,000→招商经理', '确定审批级别'),
 ('ON-07', '提交范围', '仅"通过"与"有条件通过"进入开户/付款审批提交批次；补充材料与拒绝出具审批意见不进入批次', '确定提交清单'),
 ('ON-08', '提交材料', '审批提交须附：申请表、资质证明清单、保证金缴纳凭证（或缴纳承诺）、关联核查说明（如有）', '材料齐全方可提交'),
]
style_sheet(ws, hdr, rules, [9, 16, 72, 40],
            '朵芽Dooya · 附件04 新商家入驻审批规则（ON-01~ON-08，唯一判定依据）',
            notes=['口径说明：①判定顺序：ON-01硬拒绝→ON-02资质门槛→ON-03高风险资质→ON-04保证金→ON-06分级→ON-07提交范围；ON-05为附加标记不改变结论；②"补充材料"结论须列明缺失资质项；③本次审批基准日2025-11-01，批次=Q4招商季第3批。'])
wb.save(os.path.join(ATT, '附件04_入驻审批规则.xlsx'))

# ============ 附件05 审批权限与提交格式 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批权限'
hdr = ['审批级别', '适用范围', '审批人', 'SLA', '权限说明']
rows = [
 ('入驻专员', '中/低风险类目，应缴保证金≤$5,000', '入驻审核专员', '1个工作日', '可审批通过/有条件通过/补充材料/拒绝全部结论'),
 ('招商经理', '中/低风险类目，应缴保证金>$5,000；或关联深审标记商家', '招商经理', '2个工作日', '复核专员结论后签发；关联深审须附核查说明'),
 ('招商总监', '高风险类目（奶粉/辅食、健康监测、出行装备等）全部申请', '招商总监', '3个工作日', '高风险类目一律总监级；可否决下级结论'),
]
style_sheet(ws, hdr, rows, [12, 48, 14, 12, 52],
            '朵芽Dooya · 附件05 审批权限与提交格式（AP-01~AP-04）',
            notes=['口径说明：①级别按ON-06规则确定，权限表仅定义谁签发；②审批提交单按级别分组汇总金额（应缴保证金合计）随批次提交；③补充材料/拒绝结论由专员级出具审批意见，不进入开户付款批次。'])
ws2 = wb.create_sheet('提交格式')
hdr2 = ['字段', '说明']
rows2 = [
 ('批次编号', 'ZR-2025Q4-03（Q4招商季第3批）'),
 ('提交范围', '仅"通过"+"有条件通过"商家（ON-07）'),
 ('必填列', '申请编号/商家名称/类目/审批级别/结论/应缴保证金/深审标记/材料清单状态'),
 ('汇总要求', '按审批级别分组列示商家数与应缴保证金合计'),
 ('附件要求', '申请表+资质证明清单+保证金凭证或承诺+关联核查说明（ON-08）'),
]
style_sheet(ws2, hdr2, rows2, [14, 90], '朵芽Dooya · 附件05 提交格式说明', notes=None)
wb.save(os.path.join(ATT, '附件05_审批权限与提交格式.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批结论总表'
hdr = ['申请编号', '商家名称', '类目', '类目风险', '主体类型', '资质完整度', '审批结论', '审批级别', '应缴保证金(USD)', '可缴上限(USD)', '深审标记', '结论依据']
CONCL = {'通过': '通过', '有条件通过': '有条件通过', '补充材料': '补充材料', '拒绝': '拒绝'}
rows = []
for a in APPS:
    concl, lvl, reasons, flags = DEC[a[MID]]
    dep = req_deposit(a)
    basis = '；'.join(reasons + flags)
    rows.append([a[MID], a[NAME], a[CAT], a[CRISK], a[STYPE], f"{a[QUAL]}%", CONCL[concl],
                 lvl or '—', dep, a[DEPCAP], '是' if flags else '否', basis])
style_sheet(ws, hdr, rows, [10, 18, 12, 9, 10, 11, 11, 11, 13, 12, 9, 90],
            '朵芽Dooya · 新商家入驻审批结论总表（16家，批次ZR-2025Q4-03，基准日2025-11-01）',
            notes=['口径：审批结论按ON-01~08判定；应缴保证金按附件02公式核定（取整百位USD）；深审标记=ON-05关联商家数≥1；结论依据列引用规则编号。'])

ws2 = wb.create_sheet('提交批次明细')
hdr2 = ['申请编号', '商家名称', '类目', '审批级别', '结论', '应缴保证金(USD)', '补足差额(USD)', '深审标记', '提交材料状态']
rows2 = []
for a in sorted(SUBMIT, key=lvl_sort_key):
    concl, lvl, reasons, flags = DEC[a[MID]]
    dep = req_deposit(a)
    diff = max(0, dep - a[DEPCAP])
    mat = '齐全' if concl == '通过' else f'待补足保证金${diff:,}（14日）'
    rows2.append([a[MID], a[NAME], a[CAT], lvl, concl, dep, diff if diff else '—', '是' if flags else '否', mat])
style_sheet(ws2, hdr2, rows2, [10, 18, 12, 11, 11, 13, 12, 9, 30],
            f'朵芽Dooya · 入驻审批提交批次明细（{len(SUBMIT)}家可提交，按级别排序）',
            notes=['口径：仅"通过"与"有条件通过"进入提交批次（ON-07）；有条件通过商家须14日内补足保证金差额后方可开店；材料状态按ON-08核对。'])

ws3 = wb.create_sheet('级别汇总')
from collections import defaultdict
agg = defaultdict(lambda: [0, 0])
for a in SUBMIT:
    lvl = DEC[a[MID]][1]
    agg[lvl][0] += 1
    agg[lvl][1] += req_deposit(a)
hdr3 = ['审批级别', '商家数', '应缴保证金合计(USD)', '适用规则', 'SLA']
rows3 = []
for lvl in ['招商总监', '招商经理', '入驻专员']:
    n, amt = agg[lvl]
    sla = {'招商总监': '3个工作日', '招商经理': '2个工作日', '入驻专员': '1个工作日'}[lvl]
    rule = {'招商总监': 'ON-06：高风险类目一律总监级', '招商经理': 'ON-06：应缴>$5,000', '入驻专员': 'ON-06：应缴≤$5,000'}[lvl]
    rows3.append([lvl, n, amt, rule, sla])
rows3.append(['合计', len(SUBMIT), sum(req_deposit(a) for a in SUBMIT), '—', '—'])
style_sheet(ws3, hdr3, rows3, [12, 9, 20, 40, 14],
            '朵芽Dooya · 提交批次级别汇总（批次ZR-2025Q4-03）',
            notes=['口径：应缴保证金合计=提交批次11家应缴额之和；不含补充材料/拒绝商家。'])

ws4 = wb.create_sheet('补充材料与拒绝清单')
hdr4 = ['申请编号', '商家名称', '类目', '审批结论', '结论依据', '所需动作', '复审条件']
rows4 = []
for a in APPS:
    concl, lvl, reasons, flags = DEC[a[MID]]
    if concl in ('补充材料', '拒绝'):
        act = '补齐资质材料后重新提交审批' if concl == '补充材料' else '出具拒绝审批意见，告知商家申诉渠道'
        recond = '资质完整度≥85%（高风险类目≥90%）且无ON-01硬拒绝情形' if concl == '补充材料' else '—（硬拒绝不予复审，除非处罚记录结清后重新申请）'
        rows4.append([a[MID], a[NAME], a[CAT], concl, '；'.join(reasons), act, recond])
style_sheet(ws4, hdr4, rows4, [10, 18, 12, 11, 70, 40, 50],
            '朵芽Dooya · 补充材料与拒绝清单（5家，不进入提交批次）',
            notes=['口径：补充材料结论须列明缺失项；拒绝结论依据ON-01硬性条款；两类结论均由专员级出具审批意见，不进入开户付款批次（ON-07）。'])

ws5 = wb.create_sheet('保证金核定明细')
hdr5 = ['申请编号', '商家名称', '类目风险', '主体类型', '基准保证金', '风险系数', '主体系数', '应缴保证金', '可缴上限', '差额', '判定']
rows5 = []
for a in APPS:
    dep = req_deposit(a)
    risk_f = '×1.5' if a[CRISK] == '高' else '×1.0'
    st_f = '×1.2' if a[STYPE] == '个体' else '×1.0'
    diff = a[DEPCAP] - dep
    verdict = '达标' if diff >= 0 else f'不足${-diff:,}'
    rows5.append([a[MID], a[NAME], a[CRISK], a[STYPE], DEP_BASE[a[CRISK]], risk_f, st_f, dep, a[DEPCAP],
                  f'+${diff:,}' if diff >= 0 else f'-${-diff:,}', verdict])
style_sheet(ws5, hdr5, rows5, [10, 18, 10, 10, 12, 10, 10, 12, 12, 12, 12],
            '朵芽Dooya · 保证金核定明细（16家，ON-04公式）',
            notes=['口径：应缴=基准×风险系数×主体系数取整百位；差额=可缴上限−应缴；判定"不足"的仅M-2005（差$1,000），按ON-04出有条件通过。'])

ws6 = wb.create_sheet('审批结论与建议')
concl_c = {}
for a in APPS:
    concl_c[DEC[a[MID]][0]] = concl_c.get(DEC[a[MID]][0], 0) + 1
ins = [
 ['批次信息', 'ZR-2025Q4-03（Q4招商季第3批），基准日2025-11-01，申请池16家'],
 ['结论分布', f"通过{concl_c.get('通过',0)}家/有条件通过{concl_c.get('有条件通过',0)}家/补充材料{concl_c.get('补充材料',0)}家/拒绝{concl_c.get('拒绝',0)}家"],
 ['提交批次', f"{len(SUBMIT)}家进入开户付款审批：招商总监{agg['招商总监'][0]}家/${agg['招商总监'][1]:,}、招商经理{agg['招商经理'][0]}家/${agg['招商经理'][1]:,}、入驻专员{agg['入驻专员'][0]}家/${agg['入驻专员'][1]:,}，应缴保证金合计${sum(req_deposit(a) for a in SUBMIT):,}"],
 ['典型案例', 'M-2010星芽出行高风险类目+本平台关联处罚1次→ON-01拒绝（且关联3家触发ON-05深审）；M-2012初芽日化其他平台处罚3次→ON-01拒绝（资质84%本已不足，硬拒绝优先）；M-2003安澜健康高风险类目资质88%<90%→补充材料；M-2005童木工坊中个应缴$6,000>可缴$5,000→有条件通过补差$1,000'],
 ['结构性发现', '①高风险类目3家全部进入总监级（M-2002/M-2014/M-2016），保证金各$18,000；②拒绝2家均触发ON-01硬条款（本平台关联处罚/其他平台处罚≥3次），资质问题不改变硬拒绝优先级；③补充材料3家中2家为资质完整度<85%（M-2008 78%/M-2011 80%）、1家为高风险类目专项资质<90%（M-2003 88%）；④唯一保证金不足为个体工商户中风险类目M-2005（×1.2系数致应缴$6,000）'],
 ['口径提示', '①应缴保证金取整百位，差额判定以未取整前金额核对（本批无边界差异）；②补充材料商家补齐后重新走ON-01~06全流程；③关联深审标记5家（M-2003/M-2007/M-2008/M-2010/M-2012）均不改变结论，仅要求附核查说明；④本审批不替代后续类目资质终审'],
]
style_sheet(ws6, ['项目', '内容'], ins, [14, 120],
            '朵芽Dooya · 入驻审批结论与建议（分析结论）',
            notes=['口径说明：全部结论可由附件01~05按ON-01~08规则独立复算。'])
wb.save(os.path.join(DEL, '新商家入驻审批提交单.xlsx'))

# ============ derived.json ============
json.dump(dict(
    concl={a[MID]: DEC[a[MID]][0] for a in APPS},
    lvl={a[MID]: DEC[a[MID]][1] for a in APPS},
    dep={a[MID]: req_deposit(a) for a in APPS},
    flags={a[MID]: bool(DEC[a[MID]][3]) for a in APPS},
    submit=[a[MID] for a in SUBMIT],
    counts={k: sum(1 for a in APPS if DEC[a[MID]][0] == k) for k in ['通过', '有条件通过', '补充材料', '拒绝']},
    lvl_agg={lvl: [agg[lvl][0], agg[lvl][1]] for lvl in ['招商总监', '招商经理', '入驻专员']},
    dep_total=sum(req_deposit(a) for a in SUBMIT),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('counts:', {k: sum(1 for a in APPS if DEC[a[MID]][0]==k) for k in ['通过','有条件通过','补充材料','拒绝']})
print('lvl_agg:', {l: agg[l] for l in agg}, 'dep_total:', sum(req_deposit(a) for a in SUBMIT))
for a in APPS:
    print(a[MID], a[NAME], a[CRISK], a[STYPE], 'qual', a[QUAL], 'ctrl', a[COTHER], a[CDoya], 'rel', a[REL],
          'dep', req_deposit(a), '/', a[DEPCAP], '->', DEC[a[MID]][0], DEC[a[MID]][1])
