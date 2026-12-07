#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057441758793491 · 商家清退工作流/核验商家清退条件（B4·资格核验）
场景：朵芽母婴跨境平台 Dooya，Q4商家清退专项批次 QB-2025-EXIT（8家），
基准日 2025-11-01。清退工作组对批次内8家商家逐项核验清退资格条件 CQ-01~08，
输出《Q4清退批次商家清退条件核验报告》：待清零/待了结复核 vs 不予进入清算（否决）。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave67_common.py（CQ_SNAP/UN_STATS/处罚台账）。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave67_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PROF = W.PROF
CQ_NAME = {
    'CQ-01': '处罚状态合规', 'CQ-02': '未结订单清零', 'CQ-03': '售后工单清零',
    'CQ-04': '资金状态合规', 'CQ-05': '主体资质有效', 'CQ-06': '店铺状态可清退',
    'CQ-07': '主动退出合规', 'CQ-08': '清退决议合规',
}
HARD = ['CQ-01', 'CQ-04', 'CQ-05', 'CQ-06', 'CQ-07', 'CQ-08']

def cq_eval(mid):
    """返回 {CQ-0x: 通过/不通过/待清零/待了结/不适用} + 结论 + 否决项列表"""
    s = W.CQ_SNAP[mid]
    v = {}
    v['CQ-01'] = '通过' if (s['points'] < 30 and s['open_cases'] == 0) else '不通过'
    v['CQ-02'] = '通过' if s['unsettled_n'] == 0 else '待清零'
    v['CQ-03'] = '通过' if s['af_n'] == 0 else '待清零'
    if (s['settle'] == '提现冻结' or s['fee_dispute'] > 0 or s['recv_owed'] > 0
            or s['deposit'] <= 0):
        v['CQ-04'] = '不通过'
    elif s['settle'] == '在途结算占比>30%':
        v['CQ-04'] = '待了结'
    else:
        v['CQ-04'] = '通过'
    v['CQ-05'] = '通过' if s['qual_d'] > 0 else '不通过'
    v['CQ-06'] = '不通过' if s['status'] == '冻结' else '通过'
    if s['track'] == '主动退出':
        v['CQ-07'] = '通过' if s['l2_12'] == 0 else '不通过'
    else:
        v['CQ-07'] = '不适用'
    v['CQ-08'] = '通过' if s['track'] == '强制清退' else '不适用'
    veto = [c for c in HARD if v[c] == '不通过']
    pending = [c for c in ['CQ-02', 'CQ-03', 'CQ-04'] if v[c] in ('待清零', '待了结')]
    if veto:
        concl = '不予进入清算（否决）'
    elif pending:
        concl = '待清零/待了结·复核后进入清算'
    else:
        concl = '通过·可进入清算测算'
    return v, concl, veto, pending

EVAL = {mid: cq_eval(mid) for mid in W.OFF_MIDS}

# ============ 附件01 清退商家名单与核验范围 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清退商家名单'
hdr = ['商家编码', '商家名称', '主营类目', '商家层级', '清退类型', '清退节点', '停单日', '清退文书编号', '通知送达情况']
rows = []
for mid in W.OFF_MIDS:
    p = PROF[mid]; o = W.OFF[mid]; s = W.CQ_SNAP[mid]
    node = f"{o['track']}·{o.get('apply') or o.get('decide')}"
    rows.append([mid, p['name'], p['category'], p['tier'], o['track'], node, o['stop'],
                 o['doc'], o['notice']])
style_sheet(ws, hdr, rows, [10, 18, 12, 8, 10, 24, 11, 14, 52],
            '朵芽Dooya · 附件01 Q4清退批次商家名单与核验范围（批次 QB-2025-EXIT）',
            notes=['口径说明：①核验基准日=2025-11-01；②主动退出商家节点=退出申请受理日（SQ系列申请书编号）；③强制清退商家节点=风控委员会清退决议日（JY系列决议编号）；④通知送达情况为清退程序合规凭证，书面通知须送达、公告送达须满公告期；⑤本批次8家=主动退出4家+强制清退4家。'])
wb.save(os.path.join(ATT, '附件01_清退商家名单与核验范围.xlsx'))

# ============ 附件02 商家状态快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家状态快照'
hdr = ['商家编码', '商家名称', '清退类型', '当前违规积分', '在办处罚案件数', '未结订单数', '未结订单金额USD',
       '未完结售后单数', '保证金余额USD', '结算状态', '核心资质剩余天数', '店铺状态', '近12月L2处罚次数',
       '实控人风险标记', '未决扣款争议数', '应收平台款项USD']
rows = []
for mid in W.OFF_MIDS:
    s = W.CQ_SNAP[mid]
    rows.append([mid, s['name'], s['track'], s['points'], s['open_cases'], s['unsettled_n'],
                 s['unsettled_amt'], s['af_n'], s['deposit'], s['settle'], s['qual_d'],
                 s['status'], s['l2_12'], s['ctrl_name'], s['fee_dispute'], s['recv_owed']])
style_sheet(ws, hdr, rows, [10, 16, 10, 12, 13, 11, 16, 14, 14, 20, 16, 10, 15, 18, 14, 16],
            '朵芽Dooya · 附件02 商家状态快照（基准日2025-11-01）',
            notes=['口径说明：①未结订单数/金额=按UN-01~04判定口径（与清退条件CQ-02同口径），明细见清退盘点报告；②未完结售后单数=售后状态∈{退货中,退款审核中,售后处理中,纠纷处理中}的订单数（CQ-03口径）；③在办处罚案件数=处罚系统未结案案件数；④保证金余额=商家账户实缴可用余额USD；⑤结算状态三档：正常/在途结算占比>30%/提现冻结；⑥核心资质剩余天数≤0=已过期；⑦未决扣款争议数=商家对已生效扣款提出申诉且平台复核中未决的笔数；⑧应收平台款项=商家欠平台未结清金额USD。'])
wb.save(os.path.join(ATT, '附件02_商家状态快照.xlsx'))

# ============ 附件03 清退条件核验规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清退条件核验规则'
hdr = ['规则编号', '条件类别', '核验条件', '判定口径', '数据来源', '判定取值']
rules = [
    ('CQ-01', '处罚合规', '当前违规积分<30 且 在办处罚案件数=0', '积分≥30或存在未结案处罚案件→处罚未了结，不得进入清算', '附件02积分/在办案件', '通过/不通过'),
    ('CQ-02', '订单清零', '未结订单数=0', '未结订单（UN-01~04口径）须全部完结；未清零→待清零，清零后复核', '附件02未结订单数', '通过/待清零'),
    ('CQ-03', '售后清零', '未完结售后单数=0', '退货中/退款审核中/售后处理中/纠纷处理中工单须全部完结', '附件02未完结售后单数', '通过/待清零'),
    ('CQ-04', '资金合规', '保证金余额>0 且 结算状态≠提现冻结 且 未决扣款争议=0 且 应收平台款项=0', '任一不满足→资金未了结；结算状态=在途结算占比>30%→账务待了结（非否决）', '附件02保证金/结算/争议/应收', '通过/待了结/不通过'),
    ('CQ-05', '主体资质', '核心资质剩余天数>0', '资质已过期→主体不合规，须先续期或类目清退', '附件02资质剩余天数', '通过/不通过'),
    ('CQ-06', '店铺状态', '店铺状态≠冻结', '冻结店铺须先解冻或直接进入冻结店铺清算通道，不得按正常清退核验', '附件02店铺状态', '通过/不通过'),
    ('CQ-07', '主动退出合规', '仅主动退出商家适用：退出申请书已提交 且 近12月L2处罚=0次', '存在近12月L2及以上处罚→不符合主动退出条件，应转强制清退通道评估', '附件01申请书/附件02 L2次数', '通过/不通过/不适用'),
    ('CQ-08', '清退决议合规', '仅强制清退商家适用：清退决议编号已备案 且 通知送达凭证已归档', '缺决议编号或通知凭证→程序不合规，不得进入清算', '附件01决议编号/通知送达', '通过/不适用'),
]
style_sheet(ws, hdr, rules, [9, 12, 52, 56, 22, 18],
            '朵芽Dooya · 附件03 商家清退条件核验规则 CQ-01~CQ-08（唯一判定依据）',
            notes=['口径说明：①核验基准日=2025-11-01；②CQ-02/CQ-03为清零跟踪项，未达标判"待清零"而非否决，清零复核后方可进入清算测算；③CQ-04中结算状态=在途结算占比>30%判"待了结"（账务 backlog 待清理，非否决项）；④CQ-07仅适用主动退出商家、CQ-08仅适用强制清退商家，对侧通道判"不适用"；⑤综合结论：任一硬性条件（CQ-01/04/05/06/07/08）不通过→不予进入清算（否决）；仅CQ-02/03待清零或CQ-04待了结→待清零/待了结·复核后进入清算；全部通过→通过·可进入清算测算。'])
ws2 = wb.create_sheet('判定示例')
hdr2 = ['场景', '条件命中情况', '判定结果', '说明']
rows2 = [
    ('全部通过', 'CQ-01~08均通过（含不适用项）', '通过·可进入清算测算', '无清零缺口且无否决项'),
    ('仅订单未清零', 'CQ-02待清零，其余通过', '待清零·复核后进入清算', '订单完结后复核CQ-02'),
    ('资金账务待了结', 'CQ-04=在途结算占比>30%', '待清零/待了结·复核后进入清算', '账务清理后复核CQ-04'),
    ('处罚未了结', 'CQ-01不通过（积分≥30或在办案件）', '不予进入清算（否决）', '须处罚了结+积分降档后重新核验'),
    ('程序不合规', 'CQ-08不通过（缺决议编号/通知凭证）', '不予进入清算（否决）', '补齐程序文件后重新核验'),
]
style_sheet(ws2, hdr2, rows2, [18, 44, 26, 44], '朵芽Dooya · 附件03 判定示例', notes=None)
wb.save(os.path.join(ATT, '附件03_清退条件核验规则.xlsx'))

# ============ 附件04 处罚案件与资金争议台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '在办处罚案件'
hdr = ['案件编号', '商家编码', '商家名称', '案件类型', '关联违规', '立案日期', '当前状态', '备注']
rows = [[
    'AJ-2025-041', 'M-1023', PROF['M-1023']['name'], '处罚复核案件',
    '2025-10-08 V-05站外导流L2处罚商家申诉复核', '2025-10-09', '在办',
    '商家对L2处罚提出申诉，复核未结案；关联当前违规积分45分',
]]
style_sheet(ws, hdr, rows, [13, 10, 16, 14, 44, 11, 10, 50],
            '朵芽Dooya · 附件04A 在办处罚案件台账（基准日2025-11-01）',
            notes=['口径说明：①仅列示未结案案件；②其余7家商家在办处罚案件数=0（见附件02快照）；③在办案件未了结即触发CQ-01不通过。'])
ws2 = wb.create_sheet('扣款争议台账')
hdr2 = ['争议编号', '商家编码', '商家名称', '争议金额USD', '关联单据', '提出日期', '当前状态', '备注']
rows2 = [[
    'DSP-2025-07', 'M-1020', PROF['M-1020']['name'], 1500.00, 'PF-2025-308知识产权罚款',
    '2025-10-13', '复核中', '商家对知识产权罚款提出申诉，平台复核未决；该笔罚款暂缓执行不计入已生效扣款',
]]
style_sheet(ws2, hdr2, rows2, [13, 10, 16, 14, 22, 11, 10, 60],
            '朵芽Dooya · 附件04B 扣款争议台账（基准日2025-11-01）',
            notes=['口径说明：①未决扣款争议=商家对已生效扣款/罚款提出申诉且平台复核中；②争议未决即触发CQ-04不通过；③其余7家商家未决扣款争议数=0。'])
ws3 = wb.create_sheet('近12月L2处罚明细')
hdr3 = ['商家编码', '商家名称', '处罚日期', '违规类型', '处罚动作', '处罚等级']
VT = W.W62.VT_NAMES if hasattr(W, 'W62') else None
rows3 = []
for mid in W.OFF_MIDS:
    for d, v, l in PROF[mid]['events']:
        if l == 'L2':
            rows3.append([mid, PROF[mid]['name'], d.isoformat(), v, W.W62.VT_NAMES[v], 'L2'])
rows3.sort(key=lambda r: r[2])
style_sheet(ws3, hdr3, rows3, [10, 16, 12, 10, 20, 10],
            '朵芽Dooya · 附件04C 近12月L2处罚明细（2024-11-01~2025-11-01）',
            notes=['口径说明：①本表为清退批次8家商家近12个月L2及以上处罚记录；②无记录商家不在本表出现，近12月L2次数=0；③主动退出商家CQ-07要求近12月L2处罚=0次；④L1警告不计入L2次数。'])
wb.save(os.path.join(ATT, '附件04_处罚案件与资金争议台账.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '清退条件核验总表'
hdr = ['商家编码', '商家名称', '清退类型', 'CQ-01处罚', 'CQ-02订单', 'CQ-03售后', 'CQ-04资金', 'CQ-05资质', 'CQ-06店铺', 'CQ-07主动', 'CQ-08决议', '核验结论', '否决/待决项']
order = sorted(W.OFF_MIDS, key=lambda m: (0 if EVAL[m][1].startswith('不予') else (1 if '待' in EVAL[m][1] else 2), m))
rows = []
for mid in order:
    v, concl, veto, pending = EVAL[mid]
    items = veto + [f"{c}({v[c]})" for c in pending]
    rows.append([mid, PROF[mid]['name'], W.OFF[mid]['track']] + [v[c] for c in
                ['CQ-01','CQ-02','CQ-03','CQ-04','CQ-05','CQ-06','CQ-07','CQ-08']] +
                [concl, '、'.join(items) if items else '—'])
style_sheet(ws, hdr, rows, [10, 15, 10, 10, 10, 10, 10, 10, 10, 10, 10, 24, 30],
            '朵芽Dooya · Q4清退批次商家清退条件核验总表（基准日2025-11-01，按结论分组）',
            notes=['口径：判定取值=通过/不通过/待清零/待了结/不适用；CQ-07仅主动退出适用、CQ-08仅强制清退适用，对侧为不适用；结论规则见附件03。'])

ws2 = wb.create_sheet('条件命中明细矩阵')
hdr2 = ['商家编码', '商家名称'] + [f'{c}{CQ_NAME[c]}' for c in ['CQ-01','CQ-02','CQ-03','CQ-04','CQ-05','CQ-06','CQ-07','CQ-08']] + ['不通过项数', '待清零/了结项数']
rows2 = []
for mid in W.OFF_MIDS:
    v, concl, veto, pending = EVAL[mid]
    nv = sum(1 for c in v if v[c] == '不通过')
    npend = len(pending)
    rows2.append([mid, PROF[mid]['name']] + [v[c] for c in
                 ['CQ-01','CQ-02','CQ-03','CQ-04','CQ-05','CQ-06','CQ-07','CQ-08']] + [nv, npend])
style_sheet(ws2, hdr2, rows2, [10, 15] + [11]*8 + [11, 15],
            '朵芽Dooya · CQ-01~08逐商家判定矩阵（8家全量）',
            notes=['口径：矩阵行为判定结果原文；不通过项数=硬性条件不通过条数（决定否决）；待清零/了结项数=CQ-02/03/04未达标条数。'])

ws3 = wb.create_sheet('状态快照引用')
hdr3 = ['商家编码', '商家名称', '违规积分', '在办案件', '未结订单数', '未结金额USD', '未完结售后', '保证金USD', '结算状态', '资质天数', '店铺状态', 'L2次数', '扣款争议', '应收款项']
rows3 = []
for mid in W.OFF_MIDS:
    s = W.CQ_SNAP[mid]
    rows3.append([mid, s['name'], s['points'], s['open_cases'], s['unsettled_n'], s['unsettled_amt'],
                  s['af_n'], s['deposit'], s['settle'], s['qual_d'], s['status'], s['l2_12'],
                  s['fee_dispute'], s['recv_owed']])
style_sheet(ws3, hdr3, rows3, [10, 15, 9, 9, 10, 13, 10, 10, 20, 9, 9, 8, 9, 10],
            '朵芽Dooya · CQ判定引用状态快照（基准日2025-11-01）',
            notes=['口径：本表为附件02快照关键字段摘录，供核验追溯；未结订单口径=UN-01~04。'])

ws4 = wb.create_sheet('结论与建议')
from collections import Counter
concl_c = Counter(EVAL[m][1] for m in W.OFF_MIDS)
pend_list = [m for m in W.OFF_MIDS if EVAL[m][1].startswith('待')]
veto_list = [m for m in W.OFF_MIDS if EVAL[m][1].startswith('不予')]
pass_list = [m for m in W.OFF_MIDS if EVAL[m][1].startswith('通过')]
ins = [
    ['核验范围', 'Q4清退批次8家商家全量（主动退出4家+强制清退4家），基准日2025-11-01'],
    ['结论分布', f"通过·可进入清算测算{len(pass_list)}家；待清零/待了结·复核后进入清算{len(pend_list)}家；不予进入清算（否决）{len(veto_list)}家"],
    ['待清零/了结组', '、'.join(f"{m}{PROF[m]['name']}" for m in pend_list) + '——CQ-02未结订单与CQ-03未完结售后待清零（M-1010另有CQ-04账务待了结：在途结算占比>30%），清零/了结复核后方可进入清算测算'],
    ['否决组', '、'.join(f"{m}{PROF[m]['name']}" for m in veto_list) + '——M-1023小熊日记不通过CQ-01（积分45+在办案件1）/CQ-04（提现冻结）/CQ-05（资质过期-5天）/CQ-06（店铺冻结）4项；M-1014童趣世界不通过CQ-01（积分40）；M-1020康护康不通过CQ-01（积分35）+CQ-04（未决扣款争议1笔$1,500）'],
    ['通过组', '、'.join(f"{m}{PROF[m]['name']}" for m in pass_list) + '——本基准日无商家全条件通过，符合清退程序初期特征'],
    ['结构性发现', '①清退不是退出通道：8家均未达清算条件，4家主动退出待订单售后清零、4家强制清退中3家存在否决项须先了结处罚/资金/状态；②M-1010履约财务失控但合规记录干净（积分10、无违规史），仅差清零与账务了结即可进入清算，为强制清退中最接近完成者；③店铺状态边界：清库/限流不阻断清退流程（CQ-06仅冻结否决），冻结店铺（M-1023）须先解冻或转冻结清算通道'],
    ['后续动作', '待清零组：按UN口径推进订单完结与售后了结，清零后5个工作日内复核CQ-02/03/04；否决组：M-1023解冻+处罚了结+资质续期后重新核验、M-1014/M-1020积分降档与争议了结后重新核验；复核通过后进入清算测算环节'],
]
style_sheet(ws4, ['项目', '内容'], ins, [16, 120],
            '朵芽Dooya · 清退条件核验结论与建议（分析结论）',
            notes=['口径说明：所有判定可由附件01~04按CQ-01~08独立复算；待清零/了结不等于否决，复核后可重进流程。'])
wb.save(os.path.join(DEL, 'Q4清退批次商家清退条件核验报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    eval={mid: dict(verdicts=EVAL[mid][0], concl=EVAL[mid][1],
                    veto=EVAL[mid][2], pending=EVAL[mid][3]) for mid in W.OFF_MIDS},
    counts=dict(total=8,
                pass_n=len(pass_list), pend_n=len(pend_list), veto_n=len(veto_list),
                veto_detail={m: EVAL[m][2] for m in veto_list},
                pend_detail={m: EVAL[m][3] for m in pend_list}),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
for mid in W.OFF_MIDS:
    v, concl, veto, pending = EVAL[mid]
    print(mid, PROF[mid]['name'], concl, '| veto:', veto, '| pending:', pending)
