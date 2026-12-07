#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056491305668378 · 商家清退工作流/识别商家未结订单（B4）
场景：朵芽母婴跨境平台 Dooya，Q4商家清退专项批次 QB-2025-EXIT（8家），
基准日 2025-11-01。清退工作组须在冻结结算前完成未结订单盘点，
按 UN-01~04 判定规则识别全部未结订单并输出分类统计。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave67_common.py（订单宇宙+UN判定）。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave67_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

UN_NAME = {'UN-01': '物流未完结', 'UN-02': '退货退款进行中', 'UN-03': '售后纠纷介入处理中', 'UN-04': '退货窗口未关闭'}
PROF = W.PROF

# ============ 附件01 清退商家名单与管控节点 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '清退商家名单'
hdr = ['商家编码', '商家名称', '主营类目', '商家层级', '清退类型', '清退节点日期', '停单日', '管控动作', '清退文书编号']
rows = []
for mid in W.OFF_MIDS:
    p = PROF[mid]; o = W.OFF[mid]
    if o['track'] == '主动退出':
        node = f"退出申请 {o['apply']}"
        ctrl = f"申请受理，{o['notice']}，{o['stop']}起停止接单，履约继续"
    else:
        node = f"清退决议 {o['decide']}"
        if mid == 'M-1023':
            ctrl = '处罚冻结店铺（2025-10-12起停售+提现冻结），公告送达后进入清退流程'
        else:
            ctrl = f"{o['notice']}，{o['stop']}起停止接单，履约继续"
    rows.append([mid, p['name'], p['category'], p['tier'], o['track'], node, o['stop'], ctrl, o['doc']])
style_sheet(ws, hdr, rows, [10, 18, 12, 8, 10, 20, 11, 60, 14],
            '朵芽Dooya · 附件01 Q4清退批次商家名单与管控节点（批次 QB-2025-EXIT）',
            notes=['口径说明：①本批次8家商家：主动退出4家（申请后停单履约继续）、强制清退4家（风控委员会决议后停单履约继续）；②停单日=平台停止接收新订单之日，此前已成交订单继续履约；③M-1023小熊日记因处罚于2025-10-12冻结店铺（停售+提现冻结），早于清退决议；④清退文书编号：主动退出=SQ系列申请书编号，强制清退=JY系列清退决议编号。'])
# CQ-01~04 清退条件核验口径：rubric9/golden 勾稽提示引用 CQ-02/CQ-03，
# 原附件未定义编号，盲答无法引用——补入附件01第二个sheet（repair_04 FIX-附件缺数据）
ws2 = wb.create_sheet('清退条件核验口径')
hdr2 = ['核验编号', '核验项', '判定口径', '与本报告的勾稽关系']
rows2 = [
    ['CQ-01', '停单与新单冻结', '停单日起无新成交订单；已成交订单继续履约至完结', '附件01停单日/管控动作列为背景核验，本报告不展开'],
    ['CQ-02', '未结订单清零', '未结订单数=0（UN-01~04任一命中即未结）', '本报告未结订单识别总表945笔→清零后方可进入清算'],
    ['CQ-03', '未完结售后清零', '未完结售后单数=0（售后状态∈{退货中,退款审核中,售后处理中,纠纷处理中}）', '本报告UN-02/UN-03命中项次26项次→售后了结后方可通过核验'],
    ['CQ-04', '待结款项清算', '未结金额完成清算（多退少补）后方可放款/解冻', '本报告未结金额合计$63,607.09为清算输入；M-1023资金解冻为并行前置'],
]
style_sheet(ws2, hdr2, rows2, [10, 18, 52, 44],
            '朵芽Dooya · 附件01 清退条件核验口径（CQ，清退批次 QB-2025-EXIT）',
            notes=['口径说明：①CQ-01~04为本批次清退条件核验项，清退专员提交的《未结订单识别报告》是CQ-02/CQ-03的直接输入；②CQ-02以未结订单数=0判定（口径=附件03 UN-01~04命中订单），CQ-03以未完结售后单数=0判定（售后状态∈{退货中,退款审核中,售后处理中,纠纷处理中}）。'])
wb.save(os.path.join(ATT, '附件01_清退商家名单与管控节点.xlsx'))

# ============ 附件02 清退商家订单明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单号', '商家编码', '商家名称', '下单日期', '发货日期', '妥投日期', '订单状态', '售后状态', '结算状态', '订单金额USD', '商品件数']
rows = W.order_rows()
style_sheet(ws, hdr, rows, [14, 10, 18, 11, 11, 11, 12, 10, 12, 13, 9],
            f'朵芽Dooya · 附件02 清退批次商家订单明细（下单日≥2025-09-20，{len(rows)}笔）',
            notes=['口径说明：①导出范围=8家清退商家2025-09-20~停单日全部成交订单（更早订单均已完结不进入盘点）；②下单/发货/妥投日期格式YYYY-MM-DD，空=未发生；③订单状态取值见附件04字段字典；④售后状态=无/退货中/退款审核中/售后处理中/纠纷处理中/已退款/已关闭；⑤结算状态=未妥投/售后冻结/已结算/待结算/延期待结算/结算冻结，本任务判定未结订单以UN-01~04规则为准（见附件03），结算状态列供交叉参考。'])
wb.save(os.path.join(ATT, '附件02_清退商家订单明细.xlsx'))

# ============ 附件03 未结订单判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '未结订单判定规则'
hdr = ['规则编号', '判定类别', '判定条件', '判定口径', '数据来源', '命中说明要求']
rules = [
    ('UN-01', '物流未完结', '妥投日期为空', '订单未妥投：状态∈{待发货,运输中,派送中,拒收处理中,丢件理赔中,破损理赔中}', '附件02妥投日期/订单状态', '标注当前订单状态'),
    ('UN-02', '退货退款进行中', '售后状态∈{退货中,退款审核中}', '退货或退款流程未完结', '附件02售后状态', '标注售后状态'),
    ('UN-03', '售后纠纷介入处理中', '售后状态∈{售后处理中,纠纷处理中}', '平台介入/纠纷/投诉处理未完结', '附件02售后状态', '标注售后状态'),
    ('UN-04', '退货窗口未关闭', '已妥投 且 基准日−妥投日≤15天（含）', '妥投后15天退货/换货窗口内，订单未达完结条件', '附件02妥投日期', '给出妥投日与距基准天数'),
]
style_sheet(ws, hdr, rules, [9, 16, 40, 52, 16, 24],
            '朵芽Dooya · 附件03 未结订单判定规则 UN-01~UN-04（唯一判定依据）',
            notes=['口径说明：①判定基准日=2025-11-01；②一笔订单可同时命中多条规则，按命中规则编号并列列示；③已结订单=未命中UN-01~04任一规则（已妥投、退货窗口已关闭、无未完结售后/纠纷）；④售后状态=已退款/已关闭视为售后已完结，不触发UN-02/03；⑤UN-04窗口=妥投日起15天（含当日），妥投日2025-10-17（距基准15天）命中、2025-10-16（16天）不命中。'])
ws2 = wb.create_sheet('判定示例')
hdr2 = ['场景', '妥投日期', '订单状态', '售后状态', '判定结果', '说明']
rows2 = [
    ('已妥投+窗口内', '2025-10-25', '已妥投', '无', '未结订单', '命中UN-04（窗口未关闭）'),
    ('已妥投+窗口外', '2025-10-10', '已完成', '无', '已结订单', '窗口已关闭且无售后'),
    ('运输中', '', '运输中', '无', '未结订单', '命中UN-01'),
    ('退货中', '2025-10-20', '退货中', '退货中', '未结订单', '命中UN-02+UN-04'),
    ('纠纷处理中', '2025-10-15', '纠纷处理中', '纠纷处理中', '未结订单', '命中UN-03（妥投10-15距基准17天，窗口已关，不命中UN-04）'),
    ('已退款', '2025-10-20', '已妥投', '已退款', '未结订单', '售后已完结不触发UN-02/03，但命中UN-04'),
    ('已退款+窗口外', '2025-10-05', '已妥投', '已退款', '已结订单', '售后完结+窗口关闭'),
]
style_sheet(ws2, hdr2, rows2, [16, 11, 12, 10, 10, 60],
            '朵芽Dooya · 附件03 判定示例（边界口径）', notes=None)
wb.save(os.path.join(ATT, '附件03_未结订单判定规则.xlsx'))

# ============ 附件04 订单字段字典 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '字段字典'
hdr = ['字段', '取值', '说明']
rows = [
    ('订单号', 'DY-2025-XXXXXX', '平台订单唯一号，按下单时间排序'),
    ('下单日期', 'YYYY-MM-DD', '买家下单日'),
    ('发货日期', 'YYYY-MM-DD/空', '商家出库日；空=未发货'),
    ('妥投日期', 'YYYY-MM-DD/空', '物流妥投签收日；空=未妥投'),
    ('订单状态', '待发货/运输中/派送中/已妥投/已完成/拒收处理中/丢件理赔中/破损理赔中/退货中/售后处理中/纠纷处理中',
     'OMS订单状态：已完成=妥投且退货窗口关闭且无未完结售后；已妥投=已签收但窗口未关或售后刚完结；退货中/售后处理中/纠纷处理中=售后流程态'),
    ('售后状态', '无/退货中/退款审核中/售后处理中/纠纷处理中/已退款/已关闭',
     '售后子状态：退货中=买家已寄回/退货流程中；退款审核中=退款申请审核；售后处理中=平台介入处理；纠纷处理中=支付纠纷/投诉；已退款=退款已完成；已关闭=售后已完结无退款'),
    ('结算状态', '未妥投/售后冻结/已结算/待结算/延期待结算/结算冻结',
     '结算口径（供交叉参考）：结算日=妥投日+15天；正常商家结算日≤10-31→已结算；M-1010账期顺延（≤10-20已结算/10-21~11-01延期待结算/>11-01待结算）；M-1023提现冻结（结算日>10-12→结算冻结）；售后进行中→售后冻结'),
    ('订单金额USD', '数值', '订单成交金额（含件数折算），USD'),
    ('商品件数', '整数', '订单商品件数'),
]
style_sheet(ws, hdr, rows, [14, 60, 90], '朵芽Dooya · 附件04 订单字段字典', notes=None)
wb.save(os.path.join(ATT, '附件04_订单字段字典.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 识别总表
ws = wb.active; ws.title = '未结订单识别总表'
st = W.UN_STATS
hdr = ['商家编码', '商家名称', '清退类型', '订单总数', '已结订单数', '未结订单数', '未结占比', '未结订单金额USD',
       'UN-01物流未完结', 'UN-02退货退款中', 'UN-03售后纠纷中', 'UN-04窗口未关闭', '清零缺口说明']
rows = []
for mid in W.OFF_MIDS:
    s = st[mid]; p = PROF[mid]
    rows.append([mid, p['name'], W.OFF[mid]['track'], s['total'], s['settled_n'], s['un_n'],
                 f"{s['un_n']/s['total']*100:.1f}%", s['un_amt'],
                 s['cat']['UN-01'], s['cat']['UN-02'], s['cat']['UN-03'], s['cat']['UN-04'],
                 f"未结{s['un_n']}单/${s['un_amt']:,.2f}待清零"])
style_sheet(ws, hdr, rows, [10, 16, 10, 9, 11, 10, 9, 15, 13, 12, 12, 12, 30],
            '朵芽Dooya · Q4清退批次未结订单识别总表（基准日2025-11-01，按未结订单数降序口径）',
            notes=['口径：未结订单=命中UN-01~04任一规则；未结占比=未结订单数÷该商家导出订单总数；UN-01~04列为命中项次（一单可多规则命中）；清零缺口=该商家未结订单须全部完结后方可进入清算。'])
rows_sorted = sorted(rows, key=lambda r: -r[5])
# 重写为降序
ws.delete_rows(4, len(rows))
for i, r in enumerate(rows_sorted):
    for j, v in enumerate(r, 1):
        ws.cell(4 + i, j, v)

# Sheet2 未结订单明细
ws2 = wb.create_sheet('未结订单明细')
hdr2 = ['订单号', '商家编码', '商家名称', '下单日期', '发货日期', '妥投日期', '订单状态', '售后状态', '订单金额USD', '命中规则', '命中说明']
rows2 = []
for o in W.ORDERS:
    h = W.un_hits(o)
    if not h:
        continue
    notes = []
    if 'UN-01' in h:
        notes.append(f"妥投为空（{o['ostatus']}）")
    if 'UN-02' in h:
        notes.append(f"售后={o['astatus']}")
    if 'UN-03' in h:
        notes.append(f"售后={o['astatus']}")
    if 'UN-04' in h:
        notes.append(f"妥投{o['del_date'].isoformat()}距基准{(W.ASOF - o['del_date']).days}天≤15")
    rows2.append([o['no'], o['mid'], PROF[o['mid']]['name'], o['odate'].isoformat(),
                  o['ship'].isoformat() if o['ship'] else '', o['del_date'].isoformat() if o['del_date'] else '',
                  o['ostatus'], o['astatus'], o['amt'], '+'.join(h), '；'.join(notes)])
style_sheet(ws2, hdr2, rows2, [14, 10, 16, 11, 11, 11, 12, 10, 13, 14, 50],
            f'朵芽Dooya · 未结订单明细（{len(rows2)}笔，命中UN-01~04）',
            notes=['口径：仅列示命中UN-01~04的未结订单；命中规则可多值并列；已结订单不在本表。'])

# Sheet3 分类统计
ws3 = wb.create_sheet('分类统计')
from collections import Counter
cat_n = Counter(); cat_amt = Counter(); per_mid_n = Counter(); per_mid_amt = Counter()
for o in W.ORDERS:
    h = W.un_hits(o)
    if h:
        for x in h:
            cat_n[x] += 1; cat_amt[x] += o['amt']
        per_mid_n[o['mid']] += 1; per_mid_amt[o['mid']] += o['amt']
hdr3 = ['统计维度', 'UN-01物流未完结', 'UN-02退货退款中', 'UN-03售后纠纷中', 'UN-04窗口未关闭', '合计']
rows3 = [
    ['命中项次（笔·规则次）', cat_n['UN-01'], cat_n['UN-02'], cat_n['UN-03'], cat_n['UN-04'], sum(cat_n.values())],
    ['命中订单金额USD（按规则归集，含多命中重复计）', round(cat_amt['UN-01'], 2), round(cat_amt['UN-02'], 2), round(cat_amt['UN-03'], 2), round(cat_amt['UN-04'], 2), round(sum(cat_amt.values()), 2)],
    ['涉及商家数', len({o['mid'] for o in W.ORDERS if 'UN-01' in W.un_hits(o)}),
     len({o['mid'] for o in W.ORDERS if 'UN-02' in W.un_hits(o)}),
     len({o['mid'] for o in W.ORDERS if 'UN-03' in W.un_hits(o)}),
     len({o['mid'] for o in W.ORDERS if 'UN-04' in W.un_hits(o)}), 8],
]
style_sheet(ws3, hdr3, rows3, [40, 16, 16, 16, 16, 12],
            '朵芽Dooya · 未结订单分类统计（基准日2025-11-01）',
            notes=['口径：命中项次按"订单×规则"计，一笔订单命中多规则则各规则各计1次；金额按规则归集存在多命中重复，与未结订单金额合计口径不同。'])

# Sheet4 结论与勾稽
ws4 = wb.create_sheet('结论与勾稽')
tot = len(W.ORDERS); un_n = len(rows2); un_amt = round(sum(r[8] for r in rows2), 2)
ins = [
    ['盘点范围', f'Q4清退批次8家商家，下单日2025-09-20~各停单日，共{tot}笔订单（附件02全量导出）'],
    ['已结订单', f'{tot - un_n}笔（占{(tot - un_n) / tot * 100:.1f}%，分母={tot}笔导出订单）'],
    ['未结订单', f'{un_n}笔（占{un_n / tot * 100:.1f}%），金额合计${un_amt:,.2f}；命中项次{sum(cat_n.values())}项次（UN-01:{cat_n["UN-01"]}/UN-02:{cat_n["UN-02"]}/UN-03:{cat_n["UN-03"]}/UN-04:{cat_n["UN-04"]}），其中{sum(1 for o in W.ORDERS if len(W.un_hits(o)) > 1)}笔命中多条规则'],
    ['分类结构', 'UN-04退货窗口未关闭命中最多（751项次，占命中项次77.6%），系妥投后15天窗口内订单自然沉淀；UN-01物流未完结191项次（未妥投+物流异常）；UN-02/UN-03售后类26项次'],
    ['商家分布', '未结订单数：M-1020康护康201笔最多、M-1010睡宝贝173笔、M-1014童趣世界156笔、M-1021乐孕孕112笔、M-1019丫丫布艺91笔、M-1028安睡小熊86笔、M-1015小鹿妈妈79笔、M-1023小熊日记47笔（停单最早10-12）'],
    ['清零缺口', '8家商家均存在未结订单，须全部完结（妥投+窗口关闭+售后了结）后方可进入清算环节；M-1023另有结算冻结货款（见结算口径），未结订单清零与资金解冻为两条并行前置'],
    ['勾稽提示', '本表未结订单口径（UN-01~04）与清退条件核验CQ-02/CQ-03口径一致：CQ-02以未结订单数=0判定，CQ-03以未完结售后单数=0判定（售后状态∈退货中/退款审核中/售后处理中/纠纷处理中）'],
    ['边界说明', '①已退款/已关闭售后视为售后完结，不触发UN-02/03，但订单仍可能因UN-04窗口未关计入未结；②妥投日2025-10-16（距基准16天）不命中UN-04、2025-10-17（15天）命中，边界已在附件03示例中声明；③结算状态列为交叉参考，本任务判定不依赖该列'],
]
style_sheet(ws4, ['项目', '内容'], ins, [16, 120],
            '朵芽Dooya · 未结订单识别结论与勾稽（分析结论）',
            notes=['口径说明：所有计数可由附件02订单明细按附件03 UN-01~04独立复算。'])
wb.save(os.path.join(DEL, 'Q4清退商家未结订单识别报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    total=tot, settled=tot - un_n, un_n=un_n, un_amt=un_amt,
    cat=dict(cat_n), cat_amt={k: round(v, 2) for k, v in cat_amt.items()},
    multi_hit=sum(1 for o in W.ORDERS if len(W.un_hits(o)) > 1),
    per_mid={mid: dict(un_n=st[mid]['un_n'], un_amt=st[mid]['un_amt'],
                       total=st[mid]['total'], settled_n=st[mid]['settled_n'],
                       cat=st[mid]['cat'], af_n=st[mid]['af_n']) for mid in W.OFF_MIDS},
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('un:', un_n, 'amt:', un_amt, 'cat:', dict(cat_n))
