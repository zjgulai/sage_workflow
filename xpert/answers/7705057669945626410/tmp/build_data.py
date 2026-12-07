#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057669945626410 · 商家清退工作流/计算商家待结款项（B4）
场景：朵芽母婴跨境平台 Dooya，Q4商家清退批次QB-2025-EXIT清算测算阶段，
基准日 2025-11-01。清算范围=进入清算测算的5家商家（主动退出4家+M-1010），
排除3家（M-1023/M-1014/M-1020）不在本次清算范围。按待结款项规则计算
A类应付待结/B类扣款冲回/保证金抵扣返还/现金净额，输出
《Q4清退批次商家待结款项清算测算表》。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave67_common.py（ORDERS/SETTLE/PENALTIES/LOGI_COMP/DISPUTES/COMM/CLEAR_CALC）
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
FIN = W.FINALISTS            # 清算范围5家
EXC = W.EXCLUDED             # 排除3家
SETTLE = W.SETTLE
COMM = W.COMM
ASOF = W.ASOF.isoformat()

def net(o):
    return round(o['amt'] * (1 - COMM[o['mid']] - W.FEE), 2)

# ============ 附件01 清算范围商家名单与费率 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清算范围商家'
hdr = ['商家编码', '商家名称', '主营类目', '清退类型', '交易佣金率', '交易手续费率', '保证金余额USD', '清算单编号', '清算基准日', '是否本次清算范围']
rows = []
calc_map = {r['mid']: r for r in W.CLEAR_CALC}
for mid in W.OFF_MIDS:
    p = PROF[mid]
    in_scope = mid in FIN
    rows.append([mid, p['name'], p['category'], W.OFF[mid]['track'], COMM[mid], W.FEE,
                 p['dep'], calc_map[mid]['cid'] if in_scope else '—（排除组不出具）',
                 ASOF, '是' if in_scope else '否·维持排除待了结后重测'])
style_sheet(ws, hdr, rows, [10, 15, 12, 10, 11, 12, 13, 20, 11, 26],
            '朵芽Dooya · 附件01 Q4清退批次清算范围商家名单与费率（基准日2025-11-01）',
            notes=['口径说明：①清算范围=5家进入清算测算商家（主动退出4家+M-1010强制清退），维持排除3家不在本次清算范围；②交易佣金率按一级类目费率表取值（见字段说明）；③交易手续费率=1%平台交易服务费；④保证金余额=商家账户实缴可用余额USD；⑤订单净额=订单金额×(1−佣金率−手续费率)，四舍五入保留2位。'])
wb.save(os.path.join(ATT, '附件01_清算范围商家名单与费率.xlsx'))

# ============ 附件02 清算范围订单明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单号', '商家编码', '商家名称', '下单日期', '发货日期', '妥投日期', '订单状态', '售后状态', '结算状态', '订单金额USD', '商品件数']
rows = []
for o in W.ORDERS:
    if o['mid'] not in FIN:
        continue
    rows.append([o['no'], o['mid'], PROF[o['mid']]['name'],
                 o['odate'].isoformat() if o['odate'] else '',
                 o['ship'].isoformat() if o['ship'] else '',
                 o['del_date'].isoformat() if o['del_date'] else '',
                 o['ostatus'], o['astatus'], o['sstatus'], o['amt'], o['qty']])
style_sheet(ws, hdr, rows, [14, 10, 16, 11, 11, 11, 12, 10, 12, 13, 9],
            f'朵芽Dooya · 附件02 清算范围5家商家订单明细（{len(rows)}笔，基准日{ASOF}）',
            notes=['口径说明：①本表为清算范围5家全部订单（含已结算/待结算/冻结/未妥投各类），排除3家订单不在本表；②订单净额=订单金额×(1−该商家佣金率−1%手续费)，佣金率见附件01；③结算状态口径：已结算/待结算/延期待结算/结算冻结/售后冻结/未妥投；④售后状态：无/已退款/已关闭/退货中/退款审核中/售后处理中/纠纷处理中。'])
wb.save(os.path.join(ATT, '附件02_清算范围订单明细.xlsx'))

# ============ 附件03 待结款项计算规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待结款项计算规则'
hdr = ['规则编号', '计算项', '口径定义', '判定/取数条件', '数据来源', '备注']
rules = [
    ('JS-01', '订单净额', '净额=订单金额USD×(1−交易佣金率−交易手续费率1%)，每笔保留2位小数后汇总', '佣金率按商家一级类目费率（附件01）', '附件01费率+附件02订单金额', '手续费率固定1%'),
    ('JS-02', 'A类·应付待结款项', '结算状态∈{待结算,延期待结算} 且 售后状态∈{无,已关闭} 的订单净额合计', '两条件同时满足才计入A类', '附件02结算状态+售后状态', 'A类为应付商家现金来源'),
    ('JS-03', '退款冲回', '已结算订单中售后状态=已退款的订单净额合计（clawback）', '结算状态=已结算 且 售后状态=已退款', '附件02结算+售后状态', '计入B类扣款'),
    ('JS-04', 'B类·扣款合计', 'B=已生效扣款（罚款+物流赔付+服务费欠费）+退款冲回', '罚款/赔付单状态=已生效才计入；申诉复核中不计入（或有）', '附件04扣款台账+附件02订单', 'B类先由保证金抵扣'),
    ('JS-05', 'D类·结算冻结', '结算状态=结算冻结订单净额合计（或有，不计入现金）', '结算状态=结算冻结', '附件02结算状态', '冻结解除后重测'),
    ('JS-06', 'E类·售后冻结', '结算状态=售后冻结订单金额合计（或有，按订单金额口径）', '结算状态=售后冻结', '附件02结算状态', '售后了结后按净额重测'),
    ('JS-07', 'U类·未妥投', '结算状态=未妥投订单笔数与订单金额合计（在途，不计入现金）', '结算状态=未妥投', '附件02结算状态', '妥投并结算后转入A类'),
    ('JS-08', '保证金抵扣与返还', '保证金余额G先抵扣B类：抵扣额=min(G,B)，B余额=B−抵扣额；返还额=G−抵扣额', '抵扣顺序=先B类后返还', '附件01保证金余额', '返还额随清算单支付'),
    ('JS-09', '现金净额与结论', '现金净额=cash=max(A−B余额,0)；cash≥0→应付商家；cash<0→商家应补缴=−(A−B余额)，cash=0', 'B余额=B−保证金抵扣额', 'JS-02/04/08推导', '应补缴商家须在15日内缴清'),
    ('JS-10', '清算净额', '清算净额=现金净额+保证金返还额（商家最终可获/应补金额口径）', '与已出具清算单核对一致', 'JS-09+JS-08', '异议未决项不改变测算口径'),
    ('JS-11', '争议处理', '申诉复核中的扣款（如知识产权罚款申诉）不计入已生效扣款，仅作或有披露', '扣款单状态=申诉复核中', '附件04争议记录', '争议成立/驳回后重测'),
]
style_sheet(ws, hdr, rules, [9, 18, 56, 44, 24, 30],
            '朵芽Dooya · 附件03 商家待结款项计算规则 JS-01~JS-11（唯一计算依据）',
            notes=['口径说明：①基准日=2025-11-01；②A/B为计入现金口径，D/E/U为或有/在途口径不计入现金但须披露；③净额逐笔计算保留2位小数再汇总（与订单流水一致）；④本次清算范围5家商家全部B≤保证金余额，B余额=0、现金净额=A类；⑤维持排除3家不在本次清算范围，其待结款项待了结后重测。'])
ws2 = wb.create_sheet('计算示例')
hdr2 = ['项目', '公式/口径', '示例（M-1015小鹿妈妈）']
rows2 = [
    ('订单净额', '金额×(1−佣金率−1%)', '订单金额$100、佣金率12% → 净额=$100×(1−0.12−0.01)=$87.00'),
    ('A类汇总', 'Σ净额(待结算/延期待结算 且 售后无/已关闭)', '61笔 → A=$2,492.57'),
    ('退款冲回', 'Σ净额(已结算 且 售后已退款)', 'claw=$223.67'),
    ('B类', '已生效扣款+退款冲回', 'B=$0+$223.67=$223.67'),
    ('保证金抵扣', '抵扣=min(G,B)；返还=G−抵扣', 'G=$339→抵扣$223.67、返还$115.33、B余额=$0'),
    ('现金净额', 'max(A−B余额,0)', 'cash=$2,492.57（应付商家）'),
    ('清算净额', 'cash+保证金返还', '$2,492.57+$115.33=$2,607.90'),
]
style_sheet(ws2, hdr2, rows2, [16, 52, 60], '朵芽Dooya · 附件03 计算示例', notes=None)
wb.save(os.path.join(ATT, '附件03_待结款项计算规则.xlsx'))

# ============ 附件04 扣款台账与争议记录 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '扣款台账'
hdr = ['单据编号', '商家编码', '商家名称', '扣款类型', '金额USD', '发生日期', '状态', '计入口径说明']
rows = []
for p in W.PENALTIES + [dict(pid=c['lid'], mid=c['mid'], amt=c['amt'], date=c['date'], reason=c['reason'], vtype='物流赔付', status='已生效') for c in W.LOGI_COMP]:
    if p['mid'] not in FIN:
        continue
    rows.append([p['pid'], p['mid'], PROF[p['mid']]['name'], p.get('vtype', ''), p['amt'], p['date'], p['status'],
                 '计入B类' if p['status'] == '已生效' else '不计入（或有）'])
# SV 欠费也在 PENALTIES 内
rows.sort(key=lambda r: (r[1], r[5]))
style_sheet(ws, hdr, rows, [14, 10, 15, 12, 11, 11, 10, 16],
            '朵芽Dooya · 附件04A 清算范围商家扣款台账（罚款/赔付/欠费）',
            notes=['口径说明：①仅列示清算范围5家商家的扣款单据；②状态=已生效计入B类扣款，申诉复核中不计入仅作或有披露；③退款冲回不在本表，由订单明细按JS-03规则计算；④排除3家扣款记录不在本次清算范围。'])
ws2 = wb.create_sheet('争议记录')
hdr2 = ['争议编号', '商家编码', '商家名称', '关联单据', '争议金额USD', '状态', '对清算影响']
rows2 = [
    ['OBJ-2025-01', 'M-1019', PROF['M-1019']['name'], 'JS-2025-31清算单·佣金扣减项', 493.04, '已了结',
     '2025-11-08提出佣金扣减异议→2025-11-12双方书面确权了结；异议已了结不影响本次清算测算口径'],
    ['OBJ-2025-02', 'M-1028', PROF['M-1028']['name'], 'JS-2025-33清算单·保证金扣减项', 442.87, '未决',
     '2025-11-07对保证金扣减项提出异议，复核超10日未了结；异议未决不改变测算口径，异议了结前该笔支付暂缓'],
    ['DSP-2025-07', 'M-1020', PROF['M-1020']['name'], 'PF-2025-308知识产权罚款', 1500.00, '复核中',
     '排除组商家，不在本次清算范围；仅作批次风险提示'],
]
style_sheet(ws2, hdr2, rows2, [13, 10, 15, 30, 12, 10, 55],
            '朵芽Dooya · 附件04B 扣款争议记录（含排除组提示）',
            notes=['口径说明：①清算范围5家无未决扣款争议；M-1028对清算单JS-2025-33保证金扣减项异议未决（OBJ-2025-02）、M-1019佣金扣减异议已了结（OBJ-2025-01），均不改变本次清算测算口径；②排除组M-1020存在申诉复核中罚款$1,500（或有），待争议了结后该商家重新测算时按JS-11处理；③争议未决不改变本次清算测算口径。'])
wb.save(os.path.join(ATT, '附件04_扣款台账与争议记录.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '待结款项测算总表'
hdr = ['商家编码', '商家名称', '清退类型', '佣金率', 'A类应付待结USD', 'A类笔数', 'A类GMVUSD',
       '退款冲回USD', '已生效扣款USD', 'B类扣款合计USD', '保证金余额USD', '保证金抵扣USD',
       '保证金返还USD', 'B类余额USD', '现金净额USD', '清算净额USD', '清算结论', '异议状态']
rows = []
tot = dict(A=0, n=0, gmv=0, claw=0, pen=0, B=0, G=0, used=0, ref=0, Brem=0, cash=0, net=0)
for mid in FIN:
    s = SETTLE[mid]; p = PROF[mid]; r = calc_map[mid]
    net_amt_total = round(s['cash'] + s['dep_refund'], 2)
    rows.append([mid, p['name'], W.OFF[mid]['track'], COMM[mid], s['A'], s['n_pay'], s['gmv_pay'],
                 s['claw'], s['pen'], s['B'], s['dep'], s['dep_used'], s['dep_refund'], s['B_rem'],
                 s['cash'], net_amt_total, '应付商家' if s['cash'] > 0 else ('商家应补缴' if s['recv'] > 0 else '无应付'),
                 r['obj']])
    tot['A'] += s['A']; tot['n'] += s['n_pay']; tot['gmv'] += s['gmv_pay']
    tot['claw'] += s['claw']; tot['pen'] += s['pen']; tot['B'] += s['B']; tot['G'] += s['dep']
    tot['used'] += s['dep_used']; tot['ref'] += s['dep_refund']; tot['Brem'] += s['B_rem']
    tot['cash'] += s['cash']; tot['net'] += net_amt_total
rows.append(['合计', '—', '—', '—', round(tot['A'],2), tot['n'], round(tot['gmv'],2),
             round(tot['claw'],2), round(tot['pen'],2), round(tot['B'],2), round(tot['G'],2),
             round(tot['used'],2), round(tot['ref'],2), round(tot['Brem'],2), round(tot['cash'],2),
             round(tot['net'],2), '—', '—'])
style_sheet(ws, hdr, rows, [10, 14, 10, 8, 14, 9, 13, 13, 13, 13, 12, 12, 13, 11, 13, 13, 12, 11],
            '朵芽Dooya · Q4清退批次商家待结款项清算测算总表（基准日2025-11-01，清算范围5家）',
            notes=['口径：A类=应付待结款项(待结算/延期待结算且售后无/已关闭订单净额)；B类=已生效扣款+退款冲回；保证金先抵扣B类余额再返还；现金净额=max(A−B余额,0)；清算净额=现金净额+保证金返还；异议状态取自清算单台账。'])

ws2 = wb.create_sheet('订单分类汇总')
hdr2 = ['商家编码', '商家名称', 'A类应付笔数', 'A类应付净额USD', 'D类结算冻结笔数', 'D类冻结净额USD',
        'E类售后冻结笔数', 'E类冻结金额USD', 'U类未妥投笔数', 'U类未妥投金额USD', '订单总数']
rows2 = []
for mid in FIN:
    s = SETTLE[mid]; p = PROF[mid]
    ords = [o for o in W.ORDERS if o['mid'] == mid]
    d_n = sum(1 for o in ords if o['sstatus'] == '结算冻结')
    d_amt = round(sum(net(o) for o in ords if o['sstatus'] == '结算冻结'), 2)
    e_n = sum(1 for o in ords if o['sstatus'] == '售后冻结')
    e_amt = round(sum(o['amt'] for o in ords if o['sstatus'] == '售后冻结'), 2)
    u_n = s['undel_n']; u_amt = s['undel_amt']
    rows2.append([mid, p['name'], s['n_pay'], s['A'], d_n, d_amt, e_n, e_amt, u_n, u_amt, len(ords)])
style_sheet(ws2, hdr2, rows2, [10, 14, 12, 14, 14, 14, 14, 14, 12, 15, 10],
            '朵芽Dooya · 订单分类汇总（A计入现金/D/E/U为或有在途口径）',
            notes=['口径：A类笔数/净额与测算总表一致；D类=结算状态结算冻结(净额口径)；E类=售后冻结(订单金额口径)；U类=未妥投(订单金额口径)；D/E/U不计入现金净额，解除后按对应口径重测。'])

ws3 = wb.create_sheet('扣款与冲回明细')
hdr3 = ['商家编码', '商家名称', '退款冲回USD', '已生效罚款/赔付USD', 'B类扣款合计USD', '保证金抵扣USD', '保证金返还USD', '扣款单据明细']
rows3 = []
for mid in FIN:
    s = SETTLE[mid]; p = PROF[mid]
    docs = '、'.join(f"{x.get('pid', x.get('lid'))}(${x['amt']:,.0f}{x.get('reason','')[:12]})"
                    for x in W.PENALTIES + W.LOGI_COMP
                    if x['mid'] == mid and x.get('status', '已生效') == '已生效') or '无已生效扣款单据'
    rows3.append([mid, p['name'], s['claw'], s['pen'], s['B'], s['dep_used'], s['dep_refund'], docs])
style_sheet(ws3, hdr3, rows3, [10, 14, 13, 16, 14, 12, 13, 70],
            '朵芽Dooya · 扣款与退款冲回明细（B类构成）',
            notes=['口径：退款冲回=已结算订单售后已退款净额(JS-03)；已生效扣款=罚款/物流赔付/服务费欠费中状态=已生效单据(JS-04)；申诉复核中单据不计入。'])

ws4 = wb.create_sheet('结论与勾稽')
ins = [
    ['测算范围', 'Q4清退批次清算范围5家商家（主动退出4家+M-1010强制清退），基准日2025-11-01；维持排除3家（M-1023/M-1014/M-1020）不在本次清算范围'],
    ['A类应付待结合计', f"${tot['A']:,.2f}（{tot['n']}笔，订单GMV ${tot['gmv']:,.2f}）——全部为应付商家现金来源"],
    ['B类扣款合计', f"${tot['B']:,.2f}（退款冲回${tot['claw']:,.2f}+已生效扣款${tot['pen']:,.2f}）——全部由保证金抵扣，B类余额=0"],
    ['保证金', f"余额合计${tot['G']:,.2f}，抵扣${tot['used']:,.2f}，返还${tot['ref']:,.2f}"],
    ['现金净额合计', f"${tot['cash']:,.2f}——5家全部为应付商家，无商家应补缴"],
    ['清算净额合计', f"${tot['net']:,.2f}（=现金净额+保证金返还），与已出具清算单JS-2025-30~34逐家勾稽一致"],
    ['或有/在途披露', f"D类结算冻结$0；E类售后冻结${sum(s['E'] for s in (SETTLE[m] for m in FIN)):.2f}；U类未妥投{sum(SETTLE[m]['undel_n'] for m in FIN)}笔/${sum(SETTLE[m]['undel_amt'] for m in FIN):.2f}——均不计入现金，了结后重测"],
    ['勾稽关系', '①A类净额=Σ订单净额(待结算/延期待结算且售后无/已关闭)；②B类=已生效扣款+已结算已退款冲回；③现金净额=max(A−B余额,0)；④清算净额=现金净额+保证金返还；⑤清算单净额=现金净额+返还（M-1028异议未决不改变测算口径）'],
    ['异议提示', 'M-1028安睡小熊对清算单JS-2025-33保证金扣减项异议未决（OBJ-2025-02），异议了结前该笔支付暂缓；M-1019异议已了结不影响测算'],
    ['边界说明', '①申诉复核中罚款不计入B类（排除组M-1020的$1,500仅或有披露）；②E类按订单金额口径、U类在途不计现金；③维持排除3家的应补缴测算（M-1023/M-1014）待了结后另行重测'],
]
style_sheet(ws4, ['项目', '内容'], ins, [20, 130],
            '朵芽Dooya · 待结款项清算测算结论与勾稽（分析结论）',
            notes=['口径说明：所有金额可由附件01~04按JS-01~11规则独立复算；清算净额与清算单台账逐家核对。'])
wb.save(os.path.join(DEL, 'Q4清退批次商家待结款项清算测算表.xlsx'))

# ============ derived.json ============
json.dump(dict(
    totals=dict(A=round(tot['A'],2), n=tot['n'], gmv=round(tot['gmv'],2),
                claw=round(tot['claw'],2), pen=round(tot['pen'],2), B=round(tot['B'],2),
                G=round(tot['G'],2), used=round(tot['used'],2), ref=round(tot['ref'],2),
                Brem=round(tot['Brem'],2), cash=round(tot['cash'],2), net=round(tot['net'],2)),
    per={m: dict(A=SETTLE[m]['A'], n=SETTLE[m]['n_pay'], claw=SETTLE[m]['claw'], pen=SETTLE[m]['pen'],
                 B=SETTLE[m]['B'], dep=SETTLE[m]['dep'], used=SETTLE[m]['dep_used'],
                 ref=SETTLE[m]['dep_refund'], Brem=SETTLE[m]['B_rem'], cash=SETTLE[m]['cash'],
                 net=round(SETTLE[m]['cash']+SETTLE[m]['dep_refund'],2),
                 D=SETTLE[m]['D'], E=SETTLE[m]['E'], undel_n=SETTLE[m]['undel_n'],
                 undel_amt=SETTLE[m]['undel_amt'], obj=calc_map[m]['obj']) for m in FIN},
    order_n=sum(1 for o in W.ORDERS if o['mid'] in FIN),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('totals:', {k: round(v,2) if isinstance(v,float) else v for k,v in tot.items()})
for m in FIN:
    s = SETTLE[m]
    print(m, PROF[m]['name'], 'A=',s['A'],'B=',s['B'],'cash=',s['cash'],'net=',round(s['cash']+s['dep_refund'],2))
