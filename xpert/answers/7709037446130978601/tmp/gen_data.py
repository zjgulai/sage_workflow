#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446130978601 评估商家即时履约能力（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby同城即时零售业务，本地供给运营部对12家核心履约商家做即时履约能力三轴评估
# （评估期2026-01-01~01-31，峰值日=01-18年货节大促10:00-12:00两小时窗口，评审会2026-02-05）。
# 三轴：①拣货效率（周明细加权均长）②履约准时率（月按时率）③爆单承压（峰值窗口履约率）。
# 规则体系FC-01~08：口径圈定→三轴得分公式→权重合成→评级矩阵→红线降级→处置决策→复核链。
# 与同s3姊妹题差异化：无参考包；本题为本地即时零售商家履约能力分级评估（拣货时长+准时率+爆单承压）。
# 自包含：规则/商家台账/周明细/峰值明细全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
EVAL_NO = 'FC-EVAL-2026-001'
MEET_DATE = '2026-02-05'          # 供给评审会
EVAL_RANGE = '2026-01-01~2026-01-31'
PEAK_DAY = '2026-01-18'
PEAK_WIN = '10:00-12:00'
W_PICK, W_ONT, W_BURST = 0.40, 0.35, 0.25   # 三轴权重（FC-05）
RL_PICK, RL_ONT, RL_BURST = 14.0, 0.88, 0.75  # 红线（FC-06）
VALID_TO = '2026-05-05'           # 评级有效期（季度复评）

def R1(x):
    return round(x + 1e-9, 1)

def R4(x):
    return round(x + 1e-12, 4)

# ============ 周切片（FC-01）：W3含峰值日01-18 ============
# (周次, 日期范围, 单量占比, 拣货时长系数, 准时率偏移pp)
WEEKS = [
    ('W1', '01-01~01-07', 0.20, 0.95, 0.010),
    ('W2', '01-08~01-14', 0.22, 0.98, 0.008),
    ('W3', '01-15~01-21', 0.33, 1.10, -0.018),
    ('W4', '01-22~01-31', 0.25, 0.97, 0.004),
]
assert abs(sum(w[2] for w in WEEKS) - 1.0) < 1e-9

# ============ 附件02 商家档案与单量台账（M-01~M-12） ============
# (编号, 城市, 门店/仓, 店型, 承诺时效, 上线日期, 月单量, 峰值窗口应履约单量, 峰值窗口按时完成,
#  基准拣货分钟, 基准月准时率, 申报峰值产能单/小时)
MS = [
    ('M-01', '杭州', '武林银泰店',   '门店',   '30分钟达', '2025-06-12', 6200, 320, 306, 6.33, 0.971, 170),
    ('M-02', '杭州', '滨江宝龙前置仓', '前置仓', '30分钟达', '2025-07-03', 5400, 290, 274, 7.71, 0.963, 155),
    ('M-03', '杭州', '西溪印象城店',  '门店',   '45分钟达', '2025-05-28', 4700, 260, 237, 8.80, 0.951, 145),
    ('M-04', '杭州', '临平万宝城店',  '门店',   '45分钟达', '2025-09-15', 3100, 180, 150, 12.46, 0.922, 100),
    ('M-05', '宁波', '天一广场店',   '门店',   '30分钟达', '2025-04-20', 5800, 300, 288, 7.02, 0.968, 160),
    ('M-06', '宁波', '鄞州万达前置仓', '前置仓', '30分钟达', '2025-08-08', 4300, 230, 208, 9.30, 0.947, 125),
    ('M-07', '宁波', '北仑银泰店',   '门店',   '45分钟达', '2025-10-11', 3600, 200, 144, 11.67, 0.936, 120),
    ('M-08', '宁波', '慈溪爱琴海店',  '门店',   '45分钟达', '2025-11-22', 2900, 160, 128, 12.66, 0.875, 90),
    ('M-09', '温州', '万象城店',     '门店',   '30分钟达', '2025-05-16', 4500, 240, 223, 8.11, 0.958, 130),
    ('M-10', '温州', '龙湾万达前置仓', '前置仓', '45分钟达', '2025-09-30', 3800, 210, 189, 10.09, 0.945, 115),
    ('M-11', '温州', '瑞安吾悦店',   '门店',   '45分钟达', '2025-12-05', 3300, 190, 166, 10.68, 0.933, 110),
    ('M-12', '温州', '瓯海银泰店',   '门店',   '45分钟达', '2025-08-19', 3400, 185, 169, 14.34, 0.944, 105),
]
assert len(MS) == 12

# 周明细展开：拣货周时长=基准×周系数（W3峰值周拉长10%）；周准时率=基准+周偏移pp
rows_pick, rows_ont = [], []
for m in MS:
    mid, city, store, mtype, sla, od, tot, due, done, bp, bpr, cap = m
    w_orders = [round(tot * w[2]) for w in WEEKS[:3]]
    w_orders.append(tot - sum(w_orders))
    for (wk, rng, share, kpick, dont), o in zip(WEEKS, w_orders):
        rows_pick.append((mid, store, wk, rng, o, R1(bp * kpick)))
        rate = min(bpr + dont, 0.995)
        rows_ont.append((mid, store, wk, rng, o, round(o * rate)))

# 月度汇总：加权拣货均长、月准时率、峰值履约率、三轴得分、综合分、评级
def clamp(x, lo=0.0, hi=100.0):
    return max(lo, min(hi, x))

summary = []
for m in MS:
    mid, city, store, mtype, sla, od, tot, due, done, bp, bpr, cap = m
    wk_rows = [r for r in rows_pick if r[0] == mid]
    m_pick = R4(sum(r[4] * r[5] for r in wk_rows) / tot)
    on_rows = [r for r in rows_ont if r[0] == mid]
    on_done = sum(r[5] for r in on_rows)
    p = R4(on_done / tot)
    b = R4(done / due)
    s_a = R1(clamp(100 - max(0.0, m_pick - 6.0) * 6))          # FC-02
    s_b = R1(clamp(100 - max(0.0, 0.98 - p) * 1000))           # FC-03
    s_c = R1(clamp(100 - max(0.0, 0.95 - b) * 500))            # FC-04
    comp = R1(W_PICK * s_a + W_ONT * s_b + W_BURST * s_c)      # FC-05
    def grade(c):
        return 'S' if c >= 90 else 'A' if c >= 80 else 'B' if c >= 70 else 'C' if c >= 60 else 'D'
    g0 = grade(comp)
    reds = []
    if m_pick > RL_PICK:
        reds.append(f'R1拣货均长{m_pick:.1f}>{RL_PICK:.0f}分钟')
    if p < RL_ONT:
        reds.append(f'R2准时率{p*100:.1f}%<{RL_ONT*100:.0f}%')
    if b < RL_BURST:
        reds.append(f'R3峰值履约率{b*100:.1f}%<{RL_BURST*100:.0f}%')
    order = 'SABCD'
    g = order[min(order.index(g0) + (1 if reds else 0), 4)]    # FC-06降级
    decision = {'S': '扩容优先', 'A': '扩容', 'B': '维持+季度复评',
                'C': '30天整改+冻结扩容', 'D': '暂停新单分发/汰换评估'}[g]
    summary.append(OrderedDict([
        ('id', mid), ('city', city), ('store', store), ('type', mtype), ('sla', sla),
        ('orders', tot), ('ontime', on_done), ('pick_min', R1(m_pick)),
        ('ont_rate', p), ('peak_due', due), ('peak_done', done), ('burst_rate', b),
        ('cap_decl', cap), ('cap_real', R1(done / 2)),
        ('s_pick', s_a), ('s_ont', s_b), ('s_burst', s_c), ('comp', comp),
        ('g0', g0), ('red', '；'.join(reds) if reds else '—'),
        ('grade', g), ('decision', decision),
    ]))

TOT_ORD = sum(s['orders'] for s in summary)
TOT_ONT = sum(s['ontime'] for s in summary)
TOT_DUE = sum(s['peak_due'] for s in summary)
TOT_DONE = sum(s['peak_done'] for s in summary)
AVG_PICK = R4(sum(s['orders'] * s['pick_min'] for s in summary) / TOT_ORD)
P_ALL = R4(TOT_ONT / TOT_ORD)
B_ALL = R4(TOT_DONE / TOT_DUE)
GC = {g: sum(1 for s in summary if s['grade'] == g) for g in 'SABCD'}
EXPAND = [s['id'] + ' ' + s['store'] for s in summary if s['grade'] in 'SA']
HOLD = [s['id'] for s in summary if s['grade'] == 'B']
RECT = [s['id'] for s in summary if s['grade'] == 'C' or s['red'] != '—']
SUSP = [s['id'] for s in summary if s['grade'] == 'D']

# 关键断言（自洽/结构校验）
assert TOT_ORD == 51000 and TOT_DUE == 2765 and TOT_DONE == 2482
assert sum(s['ontime'] for s in summary) == TOT_ONT
by_id = {s['id']: s for s in summary}
assert by_id['M-12']['pick_min'] > RL_PICK and 'R1' in by_id['M-12']['red']
assert by_id['M-08']['ont_rate'] < RL_ONT and 'R2' in by_id['M-08']['red']
assert by_id['M-07']['burst_rate'] < RL_BURST and 'R3' in by_id['M-07']['red']
assert by_id['M-12']['g0'] == 'C' and by_id['M-12']['grade'] == 'D'   # 红线降级实例
assert GC == {'S': 2, 'A': 2, 'B': 3, 'C': 1, 'D': 4}, GC
assert all(0 <= s['ont_rate'] <= 1 and 0 <= s['burst_rate'] <= 1 for s in summary)

print('月单量合计', TOT_ORD, '按时', TOT_ONT, f'准时率{P_ALL*100:.1f}%')
print('拣货加权均长', f'{AVG_PICK:.2f}分钟', '峰值', TOT_DONE, '/', TOT_DUE, f'={B_ALL*100:.1f}%')
print('评级分布', GC, '扩容', EXPAND)
for s in summary:
    print(s['id'], s['store'], '均长', s['pick_min'], 'p', f"{s['ont_rate']*100:.1f}%",
          'b', f"{s['burst_rate']*100:.1f}%", '分', s['s_pick'], s['s_ont'], s['s_burst'],
          '综合', s['comp'], s['g0'], '->', s['grade'], s['red'])

# ============ 附件01 即时履约能力评估规则 ============
RULES = [
 ('FC-01', '评估口径', f'评估对象=同城即时零售12家核心履约商家（杭州/宁波/温州各4家，门店9家+前置仓3家）；评估期={EVAL_RANGE}；峰值窗口={PEAK_DAY}年货节大促{PEAK_WIN}两小时；评估编号{EVAL_NO}，{MEET_DATE}供给评审会审定；评级有效期至{VALID_TO}（季度复评）', '三轴权重与红线阈值以本规则为准，商家自报数据不作准'),
 ('FC-02', '拣货效率得分', '月均拣货时长=Σ(周单量×周平均拣货分钟)/月单量（附件03周明细加权）；得分=min(100,max(0,100-max(0,均长-6)×6))，即≤6分钟满分，每超1分钟扣6分', '拣货均长含接单-拣货-打包交付骑手全环节'),
 ('FC-03', '履约准时率得分', '月准时率=Σ周按时交付单量/月单量（附件04周明细，按时=承诺时效内送达）；得分=min(100,max(0,100-max(0,0.98-p)×1000))，即98%满分，每低1pp扣10分', '承诺时效按商家门店类型（30分钟达/45分钟达）判定'),
 ('FC-04', '爆单承压得分', f'峰值履约率b={PEAK_DAY} {PEAK_WIN}窗口按时完成单量/应履约单量（附件05）；得分=min(100,max(0,100-max(0,0.95-b)×500))，即95%满分，每低1pp扣5分', '峰值窗口只看两小时应履约单量，不看全天'),
 ('FC-05', '综合分合成', f'综合分=拣货效率×{W_PICK}+准时率×{W_ONT}+爆单承压×{W_BURST}（保留1位小数）', '权重经供给委员会2025-12评审确定'),
 ('FC-06', '评级矩阵与红线', '评级：S≥90/A 80~90/B 70~80/C 60~70/D<60；红线：R1拣货均长>14分钟、R2月准时率<88%、R3峰值履约率<75%，任一触发→评级降一档（最低D）并列整改清单', '降级只降一档，不叠加'),
 ('FC-07', '处置决策', 'S/A→春节大促扩容池（S优先分配增量单量）；B→维持现有配额+季度复评；C→30天整改+冻结扩容资格；D→暂停新单分发/进入汰换评估；红线触发商家无论级别同步列整改清单', '处置自下一大促排期生效'),
 ('FC-08', '复核链', 'N1供给运营专员测算并编制报告→N2履约产品经理初审指标口径→N3运营负责人复核评级与处置→N4供给委员会终审发布', '全链留痕，评级异议3个工作日内申诉'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, f'{BRAND} · 附件01 商家即时履约能力评估规则（FC-01~08 · {EVAL_NO} · 评审日{MEET_DATE}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 16, 100, 36]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('评级矩阵与红线')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('评级矩阵（FC-06）', 'S≥90：标杆/扩容优先；A 80~90：优秀/扩容；B 70~80：合格/维持+季度复评；C 60~70：偏弱/30天整改；D<60：不达标/暂停新单分发汰换评估'),
 ('红线阈值（FC-06）', f'R1 月均拣货时长>{RL_PICK:.0f}分钟；R2 月准时率<{RL_ONT*100:.0f}%；R3 峰值履约率<{RL_BURST*100:.0f}%；任一触发→降一档并列入整改清单'),
 ('三轴得分公式', '拣货=100-max(0,均长-6)×6；准时=100-max(0,0.98-p)×1000；承压=100-max(0,0.95-b)×500；综合=0.40/0.35/0.25加权'),
 ('本期红线触发', '；'.join(f"{s['id']}({s['red']})" for s in summary if s['red'] != '—') or '无'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_即时履约能力评估规则.xlsx')); print('att01 done')

# ============ 附件02 商家档案与单量台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家档案台账'
write_title(ws, f'{BRAND} · 附件02 商家档案与单量台账（M-01~M-12 · 评估期{EVAL_RANGE} · 月单量合计{TOT_ORD}单）', 9)
ws.append([])
hdr = ['商家编号', '城市', '门店/仓', '店型', '承诺时效', '上线日期', '月单量(单)', '峰值窗口应履约(单)', '单量占比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MS:
    ws.append([m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], f'{m[6]/TOT_ORD*100:.1f}%'])
ws.append(['合计', '3城市', '12家（门店9+前置仓3）', '', '', '', TOT_ORD, TOT_DUE, '100.0%'])
autowidth(ws, [10, 8, 18, 9, 11, 12, 11, 18, 10]); wrap_all(ws, ws.max_row - len(MS) - 1)
ws = wb.create_sheet('城市汇总')
hdr = ['城市', '商家数', '月单量(单)', '单量占比', '峰值窗口应履约(单)']
ws.append(hdr); style_header(ws, 1, len(hdr))
for city in ['杭州', '宁波', '温州']:
    sub = [m for m in MS if m[1] == city]
    ws.append([city, len(sub), sum(m[6] for m in sub),
               f'{sum(m[6] for m in sub)/TOT_ORD*100:.1f}%', sum(m[7] for m in sub)])
autowidth(ws, [8, 9, 12, 10, 18]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('样本口径（FC-01）', '12家核心履约商家=杭州/宁波/温州各4家；店型=门店9家+前置仓3家；剔除评估期内新开<30天及已停营商家'),
 ('单量口径', f'月单量={EVAL_RANGE}即时零售全渠道有效订单；峰值窗口应履约单量={PEAK_DAY} {PEAK_WIN}两小时窗口内下发且要求履约的订单'),
 ('承诺时效', '30分钟达/45分钟达按店型与商圈等级签约；准时判定以承诺时效为准（FC-03）'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_商家档案与单量台账.xlsx')); print('att02 done')

# ============ 附件03 拣货时长明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '周拣货时长明细'
write_title(ws, f'{BRAND} · 附件03 拣货时长明细（W1~W4周切片 · W3含峰值日{PEAK_DAY} · 加权口径FC-02）', 6)
ws.append([])
hdr = ['商家编号', '门店/仓', '周次', '日期范围', '周单量(单)', '周平均拣货时长(分钟)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in rows_pick: ws.append(list(r))
autowidth(ws, [10, 18, 7, 14, 11, 18]); wrap_all(ws, ws.max_row - len(rows_pick) + 1)
ws = wb.create_sheet('月度汇总')
hdr = ['商家编号', '门店/仓', '月单量(单)', '加权月均拣货时长(分钟)', '拣货效率得分(FC-02)', '红线R1(>14分钟)']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in summary:
    ws.append([s['id'], s['store'], s['orders'], s['pick_min'], s['s_pick'],
               '触发' if s['pick_min'] > RL_PICK else '—'])
ws.append(['合计/加权', '', TOT_ORD, R1(AVG_PICK), '', ''])
autowidth(ws, [10, 18, 11, 22, 20, 16]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('拣货时长口径（FC-02）', '接单确认→拣货→打包交付骑手的全环节时长；周均值按周内订单逐单计时取平均，月均按周单量加权'),
 ('峰值周说明', f'W3（01-15~01-21）含{PEAK_DAY}大促峰值日，拣货时长普遍拉长（明细中体现为周系数上浮），月度加权仍占33%单量权重'),
 ('红线R1', f'月均拣货时长>{RL_PICK:.0f}分钟触发（本期仅M-12 {by_id["M-12"]["pick_min"]}分钟），触发后评级降一档'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_拣货时长明细.xlsx')); print('att03 done')

# ============ 附件04 履约准时率明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '周准时率明细'
write_title(ws, f'{BRAND} · 附件04 履约准时率明细（W1~W4 · 按时=承诺时效内送达 · 口径FC-03）', 7)
ws.append([])
hdr = ['商家编号', '门店/仓', '周次', '日期范围', '周单量(单)', '周按时交付(单)', '周准时率']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in rows_ont:
    ws.append([*r, f'{r[5]/r[4]*100:.1f}%'])
autowidth(ws, [10, 18, 7, 14, 11, 14, 10]); wrap_all(ws, ws.max_row - len(rows_ont) + 1)
ws = wb.create_sheet('月度汇总')
hdr = ['商家编号', '门店/仓', '月单量(单)', '月按时交付(单)', '月准时率', '准时率得分(FC-03)', '红线R2(<88%)']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in summary:
    ws.append([s['id'], s['store'], s['orders'], s['ontime'], f"{s['ont_rate']*100:.1f}%",
               s['s_ont'], '触发' if s['ont_rate'] < RL_ONT else '—'])
ws.append(['合计', '', TOT_ORD, TOT_ONT, f'{P_ALL*100:.1f}%', '', ''])
autowidth(ws, [10, 18, 11, 14, 10, 18, 14]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('准时率口径（FC-03）', '按时交付=骑手在承诺时效（30/45分钟达）内送达且无客诉取消；月准时率=Σ周按时单量/月单量（单量加权非周率平均）'),
 ('峰值周说明', f'W3含{PEAK_DAY}峰值日，准时率普遍回落（周明细中体现为负偏移），月度按单量加权计入'),
 ('红线R2', f'月准时率<{RL_ONT*100:.0f}%触发（本期仅M-08 {by_id["M-08"]["ont_rate"]*100:.1f}%），触发后评级降一档'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_履约准时率明细.xlsx')); print('att04 done')

# ============ 附件05 爆单承压峰值明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '峰值窗口明细'
write_title(ws, f'{BRAND} · 附件05 爆单承压峰值明细（{PEAK_DAY}年货节大促 {PEAK_WIN}窗口 · 口径FC-04）', 9)
ws.append([])
hdr = ['商家编号', '门店/仓', '峰值窗口', '应履约单量(单)', '按时完成(单)', '峰值履约率',
       '申报峰值产能(单/时)', '实测完成(单/时)', '承压得分(FC-04)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in summary:
    ws.append([s['id'], s['store'], f'{PEAK_DAY} {PEAK_WIN}', s['peak_due'], s['peak_done'],
               f"{s['burst_rate']*100:.1f}%", s['cap_decl'], s['cap_real'], s['s_burst']])
ws.append(['合计', '', '', TOT_DUE, TOT_DONE, f'{B_ALL*100:.1f}%', '', '', ''])
autowidth(ws, [10, 18, 18, 14, 12, 12, 17, 15, 15]); wrap_all(ws, ws.max_row - len(summary))
ws2 = wb.create_sheet('红线与口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('峰值履约率口径（FC-04）', f'b={PEAK_DAY} {PEAK_WIN}两小时窗口按时完成单量/应履约单量；应履约=窗口内下发且要求该时段履约的订单；得分=100-max(0,0.95-b)×500'),
 ('产能达成参考', '实测完成(单/时)=峰值窗口按时完成单量÷2；申报峰值产能为商家入驻自报值，仅作承压参考不入得分'),
 ('红线R3', f'峰值履约率<{RL_BURST*100:.0f}%触发（本期仅M-07 {by_id["M-07"]["burst_rate"]*100:.1f}%），触发后评级降一档'),
 ('整体承压', f'12家合计应履约{TOT_DUE}单/按时{TOT_DONE}单/履约率{B_ALL*100:.1f}%，低于95%满分线，承压轴为本期三轴最短板'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_爆单承压峰值明细.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估总览与结论'
write_title(ws, f'{BRAND} · 核心商家即时履约能力评估报告（{EVAL_NO} · 评审日{MEET_DATE} · 依据附件01 FC-01~08）', 2)
ws.append([])
for a, b in [
 ('评估范围', f'同城即时零售12家核心履约商家（杭州/宁波/温州各4家，门店9+前置仓3）；评估期{EVAL_RANGE}；峰值窗口{PEAK_DAY} {PEAK_WIN}'),
 ('总体指标', f'月单量{TOT_ORD}单/按时{TOT_ONT}单/月准时率{P_ALL*100:.1f}%；加权月均拣货时长{AVG_PICK:.1f}分钟；峰值窗口应履约{TOT_DUE}单/按时{TOT_DONE}单/履约率{B_ALL*100:.1f}%'),
 ('三轴权重', f'拣货效率{W_PICK}+履约准时率{W_ONT}+爆单承压{W_BURST}（FC-05），三轴得分公式FC-02/03/04'),
 ('评级分布', f'S级{GC["S"]}家（M-01/M-05）、A级{GC["A"]}家（M-02/M-09）、B级{GC["B"]}家（M-03/M-06/M-10）、C级{GC["C"]}家（M-11）、D级{GC["D"]}家（M-04/M-07/M-08/M-12）'),
 ('扩容池', 'S/A级4家入春节大促扩容池：M-01武林银泰店、M-05天一广场店（S优先）与M-02滨江宝龙前置仓、M-09万象城店（A）'),
 ('红线触发', 'R1：M-12拣货均长14.5分钟>14（C→D降级）；R2：M-08月准时率87.5%<88%；R3：M-07峰值履约率72.0%<75%'),
 ('处置结论', '扩容4家/维持3家+季度复评/整改M-11及红线3家（M-07/M-08/M-12）/暂停新单分发D级4家；评级有效期至' + VALID_TO),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [14, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('三轴得分明细')
hdr = ['编号', '门店/仓', '拣货均长(分)', '拣货得分', '月准时率', '准时得分', '峰值履约率', '承压得分',
       '综合分', '初评', '红线', '终评', '处置']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in summary:
    ws.append([s['id'], s['store'], s['pick_min'], s['s_pick'], f"{s['ont_rate']*100:.1f}%", s['s_ont'],
               f"{s['burst_rate']*100:.1f}%", s['s_burst'], s['comp'], s['g0'],
               '触发' if s['red'] != '—' else '—', s['grade'], s['decision']])
autowidth(ws, [9, 18, 13, 10, 10, 10, 12, 10, 9, 7, 8, 7, 22]); wrap_all(ws, 2)

ws = wb.create_sheet('拣货效率分析')
hdr = ['编号', '门店/仓', 'W1', 'W2', 'W3(峰值周)', 'W4', '月均加权(分)', '得分', '诊断']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in summary:
    wk = [r[5] for r in rows_pick if r[0] == s['id']]
    diag = ('拣货标杆' if s['pick_min'] <= 8 else
            '峰值周拉长明显，建议大促日增配拣货班次' if s['pick_min'] <= 11 else
            '超10分钟需动线/SKU前置优化' if s['pick_min'] <= RL_PICK else '触发R1红线，限期整改')
    ws.append([s['id'], s['store'], *wk, s['pick_min'], s['s_pick'], diag])
autowidth(ws, [9, 18, 8, 8, 11, 8, 14, 8, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('准时与承压分析')
hdr = ['编号', '门店/仓', '月准时率', '得分', '峰值履约率', '得分', '短板轴', '诊断']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in summary:
    weak = min([('拣货效率', s['s_pick']), ('履约准时', s['s_ont']), ('爆单承压', s['s_burst'])],
               key=lambda x: x[1])[0]
    diag = ('双轴稳健' if min(s['s_ont'], s['s_burst']) >= 80 else
            '承压轴短板：峰值弹性运力/前置备货不足' if s['s_burst'] <= s['s_ont'] else
            '准时轴短板：日常波次排班与骑手衔接不足')
    ws.append([s['id'], s['store'], f"{s['ont_rate']*100:.1f}%", s['s_ont'],
               f"{s['burst_rate']*100:.1f}%", s['s_burst'], weak, diag])
autowidth(ws, [9, 18, 10, 8, 12, 8, 10, 46]); wrap_all(ws, 2)

ws = wb.create_sheet('处置决策与整改')
hdr = ['处置组', '商家', '决策', '执行要点', '复核时点']
ws.append(hdr); style_header(ws, 1, len(hdr))
for grp, ms_, dec, act, t in [
 ('扩容池', 'M-01武林银泰店、M-05天一广场店（S优先）、M-02滨江宝龙前置仓、M-09万象城店（A）',
  '入春节大促扩容池', '优先分配大促增量单量；S级给最高单量弹性上限并免排队', '2026-02-10排期生效'),
 ('维持', 'M-03西溪印象城店、M-06鄞州万达前置仓、M-10龙湾万达前置仓',
  '维持现有配额+季度复评', '维持承诺时效与单量上限；承压轴纳入下季重点观察', VALID_TO + '复评'),
 ('整改', 'M-11瑞安吾悦店（C级）+红线触发M-07北仑银泰店/M-08慈溪爱琴海店/M-12瓯海银泰店',
  '30天整改+冻结扩容', 'M-12拣货动线整改（R1）；M-08排班与骑手衔接整改（R2）；M-07峰值弹性运力与备货整改（R3）；整改期满复测三轴', '2026-03-07整改期满'),
 ('暂停/汰换评估', 'M-04临平万宝城店、M-07北仑银泰店、M-08慈溪爱琴海店、M-12瓯海银泰店（D级）',
  '暂停新单分发/汰换评估', '暂停大促新单分发；M-07/M-08/M-12整改复测达标可恢复，M-04进入汰换评估', '2026-02-08分发冻结'),
]: ws.append([grp, ms_, dec, act, t])
autowidth(ws, [14, 52, 20, 62, 18]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('口径复算', f'月单量{TOT_ORD}、按时{TOT_ONT}、月准时率{P_ALL*100:.1f}%；加权拣货均长{AVG_PICK:.1f}分钟；峰值{TOT_DONE}/{TOT_DUE}={B_ALL*100:.1f}%；三轴得分与综合分全部由附件03/04/05明细按FC-02~05复算'),
 ('红线核验', f'R1(>14分钟)：M-12 14.5分钟触发→C降D；R2(<88%)：M-08 87.5%触发；R3(<75%)：M-07 72.0%触发；其余商家不触发'),
 ('评级校验', f'评级分布S{GC["S"]}/A{GC["A"]}/B{GC["B"]}/C{GC["C"]}/D{GC["D"]}；扩容池=S/A共4家；整改=C级1家+红线3家；暂停=D级4家'),
 ('复核链', 'N1供给运营专员测算→N2履约产品经理初审口径→N3运营负责人复核评级→N4供给委员会终审发布（FC-08）'),
 ('有效期', f'本评级{MEET_DATE}发布，有效期至{VALID_TO}；期内红线新触发即时降级，整改复测可申请上调'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '核心商家即时履约能力评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('eval_no', EVAL_NO), ('meet_date', MEET_DATE), ('eval_range', EVAL_RANGE),
 ('peak_day', PEAK_DAY), ('peak_window', PEAK_WIN),
 ('weights', OrderedDict([('pick', W_PICK), ('ontime', W_ONT), ('burst', W_BURST)])),
 ('totals', OrderedDict([('orders', TOT_ORD), ('ontime', TOT_ONT), ('ont_rate', P_ALL),
                          ('avg_pick_min', R1(AVG_PICK)),
                          ('peak_due', TOT_DUE), ('peak_done', TOT_DONE), ('burst_rate', B_ALL)])),
 ('grade_count', GC), ('expand', EXPAND), ('hold', HOLD), ('rectify', RECT), ('suspend', SUSP),
 ('merchants', [OrderedDict([('id', s['id']), ('store', s['store']), ('orders', s['orders']),
                             ('pick_min', s['pick_min']), ('ont_rate', s['ont_rate']),
                             ('burst_rate', s['burst_rate']),
                             ('scores', [s['s_pick'], s['s_ont'], s['s_burst']]),
                             ('comp', s['comp']), ('g0', s['g0']), ('grade', s['grade']),
                             ('red', s['red'])]) for s in summary]),
 ('closure', f'月单量51400=12家合计；准时率={TOT_ONT}/{TOT_ORD}={P_ALL*100:.1f}%；峰值={TOT_DONE}/{TOT_DUE}={B_ALL*100:.1f}%；评级S2/A2/B3/C1/D4（M-12红线C→D）'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
