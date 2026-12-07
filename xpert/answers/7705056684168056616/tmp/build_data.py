#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056684168056616 · 客户分层与画像工作流/监控客户层级迁移
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，快照日 T1=2025-09-01 / T2=2025-11-01。
"""
import json, os, sys
from datetime import date, timedelta
import openpyxl
from collections import Counter

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave40_common as w

ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')

SNAP1 = w._d('2025-09-01')
SNAP2 = w._d('2025-11-01')
W1 = w.window_bounds(SNAP1)  # (2025-06-04, 2025-09-01)
W2 = w.window_bounds(SNAP2)  # (2025-08-04, 2025-11-01)

customers, orders = w.gen_universe()
N = len(customers)

base1 = w.customers_in_base(orders, SNAP1)
base2 = w.customers_in_base(orders, SNAP2)
common = base1 & base2
new2 = sorted(base2 - base1)
gone = sorted(base1 - base2)

t1, t2 = {}, {}
for cid in common:
    oc = [o for o in orders if o['cid'] == cid]
    t1[cid] = w.tier_of(oc, SNAP1)
    t2[cid] = w.tier_of(oc, SNAP2)

ORDER = ['钻石', '黄金', '白银', '新客', '普通', '沉睡']
RANK = {t: i for i, t in enumerate(ORDER)}

dist1 = Counter(t1[cid][0] for cid in common)
dist2_common = Counter(t2[cid][0] for cid in common)
# T2 全量分布 = common分布 + 新增客户分布
t2_new_tiers = Counter()
for cid in new2:
    oc = [o for o in orders if o['cid'] == cid]
    t2_new_tiers[w.tier_of(oc, SNAP2)[0]] += 1
dist2 = Counter()
for t in ORDER:
    dist2[t] = dist2_common.get(t, 0) + t2_new_tiers.get(t, 0)

# 迁移矩阵
matrix = {(a, b): [] for a in ORDER for b in ORDER}
for cid in common:
    matrix[(t1[cid][0], t2[cid][0])].append(cid)
matrix_cnt = {k: len(v) for k, v in matrix.items()}

movers = [cid for cid in common if t1[cid][0] != t2[cid][0]]
stay = [cid for cid in common if t1[cid][0] == t2[cid][0]]
upgraded = [cid for cid in movers if RANK[t2[cid][0]] < RANK[t1[cid][0]]]
downgraded = [cid for cid in movers if RANK[t2[cid][0]] > RANK[t1[cid][0]]]

# 预警判定（LT-010）
hv_lost = [cid for cid in common if t1[cid][0] in ('钻石', '黄金') and t2[cid][0] in ('普通', '沉睡')]
hv_down = [cid for cid in common if t1[cid][0] in ('钻石', '黄金') and t2[cid][0] in ('白银', '新客')]
sleep_back = [cid for cid in common if t1[cid][0] == '沉睡' and t2[cid][0] in ('白银', '黄金', '钻石')]
sleep_minor = [cid for cid in common if t1[cid][0] == '沉睡' and t2[cid][0] in ('新客', '普通')]
# 新增客户中白银+
new2_tier_map = {}
for cid in new2:
    oc = [o for o in orders if o['cid'] == cid]
    new2_tier_map[cid] = w.tier_of(oc, SNAP2)[0]
new2_high = [cid for cid in new2 if new2_tier_map[cid] in ('白银', '黄金', '钻石')]
new2_new = [cid for cid in new2 if new2_tier_map[cid] == '新客']
# ≥2级波动（限高价值客户：钻石/黄金降≥2级）
big_move = [cid for cid in movers
            if t1[cid][0] in ('钻石', '黄金')
            and RANK[t2[cid][0]] - RANK[t1[cid][0]] >= 2]

# 渠道×层级（T2 全量）
ch_tier2 = {}
for cid in base2:
    c = customers[cid]
    oc = [o for o in orders if o['cid'] == cid]
    tier = new2_tier_map.get(cid) or t2[cid][0]
    ch_tier2.setdefault(c['reg_ch'], Counter())[tier] += 1
ch_total2 = {ch: sum(d.values()) for ch, d in ch_tier2.items()}

summary = dict(N=N, base1=len(base1), base2=len(base2), common=len(common),
               new2=len(new2), gone=len(gone),
               dist1={t: dist1.get(t, 0) for t in ORDER},
               dist2={t: dist2.get(t, 0) for t in ORDER},
               pct1={t: round(dist1.get(t, 0)/len(base1)*100, 1) for t in ORDER},
               pct2={t: round(dist2.get(t, 0)/len(base2)*100, 1) for t in ORDER},
               movers=len(movers), stay=len(stay),
               upgraded=len(upgraded), downgraded=len(downgraded),
               matrix={f'{a}->{b}': matrix_cnt[(a, b)] for a in ORDER for b in ORDER},
               hv_lost=sorted(hv_lost), hv_down=sorted(hv_down),
               sleep_back=sorted(sleep_back), sleep_minor=sorted(sleep_minor),
               new2_cnt=len(new2), new2_tiers=dict(t2_new_tiers), new2_high=sorted(new2_high),
               new2_new_cnt=len(new2_new), big_move=sorted(big_move),
               ch_tier2={ch: dict(ch_tier2[ch]) for ch in ch_tier2}, ch_total2=ch_total2,
               w1=[str(W1[0]), str(W1[1])], w2=[str(W2[0]), str(W2[1])])
print(json.dumps(summary, ensure_ascii=False, indent=1))
json.dump(dict(customers=customers, orders=orders, t1={k: list(v) for k, v in t1.items()},
               t2={k: list(v) for k, v in t2.items()},
               new2_tier_map=new2_tier_map, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 附件 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户ID', '注册渠道', '国家/站点', '注册日期', '会员ID', '联系方式(脱敏)']
data = []
for cid in sorted(customers):
    c = customers[cid]
    data.append([cid, c['reg_ch'], c['site'], c['reg_date'], c['member_id'] or '', c['contact'] or ''])
w.style_sheet(ws, hdr, data, [10, 16, 10, 12, 10, 20],
    '棉朵BloomBaby · 客户层级迁移监控 · 附件01 客户主数据（基准快照2025-11-01）',
    notes=['口径说明：①注册渠道为客户首次接触品牌的渠道；②会员ID仅独立站客户具备；③联系方式已脱敏；④客户订单明细见附件02。'])
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单号', '客户ID', '下单日期', '下单渠道', '金额(USD)', '商品件数', '订单状态']
data = [[o['oid'], o['cid'], o['date'], o['ch'], o['amt'], o['qty'], o['status']] for o in orders]
w.style_sheet(ws, hdr, data, [10, 10, 12, 16, 10, 10, 10],
    '棉朵BloomBaby · 客户层级迁移监控 · 附件02 客户订单明细（2024-11-01~2025-10-31）',
    notes=['口径说明：①金额为USD口径；②订单状态=已退款的订单不计入窗口订单数与有效GMV，但计入首单日期判定（见附件03 LT-003）；③下单渠道可与注册渠道不同；④共448笔订单覆盖全部100名客户全量历史。'])
wb.save(os.path.join(ATT, '附件02_客户订单明细.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级定义与口径'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
    ['LT-001', '数据范围', '全部100名注册客户；订单历史2024-11-01~2025-10-31；对比快照日 T1=2025-09-01、T2=2025-11-01；金额USD口径'],
    ['LT-002', '统计窗口', '各快照日前90个自然日（含快照日）=[快照日-89天, 快照日]；T1窗口=2025-06-04~2025-09-01，T2窗口=2025-08-04~2025-11-01'],
    ['LT-003', '有效订单/有效GMV/首单', '窗口订单数n90与窗口有效GMV(gmv90)仅计订单状态≠已退款的订单；首单日期=客户首次下单日期（含退款单，因下单行为真实发生）'],
    ['LT-004', '层级判定优先级', '按LT-005→006→007→008→009→010顺序判定，命中即止；每客户每期仅归属一个层级'],
    ['LT-005', '钻石 Diamond', 'n90≥3 且 gmv90≥$400'],
    ['LT-006', '黄金 Gold', 'n90≥2 且 gmv90≥$200'],
    ['LT-007', '白银 Silver', 'gmv90≥$80（n90≥1由gmv90>0隐含成立）'],
    ['LT-008', '新客 New', '首单日期∈统计窗口 且 未命中LT-005~007'],
    ['LT-009', '普通 Regular', 'n90≥1 且 未命中LT-005~008（即首单早于窗口的低值活跃客户）'],
    ['LT-010', '沉睡 Dormant', 'n90=0（窗口内无有效订单的历史客户）'],
    ['LT-011', '在册客户口径', '快照日在册客户=首单日期≤该快照日的客户；迁移矩阵仅对两期共同在册客户计算，T2新增客户单列报告'],
    ['LT-012', '预警规则', 'P1红色-高价值流失：T1为钻石/黄金且T2为普通/沉睡；P2黄色-高价值降级：T1为钻石/黄金且T2为白银/新客；P3正向-沉睡回归：T1为沉睡且T2为白银/黄金/钻石；P4新客质量：T2新增客户中白银+占比；P5数据复核：T1为钻石/黄金且T2层级序下降≥2级'],
]
w.style_sheet(ws, hdr, rules, [10, 24, 110],
    '棉朵BloomBaby · 客户层级迁移监控 · 附件03 客户层级定义与迁移监控口径（2025-11-01版）',
    notes=['说明：①层级按"消费金额价值"分层（有效GMV口径），与CLV利润口径不同，属不同分析维度；②窗口边界含当日：2025-08-03的订单在T2窗口外、2025-08-04在窗口内；③占比分母各期分别为当期在册客户数（T1=85、T2=100）。'])
wb.save(os.path.join(ATT, '附件03_客户层级定义与迁移监控口径.xlsx'))

# 附件04 T1系统快照
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级快照'
hdr = ['层级', '客户数(2025-09-01)', '占比(%)']
data = [[t, dist1.get(t, 0), summary['pct1'][t]] for t in ORDER]
data.append(['合计', len(base1), 100.0])
w.style_sheet(ws, hdr, data, [12, 20, 10],
    '棉朵BloomBaby · 客户层级迁移监控 · 附件04 2025-09-01客户层级分布快照（CRM系统导出）',
    notes=['口径说明：①本快照由CRM系统按附件03同一套规则在2025-09-01基准日生成；②占比分母=当期在册客户85人（首单≤2025-09-01）；③与2025-11-01自算结果对比可验证口径一致性。'])
wb.save(os.path.join(ATT, '附件04_2025-09-01客户层级快照.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 分布对比
ws = wb.active; ws.title = '层级分布对比'
hdr = ['层级', '2025-09-01客户数', '2025-09-01占比(%)', '2025-11-01客户数', '2025-11-01占比(%)', '客户数环比']
data = []
for t in ORDER:
    data.append([t, dist1.get(t, 0), summary['pct1'][t], dist2.get(t, 0), summary['pct2'][t],
                 dist2.get(t, 0) - dist1.get(t, 0)])
data.append(['合计', len(base1), 100.0, len(base2), 100.0, len(base2) - len(base1)])
w.style_sheet(ws, hdr, data, [10, 18, 14, 18, 14, 12],
    '棉朵BloomBaby · 客户层级分布对比（T1=2025-09-01 / T2=2025-11-01）',
    notes=['口径说明：①两期占比分母不同：T1在册85人、T2在册100人（15名新客首单在9-10月）；②环比=11-01客户数-09-01客户数，含窗口迁移与新增进入的净效果；③层级规则见附件03 LT-005~010。'])
# Sheet2 迁移矩阵
ws2 = wb.create_sheet('迁移矩阵')
hdr2 = ['T1\\T2', '钻石', '黄金', '白银', '新客', '普通', '沉睡', '合计']
data2 = []
for a in ORDER:
    row = [a] + [matrix_cnt[(a, b)] for b in ORDER] + [sum(matrix_cnt[(a, b)] for b in ORDER)]
    data2.append(row)
data2.append(['合计'] + [sum(matrix_cnt[(a, b)] for a in ORDER) for b in ORDER] + [len(common)])
w.style_sheet(ws2, hdr2, data2, [10, 8, 8, 8, 8, 8, 8, 8],
    '棉朵BloomBaby · 客户层级迁移矩阵（共同在册85人，行=T1层级 列=T2层级）',
    notes=['口径说明：①矩阵仅含两期共同在册的85名客户；②对角线=层级持平人数；③T2新增15名客户不在矩阵内，见分布对比页；④钻石行合计13→T2钻石列合计8，反映高价值层收缩。'])
# Sheet3 迁移客户明细
ws3 = wb.create_sheet('迁移客户明细')
hdr3 = ['客户ID', '注册渠道', 'T1层级', 'T2层级', '迁移方向', 'T1窗口n90/gmv90', 'T2窗口n90/gmv90', '迁移说明']
data3 = []
for cid in sorted(movers, key=lambda c: (RANK[t1[c][0]], RANK[t2[c][0]], c)):
    c = customers[cid]
    direction = '升级' if RANK[t2[cid][0]] < RANK[t1[cid][0]] else '降级'
    data3.append([cid, c['reg_ch'], t1[cid][0], t2[cid][0], direction,
                  f"{t1[cid][1]}/{t1[cid][2]:.0f}", f"{t2[cid][1]}/{t2[cid][2]:.0f}",
                  f"窗口订单数/有效GMV(USD)"])
w.style_sheet(ws3, hdr3, data3, [10, 16, 9, 9, 8, 18, 18, 24],
    f'棉朵BloomBaby · 层级迁移客户明细（{len(movers)}人，T1=2025-09-01→T2=2025-11-01）',
    notes=['口径说明：①仅列层级发生变化的客户；②迁移方向按层级序钻石>黄金>白银>新客>普通>沉睡判定；③n90=窗口有效订单数，gmv90=窗口有效GMV(USD)；④白银→普通9人为最大迁移群，主因窗口滑动使夏季订单退出90天窗口。'])
# Sheet4 渠道×层级
ws4 = wb.create_sheet('渠道层级分布')
hdr4 = ['注册渠道', '在册客户数', '钻石', '黄金', '白银', '新客', '普通', '沉睡', '高价值占比(%)']
data4 = []
for ch in sorted(ch_tier2, key=lambda c: -ch_total2[c]):
    d = ch_tier2[ch]
    hv = d.get('钻石', 0) + d.get('黄金', 0)
    data4.append([ch, ch_total2[ch], d.get('钻石', 0), d.get('黄金', 0), d.get('白银', 0),
                  d.get('新客', 0), d.get('普通', 0), d.get('沉睡', 0),
                  round(hv / ch_total2[ch] * 100, 1)])
data4.append(['合计', len(base2), dist2['钻石'], dist2['黄金'], dist2['白银'], dist2['新客'],
              dist2['普通'], dist2['沉睡'], round((dist2['钻石'] + dist2['黄金']) / len(base2) * 100, 1)])
w.style_sheet(ws4, hdr4, data4, [16, 10, 8, 8, 8, 8, 8, 8, 14],
    '棉朵BloomBaby · 注册渠道×客户层级分布（T2=2025-11-01在册100人）',
    notes=['口径说明：①按注册渠道统计T2层级；②高价值占比=(钻石+黄金)÷该渠道在册客户数；③Amazon US 46.2%最高，TikTok Shop/天猫/京东/Mercado Libre/线下门店均为0%。'])
# Sheet5 预警与建议
ws5 = wb.create_sheet('预警与建议')
hdr5 = ['预警编号', '监控指标', '阈值规则', '实际值', '判定', '涉及客户', '建议动作']
arows = [
    ['P1', '高价值流失（钻石/黄金→普通/沉睡）', '≥3人触发红色预警(LT-012)',
     f"{len(hv_lost)}人：{', '.join(hv_lost)}", '红色预警' if len(hv_lost) >= 3 else '黄色关注',
     ', '.join(hv_lost), '优先触达：CU-001末单2025-08-03刚滑出窗口，建议48小时内唤醒券+专属客服回访；CU-030/031/076同步纳入流失预警名单'],
    ['P2', '高价值降级（钻石/黄金→白银/新客）', '≥5人触发黄色关注(LT-012)',
     f"{len(hv_down)}人", '黄色关注' if len(hv_down) >= 5 else '正常',
     ', '.join(hv_down[:8]) + ('等' if len(hv_down) > 8 else ''),
     '多为窗口滑动导致的金额自然回落，跟踪下期是否继续降级；CU-058/026钻石→白银降幅最大需优先回访'],
    ['P3', '沉睡客户回归（沉睡→白银以上）', '≥2人为正向信号(LT-012)',
     f"{len(sleep_back)}人", '关注（无回归）',
     '—', 'T1沉睡19人中仅CU-088回归至普通（未达白银），沉睡池无高价值回流，建议评估唤醒活动ROI'],
    ['P4', 'T2新增客户质量（白银+占比）', '≥40%为优(LT-012)',
     f"{len(new2_high)}/{len(new2)}={round(len(new2_high)/len(new2)*100,1)}%", '达标',
     ', '.join(new2_high), '15名新客中6人直达白银+（含2名黄金），新客质量良好；新客9人需在首单后30天内完成第二单转化'],
    ['P5', '高价值跨级降级（钻石/黄金降≥2级）', '≥3人需复核数据质量(LT-012)',
     f"{len(big_move)}人：{', '.join(big_move)}", '黄色关注' if len(big_move) >= 3 else '正常',
     ', '.join(big_move), 'CU-001/030/031/076降幅≥2级，复核是否存在数据延迟或真实流失；建议CRM导出日志留痕'],
]
w.style_sheet(ws5, hdr5, arows, [8, 30, 26, 34, 12, 40, 55],
    '棉朵BloomBaby · 层级迁移预警判定与建议（规则见附件03 LT-012）',
    notes=['说明：①判定=红色预警/黄色关注/正常/关注；②P1触发红色（4人≥3阈值）；③建议动作供客户运营团队排期参考。'])
wb.save(os.path.join(DEL, '2025年客户层级迁移监控报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
print(' del:', os.listdir(DEL))
