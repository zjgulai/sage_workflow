#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488291565366 调整直播商品顺序（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby双11大促抖音品牌自播场，21:12同时发生缺货、违规下架、流量跳水。
# 规则体系ER-01~08：冻结线→三触发源判定→候选资格→优先级分→多约束排序→连续性验证。
# 自包含：原排品、事件流量、规则、候选池、承诺节奏全部内联；样式助手复用 tmp/package_template/xlsx_common.py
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
LIVE_ID = 'LIVE-DY-20251111-EM01'
TRIGGER_TIME = '21:12'
NORMAL_STOCK_MIN = 80
HIGH_STOCK_MIN = 60
RESCUE_NORMAL_STOCK = 200
RESCUE_HIGH_STOCK = 100
RESCUE_NORMAL_COUPON = 200
RESCUE_HIGH_COUPON = 120
NORMAL_COUPON_MIN = 100
LOW_SCORE_CUT = 70
MAX_LOW_SUBSTITUTE = 2
HIGH_PRICE = 300
CTR_TARGET = 0.08
CVR_TARGET = 0.10
GPM_TARGET_ROOM = 500
ONLINE_TARGET = 18000
GPM_BENCH = OrderedDict([('消耗品', 500), ('喂养', 350), ('玩具', 450), ('家居', 800),
                         ('出行', 3000), ('配件', 100), ('洗护', 200)])

# ============ 基础数据：未来原排商品与候选池 ============
# 字段：sku,name,cat,price,on_hand,locked,safety,coupon0,coupon_replen,coupon_commit,compliance,imp,clicks,orders,gmv,refund_orders
def P(sku, name, cat, price, on_hand, locked, safety, coupon0, replen, commit, comp, imp, clicks, orders, gmv, refunds):
    return dict(sku=sku, name=name, cat=cat, price=price, on_hand=on_hand, locked=locked, safety=safety,
                coupon0=coupon0, replen=replen, commit=commit, compliance=comp, imp=imp, clicks=clicks,
                orders=orders, gmv=gmv, refunds=refunds)

ORIG = OrderedDict((p['sku'], p) for p in [
    P('CM-90', '护脊婴儿床垫', '家居', 399, 310, 20, 30, 180, 0, True, '正常', 8000, 592, 53, 21147, 1),
    P('NB-DB03', '夜用纸尿裤L码', '消耗品', 69, 128, 62, 30, 220, 0, True, '正常', 10000, 760, 84, 5796, 2),
    P('TOY-BL01', '早教积木100pcs', '玩具', 79, 350, 20, 30, 200, 0, True, '违规下架', 7500, 555, 50, 3950, 1),
    P('MB-300', '新生儿提篮', '出行', 699, 190, 15, 30, 110, 0, True, '正常', 5000, 355, 25, 17475, 1),
    P('SW-60', '婴儿感统球60cm', '玩具', 17.9, 180, 10, 30, 0, 0, False, '正常', 5000, 225, 12, 214.8, 0),
    P('CS-200', '提篮式安全座椅', '出行', 1299, 240, 20, 30, 160, 0, True, '正常', 6000, 432, 30, 38970, 1),
    P('FM-01', '婴幼儿米粉', '喂养', 49, 520, 40, 50, 260, 0, True, '正常', 9000, 657, 66, 3234, 1),
    P('NP-01', '婴儿床围护栏', '家居', 129, 450, 40, 50, 240, 0, True, '正常', 6000, 402, 36, 4644, 1),
    P('BS-4P', '婴儿床品4件套', '家居', 159, 170, 12, 30, 100, 0, True, '正常', 4500, 279, 24, 3816, 1),
    P('BB-Rain', '婴儿车雨罩', '配件', 13.4, 280, 20, 40, 0, 0, False, '正常', 7000, 315, 17, 227.8, 0),
])
CAND = OrderedDict((p['sku'], p) for p in [
    P('NB-DB04', '纸尿裤拉拉裤XL', '消耗品', 69, 420, 30, 50, 280, 100, True, '正常', 12000, 960, 106, 7314, 2),
    P('TOY-MC01', '音乐健身架', '玩具', 79, 300, 20, 40, 180, 80, True, '正常', 7000, 532, 45, 3555, 1),
    P('BF-250', '防胀气奶瓶250ml', '喂养', 29.9, 560, 40, 70, 170, 240, True, '正常', 11000, 924, 101, 3019.9, 2),
    P('TS-03', '婴儿棉柔巾6包', '消耗品', 19.9, 650, 50, 90, 330, 100, True, '正常', 13000, 910, 84, 1671.6, 1),
    P('BC-01', '婴儿洗发沐浴二合一', '洗护', 39.9, 240, 20, 40, 120, 60, True, '正常', 6000, 348, 26, 1037.4, 1),
    P('HT-02', '折叠便携餐椅', '出行', 199, 180, 18, 30, 140, 40, True, '正常', 7000, 504, 42, 8358, 1),
    P('FS-09', '婴儿辅食碗套装', '喂养', 59, 110, 15, 30, 150, 50, True, '正常', 4000, 260, 22, 1298, 0),
    P('SK-06', '婴儿润肤乳', '洗护', 49.9, 200, 20, 30, 180, 60, True, '资质复核中', 5000, 350, 30, 1497, 1),
])
ALL = dict(ORIG); ALL.update(CAND)

def net_inv(p):
    return p['on_hand'] - p['locked'] - p['safety']

def high_ticket(p):
    return p['price'] >= HIGH_PRICE

def metrics(p):
    ctr = p['clicks'] / p['imp']
    cvr = p['orders'] / p['clicks']
    gpm = p['gmv'] / p['imp'] * 1000
    refund = p['refunds'] / p['orders'] if p['orders'] else 0
    inv = net_inv(p)
    flow = min(100, (0.6 * (ctr / CTR_TARGET) + 0.4 * (gpm / GPM_BENCH[p['cat']])) * 100)
    conv = min(100, cvr / CVR_TARGET * 100)
    invs = min(100, inv / (100 if high_ticket(p) else 200) * 100)
    coup = min(100, p['coupon0'] / 200 * 100) if p['commit'] else 50
    stab = max(0, 100 - refund * 1000)
    priority = 0.30 * flow + 0.25 * conv + 0.20 * invs + 0.15 * coup + 0.10 * stab
    return dict(ctr=ctr, cvr=cvr, gpm=gpm, refund=refund, net=inv, flow=flow, conv=conv,
                inv_score=invs, coupon_score=coup, stability=stab, priority=priority)

for p in ALL.values():
    p['m'] = metrics(p)

# 关键优先级分断言（按ER-04公式复算）
EXPECT_SCORES = {
    'NB-DB04': 98.1, 'BF-250': 94.1, 'TOY-MC01': 92.4, 'TS-03': 85.7,
    'SW-60': 56.1, 'BB-Rain': 65.0, 'BS-4P': 74.3, 'CM-90': 94.0,
    'MB-300': 81.8, 'CS-200': 86.0, 'FM-01': 97.2, 'NP-01': 91.3,
}
for sku, sc in EXPECT_SCORES.items():
    assert round(ALL[sku]['m']['priority'], 1) == sc, (sku, ALL[sku]['m']['priority'], sc)

# ============ 流量快照与三触发源 ============
FLOW_ROWS = [
    ('20:50-20:55', 18200, 60000, 4740, 33000),
    ('20:55-21:00', 18600, 62000, 4774, 34100),
    ('21:00-21:05', 16900, 58000, 3190, 19140),
    ('21:05-21:10', 12840, 54000, 2754, 16740),
]
flow_calc = []
for window, online, imp, clicks, gmv in FLOW_ROWS:
    ctr = clicks / imp
    gpm = gmv / imp * 1000
    flow_calc.append(dict(window=window, online=online, imp=imp, clicks=clicks, gmv=gmv,
                          ctr=ctr, gpm=gpm, online_rate=online / ONLINE_TARGET,
                          ctr_rate=ctr / CTR_TARGET, gpm_rate=gpm / GPM_TARGET_ROOM))
base_online = flow_calc[1]['online']
last_online = flow_calc[-1]['online']
online_drop = (base_online - last_online) / base_online
assert round(online_drop * 100, 1) == 31.0
assert [round(x['ctr'] * 100, 1) for x in flow_calc[-2:]] == [5.5, 5.1]
assert [round(x['gpm']) for x in flow_calc[-2:]] == [330, 310]
assert all(x['ctr_rate'] < 0.70 and x['gpm_rate'] < 0.70 for x in flow_calc[-2:])

nb = ORIG['NB-DB03']
assert net_inv(nb) == 36 and net_inv(nb) < NORMAL_STOCK_MIN
assert ORIG['TOY-BL01']['compliance'] == '违规下架'

# ============ 候选资格、递补与置换 ============
def basic_eligible(p):
    if p['compliance'] != '正常':
        return False, '合规状态=%s' % p['compliance']
    if net_inv(p) < (HIGH_STOCK_MIN if high_ticket(p) else NORMAL_STOCK_MIN):
        return False, '净可售%d低于普通基础线%d' % (net_inv(p), NORMAL_STOCK_MIN)
    if p['commit'] and p['coupon0'] < NORMAL_COUPON_MIN:
        return False, '券余量%d低于基础线%d' % (p['coupon0'], NORMAL_COUPON_MIN)
    return True, '基础合格'

ELIG = OrderedDict()
for sku, p in CAND.items():
    ok, reason = basic_eligible(p)
    ELIG[sku] = (ok, reason)
assert [s for s, v in ELIG.items() if v[0]] == ['NB-DB04', 'TOY-MC01', 'BF-250', 'TS-03', 'BC-01', 'HT-02']
assert not ELIG['FS-09'][0] and not ELIG['SK-06'][0]

# 同类直接递补：缺货消耗品、违规玩具各取同类合格候选最高分
def best_same_cat(cat):
    arr = [p for p in CAND.values() if p['cat'] == cat and ELIG[p['sku']][0]]
    return max(arr, key=lambda p: p['m']['priority'])
DIRECT = OrderedDict([
    ('NB-DB03', best_same_cat('消耗品')['sku']),
    ('TOY-BL01', best_same_cat('玩具')['sku']),
])
assert DIRECT == {'NB-DB03': 'NB-DB04', 'TOY-BL01': 'TOY-MC01'}

# 低分置换：非固定原排未来商品中优先级<70，最多2个，由未使用合格候选最高分补入
PINNED = {'CS-200': 14, 'FM-01': 15}
remaining_originals = [sku for sku in ORIG if sku not in DIRECT]
low_out = sorted([sku for sku in remaining_originals if sku not in PINNED and ORIG[sku]['m']['priority'] < LOW_SCORE_CUT],
                 key=lambda s: ORIG[s]['m']['priority'])[:MAX_LOW_SUBSTITUTE]
assert low_out == ['SW-60', 'BB-Rain'], low_out
used = set(DIRECT.values())
replacement_pool = sorted([p for p in CAND.values() if p['sku'] not in used and ELIG[p['sku']][0]],
                          key=lambda p: -p['m']['priority'])
low_in = [p['sku'] for p in replacement_pool[:len(low_out)]]
assert low_in == ['BF-250', 'TS-03'], low_in
assert round(ORIG['BS-4P']['m']['priority'], 1) == 74.3  # 边界品高于70保留

# ============ 多约束排序与验证 ============
# 先确定商品全集，再按ER-07构造位序：固定承诺→救急双位→同类承接→原位保留→补券后落位→收口约束。
orig_order = list(ORIG.keys())
positions = list(range(9, 19))
orig_by_pos = dict(zip(positions, orig_order))
final_set = set(remaining_originals) - set(low_out) | set(DIRECT.values()) | set(low_in)
assert len(final_set) == 10

# 救急位资格：21:12决策时只能使用22:00前已到账券量
def rescue_eligible(p):
    inv_need = RESCUE_HIGH_STOCK if high_ticket(p) else RESCUE_NORMAL_STOCK
    coupon_need = RESCUE_HIGH_COUPON if high_ticket(p) else RESCUE_NORMAL_COUPON
    return net_inv(p) >= inv_need and (not p['commit'] or p['coupon0'] >= coupon_need)

assert rescue_eligible(ALL['NB-DB04']) and rescue_eligible(ALL['CM-90'])
assert not rescue_eligible(ALL['BF-250']) and ALL['BF-250']['coupon0'] == 170
assert not rescue_eligible(ALL['TOY-MC01']) and ALL['TOY-MC01']['coupon0'] == 180
assert net_inv(ALL['HT-02']) == 132 and not rescue_eligible(ALL['HT-02'])
assert ALL['BF-250']['coupon0'] + ALL['BF-250']['replen'] == 410

# 1) 救急双位：排除固定锚点，按优先级、救急资格、position8出行类目过渡与相邻类目约束选择。
rescue_pool = sorted([ALL[s] for s in final_set if s not in PINNED], key=lambda p: -p['m']['priority'])
r1 = next(p for p in rescue_pool if rescue_eligible(p) and p['cat'] != '出行')
r2 = next(p for p in rescue_pool if p['sku'] != r1['sku'] and rescue_eligible(p) and p['cat'] != r1['cat'])
assign = {9: r1['sku'], 10: r2['sku'], 14: 'CS-200', 15: 'FM-01'}
assert [r1['sku'], r2['sku']] == ['NB-DB04', 'CM-90']

# 2) position11由违规玩具的同类递补承接；position12保留原排且无类目/高价冲突的MB-300。
toy_repl = DIRECT['TOY-BL01']
assert toy_repl in final_set and ALL[toy_repl]['cat'] != ALL[assign[10]]['cat']
assign[11] = toy_repl
pos12_sku = orig_by_pos[12]
assert pos12_sku in final_set and ALL[pos12_sku]['cat'] != ALL[assign[11]]['cat']
assert not (high_ticket(ALL[pos12_sku]) and high_ticket(ALL[assign[11]]))
assign[12] = pos12_sku

# 3) position13是22:00补券后首发位：选择补券前后跨越救急券门槛的最高分未排商品。
remaining = final_set - set(assign.values())
def coupon_crosses_rescue(p):
    return p['commit'] and p['coupon0'] < RESCUE_NORMAL_COUPON and p['coupon0'] + p['replen'] >= RESCUE_NORMAL_COUPON
coupon_delayed = sorted((ALL[s] for s in remaining if coupon_crosses_rescue(ALL[s])), key=lambda p: -p['m']['priority'])
assert coupon_delayed and coupon_delayed[0]['sku'] == 'BF-250'
assign[13] = coupon_delayed[0]['sku']
# BF-250喂养位同时把position12与position14两个出行高价品隔开。
assert ALL[assign[13]]['cat'] != ALL[assign[12]]['cat'] and ALL[assign[13]]['cat'] != ALL[assign[14]]['cat']

# 4) 收口段：position17唯一福利品、position18唯一符合价位/非高价的收官品，剩余商品落position16。
remaining = final_set - set(assign.values())
welfare = [s for s in remaining if ALL[s]['price'] <= 30]
assert welfare == ['TS-03']
assign[17] = welfare[0]
remaining.remove(assign[17])
closing = [s for s in remaining if ALL[s]['price'] <= 150 and not high_ticket(ALL[s])]
assert closing == ['NP-01']
assign[18] = closing[0]
remaining.remove(assign[18])
assert len(remaining) == 1
assign[16] = next(iter(remaining))
FINAL_ORDER = [assign[pos] for pos in positions]
assert FINAL_ORDER == ['NB-DB04', 'CM-90', 'TOY-MC01', 'MB-300', 'BF-250', 'CS-200', 'FM-01', 'BS-4P', 'TS-03', 'NP-01']
assert set(FINAL_ORDER) == final_set and len(FINAL_ORDER) == 10

def pos_time(pos):
    minute = 20 * 60 + (pos - 1) * 10
    end = minute + 10
    return f'{minute//60:02d}:{minute%60:02d}-{end//60:02d}:{end%60:02d}'

def pos_start_minute(pos):
    return 20 * 60 + (pos - 1) * 10

def effective_coupon(p, pos):
    return p['coupon0'] + (p['replen'] if pos_start_minute(pos) >= 22 * 60 else 0)

def normal_pass(p, pos):
    inv_need = HIGH_STOCK_MIN if high_ticket(p) else NORMAL_STOCK_MIN
    return net_inv(p) >= inv_need and (not p['commit'] or effective_coupon(p, pos) >= NORMAL_COUPON_MIN)

assert all(normal_pass(ALL[sku], pos) for sku, pos in zip(FINAL_ORDER, positions))

orig_cats = ['出行'] + [ORIG[s]['cat'] for s in orig_order]       # position8=HT-01出行 + 原9~18
adj_cats = ['出行'] + [ALL[s]['cat'] for s in FINAL_ORDER]
def same_adjacent(cats):
    return sum(1 for a, b in zip(cats, cats[1:]) if a == b)
orig_cat_conflicts = same_adjacent(orig_cats)
adj_cat_conflicts = same_adjacent(adj_cats)
assert (orig_cat_conflicts, adj_cat_conflicts) == (1, 0)

orig_high_flags = [False] + [high_ticket(ORIG[s]) for s in orig_order]
adj_high_flags = [False] + [high_ticket(ALL[s]) for s in FINAL_ORDER]
def high_adjacent(flags):
    return sum(1 for a, b in zip(flags, flags[1:]) if a and b)
orig_high_conflicts = high_adjacent(orig_high_flags)
adj_high_conflicts = high_adjacent(adj_high_flags)
assert (orig_high_conflicts, adj_high_conflicts) == (0, 0)

orig_welfare_pos = [pos for pos, sku in zip(positions, orig_order) if ORIG[sku]['price'] <= 30]
adj_welfare_pos = [pos for pos, sku in zip(positions, FINAL_ORDER) if ALL[sku]['price'] <= 30]
orig_welfare_gap = max(b - a for a, b in zip(orig_welfare_pos, orig_welfare_pos[1:]))
adj_welfare_gap = max(b - a for a, b in zip(adj_welfare_pos, adj_welfare_pos[1:]))
assert (orig_welfare_pos, adj_welfare_pos, orig_welfare_gap, adj_welfare_gap) == ([13, 18], [13, 17], 5, 4)

orig_rescue_avg = (ORIG['CM-90']['m']['priority'] + ORIG['NB-DB03']['m']['priority']) / 2
adj_rescue_avg = (ALL['NB-DB04']['m']['priority'] + ALL['CM-90']['m']['priority']) / 2
assert (round(orig_rescue_avg, 1), round(adj_rescue_avg, 1)) == (87.6, 96.1)

# ============ 场次原排 ============
EXECUTED = [
    (1, 'NB-DB01', '日用纸尿裤S码', '消耗品', 69, '开场引流', '已执行'),
    (2, 'BF-150', '防胀气奶瓶150ml', '喂养', 59, '开场承接', '已执行'),
    (3, 'FW-80', '婴儿湿巾80抽', '消耗品', 19.9, '刚需转化', '已执行'),
    (4, 'SC-250', '吸管杯250ml', '喂养', 69, '连带喂养', '已执行'),
    (5, 'BB-1000', '轻便婴儿车', '出行', 999, '高客单主推', '已执行'),
    (6, 'FM-02', '辅食料理机', '喂养', 299, '喂养转化', '已执行'),
    (7, 'BC-02', '婴儿洗发沐浴泡泡', '洗护', 49.9, '洗护连带', '已执行'),
    (8, 'HT-01', '婴儿背带', '出行', 199, '当前冻结位', '正在执行'),
]
SLOT_ROLE = {
    9: '救急位R1·稳库存主推', 10: '救急位R2·高承接锚点', 11: '类目承接·玩具替补',
    12: '高客单承接', 13: '22:00券补货首发', 14: '平台资源位承诺',
    15: '营养师连线承诺', 16: '连带冲刺', 17: '福利收口前垫', 18: '收官收口',
}
UPCOMING_POSITIONS = list(zip(positions, orig_order))

# ============ 附件01 原排品与商品实时状态 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '原排品序表'
write_title(ws, f'{BRAND} · 附件01 原排品与商品实时状态（{LIVE_ID}，21:12冻结线）', 10)
ws.append([])
hdr = ['位序', '时间', '时段角色', 'SKU', '商品名称', '类目', '直播价(¥)', '执行状态', '是否可调整', '固定承诺/备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for pos, sku, name, cat, price, role, state in EXECUTED:
    ws.append([pos, pos_time(pos), role, sku, name, cat, price, state, '否', '冻结：已执行/正在执行'])
for pos, sku in UPCOMING_POSITIONS:
    p = ORIG[sku]
    note = '平台资源位固定' if sku == 'CS-200' else ('营养师连线固定' if sku == 'FM-01' else '')
    ws.append([pos, pos_time(pos), SLOT_ROLE[pos], sku, p['name'], p['cat'], p['price'], '待执行', '是', note])
autowidth(ws, [7, 14, 24, 12, 24, 10, 10, 10, 10, 24]); wrap_all(ws, 4)

ws = wb.create_sheet('未来商品实时指标')
write_title(ws, '第9~18位商品转化指标（近4场+本场预热合并口径；CTR/CVR/GPM/退款率按ER-04复算）', 17)
ws.append([])
hdr = ['SKU', '商品名称', '类目', '直播价', '曝光', '点击', '订单', 'GMV', '退款订单', 'CTR%', '转化率%', 'GPM', '退款率%', '流量承接分', '转化分', '库存/券/稳定分', '应急优先级分']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku in orig_order:
    p, m = ORIG[sku], ORIG[sku]['m']
    ws.append([sku, p['name'], p['cat'], p['price'], p['imp'], p['clicks'], p['orders'], p['gmv'], p['refunds'],
               round(m['ctr']*100, 1), round(m['cvr']*100, 1), round(m['gpm'], 1), round(m['refund']*100, 1),
               round(m['flow'], 1), round(m['conv'], 1),
               f"{round(m['inv_score'],1)}/{round(m['coupon_score'],1)}/{round(m['stability'],1)}", round(m['priority'], 1)])
autowidth(ws, [12, 24, 10, 9, 9, 8, 8, 11, 9, 8, 9, 10, 9, 11, 9, 18, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('库存券快照')
write_title(ws, '第9~18位库存券快照（净可售=库存-锁定-安全库存；快照时间21:12）', 11)
ws.append([])
hdr = ['SKU', '商品名称', '库存', '锁定订单', '安全库存', '净可售', '券价承诺', '当前券余量', '22:00补券', '合规状态', '快照结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku in orig_order:
    p = ORIG[sku]
    if sku == 'NB-DB03': conclusion = '缺货硬触发：36<80'
    elif sku == 'TOY-BL01': conclusion = '违规下架硬触发'
    else: conclusion = '基础可执行'
    ws.append([sku, p['name'], p['on_hand'], p['locked'], p['safety'], net_inv(p), '是' if p['commit'] else '否',
               p['coupon0'], p['replen'], p['compliance'], conclusion])
autowidth(ws, [12, 24, 8, 9, 9, 9, 9, 11, 10, 12, 24]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件01_原排品与商品实时状态.xlsx')); print('att01 done')

# ============ 附件02 应急事件与流量快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '应急事件时间线'
write_title(ws, f'{BRAND} · 附件02 应急事件与五分钟流量快照（21:12场控台证据）', 8)
ws.append([])
hdr = ['事件ID', '时间', '触发源', '对象', '原始证据', '严重度', '判定', '处置要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
events = [
    ('E-01', '21:12:08', '缺货', 'NB-DB03', '库存128-锁定62-安全30=净可售36', 'P1', '净可售<80，强制移除', '同类消耗品递补'),
    ('E-02', '21:12:35', '违规下架', 'TOY-BL01', '平台商品状态=违规下架；原因=绝对化宣传复核不通过', 'P1', '合规硬阻断，强制移除', '同类合规玩具递补'),
    ('E-03', '21:12:50', '流量跳水', '直播间', '在线18,600→12,840；CTR/GPM连续两个窗口<70%目标', 'P1', '进入流量救急模式', '救急双位+低分置换'),
]
for e in events: ws.append(list(e))
autowidth(ws, [9, 10, 10, 12, 56, 8, 26, 24]); wrap_all(ws, 4)

ws = wb.create_sheet('五分钟流量快照')
write_title(ws, '五分钟流量快照（在线目标18,000；CTR目标8%；GPM目标500；无零在线/心跳中断）', 12)
ws.append([])
hdr = ['窗口', '在线人数', '在线达成率%', '商品卡曝光', '商品卡点击', 'CTR%', 'CTR目标达成%', '窗口GMV', 'GPM', 'GPM目标达成%', '连续表现', '预警']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for x in flow_calc:
    verdict = '正常' if x['ctr_rate'] >= 0.7 and x['gpm_rate'] >= 0.7 else '连续低于70%'
    alert = '绿' if verdict == '正常' else '红'
    ws.append([x['window'], x['online'], round(x['online_rate']*100, 1), x['imp'], x['clicks'],
               round(x['ctr']*100, 1), round(x['ctr_rate']*100, 1), x['gmv'], round(x['gpm'], 1),
               round(x['gpm_rate']*100, 1), verdict, alert])
autowidth(ws, [14, 10, 12, 12, 11, 8, 13, 11, 9, 14, 16, 8]); wrap_all(ws, 4)

ws = wb.create_sheet('触发复核')
ws.append(['触发源', '规则阈值', '实测值/计算', '结论', '排除项']); style_header(ws, 1, 5)
for row in [
    ('缺货', '普通品净可售<80', 'NB-DB03：128-62-30=36', '触发P1，移除', '非延迟同步：连续两次库存接口一致'),
    ('违规下架', '平台状态=违规下架', 'TOY-BL01状态=违规下架', '触发P1，移除', '非自主售罄/非临时隐藏'),
    ('流量跳水', '10分钟在线降幅≥25%且持续2个5分钟窗口', '18,600→12,840，降幅31.0%；CTR 5.5/5.1%，GPM 330/310', '触发P1，进入救急模式', '无零在线、推流心跳正常，排除技术断流'),
]: ws.append(list(row))
autowidth(ws, [12, 34, 52, 24, 42]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件02_应急事件与流量快照.xlsx')); print('att02 done')

# ============ 附件03 应急调序规则ER ============
RULES = [
    ('ER-01', '调整范围与冻结线', '21:12触发后，position1~7已执行与position8正在执行全部冻结；仅position9~18可调整；固定承诺位先锁定', '防止改写历史或打断当前讲品'),
    ('ER-02', '三触发源判定', '缺货=净可售低于普通80/高价60；违规下架=平台状态硬阻断；流量跳水=10分钟在线降幅≥25%且持续2个5分钟窗口，或CTR/GPM连续两个窗口低于70%目标', '三触发源均须留证据'),
    ('ER-03', '候选递补资格', '候选须合规正常、净可售达普通80/高价60、券价承诺品当前券≥100、商品链接库存价格同步且主播脚本已准备；任一不满足即排除', '资格先于分数'),
    ('ER-04', '应急优先级分', '优先级=30%流量承接+25%转化+20%库存+15%券+10%稳定；流量承接按CTR目标8%与类目GPM基准加权；低分置换阈值<70且最多2个', '防止高价品因GPM天然占优'),
    ('ER-05', '排序硬约束', 'CS-200固定position14、FM-01固定position15；相邻类目不得相同；直播价≥300高价品不得相邻；position18价格≤150且非高价；position17须有≤30元福利品', '硬约束优先于分数'),
    ('ER-06', '库存券时间约束', '救急位普通品净可售≥200且券≥200，高价品净可售≥100且券≥120；普通位净可售≥80/高价≥60且券≥100；22:00补券只对该时点后生效；券不足高优先品后移到补券后首个可行位', '不得用未到账券支撑救急位'),
    ('ER-07', '排序方法', '先固定承诺→再选救急双位→同类递补承接原位→无冲突商品尽量保留原相对位→券补货品落补券后→收口段按类目/福利/收官约束重排', '应急调整遵循最小扰动'),
    ('ER-08', '连续性验证与回退', '执行前验证可执行位、固定承诺、类目相邻、高价相邻、福利间隔、救急双位均分、库存券冲突；任一FAIL重排；补券未到账时启用下一合格备份并重跑验证', '全部PASS才可21:20执行'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'ER规则'
write_title(ws, f'{BRAND} · 附件03 应急调序规则ER-01~08（大促突发缺货/下架/跳水专用）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 18, 100, 32]); wrap_all(ws, 4)

ws = wb.create_sheet('公式与阈值')
ws.append(['项目', '口径/阈值']); style_header(ws, 1, 2)
formula_rows = [
    ('净可售', '库存-锁定订单-安全库存'),
    ('CTR', '商品卡点击/商品卡曝光；目标8%'),
    ('转化率', '订单/商品卡点击；目标10%'),
    ('GPM', 'GMV/商品卡曝光×1000；直播间目标500；类目基准见下行'),
    ('退款率', '退款订单/订单'),
    ('类目GPM基准', '消耗品500/喂养350/玩具450/家居800/出行3000/配件100/洗护200'),
    ('流量承接分', 'min(100,(0.6×CTR/8%+0.4×GPM/类目基准)×100)'),
    ('优先级分', '30%流量承接+25%转化+20%库存+15%券+10%稳定'),
    ('基础资格', '普通品净可售≥80/高价品≥60；券价承诺品券≥100；合规正常'),
    ('救急位资格', '普通品净可售≥200且券≥200；高价品净可售≥100且券≥120'),
]
for row in formula_rows: ws.append(list(row))
autowidth(ws, [18, 110]); wrap_all(ws, 2)

ws = wb.create_sheet('冲突消解优先级')
ws.append(['优先级', '约束层', '处理原则']); style_header(ws, 1, 3)
for row in [
    (1, '冻结线/固定承诺', 'position1~8不可改；CS-200/FM-01不可移动'),
    (2, '硬触发移除', '缺货与违规下架商品不得继续占位'),
    (3, '库存券硬门槛', '救急位与普通位分别校验；未到账补券不计入'),
    (4, '节奏硬约束', '类目不相邻、高价不相邻、福利与收官约束'),
    (5, '时间冲突', '券不足高优先品后移至22:00补券后首个可行位'),
    (6, '优先级分', '同一可行位集合内按应急优先级分由高到低'),
    (7, '最小扰动', '无冲突商品保留原相对位，避免过度重组'),
]: ws.append(list(row))
autowidth(ws, [8, 18, 90]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_应急调序规则ER.xlsx')); print('att03 done')

# ============ 附件04 候选递补池与库存券约束 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选转化指标'
write_title(ws, f'{BRAND} · 附件04 候选递补池与库存券约束（8个候选，21:12快照）', 17)
ws.append([])
hdr = ['SKU', '商品名称', '类目', '直播价', '曝光', '点击', '订单', 'GMV', '退款订单', 'CTR%', '转化率%', 'GPM', '退款率%', '流量承接分', '转化分', '库存/券/稳定分', '应急优先级分']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, p in CAND.items():
    m = p['m']
    ws.append([sku, p['name'], p['cat'], p['price'], p['imp'], p['clicks'], p['orders'], p['gmv'], p['refunds'],
               round(m['ctr']*100, 1), round(m['cvr']*100, 1), round(m['gpm'], 1), round(m['refund']*100, 1),
               round(m['flow'], 1), round(m['conv'], 1),
               f"{round(m['inv_score'],1)}/{round(m['coupon_score'],1)}/{round(m['stability'],1)}", round(m['priority'], 1)])
autowidth(ws, [12, 24, 10, 9, 9, 8, 8, 11, 9, 8, 9, 10, 9, 11, 9, 18, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('候选资格核验')
write_title(ws, '资格核验（合规→基础库存券→救急位库存券；救急券按22:00前当前余量）', 13)
ws.append([])
hdr = ['SKU', '合规状态', '库存', '锁定', '安全库存', '净可售', '当前券', '22:00补券', '基础资格', '救急位资格(22:00前)', '核验结论', '主要限制', '脚本准备']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, p in CAND.items():
    ok, reason = ELIG[sku]
    rescue_ok = rescue_eligible(p)
    if sku == 'BF-250': limit = '券170<救急200；22:00后有效410'
    elif sku == 'HT-02': limit = '净可售132<普通救急200'
    elif sku == 'FS-09': limit = '净可售65<基础80'
    elif sku == 'SK-06': limit = '资质复核中'
    else: limit = '无硬阻断'
    ws.append([sku, p['compliance'], p['on_hand'], p['locked'], p['safety'], net_inv(p), p['coupon0'], p['replen'],
               'PASS' if ok else 'FAIL', 'PASS' if rescue_ok else 'FAIL', reason, limit, '已准备'])
autowidth(ws, [12, 12, 8, 8, 9, 9, 8, 10, 10, 18, 24, 30, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('券补货与供应约束')
ws.append(['SKU', '约束类型', '约束内容', '生效时间', '场控注意']); style_header(ws, 1, 5)
for row in [
    ('BF-250', '券补货', '当前券170，22:00补券240，补后有效410；券后价为主卖点', '22:00', '不得占21:20/21:30救急位'),
    ('TOY-MC01', '券补货', '当前券180，22:00补券80；当前券低于救急200但达普通位100', '22:00', '可放普通承接位'),
    ('NB-DB04', '库存保障', '净可售340，仓内可30分钟内追加同步200', '即时', '适合救急位'),
    ('TS-03', '福利库存', '净可售510且券330，适合低决策成本福利位', '即时', '避免与NB-DB04相邻同类'),
    ('HT-02', '救急库存不足', '净可售132低于普通救急位200，仅可作普通备份', '即时', '回退时使用'),
    ('FS-09', '基础库存不足', '净可售65低于基础80', '即时', '本场禁用'),
    ('SK-06', '资质复核', '润肤乳资质复核中，未恢复前不得上链接', '待定', '本场禁用'),
]: ws.append(list(row))
autowidth(ws, [12, 16, 70, 10, 30]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_候选递补池与库存券约束.xlsx')); print('att04 done')

# ============ 附件05 时段承诺与节奏连续性基准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '讲品时段角色'
write_title(ws, f'{BRAND} · 附件05 时段承诺与节奏连续性基准（position9~18）', 7)
ws.append([])
hdr = ['位序', '时间', '时段角色', '角色目标', '类目要求', '价格/库存要求', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
role_rows = [
    (9, '快速止跌，优先高优先级且库存券充足', '不得与position8出行同类', '普通品净可售≥200且券≥200/高价品净可售≥100且券≥120', '救急R1'),
    (10, '承接救急流量，允许高价锚点', '不得与position9同类', '同救急位门槛', '救急R2'),
    (11, '承接原玩具位，保持类目节奏', '优先同类合规递补', '普通位门槛', '玩具替补'),
    (12, '高客单承接但不与相邻高价品连排', '避开出行相邻', '高价品净可售≥60', '高客单'),
    (13, '22:00券补货首发，修复转化', '喂养/低决策成本优先', '补券后券≥200优先', '券补货'),
    (14, '平台资源位承诺', '固定CS-200出行', '不可移动', '硬承诺'),
    (15, '营养师连线承诺', '固定FM-01喂养', '不可移动', '硬承诺'),
    (16, '连带冲刺', '不得与position15喂养同类', '普通位门槛', '连带'),
    (17, '福利收口前垫', '不得与相邻同类', '须有≤30元福利品', '福利'),
    (18, '收官收口', '不得与position17同类', '价格≤150且非高价，库存充足', '收官'),
]
for pos, goal, catreq, pricereq, note in role_rows:
    ws.append([pos, pos_time(pos), SLOT_ROLE[pos], goal, catreq, pricereq, note])
autowidth(ws, [7, 14, 24, 42, 28, 42, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('固定承诺')
ws.append(['承诺ID', '位序/时间', '对象', '承诺来源', '约束', '违约后果']); style_header(ws, 1, 6)
for row in [
    ('C-01', 'position14 22:10-22:20', 'CS-200提篮式安全座椅', '抖音商城大促资源位+主播已口播预告', '位序与时间不可移动', '资源位违约并影响平台核销'),
    ('C-02', 'position15 22:20-22:30', 'FM-01婴幼儿米粉', '营养师连线脚本+会员群预告', '位序与时间不可移动', '专家连线空档与会员投诉'),
    ('C-03', 'position17 22:40-22:50', '福利收口前垫位', '大促节奏模板', '须有≤30元低决策成本商品', '收口转化断层'),
    ('C-04', 'position18 22:50-23:00', '收官位', '大促节奏模板', '价格≤150且非高价大件', '下播前决策成本过高'),
]: ws.append(list(row))
autowidth(ws, [9, 24, 26, 42, 28, 32]); wrap_all(ws, 2)

ws = wb.create_sheet('连续性验证口径')
ws.append(['验证项', '口径', 'PASS阈值', '验证时点']); style_header(ws, 1, 4)
for row in [
    ('可执行位', 'position9~18中合规正常且库存券达基础门槛的位数', '10/10', '执行前'),
    ('固定承诺', 'CS-200/FM-01位序与时间不变', '2/2', '执行前'),
    ('类目相邻', 'position8~18相邻类目相同计数', '0', '执行前'),
    ('高价相邻', '直播价≥300商品相邻计数', '0且不高于调整前', '执行前'),
    ('福利间隔', '≤30元福利品位序差最大值', '≤5', '执行前'),
    ('救急双位均分', 'position9/10应急优先级分均值', '高于调整前且≥75', '执行前'),
    ('库存券冲突', '最终位序中不满足对应位库存券门槛的位数', '0', '执行前'),
    ('回退预案', '补券未到账/库存再变化时下一合格备份', '至少1个且重跑验证', '执行前'),
]: ws.append(list(row))
autowidth(ws, [16, 64, 28, 12]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_时段承诺与节奏连续性基准.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '应急触发判定'
write_title(ws, f'{BRAND} · 大促应急商品顺序重组方案（{LIVE_ID} · 21:12触发/21:20执行）', 6)
ws.append([])
hdr = ['触发源', '对象', '量化计算/证据', '阈值', '结论', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
    ('缺货', 'NB-DB03', '净可售=128-62-30=36', '普通品<80', 'P1触发', '强制移除，同类消耗品递补'),
    ('违规下架', 'TOY-BL01', '平台状态=违规下架；E-02', '状态硬阻断', 'P1触发', '强制移除，同类合规玩具递补'),
    ('流量跳水', '直播间', '在线18,600→12,840，降幅31.0%；CTR 5.5/5.1%；GPM 330/310', '降幅≥25%且连续2窗口；或CTR/GPM<70%目标', 'P1触发', '进入救急排序模式'),
    ('技术断流排除', '直播间', '无零在线；推流心跳正常', '零在线/心跳中断', '未触发', '不按断流预案停播'),
]: ws.append(list(row))
autowidth(ws, [14, 14, 58, 36, 12, 34]); wrap_all(ws, 4)

ws = wb.create_sheet('递补候选评估')
hdr = ['SKU', '商品', '类目', '优先级分', '净可售', '当前券', '22:00后有效券', '基础资格', '救急资格', '处理结论', '原因']
ws.append(hdr); style_header(ws, 1, len(hdr))
conclusion = {
    'NB-DB04': '入选-同类递补缺货品', 'TOY-MC01': '入选-同类递补违规品',
    'BF-250': '入选-低分置换/补券后落位', 'TS-03': '入选-低分置换/福利位',
    'BC-01': '未选-回退备份', 'HT-02': '未选-普通位备份',
    'FS-09': '排除-库存不足', 'SK-06': '排除-资质复核中',
}
for sku, p in CAND.items():
    ok, reason = ELIG[sku]
    ws.append([sku, p['name'], p['cat'], round(p['m']['priority'], 1), net_inv(p), p['coupon0'], p['coupon0'] + p['replen'],
               'PASS' if ok else 'FAIL', 'PASS' if rescue_eligible(p) else 'FAIL', conclusion[sku], reason if ok else reason])
autowidth(ws, [12, 24, 10, 10, 9, 9, 13, 10, 10, 30, 34]); wrap_all(ws, 2)

ws = wb.create_sheet('调整前后顺序对比')
hdr = ['位序', '时间', '原排SKU', '原排商品/类目', '原排状态', '新排SKU', '新排商品/类目', '价格', '优先级分', '净可售', '有效券', '调整动作']
ws.append(hdr); style_header(ws, 1, len(hdr))
actions = {
    9: '新增递补并前置救急', 10: '原第9位顺延1位作高价锚点', 11: '同类合规递补', 12: '保留原位',
    13: '低分置换+22:00补券后首发', 14: '固定承诺保留', 15: '固定承诺保留',
    16: '原第17位前移消解家居相邻', 17: '新增置换作福利位', 18: '原第16位顺延收官',
}
for pos, old_sku, new_sku in zip(positions, orig_order, FINAL_ORDER):
    old, new = ORIG[old_sku], ALL[new_sku]
    old_state = '缺货移除' if old_sku == 'NB-DB03' else ('违规移除' if old_sku == 'TOY-BL01' else ('低分出列' if old_sku in low_out else '可执行'))
    ws.append([pos, pos_time(pos), old_sku, f"{old['name']}/{old['cat']}", old_state,
               new_sku, f"{new['name']}/{new['cat']}", new['price'], round(new['m']['priority'], 1), net_inv(new), effective_coupon(new, pos), actions[pos]])
autowidth(ws, [7, 14, 12, 28, 12, 12, 28, 9, 10, 9, 9, 42]); wrap_all(ws, 2)

ws = wb.create_sheet('多约束冲突消解')
hdr = ['冲突/约束', '调整前问题', '消解动作', '调整后结果', '验证']
ws.append(hdr); style_header(ws, 1, len(hdr))
for row in [
    ('缺货硬冲突', 'NB-DB03净可售36<80仍占第10位', '移除并由NB-DB04同类递补，前置第9位', 'NB-DB04净可售340/券280达救急门槛', 'PASS'),
    ('合规硬冲突', 'TOY-BL01违规下架仍占第11位', '移除并由TOY-MC01同类递补', 'TOY-MC01合规正常且第11位承接原玩具节奏', 'PASS'),
    ('券时间冲突', 'BF-250分数94.1但22:00前券170<救急200', '不占第9/10位，等22:00补券240后落第13位', '第13位有效券410≥200', 'PASS'),
    ('救急库存限制', 'HT-02净可售132<普通救急位200', '不进救急双位，仅保留普通备份', '无库存冲突', 'PASS'),
    ('出行高价相邻风险', 'MB-300与CS-200同为出行高价且之间原节奏受扰', 'BF-250喂养位插在第13位', 'position12/14不相邻且类目被隔开', 'PASS'),
    ('固定承诺冲突', 'CS-200/FM-01已对外承诺', '锁position14/15，其余商品绕排', '2/2承诺保留', 'PASS'),
    ('收口家居相邻', '原position16/17=NP-01/BS-4P均家居', '重排BS-4P→TS-03→NP-01', '家居/消耗品/家居交替且第18位129元收官', 'PASS'),
]: ws.append(list(row))
autowidth(ws, [18, 48, 48, 48, 10]); wrap_all(ws, 2)

ws = wb.create_sheet('节奏连续性验证')
hdr = ['验证项', '调整前', '调整后', 'PASS阈值', '结论']
ws.append(hdr); style_header(ws, 1, len(hdr))
validation_rows = [
    ('可执行位', '8/10', '10/10', '10/10', 'PASS'),
    ('固定承诺保留', '2/2', '2/2', '2/2', 'PASS'),
    ('position8到position9类目过渡', '出行→家居（不同）', '出行→消耗品（不同）', '不同类', 'PASS'),
    ('类目相邻冲突', orig_cat_conflicts, adj_cat_conflicts, '0', 'PASS'),
    ('高价大件相邻冲突', orig_high_conflicts, adj_high_conflicts, '0且不恶化', 'PASS'),
    ('福利位最大间隔', orig_welfare_gap, adj_welfare_gap, '≤5', 'PASS'),
    ('救急双位平均优先级', round(orig_rescue_avg, 1), round(adj_rescue_avg, 1), '高于调整前且≥75', 'PASS'),
    ('库存券冲突位数', '2个硬触发位不可执行', 0, '0', 'PASS'),
    ('回退预案', '无', 'BF-250补券未到账→与TS-03换位；若BF券<100则由BC-01兜底并重跑ER-08', '至少1个', 'PASS'),
]
for row in validation_rows: ws.append(list(row))
autowidth(ws, [24, 28, 46, 24, 10]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '大促应急商品顺序重组方案.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
    ('live_id', LIVE_ID),
    ('trigger_time', TRIGGER_TIME),
    ('frozen_positions', {'executed': '1-7', 'in_progress': 8, 'adjustable': '9-18'}),
    ('triggers', OrderedDict([
        ('stockout', OrderedDict([('sku', 'NB-DB03'), ('net_available', 36), ('threshold', 80), ('formula', '128-62-30=36')])),
        ('violation', OrderedDict([('sku', 'TOY-BL01'), ('status', '违规下架')])),
        ('traffic_drop', OrderedDict([('online_from', 18600), ('online_to', 12840), ('drop_pct', round(online_drop*100, 1)),
                                      ('ctr_last2_pct', [5.5, 5.1]), ('gpm_last2', [330, 310]),
                                      ('ctr_target', 8.0), ('gpm_target', 500)])),
    ])),
    ('priority_scores', OrderedDict((sku, round(ALL[sku]['m']['priority'], 1)) for sku in EXPECT_SCORES)),
    ('candidate_scores', OrderedDict((sku, round(p['m']['priority'], 1)) for sku, p in CAND.items())),
    ('candidate_eligibility', OrderedDict((sku, OrderedDict([('eligible', v[0]), ('reason', v[1]), ('net', net_inv(CAND[sku])),
                                                              ('rescue_eligible', rescue_eligible(CAND[sku]))])) for sku, v in ELIG.items())),
    ('direct_replacements', DIRECT),
    ('low_score_substitutions', OrderedDict([('out', low_out), ('in', low_in), ('threshold', LOW_SCORE_CUT), ('max_count', MAX_LOW_SUBSTITUTE)])),
    ('final_order', OrderedDict((str(pos), sku) for pos, sku in zip(positions, FINAL_ORDER))),
    ('coupon_resolution', OrderedDict([('BF-250_before22', 170), ('BF-250_replenish', 240), ('BF-250_after22', 410),
                                        ('rescue_normal_coupon_min', 200), ('position', 13)])),
    ('inventory_resolution', OrderedDict([('HT-02_net', 132), ('rescue_normal_stock_min', 200), ('FS-09_net', 65), ('base_normal_stock_min', 80)])),
    ('continuity', OrderedDict([
        ('executable_before', '8/10'), ('executable_after', '10/10'),
        ('pinned_preserved', '2/2'), ('category_conflicts_before', orig_cat_conflicts),
        ('category_conflicts_after', adj_cat_conflicts), ('high_ticket_conflicts_before', orig_high_conflicts),
        ('high_ticket_conflicts_after', adj_high_conflicts), ('welfare_gap_before', orig_welfare_gap),
        ('welfare_gap_after', adj_welfare_gap), ('rescue_avg_before', round(orig_rescue_avg, 1)),
        ('rescue_avg_after', round(adj_rescue_avg, 1)), ('inventory_coupon_conflicts_after', 0),
    ])),
    ('backup_plan', '若22:00补券未到账，BF-250取消券后价首发并与TS-03换位；若BF-250券量亦低于100，则由BC-01兜底并重跑ER-08'),
    ('closure', '三触发源闭合：缺货36<80+违规下架+流量降幅31.0%；最终10/10可执行，类目冲突1→0，救急均分87.6→96.1'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
print('final order:', ' / '.join(FINAL_ORDER))
print('traffic drop:', round(online_drop*100, 1), 'rescue avg:', round(orig_rescue_avg, 1), '->', round(adj_rescue_avg, 1))
