#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037477777198884 定义客户阶段目标（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby客户运营中心，会员等级体系V2.0将于2026-01-01生效（权益新规）。
# 旧体系（普/银/金/铂）等级不再顺延，120名会员按新规有效GMV+订单数口径重新定级，
# 输出新旧迁移矩阵、晋级候选池、跃迁目标（基线×权益提升系数）、季度分解与激励预算核对。
# 自包含：会员/订单/规则全部内联；样式助手复用 tmp/package_template/xlsx_common.py
# 所有 golden 数字由本脚本实际计算，保证可复算。
import json, os, sys, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = '2026-01-01'        # 新体系基期基准日
WIN = '2025-01-01~2025-12-31'   # 有效消费统计窗

# ============ 会员底册： (会员ID, 旧等级, 有效GMV(USD), 有效订单数, [(加挂失效单金额,状态),...]) ============
# 顺序即ID顺序；渠道/站点/注册日期按下标确定性分配。
# 旧等级: B=普卡 S=银卡 G=金卡 P=铂金
MEMBERS = []
def add(old, gmv, n, extra=None):
    MEMBERS.append(dict(old=old, gmv=gmv, n=n, extra=extra or []))

# --- 新普卡 40（有效GMV<100）：旧普37 + 旧银掉3 ---
for g in [70.00, 72, 75, 78, 80, 82, 85, 88, 90, 99.90]:   # 普→银候选池10（GMV∈[70,100)，含70.00/99.90边界）
    add('B', g, 1)
for g in [69.90, 12, 15, 18, 20, 22, 25, 28, 30, 32, 35, 38, 40, 42, 45,
          48, 50, 52, 55, 58, 60, 62, 64, 66, 68, 55.50, 33.60]:          # 27人（含69.90临界外）
    add('B', g, 1)
add('S', 65, 1, [(75, '已退款')])       # 旧银→普：复购退款掉级
add('S', 48, 1)                        # 旧银→普
add('S', 0, 0, [(120, '已取消')])      # 旧银→普：唯一订单已取消

# --- 新银卡 45（GMV≥100且未达金卡双门槛）：旧银30 + 旧普升8 + 旧金掉6 + 旧铂掉1 ---
# 旧银30：候选池8（GMV∈[210,300)且订单≥2）+ 非候选22
for g, n in [(210.00, 2), (225, 2), (240, 2), (255, 2), (268, 3), (275, 2), (288, 3), (299.90, 3)]:
    add('S', g, n)                                          # 候选池8（含210.00/299.90边界）
for g, n in [(100.00, 1), (110, 1), (125, 1), (140, 1), (150, 1), (155, 2), (160, 2), (165, 2),
             (175, 2), (180, 2), (185, 2), (190, 1), (195, 2), (200, 2), (205, 2), (208.50, 3),
             (115, 1), (105, 1), (145, 1), (130, 1), (285, 1), (299, 1)]:
    add('S', g, n)                                          # 非候选22（含100.00边界、208.50临界外、285/299订单差2）
_m = next(m for m in MEMBERS if m['old'] == 'S' and m['gmv'] == 140 and m['n'] == 1)
_m['extra'].append((45, '已退款'))                          # 旧银(140,1)加挂退款单：有效仍为1单$140
# 旧普升8：候选池2 + 非候选6
for g, n in [(215, 2), (250, 3), (102, 1), (118, 2), (170, 2), (290, 1), (108, 2), (135, 1)]:
    add('B', g, n)
# 旧金掉6：候选池2 + 非候选4（含退款掉级案例）
for g, n in [(230, 2), (262, 2)]:
    add('G', g, n)
add('G', 280, 1, [(90, '已退款')])      # 旧金→银：复购单退款，有效订单差2出候选池
for g, n in [(155, 1), (120, 2), (299, 1)]:
    add('G', g, n)
add('P', 198, 2)                        # 旧铂→银

# --- 新金卡 25（GMV≥300且订单≥3，未达铂金）：旧金19 + 旧银升5 + 旧铂掉1 ---
# 旧金19：候选池6（GMV∈[560,800)且订单≥5）+ 非候选13
for g, n in [(560.00, 5), (600, 5), (640, 6), (700, 5), (750, 6), (799.50, 8)]:
    add('G', g, n)                                          # 候选池6（含560.00边界、799.50差$0.50）
for g, n in [(300.00, 3), (320, 3), (350, 4), (380, 3), (410, 4), (450, 5), (500, 4),
             (520, 5), (550, 6), (620, 3), (780, 3), (340, 3), (480, 4)]:
    add('G', g, n)                                          # 非候选13（含300.00边界、550 GMV临界、620/780订单差、560订单差见下）
_m = next(m for m in MEMBERS if m['old'] == 'G' and m['gmv'] == 340 and m['n'] == 3)
_m['extra'].append((70, '已退款'))                          # 旧金(340,3)加挂退款单：有效仍为3单$340
# 旧银升5：候选池2 + 非候选3
for g, n in [(590, 5), (660, 6), (310, 3), (400, 4), (560, 4)]:
    add('S', g, n)                                          # (560,4)订单差2非候选
# 旧铂掉1
add('P', 720, 4)                                            # GMV 720<800掉金，订单差2非候选

# --- 新铂金 10（GMV≥800且订单≥6）：旧铂8 + 旧金升2 ---
for g, n in [(800.00, 6), (850, 7), (900, 8), (1000, 9), (1200, 10), (810, 6), (950, 8), (1100, 7)]:
    add('P', g, n)                                          # 含800.00/订单6双边界
for g, n in [(820, 6), (880, 7)]:
    add('G', g, n)

assert len(MEMBERS) == 120, len(MEMBERS)

# ============ 渠道/站点/注册日期（确定性分配） ============
CHANNELS = [('Amazon US', 'US'), ('独立站', 'US/EU'), ('TikTok Shop', 'US'), ('Amazon DE', 'EU'),
            ('天猫国际', 'CN-跨境'), ('Mercado Libre', 'MX'), ('京东国际', 'CN-跨境'),
            ('TikTok Shop UK', 'UK'), ('Amazon UK', 'UK'), ('线下门店', 'CN')]
OLD_TIER = {'B': '普卡', 'S': '银卡', 'G': '金卡', 'P': '铂金'}

def new_tier(gmv, n):
    if gmv >= 800 and n >= 6: return '铂金'
    if gmv >= 300 and n >= 3: return '金卡'
    if gmv >= 100: return '银卡'
    return '普卡'

for i, m in enumerate(MEMBERS, 1):
    m['id'] = 'M%03d' % i
    m['ch'], m['site'] = CHANNELS[(i - 1) % 10]
    m['reg'] = '%d-%02d-15' % (2022 + i % 3, i % 12 + 1)
    m['new'] = new_tier(m['gmv'], m['n'])

TIERS = ['普卡', '银卡', '金卡', '铂金']
dist_new = {t: sum(1 for m in MEMBERS if m['new'] == t) for t in TIERS}
dist_old = {t: sum(1 for m in MEMBERS if OLD_TIER[m['old']] == t) for t in TIERS}
matrix = {o: {t: 0 for t in TIERS} for o in TIERS}
for m in MEMBERS:
    matrix[OLD_TIER[m['old']]][m['new']] += 1
up = sum(1 for m in MEMBERS if TIERS.index(m['new']) > TIERS.index(OLD_TIER[m['old']]))
down = [m for m in MEMBERS if TIERS.index(m['new']) < TIERS.index(OLD_TIER[m['old']])]
same = 120 - up - len(down)

# ============ 候选池（MB-004：GMV≥上级门槛×0.7 且 订单差距≤1单） ============
def pool(member):
    """返回 (目标路径, 缺口GMV) 或 None"""
    g, n = member['gmv'], member['n']
    if member['new'] == '普卡' and 70 <= g < 100:
        return ('普卡→银卡', round(100 - g, 2))
    if member['new'] == '银卡' and 210 <= g < 300 and n >= 2:
        return ('银卡→金卡', round(300 - g, 2))
    if member['new'] == '金卡' and 560 <= g < 800 and n >= 5:
        return ('金卡→铂金', round(800 - g, 2))
    return None
for m in MEMBERS:
    m['pool'] = pool(m)
pool_s = [m for m in MEMBERS if m['pool'] and m['pool'][0] == '普卡→银卡']
pool_g = [m for m in MEMBERS if m['pool'] and m['pool'][0] == '银卡→金卡']
pool_p = [m for m in MEMBERS if m['pool'] and m['pool'][0] == '金卡→铂金']

# ============ 目标测算（MB-005） ============
BASELINE = {'普卡→银卡': 0.20, '银卡→金卡': 0.18, '金卡→铂金': 0.15}     # 附件04 2025自然晋级率
COEF = {'普卡→银卡': 1.20, '银卡→金卡': 1.30, '金卡→铂金': 1.25}         # 附件05 权益提升系数
COST = {'普卡→银卡': 10, '银卡→金卡': 25, '金卡→铂金': 60}               # 人均晋级激励USD
BUDGET = 700
BASE_N = {'普卡→银卡': dist_new['普卡'], '银卡→金卡': dist_new['银卡'], '金卡→铂金': dist_new['金卡']}
POOL_N = {'普卡→银卡': len(pool_s), '银卡→金卡': len(pool_g), '金卡→铂金': len(pool_p)}

def round_half_up(x):
    import math
    return int(math.floor(x + 0.5))

targets = {}
for p in BASELINE:
    rate = BASELINE[p] * COEF[p]
    t = round_half_up(BASE_N[p] * rate)
    targets[p] = dict(base_n=BASE_N[p], baseline=BASELINE[p], coef=COEF[p],
                      rate=rate, target=t, pool=POOL_N[p],
                      ok=t <= POOL_N[p], cost=t * COST[p])
tot_cost = sum(v['cost'] for v in targets.values())

# 期末预测分布（目标全额达成）
end = dict(dist_new)
end['普卡'] -= targets['普卡→银卡']['target']
end['银卡'] += targets['普卡→银卡']['target'] - targets['银卡→金卡']['target']
end['金卡'] += targets['银卡→金卡']['target'] - targets['金卡→铂金']['target']
end['铂金'] += targets['金卡→铂金']['target']
gp_pct = (end['金卡'] + end['铂金']) / 120 * 100
sgp_pct = (end['银卡'] + end['金卡'] + end['铂金']) / 120 * 100
winback = round_half_up(len(down) * 0.60)        # 保级挽回目标
goals = dict(gp_pct=round(gp_pct, 1), gp_ok=gp_pct >= 32,
             plat_n=end['铂金'], plat_ok=end['铂金'] >= 13,
             sgp_pct=round(sgp_pct, 1), sgp_ok=sgp_pct >= 70,
             cost=tot_cost, cost_ok=tot_cost <= BUDGET,
             winback=winback, winback_n=len(down))

# ============ 季度分解（MB-007：权重20/30/30/20，余数按Q2→Q3→Q1→Q4补） ============
WQ = [0.20, 0.30, 0.30, 0.20]
def quarterize(t):
    import math
    fl = [math.floor(t * w) for w in WQ]
    rem = t - sum(fl)
    for qi in [1, 2, 0, 3]:
        if rem <= 0: break
        fl[qi] += 1; rem -= 1
    return fl
quarters = {p: quarterize(v['target']) for p, v in targets.items()}
quarters['保级挽回'] = quarterize(winback)

# ============ 订单明细生成（确定性拆分） ============
OFFSETS = [8, 45, 88, 132, 178, 225, 270, 305, 330, 350]   # 距2025-01-01天数
D0 = dt.date(2025, 1, 1)
orders = []
for m in MEMBERS:
    if m['n'] > 0:
        per = round(m['gmv'] / m['n'], 2)
        for k in range(m['n']):
            amt = per if k < m['n'] - 1 else round(m['gmv'] - per * (m['n'] - 1), 2)
            d = D0 + dt.timedelta(days=OFFSETS[k])
            orders.append([m['id'], str(d), m['ch'], amt, '已完成'])
    for j, (amt, st) in enumerate(m['extra']):
        d = D0 + dt.timedelta(days=OFFSETS[min(m['n'] + j + 1, 9)])
        orders.append([m['id'], str(d), m['ch'], amt, st])
orders.sort(key=lambda r: (r[0], r[1]))
for i, r in enumerate(orders, 1):
    r.insert(0, 'SO-%04d' % i)

# ============ 校验输出（golden 数字） ============
print('dist_new', dist_new, 'dist_old', dist_old)
print('matrix', json.dumps(matrix, ensure_ascii=False))
print('up/down/same', up, len(down), same)
print('pools', {p: POOL_N[p] for p in POOL_N})
print('targets', json.dumps(targets, ensure_ascii=False, default=str))
print('end', end, 'goals', goals)
print('quarters', json.dumps(quarters, ensure_ascii=False))
print('orders', len(orders), 'refund/cancel', sum(len(m['extra']) for m in MEMBERS))

# ============ 附件01 会员主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '会员主数据'
hdr = ['会员ID', '注册渠道', '国家/站点', '注册日期', '旧体系等级(2025-12-01)']
data = [[m['id'], m['ch'], m['site'], m['reg'], OLD_TIER[m['old']]] for m in MEMBERS]
write_title(ws, '棉朵BloomBaby · 附件01 会员主数据（旧体系等级快照2025-12-01，共120名）', 5)
ws.append(hdr); style_header(ws, 2, 5)
for r in data: ws.append(r)
autowidth(ws, [10, 16, 10, 12, 18]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①旧体系等级为2025-12-01旧CRM快照，仅作平移参照（MB-003）；②新体系定级须按附件03规则'
 '用附件02有效订单数据重算；③会员总数120名，全部纳入重定级与目标测算分母。'])
wb.save(os.path.join(ATT, '附件01_会员主数据.xlsx'))

# ============ 附件02 2025年订单明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单号', '会员ID', '下单日期', '下单渠道', '金额(USD)', '订单状态']
write_title(ws, '棉朵BloomBaby · 附件02 2025年订单明细（%d笔，统计窗%s）' % (len(orders), WIN), 6)
ws.append(hdr); style_header(ws, 2, 6)
for r in orders: ws.append(r)
autowidth(ws, [10, 9, 12, 16, 11, 10]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①金额USD口径，跨境订单按2025年均价汇率折算；②订单状态∈{已完成,已退款,已取消}，'
 '仅"已完成"计入有效GMV与有效订单数（MB-001）；③统计窗2025-01-01~2025-12-31；④下单渠道可能与注册渠道不同。'])
wb.save(os.path.join(ATT, '附件02_2025年订单明细.xlsx'))

# ============ 附件03 新等级体系规则与目标口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '体系规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
 ['MB-001', '有效订单口径', '统计窗=2025-01-01~2025-12-31；仅订单状态=已完成的订单计入有效GMV(USD)与有效订单数；已退款/已取消订单全部剔除；金额USD'],
 ['MB-002', '新体系等级定义', '铂金=有效GMV≥$800且有效订单数≥6；金卡=有效GMV≥$300且有效订单数≥3；银卡=有效GMV≥$100；普卡=其余。按铂金→金卡→银卡→普卡顺序判定，命中即止'],
 ['MB-003', '新旧平移规则', '旧体系等级不作顺延：全部120名会员按MB-001/002重新定级，2026-01-01基期生效；新等级低于旧等级的会员列入"保级观察名单"，安排专项挽回'],
 ['MB-004', '晋级候选池口径', '本级会员有效GMV≥上一级GMV门槛×70%且有效订单数距上一级订单门槛≤1单者进入候选池；银卡无订单门槛，普卡会员GMV≥$70即入池'],
 ['MB-005', '跃迁目标测算', '目标晋级人数=ROUND(基期本级人数×2025自然晋级率×权益提升系数)（四舍五入取整）；且目标人数不得超过候选池人数（容量校验），超出须下调或补池'],
 ['MB-006', '经营约束核对', '目标达成后的期末预测分布须满足附件05经营目标（金卡及以上占比≥32%、铂金≥13名、银卡及以上占比≥70%）；晋级激励总成本≤预算上限$700'],
 ['MB-007', '季度分解规则', '年度目标按Q1/Q2/Q3/Q4=20%/30%/30%/20%权重分解并取整；余数按Q2→Q3→Q1→Q4顺序补1'],
 ['MB-008', '考核口径', '晋级判定=季度末快照等级高于2026-01-01基期等级；同期降级不抵扣晋级数（净增另列）；保级观察挽回=掉级会员回到原等级，挽回目标=ROUND(观察名单×60%)'],
 ['MB-009', '监测预警阈值', '季度累计达成率(实际晋级÷累计目标)≥100%正常；80%~<100%黄色关注；<80%红色预警'],
 ['MB-010', '分母与取整口径', '所有占比分母=会员总数120；金额USD；比率保留1位小数；人数取整一律四舍五入'],
 ['OUT-1', '交付要求', '输出《2026年会员等级跃迁目标设定表》：新旧迁移矩阵与基期分布、晋级候选池明细、跃迁目标测算、季度分解、保级观察与激励预算核对五部分'],
]
write_title(ws, '棉朵BloomBaby · 附件03 会员等级体系V2.0规则与目标口径（2026-01-01生效版）', 3)
ws.append(hdr); style_header(ws, 2, 3)
for r in rules: ws.append(r)
autowidth(ws, [10, 18, 110]); wrap_all(ws)
ws2 = wb.create_sheet('词表与门槛')
write_title(ws2, '棉朵BloomBaby · 等级门槛速查表', 4)
ws2.append(['新等级', '有效GMV门槛(USD)', '有效订单数门槛', '候选池GMV下限(门槛×70%)']); style_header(ws2, 2, 4)
for r in [['铂金', '$800', '≥6单', '$560'], ['金卡', '$300', '≥3单', '$210'],
          ['银卡', '$100', '无', '$70'], ['普卡', '<$100', '无', '—']]:
    ws2.append(r)
autowidth(ws2, [10, 18, 16, 24]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件03_新等级体系规则与目标口径.xlsx'))

# ============ 附件04 旧体系2025跃迁基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '跃迁基线'
hdr = ['晋级路径', '2025-01-01基期本级人数', '全年自然晋级人数', '自然晋级率(%)', '口径']
bl = [['普卡→银卡', 45, 9, 20.0, '晋级=期末快照等级高于基期等级'],
      ['银卡→金卡', 50, 9, 18.0, '同上'],
      ['金卡→铂金', 20, 3, 15.0, '同上'],
      ['保级率-金卡', 20, 15, 75.0, '期末仍金卡÷基期金卡'],
      ['保级率-铂金', 5, 4, 80.0, '期末仍铂金÷基期铂金']]
write_title(ws, '棉朵BloomBaby · 附件04 旧体系2025年等级跃迁基线（旧CRM年度考核口径导出）', 5)
ws.append(hdr); style_header(ws, 2, 5)
for r in bl: ws.append(r)
autowidth(ws, [12, 20, 16, 14, 40]); wrap_all(ws)
ws2 = wb.create_sheet('基期与期末分布')
ws2.append(['时点', '普卡', '银卡', '金卡', '铂金', '合计']); style_header(ws2, 1, 6)
ws2.append(['2025-01-01基期', 45, 50, 20, 5, 120])
ws2.append(['2025-12-01期末(旧体系)', dist_old['普卡'], dist_old['银卡'], dist_old['金卡'], dist_old['铂金'], 120])
autowidth(ws2, [20, 8, 8, 8, 8, 8]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '基期/期末人数因年内晋级、降级、流失与新客入会不同属正常，跃迁基线仅以晋级路径分母计。'])
wb.save(os.path.join(ATT, '附件04_旧体系2025跃迁基线.xlsx'))

# ============ 附件05 2026经营目标与激励口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '目标与预算'
hdr = ['项目', '编号', '数值', '说明']
rows = [
 ['经营目标', 'G-01', '金卡及以上会员占比≥32%', '2026-12-31考核快照口径，分母=会员总数120'],
 ['经营目标', 'G-02', '铂金会员数≥13名', '2026-12-31考核快照口径'],
 ['经营目标', 'G-03', '银卡及以上会员占比≥70%', '2026-12-31考核快照口径'],
 ['经营目标', 'G-04', '保级观察挽回率≥60%', '掉级会员年内回到原等级占比，目标人数=ROUND(名单×60%)'],
 ['权益提升系数', 'C-01', '普卡→银卡×1.20', '新规权益（新人礼包/首单免邮）拉动，管理层确认值'],
 ['权益提升系数', 'C-02', '银卡→金卡×1.30', '新规权益（金卡专属价+生日双倍积分）拉动'],
 ['权益提升系数', 'C-03', '金卡→铂金×1.25', '新规权益（铂金免费退换+专属客服）拉动'],
 ['激励口径', 'I-01', '人均晋级激励：银卡$10/金卡$25/铂金$60', '晋级即时奖励折算USD'],
 ['激励口径', 'I-02', '年度晋级激励预算上限$700', '硬约束，超出须下调目标或申请追加'],
 ['分解权重', 'Q-01', 'Q1 20% / Q2 30% / Q3 30% / Q4 20%', '大促季节权重：Q2含618、Q4含双11/黑五'],
]
write_title(ws, '棉朵BloomBaby · 附件05 2026年会员经营目标与激励口径（管理层确认稿）', 4)
ws.append(hdr); style_header(ws, 2, 4)
for r in rows: ws.append(r)
autowidth(ws, [12, 8, 40, 60]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件05_2026经营目标与激励口径.xlsx'))

# ============ deliverable：2026年会员等级跃迁目标设定表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '迁移矩阵与基期分布'
hdr = ['旧等级\\新等级', '普卡', '银卡', '金卡', '铂金', '旧合计', '升级', '降级', '平级']
write_title(ws, '棉朵BloomBaby · 2026年会员等级跃迁目标设定表 · 新旧迁移矩阵与基期分布（基期2026-01-01）', 9)
ws.append(hdr); style_header(ws, 2, 9)
for o in TIERS:
    u = sum(v for k, v in matrix[o].items() if TIERS.index(k) > TIERS.index(o))
    d = sum(v for k, v in matrix[o].items() if TIERS.index(k) < TIERS.index(o))
    ws.append([o, matrix[o]['普卡'], matrix[o]['银卡'], matrix[o]['金卡'], matrix[o]['铂金'],
               dist_old[o], u, d, matrix[o][o]])
ws.append(['新合计', dist_new['普卡'], dist_new['银卡'], dist_new['金卡'], dist_new['铂金'], 120, up, len(down), same])
ws.append(['基期占比', '%.1f%%' % (dist_new['普卡'] / 120 * 100), '%.1f%%' % (dist_new['银卡'] / 120 * 100),
           '%.1f%%' % (dist_new['金卡'] / 120 * 100), '%.1f%%' % (dist_new['铂金'] / 120 * 100), '100.0%', '', '', ''])
autowidth(ws, [14, 8, 8, 8, 8, 9, 8, 8, 8]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', f'①新等级按MB-001/002用附件02有效订单重算；②升级/降级=新等级相对旧等级；'
 f'③掉级会员{len(down)}名全部列入保级观察名单。'])

ws2 = wb.create_sheet('晋级候选池明细')
hdr = ['会员ID', '注册渠道', '旧等级', '新等级', '有效GMV(USD)', '有效订单数', '候选路径', '距上级GMV缺口(USD)']
write_title(ws2, '棉朵BloomBaby · 晋级候选池明细（MB-004，共%d名）' % (len(pool_s) + len(pool_g) + len(pool_p)), 8)
ws2.append(hdr); style_header(ws2, 2, 8)
for m in MEMBERS:
    if m['pool']:
        ws2.append([m['id'], m['ch'], OLD_TIER[m['old']], m['new'], m['gmv'], m['n'], m['pool'][0], m['pool'][1]])
autowidth(ws2, [9, 16, 9, 9, 13, 11, 12, 18]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', f'①候选池=有效GMV≥上级门槛×70%且订单差距≤1单（MB-004）：普→银{len(pool_s)}/银→金{len(pool_g)}/金→铂{len(pool_p)}；'
 '②缺口=上级GMV门槛-当前有效GMV；③候选池人数为目标人数容量上限（MB-005）。'])

ws3 = wb.create_sheet('跃迁目标测算')
hdr = ['晋级路径', '基期本级人数', '2025自然晋级率', '权益提升系数', '目标跃迁率(%)', '目标晋级人数',
       '候选池人数', '容量校验', '人均激励(USD)', '激励小计(USD)']
write_title(ws3, '棉朵BloomBaby · 2026年等级跃迁目标测算（MB-005/006）', 10)
ws3.append(hdr); style_header(ws3, 2, 10)
for p in ['普卡→银卡', '银卡→金卡', '金卡→铂金']:
    v = targets[p]
    ws3.append([p, v['base_n'], '%.1f%%' % (v['baseline'] * 100), '×%.2f' % v['coef'],
                '%.2f%%' % (v['rate'] * 100), v['target'], v['pool'],
                '通过' if v['ok'] else '超池', COST[p], v['cost']])
ws3.append(['合计', '', '', '', '', sum(v['target'] for v in targets.values()),
            sum(v['pool'] for v in targets.values()), '', '', tot_cost])
ws3.append(['保级挽回', len(down), '—', '—', '60.00%（目标挽回率）', winback, len(down), '通过', '—', '—'])
autowidth(ws3, [12, 13, 14, 13, 16, 13, 11, 10, 14, 14]); wrap_all(ws3)
ws3.append([]); ws3.append(['口径说明', '①目标晋级人数=ROUND(基期本级人数×自然晋级率×权益提升系数)（MB-005）；'
 '②目标跃迁率=自然晋级率×提升系数；③普→银候选池恰好10人=目标，容量吃紧需重点维护池内转化；'
 f'④保级挽回目标=ROUND({len(down)}×60%)={winback}人。'])

ws4 = wb.create_sheet('季度分解')
hdr = ['目标项', '年度目标(人)', 'Q1(20%)', 'Q2(30%)', 'Q3(30%)', 'Q4(20%)']
write_title(ws4, '棉朵BloomBaby · 2026年跃迁目标季度分解（MB-007）', 6)
ws4.append(hdr); style_header(ws4, 2, 6)
for p in ['普卡→银卡', '银卡→金卡', '金卡→铂金', '保级挽回']:
    t = targets[p]['target'] if p in targets else winback
    q = quarters[p]
    ws4.append([p, t, q[0], q[1], q[2], q[3]])
autowidth(ws4, [12, 13, 10, 10, 10, 10]); wrap_all(ws4)
ws4.append([]); ws4.append(['口径说明', '①按权重20/30/30/20取整，余数按Q2→Q3→Q1→Q4序补（MB-007）；'
 '②季度累计达成率预警阈值见MB-009：≥100%正常、80%~<100%黄色、<80%红色。'])

ws5 = wb.create_sheet('保级观察与预算核对')
hdr = ['会员ID', '注册渠道', '旧等级', '新等级', '有效GMV(USD)', '有效订单数', '降级路径']
write_title(ws5, '棉朵BloomBaby · 保级观察名单（%d名）与激励预算核对' % len(down), 7)
ws5.append(hdr); style_header(ws5, 2, 7)
for m in down:
    ws5.append([m['id'], m['ch'], OLD_TIER[m['old']], m['new'], m['gmv'], m['n'],
                '%s→%s' % (OLD_TIER[m['old']], m['new'])])
autowidth(ws5, [9, 16, 9, 9, 13, 11, 12]); wrap_all(ws5)
r = len(down) + 4
ws5.append([]); ws5.append(['预算与经营目标核对', '数值', '约束', '判定'])
chk = [['晋级激励总成本', '$%d' % tot_cost, '≤$%d' % BUDGET, '通过（结余$%d）' % (BUDGET - tot_cost)],
       ['期末金卡及以上占比', '%.1f%%（%d/120）' % (gp_pct, end['金卡'] + end['铂金']), '≥32%', '通过' if goals['gp_ok'] else '不通过'],
       ['期末铂金会员数', '%d名' % end['铂金'], '≥13名', '通过' if goals['plat_ok'] else '不通过'],
       ['期末银卡及以上占比', '%.1f%%（%d/120）' % (sgp_pct, end['银卡'] + end['金卡'] + end['铂金']), '≥70%', '通过' if goals['sgp_ok'] else '不通过'],
       ['保级挽回目标', '%d人（60%%）' % winback, 'G-04≥60%', '通过']]
for row in chk: ws5.append(row)
wb.save(os.path.join(DEL, '2026年会员等级跃迁目标设定表.xlsx'))

# ============ stats.json ============
stats = dict(
    base_date=BASE_DATE, members=120,
    dist_old=dist_old, dist_new=dist_new, matrix=matrix,
    up=up, down=len(down), same=same,
    down_ids=[m['id'] for m in down],
    pools={p: POOL_N[p] for p in POOL_N},
    pool_ids={p: [m['id'] for m in MEMBERS if m['pool'] and m['pool'][0] == p] for p in POOL_N},
    targets=targets, end=end, goals=goals, quarters=quarters,
    orders_total=len(orders),
    orders_invalid=sum(len(m['extra']) for m in MEMBERS),
    winback=winback, budget=BUDGET, cost=tot_cost,
    ch_new={ch: {t: sum(1 for m in MEMBERS if m['ch'] == ch and m['new'] == t) for t in TIERS}
            for ch, _ in CHANNELS},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
