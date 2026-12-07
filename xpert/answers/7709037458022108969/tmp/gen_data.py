#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037458022108969 评估会员体系贡献（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby会员体系2025年度ROI评估（滚动12个月 2024-11-01~2025-10-31，基准日2025-11-15）。
# 收益侧：会员vs非会员对照组同口径对比→增量复购单数=会员复购单数−基线应复购单数（对照组人均口径×会员基数）
#   →增量GMV=Σ等级(增量复购单数×等级客单价)；增量毛利=增量GMV×边际贡献率30%。
# 成本侧：A券核销+B积分+C实物礼+D运费险+E系统分摊，单位成本×发放量×覆盖率分层→总成本。
# 结论：权益成本459.44万、增量GMV 1,941.92万、增量毛利582.58万、净收益123.13万、ROI 26.8%、回收期44.8月。
# 与同s3姊妹题T5差异化：T5=会员vs非会员行为贡献（复购/客单/LTV同口径对比+增量归因）；
#   本题=财务ROI口径（权益成本闭合+增量GMV−基线+ROI/回收期+敏感性矩阵+盈亏平衡反推）。
# 自包含：会员/对照/成本/规则参数全部内联；样式助手复用 tmp/package_template/xlsx_common.py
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
WIN = '2024-11-01~2025-10-31'
BASE_DATE = '2025-11-15'
UNIT = '万元'
CM_RATE = 0.30       # 边际贡献率=毛利40%−佣金3%−汇损1%−履约5%−退货1%（RO-05）
POINT_COST = 0.0045  # 单积分成本 ¥0.0045/分（100分=¥0.45）
SHIP_INS = 0.80      # 运费险单均保费 ¥0.80/单

# ============ 会员分层经营数据（窗口内，附件02） ============
# (等级, 活跃会员N, 订单数O, 客单价AOV元)；复购单数=O−N（窗口内每用户首单剔除，同口径）
MEMBER = OrderedDict([
 ('普通', (62000, 118600, 205)),
 ('银卡', (18600, 51200, 262)),
 ('金卡', (22400, 68900, 298)),
 ('黑卡', (9000, 31800, 356)),
])
# 活跃月数/等级月积分/活动积分池（积分规则参数，附件01口径）
ACTIVE_MONTHS = {'普通': 7.2, '银卡': 7.8, '金卡': 8.1, '黑卡': 8.6}
LEVEL_PTS = {'普通': 0, '银卡': 100, '金卡': 300, '黑卡': 500}
ACT_POOL = {'普通': 4000000, '银卡': 2500000, '金卡': 2000000, '黑卡': 1200000}

# ============ 非会员对照组（窗口内，按会员等级对应客单价段分层，附件03） ============
# (价位段, 成交用户N_c, 订单数O_c)；复购单数=O_c−N_c；人均复购单数设计为0.60/1.00/1.00/1.10整洁口径
CONTROL = OrderedDict([
 ('普通价位段', (85000, 136000)),
 ('银卡价位段', (25000, 50000)),
 ('金卡价位段', (32000, 64000)),
 ('黑卡价位段', (13000, 27300)),
])
CTRL_OF_TIER = {'普通': '普通价位段', '银卡': '银卡价位段', '金卡': '金卡价位段', '黑卡': '黑卡价位段'}

# ============ 权益成本（附件01，单位成本×发放量×覆盖率分层） ============
# A 优惠券核销：(等级, 发放张数, 核销率, 单券核销成本元)
COUPON = [
 ('银卡', 150000, 0.20, 13.5),
 ('金卡', 200000, 0.24, 15.0),
 ('黑卡', 75000, 0.28, 17.5),
 ('普通', 110000, 0.16, 9.0),
]
# C 实物礼：(礼品, [(等级, 份数, 单价元)]) —— 普通等级无实物礼（生日权益为券，计入A）
GIFTS = [
 ('生日礼', [('银卡', 8600, 14), ('金卡', 9400, 18), ('黑卡', 3800, 22)]),
 ('会员日周年礼', [('银卡', 3200, 26), ('金卡', 4100, 34), ('黑卡', 1600, 42)]),
 ('升级礼包', [('银卡', 2100, 40), ('金卡', 1500, 52), ('黑卡', 700, 66)]),
]
# E 系统与履约成本分摊（固定项，不随会员规模变动）
SYS_FIXED = [('CRM会员平台及接口年费', 480000), ('数据中台分摊', 140000), ('会员运营团队人力分摊', 280000)]
SYS_FIXED_TOTAL = sum(x[1] for x in SYS_FIXED)

# ============ 核心计算 ============
def rep_orders(n, o):
    return o - n

tier_rows = []
for lv, (n, o, aov) in MEMBER.items():
    gmv = o * aov
    tier_rows.append({'lv': lv, 'n': n, 'o': o, 'aov': aov, 'gmv': gmv,
                      'rep': rep_orders(n, o)})
N_M = sum(r['n'] for r in tier_rows)
O_M = sum(r['o'] for r in tier_rows)
REP_M = sum(r['rep'] for r in tier_rows)
GMV_M = sum(r['gmv'] for r in tier_rows)
assert (N_M, O_M, REP_M) == (112000, 270500, 158500), (N_M, O_M, REP_M)
assert GMV_M == 69580400, GMV_M

ctrl_rows = []
for seg, (nc, oc) in CONTROL.items():
    rep = rep_orders(nc, oc)
    ctrl_rows.append({'seg': seg, 'n': nc, 'o': oc, 'rep': rep, 'h': rep / nc})
N_C = sum(r['n'] for r in ctrl_rows)
O_C = sum(r['o'] for r in ctrl_rows)
REP_C = sum(r['rep'] for r in ctrl_rows)
assert (N_C, O_C, REP_C) == (155000, 277300, 122300), (N_C, O_C, REP_C)
assert [round(r['h'], 4) for r in ctrl_rows] == [0.6, 1.0, 1.0, 1.1], [r['h'] for r in ctrl_rows]

# 基线应复购单数（对照组人均复购单数×会员基数，按等级价位段匹配）
incr = []
for r in tier_rows:
    c = next(x for x in ctrl_rows if x['seg'] == CTRL_OF_TIER[r['lv']])
    baseline = r['n'] * c['h']
    incr_orders = r['rep'] - baseline
    incr_gmv = incr_orders * r['aov']
    incr.append({'lv': r['lv'], 'n': r['n'], 'rep_m': r['rep'], 'h_c': c['h'],
                 'baseline': baseline, 'incr_orders': incr_orders, 'incr_gmv': incr_gmv})
INCR_ORDERS = sum(x['incr_orders'] for x in incr)
INCR_GMV = sum(x['incr_gmv'] for x in incr)
INCR_M = round(INCR_GMV * CM_RATE, 2)
assert abs(INCR_ORDERS - 70400.0) < 0.5, INCR_ORDERS
assert abs(INCR_GMV - 19419200.0) < 1.0, INCR_GMV
assert abs(INCR_M - 5825760.0) < 1.0, INCR_M

# 权益成本 A~E
cost_rows = []
A_TOTAL = 0.0
for lv, issued, rate, unit in COUPON:
    redeemed = issued * rate
    amt = issued * rate * unit
    A_TOTAL += amt
    cost_rows.append(('A 优惠券核销', lv, f'{issued:,}张', f'{rate*100:.0f}%', f'¥{unit:.2f}/张', round(amt, 2)))
assert abs(A_TOTAL - 1650900) < 1, A_TOTAL

# B 积分：消费积分=GMV(分) + 活跃积分=N×活跃月×30 + 等级积分=N×活跃月×月积分 + 活动池
B_DETAIL = []
B_TOTAL = 0.0
for lv, (n, o, aov) in MEMBER.items():
    gmv = o * aov
    consume_pts = gmv                      # 1元=1分
    active_pts = n * ACTIVE_MONTHS[lv] * 30
    level_pts = n * ACTIVE_MONTHS[lv] * LEVEL_PTS[lv]
    pool = ACT_POOL[lv]
    pts = consume_pts + active_pts + level_pts + pool
    amt = pts * POINT_COST
    B_TOTAL += amt
    B_DETAIL.append((lv, n, round(consume_pts), round(active_pts), round(level_pts), pool, round(pts), round(amt, 2)))
assert abs(B_TOTAL - 955934.999) < 1.0 or abs(B_TOTAL - 955935) < 1.0, B_TOTAL
B_TOTAL = round(B_TOTAL, 2)
TOTAL_PTS = sum(b[6] for b in B_DETAIL)
assert TOTAL_PTS == 212430000, TOTAL_PTS

C_TOTAL = 0.0
C_DETAIL = []
for gift, tiers in GIFTS:
    for lv, cnt, price in tiers:
        amt = cnt * price
        C_TOTAL += amt
        C_DETAIL.append((gift, lv, cnt, price, amt))
assert abs(C_TOTAL - 871200) < 1, C_TOTAL

D_TOTAL = O_M * SHIP_INS
assert abs(D_TOTAL - 216400) < 1, D_TOTAL
assert SYS_FIXED_TOTAL == 900000

C_COST = round(A_TOTAL + B_TOTAL + C_TOTAL + D_TOTAL + SYS_FIXED_TOTAL, 2)
assert abs(C_COST - 4594435.0) < 1.0, C_COST
COST_W = round(C_COST / 10000, 2)
assert COST_W == 459.44, COST_W

# ROI / 回收期 / 盈亏平衡
NET = round(INCR_M - C_COST, 2)
ROI = round(NET / C_COST * 100, 1)
MONTHLY_NET = NET / 12
PAYBACK = C_COST / MONTHLY_NET if NET > 0 else None
BEP_GMV = C_COST / CM_RATE                       # 盈亏平衡增量GMV
F_STAR = BEP_GMV / INCR_GMV                      # 盈亏平衡复购提升幅度系数
BEP_ORDERS = BEP_GMV / (INCR_GMV / INCR_ORDERS)  # =INCR_ORDERS×F_STAR
COST_CEIL = INCR_M                               # 权益成本上限=增量毛利
COVER_M = N_M / (N_M + N_C)                      # 会员活跃覆盖率
assert abs(NET - 1231325.0) < 2.0, NET
assert ROI == 26.8, ROI
assert abs(PAYBACK - 44.78) < 0.05, PAYBACK
assert abs(F_STAR - 0.7885) < 0.001, F_STAR
print(f'N_m={N_M} O_m={O_M:,} rep={REP_M:,} GMV_m={GMV_M:,}({GMV_M/10000:.2f}万)')
print(f'baseline={REP_M-INCR_ORDERS:,.1f} incr_orders={INCR_ORDERS:,.1f} incr_gmv={INCR_GMV:,.0f}({INCR_GMV/10000:.2f}万)')
print(f'M={INCR_M:,.0f}({INCR_M/10000:.2f}万) C={C_COST:,.0f}({COST_W}万) net={NET:,.0f} ROI={ROI}% payback={PAYBACK:.1f}月')
print(f'BEP: gmv={BEP_GMV/10000:.2f}万 f*={F_STAR:.4f} cost_ceil={COST_CEIL/10000:.2f}万 coverage={COVER_M*100:.2f}%')

# ============ 敏感性（RO-07）：复购提升幅度/权益成本/覆盖率 ============
def eval_scenario(gmv_scale=1.0, cost_scale=1.0, cov_scale=1.0):
    """cov_scale: 会员基数/订单/变动成本同比例变动，固定系统成本不变；lift/cost_scale同理。"""
    g = INCR_GMV * gmv_scale * cov_scale
    m = g * CM_RATE
    var_cost = (A_TOTAL + B_TOTAL + C_TOTAL + D_TOTAL) * cov_scale
    c = var_cost + SYS_FIXED_TOTAL
    c = c * cost_scale
    net = m - c
    roi = net / c * 100 if c else 0
    pb = c / (net / 12) if net > 0 else None
    return {'gmv': g, 'margin': m, 'cost': c, 'net': net, 'roi': roi, 'pb': pb}

SCEN = OrderedDict()
SCEN['基准'] = eval_scenario()
for lbl, kw in [('复购提升幅度−20%', {'gmv_scale': 0.8}), ('复购提升幅度−10%', {'gmv_scale': 0.9}),
                ('复购提升幅度+10%', {'gmv_scale': 1.1}), ('复购提升幅度+20%', {'gmv_scale': 1.2}),
                ('权益成本−10%', {'cost_scale': 0.9}), ('权益成本+10%', {'cost_scale': 1.1}),
                ('权益成本−20%', {'cost_scale': 0.8}), ('权益成本+20%', {'cost_scale': 1.2}),
                ('会员覆盖率−10%', {'cov_scale': 0.9}), ('会员覆盖率+10%', {'cov_scale': 1.1})]:
    SCEN[lbl] = eval_scenario(**kw)
SCEN['三重不利（复购−20%/成本+20%/覆盖−10%）'] = eval_scenario(gmv_scale=0.8, cost_scale=1.2, cov_scale=0.9)
for k, v in SCEN.items():
    print(f'  {k}: gmv={v["gmv"]/10000:.2f}万 cost={v["cost"]/10000:.2f}万 net={v["net"]/10000:.2f}万 ROI={v["roi"]:.1f}% pb={v["pb"] and round(v["pb"],1)}')

# ============ 附件01 权益成本明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '权益成本明细'
write_title(ws, f'{BRAND} · 附件01 会员权益成本明细（滚动12个月 {WIN} · 基准日{BASE_DATE}）', 7)
ws.append([])
hdr = ['成本项','等级/对象','发放量/基数','覆盖率/费率','单位成本','金额（元）','金额（万元）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for item, lv, qty, rate, unit, amt in cost_rows:
    ws.append([item, lv, qty, rate, unit, amt, round(amt/10000, 2)])
ws.append(['A 小计','优惠券核销合计', '535,000张','核销116,600张','', A_TOTAL, round(A_TOTAL/10000,2)])
for lv, n, cp, ap, lp, pool, pts, amt in B_DETAIL:
    ws.append(['B 积分成本', lv, f'{pts:,}分', f'活跃{ACTIVE_MONTHS[lv]}月', f'¥{POINT_COST}/分', amt, round(amt/10000,2)])
ws.append(['B 小计','积分成本合计', f'{TOTAL_PTS:,}分', '', '', B_TOTAL, round(B_TOTAL/10000,2)])
for gift, lv, cnt, price, amt in C_DETAIL:
    ws.append(['C 实物礼', f'{gift}·{lv}', f'{cnt:,}份', '—', f'¥{price:.0f}/份', amt, round(amt/10000,2)])
ws.append(['C 小计','实物礼合计', '35,000份', '', '', C_TOTAL, round(C_TOTAL/10000,2)])
ws.append(['D 运费险','全量会员订单', f'{O_M:,}单', '100%', f'¥{SHIP_INS:.2f}/单', D_TOTAL, round(D_TOTAL/10000,2)])
for name, amt in SYS_FIXED:
    ws.append(['E 系统与履约分摊', name, '—', '固定', '—', amt, round(amt/10000,2)])
ws.append(['E 小计','系统与履约分摊合计', '—', '固定', '—', SYS_FIXED_TOTAL, round(SYS_FIXED_TOTAL/10000,2)])
ws.append(['合计','权益成本年度合计', '', '', '', C_COST, COST_W])
autowidth(ws,[16,26,16,14,14,14,11]); wrap_all(ws, 3)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a,b in [
 ('成本口径','权益成本=券核销+积分+实物礼+运费险+系统分摊五项；券按核销量×单券成本、积分按发放量×单积分成本（权责发生制，未兑换不冲回）、实物礼按份数×单价、运费险按会员订单×单均保费、系统分摊为固定年费与人力分摊'),
 ('分层覆盖','券核销率/积分活跃月数与等级系数/实物礼份数均按普通/银卡/金卡/黑卡四级分层给出；普通等级无实物礼（生日权益为券形式，计入A项）'),
 ('积分规则','消费积分=会员GMV×1分/元；活跃积分=活跃会员×人均活跃月数×30分/月；等级月度积分=活跃会员×活跃月数×等级月积分（银100/金300/黑500）；活动积分=年度活动池；单积分成本¥0.0045'),
 ('金额单位','明细金额单位为元，万元列=元÷10000保留两位小数；合计以元计459.4435万元'),
]: ws2.append([a,b])
autowidth(ws2,[14,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,'附件01_会员权益成本明细.xlsx')); print('att01 done')

# ============ 附件02 会员分层经营数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '会员分层经营数据'
write_title(ws, f'{BRAND} · 附件02 会员分层经营数据（窗口 {WIN} · 官方商城+门店小程序口径）', 9)
ws.append([])
hdr = ['等级','活跃会员数','订单数','客单价（元）','GMV（元）','复购单数','人均订单数','人均复购单数','GMV（万元）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in tier_rows:
    ws.append([r['lv'], r['n'], r['o'], r['aov'], r['gmv'], r['rep'],
               round(r['o']/r['n'], 3), round(r['rep']/r['n'], 3), round(r['gmv']/10000, 2)])
ws.append(['合计', N_M, O_M, '', GMV_M, REP_M, round(O_M/N_M,3), round(REP_M/N_M,3), round(GMV_M/10000,2)])
autowidth(ws,[8,12,10,11,13,10,11,12,11]); wrap_all(ws, 3)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a,b in [
 ('统计窗口','滚动12个月 2024-11-01~2025-10-31；活跃会员=窗口内有≥1笔成交订单的注册会员'),
 ('复购口径','复购单数=窗口内订单数−窗口内成交用户数（每用户窗口内首单剔除）；人均复购单数=复购单数÷活跃会员数'),
 ('范围边界','仅含官方商城（天猫旗舰店+独立站）与线下体验店小程序会员订单；Amazon/TikTok Shop等渠道会员未打通，不纳入本评估'),
 ('客单价','客单价=等级GMV÷等级订单数（元/单）；GMV为订单实付口径（不含运费、剔除退款）'),
]: ws2.append([a,b])
autowidth(ws2,[14,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,'附件02_会员分层经营数据.xlsx')); print('att02 done')

# ============ 附件03 非会员对照组 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '对照组分层数据'
write_title(ws, f'{BRAND} · 附件03 非会员对照组数据（窗口 {WIN} · 按会员价位段匹配）', 8)
ws.append([])
hdr = ['价位段','对应会员等级','成交用户数','订单数','复购单数','人均复购单数','人均订单数','客单价中位数（元）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
LV_OF_SEG = {'普通价位段':'普通','银卡价位段':'银卡','金卡价位段':'金卡','黑卡价位段':'黑卡'}
AOV_MED = {'普通价位段':198,'银卡价位段':255,'金卡价位段':291,'黑卡价位段':342}
for r in ctrl_rows:
    ws.append([r['seg'], LV_OF_SEG[r['seg']], r['n'], r['o'], r['rep'], round(r['h'],4),
               round(r['o']/r['n'],3), AOV_MED[r['seg']]])
ws.append(['合计','', N_C, O_C, REP_C, round(REP_C/N_C,4), round(O_C/N_C,3), ''])
autowidth(ws,[12,12,11,10,10,13,11,17]); wrap_all(ws, 3)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a,b in [
 ('对照组定义','同期（同一滚动12个月窗口）官方商城+门店小程序非会员成交用户全量，非抽样；按会员等级对应客单价段分为四层'),
 ('匹配维度','分层匹配维度=客单价段（价位段内客单价中位数见上表）+首购月份分布+类目结构（纸尿裤/奶粉/辅食/洗护占比与会员组偏差<3pct）'),
 ('复购口径','与会员组同口径：复购单数=窗口内订单数−窗口内成交用户数；人均复购单数=复购单数÷成交用户数'),
 ('基线用法','基线应复购单数=会员各等级活跃数×对应价位段对照组人均复购单数；增量复购单数=会员实际复购单数−基线应复购单数（见附件04归因规则）'),
 ('边界','对照组不含曾入会后流失会员（已在会员组历史口径剔除）；退款订单已从两侧订单数中剔除'),
]: ws2.append([a,b])
autowidth(ws2,[14,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,'附件03_非会员对照组数据.xlsx')); print('att03 done')

# ============ 附件04 增量归因与基线口径 ============
ATTR = [
 ('AT-01','评估对象与范围','评估对象=棉朵BloomBaby会员体系（官方商城+门店小程序，四级：普通/银卡/金卡/黑卡）；评估窗口=滚动12个月2024-11-01~2025-10-31；基准日2025-11-15','Amazon/TikTok等未打通会员渠道不纳入；门店POS无会员标识的订单按手机号匹配回会员ID'),
 ('AT-02','同口径对比','会员组与非会员对照组使用同一统计窗口、同一订单口径（实付、剔除退款）、同一复购定义（窗口内订单数−窗口内成交用户数）；对照组按会员等级对应客单价段分层匹配，匹配维度=价位段+首购月份分布+类目结构','分层匹配控制客单价与类目结构差异，避免高价位会员天然高复购造成的口径偏差'),
 ('AT-03','基线扣除（增量归因）','增量复购单数=会员实际复购单数−基线应复购单数；基线应复购单数=会员各等级活跃会员数×对应价位段对照组人均复购单数。即扣除「本可自然发生」的基线复购——母婴耗材存在自然复购，未扣基线会把自然复购全部记为会员贡献','基线是反事实口径：假设这些会员无会员体系时按对照组表现复购'),
 ('AT-04','增量GMV计价','增量GMV=Σ等级(增量复购单数×该等级客单价)；仅计增量复购单（首购与会员折扣外订单不计入增量）；客单价取会员组各等级实测值','不把会员GMV总额当增量——会员GMV含大量本可自然发生的基线订单'),
 ('AT-05','相关不等于因果','会员组复购高于对照组是相关性证据；增量归因采用对照组基线扣除法，将「超出基线的部分」视为会员体系可归因贡献，并声明残余混杂因素（会员自选择偏差、促销同期干扰）可能使增量估计存在±10%内偏差','敏感性分析按复购提升幅度±10%/±20%覆盖该不确定区间'),
 ('AT-06','覆盖率口径',f'会员覆盖率=窗口内会员成交用户÷全店成交用户（会员+非会员对照组全量）={N_M:,}÷{N_M+N_C:,}={COVER_M*100:.1f}%；覆盖率敏感性=会员基数与订单同比例变动、人均口径不变、变动成本联动、固定系统成本不变','覆盖率变动代表会员渗透率变化情景'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '增量归因规则'
write_title(ws, f'{BRAND} · 附件04 增量归因与基线口径（AT-01~06）', 3)
ws.append([])
hdr = ['规则编号','规则名称','口径/公式/说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ATTR: ws.append(list(r))
autowidth(ws,[9,20,100]); wrap_all(ws, 3)
wb.save(os.path.join(ATT,'附件04_增量归因与基线口径.xlsx')); print('att04 done')

# ============ 附件05 ROI测算规则与参数 ============
RULES = [
 ('RO-01','基准与范围',f'基准币种=人民币元（合计列示万元保留两位小数）；评估窗口={WIN}；基准日={BASE_DATE}；范围=官方商城+门店小程序会员体系（AT-01）','与年度会员预算复盘、2026权益预算编制互为上下游'),
 ('RO-02','边际贡献率',f'边际贡献率={CM_RATE*100:.0f}%=毛利率40%−平台佣金及渠道服务费3%−支付与汇兑损益1%−履约仓配5%−退货与售后补贴1%；口径为增量订单边际口径（不含权益成本本身，权益成本在成本侧单列）','增量订单集中于自有商城/门店渠道故佣金低于平台均值'),
 ('RO-03','增量GMV公式',f'增量GMV=Σ等级(增量复购单数×等级客单价)={INCR_GMV:,.0f}元={INCR_GMV/10000:.2f}万元；增量复购单数=会员复购单数−基线应复购单数={INCR_ORDERS:,.0f}单；基线=Σ等级(会员数×对照组人均复购单数)={REP_M-INCR_ORDERS:,.0f}单','AT-03/04基线扣除法，扣除本可自然发生的自然复购'),
 ('RO-04','权益成本公式',f'权益成本=券核销{A_TOTAL:,.0f}+积分{B_TOTAL:,.0f}+实物礼{C_TOTAL:,.0f}+运费险{D_TOTAL:,.0f}+系统分摊{SYS_FIXED_TOTAL:,}={C_COST:,.0f}元={C_COST/10000:.2f}万元；变动项（A+B+C+D）={A_TOTAL+B_TOTAL+C_TOTAL+D_TOTAL:,.0f}元随会员规模联动，固定项E={SYS_FIXED_TOTAL:,}元不变','成本侧闭合：单位成本×发放量×覆盖率分层'),
 ('RO-05','ROI与回收期',f'增量毛利=增量GMV×{CM_RATE*100:.0f}%={INCR_M:,.0f}元={INCR_M/10000:.2f}万元；年度净收益=增量毛利−权益成本={NET:,.0f}元={NET/10000:.2f}万元；ROI=净收益÷权益成本={ROI}%；回收期=权益成本÷月均净贡献（月均净贡献=年度净收益÷12）={PAYBACK:.1f}个月',f'约{PAYBACK/12:.1f}年；若净收益≤0则回收期记为不回收'),
 ('RO-06','盈亏平衡反推',f'盈亏平衡增量GMV=权益成本÷边际贡献率={BEP_GMV:,.0f}元={BEP_GMV/10000:.2f}万元（当前增量GMV的{F_STAR*100:.1f}%）；对应复购提升幅度可下滑{(1-F_STAR)*100:.1f}%仍盈亏平衡；权益成本上限=增量毛利{INCR_M/10000:.2f}万元（当前成本{COST_W}万元，余量{(INCR_M-C_COST)/10000:.2f}万元）','反推口径：其余参数不变，单变量解ROI=0'),
 ('RO-07','敏感性矩阵','三维单变量±10%/±20%+一组三重不利组合：①复购提升幅度=增量GMV同比例变动（成本不变）；②权益成本=总成本同比例变动（收入不变）；③会员覆盖率=会员基数/订单/变动成本同比例变动、固定系统成本不变、人均口径不变；组合情景=复购−20%×成本+20%×覆盖率−10%','敏感性覆盖AT-05声明的归因不确定区间'),
 ('RO-08','汇总与复核','测算表7张工作表为交付标准；复核链=会员运营数据分析→财务BP复核→会员运营总监与财务负责人会签；数字可由附件01~05按RO/AT规则独立复算','本表为年度会员体系ROI评估底稿，非预算审批单'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '测算规则RO-01~08'
write_title(ws, f'{BRAND} · 附件05 ROI测算规则与参数口径（RO-01~08）', 4)
ws.append([])
hdr = ['规则编号','规则名称','口径/公式','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws,[9,16,100,30]); wrap_all(ws, 3)
ws = wb.create_sheet('关键参数汇总')
ws.append(['参数','数值','来源/口径']); style_header(ws,1,3)
for a,b,c in [
 ('会员活跃用户', f'{N_M:,}人', '附件02合计'),
 ('会员订单数', f'{O_M:,}单', '附件02合计'),
 ('会员复购单数', f'{REP_M:,}单', '附件02合计'),
 ('基线应复购单数', f'{REP_M-INCR_ORDERS:,.0f}单', '附件03对照组人均×附件02会员基数'),
 ('增量复购单数', f'{INCR_ORDERS:,.0f}单', 'RO-03'),
 ('增量GMV', f'{INCR_GMV:,.0f}元（{INCR_GMV/10000:.2f}万元）', 'RO-03'),
 ('边际贡献率', f'{CM_RATE*100:.0f}%', 'RO-02'),
 ('增量毛利', f'{INCR_M:,.0f}元（{INCR_M/10000:.2f}万元）', 'RO-05'),
 ('权益成本合计', f'{C_COST:,.0f}元（{COST_W}万元）', '附件01合计'),
 ('年度净收益', f'{NET:,.0f}元（{NET/10000:.2f}万元）', 'RO-05'),
 ('ROI', f'{ROI}%', 'RO-05'),
 ('回收期', f'{PAYBACK:.1f}个月（约{PAYBACK/12:.1f}年）', 'RO-05'),
 ('会员覆盖率', f'{COVER_M*100:.2f}%', 'AT-06'),
]: ws.append([a,b,c])
autowidth(ws,[18,34,52]); wrap_all(ws,2)
wb.save(os.path.join(ATT,'附件05_ROI测算规则与参数口径.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估概况'
write_title(ws, f'{BRAND} · 会员体系年度ROI评估报告（窗口 {WIN} · 基准日{BASE_DATE} · 依据附件05 RO-01~08/附件04 AT-01~06）', 2)
ws.append([])
for a,b in [
 ('评估口径','官方商城（天猫旗舰店+独立站）+线下体验店小程序会员体系；四级普通/银卡/金卡/黑卡；增量归因=对照组基线扣除法（扣除本可自然发生的自然复购）'),
 ('权益成本合计',f'{COST_W}万元 = 券核销{A_TOTAL/10000:.2f}+积分{B_TOTAL/10000:.2f}+实物礼{C_TOTAL/10000:.2f}+运费险{D_TOTAL/10000:.2f}+系统分摊{SYS_FIXED_TOTAL/10000:.2f}（附件01）'),
 ('增量GMV',f'{INCR_GMV:,.0f}元 = {INCR_GMV/10000:.2f}万元 = 增量复购单数{INCR_ORDERS:,.0f}×各等级客单价；基线应复购{REP_M-INCR_ORDERS:,.0f}单已扣除（会员复购{REP_M:,}−基线）'),
 ('增量毛利与净收益',f'增量毛利=增量GMV×边际贡献率30%={INCR_M/10000:.2f}万元；年度净收益=增量毛利−权益成本={NET/10000:.2f}万元'),
 ('ROI与回收期',f'ROI=净收益÷权益成本={ROI}%；回收期=权益成本÷月均净贡献（{NET/10000/12:.2f}万/月）={PAYBACK:.1f}个月（约{PAYBACK/12:.1f}年）'),
 ('敏感性结论',f'复购提升幅度−20%情景ROI降至{SCEN["复购提升幅度−20%"]["roi"]:.1f}%近盈亏平衡；权益成本+20%情景ROI降至{SCEN["权益成本+20%"]["roi"]:.1f}%；三重不利组合（复购−20%/成本+20%/覆盖率−10%）净收益转负{SCEN["三重不利（复购−20%/成本+20%/覆盖−10%）"]["net"]/10000:.2f}万元；基准情景下复购提升幅度可下滑{(1-F_STAR)*100:.1f}%仍盈亏平衡'),
 ('结论与建议',f'会员体系年度ROI={ROI}%为正收益但安全边际有限：券核销与积分成本为最大变动项（合计{(A_TOTAL+B_TOTAL)/10000:.2f}万元、占总成本{(A_TOTAL+B_TOTAL)/C_COST*100:.0f}%），建议2026年权益预算中优先优化券核销率与积分兑换率，并将覆盖率扩张与复购提升挂钩考核'),
]: ws.append([a,b])
style_header(ws,2,2); autowidth(ws,[16,120]); wrap_all(ws,3)

ws = wb.create_sheet('权益成本明细')
hdr = ['成本项','金额（万元）','构成/口径','附件溯源']
ws.append(hdr); style_header(ws,1,len(hdr))
for a,b,c,d in [
 ('A 优惠券核销', round(A_TOTAL/10000,2), '银15.0万张×20%×¥13.5+金20.0万张×24%×¥15+黑7.5万张×28%×¥17.5+普11.0万张×16%×¥9；核销116,600张','附件01-A'),
 ('B 积分成本', round(B_TOTAL/10000,2), f'发放{TOTAL_PTS:,}分×¥0.0045/分（消费积分+活跃积分+等级积分+活动池，权责发生制）','附件01-B'),
 ('C 实物礼', round(C_TOTAL/10000,2), '生日礼21,800份+会员日周年礼8,900份+升级礼包4,300份（银金黑三级，单价¥14~¥66）','附件01-C'),
 ('D 运费险', round(D_TOTAL/10000,2), f'会员订单{O_M:,}单×¥0.80/单=100%覆盖','附件01-D'),
 ('E 系统与履约分摊', round(SYS_FIXED_TOTAL/10000,2), 'CRM平台及接口48.0万+数据中台分摊14.0万+运营人力分摊28.0万（固定项）','附件01-E'),
 ('权益成本合计', COST_W, 'A+B+C+D+E','附件01合计'),
]: ws.append([a,b,c,d])
autowidth(ws,[18,12,86,12]); wrap_all(ws,2)

ws = wb.create_sheet('增量GMV测算')
hdr = ['等级','会员活跃数','会员复购单数','对照组人均复购','基线应复购单数','增量复购单数','等级客单价（元）','增量GMV（元）']
ws.append(hdr); style_header(ws,1,len(hdr))
for x in incr:
    ws.append([x['lv'], x['n'], x['rep_m'], round(x['h_c'],4), round(x['baseline'],1),
               round(x['incr_orders'],1), next(r['aov'] for r in tier_rows if r['lv']==x['lv']), round(x['incr_gmv'])])
ws.append(['合计', N_M, REP_M, '', round(REP_M-INCR_ORDERS), round(INCR_ORDERS), '', round(INCR_GMV)])
ws.append([])
ws.append(['口径','增量复购单数=会员复购单数−基线应复购单数（对照组人均复购单数×会员基数，价位段匹配）；增量GMV=增量复购单数×等级客单价；基线扣除本可自然发生的自然复购（AT-03/04）'])
autowidth(ws,[8,11,12,12,14,12,13,13]); wrap_all(ws,2)

ws = wb.create_sheet('ROI与回收期')
hdr = ['测算项','数值','口径/公式']
ws.append(hdr); style_header(ws,1,len(hdr))
for a,b,c in [
 ('权益成本C', f'{C_COST:,.0f}元（{COST_W}万元）','附件01五项加总（RO-04）'),
 ('增量GMV', f'{INCR_GMV:,.0f}元（{INCR_GMV/10000:.2f}万元）','增量复购单数×等级客单价（RO-03）'),
 ('边际贡献率', f'{CM_RATE*100:.0f}%','毛利40%−佣金3%−汇损1%−履约5%−退货1%（RO-02）'),
 ('增量毛利M', f'{INCR_M:,.0f}元（{INCR_M/10000:.2f}万元）','=增量GMV×30%'),
 ('年度净收益', f'{NET:,.0f}元（{NET/10000:.2f}万元）','=增量毛利−权益成本'),
 ('ROI', f'{ROI}%','=年度净收益÷权益成本'),
 ('月均净贡献', f'{MONTHLY_NET:,.0f}元（{MONTHLY_NET/10000:.2f}万元/月）','=年度净收益÷12'),
 ('回收期', f'{PAYBACK:.1f}个月（约{PAYBACK/12:.1f}年）','=权益成本÷月均净贡献；年权益成本视为年度投入'),
 ('会员GMV占比参考', f'会员GMV{GMV_M/10000:.2f}万元；权益成本占会员GMV {C_COST/GMV_M*100:.1f}%','成本压力参考口径'),
]: ws.append([a,b,c])
autowidth(ws,[20,36,60]); wrap_all(ws,2)

ws = wb.create_sheet('敏感性分析')
hdr = ['情景','增量GMV（万元）','权益成本（万元）','年度净收益（万元）','ROI','回收期（月）']
ws.append(hdr); style_header(ws,1,len(hdr))
for k,v in SCEN.items():
    ws.append([k, round(v['gmv']/10000,2), round(v['cost']/10000,2), round(v['net']/10000,2),
               f'{v["roi"]:.1f}%', (f'{v["pb"]:.1f}' if v['pb'] else '不回收')])
ws.append([])
ws.append(['口径','RO-07：复购提升幅度=增量GMV同比例变动（成本不变）；权益成本=总成本同比例变动（收入不变）；覆盖率=会员基数/订单/变动成本同比例变动、固定系统成本不变；组合=复购−20%×成本+20%×覆盖率−10%'])
autowidth(ws,[34,14,14,16,8,12]); wrap_all(ws,2)

ws = wb.create_sheet('盈亏平衡')
hdr = ['测算项','数值','说明']
ws.append(hdr); style_header(ws,1,len(hdr))
for a,b,c in [
 ('盈亏平衡增量GMV', f'{BEP_GMV:,.0f}元（{BEP_GMV/10000:.2f}万元）','=权益成本÷边际贡献率30%（RO-06）'),
 ('当前增量GMV', f'{INCR_GMV:,.0f}元（{INCR_GMV/10000:.2f}万元）','基准情景'),
 ('安全边际（增量GMV可下滑）', f'{(1-F_STAR)*100:.1f}%',f'当前增量GMV的{F_STAR*100:.1f}%仍盈亏平衡；对应复购提升幅度可下滑{(1-F_STAR)*100:.1f}%'),
 ('权益成本上限', f'{INCR_M:,.0f}元（{INCR_M/10000:.2f}万元）','=增量毛利；当前成本{COST_W}万元，余量{(INCR_M-C_COST)/10000:.2f}万元（{(INCR_M-C_COST)/C_COST*100:.1f}%）'),
 ('盈亏平衡覆盖率', f'{COVER_M*100*F_STAR:.2f}%',f'基准覆盖率{COVER_M*100:.2f}%×复购系数{F_STAR:.4f}（单变量覆盖率口径）'),
]: ws.append([a,b,c])
autowidth(ws,[24,36,70]); wrap_all(ws,2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项','内容']
ws.append(hdr); style_header(ws,1,len(hdr))
for a,b in [
 ('规则引用','归因规则见附件04 AT-01~06（范围/同口径对比/基线扣除/增量GMV计价/相关≠因果/覆盖率）；测算规则见附件05 RO-01~08（币种/贡献率/公式/敏感性/复核）'),
 ('基线口径','增量复购=会员复购单数−基线应复购单数；基线=会员各等级活跃数×对应价位段对照组人均复购单数；扣除本可自然发生的自然复购是增量归因核心，未扣基线会把自然复购全记为会员贡献'),
 ('归因边界','对照组基线扣除法控制价位段/首购月份/类目结构，但会员自选择偏差与同期促销干扰可能使增量估计存在偏差；敏感性按复购提升幅度±10%/±20%覆盖（AT-05）'),
 ('成本口径','权益成本按权责发生制：券按核销量、积分按发放量（未兑换不冲回）、实物礼按发放份数、运费险按订单量、系统分摊为固定年费；变动项与会员规模联动、固定项不变（RO-04/07）'),
 ('与行为贡献口径差异','本表为财务ROI口径（权益成本闭合+增量GMV−基线+ROI/回收期+敏感性+BEP反推）；会员vs非会员行为对比（复购率/客单/LTV）为T5姊妹题口径，本题不展开行为画像'),
 ('复核链','会员运营数据分析→财务BP复核→会员运营总监与财务负责人会签；本表为年度会员体系ROI评估底稿，供2026权益预算编制参考，非预算审批单'),
]: ws.append([a,b])
autowidth(ws,[16,120]); wrap_all(ws,2)
wb.save(os.path.join(DEL,'会员体系年度ROI评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('window', WIN), ('base_date', BASE_DATE), ('scope', '官方商城+门店小程序会员体系（四级）'),
 ('member', OrderedDict([('by_tier', {lv: {'n': r['n'], 'orders': r['o'], 'aov': r['aov'], 'gmv': r['gmv'], 'rep_orders': r['rep']} for lv, r in zip(MEMBER.keys(), tier_rows)}),
                       ('N_m', N_M), ('orders_m', O_M), ('rep_orders_m', REP_M), ('gmv_m', GMV_M)])),
 ('control', OrderedDict([('by_segment', {r['seg']: {'n': r['n'], 'orders': r['o'], 'rep_orders': r['rep'], 'h_per_capita': round(r['h'], 6)} for r in ctrl_rows}),
                          ('N_c', N_C), ('orders_c', O_C), ('rep_orders_c', REP_C)])),
 ('attribution', OrderedDict([('baseline_rep_orders', round(REP_M - INCR_ORDERS, 1)), ('incr_rep_orders', round(INCR_ORDERS, 1)),
                              ('incr_orders_by_tier', {x['lv']: round(x['incr_orders'], 1) for x in incr}),
                              ('incr_gmv', round(INCR_GMV, 0)), ('cm_rate', CM_RATE), ('incr_margin', INCR_M)])),
 ('cost', OrderedDict([('A_coupon', round(A_TOTAL, 0)), ('B_points', round(B_TOTAL, 0)), ('C_gifts', round(C_TOTAL, 0)),
                       ('D_shipping_ins', round(D_TOTAL, 0)), ('E_system_fixed', SYS_FIXED_TOTAL),
                       ('variable_cost', round(A_TOTAL+B_TOTAL+C_TOTAL+D_TOTAL, 0)), ('total', C_COST), ('total_wan', COST_W)])),
 ('roi', OrderedDict([('net', NET), ('roi_pct', ROI), ('monthly_net', round(MONTHLY_NET, 0)), ('payback_months', round(PAYBACK, 1)),
                      ('coverage_pct', round(COVER_M*100, 2))])),
 ('breakeven', OrderedDict([('bep_gmv', round(BEP_GMV, 0)), ('f_star', round(F_STAR, 4)),
                            ('lift_downside_pct', round((1-F_STAR)*100, 1)), ('cost_ceiling', round(INCR_M, 0)),
                            ('cost_headroom', round(INCR_M - C_COST, 0))])),
 ('sensitivity', {k: {'gmv_wan': round(v['gmv']/10000, 2), 'cost_wan': round(v['cost']/10000, 2),
                      'net_wan': round(v['net']/10000, 2), 'roi_pct': round(v['roi'], 1),
                      'payback': (round(v['pb'], 1) if v['pb'] else None)} for k, v in SCEN.items()}),
 ('closure', f'增量GMV{INCR_GMV/10000:.2f}万×30%−权益成本{COST_W}万=净收益{NET/10000:.2f}万；ROI={ROI}%；回收期{PAYBACK:.1f}月'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
