#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037425339666212 评估区域供给覆盖（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby同城即时零售「澜州市」（新一线，化名）覆盖度分层评估——
#   主城区12个商圈单元按「供给密度」口径评估（合格商家数/单元面积k㎡），
#   郊县4县18个乡镇按「镇街覆盖率」口径评估（被覆盖乡镇数/乡镇总数），
#   双口径不混算，综合指标=人口加权覆盖率；评估基准日2025-12-15，订单窗口近30日。
# 自包含：单元底表/商家清单/客群画像/管线全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, math, os, sys, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE = dt.date(2025, 12, 15)       # 评估基准日
W_START, W_END = dt.date(2025, 11, 16), dt.date(2025, 12, 15)  # 订单窗口近30日
ELIG_SCORE = 4.3                   # 合格商家履约评分下限（COV-02）
DENSE_OK = 0.8                     # 主城有效覆盖密度线（适中下限）
TIER_D = [(1.5, '充足'), (0.8, '适中'), (0.3, '偏低'), (0.0, '盲区')]
TIER_JX = [(0.8, '高覆盖'), (0.6, '基本覆盖'), (0.4, '低覆盖'), (0.0, '覆盖盲区')]

def zc_tier(d):
    for th, t in TIER_D:
        if d >= th:
            return t

def jx_tier(r):
    for th, t in TIER_JX:
        if r >= th:
            return t

# ============================================================
# 评估单元底表
# 主城12商圈：(code, 区, 商圈名, 面积k㎡, 常住人口万, 质心x, 质心y, 30日订单)
# ============================================================
ZC = [
 ('ZC-01', '中澜区', '城芯商圈', 4.2, 8.6, 0.0, 0.0, 9800),
 ('ZC-02', '中澜区', '滨河商圈', 5.5, 7.2, 3.2, 0.8, 7600),
 ('ZC-03', '中澜区', '老城商圈', 3.8, 6.5, -2.6, 1.5, 6200),
 ('ZC-04', '高新区', '高新南商圈', 8.6, 9.4, 7.5, -3.0, 8900),
 ('ZC-05', '高新区', '大学城西商圈', 7.2, 5.8, 9.8, -1.2, 5400),
 ('ZC-06', '高新区', '软件园商圈', 6.4, 4.6, 6.2, -5.6, 4800),
 ('ZC-07', '滨湖区', '滨湖商圈', 9.8, 6.9, -6.0, -4.5, 6700),
 ('ZC-08', '滨湖区', '环湖东岸商圈', 11.2, 5.5, -9.5, -6.8, 5100),
 ('ZC-09', '滨湖区', '文旅古镇商圈', 6.0, 3.2, -7.8, -8.9, 2900),
 ('ZC-10', '临港区', '临港商圈', 10.5, 5.9, 12.5, 6.5, 5600),
 ('ZC-11', '临港区', '产业园商圈', 12.4, 4.8, 15.8, 8.2, 4200),
 ('ZC-12', '临港区', '保税新城商圈', 9.0, 3.6, 10.9, 9.6, 3400),
]
ZU = {z[0]: z for z in ZC}
ZC_POP = sum(z[4] for z in ZC)          # 72.0万
ZC_AREA = sum(z[3] for z in ZC)         # 94.6k㎡
ZC_ORD = sum(z[7] for z in ZC)          # 70600单

# 郊县4县18乡镇：(town, 县, 乡镇名, 常住人口万, 质心x, 质心y, 30日订单)
JX = [
 ('JX-A', '北渠县', '渠阳街道', 4.5, -18.0, 12.0, 1500),
 ('JX-A', '北渠县', '临河镇', 2.1, -15.5, 10.2, 620),
 ('JX-A', '北渠县', '沙坪乡', 1.6, -20.8, 14.5, 380),
 ('JX-A', '北渠县', '石桥镇', 1.9, -16.2, 15.8, 450),
 ('JX-A', '北渠县', '青松乡', 1.2, -22.5, 10.5, 210),
 ('JX-B', '安南县', '安南街道', 5.2, 10.0, -18.0, 1800),
 ('JX-B', '安南县', '双溪镇', 2.4, 12.5, -16.2, 700),
 ('JX-B', '安南县', '南岗乡', 1.5, 7.6, -20.4, 300),
 ('JX-B', '安南县', '桃源镇', 1.8, 13.8, -21.0, 360),
 ('JX-B', '安南县', '白鹤乡', 1.1, 5.5, -16.5, 180),
 ('JX-C', '云岭县', '云岭街道', 3.8, -20.0, -12.0, 1100),
 ('JX-C', '云岭县', '雾山镇', 1.4, -22.4, -10.5, 260),
 ('JX-C', '云岭县', '溪口乡', 1.2, -17.2, -14.8, 220),
 ('JX-C', '云岭县', '高坪乡', 0.9, -24.0, -15.0, 120),
 ('JX-D', '东原县', '东原街道', 4.1, 22.0, -5.0, 1300),
 ('JX-D', '东原县', '芦花镇', 1.6, 25.0, -3.2, 300),
 ('JX-D', '东原县', '望江乡', 1.3, 19.5, -8.0, 200),
 ('JX-D', '东原县', '新坝乡', 1.0, 26.5, -7.5, 140),
]
JX_POP = sum(t[3] for t in JX)          # 38.6万
JX_ORD = sum(t[6] for t in JX)          # 9660单
TOWNS = {t[0]: [] for t in JX}
for t in JX:
    TOWNS[t[0]].append(t)
CTY = {'JX-A': '北渠县', 'JX-B': '安南县', 'JX-C': '云岭县', 'JX-D': '东原县'}
ALL_POP = ZC_POP + JX_POP               # 110.6万

# 质心距离表
def dist(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])
ZC_XY = {z[0]: (z[5], z[6]) for z in ZC}
TOWN_XY = {t[2]: (t[4], t[5]) for t in JX}

# ============================================================
# 商家清单：(mid, 名称, 层, home单元/乡镇, 半径km, 主营类目, 评分, 状态, 上线日, 日能力)
# 合格=状态在营接单 AND 主营含母婴即时零售 AND 评分≥4.3（COV-02）
# ============================================================
M_BABY = '母婴即时零售'
MERCHANTS = [
 # 主城 eligible 35家
 ('ZC-M01', '萌贝母婴城芯1店', '主城', 'ZC-01', 4.0, M_BABY, 4.8, '在营', '2024-03-12', 220),
 ('ZC-M02', '优婴坊城芯2店', '主城', 'ZC-01', 3.5, M_BABY, 4.7, '在营', '2024-05-20', 180),
 ('ZC-M03', '贝安生活馆城芯3店', '主城', 'ZC-01', 3.2, M_BABY, 4.6, '在营', '2024-08-02', 160),
 ('ZC-M04', '稚爱母婴城芯4店', '主城', 'ZC-01', 2.5, M_BABY, 4.5, '在营', '2025-02-14', 140),
 ('ZC-M05', '萌贝母婴滨河店', '主城', 'ZC-02', 3.5, M_BABY, 4.7, '在营', '2024-04-08', 190),
 ('ZC-M06', '亲亲宝贝滨河店', '主城', 'ZC-02', 2.0, M_BABY, 4.4, '在营', '2025-01-22', 120),
 ('ZC-M09', '优婴坊滨河2店', '主城', 'ZC-02', 3.4, M_BABY, 4.5, '在营', '2024-11-30', 150),
 ('ZC-M10', '安儿乐滨河3店', '主城', 'ZC-02', 2.0, M_BABY, 4.3, '在营', '2025-06-10', 110),
 ('ZC-M07', '爱婴室老城店', '主城', 'ZC-03', 3.2, M_BABY, 4.6, '在营', '2024-06-15', 170),
 ('ZC-M08', '贝安生活馆老城店', '主城', 'ZC-03', 2.0, M_BABY, 4.5, '在营', '2025-03-08', 130),
 ('ZC-M11', '稚爱母婴老城2店', '主城', 'ZC-03', 2.0, M_BABY, 4.4, '在营', '2025-07-19', 100),
 ('ZC-M12', '萌贝母婴高新南店', '主城', 'ZC-04', 3.5, M_BABY, 4.7, '在营', '2024-09-26', 200),
 ('ZC-M13', '小象母婴高新南2店', '主城', 'ZC-04', 1.5, M_BABY, 4.3, '在营', '2025-08-30', 90),
 ('ZC-M14', '优婴坊高新南3店', '主城', 'ZC-04', 2.0, M_BABY, 4.5, '在营', '2025-04-11', 120),
 ('ZC-M15', '贝安生活馆大学城店', '主城', 'ZC-05', 3.0, M_BABY, 4.6, '在营', '2024-10-18', 160),
 ('ZC-M17', '亲亲宝贝大学城2店', '主城', 'ZC-05', 2.0, M_BABY, 4.4, '在营', '2025-05-06', 110),
 ('ZC-M19', '萌贝母婴大学城3店', '主城', 'ZC-05', 3.0, M_BABY, 4.5, '在营', '2025-02-27', 140),
 ('ZC-M21', '安儿乐大学城4店', '主城', 'ZC-05', 2.0, M_BABY, 4.3, '在营', '2025-09-15', 80),
 ('ZC-M22', '稚爱母婴大学城5店', '主城', 'ZC-05', 2.0, M_BABY, 4.4, '在营', '2025-10-08', 90),
 ('ZC-M16', '爱婴室软件园店', '主城', 'ZC-06', 3.0, M_BABY, 4.6, '在营', '2024-12-05', 150),
 ('ZC-M18', '小象母婴软件园2店', '主城', 'ZC-06', 2.0, M_BABY, 4.3, '在营', '2025-07-30', 90),
 ('ZC-M20', '贝安生活馆软件园3店', '主城', 'ZC-06', 3.0, M_BABY, 4.5, '在营', '2025-03-21', 120),
 ('ZC-M23', '萌贝母婴滨湖店', '主城', 'ZC-07', 5.0, M_BABY, 4.7, '在营', '2024-07-11', 210),
 ('ZC-M24', '优婴坊滨湖2店', '主城', 'ZC-07', 2.5, M_BABY, 4.4, '在营', '2025-05-28', 110),
 ('ZC-M28', '亲亲宝贝滨湖3店', '主城', 'ZC-07', 2.0, M_BABY, 4.3, '在营', '2025-08-14', 90),
 ('ZC-M29', '稚爱母婴滨湖4店', '主城', 'ZC-07', 2.0, M_BABY, 4.5, '在营', '2025-06-25', 100),
 ('ZC-M25', '爱婴室环湖东岸店', '主城', 'ZC-08', 4.5, M_BABY, 4.6, '在营', '2024-11-09', 160),
 ('ZC-M26', '贝安生活馆古镇店', '主城', 'ZC-09', 3.0, M_BABY, 4.5, '在营', '2025-01-17', 120),
 ('ZC-M27', '安儿乐古镇2店', '主城', 'ZC-09', 2.0, M_BABY, 4.3, '在营', '2025-09-03', 80),
 ('ZC-M30', '萌贝母婴临港店', '主城', 'ZC-10', 3.6, M_BABY, 4.6, '在营', '2024-12-22', 140),
 ('ZC-M31', '优婴坊产业园店', '主城', 'ZC-11', 4.0, M_BABY, 4.5, '在营', '2025-02-09', 130),
 ('ZC-M35', '小象母婴产业园2店', '主城', 'ZC-11', 2.0, M_BABY, 4.3, '在营', '2025-10-20', 70),
 ('ZC-M32', '爱婴室保税新城店', '主城', 'ZC-12', 5.2, M_BABY, 4.7, '在营', '2024-08-29', 180),
 ('ZC-M33', '贝安生活馆保税2店', '主城', 'ZC-12', 2.0, M_BABY, 4.4, '在营', '2025-04-16', 90),
 ('ZC-M34', '稚爱母婴保税3店', '主城', 'ZC-12', 2.0, M_BABY, 4.3, '在营', '2025-08-07', 80),
 # 主城不合格3家（对照：类目/状态/评分任一不满足）
 ('ZC-M36', '迅捷数码环湖店', '主城', 'ZC-08', 5.0, '数码家电', 4.9, '在营', '2024-05-16', 200),
 ('ZC-M37', '萌贝母婴产业园3店', '主城', 'ZC-11', 4.0, M_BABY, 4.8, '歇业整改', '2024-06-30', 0),
 ('ZC-M38', '亲亲宝贝城芯5店', '主城', 'ZC-01', 4.0, M_BABY, 4.1, '在营', '2024-09-19', 150),
 # 郊县 eligible 10家
 ('JX-M40', '渠阳母婴中心店', '郊县', '渠阳街道', 4.5, M_BABY, 4.6, '在营', '2024-10-12', 150),
 ('JX-M41', '临河母婴便利店', '郊县', '临河镇', 2.5, M_BABY, 4.4, '在营', '2025-04-22', 60),
 ('JX-M42', '石桥母婴便利店', '郊县', '石桥镇', 2.0, M_BABY, 4.3, '在营', '2025-06-18', 50),
 ('JX-M43', '渠阳母婴2店', '郊县', '渠阳街道', 2.0, M_BABY, 4.5, '在营', '2025-08-25', 70),
 ('JX-M44', '安南母婴中心店', '郊县', '安南街道', 3.5, M_BABY, 4.5, '在营', '2024-12-15', 130),
 ('JX-M45', '双溪母婴便利店', '郊县', '双溪镇', 2.5, M_BABY, 4.3, '在营', '2025-07-08', 50),
 ('JX-M46', '南岗母婴代买点', '郊县', '南岗乡', 2.0, M_BABY, 4.3, '在营', '2025-09-27', 40),
 ('JX-M47', '云岭母婴中心店', '郊县', '云岭街道', 3.0, M_BABY, 4.6, '在营', '2025-01-30', 110),
 ('JX-M48', '雾山母婴代买点', '郊县', '雾山镇', 2.0, M_BABY, 4.3, '在营', '2025-10-11', 40),
 ('JX-M49', '东原母婴中心店', '郊县', '东原街道', 3.0, M_BABY, 4.4, '在营', '2025-03-14', 100),
 # 郊县不合格1家
 ('JX-M50', '芦花农资便利店', '郊县', '芦花镇', 2.5, '农资五金', 4.6, '在营', '2024-11-21', 80),
]

def eligible(m):
    return m[7] == '在营' and m[5] == M_BABY and m[6] >= ELIG_SCORE and m[9] > 0

# 覆盖计算：主城=质心落入商家半径的商圈单元；郊县=质心落入半径的乡镇
def cover_units(m):
    home, r = m[3], m[4]
    if m[2] == '主城':
        hx, hy = ZC_XY[home]
        return sorted([z[0] for z in ZC if dist((hx, hy), ZC_XY[z[0]]) <= r])
    tx, ty = TOWN_XY[home]
    return sorted([t[2] for t in JX if dist((tx, ty), TOWN_XY[t[2]]) <= r])

ELIG = {m[0]: eligible(m) for m in MERCHANTS}
COVER = {m[0]: cover_units(m) for m in MERCHANTS}
n_elig = sum(1 for v in ELIG.values() if v)
n_inelig = len(MERCHANTS) - n_elig

# 主城密度与分级
zc_cnt = {z[0]: 0 for z in ZC}
zc_ms = {z[0]: [] for z in ZC}
for m in MERCHANTS:
    if m[2] == '主城' and ELIG[m[0]]:
        for u in COVER[m[0]]:
            zc_cnt[u] += 1
            zc_ms[u].append(m[0])
zc_den = {z[0]: zc_cnt[z[0]] / z[3] for z in ZC}
zc_tr = {z[0]: zc_tier(zc_den[z[0]]) for z in ZC}
zc_pri = {z[0]: round(z[7] * max(0.0, DENSE_OK - zc_den[z[0]]), 1) for z in ZC}
zc_dist = {t: sum(1 for z in ZC if zc_tr[z[0]] == t) for t in ['充足', '适中', '偏低', '盲区']}

# 郊县镇街覆盖
town_cov = {t[2]: False for t in JX}
town_ms = {t[2]: [] for t in JX}
for m in MERCHANTS:
    if m[2] == '郊县' and ELIG[m[0]]:
        for tn in COVER[m[0]]:
            town_cov[tn] = True
            town_ms[tn].append(m[0])
cty_stat = {}
for c, towns in TOWNS.items():
    cov = [t for t in towns if town_cov[t[2]]]
    r = len(cov) / len(towns)
    cty_stat[c] = dict(town_n=len(towns), cov_n=len(cov), rate=r, tier=jx_tier(r),
                       cov_pop=sum(t[3] for t in cov), pop=sum(t[3] for t in towns),
                       gap_ord=sum(t[6] for t in towns if not town_cov[t[2]]))
JX_COV_N = sum(s['cov_n'] for s in cty_stat.values())   # 10
JX_TOWN_N = len(JX)                                   # 18
JX_RATE = JX_COV_N / JX_TOWN_N                        # 55.6%
JX_COV_POP = sum(s['cov_pop'] for s in cty_stat.values())  # 28.5万
JX_GAP_ORD = sum(s['gap_ord'] for s in cty_stat.values())  # 1730单

# 人口覆盖率（COV-08）：主城密度≥0.8单元人口 + 郊县被覆盖乡镇人口
zc_eff = {z[0]: zc_den[z[0]] >= DENSE_OK for z in ZC}
ZC_EFF_POP = sum(z[4] for z in ZC if zc_eff[z[0]])      # 37.5万
ZC_POP_RATE = ZC_EFF_POP / ZC_POP
JX_POP_RATE = JX_COV_POP / JX_POP
ALL_RATE = (ZC_EFF_POP + JX_COV_POP) / ALL_POP

# 在途拓区管线（附件05，不计基准日口径）：上线后情景
PIPE = [
 ('ZC-P01', '萌贝母婴产业园4店（签约）', '主城', 'ZC-11', 4.0, M_BABY, '2025-12-22'),
 ('ZC-P02', '爱婴室环湖东岸2店（签约）', '主城', 'ZC-08', 4.5, M_BABY, '2025-12-25'),
 ('JX-P03', '芦花镇母婴代理点（签约）', '郊县', '芦花镇', 3.0, M_BABY, '2026-01-05'),
]
def pipe_cover(p):
    if p[2] == '主城':
        return [z[0] for z in ZC if dist(ZC_XY[p[3]], ZC_XY[z[0]]) <= p[4]]
    return [t[2] for t in JX if dist(TOWN_XY[p[3]], TOWN_XY[t[2]]) <= p[4]]
zc_cnt2 = dict(zc_cnt)
for p in PIPE:
    if p[2] == '主城':
        for u in pipe_cover(p):
            zc_cnt2[u] += 1
zc_den2 = {z[0]: zc_cnt2[z[0]] / z[3] for z in ZC}
zc_tr2 = {z[0]: zc_tier(zc_den2[z[0]]) for z in ZC}
town_cov2 = dict(town_cov)
for p in PIPE:
    if p[2] == '郊县':
        for tn in pipe_cover(p):
            town_cov2[tn] = True
cty_stat2 = {}
for c, towns in TOWNS.items():
    cov2 = [t for t in towns if town_cov2[t[2]]]
    cty_stat2[c] = dict(cov_n=len(cov2), rate=len(cov2) / len(towns), tier=jx_tier(len(cov2) / len(towns)))
zc_dist2 = {t: sum(1 for z in ZC if zc_tr2[z[0]] == t) for t in ['充足', '适中', '偏低', '盲区']}

# 验证打印
print('商家: 总%d 合格%d 不合格%d (主城%d 郊县%d)' % (
    len(MERCHANTS), n_elig, n_inelig,
    sum(1 for m in MERCHANTS if m[2] == '主城' and ELIG[m[0]]),
    sum(1 for m in MERCHANTS if m[2] == '郊县' and ELIG[m[0]])))
print('主城分级分布:', zc_dist, '管线后:', zc_dist2)
for z in ZC:
    print('%s %s area=%.1f n=%d den=%.4f %s pri=%.1f | after n=%d den=%.4f %s' % (
        z[0], z[2], z[3], zc_cnt[z[0]], zc_den[z[0]], zc_tr[z[0]], zc_pri[z[0]],
        zc_cnt2[z[0]], zc_den2[z[0]], zc_tr2[z[0]]))
for c in ['JX-A', 'JX-B', 'JX-C', 'JX-D']:
    s, s2 = cty_stat[c], cty_stat2[c]
    print('%s %s %d/%d=%.1f%% %s | after %d/%d=%.1f%% %s' % (
        c, CTY[c], s['cov_n'], s['town_n'], s['rate'] * 100, s['tier'],
        s2['cov_n'], len(TOWNS[c]), s2['rate'] * 100, s2['tier']))
print('郊县镇街覆盖率 %d/%d=%.4f  人口覆盖 %.1f/%.1f=%.4f  缺口单量 %d' % (
    JX_COV_N, JX_TOWN_N, JX_RATE, JX_COV_POP, JX_POP, JX_POP_RATE, JX_GAP_ORD))
print('主城人口覆盖 %.1f/%.1f=%.4f  全市 %.1f/%.1f=%.4f' % (
    ZC_EFF_POP, ZC_POP, ZC_POP_RATE, ZC_EFF_POP + JX_COV_POP, ALL_POP, ALL_RATE))
print('人口: 主城%.1f 郊县%.1f 全市%.1f  订单: 主城%d 郊县%d' % (ZC_POP, JX_POP, ALL_POP, ZC_ORD, JX_ORD))

# ============================================================
# 附件01 覆盖度分层评估规则 COV-01~10
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, '棉朵BloomBaby · 附件01 区域供给覆盖度分层评估规则（COV-01~10，澜州市试点，基准日%s）' % BASE.isoformat(), 4)
ws.append([])
hdr = ['规则编号', '指标/规则', '计算口径', '阈值与动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['COV-01', '评估单元划分', '主城区=12个商圈单元（中澜区3/高新区3/滨湖区3/临港区3）；郊县=4县18个乡镇（北渠县5/安南县5/云岭县4/东原县4）；单元底表见附件02', '主城与郊县为两个独立评估层，不互相比较密度'],
 ['COV-02', '合格商家口径', '在营状态+主营类目=母婴即时零售+履约评分≥4.3+有日履约能力；类目不符/歇业整改/评分<4.3均剔除', '合格商家是全部覆盖计算的分母基础'],
 ['COV-03', '主城供给密度', '单元合格商家数÷单元面积（家/k㎡）；商家覆盖单元=该单元质心与商家所在单元质心距离≤商家服务半径', '密度保留2位小数'],
 ['COV-04', '主城密度分级', '密度≥1.5充足；[0.8,1.5)适中；[0.3,0.8)偏低；<0.3盲区', '盲区/偏低=密度不足单元'],
 ['COV-05', '郊县镇街覆盖', '乡镇被覆盖=乡镇质心落入任一合格郊县商家服务半径；县域镇街覆盖率=被覆盖乡镇数÷乡镇总数', '覆盖率标注分母'],
 ['COV-06', '郊县覆盖分级', '镇街覆盖率≥80%高覆盖；[60%,80%)基本覆盖；[40%,60%)低覆盖；<40%覆盖盲区', '边界值取「就高」原则（80%入高覆盖、60%入基本覆盖）'],
 ['COV-07', '双口径不混算', '主城按供给密度评估、郊县按镇街覆盖率评估，两层指标不可直接比较或平均；综合结论用人口覆盖率衔接', '禁止用密度口径评价郊县、用镇街覆盖率评价主城'],
 ['COV-08', '人口覆盖率', '主城有效覆盖=密度≥0.8（适中及以上）单元的常住人口；郊县有效覆盖=被覆盖乡镇常住人口；全市覆盖率=(主城有效+郊县有效)÷试点总人口110.6万', '综合结论唯一指标'],
 ['COV-09', '缺口优先级分', '主城缺口单元：优先级分=单元30日订单量×max(0,0.8-密度)；郊县缺口：按未覆盖乡镇30日订单量降序', '越大越优先招商/建仓'],
 ['COV-10', '管线与改善情景', '附件05管线商家不计入基准日口径；改善情景=管线全部上线后重算密度/覆盖率', '用于验证缺口是否被在途供给缓解'],
]:
    ws.append(r)
autowidth(ws, [10, 18, 72, 44]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分级定义')
ws2.append(['层级', '口径', '分级', '含义']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('主城区', '供给密度=合格商家数/面积(家/k㎡)', '充足≥1.5', '密度高于舒适线，无需动作'),
 ('主城区', '同上', '适中[0.8,1.5)', '基本满足，监控即可'),
 ('主城区', '同上', '偏低[0.3,0.8)', '密度不足，高峰时段履约承压'),
 ('主城区', '同上', '盲区<0.3', '近乎无供给，优先招商/建仓'),
 ('郊县', '镇街覆盖率=被覆盖乡镇/乡镇总数', '高覆盖≥80%', '县域覆盖良好'),
 ('郊县', '同上', '基本覆盖[60%,80%)', '覆盖可接受，关注未覆盖乡镇'),
 ('郊县', '同上', '低覆盖[40%,60%)', '过半乡镇未覆盖，须布点'),
 ('郊县', '同上', '覆盖盲区<40%', '县域近乎空白，县域仓/代理点优先'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [10, 44, 18, 40]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径速查')
ws3.append(['口径项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('基准日', '2025-12-15；订单窗口=近30日（2025-11-16~12-15）'),
 ('覆盖判定', '单元/乡镇质心与商家所在点距离≤商家服务半径即被覆盖；距离按附件02质心坐标计算'),
 ('合格剔除', '数码家电/农资五金等非母婴即时零售类目、歇业整改状态、履约评分<4.3，均不计入'),
 ('分母口径', '主城密度分母=单元面积k㎡；郊县覆盖率分母=县域乡镇总数；全市覆盖率分母=试点总人口110.6万'),
 ('混算禁令', '主城密度与郊县覆盖率不可直接平均；跨层比较只用人口覆盖率（COV-08）'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 108]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_覆盖度分层评估规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 评估单元底表（主城12商圈 + 郊县18乡镇）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '主城商圈单元'
write_title(ws, '棉朵BloomBaby · 附件02-1 主城区评估单元底表（12个商圈单元，基准日%s）' % BASE.isoformat(), 8)
ws.append([])
hdr = ['单元编码', '所属区', '商圈名称', '面积(k㎡)', '常住人口(万)', '质心X(km)', '质心Y(km)', '近30日订单量']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for z in ZC:
    ws.append(list(z))
ws.append(['合计', '主城4区', '12单元', round(ZC_AREA, 1), round(ZC_POP, 1), '—', '—', ZC_ORD])
autowidth(ws, [10, 10, 16, 10, 13, 10, 10, 14]); wrap_all(ws, 4)

ws2 = wb.create_sheet('郊县乡镇单元')
write_title(ws2, '附件02-2 郊县评估单元底表（4县18个乡镇）', 7)
ws2.append([])
hdr2 = ['县域编码', '所属县', '乡镇名称', '常住人口(万)', '质心X(km)', '质心Y(km)', '近30日订单量']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for t in JX:
    ws2.append(list(t))
ws2.append(['合计', '4县', '18乡镇', round(JX_POP, 1), '—', '—', JX_ORD])
autowidth(ws2, [10, 10, 12, 13, 10, 10, 14]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('坐标口径', '质心坐标=以澜州市中心为原点的相对km坐标，用于商家-单元/乡镇覆盖距离计算'),
 ('人口口径', '常住人口为2025年三季度统计快报数，单位万人'),
 ('订单口径', '近30日=2025-11-16~12-15棉朵BloomBaby同城即时零售订单量（全品类）'),
 ('分层口径', '主城12单元按COV-03密度口径评估；郊县18乡镇按COV-05镇街覆盖率口径评估'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 108]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_评估单元底表.xlsx')); print('att02 done')

# ============================================================
# 附件03 在营商家供给清单（49家：合格45/不合格4）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家清单'
write_title(ws, '棉朵BloomBaby · 附件03 澜州市合作商家供给清单（49家：合格45/剔除4，基准日%s）' % BASE.isoformat(), 11)
ws.append([])
hdr = ['商家编号', '商家名称', '分层', '所在单元/乡镇', '服务半径(km)', '主营类目',
       '履约评分', '商家状态', '上线日期', '日履约能力(单/日)', '覆盖单元/乡镇(质心距离≤半径)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MERCHANTS:
    cov = '、'.join(COVER[m[0]]) if ELIG[m[0]] else '—（不计入：%s）' % (
        '非母婴即时零售类目' if m[5] != M_BABY else ('歇业整改' if m[7] != '在营' else '评分<4.3'))
    ws.append([m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], m[8], m[9], cov])
autowidth(ws, [9, 22, 7, 14, 12, 14, 9, 10, 12, 16, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('合格性核验')
ws2.append(['核验项', '口径', '结果']); style_header(ws2, 1, 3)
for a, b, c in [
 ('合格商家总数', 'COV-02四条件全满足', '%d家（主城%d+郊县%d）' % (
     n_elig, sum(1 for m in MERCHANTS if m[2] == '主城' and ELIG[m[0]]),
     sum(1 for m in MERCHANTS if m[2] == '郊县' and ELIG[m[0]]))),
 ('剔除明细', '类目/状态/评分任一不满足', 'ZC-M36数码家电、JX-M50农资五金（类目不符）；ZC-M37歇业整改（状态）；ZC-M38评分4.1（评分<4.3）'),
 ('覆盖映射', '质心距离≤服务半径', '主城商家覆盖1~3个商圈单元；郊县商家覆盖1~4个乡镇'),
 ('数据时点', '基准日在营快照', '状态/评分截取2025-12-15营业日结束口径'),
]:
    ws2.append([a, b, c])
autowidth(ws2, [14, 26, 80]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_在营商家供给清单.xlsx')); print('att03 done')

# ============================================================
# 附件04 母婴客群画像与需求分层
# ============================================================
# (单元, 母婴家庭占比%, 客单价¥, 月均订单增速%, 20-24点订单占比%) — 确定性值
PROF_ZC = {
 'ZC-01': (9.2, 168, 4.5, 31), 'ZC-02': (8.4, 152, 3.8, 29), 'ZC-03': (10.1, 138, 2.6, 27),
 'ZC-04': (12.6, 176, 8.9, 36), 'ZC-05': (7.3, 142, 5.4, 33), 'ZC-06': (8.8, 158, 6.2, 34),
 'ZC-07': (13.4, 171, 7.7, 30), 'ZC-08': (14.2, 166, 9.1, 28), 'ZC-09': (6.8, 129, 1.9, 24),
 'ZC-10': (11.5, 149, 8.4, 32), 'ZC-11': (9.9, 136, 7.2, 35), 'ZC-12': (10.7, 145, 6.8, 30),
}
PROF_JX = {
 'JX-A': (15.8, 118, 5.2, 21), 'JX-B': (14.6, 112, 4.6, 20),
 'JX-C': (16.9, 105, 3.4, 18), 'JX-D': (15.2, 108, 4.1, 19),
}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '主城客群画像'
write_title(ws, '棉朵BloomBaby · 附件04-1 主城区母婴客群画像与需求分层（12单元）', 8)
ws.append([])
hdr = ['单元编码', '商圈名称', '常住人口(万)', '母婴家庭占比', '母婴客群(万)', '客单价(¥)', '月均订单增速', '20-24点订单占比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for z in ZC:
    p = PROF_ZC[z[0]]
    ws.append([z[0], z[2], z[4], '%.1f%%' % p[0], round(z[4] * p[0] / 100, 2), p[1], '%.1f%%' % p[2], '%d%%' % p[3]])
autowidth(ws, [10, 16, 13, 12, 12, 10, 12, 15]); wrap_all(ws, 4)

ws2 = wb.create_sheet('郊县客群画像')
write_title(ws2, '附件04-2 郊县母婴客群画像与需求分层（4县）', 7)
ws2.append([])
hdr2 = ['县域编码', '县名', '常住人口(万)', '母婴家庭占比', '母婴客群(万)', '客单价(¥)', '月均订单增速']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for c in ['JX-A', 'JX-B', 'JX-C', 'JX-D']:
    p = PROF_JX[c]; pop = cty_stat[c]['pop']
    ws2.append([c, CTY[c], round(pop, 1), '%.1f%%' % p[0], round(pop * p[0] / 100, 2), p[1], '%.1f%%' % p[2]])
autowidth(ws2, [10, 10, 13, 12, 12, 10, 13]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('母婴家庭占比', '户籍+常住口径0-6岁婴幼儿家庭占常住人口家庭数比例（卫健委抽样+平台会员交叉）'),
 ('客群用途', '支撑缺口归因与招商优先级判读：母婴占比高而密度低的单元优先（如ZC-08占14.2%全城最高且为盲区）'),
 ('时段结构', '20-24点占比反映夜间即时需求强度；主城产业园/高新区夜间占比高与加班人群一致'),
 ('增速口径', '月均订单增速=近3个月环比几何平均'),
]:
    ws3.append([a, b])
autowidth(ws3, [16, 106]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_母婴客群画像与需求分层.xlsx')); print('att04 done')

# ============================================================
# 附件05 城市背景与在途拓区计划
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '城市背景'
write_title(ws, '棉朵BloomBaby · 附件05-1 澜州市同城即时零售试点背景', 2)
ws.append([])
ws.append(['项目', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('城市', '澜州市（化名，西南地区新一线城市）；棉朵BloomBaby同城即时零售第三批试点城'),
 ('试点范围', '主城4区12个商圈单元 + 郊县4县18个乡镇；试点区域常住人口110.6万'),
 ('开城时间', '主城区2024-03开城；郊县北渠县2024-10、安南县2024-12、云岭县2025-01、东原县2025-03'),
 ('服务承诺', '主城「1小时达」（半径3km内）；郊县「半日达」（中心店+乡镇代理点模式）'),
 ('履约时段', '每日09:00-23:00；郊县中心店09:00-21:00、代理点按乡镇作息'),
 ('评估基准日', '2025-12-15；订单窗口2025-11-16~12-15（近30日）'),
 ('评估目的', '双口径分层评估供给覆盖：识别主城密度不足单元与郊县未覆盖乡镇，输出招商/建仓优先级'),
 ('分层原因', '主城商家密度高、以面积密度衡量合理；郊县地广人稀、单商家辐射半径大，以镇街覆盖率衡量合理（COV-07）'),
]:
    ws.append([a, b])
autowidth(ws, [14, 104]); wrap_all(ws, 4)

ws2 = wb.create_sheet('在途拓区管线')
write_title(ws2, '附件05-2 签约待上线商家管线（基准日不计入供给，改善情景用，COV-10）', 6)
ws2.append([])
hdr2 = ['编号', '商家名称', '分层', '落位单元/乡镇', '服务半径(km)', '预计上线日期']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for p in PIPE:
    ws2.append(list(p))
autowidth(ws2, [9, 30, 7, 16, 13, 14]); wrap_all(ws2, 4)
ws3 = wb.create_sheet('管线口径')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('管线口径', '已签约并完成系统对接、按预计上线日期进入合格口径；基准日2025-12-15不计入'),
 ('改善情景', '管线3家全部上线后重算：主城ZC-08/10/11脱离盲区、ZC-09由偏低转适中；郊县东原县2/4=50%升至低覆盖'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 108]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_城市背景与在途拓区计划.xlsx')); print('att05 done')

# ============================================================
# deliverable《新一线城市覆盖度分层评估报告.xlsx》（6 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估总览'
write_title(ws, '棉朵BloomBaby · 新一线城市覆盖度分层评估报告 · 总览（澜州市 · 基准日%s · 双口径）' % BASE.isoformat(), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['评估范围', '主城12商圈单元+郊县4县18乡镇；商家49家（合格45）', '附件02/03；COV-01/02', '剔除4家：类目2/歇业1/评分1'],
 ['主城密度分级', '充足2 / 适中3 / 偏低4 / 盲区3（分母=12）', 'COV-03/04', '盲区=ZC-08/10/11（临港区2+滨湖区1）'],
 ['郊县覆盖分级', '北渠县80%高覆盖 / 安南县60%基本覆盖 / 云岭县50%低覆盖 / 东原县25%覆盖盲区', 'COV-05/06', '郊县整体镇街覆盖率10/18=55.6%'],
 ['全市人口覆盖率', '59.7%（66.0万/110.6万）', 'COV-08', '主城52.1%（37.5/72.0）；郊县73.8%（28.5/38.6）'],
 ['主城缺口优先级Top3', 'ZC-10临港商圈(2880.0)＞ZC-08环湖东岸(2713.9)＞ZC-11产业园(2343.9)', 'COV-09', '优先级分=订单×(0.8-密度)'],
 ['郊县未覆盖乡镇', '8个（青松乡/桃源镇/白鹤乡/溪口乡/高坪乡/芦花镇/望江乡/新坝乡），缺口单量1730单/30日', '附件02/03', '东原县3个、云岭县2个、安南县2个、北渠县1个'],
 ['管线后情景', '主城盲区清零：ZC-08/10/11均转偏低、ZC-09转适中（充足2/适中4/偏低6/盲区0）；东原县25%→50%低覆盖', '附件05；COV-10', '基准口径不受影响'],
 ['核心结论', '主城面积覆盖广但密度不足（盲区均在新拓区）；郊县单点辐射大但布点稀疏，双口径揭示两类不同缺口', 'COV-07', '主城靠加密商家、郊县靠乡镇布点'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [18, 60, 20, 48]); wrap_all(ws, 4)

ws = wb.create_sheet('主城密度明细')
write_title(ws, '报告 · 主城区供给密度明细（12单元，COV-03/04，按密度升序）', 9)
ws.append([])
hdr = ['单元编码', '所属区', '商圈名称', '面积(k㎡)', '常住人口(万)', '30日订单', '合格商家数', '供给密度(家/k㎡)', '密度分级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for z in sorted(ZC, key=lambda z: zc_den[z[0]]):
    ws.append([z[0], z[1], z[2], z[3], z[4], z[7], zc_cnt[z[0]], round(zc_den[z[0]], 2), zc_tr[z[0]]])
ws.append([])
ws.append(['分级分布', '', '', '', '', '', '', '充足2/适中3/偏低4/盲区3', '分母=12'])
autowidth(ws, [10, 9, 16, 10, 12, 10, 11, 14, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('郊县覆盖明细')
write_title(ws, '报告 · 郊县镇街覆盖明细（4县18乡镇，COV-05/06）', 8)
ws.append([])
hdr = ['县域编码', '县名', '乡镇数', '被覆盖乡镇数', '镇街覆盖率', '覆盖分级', '未覆盖乡镇', '未覆盖30日订单']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in ['JX-A', 'JX-B', 'JX-C', 'JX-D']:
    s = cty_stat[c]
    uncov = [t[2] for t in TOWNS[c] if not town_cov[t[2]]]
    ws.append([c, CTY[c], s['town_n'], s['cov_n'], '%d/%d=%.1f%%' % (s['cov_n'], s['town_n'], s['rate'] * 100),
               s['tier'], '、'.join(uncov), s['gap_ord']])
ws.append([])
ws.append(['合计', '郊县整体', JX_TOWN_N, JX_COV_N, '10/18=55.6%', '低覆盖', '8个乡镇', JX_GAP_ORD])
autowidth(ws, [10, 9, 8, 12, 14, 10, 42, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('覆盖缺口与优先级')
write_title(ws, '报告 · 覆盖缺口与优先级排序（主城按COV-09优先级分，郊县按缺口单量）', 8)
ws.append([])
ws.append(['主城缺口单元', '密度', '分级', '30日订单', '优先级分', '排序', '建议动作', '管线缓解']); style_header(ws, ws.max_row, 8)
gap_z = sorted([z for z in ZC if zc_den[z[0]] < DENSE_OK], key=lambda z: -zc_pri[z[0]])
for i, z in enumerate(gap_z, 1):
    zc = z[0]
    after = '%d家→密度%.2f %s' % (zc_cnt2[zc], zc_den2[zc], zc_tr2[zc])
    act = ('前置仓+招商双轨（盲区）' if zc_tr[zc] == '盲区' else '定向招商加密（偏低）')
    ws.append(['%s %s' % (zc, z[2]), round(zc_den[zc], 2), zc_tr[zc], z[7], zc_pri[zc], 'P%d' % i, act, after])
ws.append([])
ws.append(['郊县未覆盖乡镇', '所属县', '常住人口(万)', '30日订单', '缺口排序', '', '建议动作', '管线缓解']); style_header(ws, ws.max_row, 8)
gap_t = sorted([t for t in JX if not town_cov[t[2]]], key=lambda t: -t[6])
for i, t in enumerate(gap_t, 1):
    after = '芦花镇代理点上线后覆盖' if t[2] == '芦花镇' else '无管线，须新增布点'
    ws.append([t[2], CTY[t[0]], t[3], t[6], 'R%d' % i, '', '乡镇代理点/县仓扩半径', after])
autowidth(ws, [18, 8, 8, 10, 10, 8, 26, 26]); wrap_all(ws, 4)

ws = wb.create_sheet('人口覆盖综合指数')
write_title(ws, '报告 · 人口加权覆盖率（COV-08，全市综合唯一口径）', 5)
ws.append([])
hdr = ['层级', '有效覆盖人口(万)', '层级总人口(万)', '人口覆盖率', '覆盖口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('主城区（密度≥0.8单元）', round(ZC_EFF_POP, 1), round(ZC_POP, 1), '%.1f%%' % (ZC_POP_RATE * 100), '适中及以上5个单元人口：ZC-01/02/03/04/05'),
 ('郊县（被覆盖乡镇）', round(JX_COV_POP, 1), round(JX_POP, 1), '%.1f%%' % (JX_POP_RATE * 100), '10个被覆盖乡镇人口'),
 ('全市试点区', round(ZC_EFF_POP + JX_COV_POP, 1), round(ALL_POP, 1), '%.1f%%' % (ALL_RATE * 100), '主城+郊县有效覆盖人口÷110.6万'),
]:
    ws.append(list(row))
autowidth(ws, [24, 16, 14, 11, 52]); wrap_all(ws, 4)
ws2r = ws.max_row
ws.append([])
ws.append(['解读', '主城52.1%＜郊县73.8%并非主城更差：主城口径要求密度≥0.8的「有效供给」，郊县口径只要求「有供给」——双口径差异本身即结论（主城加密、郊县布点）', '', '', ''])
wrap_all(ws, ws2r)

ws = wb.create_sheet('口径说明')
write_title(ws, '报告 · 口径与数据来源说明', 2)
ws.append([])
ws.append(['项目', '说明']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('报告名称', '新一线城市覆盖度分层评估报告（澜州市，基准日2025-12-15）'),
 ('数据来源', '附件01规则COV-01~10；附件02单元底表（12商圈+18乡镇质心/人口/订单）；附件03商家49家（合格45）；附件04客群画像；附件05管线3家'),
 ('密度口径', '主城：合格商家数÷面积；商家覆盖=单元质心距离≤半径；分级1.5/0.8/0.3（COV-03/04）'),
 ('覆盖口径', '郊县：被覆盖乡镇÷乡镇总数；分级80/60/40%（COV-05/06）；边界就高（北渠县80%入高覆盖、安南县60%入基本覆盖）'),
 ('不混算纪律', '密度与镇街覆盖率不可平均；跨层只用人口覆盖率59.7%衔接（COV-07/08）'),
 ('结果核对', '主城充足2/适中3/偏低4/盲区3；郊县高1/基本1/低1/盲区1；未覆盖乡镇8个缺口1730单；管线后盲区清零'),
]:
    ws.append([a, b])
autowidth(ws, [14, 108]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '新一线城市覆盖度分层评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), window=[W_START.isoformat(), W_END.isoformat()],
    merchants=dict(total=len(MERCHANTS), eligible=n_elig, excluded=n_inelig,
                   zc_elig=sum(1 for m in MERCHANTS if m[2] == '主城' and ELIG[m[0]]),
                   jx_elig=sum(1 for m in MERCHANTS if m[2] == '郊县' and ELIG[m[0]]),
                   excluded_detail={m[0]: ('类目' if m[5] != M_BABY else ('状态' if m[7] != '在营' else '评分')) for m in MERCHANTS if not ELIG[m[0]]}),
    zc=dict(units=len(ZC), area=round(ZC_AREA, 1), pop=round(ZC_POP, 1), orders=ZC_ORD,
            per_unit={z[0]: dict(n=zc_cnt[z[0]], den=round(zc_den[z[0]], 4), tier=zc_tr[z[0]],
                                 pri=zc_pri[z[0]], after_n=zc_cnt2[z[0]],
                                 after_den=round(zc_den2[z[0]], 4), after_tier=zc_tr2[z[0]]) for z in ZC},
            dist=zc_dist, dist_after=zc_dist2),
    jx=dict(towns=JX_TOWN_N, covered=JX_COV_N, rate=round(JX_RATE, 4),
            cov_pop=round(JX_COV_POP, 1), pop=round(JX_POP, 1), pop_rate=round(JX_POP_RATE, 4),
            gap_orders=JX_GAP_ORD,
            counties={c: dict(cov='%d/%d' % (cty_stat[c]['cov_n'], cty_stat[c]['town_n']),
                              rate=round(cty_stat[c]['rate'], 4), tier=cty_stat[c]['tier'],
                              gap_ord=cty_stat[c]['gap_ord'],
                              after_cov='%d/%d' % (cty_stat2[c]['cov_n'], len(TOWNS[c])),
                              after_tier=cty_stat2[c]['tier']) for c in CTY}),
    pop_coverage=dict(zc_eff_pop=round(ZC_EFF_POP, 1), zc_pop=round(ZC_POP, 1), zc_rate=round(ZC_POP_RATE, 4),
                      jx_cov_pop=round(JX_COV_POP, 1), jx_pop=round(JX_POP, 1), jx_rate=round(JX_POP_RATE, 4),
                      all_eff=round(ZC_EFF_POP + JX_COV_POP, 1), all_pop=round(ALL_POP, 1), all_rate=round(ALL_RATE, 4)),
    pipeline=[dict(id=p[0], covers=pipe_cover(p), onboard=p[6]) for p in PIPE],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
