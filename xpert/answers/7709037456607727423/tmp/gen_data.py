#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037456607727423 本地供给运营工作流/监控商家在线状态（P1 meta_hit=true）
# 场景：棉朵母婴平台BloomBaby「同城速配」夜间值守在线监控周报。
#   2025-12-01~12-07 七晚，值守窗口22:00-06:00=480min/商家夜，8个小时级监控时段。
#   4城28家在营商家（SEA/BOS/SF/AT各7家）。
#   三大核验：①夜间时段覆盖率（单夜/周级评级）②自动开关店配置核验（配置缺陷+执行漂移）
#   ③夜间告警响应台账（N1/N2分级、响应/恢复SLA、断网恢复核验）。
#   与姊妹题差异：T2=双11大促日30min粒度三指标日报；T5=24h标签月度合规巡检扣罚；
#   本题=夜间值守周覆盖率+开关店配置核验+告警响应台账（小时粒度、周聚合）。
# 产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json（数字自洽证据）。
# 自包含：全部数据内联+固定种子确定性生成；样式复用 tmp/package_template/xlsx_common.py。
import json, os, sys, random
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)
RNG = random.Random(20251201)

# ============================================================
# 常量：城市 / 商家 / 夜次 / 时段
# ============================================================
CITIES = {'SEA': '西雅图', 'BOS': '波士顿', 'SF': '旧金山', 'AT': '亚特兰大'}
CITY_ORDER = ['SEA', 'BOS', 'SF', 'AT']

# (编号, 名称, 城市, 网格, 层级, 上线日期, 夜间履约能力(单/夜), 履约评分, 4G备份, 夜间值班人数, 开关店模式)
MERCHANTS = [
    ('SE-01', '西雅图旗舰仓',     'SEA', 'SE-G1', '头部', '2025-02-10', 620, 95, '有', 6, '定时自动'),
    ('SE-02', '贝尔城母婴店',     'SEA', 'SE-G2', '成长', '2025-04-18', 540, 88, '有', 4, '定时自动'),
    ('SE-03', '雷尼尔社区店',     'SEA', 'SE-G3', '成长', '2025-05-26', 500, 87, '有', 4, '定时自动'),
    ('SE-04', '塔科马优选店',     'SEA', 'SE-G4', '成长', '2025-06-15', 480, 86, '无', 3, '定时自动'),
    ('SE-05', '埃弗雷特新店',     'SEA', 'SE-G5', '新店', '2025-10-20', 320, 81, '有', 2, '定时自动'),
    ('SE-06', '贝尔维尤配送点',   'SEA', 'SE-G6', '成长', '2025-08-30', 470, 84, '无', 3, '半自动'),
    ('SE-07', '柯克兰新店',       'SEA', 'SE-G7', '新店', '2025-11-05', 310, 80, '有', 2, '半自动'),
    ('BO-01', '市中心旗舰仓',     'BOS', 'BO-G1', '头部', '2025-02-22', 640, 96, '有', 6, '定时自动'),
    ('BO-02', '剑桥母婴店',       'BOS', 'BO-G2', '成长', '2025-04-05', 550, 88, '有', 4, '定时自动'),
    ('BO-03', '南波士顿优选店',   'BOS', 'BO-G3', '成长', '2025-05-19', 520, 86, '无', 3, '定时自动'),
    ('BO-04', '布鲁克莱恩社区店', 'BOS', 'BO-G4', '成长', '2025-07-07', 500, 85, '有', 4, '定时自动'),
    ('BO-05', '昆西配送点',       'BOS', 'BO-G5', '新店', '2025-10-28', 330, 82, '有', 2, '定时自动'),
    ('BO-06', '坎布里奇新店',     'BOS', 'BO-G6', '新店', '2025-11-08', 310, 80, '无', 2, '半自动'),
    ('BO-07', '灯塔山社区店',     'BOS', 'BO-G7', '成长', '2025-09-10', 460, 83, '无', 3, '半自动'),
    ('SF-01', '旧金山旗舰仓',     'SF',  'SF-G1', '头部', '2025-02-14', 630, 96, '有', 6, '定时自动'),
    ('SF-02', '圣何塞母婴仓',     'SF',  'SF-G2', '成长', '2025-04-11', 560, 87, '有', 4, '定时自动'),
    ('SF-03', '奥克兰优选店',     'SF',  'SF-G3', '成长', '2025-05-23', 540, 86, '无', 3, '定时自动'),
    ('SF-04', '马林社区店',       'SF',  'SF-G4', '成长', '2025-07-19', 490, 85, '有', 4, '半自动'),
    ('SF-05', '戴利城配送点',     'SF',  'SF-G5', '新店', '2025-10-16', 320, 81, '无', 2, '定时自动'),
    ('SF-06', '弗里蒙特新店',     'SF',  'SF-G6', '新店', '2025-11-01', 310, 80, '有', 2, '定时自动'),
    ('SF-07', '伯克利社区店',     'SF',  'SF-G7', '成长', '2025-09-21', 470, 84, '有', 3, '半自动'),
    ('AT-01', '亚特兰大旗舰仓',   'AT',  'AT-G1', '头部', '2025-02-18', 620, 95, '有', 6, '定时自动'),
    ('AT-02', '玛丽埃塔母婴店',   'AT',  'AT-G2', '成长', '2025-04-25', 550, 87, '无', 4, '半自动'),
    ('AT-03', '德卡特配送点',     'AT',  'AT-G3', '成长', '2025-06-08', 520, 85, '有', 3, '半自动'),
    ('AT-04', '桑迪斯普林斯优选店','AT', 'AT-G4', '成长', '2025-07-30', 500, 84, '无', 3, '定时自动'),
    ('AT-05', '亚历山德里亚新店', 'AT',  'AT-G5', '新店', '2025-10-23', 320, 81, '有', 2, '定时自动'),
    ('AT-06', '科布社区店',       'AT',  'AT-G6', '新店', '2025-10-30', 300, 80, '无', 1, '人工值守'),
    ('AT-07', '乔治亚大道店',     'AT',  'AT-G7', '成长', '2025-08-16', 480, 83, '有', 3, '半自动'),
]
M = {m[0]: dict(name=m[1], city=m[2], grid=m[3], tier=m[4], onboard=m[5],
                cap=m[6], score=m[7], backup=m[8], duty=m[9], mode=m[10]) for m in MERCHANTS}
MIDS = [m[0] for m in MERCHANTS]
assert len(MIDS) == 28

# 7个夜次：2025-12-01(一)~12-07(日)
NIGHTS = ['2025-12-01', '2025-12-02', '2025-12-03', '2025-12-04',
          '2025-12-05', '2025-12-06', '2025-12-07']
WDAY = ['一', '二', '三', '四', '五', '六', '日']
NN = len(NIGHTS)                                    # 7
SCHED_MIN = 480                                     # 22:00-06:00
SLOT_N = 8                                          # 8个小时级时段

def slot_clock(i, plus_min=0):
    """时段i起始时刻 + plus_min → 'HH:MM'（跨零点处理）"""
    t = (22 * 60 + i * 60 + plus_min) % 1440
    return '%02d:%02d' % (t // 60, t % 60)

def slot_label(i):
    return '%s-%s' % (slot_clock(i), slot_clock(i, 60))

# ---- 开关店配置（附件02配置表） ----
# (自动上线配置, 自动下线配置) 以HH:MM表示；默认21:45上线/06:10下线
CFG = {mid: ('21:45', '06:10') for mid in MIDS}
CFG['AT-05'] = ('21:45', '05:40')    # 配置缺陷：下线早于06:05
CFG['BO-05'] = ('21:45', '05:35')    # 配置缺陷：下线早于06:05
CFG['SF-06'] = ('22:10', '06:10')    # 配置缺陷：上线晚于21:55
CFG_EFFECT = {mid: '2025-11-01' for mid in MIDS}
CFG_EFFECT['SE-07'] = '2025-11-10'
CFG_EFFECT['BO-06'] = '2025-11-12'
CFG_EFFECT['SF-06'] = '2025-11-05'
CFG_EFFECT['AT-06'] = '2025-11-08'

def cfg_min(t):
    h, m = t.split(':')
    return int(h) * 60 + int(m)

# ---- 夜间覆盖剖面 ----
# d[7]=开店延迟min（首个在线时刻=22:00+d）；g[7]=关店提前min（末在线=06:00-g）
# off{night:{slots}}=整时段离线（online=0）；其余时段online=60
def P(d, g, off):
    return dict(d=d, g=g, off=off or {})

PROF = {
    # SEA
    'SE-01': P([0, 5, 0, 5, 0, 0, 5],  [0] * 7, {}),
    'SE-02': P([5, 5, 10, 5, 0, 5, 10], [0, 0, 0, 0, 0, 0, 10], {3: {4}}),
    'SE-03': P([5, 0, 5, 0, 5, 0, 5],  [0, 5, 0, 0, 0, 5, 0], {}),
    'SE-04': P([5, 5, 10, 5, 10, 5, 10], [0, 0, 0, 0, 5, 0, 5], {4: {2, 3, 4}}),
    'SE-05': P([5, 10, 5, 15, 5, 10, 5], [5, 0, 5, 0, 5, 0, 5], {2: {3}, 4: {2, 3}, 6: {5}}),
    'SE-06': P([10, 15, 10, 20, 10, 15, 10], [0, 0, 10, 0, 0, 10, 0], {3: {4}}),
    'SE-07': P([10, 10, 15, 10, 10, 15, 10], [5, 0, 5, 0, 5, 0, 5], {}),
    # BOS
    'BO-01': P([0, 5, 0, 0, 5, 0, 0],  [0] * 7, {}),
    'BO-02': P([5, 5, 10, 5, 5, 10, 5],  [0] * 7, {5: {2}}),
    'BO-03': P([5, 0, 5, 5, 0, 5, 0],  [0, 0, 5, 0, 0, 0, 5], {}),
    'BO-04': P([5, 10, 5, 10, 5, 10, 5], [0, 5, 0, 0, 5, 0, 0], {0: {2, 3}, 3: {4}, 5: {1, 2}, 6: {5}}),
    'BO-05': P([10, 10, 15, 10, 10, 15, 10], [25] * 7, {}),
    'BO-06': P([10, 10, 15, 10, 10, 15, 10], [5, 5, 0, 5, 5, 0, 5], {}),
    'BO-07': P([10, 10, 15, 10, 10, 15, 10], [5, 10, 5, 10, 5, 10, 5], {5: {2}}),
    # SF
    'SF-01': P([0, 0, 5, 0, 5, 0, 0],  [0] * 7, {}),
    'SF-02': P([5, 5, 10, 5, 0, 5, 10], [0, 0, 0, 5, 0, 0, 0], {1: {4}}),
    'SF-03': P([5, 0, 5, 5, 0, 5, 0],  [0, 5, 0, 0, 5, 0, 0], {}),
    'SF-04': P([5, 10, 5, 15, 5, 10, 5], [0, 10, 0, 0, 10, 0, 0], {2: {4, 5}}),
    'SF-05': P([5, 10, 5, 10, 5, 10, 5], [0, 5, 0, 5, 0, 5, 0], {1: {3, 4}, 3: {2, 3}, 5: {4, 5}, 6: {1, 2}}),
    'SF-06': P([10, 25, 10, 15, 10, 20, 10], [0, 10, 0, 0, 10, 0, 0], {6: {2}}),
    'SF-07': P([5, 10, 5, 0, 10, 5, 0],  [0, 0, 0, 0, 0, 0, 5], {}),
    # AT
    'AT-01': P([0, 5, 0, 0, 5, 0, 0],  [0] * 7, {}),
    'AT-02': P([10, 10, 15, 10, 10, 15, 10], [30, 0, 30, 0, 30, 0, 30], {3: {4}, 5: {2, 3}}),
    'AT-03': P([10, 10, 10, 15, 10, 10, 10], [10, 0, 10, 0, 10, 0, 10], {1: {3, 4}}),
    'AT-04': P([5, 5, 10, 5, 5, 10, 5],  [0] * 7, {6: {3}}),
    'AT-05': P([5, 10, 5, 10, 5, 10, 5],  [20] * 7, {4: {3}}),
    'AT-06': P([5, 5, 10, 5, 5, 10, 5],  [0, 0, 5, 0, 0, 5, 0], {0: {3, 4, 5}, 1: {5}, 2: {4, 5}, 4: {4, 5}}),
    'AT-07': P([5, 10, 5, 10, 5, 10, 5],  [0, 5, 0, 5, 0, 5, 0], {}),
}
for mid in MIDS:
    assert mid in PROF

# ---- 时段在线min计算：slot0=60-d, slot7=60-g, slots1-6 off→0 else 60 ----
def slot_online(mid, ni, si):
    p = PROF[mid]
    if si == 0:
        return 60 - p['d'][ni]
    if si == SLOT_N - 1:
        return 60 - p['g'][ni]
    return 0 if si in p['off'].get(ni, set()) else 60

# ============================================================
# 生成明细行（1568行 = 28商家×7夜×8时段）与聚合
# ============================================================
ROWS = []
for mid in MIDS:
    for ni in range(NN):
        for si in range(SLOT_N):
            on = slot_online(mid, ni, si)
            rate = on / 60.0
            if on < 30:
                st = '离线'
            elif on < 60:
                st = '部分在线'
            else:
                st = '正常'
            ROWS.append(dict(mid=mid, ni=ni, si=si, on=on, rate=rate, status=st))
assert len(ROWS) == 28 * NN * SLOT_N == 1568
print('rows=%d' % len(ROWS))

# ---- 商家×夜聚合：覆盖率 / 首末在线 / 离线段 ----
NIGHT_SUM = {}   # (mid,ni) -> dict
for mid in MIDS:
    for ni in range(NN):
        ons = [slot_online(mid, ni, si) for si in range(SLOT_N)]
        cov_min = sum(ons)
        cov_rate = cov_min / SCHED_MIN
        # 离线段（时段在线<50%即<30min 的连续段）
        off_idx = [si for si in range(SLOT_N) if ons[si] < 30]
        segs, cur = [], []
        for si in off_idx:
            if cur and si == cur[-1] + 1:
                cur.append(si)
            else:
                if cur:
                    segs.append(cur)
                cur = [si]
        if cur:
            segs.append(cur)
        # 首末在线时刻
        d = PROF[mid]['d'][ni]
        g = PROF[mid]['g'][ni]
        first = '≤22:00' if d == 0 else '22:%02d' % d
        last = '≥06:00' if g == 0 else '%02d:%02d' % ((22 * 60 + 480 - g) // 60 % 24, (22 * 60 + 480 - g) % 60)
        open_ok = d <= 5
        close_ok = g <= 5
        NIGHT_SUM[(mid, ni)] = dict(cov_min=cov_min, cov_rate=cov_rate, segs=segs,
                                    first=first, last=last, open_ok=open_ok, close_ok=close_ok,
                                    dev=(0 if open_ok else 1) + (0 if close_ok else 1))

# ---- 商家周聚合与周级评级（NIT-04） ----
MERCH_SUM = {}
for mid in MIDS:
    cov = sum(NIGHT_SUM[(mid, ni)]['cov_min'] for ni in range(NN))
    rate = cov / (NN * SCHED_MIN)
    if rate >= 0.96:
        grade = 'A'
    elif rate >= 0.92:
        grade = 'B'
    elif rate >= 0.85:
        grade = 'C'
    else:
        grade = 'D'
    open_dev = sum(1 for ni in range(NN) if not NIGHT_SUM[(mid, ni)]['open_ok'])
    close_dev = sum(1 for ni in range(NN) if not NIGHT_SUM[(mid, ni)]['close_ok'])
    MERCH_SUM[mid] = dict(cov_min=cov, rate=rate, grade=grade,
                          open_dev=open_dev, close_dev=close_dev,
                          dev_nights=open_dev + close_dev)
GRADES = {g: sorted(m for m in MIDS if MERCH_SUM[m]['grade'] == g) for g in 'ABCD'}
print('grades:', {g: len(v) for g, v in GRADES.items()})
print('D:', GRADES['D'], 'C:', GRADES['C'], 'B:', GRADES['B'])
for m in GRADES['D'] + GRADES['C']:
    print('  ', m, 'rate=%.4f cov=%d dev=%d' % (MERCH_SUM[m]['rate'], MERCH_SUM[m]['cov_min'], MERCH_SUM[m]['dev_nights']))

# ---- 配置核验 ----
def cfg_ok(mid):
    on, off = CFG[mid]
    return cfg_min(on) <= cfg_min('21:55') and cfg_min(off) >= cfg_min('06:05')
CFG_DEFECT = sorted(m for m in MIDS if not cfg_ok(m))
DRIFT = sorted(m for m in MIDS if cfg_ok(m) and MERCH_SUM[m]['dev_nights'] >= 4)
ATTN = sorted(m for m in MIDS if cfg_ok(m) and 1 <= MERCH_SUM[m]['dev_nights'] <= 3)
print('cfg_defect:', CFG_DEFECT, 'drift:', DRIFT, 'attn:', ATTN)

# ---- 告警工单（附件03）：离线段→工单 ----
# N1=单时段离线(60min)：响应≤20/恢复≤60；N2=连续≥2时段：响应≤10/恢复≤120
RESP = {
    ('SE-02', 3): 14, ('SE-04', 4): 9, ('SE-05', 2): 16, ('SE-05', 4): 8, ('SE-05', 6): 15,
    ('SE-06', 3): 13,
    ('BO-02', 5): 17, ('BO-04', 0): 7, ('BO-04', 3): 12, ('BO-04', 5): 9, ('BO-04', 6): 24,
    ('BO-07', 5): 15,
    ('SF-02', 1): 14, ('SF-04', 2): 8,
    ('SF-05', 1): 9, ('SF-05', 3): 14, ('SF-05', 5): 8, ('SF-05', 6): 9,
    ('SF-06', 6): 16,
    ('AT-02', 3): 15, ('AT-02', 5): 8,
    ('AT-03', 1): 9, ('AT-04', 6): 13, ('AT-05', 4): 14,
    ('AT-06', 0): 9, ('AT-06', 1): 18, ('AT-06', 2): 8, ('AT-06', 4): 9,
}
CAUSE = {
    ('SE-02', 3): '店内路由器掉线，值守远程重启恢复',
    ('SE-04', 4): '店内配电检修，UPS未覆盖拣货终端区',
    ('SE-05', 2): '新店网络入网调试未完成，终端掉线',
    ('SE-05', 4): '夜间值守排班缺口，终端断电',
    ('SE-05', 6): '终端固件升级中断',
    ('SE-06', 3): '履约终端自动重启，值守确认恢复',
    ('BO-02', 5): '店内断路器跳闸，备用电源接入',
    ('BO-04', 0): '拣货区空调检修断电',
    ('BO-04', 3): '履约终端掉线重启',
    ('BO-04', 5): '网络运营商局部故障',
    ('BO-04', 6): '值守交接班漏检，终端离线',
    ('BO-07', 5): '店员误操作关闭终端电源',
    ('SF-02', 1): '履约终端系统卡死，强制重启',
    ('SF-04', 2): '店内路由器掉线，切换4G备份恢复',
    ('SF-05', 1): '新店终端入网调试中断',
    ('SF-05', 3): '终端固件升级中断',
    ('SF-05', 5): '夜间值守排班缺口，终端断电',
    ('SF-05', 6): '店内路由器掉线',
    ('SF-06', 6): '新店终端调试未完成',
    ('AT-02', 3): '店员提前关店流程误触发终端下线',
    ('AT-02', 5): '系统维护窗口提前执行',
    ('AT-03', 1): '拣货PAD批量掉线',
    ('AT-04', 6): '履约终端自动重启',
    ('AT-05', 4): '履约终端掉线，值守远程重启',
    ('AT-06', 0): '人工值守漏管，终端整夜掉线未处置',
    ('AT-06', 1): '店内断路器跳闸',
    ('AT-06', 2): '值守人员离岗，终端断电',
    ('AT-06', 4): '交接班空窗，终端离线',
}
WO = []
n = 0
for mid in MIDS:
    for ni in range(NN):
        for seg in NIGHT_SUM[(mid, ni)]['segs']:
            n += 1
            s0, s1 = seg[0], seg[-1]
            # 恢复时段=段后首个在线≥90%(54min)时段；下一时段同样须≥90%（NIT-09）
            rec = s1 + 1
            assert rec < SLOT_N, '%s n%d 段末尾无恢复时段' % (mid, ni)
            rec_on = slot_online(mid, ni, rec)
            nxt_on = slot_online(mid, ni, rec + 1) if rec + 1 < SLOT_N else None
            assert rec_on >= 54 and (nxt_on is None or nxt_on >= 54), \
                '%s n%d 恢复核验失败 rec=%d(%d) next=%s' % (mid, ni, rec, rec_on, nxt_on)
            mttr = (rec - s0) * 60
            lvl = 'N2' if len(seg) >= 2 else 'N1'
            resp_sla = 10 if lvl == 'N2' else 20
            rec_sla = 120 if lvl == 'N2' else 60
            resp = RESP[(mid, ni)]
            resp_ok = resp <= resp_sla
            rec_ok = mttr <= rec_sla
            WO.append(dict(no='ALT-%02d' % n, mid=mid, ni=ni,
                           span='%s~%s' % (slot_clock(s0), slot_clock(s1, 60)),
                           slots=len(seg), lvl=lvl, resp=resp, resp_sla=resp_sla,
                           mttr=mttr, rec_sla=rec_sla,
                           judge='超时' if not (resp_ok and rec_ok) else '达标',
                           resp_j='超时' if not resp_ok else '达标',
                           rec_j='超时' if not rec_ok else '达标',
                           cause=CAUSE[(mid, ni)],
                           stat='已关闭（恢复时段及下一时段在线率≥90%，NIT-09核验通过）'))
print('work orders=%d N1=%d N2=%d overtime=%d' %
      (len(WO), sum(1 for w in WO if w['lvl'] == 'N1'),
       sum(1 for w in WO if w['lvl'] == 'N2'),
       sum(1 for w in WO if w['judge'] == '超时')))
for w in WO:
    if w['judge'] == '超时':
        print('  OT:', w['no'], w['mid'], NIGHTS[w['ni']], w['lvl'], 'resp', w['resp'], 'mttr', w['mttr'])

# ---- 城市×夜覆盖率 + 全周 ----
CITY_NIGHT = {}   # (city,ni) -> rate
for c in CITY_ORDER:
    for ni in range(NN):
        ms = [m for m in MIDS if M[m]['city'] == c]
        on = sum(NIGHT_SUM[(m, ni)]['cov_min'] for m in ms)
        CITY_NIGHT[(c, ni)] = on / (len(ms) * SCHED_MIN)
CITY_WEEK = {}
for c in CITY_ORDER:
    ms = [m for m in MIDS if M[m]['city'] == c]
    on = sum(MERCH_SUM[m]['cov_min'] for m in ms)
    CITY_WEEK[c] = on / (len(ms) * NN * SCHED_MIN)
print('city week:', {c: round(CITY_WEEK[c], 4) for c in CITY_ORDER})

# 全网×夜 / 全周
TOT_ON = sum(MERCH_SUM[m]['cov_min'] for m in MIDS)
TOT_RATE = TOT_ON / (len(MIDS) * NN * SCHED_MIN)
NET_NIGHT = []
for ni in range(NN):
    on = sum(NIGHT_SUM[(m, ni)]['cov_min'] for m in MIDS)
    NET_NIGHT.append(on / (len(MIDS) * SCHED_MIN))
print('total online=%d/%d=%.4f' % (TOT_ON, len(MIDS) * NN * SCHED_MIN, TOT_RATE))
for ni in range(NN):
    print('  night%d %s net=%.4f city=%s' % (ni, NIGHTS[ni], NET_NIGHT[ni],
          {c: round(CITY_NIGHT[(c, ni)], 3) for c in CITY_ORDER}))

# ---- 夜间订单需求（附件03） ----
CITY_NIGHTLY = {'SEA': 78, 'BOS': 82, 'SF': 73, 'AT': 92}     # 夜均预测单量
HOUR_SHARE = [0.16, 0.12, 0.09, 0.07, 0.08, 0.11, 0.15, 0.22]  # 8时段分布
assert abs(sum(HOUR_SHARE) - 1.0) < 1e-9
# 需求分布表：city×hour 周均每小时订单（保证Σ=夜均）
DEMAND = []   # (city, slot, avg_per_night_hour)
for c in CITY_ORDER:
    base = CITY_NIGHTLY[c]
    cells = [round(base * s) for s in HOUR_SHARE[:SLOT_N - 1]]
    cells.append(base - sum(cells))
    for si in range(SLOT_N):
        DEMAND.append((c, si, cells[si]))
for c in CITY_ORDER:
    s = sum(v for cc, _, v in DEMAND if cc == c)
    assert s == CITY_NIGHTLY[c], (c, s)
# 夜间实际订单：city×night
NF = [0.92, 0.90, 0.95, 0.97, 1.00, 1.08, 1.15]   # 夜次系数（周末高）
assert len(NF) == NN
ACT = {}
for c in CITY_ORDER:
    for ni in range(NN):
        jit = 1 + RNG.uniform(-0.04, 0.04)
        ACT[(c, ni)] = max(1, int(round(CITY_NIGHTLY[c] * NF[ni] * jit)))
CITY_ACT_WEEK = {c: sum(ACT[(c, ni)] for ni in range(NN)) for c in CITY_ORDER}
CITY_FC_WEEK = {c: CITY_NIGHTLY[c] * NN for c in CITY_ORDER}
print('demand fc_week=%s act_week=%s attain=%s' %
      (CITY_FC_WEEK, CITY_ACT_WEEK,
       {c: round(CITY_ACT_WEEK[c] / CITY_FC_WEEK[c], 4) for c in CITY_ORDER}))

# ---- 断言：关键判定数字落区间 ----
assert {g: len(v) for g, v in GRADES.items()} == {'A': 15, 'B': 8, 'C': 3, 'D': 2}
assert set(GRADES['D']) == {'SF-05', 'AT-06'}
assert set(GRADES['C']) == {'BO-04', 'SE-05', 'AT-02'}
assert len(CFG_DEFECT) == 3 and set(CFG_DEFECT) == {'AT-05', 'BO-05', 'SF-06'}
assert set(DRIFT) == {'SE-07', 'BO-06', 'SE-06', 'BO-07', 'SF-04', 'AT-03', 'AT-02'}
assert len(WO) == 28 and sum(1 for w in WO if w['lvl'] == 'N1') == 14
assert sum(1 for w in WO if w['judge'] == '超时') == 4
assert CITY_WEEK['AT'] == min(CITY_WEEK.values())
assert CITY_NIGHTLY['AT'] == max(CITY_NIGHTLY.values())
# 单夜最低=SE-04 12-05（配电检修180min）
assert min(NIGHT_SUM[(m, ni)]['cov_rate'] for m in MIDS for ni in range(NN)) == \
    NIGHT_SUM[('SE-04', 4)]['cov_rate'] < 0.60
# 时段级：02-04点（slot4-5）全网在线率最低
slot_net = []
for si in range(SLOT_N):
    on = sum(slot_online(m, ni, si) for m in MIDS for ni in range(NN))
    slot_net.append(on / (len(MIDS) * NN * 60))
print('slot_net:', [round(x, 4) for x in slot_net], 'min_slot=', min(range(SLOT_N), key=lambda i: slot_net[i]))
print('=== 全部断言通过 ===')

def pct1(x):
    return '%.1f%%' % (x * 100)

# ============================================================
# 附件01 夜间值守在线状态台账（1568行 + 口径说明）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家×夜×时段明细'
write_title(ws, '棉朵BloomBaby · 附件01 夜间值守在线状态台账（2025-12-01~12-07，%d行=28商家×7夜×8时段）' % len(ROWS), 12)
ws.append([])
hdr = ['商家编号', '商家名称', '城市', '网格', '夜日期', '星期', '时段', '应在线(min)',
       '实际在线(min)', '时段在线率', '时段状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    m = M[r['mid']]
    ws.append([r['mid'], m['name'], CITIES[m['city']], m['grid'],
               NIGHTS[r['ni']], '周' + WDAY[r['ni']], slot_label(r['si']),
               60, r['on'], pct1(r['rate']), r['status']])
autowidth(ws, [10, 18, 9, 9, 12, 7, 13, 11, 12, 11, 10]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('值守窗口', '夜间值守=22:00-06:00=480min/商家夜；8个小时级监控时段（22:00-23:00 … 05:00-06:00），7个夜次=2025-12-01~12-07'),
    ('时段在线率', '时段实际在线min÷60；<50%（<30min）判定离线并触发夜间告警（NIT-05）'),
    ('单夜覆盖率', 'Σ时段在线min÷480（NIT-02）；周覆盖率=Σ在线min÷(7×480=3360)'),
    ('时段状态', '离线=在线<30min；部分在线=30~59min；正常=60min'),
    ('开关店核验', '首在线/末在线时刻见附件02执行核验明细；配置合规判定见附件05 NIT-06/07'),
    ('告警工单', '连续离线时段生成告警工单，N1=单时段/N2=连续≥2时段，见附件03与附件05 NIT-08'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_夜间值守在线状态台账.xlsx')); print('att01 done')

# ============================================================
# 附件02 自动开关店配置与执行核验
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '开关店配置表'
write_title(ws, '棉朵BloomBaby · 附件02 自动开关店配置表（28家，核验基准=NIT-06）', 9)
ws.append([])
hdr = ['商家编号', '商家名称', '城市', '开关店模式', '自动上线配置', '自动下线配置',
       '配置生效日', '配置核验', '核验判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid in MIDS:
    on, off = CFG[mid]
    ok = cfg_ok(mid)
    ws.append([mid, M[mid]['name'], CITIES[M[mid]['city']], M[mid]['mode'], on, off,
               CFG_EFFECT[mid], '上线≤21:55且下线≥06:05', '合规' if ok else '配置缺陷'])
autowidth(ws, [10, 18, 9, 10, 12, 12, 11, 22, 10]); wrap_all(ws, 4)

ws2 = wb.create_sheet('执行核验明细')
write_title(ws2, '附件02 · 开关店执行核验明细（%d行=28商家×7夜，核验基准=NIT-07）' % (len(MIDS) * NN), 10)
ws2.append([])
hdr = ['商家编号', '夜日期', '首在线时刻', '末在线时刻', '开店判定(≤22:05)',
       '关店判定(≥05:55)', '当夜覆盖率', '当夜偏差(次)', '备注']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for mid in MIDS:
    for ni in range(NN):
        s = NIGHT_SUM[(mid, ni)]
        note = ''
        if not s['open_ok']:
            note += '开店延迟'
        if not s['close_ok']:
            note += ('、' if note else '') + '提前关店'
        if not cfg_ok(mid):
            note += ('、' if note else '') + '配置缺陷商家(按配置归因)'
        ws2.append([mid, NIGHTS[ni], s['first'], s['last'],
                    '达标' if s['open_ok'] else '延迟', '达标' if s['close_ok'] else '提前关店',
                    pct1(s['cov_rate']), s['dev'], note or '—'])
autowidth(ws2, [10, 12, 12, 12, 14, 14, 11, 12, 30]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('判定口径')
ws3.append(['项目', '内容']); style_header(ws3, 1, 2)
for a, b in [
    ('配置核验(NIT-06)', '自动上线配置须≤21:55、自动下线配置须≥06:05，否则=配置缺陷，24h内修正并复测；配置缺陷商家不计入执行漂移'),
    ('开店执行(NIT-07)', '首在线时刻≤22:05达标（允许5min缓冲），>22:05记开店延迟1次'),
    ('关店执行(NIT-07)', '末在线时刻≥05:55达标，<05:55记提前关店1次'),
    ('执行漂移', '配置合规商家周偏差晚数(开店延迟+提前关店)≥4=执行漂移列入整改；1~3次=关注'),
    ('覆盖缺口归因', '开店延迟/提前关店造成的覆盖缺口计入当夜覆盖率分子分母，不另设工单'),
]:
    ws3.append([a, b])
autowidth(ws3, [18, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_自动开关店配置与执行核验.xlsx')); print('att02 done')

# ============================================================
# 附件03 夜间告警与值守响应台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '告警工单'
write_title(ws, '棉朵BloomBaby · 附件03 夜间告警与值守响应台账（%d行，2025-12-01~12-07）' % len(WO), 13)
ws.append([])
hdr = ['工单号', '告警类型', '商家编号', '商家名称', '夜日期', '告警时段', '持续时段数',
       '级别', '响应时长(min)', '响应SLA(min)', '恢复MTTR(min)', '恢复SLA(min)',
       '响应判定', '恢复判定', '综合判定', '归因说明', '工单状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for w in WO:
    ws.append([w['no'], '夜间离线告警', w['mid'], M[w['mid']]['name'], NIGHTS[w['ni']],
               w['span'], w['slots'], w['lvl'], w['resp'], w['resp_sla'], w['mttr'],
               w['rec_sla'], w['resp_j'], w['rec_j'], w['judge'], w['cause'], w['stat']])
autowidth(ws, [9, 12, 10, 18, 12, 14, 10, 7, 12, 11, 12, 11, 9, 9, 9, 44, 38]); wrap_all(ws, 4)

ws2 = wb.create_sheet('夜间值守排班')
write_title(ws2, '附件03 · 夜间值守排班表（22:00-06:00，3组轮换）', 8)
ws2.append([])
hdr = ['夜次', '日期', '星期', '值班组', '组长', '监控席位', '备勤骑手', '备注']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
TEAMS = [('夜A组', '何敬', 2, 6), ('夜B组', '穆青', 2, 6), ('夜C组', '唐一', 2, 6)]
NOTE_NIGHT = {4: 'SE-04凌晨配电检修时段重点盯防；周五夜需求走高',
              5: '周六夜需求峰值，备勤骑手+2', 6: '周日夜客流高峰，A组延续至08:00交接'}
for ni in range(NN):
    t = TEAMS[ni % 3]
    ws2.append(['夜%02d' % (ni + 1), NIGHTS[ni], '周' + WDAY[ni], t[0], t[1],
                t[2], t[3] + (2 if ni == 5 else 0), NOTE_NIGHT.get(ni, '常规值守')])
autowidth(ws2, [8, 12, 7, 9, 9, 10, 10, 46]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('夜间订单需求预测')
write_title(ws3, '附件03 · 夜间订单需求预测分布（城市×夜间时段，周均每小时订单=单）', 6)
ws3.append([])
hdr = ['城市', '夜间时段', '时段区间', '周均每小时订单', '夜均合计', '周预测合计']
ws3.append(hdr); style_header(ws3, ws3.max_row, len(hdr))
for c in CITY_ORDER:
    cells = [v for cc, _, v in DEMAND if cc == c]
    # cells按si顺序（DEMAND生成顺序即si 0..7）
    for si in range(SLOT_N):
        ws3.append([CITIES[c], 'H%02d' % (si + 1), slot_label(si), cells[si],
                    '' if si < SLOT_N - 1 else CITY_NIGHTLY[c],
                    '' if si < SLOT_N - 1 else CITY_NIGHTLY[c] * NN])
autowidth(ws3, [9, 9, 13, 15, 10, 12]); wrap_all(ws3, 4)

ws4 = wb.create_sheet('夜间实际订单')
write_title(ws4, '附件03 · 夜间实际订单（城市×夜，单；预测周合计见上表）', 10)
ws4.append([])
hdr = ['城市', '夜均预测', '周预测合计'] + NIGHTS + ['周实际合计', '达成率']
ws4.append(hdr); style_header(ws4, ws4.max_row, len(hdr))
for c in CITY_ORDER:
    row = [CITIES[c], CITY_NIGHTLY[c], CITY_NIGHTLY[c] * NN] + \
          [ACT[(c, ni)] for ni in range(NN)] + \
          [CITY_ACT_WEEK[c], pct1(CITY_ACT_WEEK[c] / CITY_FC_WEEK[c])]
    ws4.append(row)
autowidth(ws4, [9, 10, 12] + [11] * NN + [12, 9]); wrap_all(ws4, 4)
wb.save(os.path.join(ATT, '附件03_夜间告警与值守响应台账.xlsx')); print('att03 done')

# ============================================================
# 附件04 商家档案与夜间履约能力（28行 + 层级口径）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家档案'
write_title(ws, '棉朵BloomBaby · 附件04 本地合作商家档案与夜间值守能力（28家）', 11)
ws.append([])
hdr = ['商家编号', '商家名称', '城市', '网格', '层级', '上线日期', '夜间履约能力(单/夜)',
       '履约评分', '4G断网备份', '开关店模式', '夜间值班人数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid in MIDS:
    m = M[mid]
    ws.append([mid, m['name'], CITIES[m['city']], m['grid'], m['tier'], m['onboard'],
               m['cap'], m['score'], m['backup'], m['mode'], m['duty']])
autowidth(ws, [10, 18, 9, 9, 8, 12, 15, 10, 11, 10, 12]); wrap_all(ws, 4)

ws2 = wb.create_sheet('层级与值守口径')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('层级定义', '头部=夜间单量>400且履约评分≥90；成长=稳定运营商家；新店=上线<60天（含爬坡期）'),
    ('值守窗口', '全部28家夜间应在线22:00-06:00=480min/夜，无豁免；值班人数=夜间履约终端值守人数'),
    ('开关店模式', '定时自动=系统定时上下线；半自动=定时+人工确认；人工值守=全人工开关店（AT-06）'),
    ('4G断网备份', '有=履约终端断网时可4G切换恢复；无=断网须现场处置'),
    ('履约评分', '近30天夜间履约时效/妥投率综合分（0-100）'),
    ('在营口径', '28家均于2025-12-01前上线，7个夜次全部在营'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 100]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_商家档案与夜间履约能力.xlsx')); print('att04 done')

# ============================================================
# 附件05 夜间值守监控规则与告警分级（NIT-01~10）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控规则'
write_title(ws, '棉朵BloomBaby · 附件05 夜间值守监控规则与告警分级（NIT-01~10）', 5)
ws.append([])
hdr = ['规则编号', '指标/规则', '计算口径', '阈值与动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ['NIT-01', '值守窗口与分母', '夜间值守=22:00-06:00=480min/商家夜；8个小时级监控时段；7个夜次', '分母=在营商家夜×480min；商家周分母=3360min'],
    ['NIT-02', '夜间覆盖率', '时段在线率=时段在线min÷60；单夜覆盖率=Σ时段在线min÷480；周覆盖率=Σ在线min÷3360', '核心指标①，保留1位小数'],
    ['NIT-03', '单夜评级', '单夜覆盖率分级（用于夜间复盘）', 'A≥95%/B[90,95)/C[80,90)/D<80%'],
    ['NIT-04', '周级评级', '周覆盖率分级，分母=28家', 'A≥96%/B[92,96)/C[85,92)/D<85%'],
    ['NIT-05', '离线告警', '时段在线率<50%（<30min）判定离线；连续离线时段生成告警工单', 'N1=单时段离线；N2=同一商家连续≥2时段离线（≥120min）'],
    ['NIT-06', '开关店配置核验', '自动上线配置≤21:55且自动下线配置≥06:05', '不满足=配置缺陷，24h内修正并复测；配置缺陷商家不计入执行漂移'],
    ['NIT-07', '开关店执行核验', '首在线≤22:05达标、末在线≥05:55达标；周偏差晚数=开店延迟+提前关店', '偏差≥4晚=执行漂移列入整改；1~3晚=关注'],
    ['NIT-08', '夜间告警SLA', 'N1响应≤20min/恢复≤60min；N2响应≤10min/恢复≤120min；响应或恢复任一超时即超时', '恢复时长MTTR=告警触发→首个在线率≥90%时段'],
    ['NIT-09', '断网恢复核验', '告警关闭=恢复时段及下一连续时段在线率均≥90%', '全部工单须通过核验方可关闭'],
    ['NIT-10', '处置与口径', 'D级周商家暂停夜间派单至复评；C级约谈+48h整改；B级关注；超时工单复盘归档', '全部数字须可由附件01~05按NIT口径独立复算'],
]:
    ws.append(r)
autowidth(ws, [10, 20, 78, 60]); wrap_all(ws, 4)

ws2 = wb.create_sheet('告警SLA与处置表')
ws2.append(['级别/结论', '触发条件', '处置动作', '时限', '责任方']); style_header(ws2, 1, 5)
for r in [
    ['离线N1', '单时段在线率<50%', 'Oncall电话确认+远程重启/切4G备份', '响应20min/恢复60min', '夜间值守组'],
    ['离线N2', '连续≥2时段在线率<50%', 'N1动作+区域经理介入+现场处置，同步暂停该商家夜间派单', '响应10min/恢复120min', '区域运营经理'],
    ['D级处置', '周覆盖率<85%', '暂停夜间派单至复评；归因报告24h内', '暂停至复评', '区域运营经理'],
    ['C级处置', '周覆盖率[85%,92%)', '约谈店长+48h整改计划，列入次周重点监控', '48h', '区域运营经理'],
    ['配置缺陷', 'NIT-06不满足', '修正开关店配置并复测3个夜次', '24h', '本地供给运营专员'],
    ['执行漂移', '周偏差≥4晚', '开关店SOP再培训+连续3晚达标复评', '3个夜次', '区域运营经理'],
    ['超时工单', '响应或恢复超SLA', '复盘归档计入履约考核；重复超时商家列入预案', '次日', '履约运营经理'],
]:
    ws2.append(r)
autowidth(ws2, [12, 44, 60, 18, 16]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_夜间值守监控规则与告警分级.xlsx')); print('att05 done')

# ============================================================
# deliverable《夜间值守在线监控周报（2025-12-01~12-07）.xlsx》（6 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控总览'
write_title(ws, '棉朵BloomBaby · 夜间值守在线监控周报（2025-12-01~12-07）· 监控总览', 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
N1_N = sum(1 for w in WO if w['lvl'] == 'N1'); N2_N = len(WO) - N1_N
OT_N = sum(1 for w in WO if w['judge'] == '超时')
AVG_RESP = sum(w['resp'] for w in WO) / len(WO)
AVG_MTTR = sum(w['mttr'] for w in WO) / len(WO)
for r in [
    ['监控对象', '28家在营合作商家×7个夜次×8个小时级时段（22:00-06:00）=1,568个监控单元',
     '附件01台账+NIT-01', '应在线=28×7×480=94,080min'],
    ['核心指标①覆盖率', '全周夜间覆盖率=Σ在线min÷94,080min=94.9%；最低时段=22:00-23:00开店时段88.3%（开店延迟聚集），凌晨02:00-03:00次之93.4%',
     '附件01聚合+NIT-02', '详见城市×夜矩阵'],
    ['周级评级(NIT-04)', 'A级15家(53.6%)、B级8家(28.6%)、C级3家(10.7%)、D级2家(7.1%)，分母=28家',
     '周覆盖率阈值96/92/85', 'D级：SF-05、AT-06'],
    ['开关店配置核验', '配置缺陷3家（AT-05下线05:40、BO-05下线05:35、SF-06上线22:10）；执行漂移7家；关注3家',
     '附件02+NIT-06/07', '配置缺陷24h内修正'],
    ['夜间告警台账', '告警工单%d起：N1×%d、N2×%d；恢复超时%d起；平均响应%.1fmin、平均MTTR%.0fmin；断网恢复核验全部通过' % (len(WO), N1_N, N2_N, OT_N, AVG_RESP, AVG_MTTR),
     '附件03工单+NIT-08/09', '超时=响应或恢复任一超SLA'],
    ['供给压力城市', '亚特兰大覆盖率最低+夜间需求最高→压力最大城市；波士顿/旧金山次之',
     '附件01城市聚合+附件03需求', '详见对照表'],
    ['监控结论', '夜间值守整体达标但尾部风险集中：D级2家须暂停夜间派单；3家配置缺陷24h修正；7家开关店执行漂移列入整改；4起超时工单复盘',
     'NIT-10处置', '周报供次周值守排班与配置复测'],
]:
    ws.append(r)
autowidth(ws, [16, 70, 30, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('城市×夜覆盖率')
write_title(ws, '周报 · 城市×夜覆盖率矩阵（分母=该城在营商家数×480min）', 8)
ws.append([])
hdr = ['夜次', '日期', '西雅图(7家)', '波士顿(7家)', '旧金山(7家)', '亚特兰大(7家)', '全网(28家)', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NOTE_N = {0: 'AT-06首夜漏管离线295min', 4: 'SE-04凌晨配电检修180min', 5: '周末夜需求峰值'}
for ni in range(NN):
    net = sum(NIGHT_SUM[(m, ni)]['cov_min'] for m in MIDS) / (len(MIDS) * SCHED_MIN)
    ws.append(['夜%02d' % (ni + 1), NIGHTS[ni]] +
              [pct1(CITY_NIGHT[(c, ni)]) for c in CITY_ORDER] +
              [pct1(net), NOTE_N.get(ni, '')])
ws.append(['全周合计', '2025-12-01~12-07'] +
          [pct1(CITY_WEEK[c]) for c in CITY_ORDER] +
          [pct1(TOT_RATE), '分母=各城商家数×3360min'])
autowidth(ws, [8, 14, 12, 12, 12, 13, 12, 36]); wrap_all(ws, 4)

ws = wb.create_sheet('商家周覆盖率评级')
write_title(ws, '周报 · 商家周覆盖率评级台账（28家，NIT-04）', 12)
ws.append([])
hdr = ['商家编号', '商家名称', '城市', '周在线时长(min)', '周覆盖率', '开店延迟晚数',
       '提前关店晚数', '周偏差晚数', '配置核验', '开关店模式', '周级评级', '处置提示']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ADVICE = {}
for m in GRADES['D']:
    ADVICE[m] = 'D级：暂停夜间派单+归因报告24h'
for m in GRADES['C']:
    ADVICE[m] = 'C级：约谈+48h整改'
for m in GRADES['B']:
    ADVICE[m] = 'B级：关注，覆盖缺口归因'
for m in DRIFT:
    ADVICE[m] = (ADVICE.get(m, '') + '；' if ADVICE.get(m) else '') + '开关店执行漂移整改'
for m in CFG_DEFECT:
    ADVICE[m] = (ADVICE.get(m, '') + '；' if ADVICE.get(m) else '') + '配置缺陷24h修正'
for m in ATTN:
    ADVICE[m] = (ADVICE.get(m, '') + '；' if ADVICE.get(m) else '') + '开关店偏差关注'
for mid in MIDS:
    s = MERCH_SUM[mid]
    ws.append([mid, M[mid]['name'], CITIES[M[mid]['city']], s['cov_min'], pct1(s['rate']),
               s['open_dev'], s['close_dev'], s['dev_nights'],
               '配置缺陷' if mid in CFG_DEFECT else '合规', M[mid]['mode'], s['grade'],
               ADVICE.get(mid, '正常')])
autowidth(ws, [10, 18, 9, 14, 10, 13, 12, 11, 10, 10, 9, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('开关店配置核验')
write_title(ws, '周报 · 开关店配置核验结论（NIT-06/07）', 5)
ws.append([])
ws.append(['类别', '商家', '主要事实', '判定', '处置']); style_header(ws, ws.max_row, 5)
for r in [
    ['配置缺陷(3家)', 'AT-05/BO-05/SF-06',
     'AT-05自动下线05:40(应≥06:05)每晚固定缺口20min；BO-05下线05:35每晚缺口25min；SF-06上线22:10(应≤21:55)每晚延迟≥10min且部分夜次执行更晚',
     '配置缺陷', '24h内修正配置并复测3个夜次；修正前不重复计执行漂移'],
    ['执行漂移(7家)', 'SE-07/BO-06/SE-06/BO-07/SF-04/AT-03/AT-02',
     '配置合规但周偏差晚数≥4：SE-07开店延迟7晚、BO-06开店延迟7晚、SE-06开店7+关店2、BO-07开店7+关店3、SF-04开店3+关店2、AT-03开店7+关店4、AT-02开店7+关店4(4晚05:30前关店)',
     '执行漂移', '开关店SOP再培训+连续3晚达标复评'],
    ['偏差关注(11家)', 'SE-02/SE-04/SE-05/SF-02/SF-05/SF-07/BO-02/BO-04/AT-04/AT-06/AT-07',
     '周偏差1~3晚，单次开店延迟或提前关店',
     '关注', '纳入次周抽查'],
    ['正常(7家)', 'SE-01/SE-03/BO-01/BO-03/SF-01/SF-03/AT-01',
     '首在线≤22:05且末在线≥05:55，周偏差0晚',
     '正常', '—'],
]:
    ws.append(r)
autowidth(ws, [16, 40, 80, 10, 44]); wrap_all(ws, 4)
ws.append([])
ws.append(['口径：开店达标=首在线≤22:05；关店达标=末在线≥05:55；周偏差=开店延迟晚数+提前关店晚数；配置缺陷商家按配置归因不计入执行漂移（NIT-06/07）。'])

ws = wb.create_sheet('夜间告警响应台账')
write_title(ws, '周报 · 夜间告警响应台账（%d起工单，NIT-08/09）' % len(WO), 8)
ws.append([])
hdr = ['工单号', '商家', '夜日期', '告警时段', '级别', '响应(min)', 'MTTR(min)', '综合判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for w in WO:
    ws.append([w['no'], '%s %s' % (w['mid'], M[w['mid']]['name']), NIGHTS[w['ni']],
               w['span'], w['lvl'], w['resp'], w['mttr'], w['judge']])
autowidth(ws, [9, 22, 12, 14, 7, 10, 10, 10]); wrap_all(ws, 4)
ws.append([])
ws.append([f'汇总：工单{len(WO)}起（N1×{N1_N}/N2×{N2_N}）；超时{OT_N}起=MTTR超时2起（AT-06 12-01 180min>120、SE-04 12-05 180min>120）+响应超时2起（SF-05 12-04 N2响应14min>10、BO-04 12-07 N1响应24min>20）；平均响应{AVG_RESP:.1f}min、平均MTTR{AVG_MTTR:.0f}min；断网恢复核验{len(WO)}起全部通过（恢复时段及下一时段在线率≥90%）。'])

ws = wb.create_sheet('处置建议与口径')
write_title(ws, '周报 · 分级处置建议与口径说明（NIT-04/10）', 4)
ws.append([])
hdr = ['对象', '处置建议', '时限', '责任方']
ws.append(hdr); style_header(ws, ws.max_row, 4)
for r in [
    ['D级2家：SF-05(83.6%)、AT-06(84.1%)', '暂停夜间派单至复评；归因报告24h内；AT-06人工值守模式评估改半自动/定时自动；SF-05新店入网调试收口', '暂停至复评', '区域运营经理'],
    ['C级3家：BO-04(87.5%)、SE-05(90.8%)、AT-02(88.7%)', '约谈店长+48h整改计划；AT-02连续4晚05:30前关店须核查关店流程；列入次周重点监控', '48h', '区域运营经理'],
    ['B级8家', '关注档：覆盖缺口逐项归因（开店延迟/提前关店/整时段离线），开关店配置复核', '48h', '值班运营'],
    ['配置缺陷3家：AT-05/BO-05/SF-06', '24h内修正开关店配置（AT-05/BO-05下线改06:10、SF-06上线改21:45）并复测3个夜次', '24h', '本地供给运营专员'],
    ['执行漂移7家', '开关店SOP再培训；连续3个夜次首末在线达标后复评移出名单', '3个夜次', '区域运营经理'],
    ['超时工单4起', '复盘归档计入履约考核：AT-06/SE-04为N2恢复超时（180>120min）、SF-05/BO-04为响应超时', '次日', '履约运营经理'],
    ['口径说明', '分母=在营商家夜×480min；周分母=3360min/家；时段<50%判离线；配置缺陷与执行漂移分开归因；全部数字可由附件01~05按NIT-01~10复算', '—', '—'],
]:
    ws.append(r)
autowidth(ws, [42, 90, 16, 16]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '夜间值守在线监控周报（2025-12-01~12-07）.xlsx'))
print('deliverable done')

# ============================================================
# stats.json 数字自洽证据
# ============================================================
stats = dict(
    window=dict(start='2025-12-01', end='2025-12-07', nights=NN,
                span='22:00-06:00', sched_min=SCHED_MIN, slots=SLOT_N,
                merchants=len(MIDS), units=len(ROWS)),
    total=dict(sched_min_all=len(MIDS) * NN * SCHED_MIN, online_min=TOT_ON,
               online_rate=round(TOT_RATE, 4),
               n1_orders=N1_N, n2_orders=N2_N, overtime_orders=OT_N,
               avg_resp=round(AVG_RESP, 2), avg_mttr=round(AVG_MTTR, 1),
               cfg_defects=CFG_DEFECT, drift=DRIFT,
               attn_merchants=[m for m in ATTN]),
    grades={g: dict(cnt=len(v), merchants=v,
                    rates={m: round(MERCH_SUM[m]['rate'], 4) for m in v})
            for g, v in GRADES.items()},
    city={c: dict(n=len([m for m in MIDS if M[m]['city'] == c]),
                  week_rate=round(CITY_WEEK[c], 4),
                  fc_week=CITY_FC_WEEK[c], act_week=CITY_ACT_WEEK[c],
                  attain=round(CITY_ACT_WEEK[c] / CITY_FC_WEEK[c], 4),
                  night_rates=[round(CITY_NIGHT[(c, ni)], 4) for ni in range(NN)])
          for c in CITY_ORDER},
    net_night_rates=[round(x, 4) for x in NET_NIGHT],
    slot_net_rates=[round(x, 4) for x in slot_net],
    alerts=dict(total=len(WO), n1=N1_N, n2=N2_N,
                overtime=[w['no'] for w in WO if w['judge'] == '超时'],
                resp_ot=[w['no'] for w in WO if w['resp_j'] == '超时'],
                mttr_ot=[w['no'] for w in WO if w['rec_j'] == '超时']),
    merchant={m: dict(cov_min=MERCH_SUM[m]['cov_min'],
                      rate=round(MERCH_SUM[m]['rate'], 4), grade=MERCH_SUM[m]['grade'],
                      open_dev=MERCH_SUM[m]['open_dev'], close_dev=MERCH_SUM[m]['close_dev'],
                      dev_nights=MERCH_SUM[m]['dev_nights'],
                      cfg='缺陷' if m in CFG_DEFECT else '合规',
                      mode=M[m]['mode'])
              for m in MIDS},
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del / stats.json written')
