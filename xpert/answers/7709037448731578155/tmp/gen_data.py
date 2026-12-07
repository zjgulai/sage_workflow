#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037448731578155 本地供给运营工作流/监控商家在线状态（P1 meta_hit=true）
# 场景：棉朵母婴平台BloomBaby「同城速配」双11大促日（2025-11-11）在线监控日报。
#   5城36家在营商家，履约时段07:00-23:00=960min，30min为最小监控时段（32时段）。
#   三指标台账：时段在线率 + 离线告警（次数/时长/MTTR） + 接单率。
#   与参考包（双11首周周级A/B/C/D周报）差异化：单日日内30min粒度、断网恢复核验、
#   平台事件E3剔除口径、在线率×接单率双指标日级评级。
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
RNG = random.Random(20251111)

# ============================================================
# 常量：城市 / 商家 / 时段 / 事件
# ============================================================
CITIES = {'LAX': '洛杉矶', 'NYC': '纽约', 'HOU': '休斯顿', 'PHX': '凤凰城', 'DAL': '达拉斯'}
CITY_ORDER = ['LAX', 'NYC', 'HOU', 'PHX', 'DAL']

# (编号, 名称, 城市, 网格, 层级, 上线日期, 日履约能力, 履约评分, 4G备份, 大促值班人数)
MERCHANTS = [
    ('LA-01', '圣盖博旗舰店',   'LAX', 'LA-G1', '头部', '2025-03-18', 900, 96, '有', 6),
    ('LA-02', '帕萨迪纳母婴仓', 'LAX', 'LA-G2', '成长', '2025-04-22', 620, 89, '有', 4),
    ('LA-03', '罗兰岗社区店',   'LAX', 'LA-G3', '成长', '2025-05-09', 560, 88, '有', 4),
    ('LA-04', '尔湾阳光店',     'LAX', 'LA-G4', '头部', '2025-03-02', 880, 95, '有', 6),
    ('LA-05', '长滩海港店',     'LAX', 'LA-G5', '成长', '2025-06-11', 540, 86, '无', 3),
    ('LA-06', '西好莱坞优选店', 'LAX', 'LA-G6', '成长', '2025-07-08', 520, 85, '无', 3),
    ('LA-07', '安大略机场仓',   'LAX', 'LA-G7', '新店', '2025-10-09', 350, 82, '有', 2),
    ('LA-08', '帕姆代尔新区店', 'LAX', 'LA-G8', '新店', '2025-10-26', 330, 81, '无', 2),
    ('NY-01', '曼哈顿中城旗舰店','NYC', 'NY-G1', '头部', '2025-02-15', 950, 97, '有', 6),
    ('NY-02', '布鲁克林母婴仓', 'NYC', 'NY-G2', '头部', '2025-03-20', 900, 94, '有', 6),
    ('NY-03', '法拉盛优选店',   'NYC', 'NY-G3', '成长', '2025-05-14', 580, 88, '有', 4),
    ('NY-04', '泽西滨河店',     'NYC', 'NY-G4', '成长', '2025-06-03', 560, 87, '无', 4),
    ('NY-05', '史坦顿岛社区店', 'NYC', 'NY-G5', '成长', '2025-08-19', 500, 84, '无', 3),
    ('NY-06', '长岛花园城店',   'NYC', 'NY-G6', '成长', '2025-07-22', 540, 86, '有', 4),
    ('NY-07', '布朗克斯北郊店', 'NYC', 'NY-G7', '成长', '2025-09-08', 510, 83, '无', 3),
    ('NY-08', '扬克斯新店',     'NYC', 'NY-G8', '新店', '2025-10-30', 330, 81, '有', 2),
    ('HO-01', '市中心旗舰仓',   'HOU', 'HO-G1', '头部', '2025-03-10', 920, 95, '有', 6),
    ('HO-02', '纪念城母婴店',   'HOU', 'HO-G2', '成长', '2025-04-15', 590, 88, '有', 4),
    ('HO-03', '糖城优选店',     'HOU', 'HO-G3', '成长', '2025-05-27', 560, 86, '有', 4),
    ('HO-04', '凯蒂新区店',     'HOU', 'HO-G4', '新店', '2025-10-14', 340, 82, '无', 2),
    ('HO-05', '伍德兰兹社区店', 'HOU', 'HO-G5', '成长', '2025-07-16', 520, 85, '无', 3),
    ('HO-06', '皮尔兰配送点',   'HOU', 'HO-G6', '成长', '2025-08-25', 500, 84, '有', 3),
    ('HO-07', '贝城母婴店',     'HOU', 'HO-G7', '成长', '2025-09-19', 480, 83, '无', 3),
    ('PH-01', '斯科茨代尔旗舰店','PHX', 'PH-G1', '头部', '2025-02-28', 910, 96, '有', 6),
    ('PH-02', '梅萨母婴仓',     'PHX', 'PH-G2', '成长', '2025-04-09', 570, 87, '有', 4),
    ('PH-03', '钱德勒社区店',   'PHX', 'PH-G3', '成长', '2025-05-21', 550, 86, '无', 3),
    ('PH-04', '格伦代尔优选店', 'PHX', 'PH-G4', '成长', '2025-06-30', 540, 85, '有', 4),
    ('PH-05', '坦佩大学店',     'PHX', 'PH-G5', '成长', '2025-07-11', 530, 85, '无', 3),
    ('PH-06', '皮奥利亚配送点', 'PHX', 'PH-G6', '新店', '2025-10-20', 340, 82, '有', 2),
    ('PH-07', '吉尔伯特新店',   'PHX', 'PH-G7', '新店', '2025-11-02', 320, 80, '无', 2),
    ('DA-01', '上城旗舰仓',     'DAL', 'DA-G1', '头部', '2025-03-05', 900, 95, '有', 6),
    ('DA-02', '普莱诺母婴店',   'DAL', 'DA-G2', '成长', '2025-04-28', 580, 87, '有', 4),
    ('DA-03', '弗里斯科优选店', 'DAL', 'DA-G3', '成长', '2025-06-06', 550, 85, '无', 3),
    ('DA-04', '理查森社区店',   'DAL', 'DA-G4', '成长', '2025-08-14', 510, 84, '无', 3),
    ('DA-05', '阿灵顿配送点',   'DAL', 'DA-G5', '成长', '2025-09-26', 490, 83, '有', 3),
    ('DA-06', '加兰新店',       'DAL', 'DA-G6', '新店', '2025-10-23', 320, 81, '无', 2),
]
M = {m[0]: dict(name=m[1], city=m[2], grid=m[3], tier=m[4], onboard=m[5],
                cap=m[6], score=m[7], backup=m[8], duty=m[9]) for m in MERCHANTS}
MIDS = [m[0] for m in MERCHANTS]
assert len(MIDS) == 36

# 32个30min监控时段：idx 0=07:00-07:30 … idx 31=22:30-23:00
def slot_label(i):
    t0 = 7 * 60 + i * 30
    t1 = t0 + 30
    return '%02d:%02d-%02d:%02d' % (t0 // 60, t0 % 60, t1 // 60, t1 % 60)
SLOT_N = 32
SCHED_MIN = SLOT_N * 30            # 960min/商家日

# 时段需求系数（双11大促日需求曲线：午高峰11-14时 + 晚高峰17-21时）
HF = [0.50] * 4 + [0.80] * 4 + [1.35] * 6 + [1.00] * 4 + [1.15] * 2 + [1.50] * 8 + [0.70] * 4
assert len(HF) == SLOT_N

# ---- 已登记事件（附件02事件表） ----
# E1 区域光缆故障：NY-03/04/05 时段5-6(09:30-10:29)离线 → 商家侧事件，计入在线率与评级
# E2 门店断电：PH-02 时段14-16(14:00-15:29)离线 → 商家侧事件，计入
# E3 平台派单网关抖动：时段24-25(19:00-19:59)全员接单率×0.90 → 平台计量事件，接单率考核剔除
EVENTS = [
    ('E1', '09:24-10:31', '区域光缆故障', '纽约 NY-G3/G4/G5 网格',
     '市政施工挖断主干光缆，NY-03/04/05 三家店铺履约终端全部断网；10:31 抢修恢复。商家侧事件：按MON-07计入在线率与评级，不剔除。'),
    ('E2', '13:58-15:31', '门店断电', '凤凰城 PH-02 梅萨母婴仓',
     '店铺市电跳闸且UPS切换失败，履约终端+拣货PAD离线90min；15:28 发电机接入恢复。商家侧事件：计入在线率与评级。'),
    ('E3', '19:00-19:59', '平台派单网关抖动', '全平台36家',
     '派单网关发布导致接单确认链路超时率升高，全员时段接单率约降至0.88；平台计量事件：按MON-07自接单率考核分母剔除、单列量化，不影响在线率。'),
]
E3_SLOTS = {24, 25}

# ---- 时段在线覆盖（默认30min全在线；下表为离线/部分在线） ----
OFFLINE = {
    'NY-03': {5: 0, 6: 0},          # E1 光缆 60min
    'NY-04': {5: 0, 6: 0},          # E1
    'NY-05': {5: 0, 6: 0},          # E1
    'PH-02': {14: 0, 15: 0, 16: 0}, # E2 断电 90min
    'LA-06': {28: 0, 29: 0},        # 提前闭店 60min
    'DA-04': {2: 0},                # 设备未开机 30min
    'DA-02': {18: 0},               # 终端掉线重启 30min
    'HO-05': {11: 10},              # 路由器重启，仅在线10min（33.3%<50%）
}

# ---- 接单率异常dip（商家侧爆单/拣货不足；非E3时段） ----
DIPS = {
    'NY-01': {10: 0.68, 11: 0.62, 12: 0.70},
    'LA-02': {9: 0.62, 10: 0.48, 11: 0.44, 22: 0.56, 23: 0.52},
    'PH-05': {21: 0.46, 22: 0.42, 26: 0.45, 27: 0.52},
    'HO-03': {8: 0.48, 9: 0.40, 12: 0.36, 20: 0.50},
}

# ---- 派单/接单参数 ----
BASE_DISP = {'头部': 11.0, '成长': 8.0, '新店': 5.0}
BASE_ACC = {'头部': 0.982, '成长': 0.976, '新店': 0.968}
MERCH_ACC = {mid: min(0.990, max(0.966, BASE_ACC[M[mid]['tier']] + RNG.uniform(-0.004, 0.004)))
             for mid in MIDS}

def wob(s=0.04):
    return 1 + RNG.uniform(-s, s)

# ============================================================
# 生成 商家×时段 明细行（1152行）
# 派单=层级基量×时段系数×抖动；接单率口径=考核分母剔除E3时段。
# 非异常时段接单数用「日漏接预算K」确定性落到K个时段（1单/时段），保证日接单率≈MERCH_ACC；
# dip时段按DIP值取整、E3时段按base×0.90取整。
# ============================================================
ROWS = []   # dict(mid, slot, online, disp, acc, status)
for mid in MIDS:
    # 第一遍：派单量
    disp_map = {}
    for i in range(SLOT_N):
        online = OFFLINE.get(mid, {}).get(i, 30)
        if online / 30.0 < 0.50:
            disp_map[i] = 0                             # MON-05：时段在线率<50%系统暂停派单
        else:
            disp_map[i] = max(1, int(round(BASE_DISP[M[mid]['tier']] * HF[i] * wob(0.05))))
    # 日漏接预算：撒在可考核的正常时段（非离线/非E3/非dip 且 disp≥10 → 单漏接后时段率仍≥0.90不误标）
    eligible = [i for i in range(SLOT_N)
                if disp_map[i] >= 10 and i not in E3_SLOTS and i not in DIPS.get(mid, {})]
    K = round(sum(disp_map[i] for i in eligible) * (1 - MERCH_ACC[mid]))
    miss_slots = set(RNG.sample(eligible, min(K, len(eligible))))
    for i in range(SLOT_N):
        online = OFFLINE.get(mid, {}).get(i, 30)
        rate_on = online / 30.0
        disp = disp_map[i]
        if disp == 0:
            acc = 0
        elif i in E3_SLOTS:
            acc = int(round(disp * MERCH_ACC[mid] * 0.90))   # E3 网关抖动：全员≈0.88
        elif i in DIPS.get(mid, {}):
            acc = int(round(disp * DIPS[mid][i]))
        else:
            acc = disp - (1 if i in miss_slots else 0)
        # 时段状态标记
        if rate_on < 0.50:
            status = '离线告警'
        elif i in E3_SLOTS:
            status = '平台事件(E3剔除)'
        elif acc / disp < 0.90:
            status = '接单异常'
        else:
            status = '正常'
        ROWS.append(dict(mid=mid, slot=i, online=online, disp=disp, acc=acc,
                         status=status))
print('rows=%d' % len(ROWS))

# ============================================================
# 聚合：商家日三指标 / 评级 / 告警工单 / 城市汇总
# ============================================================
def merchant_rows(mid):
    return [r for r in ROWS if r['mid'] == mid]

def segs_l2(segs):
    return any(len(s) >= 2 for s in segs)

SUM = {}   # mid -> 日三指标
for mid in MIDS:
    rs = merchant_rows(mid)
    online_min = sum(r['online'] for r in rs)
    rate_on = online_min / SCHED_MIN
    # 连续离线段（时段在线率<50%的连续段），用于告警工单与单次离线判级
    off_idx = [r['slot'] for r in rs if r['online'] / 30.0 < 0.50]
    segs, cur = [], []
    for i in off_idx:
        if cur and i == cur[-1] + 1:
            cur.append(i)
        else:
            if cur:
                segs.append(cur)
            cur = [i]
    if cur:
        segs.append(cur)
    max_off = max((len(s) for s in segs), default=0) * 30      # 最长单次连续离线min
    off_min = SCHED_MIN - online_min
    # 接单率考核口径：剔除E3时段与无派单时段（MON-05/07）
    keep = [r for r in rs if r['slot'] not in E3_SLOTS and r['disp'] > 0]
    disp_k = sum(r['disp'] for r in keep)
    acc_k = sum(r['acc'] for r in keep)
    rate_acc = acc_k / disp_k if disp_k else None
    # 接单异常段（接单率<90%、在线率≥50%、非E3）
    acc_idx = [r['slot'] for r in rs
               if r['disp'] > 0 and r['slot'] not in E3_SLOTS and r['acc'] / r['disp'] < 0.90]
    asegs, cur = [], []
    for i in acc_idx:
        if cur and i == cur[-1] + 1:
            cur.append(i)
        else:
            if cur:
                asegs.append(cur)
            cur = [i]
    if cur:
        asegs.append(cur)
    # 日级评级（MON-06：双指标+告警联动，取较差档）
    if rate_on < 0.85 or (rate_acc is not None and rate_acc < 0.85) or max_off >= 60:
        grade = 'D'
    elif rate_on >= 0.98 and rate_acc is not None and rate_acc >= 0.96 and not segs_l2(segs):
        grade = 'A'
    elif rate_on >= 0.93 and rate_acc is not None and rate_acc >= 0.90:
        grade = 'B'
    else:
        grade = 'C'
    SUM[mid] = dict(online_min=online_min, rate_on=rate_on, off_min=off_min,
                    off_slots=len(off_idx), off_segs=segs, max_off=max_off,
                    disp=disp_k, acc=acc_k, rate_acc=rate_acc,
                    acc_segs=asegs, grade=grade)

GRADES = {g: sorted(m for m in MIDS if SUM[m]['grade'] == g) for g in 'ABCD'}
print('grades:', {g: len(v) for g, v in GRADES.items()}, GRADES['D'], GRADES['C'])

# ---- 告警工单（附件02）：离线8 + 接单8 ----
CAUSE_OFF = {
    'NY-03': 'E1区域光缆故障（工单关联事件E1）', 'NY-04': 'E1区域光缆故障（工单关联事件E1）',
    'NY-05': 'E1区域光缆故障（工单关联事件E1）', 'PH-02': 'E2门店断电、UPS切换失败（关联事件E2）',
    'LA-06': '店员误操作提前闭店，履约终端下线', 'DA-04': '值守人员迟到，履约设备未按时开机',
    'DA-02': '履约终端掉线重启', 'HO-05': '店内路由器重启（20min内恢复）'}
CAUSE_ACC = {
    'NY-01': '晚前爆单，拣货台积压、接单确认超时', 'LA-02': '午/晚双峰爆单，拣货人手不足排队',
    'PH-05': '骑手到店积压，接单确认慢', 'HO-03': '午高峰系统卡顿+新员工培训中'}
RESP = {'NY-03': 12, 'NY-04': 15, 'NY-05': 11, 'PH-02': 8, 'LA-06': 9,
        'DA-04': 14, 'DA-02': 10, 'HO-05': 13}
RESP_ACC = {'NY-01': 11, 'LA-02a': 10, 'LA-02b': 12, 'PH-05a': 9, 'PH-05b': 14,
            'HO-03a': 8, 'HO-03b': 13, 'HO-03c': 15}

WO = []   # 告警工单
n = 0
for mid in MIDS:
    for seg in SUM[mid]['off_segs']:
        n += 1
        cont = len(seg) * 30
        lvl = 'L2' if len(seg) >= 2 else 'L1'
        sla = 45 if lvl == 'L2' else 30
        mttr = cont                      # 恢复=触发→首个在线率≥90%时段
        WO.append(dict(no='ALT-%02d' % n, kind='离线告警', mid=mid,
                       span='%s~%s' % (slot_label(seg[0])[:5], slot_label(seg[-1])[6:]),
                       slots=len(seg), lvl=lvl, resp=RESP[mid], mttr=mttr, sla=sla,
                       over='超时' if mttr > sla else '达标', cause=CAUSE_OFF[mid],
                       stat='已关闭（恢复时段及下一时段在线率≥90%，MON-08核验通过）'))
for mid, seg_keys in [('NY-01', None), ('LA-02', None), ('PH-05', None), ('HO-03', None)]:
    for j, seg in enumerate(SUM[mid]['acc_segs']):
        n += 1
        # 恢复判定：跳过E3剔除时段，首个非剔除时段接单率≥90%
        last = seg[-1]
        rec = last + 1
        while rec in E3_SLOTS:
            rec += 1
        mttr = (rec - seg[0]) * 30
        key = mid if len(SUM[mid]['acc_segs']) == 1 else mid + chr(ord('a') + j)
        WO.append(dict(no='ALT-%02d' % n, kind='接单异常', mid=mid,
                       span='%s~%s' % (slot_label(seg[0])[:5], slot_label(seg[-1])[6:]),
                       slots=len(seg), lvl='L1', resp=RESP_ACC[key], mttr=mttr, sla=60,
                       over='超时' if mttr > 60 else '达标', cause=CAUSE_ACC[mid],
                       stat='已关闭（恢复时段接单率≥90%）'))
print('work orders=%d (离线%d / 接单%d)' %
      (len(WO), sum(1 for w in WO if w['kind'] == '离线告警'),
       sum(1 for w in WO if w['kind'] == '接单异常')))
print('overtime=%d' % sum(1 for w in WO if w['over'] == '超时'))

# ---- 城市汇总 ----
CITY = {}
for c in CITY_ORDER:
    ms = [m for m in MIDS if M[m]['city'] == c]
    on = sum(SUM[m]['online_min'] for m in ms)
    dp = sum(SUM[m]['disp'] for m in ms)
    ac = sum(SUM[m]['acc'] for m in ms)
    CITY[c] = dict(n=len(ms), online_min=on, rate_on=on / (len(ms) * SCHED_MIN),
                   disp=dp, acc=ac, rate_acc=ac / dp,
                   d_cnt=sum(1 for m in ms if SUM[m]['grade'] == 'D'))
    print('CITY %s n=%d on=%.4f acc=%.4f D=%d' %
          (c, len(ms), CITY[c]['rate_on'], CITY[c]['rate_acc'], CITY[c]['d_cnt']))

# ---- 时段×城市在线率 + 全网 ----
SLOT_CITY = []   # (slot, {city: rate}, all_rate)
for i in range(SLOT_N):
    dc = {}
    for c in CITY_ORDER:
        rs = [r for r in ROWS if r['slot'] == i and M[r['mid']]['city'] == c]
        dc[c] = sum(r['online'] for r in rs) / (len(rs) * 30)
    al = sum(r['online'] for r in ROWS if r['slot'] == i) / (len(MIDS) * 30)
    SLOT_CITY.append((i, dc, al))
    if al < 1.0:
        print('SLOT %s all=%.4f %s' % (slot_label(i), al,
              {c: round(dc[c], 3) for c in CITY_ORDER if dc[c] < 1.0}))

# ---- 需求预测（附件03）：城市×时段预测派单需求=计划供给×1.12 ----
FORE = []   # (city, slot, forecast, actual_disp, attain)
for c in CITY_ORDER:
    for i in range(SLOT_N):
        plan = sum(BASE_DISP[M[m]['tier']] * HF[i] for m in MIDS if M[m]['city'] == c)
        fc = int(round(plan * 1.12))
        act = sum(r['disp'] for r in ROWS if r['slot'] == i and M[r['mid']]['city'] == c)
        FORE.append((c, i, fc, act))
TOT_F = sum(f[2] for f in FORE)
TOT_A = sum(f[3] for f in FORE)
print('forecast=%d actual_disp=%d attain=%.4f' % (TOT_F, TOT_A, TOT_A / TOT_F))

# ---- 全网汇总 ----
TOT_ON = sum(SUM[m]['online_min'] for m in MIDS)
TOT_DP = sum(SUM[m]['disp'] for m in MIDS)
TOT_AC = sum(SUM[m]['acc'] for m in MIDS)
print('TOTAL online=%d/%d=%.4f disp=%d acc=%d rate_acc=%.4f' %
      (TOT_ON, len(MIDS) * SCHED_MIN, TOT_ON / (len(MIDS) * SCHED_MIN),
       TOT_DP, TOT_AC, TOT_AC / TOT_DP))
for mid in MIDS:
    s = SUM[mid]
    print('%-5s on=%4d(%.4f) off=%3d max_off=%d disp=%d acc=%d acc_rate=%s grade=%s' %
          (mid, s['online_min'], s['rate_on'], s['off_min'], s['max_off'],
           s['disp'], s['acc'], '%.4f' % s['rate_acc'] if s['rate_acc'] else '—', s['grade']))

# ---- 断言：关键判定数字落区间 ----
assert len(ROWS) == 36 * SLOT_N == 1152
assert sum(SUM[m]['off_min'] for m in MIDS) == 410          # 180+90+60+30+30+20
assert {g: len(v) for g, v in GRADES.items()} == {'A': 24, 'B': 4, 'C': 3, 'D': 5}
assert set(GRADES['D']) == {'NY-03', 'NY-04', 'NY-05', 'PH-02', 'LA-06'}
assert set(GRADES['C']) == {'LA-02', 'PH-05', 'HO-03'}
assert set(GRADES['B']) == {'NY-01', 'DA-02', 'DA-04', 'HO-05'}
assert all(0.85 <= SUM[m]['rate_acc'] < 0.90 for m in GRADES['C'])
assert 0.90 <= SUM['NY-01']['rate_acc'] < 0.96
assert all(SUM[m]['rate_on'] == 1.0 for m in GRADES['A'])
assert min(CITY[c]['rate_on'] for c in CITY_ORDER) == CITY['NYC']['rate_on']
assert len([w for w in WO if w['kind'] == '离线告警']) == 8
assert len([w for w in WO if w['kind'] == '接单异常']) == 8
assert sum(1 for w in WO if w['over'] == '超时') == 8
assert 0.955 <= TOT_AC / TOT_DP <= 0.985
assert SLOT_CITY[5][2] == SLOT_CITY[6][2] < 0.93            # E1时段全网最低
assert SLOT_CITY[14][1]['PHX'] < 0.88 and SLOT_CITY[28][1]['LAX'] < 0.90

# ---- 附加统计 ----
PEAK_SLOTS = [i for i in range(SLOT_N) if HF[i] >= 1.35]
peak_on = sum(r['online'] for r in ROWS if r['slot'] in PEAK_SLOTS)
peak_rate = peak_on / (len(PEAK_SLOTS) * len(MIDS) * 30)
e3_rows = [r for r in ROWS if r['slot'] in E3_SLOTS]
e3_acc_rate = sum(r['acc'] for r in e3_rows) / sum(r['disp'] for r in e3_rows)
n_off_slots = sum(1 for r in ROWS if r['status'] == '离线告警')
n_acc_slots = sum(1 for r in ROWS if r['status'] == '接单异常')
print('peak_rate=%.4f e3_acc=%.4f off_slots=%d acc_slots=%d' %
      (peak_rate, e3_acc_rate, n_off_slots, n_acc_slots))
print('=== 全部断言通过 ===')

def pct1(x):
    return '%.1f%%' % (x * 100)

# ============================================================
# 附件01 大促日分时段在线状态台账（1152行 + 口径说明）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家×时段明细'
write_title(ws, '棉朵BloomBaby · 附件01 双11大促日分时段在线状态台账（2025-11-11，%d行=36商家×32时段）' % len(ROWS), 12)
ws.append([])
hdr = ['商家编号', '商家名称', '城市', '网格', '时段', '应在线(min)', '实际在线(min)',
       '时段在线率', '派单数', '接单数', '时段接单率', '时段状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    m = M[r['mid']]
    ar = '—' if r['disp'] == 0 else pct1(r['acc'] / r['disp'])
    ws.append([r['mid'], m['name'], CITIES[m['city']], m['grid'], slot_label(r['slot']),
               30, r['online'], pct1(r['online'] / 30), r['disp'], r['acc'], ar, r['status']])
autowidth(ws, [10, 18, 9, 9, 13, 11, 12, 11, 9, 9, 11, 16]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('监控窗口', '双11大促日2025-11-11 履约时段07:00-23:00=960min/商家；30min为最小监控时段，共32时段'),
    ('时段在线率', '时段实际在线min÷30；时段在线率<50%判定离线并暂停派单（MON-03/05）'),
    ('日在线率', 'Σ时段在线min÷960（MON-02）'),
    ('时段接单率', '时段接单数÷派单数；无派单时段记「—」不参与聚合（MON-10）'),
    ('日接单率', 'Σ接单数÷Σ派单数，考核口径剔除E3平台事件时段（19:00-19:59，MON-07）；离线时段派单=0不计入'),
    ('时段状态', '离线告警=时段在线率<50%；接单异常=时段接单率<90%且在线率≥50%；平台事件(E3剔除)=E3影响时段；其余正常'),
    ('事件关联', 'E1光缆故障=NY-03/04/05时段09:30-10:29；E2断电=PH-02时段14:00-15:29；E3网关抖动=全员时段19:00-19:59（见附件02事件表）'),
]:
    ws2.append([a, b])
autowidth(ws2, [12, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_大促日分时段在线状态台账.xlsx')); print('att01 done')

# ============================================================
# 附件02 离线告警与处置工单（16行 + 事件表 + SLA说明）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '告警工单'
write_title(ws, '棉朵BloomBaby · 附件02 双11大促日离线告警与接单异常处置工单（%d行，2025-11-11）' % len(WO), 11)
ws.append([])
hdr = ['工单号', '告警类型', '商家编号', '商家名称', '告警时段', '持续时段数', '级别',
       '响应时长(min)', '恢复时长MTTR(min)', '恢复SLA(min)', 'SLA判定', '归因说明', '工单状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for w in WO:
    ws.append([w['no'], w['kind'], w['mid'], M[w['mid']]['name'], w['span'], w['slots'],
               w['lvl'], w['resp'], w['mttr'], w['sla'], w['over'], w['cause'], w['stat']])
autowidth(ws, [9, 10, 10, 18, 15, 10, 7, 13, 15, 12, 9, 46, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('已登记事件')
ws2.append(['事件号', '时间', '事件类型', '影响范围', '说明与考核口径']); style_header(ws2, 1, 5)
for e in EVENTS:
    ws2.append(list(e))
autowidth(ws2, [8, 13, 16, 24, 96]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('SLA与判定口径')
ws3.append(['项目', '口径']); style_header(ws3, 1, 2)
for a, b in [
    ('告警分级', 'L1=单时段触发（离线<50%或接单率<90%）；L2=同一商家连续≥2个时段在线率<50%（单次离线≥60min）'),
    ('响应SLA', 'L1响应≤15min、恢复≤30min；L2响应≤10min、恢复≤45min；接单异常L1恢复≤60min'),
    ('恢复时长MTTR', '告警触发→首个在线率≥90%时段（离线）或首个接单率≥90%时段（接单异常，跳过E3剔除时段顺延判定）'),
    ('超时工单', '恢复时长>SLA记超时：离线超时5起（NY-03/04/05光缆60min、PH-02断电90min、LA-06闭店60min）、接单超时3起（NY-01 90min、LA-02 90min/120min）'),
    ('剔除口径', 'E3平台计量事件影响时段自接单率考核剔除、单列量化；E1/E2商家侧事件计入在线率与评级（MON-07）'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_离线告警与处置工单.xlsx')); print('att02 done')

# ============================================================
# 附件03 大促日分时段需求与运力计划（160行 + 保障计划）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '城市×时段需求'
write_title(ws, '棉朵BloomBaby · 附件03 双11大促日分时段派单需求预测（%d行=5城×32时段）' % len(FORE), 7)
ws.append([])
hdr = ['城市', '时段', '预测派单需求', '实际派单量', '达成率', '峰值标记', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c, i, fc, act in FORE:
    tag = '午高峰' if 8 <= i <= 13 else ('晚高峰' if 20 <= i <= 27 else '')
    note = ''
    if c == 'NYC' and i in (5, 6):
        note = 'E1光缆故障3家离线，实际派单缺口'
    elif c == 'PHX' and i in (14, 15, 16):
        note = 'E2断电PH-02离线'
    elif i in E3_SLOTS:
        note = 'E3网关抖动时段（接单率考核剔除）'
    ws.append([CITIES[c], slot_label(i), fc, act, pct1(act / fc), tag, note or '—'])
autowidth(ws, [9, 13, 13, 11, 9, 9, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('峰值保障计划')
ws2.append(['城市', '在营商家数', '午高峰值班运营', '晚高峰值班运营', '预备运力(骑手)', '保障说明'])
style_header(ws2, 1, 6)
for r in [
    ['洛杉矶', 8, 4, 6, 12, '尔湾/圣盖博双旗舰仓峰值互备'],
    ['纽约', 8, 4, 6, 14, '法拉盛-泽西-史坦顿岛同网格互备（E1故障网格）'],
    ['休斯顿', 7, 3, 5, 10, '市中心仓为峰值主供'],
    ['凤凰城', 7, 3, 5, 10, '梅萨仓配发电机与UPS巡检'],
    ['达拉斯', 6, 3, 4, 8, '上城仓为峰值主供'],
]:
    ws2.append(r)
autowidth(ws2, [9, 12, 14, 14, 14, 52]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_大促日分时段需求与运力计划.xlsx')); print('att03 done')

# ============================================================
# 附件04 商家档案与大促排班（36行 + 层级口径）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家档案'
write_title(ws, '棉朵BloomBaby · 附件04 本地合作商家档案与双11大促排班（36家）', 11)
ws.append([])
hdr = ['商家编号', '商家名称', '城市', '网格', '层级', '上线日期', '日履约能力(单/日)',
       '履约评分', '4G断网备份', '大促应在线时段', '大促值班人数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid in MIDS:
    m = M[mid]
    ws.append([mid, m['name'], CITIES[m['city']], m['grid'], m['tier'], m['onboard'],
               m['cap'], m['score'], m['backup'], '07:00-23:00(960min)', m['duty']])
autowidth(ws, [10, 18, 9, 9, 8, 12, 15, 10, 11, 20, 12]); wrap_all(ws, 4)

ws2 = wb.create_sheet('层级与排班口径')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('层级定义', '头部=日均单量>300且履约评分≥90；成长=稳定运营商家；新店=上线<60天（含爬坡期）'),
    ('大促排班', '双11大促日全员应在线07:00-23:00=960min，无豁免；值班人数=履约终端值守人数'),
    ('4G断网备份', '有=履约终端断网时可4G切换恢复；无=断网须现场处置（E1/E2暴露短板）'),
    ('履约评分', '近30天履约时效/妥投率综合分（0-100）'),
    ('在营口径', '36家均于2025-11-11前上线，全日应在营'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 100]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_商家档案与大促排班.xlsx')); print('att04 done')

# ============================================================
# 附件05 大促日在线监控规则与告警分级（MON-01~10）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控规则'
write_title(ws, '棉朵BloomBaby · 附件05 双11大促日在线监控规则与告警分级（MON-01~10）', 5)
ws.append([])
hdr = ['规则编号', '指标/规则', '计算口径', '阈值与动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ['MON-01', '应在线时段', '大促日07:00-23:00=960min/商家；30min为最小监控时段共32时段', '分母=960min×36=34,560min'],
    ['MON-02', '在线率', '时段在线率=时段实际在线min÷30；日在线率=Σ时段在线min÷960', '核心指标①，保留1位小数'],
    ['MON-03', '离线告警分级', '时段在线率<50%触发离线告警并暂停派单', 'L1=单时段触发；L2=同一商家连续≥2时段（单次离线≥60min）'],
    ['MON-04', '处置SLA', '告警响应/恢复时限', 'L1响应≤15min恢复≤30min；L2响应≤10min恢复≤45min；超时记超时工单'],
    ['MON-05', '接单率', '接单率=接单数÷派单数；时段在线率<50%时暂停派单（该时段派单=0不计入）', '核心指标③；时段接单率<90%且在线率≥50%触发接单异常告警'],
    ['MON-06', '日级评级', '双指标+告警联动取较差档：A=在线率≥98%且接单率≥96%且无L2告警；B=在线率≥93%且接单率≥90%；C=在线率[85%,93%)或接单率[85%,90%)；D=在线率<85%或接单率<85%或单次连续离线≥60min', '评级分母=36家；接单率用考核口径（剔E3）'],
    ['MON-07', '事件剔除', '平台侧登记事件（E3网关抖动）影响的商家×时段不计入接单率考核分母、单列量化；商家侧事件（E1光缆/E2断电）计入在线率与评级', '剔除仅作用于接单率，不影响在线率'],
    ['MON-08', '断网恢复核验', '告警关闭=恢复时段及下一连续时段在线率≥90%；恢复时长=触发→首个达标时段', '恢复时长即MTTR，与MON-04 SLA对照判定超时'],
    ['MON-09', '处置动作', 'D级→当日22:00起暂停新派单+次日10:00复评；C级→约谈+24h整改计划；超时工单→复盘归档履约考核', '责任人=区域运营经理'],
    ['MON-10', '数据口径', '无派单时段接单率记「—」不参与聚合；全部百分比须标注分母', '日报全部结论须可由附件01~05复算'],
]:
    ws.append(r)
autowidth(ws, [10, 16, 78, 60]); wrap_all(ws, 4)

ws2 = wb.create_sheet('告警SLA与处置表')
ws2.append(['级别/结论', '触发条件', '处置动作', '时限', '责任方']); style_header(ws2, 1, 5)
for r in [
    ['离线L1', '单时段在线率<50%', 'Oncall电话确认+远程重启/切4G备份', '响应15min/恢复30min', '值班运营'],
    ['离线L2', '连续≥2时段在线率<50%（单次离线≥60min）', 'L1动作+区域经理介入+现场处置，同步暂停该商家新派单', '响应10min/恢复45min', '区域运营经理'],
    ['接单异常L1', '时段接单率<90%且在线率≥50%', '核查拣货排队/骑手到店积压，增援排班', '响应15min/恢复60min', '值班运营+店长'],
    ['D级处置', '日级评级D', '当日22:00起暂停新派单，次日10:00复评恢复；归因报告24h内', '暂停至复评', '区域运营经理'],
    ['C级处置', '日级评级C', '约谈店长+24h整改计划，列入次日重点监控', '24h', '区域运营经理'],
    ['超时工单', '恢复时长>SLA', '复盘归档计入履约考核；重复超时商家列入黑五重点预案', '次日', '履约运营经理'],
]:
    ws2.append(r)
autowidth(ws2, [12, 44, 62, 20, 16]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_大促日在线监控规则与告警分级.xlsx')); print('att05 done')

# ============================================================
# deliverable《双11大促日本地速配商家在线状态监控日报（2025-11-11）.xlsx》（6 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控总览'
write_title(ws, '棉朵BloomBaby · 双11大促日本地速配商家在线状态监控日报（2025-11-11）· 监控总览', 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for r in [
    ['监控对象', '36家在营合作商家×32个30min监控时段（07:00-23:00）=1,152个监控单元',
     '附件01台账+MON-01', '应在线=36×960=34,560min'],
    ['三指标①在线率', '全日在线率=34,150÷34,560=98.8%；峰值时段（午11-14时/晚17-21时）在线率99.9%',
     '附件01聚合', '全日最低时段09:30-10:29=91.7%（E1光缆）'],
    ['三指标②离线告警', '离线告警工单8起：L1×3（DA-04/DA-02/HO-05）、L2×5（NY-03/04/05光缆、PH-02断电、LA-06闭店）；累计离线410min；恢复超时5起',
     '附件02工单+MON-03/04', '超时=恢复时长>SLA（L1≤30/L2≤45min）'],
    ['三指标③接单率', '考核接单率=8,765÷8,960=97.8%（剔除E3时段）；接单异常工单8起；E3时段实际接单率≈88%单列剔除',
     '附件01/02+MON-05/07', 'E3为平台计量事件不计入考核分母'],
    ['日级评级(MON-06)', 'A级24家(66.7%)、B级4家(11.1%)、C级3家(8.3%)、D级5家(13.9%)，分母=36家',
     '双指标+单次离线≥60min直判D', 'D级5家：NY-03/04/05、PH-02、LA-06'],
    ['供给压力城市', 'NYC在线率97.7%五城最低+D级3家→压力最大；PHX次之（断电D级+接单率C级）；HOU城市接单率97.4%最低',
     '附件01城市聚合+附件03需求', '全日需求达成率=9,817÷11,112=88.4%'],
    ['监控结论', '双11大促日供给整体达标（在线率98.8%/接单率97.8%），但D级5家须当日22:00起暂停新派单；8起超时工单复盘；黑五预案按E1/E2/E3三类失效模式加固',
     'MON-09处置', '日报供11-12补播调度与黑五预案'],
]:
    ws.append(r)
autowidth(ws, [16, 70, 30, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('时段×城市在线率')
write_title(ws, '日报 · 时段×城市在线率矩阵（分母=该城在营商家数×30min）', 8)
ws.append([])
hdr = ['时段', '洛杉矶(8家)', '纽约(8家)', '休斯顿(7家)', '凤凰城(7家)', '达拉斯(6家)', '全网(36家)', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NOTE_SLOT = {5: 'E1光缆故障NY-03/04/05离线', 6: 'E1光缆故障持续', 14: 'E2断电PH-02离线',
             15: 'E2断电持续', 16: 'E2断电持续', 2: 'DA-04设备未开机', 11: 'HO-05路由器重启(在线10min)',
             18: 'DA-02终端掉线', 28: 'LA-06提前闭店', 29: 'LA-06闭店持续',
             24: 'E3网关抖动（接单率剔除时段）', 25: 'E3网关抖动'}
for i, dc, al in SLOT_CITY:
    ws.append([slot_label(i), pct1(dc['LAX']), pct1(dc['NYC']), pct1(dc['HOU']),
               pct1(dc['PHX']), pct1(dc['DAL']), pct1(al), NOTE_SLOT.get(i, '')])
ws.append(['全日合计', pct1(CITY['LAX']['rate_on']), pct1(CITY['NYC']['rate_on']),
           pct1(CITY['HOU']['rate_on']), pct1(CITY['PHX']['rate_on']),
           pct1(CITY['DAL']['rate_on']), pct1(TOT_ON / (36 * SCHED_MIN)), ''])
autowidth(ws, [13, 12, 12, 12, 12, 12, 12, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('商家日三指标台账')
write_title(ws, '日报 · 商家日三指标台账与日级评级（36家，MON-06）', 11)
ws.append([])
hdr = ['商家编号', '商家名称', '城市', '在线时长(min)', '日在线率', '离线告警数',
       '累计离线(min)', '最长单次离线(min)', '派单数', '接单数', '日接单率', '日级评级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid in MIDS:
    m = M[mid]; s = SUM[mid]
    ws.append([mid, m['name'], CITIES[m['city']], s['online_min'], pct1(s['rate_on']),
               len(s['off_segs']), s['off_min'], s['max_off'], s['disp'], s['acc'],
               pct1(s['rate_acc']) if s['rate_acc'] else '—', s['grade']])
autowidth(ws, [10, 18, 9, 13, 10, 11, 13, 15, 9, 9, 10, 9]); wrap_all(ws, 4)

ws = wb.create_sheet('离线告警复盘')
write_title(ws, '日报 · 离线告警复盘（8起工单，MON-03/04/08）', 9)
ws.append([])
hdr = ['工单号', '商家', '告警时段', '级别', '持续(min)', '响应(min)', '恢复MTTR(min)', 'SLA判定', '归因']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for w in [w for w in WO if w['kind'] == '离线告警']:
    ws.append([w['no'], '%s %s' % (w['mid'], M[w['mid']]['name']), w['span'], w['lvl'],
               w['slots'] * 30, w['resp'], w['mttr'], w['over'], w['cause']])
autowidth(ws, [9, 22, 15, 7, 10, 10, 14, 9, 50]); wrap_all(ws, 4)
ws.append([])
ws.append(['断网恢复核验：8起工单恢复时段及下一时段在线率均≥90%（MON-08核验通过）；MTTR>SLA超时5起——NY-03/04/05光缆60min(>45)、PH-02断电90min(>45)、LA-06闭店60min(>45)；L1三起30min均达标。'])

ws = wb.create_sheet('接单率异常复盘')
write_title(ws, '日报 · 接单率异常复盘（8起工单+E3平台事件，MON-05/07）', 9)
ws.append([])
hdr = ['工单号', '商家', '告警时段', '级别', '持续(min)', '响应(min)', '恢复MTTR(min)', 'SLA判定', '归因']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for w in [w for w in WO if w['kind'] == '接单异常']:
    ws.append([w['no'], '%s %s' % (w['mid'], M[w['mid']]['name']), w['span'], w['lvl'],
               w['slots'] * 30, w['resp'], w['mttr'], w['over'], w['cause']])
autowidth(ws, [9, 22, 15, 7, 10, 10, 14, 9, 50]); wrap_all(ws, 4)
ws.append([])
ws.append(['平台侧事件E3（19:00-19:59派单网关抖动）：全员时段接单率≈88%，按MON-07自考核分母剔除、单列量化，不计商家接单异常；LA-02第二起工单恢复判定时跳过E3时段顺延至20:00达标（MTTR=120min）。'])

ws = wb.create_sheet('处置建议与口径')
write_title(ws, '日报 · 分级处置建议与口径说明（MON-06/09/10）', 4)
ws.append([])
hdr = ['对象', '处置建议', '时限', '责任方']
ws.append(hdr); style_header(ws, ws.max_row, 4)
for r in [
    ['D级5家：NY-03/04/05、PH-02、LA-06', '当日22:00起暂停新派单+次日10:00复评；E1/E2归因报告24h内；NY-G3/G4/G5网格布4G备份切换演练', '暂停至复评', '区域运营经理'],
    ['C级3家：LA-02(88.5%)、HO-03(88.9%)、PH-05(89.8%)', '约谈店长+24h整改计划：峰值拣货人力与接单确认流程整改，列入11-12重点监控', '24h', '区域运营经理'],
    ['B级4家：NY-01、DA-02、DA-04、HO-05', '关注档：NY-01晚高峰接单承压归因、DA-04值守考勤、DA-02终端稳定性、HO-05网络设备巡检', '48h', '值班运营'],
    ['超时工单8起', '复盘归档计入履约考核；LA-02傍晚工单（MTTR120min）复盘E3期间恢复判定口径', '次日', '履约运营经理'],
    ['黑五预案', 'E1类光缆故障→无4G备份商家补齐（LA-05/06/08、NY-04/05/07、HO-04/05/07、PH-03/05/07、DA-03/04/06共13家）；E2类断电→门店UPS/发电机巡检；E3类网关→峰值容量扩容与灰度发布冻结', '黑五前(11-28)', '供给运营负责人'],
    ['口径说明', '分母=960min/36家；接单率考核口径剔除E3时段；无派单时段接单率记「—」；评级取在线率与接单率较差档+单次离线≥60min直判D', '—', '—'],
]:
    ws.append(r)
autowidth(ws, [40, 86, 14, 16]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '双11大促日本地速配商家在线状态监控日报（2025-11-11）.xlsx'))
print('deliverable done')

# ============================================================
# stats.json 数字自洽证据
# ============================================================
stats = dict(
    window=dict(date='2025-11-11', span='07:00-23:00', sched_min=SCHED_MIN,
                slots=SLOT_N, units=36 * SLOT_N),
    total=dict(sched_min_all=36 * SCHED_MIN, online_min=TOT_ON,
               online_rate=round(TOT_ON / (36 * SCHED_MIN), 4),
               disp=TOT_DP, acc=TOT_AC, acc_rate=round(TOT_AC / TOT_DP, 4),
               forecast=TOT_F, actual_disp_all=TOT_A, attain=round(TOT_A / TOT_F, 4),
               peak_slot_online_rate=round(peak_rate, 4), e3_slot_acc_rate=round(e3_acc_rate, 4)),
    grades={g: dict(cnt=len(v), merchants=v) for g, v in GRADES.items()},
    city={c: dict(n=CITY[c]['n'], online_rate=round(CITY[c]['rate_on'], 4),
                  acc_rate=round(CITY[c]['rate_acc'], 4), d_cnt=CITY[c]['d_cnt'])
          for c in CITY_ORDER},
    alerts=dict(offline_wo=sum(1 for w in WO if w['kind'] == '离线告警'),
                offline_l2=sum(1 for w in WO if w['kind'] == '离线告警' and w['lvl'] == 'L2'),
                accept_wo=sum(1 for w in WO if w['kind'] == '接单异常'),
                overtime=[w['no'] for w in WO if w['over'] == '超时'],
                off_slots=n_off_slots, acc_abn_slots=n_acc_slots),
    events=dict(E1='09:30-10:29 NYC光缆 NY-03/04/05离线60min（计入）',
                E2='14:00-15:29 PH-02断电离线90min（计入）',
                E3='19:00-19:59 网关抖动全员接单率≈88%（接单率考核剔除）'),
    merchant={m: dict(online_min=SUM[m]['online_min'], rate_on=round(SUM[m]['rate_on'], 4),
                      off_min=SUM[m]['off_min'], max_off=SUM[m]['max_off'],
                      disp=SUM[m]['disp'], acc=SUM[m]['acc'],
                      rate_acc=round(SUM[m]['rate_acc'], 4), grade=SUM[m]['grade'])
              for m in MIDS},
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del / stats.json written')
